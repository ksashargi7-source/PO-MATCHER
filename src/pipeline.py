"""End-to-end PO & Tax Invoice matching pipeline orchestrator."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
import re
import threading
from typing import Callable

from src.config import ExcelColors
from src.drive_connector import DriveConnector
from src.excel_processor import (
    CellAnnotation,
    apply_annotations_to_excel,
    read_excel_rows,
)
from src.llm_comparator import InvoiceComparator
from src.ocr_engine import OcrEngine, _load_images


def _format_plain_number(val: str | None) -> str:
    """Strip commas and currency prefixes from numeric strings, keeping '.' decimal."""
    if not val:
        return ""
    s = val.strip()
    cleaned = re.sub(r"^(?:Rs\.?|INR|₹)\s*", "", s, flags=re.IGNORECASE).strip()
    if re.fullmatch(r"[\d,]+(?:\.\d+)?", cleaned):
        return cleaned.replace(",", "")
    return s


@dataclass
class RowMatchSummary:
    """Per-row summary for UI reporting and audit logs."""

    row_index: int
    po_number: str
    overall_status: str  # "MATCHED", "DISCREPANCY", "PO_OR_INVOICE_MISSING"
    invoice_file: str | None
    details: str
    parameter_statuses: dict[str, str] | None = None
    parameter_display: dict[str, str] | None = None


@dataclass
class PipelineResult:
    """Final output containing the annotated Excel bytes and row-level summaries."""

    annotated_excel_bytes: bytes
    summaries: list[RowMatchSummary]
    total_rows: int
    matched_count: int
    red_count: int
    yellow_count: int
    duplicate_count: int = 0


def run_matching_pipeline(
    excel_bytes: bytes,
    po_column: str,
    parameter_columns: list[str],
    drive: DriveConnector,
    ocr_engine: OcrEngine,
    comparator: InvoiceComparator,
    sheet_name: str | None = None,
    comment_author: str = "PO Matcher AI",
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> PipelineResult:
    """Execute the full Drive -> Chandra 2 OCR -> Gemini 2.5 Flash Lite -> Excel pipeline."""
    rows, resolved_sheet = read_excel_rows(
        excel_bytes=excel_bytes,
        po_column=po_column,
        parameter_columns=parameter_columns,
        sheet_name=sheet_name,
    )

    annotations: list[CellAnnotation] = []
    summaries: list[RowMatchSummary] = []
    ocr_cache: dict[str, str] = {}
    ocr_cache_lock = threading.Lock()
    seen_po_rows: dict[str, int] = {}

    matched_count = 0
    red_count = 0
    yellow_count = 0
    duplicate_count = 0
    total = len(rows)

    # Phase 1: Check duplicates and fetch Tax Invoices sequentially (Drive API is not thread-safe)
    prepared: list[tuple[int, object, object | None, str | None]] = []
    for idx, row in enumerate(rows, start=1):
        if progress_callback:
            progress_callback(idx, total, f"Fetching PO '{row.po_number or '<empty>'}' (row {row.row_index})...")

        po_key = row.po_number.strip().lower()
        if po_key and po_key in seen_po_rows:
            prepared.append((idx, row, None, "DUPLICATE"))
            continue
        if po_key:
            seen_po_rows[po_key] = row.row_index

        lookup = drive.find_tax_invoice(row.po_number)
        if not lookup.po_folder_found or not lookup.invoice_found or lookup.invoice_path is None:
            prepared.append((idx, row, lookup, "MISSING"))
            continue

        prepared.append((idx, row, lookup, "READY"))

    # Phase 2: Run Gemini Vision / OCR + comparison concurrently across ready rows
    use_direct_vision = (
        getattr(ocr_engine, "method", "") == "gemini_vision"
        and hasattr(comparator, "compare_images")
    )
    comparisons_by_idx: dict[int, list[object]] = {}
    ready_items = [(idx, row, lookup) for idx, row, lookup, state in prepared if state == "READY"]

    def _process_ready_row(item: tuple[int, object, object]) -> tuple[int, list[object]]:
        _idx, _row, _lookup = item
        if use_direct_vision:
            images = _load_images(_lookup.invoice_path)
            if images:
                try:
                    return _idx, comparator.compare_images(
                        po_number=_row.po_number,
                        excel_params=_row.parameters,
                        images=images,
                    )
                except Exception:
                    if getattr(ocr_engine, "backup_ocr_url", "") and hasattr(ocr_engine, "_extract_with_minimines_ocr"):
                        backup_text = ocr_engine._extract_with_minimines_ocr(images)
                        return _idx, comparator.compare(
                            po_number=_row.po_number,
                            excel_params=_row.parameters,
                            invoice_ocr_text=backup_text,
                        )
                    raise
            return _idx, comparator.compare(
                po_number=_row.po_number,
                excel_params=_row.parameters,
                invoice_ocr_text="",
            )

        cache_key = str(_lookup.invoice_path)
        with ocr_cache_lock:
            invoice_text = ocr_cache.get(cache_key)
        if invoice_text is None:
            extracted = ocr_engine.extract_text(_lookup.invoice_path)
            with ocr_cache_lock:
                ocr_cache[cache_key] = extracted
                invoice_text = extracted

        return _idx, comparator.compare(
            po_number=_row.po_number,
            excel_params=_row.parameters,
            invoice_ocr_text=invoice_text,
        )

    if ready_items:
        completed_ai = 0
        total_ai = len(ready_items)
        with ThreadPoolExecutor(max_workers=min(4, total_ai)) as executor:
            futures = {executor.submit(_process_ready_row, item): item for item in ready_items}
            for future in as_completed(futures):
                _idx, comps = future.result()
                comparisons_by_idx[_idx] = comps
                completed_ai += 1
                if progress_callback:
                    progress_callback(
                        completed_ai,
                        total_ai,
                        f"Audited {completed_ai}/{total_ai} Tax Invoices via Gemini Cloud...",
                    )

    # Phase 3: Assemble annotations and summaries in original Excel row order
    seen_po_rows.clear()
    for idx, row, lookup, state in prepared:
        po_key = row.po_number.strip().lower()
        if state == "DUPLICATE":
            duplicate_count += 1
            first_row = seen_po_rows[po_key]
            dup_reason = f"Duplicate PO Number '{row.po_number}' (already appeared at row {first_row})."
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=po_column,
                    color_hex=ExcelColors.YELLOW,
                    comment_text=dup_reason,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=row.po_number,
                    overall_status="DUPLICATE_PO",
                    invoice_file=None,
                    details=dup_reason,
                    parameter_statuses={},
                    parameter_display={p: (_format_plain_number(v) or "-") for p, v in row.parameters.items()},
                )
            )
            continue
        if po_key:
            seen_po_rows[po_key] = row.row_index

        if state == "MISSING":
            yellow_count += 1
            reason = lookup.error_reason or "PO folder or Tax Invoice missing in Drive."
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=po_column,
                    color_hex=ExcelColors.YELLOW,
                    comment_text=reason,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=row.po_number,
                    overall_status="PO_OR_INVOICE_MISSING",
                    invoice_file=None,
                    details=reason,
                    parameter_statuses={},
                    parameter_display={p: (v if v != "" else "-") for p, v in row.parameters.items()},
                )
            )
            continue

        comparisons = comparisons_by_idx[idx]
        comp_by_name = {c.parameter_name: c for c in comparisons}

        row_has_issue = False
        issue_notes: list[str] = []
        param_statuses: dict[str, str] = {}
        param_display: dict[str, str] = {}

        for param_name in parameter_columns:
            excel_val = row.parameters.get(param_name, "")
            comp = comp_by_name.get(param_name)
            if comp is None:
                row_has_issue = True
                param_statuses[param_name] = "MISSING"
                param_display[param_name] = f"{excel_val or '-'} (Missing result)"
                msg = f"Missing comparison result for '{param_name}'."
                issue_notes.append(msg)
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.RED,
                        comment_text=msg,
                    )
                )
            elif comp.status == "MATCH":
                param_statuses[param_name] = "MATCH"
                raw_disp = excel_val if excel_val != "" else (comp.invoice_value or "-")
                param_display[param_name] = _format_plain_number(raw_disp) or "-"
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.GREEN,
                    )
                )
            else:
                row_has_issue = True
                param_statuses[param_name] = comp.status
                clean_excel = _format_plain_number(excel_val) or "-"
                clean_inv = _format_plain_number(comp.invoice_value) or "-"
                if comp.status == "MISMATCH":
                    param_display[param_name] = (
                        f"Excel: {clean_excel} | Invoice: {clean_inv}"
                    )
                else:
                    param_display[param_name] = (
                        f"{clean_excel} (Missing in Invoice)" if excel_val else "Missing in Excel"
                    )
                reason = comp.comment or f"{comp.status}: Excel='{clean_excel}', Invoice='{clean_inv}'"
                issue_notes.append(f"{param_name}: {reason}")
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.RED,
                        comment_text=reason,
                    )
                )

        if row_has_issue:
            red_count += 1
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=row.po_number,
                    overall_status="DISCREPANCY",
                    invoice_file=lookup.invoice_name,
                    details=" | ".join(issue_notes),
                    parameter_statuses=param_statuses,
                    parameter_display=param_display,
                )
            )
        else:
            matched_count += 1
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=po_column,
                    color_hex=ExcelColors.GREEN,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=row.po_number,
                    overall_status="MATCHED",
                    invoice_file=lookup.invoice_name,
                    details="All 5 parameters matched.",
                    parameter_statuses=param_statuses,
                    parameter_display=param_display,
                )
            )

    annotated_bytes = apply_annotations_to_excel(
        excel_bytes=excel_bytes,
        annotations=annotations,
        sheet_name=resolved_sheet,
        comment_author=comment_author,
    )

    return PipelineResult(
        annotated_excel_bytes=annotated_bytes,
        summaries=summaries,
        total_rows=total,
        matched_count=matched_count,
        red_count=red_count,
        yellow_count=yellow_count,
        duplicate_count=duplicate_count,
    )
