"""End-to-end PO & Tax Invoice matching pipeline orchestrator."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
import re
import threading
from typing import Callable

from src.config import ExcelColors
from src.drive_connector import DriveConnector, _month_search_terms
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
    month_column: str | None = None,
    fixed_month: str | None = None,
    selected_months: list[str] | None = None,
    hsn_column: str | None = None,
    display_only_columns: list[str] | None = None,
    sheet_name: str | None = None,
    comment_author: str = "PO Matcher AI",
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> PipelineResult:
    """Execute the Month/Purchase Orders/PO Drive -> OCR -> Gemini -> Excel pipeline."""
    display_only = [c for c in (display_only_columns or []) if c not in parameter_columns]
    extra_cols = list(display_only)
    if month_column and month_column not in parameter_columns and month_column not in extra_cols:
        extra_cols.append(month_column)
    if hsn_column and hsn_column not in parameter_columns and hsn_column not in extra_cols:
        extra_cols.append(hsn_column)

    rows, resolved_sheet = read_excel_rows(
        excel_bytes=excel_bytes,
        po_column=po_column,
        parameter_columns=parameter_columns,
        sheet_name=sheet_name,
        extra_columns=extra_cols,
    )

    def _get_col(r_obj: object, col_name: str | None) -> str:
        if not col_name:
            return ""
        if col_name in r_obj.parameters:
            return r_obj.parameters.get(col_name, "")
        return r_obj.extra_values.get(col_name, "")

    active_months = [m.strip() for m in (selected_months or []) if m and m.strip()]
    if fixed_month and fixed_month.strip() and fixed_month.strip() not in active_months:
        active_months.append(fixed_month.strip())

    if active_months and month_column:
        selected_terms = {_month_search_terms(m)[0] for m in active_months if _month_search_terms(m)[0]}
        filtered_rows = []
        for r in rows:
            rm = _get_col(r, month_column).strip()
            rm_full = _month_search_terms(rm)[0] if rm else ""
            if not rm or (rm_full and rm_full in selected_terms):
                filtered_rows.append(r)
        rows = filtered_rows

    def _base_display(r_obj: object) -> dict[str, str]:
        disp = {p: (_format_plain_number(r_obj.parameters.get(p, "")) or "-") for p in parameter_columns}
        for col in display_only:
            disp[col] = _format_plain_number(r_obj.extra_values.get(col, "")) or "-"
        return disp

    annotations: list[CellAnnotation] = []
    summaries: list[RowMatchSummary] = []
    ocr_cache: dict[str, str] = {}
    ocr_cache_lock = threading.Lock()
    seen_po_rows: dict[tuple[str, str], int] = {}
    po_part_counts: dict[str, int] = {}

    # Pre-count distinct HSNs per PO Number so multi-item invoices get (Part A), (Part B), etc.
    distinct_hsns_per_po: dict[str, set[str]] = {}
    for r in rows:
        pk = r.po_number.strip().lower()
        hv = _get_col(r, hsn_column).strip()
        hk = re.sub(r"\.0+$", "", re.sub(r"\s+", "", hv)).lower()
        if pk:
            distinct_hsns_per_po.setdefault(pk, set()).add(hk)

    inv_num_cols = [
        p for p in parameter_columns if "invoice" in p.lower() and ("no" in p.lower() or "num" in p.lower())
    ]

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
        hsn_val = _get_col(row, hsn_column).strip()
        hsn_key = re.sub(r"\.0+$", "", re.sub(r"\s+", "", hsn_val)).lower()
        composite_key = (po_key, hsn_key)

        if po_key and composite_key in seen_po_rows:
            prepared.append((idx, row, (seen_po_rows[composite_key], hsn_val, ""), "DUPLICATE"))
            continue

        part_label = ""
        if po_key:
            seen_po_rows[composite_key] = row.row_index
            part_num = po_part_counts.get(po_key, 0) + 1
            po_part_counts[po_key] = part_num
            if len(distinct_hsns_per_po.get(po_key, set())) > 1:
                part_letter = chr(ord("A") + part_num - 1)
                part_label = f" (Part {part_letter})"

        if row.is_already_green:
            prepared.append((idx, row, (None, hsn_val, part_label), "ALREADY_GREEN"))
            continue

        excel_month = _get_col(row, month_column).strip() if month_column else ""
        month_val = (
            excel_month
            or (active_months[0] if len(active_months) == 1 else None)
        )
        if hasattr(drive, "list_po_files"):
            if month_val:
                lookup = drive.list_po_files(row.po_number, month=month_val)
            elif len(active_months) > 1:
                lookup = None
                for m_cand in active_months:
                    cand_res = drive.list_po_files(row.po_number, month=m_cand)
                    if cand_res.po_folder_found:
                        lookup = cand_res
                        break
                    if lookup is None:
                        lookup = cand_res
            else:
                lookup = drive.list_po_files(row.po_number, month=None)
        else:
            lookup = drive.find_tax_invoice(row.po_number)

        candidates = list(getattr(lookup, "candidate_files", []) or [])
        if not candidates and lookup.invoice_found and lookup.invoice_path is not None:
            candidates = [(lookup.invoice_name or lookup.invoice_path.name, lookup.invoice_path)]

        if not lookup.po_folder_found or not candidates:
            prepared.append((idx, row, (lookup, hsn_val, part_label), "MISSING"))
            continue

        prepared.append((idx, row, (candidates, hsn_val, part_label), "READY"))

    # Phase 2: Scan random files in PO folder for TAX INVOICE / Invoice Number and run Gemini comparison concurrently
    comparisons_by_idx: dict[int, tuple[str | None, str | None, list[object]]] = {}
    ready_items = [(idx, row, meta) for idx, row, meta, state in prepared if state == "READY"]

    def _process_ready_row(item: tuple[int, object, object]) -> tuple[int, tuple[str | None, str | None, list[object]]]:
        _idx, _row, _meta = item
        _candidates, _hsn_val, _ = _meta

        inv_norm = ""
        for col in inv_num_cols:
            v = _row.parameters.get(col, "").strip()
            if v:
                inv_norm = re.sub(r"[^a-z0-9]", "", v.lower())
                break

        best_score = 0
        selected_name: str | None = None
        selected_path = None
        selected_text: str = ""

        # Prioritize files whose names look like invoices, and push E-Way / PO copy files last
        po_norm_name = re.sub(r"[^a-z0-9]", "", _row.po_number.lower())

        def _file_priority(item_f: tuple[str, object]) -> tuple[int, str]:
            low = item_f[0].lower()
            stem_norm = re.sub(r"[^a-z0-9]", "", low.rsplit(".", 1)[0])
            if "tax" in low and "inv" in low:
                return (0, low)
            if "inv" in low:
                return (1, low)
            if "eway" in low or "e-way" in low or "weigh" in low or (po_norm_name and stem_norm == po_norm_name):
                return (3, low)
            return (2, low)

        ordered_candidates = sorted(_candidates, key=_file_priority)

        for fname, fpath in ordered_candidates:
            cache_key = str(fpath)
            with ocr_cache_lock:
                text = ocr_cache.get(cache_key)
            if text is None:
                extracted = ocr_engine.extract_text(fpath) or ""
                with ocr_cache_lock:
                    ocr_cache[cache_key] = extracted
                    text = extracted

            has_heading = bool(re.search(r"\btax\s+invoice\b", text, re.IGNORECASE))
            has_inv_num = bool(inv_norm and inv_norm in re.sub(r"[^a-z0-9]", "", text.lower()))
            is_po_copy = (
                bool(po_norm_name and po_norm_name == re.sub(r"[^a-z0-9]", "", fname.lower().rsplit(".", 1)[0]))
                and not has_heading
            )
            score = (4 if has_heading else 0) + (2 if has_inv_num else 0) - (2 if is_po_copy else 0)
            if score > best_score:
                best_score = score
                selected_name = fname
                selected_path = fpath
                selected_text = text
                if has_heading and has_inv_num:
                    break

        if best_score <= 0 or selected_name is None or selected_path is None:
            reason = (
                f"No file containing 'TAX INVOICE' heading or Invoice Number found inside PO folder for '{_row.po_number}'."
            )
            return _idx, (None, reason, [])

        row_compare_params = {p: _row.parameters.get(p, "") for p in parameter_columns}
        if _hsn_val:
            comps = comparator.compare(
                po_number=_row.po_number,
                excel_params=row_compare_params,
                invoice_ocr_text=selected_text,
                hsn_code=_hsn_val,
            )
        else:
            comps = comparator.compare(
                po_number=_row.po_number,
                excel_params=row_compare_params,
                invoice_ocr_text=selected_text,
            )
        return _idx, (selected_name, None, comps)

    if ready_items:
        completed_ai = 0
        total_ai = len(ready_items)
        if progress_callback:
            progress_callback(0, total_ai, f"Scanning PO files & auditing {total_ai} Tax Invoices...")
        with ThreadPoolExecutor(max_workers=min(4, total_ai)) as executor:
            futures = {executor.submit(_process_ready_row, item): item for item in ready_items}
            for future in as_completed(futures):
                _idx, res_tuple = future.result()
                comparisons_by_idx[_idx] = res_tuple
                completed_ai += 1
                if progress_callback:
                    progress_callback(
                        completed_ai,
                        total_ai,
                        f"Audited {completed_ai}/{total_ai} Tax Invoices via Gemini Cloud...",
                    )

    # Phase 3: Assemble annotations and summaries in original Excel row order
    for idx, row, meta, state in prepared:
        if state == "DUPLICATE":
            first_row, hsn_val, _ = meta
            duplicate_count += 1
            dup_reason = (
                f"Duplicate PO '{row.po_number}' & HSN '{hsn_val}' (already appeared at row {first_row})."
                if hsn_val
                else f"Duplicate PO Number '{row.po_number}' (already appeared at row {first_row})."
            )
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
                    parameter_display=_base_display(row),
                )
            )
            continue

        _, hsn_val, part_label = meta
        display_po_num = f"{row.po_number}{part_label}"

        if state == "ALREADY_GREEN":
            matched_count += 1
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=display_po_num,
                    overall_status="MATCHED",
                    invoice_file="(Already Verified)",
                    details="Already matched in uploaded file (skipped re-check).",
                    parameter_statuses={p: "MATCH" for p in parameter_columns},
                    parameter_display=_base_display(row),
                )
            )
            continue

        if state == "MISSING":
            lookup = meta[0]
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
                    po_number=display_po_num,
                    overall_status="PO_OR_INVOICE_MISSING",
                    invoice_file=None,
                    details=reason,
                    parameter_statuses={},
                    parameter_display=_base_display(row),
                )
            )
            continue

        selected_name, missing_reason, comparisons = comparisons_by_idx[idx]
        if missing_reason is not None or selected_name is None:
            yellow_count += 1
            reason = missing_reason or "Tax Invoice not found in PO folder."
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
                    po_number=display_po_num,
                    overall_status="PO_OR_INVOICE_MISSING",
                    invoice_file=None,
                    details=reason,
                    parameter_statuses={},
                    parameter_display=_base_display(row),
                )
            )
            continue
        comp_by_name = {c.parameter_name: c for c in comparisons}

        row_has_issue = False
        issue_notes: list[str] = []
        param_statuses: dict[str, str] = {}
        param_display: dict[str, str] = _base_display(row)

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
                        clear_comment=True,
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
                    po_number=display_po_num,
                    overall_status="DISCREPANCY",
                    invoice_file=selected_name,
                    details=" | ".join(issue_notes),
                    parameter_statuses=param_statuses,
                    parameter_display=param_display,
                )
            )
        else:
            matched_count += 1
            is_fixed = row.had_prior_issue
            border_hex = "006100" if is_fixed else None
            if is_fixed:
                # Re-apply border across every parameter cell in the row so the entire row stands out
                for param_name in parameter_columns:
                    annotations.append(
                        CellAnnotation(
                            row_index=row.row_index,
                            column_name=param_name,
                            color_hex=ExcelColors.GREEN,
                            clear_comment=True,
                            border_color_hex=border_hex,
                        )
                    )
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=po_column,
                    color_hex=ExcelColors.GREEN,
                    comment_text=(
                        "Mismatch corrected: All parameters now match."
                        if is_fixed
                        else None
                    ),
                    clear_comment=not is_fixed,
                    border_color_hex=border_hex,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    po_number=display_po_num,
                    overall_status="FIXED_MATCHED" if is_fixed else "MATCHED",
                    invoice_file=selected_name,
                    details=(
                        "Updated to correct data: all parameters now match."
                        if is_fixed
                        else ("All parameters matched." + (f" ({part_label.strip(' ()')})" if part_label else ""))
                    ),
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
