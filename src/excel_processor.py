"""Excel workbook reader and color/comment annotator using openpyxl."""

from __future__ import annotations

from datetime import datetime
import io
import re
from dataclasses import dataclass, field
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Border, PatternFill, Side

from src.config import ExcelColors


@dataclass
class ExcelRowData:
    """Represents a single data row extracted from the uploaded Excel sheet."""

    row_index: int  # 1-based Excel row number
    po_number: str
    parameters: dict[str, str]
    is_already_green: bool = False
    had_prior_issue: bool = False
    extra_values: dict[str, str] = field(default_factory=dict)


@dataclass
class CellAnnotation:
    """Annotation to apply to a specific cell in the output Excel copy."""

    row_index: int
    column_name: str
    color_hex: str
    comment_text: str | None = None
    clear_comment: bool = False
    border_color_hex: str | None = None


def _stringify_cell(value: Any, number_format: str | None = None) -> str:
    """Convert an openpyxl cell value into a clean string matching Excel's display."""
    if value is None:
        return ""
    if hasattr(value, "strftime"):
        fmt = (number_format or "").lower().replace("\\", "")
        if "mmm" in fmt:
            if "d" in fmt:
                return value.strftime("%d-%b-%y")
            return value.strftime("%b-%y")
        return value.strftime("%Y-%m-%d")
    return str(value).strip()


def _resolve_formula_value(ws_values: Any, ws_formulas: Any, formula: str) -> Any:
    """Evaluate common uncached Excel formulas (DATE/YEAR/MONTH, TEXT, cell refs)."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    expr = formula[1:].strip()

    # =DATE(YEAR(C2),MONTH(C2),1)
    m_date = re.fullmatch(
        r"DATE\(\s*YEAR\(\s*([A-Z]+\d+)\s*\)\s*,\s*MONTH\(\s*([A-Z]+\d+)\s*\)\s*,\s*(\d+)\s*\)",
        expr,
        re.IGNORECASE,
    )
    if m_date:
        ref_y, ref_m, day_str = m_date.groups()
        val_y = ws_values[ref_y].value or ws_formulas[ref_y].value
        val_m = ws_values[ref_m].value or ws_formulas[ref_m].value
        if hasattr(val_y, "year") and hasattr(val_m, "month"):
            return datetime(val_y.year, val_m.month, int(day_str))

    # =TEXT(C2, "mmm-yy")
    m_text = re.fullmatch(r'TEXT\(\s*([A-Z]+\d+)\s*,\s*"([^"]+)"\s*\)', expr, re.IGNORECASE)
    if m_text:
        ref, fmt = m_text.groups()
        val = ws_values[ref].value or ws_formulas[ref].value
        if hasattr(val, "strftime"):
            return _stringify_cell(val, fmt)

    # Simple cell reference =C2
    if re.fullmatch(r"[A-Z]+\d+", expr, re.IGNORECASE):
        return ws_values[expr].value or ws_formulas[expr].value

    return None


def _detect_header_row(ws: Any, max_scan_rows: int = 15) -> int:
    """Find the 1-based row index of the real header row, skipping merged title/banner rows."""
    header_keywords = (
        "po",
        "month",
        "invoice",
        "date",
        "hsn",
        "vendor",
        "supplier",
        "qty",
        "quantity",
        "rate",
        "amount",
        "material",
        "gst",
    )
    best_row = 1
    best_score = -1
    limit = min(max_scan_rows, ws.max_row or 1)
    for r_idx in range(1, limit + 1):
        vals = [_stringify_cell(cell.value) for cell in ws[r_idx]]
        non_empty = [v for v in vals if v]
        if len(non_empty) < 2:
            continue
        kw_hits = sum(1 for v in non_empty if any(k in v.lower() for k in header_keywords))
        score = len(non_empty) * 10 + kw_hits * 3
        if score > best_score:
            best_score = score
            best_row = r_idx
    return best_row


def read_excel_headers(excel_bytes: bytes, sheet_name: str | None = None) -> tuple[list[str], str]:
    """Return column headers and active/selected sheet name from an Excel workbook."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
    header_row_idx = _detect_header_row(ws)
    headers = [_stringify_cell(cell.value) for cell in ws[header_row_idx]]
    return [h for h in headers if h], ws.title


def read_excel_rows(
    excel_bytes: bytes,
    po_column: str,
    parameter_columns: list[str],
    sheet_name: str | None = None,
    extra_columns: list[str] | None = None,
) -> tuple[list[ExcelRowData], str]:
    """Read PO numbers and target parameter values from each row of the Excel sheet."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    wb_formulas = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
    ws_formulas = wb_formulas[ws.title]

    header_row_idx = _detect_header_row(ws)
    header_map: dict[str, int] = {}
    for col_idx, cell in enumerate(ws[header_row_idx], start=1):
        name = _stringify_cell(cell.value)
        if name:
            header_map[name] = col_idx

    if po_column not in header_map:
        raise ValueError(f"PO column '{po_column}' not found in sheet '{ws.title}'.")
    missing_params = [p for p in parameter_columns if p not in header_map]
    if missing_params:
        raise ValueError(f"Parameter column(s) {missing_params} not found in sheet '{ws.title}'.")

    def _read_cell_str(row_i: int, col_i: int) -> str:
        c_val = ws.cell(row=row_i, column=col_i)
        val = c_val.value
        if val is None:
            raw = ws_formulas.cell(row=row_i, column=col_i).value
            if isinstance(raw, str) and raw.startswith("="):
                val = _resolve_formula_value(ws, ws_formulas, raw)
        return _stringify_cell(val, c_val.number_format)

    def _cell_rgb(cell: Any) -> str:
        fill = getattr(cell, "fill", None)
        if not fill or fill.fill_type != "solid":
            return ""
        rgb = getattr(fill.start_color, "rgb", "") or ""
        return str(rgb).upper()

    rows: list[ExcelRowData] = []
    for row_idx in range(header_row_idx + 1, ws.max_row + 1):
        po_val = _read_cell_str(row_idx, header_map[po_column])
        if po_val.strip().lower() in ("total", "grand total", "sub total", "subtotal"):
            continue
        param_vals = {
            param: _read_cell_str(row_idx, header_map[param])
            for param in parameter_columns
        }
        extra_vals = {
            col: _read_cell_str(row_idx, header_map[col])
            for col in (extra_columns or [])
            if col in header_map
        }
        # Skip completely blank trailing rows
        if not po_val and all(v == "" for v in param_vals.values()) and all(v == "" for v in extra_vals.values()):
            continue

        row_cells = [ws.cell(row=row_idx, column=header_map[po_column])] + [
            ws.cell(row=row_idx, column=header_map[p]) for p in parameter_columns
        ]
        rgbs = [_cell_rgb(c) for c in row_cells]
        is_already_green = bool(rgbs) and all(rgb.endswith(ExcelColors.GREEN) for rgb in rgbs)
        had_prior_issue = any(
            rgb.endswith(ExcelColors.RED) or rgb.endswith(ExcelColors.YELLOW) for rgb in rgbs
        )
        rows.append(
            ExcelRowData(
                row_index=row_idx,
                po_number=po_val,
                parameters=param_vals,
                is_already_green=is_already_green,
                had_prior_issue=had_prior_issue,
                extra_values=extra_vals,
            )
        )

    return rows, ws.title


def apply_annotations_to_excel(
    excel_bytes: bytes,
    annotations: list[CellAnnotation],
    sheet_name: str | None = None,
    comment_author: str = "PO Matcher AI",
) -> bytes:
    """Create an annotated copy of the original Excel workbook with fills and comments."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active

    header_row_idx = _detect_header_row(ws)
    header_map: dict[str, int] = {}
    for col_idx, cell in enumerate(ws[header_row_idx], start=1):
        name = _stringify_cell(cell.value)
        if name:
            header_map[name] = col_idx

    fills: dict[str, PatternFill] = {
        color: PatternFill(start_color=color, end_color=color, fill_type="solid")
        for color in (ExcelColors.GREEN, ExcelColors.RED, ExcelColors.YELLOW)
    }

    for ann in annotations:
        col_idx = header_map.get(ann.column_name)
        if col_idx is None:
            continue
        cell = ws.cell(row=ann.row_index, column=col_idx)
        cell.fill = fills.get(
            ann.color_hex,
            PatternFill(start_color=ann.color_hex, end_color=ann.color_hex, fill_type="solid"),
        )
        if ann.clear_comment:
            cell.comment = None
        if ann.comment_text:
            cell.comment = Comment(text=ann.comment_text, author=comment_author)
        if ann.border_color_hex:
            side = Side(style="medium", color=ann.border_color_hex)
            cell.border = Border(left=side, right=side, top=side, bottom=side)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()
