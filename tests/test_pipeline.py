"""Unit and integration tests for PO & Tax Invoice matching pipeline."""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl

from src.config import ExcelColors
from src.drive_connector import LocalDriveConnector
from src.llm_comparator import ParameterComparisonResult
from src.pipeline import run_matching_pipeline


class StubOcrEngine:
    """Stub OCR engine returning predetermined text per invoice file."""

    def extract_text(self, file_path: Path) -> str:
        if "PO-1001" in str(file_path):
            return (
                "TAX INVOICE\n"
                "Invoice Number: INV-1001\n"
                "Invoice Date: 2026-11-10\n"
                "Vendor Name: Alpha Corp\n"
                "Tax Amount: 180\n"
                "Total Amount: 1180\n"
            )
        return (
            "TAX INVOICE\n"
            "Invoice Number: INV-1002\n"
            "Invoice Date: 2026-11-12\n"
            "Vendor Name: Beta Ltd\n"
            "Total Amount: 2000\n"
        )


class StubComparator:
    """Stub comparator simulating gemini-2.5-flash-lite structured responses."""

    def compare(
        self,
        po_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
    ) -> list[ParameterComparisonResult]:
        if po_number == "PO-1001":
            return [
                ParameterComparisonResult(
                    parameter_name=k,
                    excel_value=v,
                    invoice_value=v,
                    status="MATCH",
                    comment="",
                )
                for k, v in excel_params.items()
            ]

        # PO-1002: Tax Amount missing, Total Amount mismatched
        results: list[ParameterComparisonResult] = []
        for k, v in excel_params.items():
            if k == "Tax Amount":
                results.append(
                    ParameterComparisonResult(
                        parameter_name=k,
                        excel_value=v,
                        invoice_value=None,
                        status="MISSING",
                        comment="Missing: Tax Amount not found in Tax Invoice.",
                    )
                )
            elif k == "Total Amount":
                results.append(
                    ParameterComparisonResult(
                        parameter_name=k,
                        excel_value=v,
                        invoice_value="2000",
                        status="MISMATCH",
                        comment=f"Mismatch: Excel='{v}' vs Invoice='2000'",
                    )
                )
            else:
                results.append(
                    ParameterComparisonResult(
                        parameter_name=k,
                        excel_value=v,
                        invoice_value=v,
                        status="MATCH",
                        comment="",
                    )
                )
        return results


def _build_test_excel() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["PO Number", "Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"])
    ws.append(["PO-1001", "INV-1001", "2026-11-10", "Alpha Corp", "180", "1180"])
    ws.append(["PO-1002", "INV-1002", "2026-11-12", "Beta Ltd", "300", "2300"])
    ws.append(["PO-9999", "INV-9999", "2026-11-15", "Missing PO", "100", "1100"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_pipeline_colors_and_comments(tmp_path: Path) -> None:
    # Create Drive folders for PO-1001 and PO-1002 (PO-9999 intentionally absent)
    (tmp_path / "PO-1001").mkdir()
    (tmp_path / "PO-1001" / "Tax Invoice.pdf").write_bytes(b"%PDF-1.4 dummy")
    (tmp_path / "PO-1002").mkdir()
    (tmp_path / "PO-1002" / "Tax_Invoice_1002.pdf").write_bytes(b"%PDF-1.4 dummy")

    drive = LocalDriveConnector(tmp_path)
    excel_bytes = _build_test_excel()
    params = ["Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"]

    result = run_matching_pipeline(
        excel_bytes=excel_bytes,
        po_column="PO Number",
        parameter_columns=params,
        drive=drive,
        ocr_engine=StubOcrEngine(),
        comparator=StubComparator(),
    )

    assert result.total_rows == 3
    assert result.matched_count == 1
    assert result.red_count == 1
    assert result.yellow_count == 1

    # Inspect annotated Excel output
    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    ws = out_wb["Sheet1"]

    # Row 2 (PO-1001): All Green, no error comments
    for col in range(1, 7):
        assert ws.cell(row=2, column=col).fill.start_color.rgb.endswith(ExcelColors.GREEN)
        assert ws.cell(row=2, column=col).comment is None

    # Row 3 (PO-1002): Columns 2,3,4 Green; Columns 5 (Tax Amount) & 6 (Total Amount) Red + Comments
    for col in (2, 3, 4):
        assert ws.cell(row=3, column=col).fill.start_color.rgb.endswith(ExcelColors.GREEN)
    assert ws.cell(row=3, column=5).fill.start_color.rgb.endswith(ExcelColors.RED)
    assert "Missing" in ws.cell(row=3, column=5).comment.text
    assert ws.cell(row=3, column=6).fill.start_color.rgb.endswith(ExcelColors.RED)
    assert "Mismatch" in ws.cell(row=3, column=6).comment.text

    # Row 4 (PO-9999): PO cell (col 1) Yellow + Comment
    assert ws.cell(row=4, column=1).fill.start_color.rgb.endswith(ExcelColors.YELLOW)
    assert "not found" in ws.cell(row=4, column=1).comment.text.lower()


def test_uncached_date_formula_and_total_row_skip() -> None:
    from datetime import datetime
    from src.excel_processor import read_excel_rows

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["PO Number", "Month of Purchase", "Invoice Date"])
    ws.append(["SAMPLE-PO-001", "=DATE(YEAR(C2),MONTH(C2),1)", datetime(2026, 4, 10)])
    ws["B2"].number_format = "mmm-yy"
    ws["C2"].number_format = r"dd\-mmm\-yy"
    ws.append(["TOTAL", None, None])

    buf = io.BytesIO()
    wb.save(buf)

    rows, _ = read_excel_rows(buf.getvalue(), "PO Number", ["Month of Purchase", "Invoice Date"])
    assert len(rows) == 1
    assert rows[0].po_number == "SAMPLE-PO-001"
    assert rows[0].parameters["Month of Purchase"] == "Apr-26"
    assert rows[0].parameters["Invoice Date"] == "10-Apr-26"


def test_duplicate_po_number_flagged(tmp_path: Path) -> None:
    (tmp_path / "PO-1001").mkdir()
    (tmp_path / "PO-1001" / "Tax Invoice.pdf").write_bytes(b"%PDF-1.4 dummy")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["PO Number", "Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"])
    ws.append(["PO-1001", "INV-1001", "2026-11-10", "Alpha Corp", "180", "1180"])
    ws.append(["PO-1001", "INV-1001", "2026-11-10", "Alpha Corp", "180", "1180"])
    buf = io.BytesIO()
    wb.save(buf)

    result = run_matching_pipeline(
        excel_bytes=buf.getvalue(),
        po_column="PO Number",
        parameter_columns=["Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"],
        drive=LocalDriveConnector(tmp_path),
        ocr_engine=StubOcrEngine(),
        comparator=StubComparator(),
    )

    assert result.total_rows == 2
    assert result.matched_count == 1
    assert result.duplicate_count == 1
    assert result.summaries[1].overall_status == "DUPLICATE_PO"
    assert "duplicate po number" in result.summaries[1].details.lower()

    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    out_ws = out_wb["Sheet1"]
    assert out_ws.cell(row=3, column=1).fill.start_color.rgb.endswith(ExcelColors.YELLOW)
    assert "duplicate po number" in out_ws.cell(row=3, column=1).comment.text.lower()


def test_reupload_skips_green_and_borders_fixed_po(tmp_path: Path) -> None:
    (tmp_path / "PO-1001").mkdir()
    (tmp_path / "PO-1001" / "Tax Invoice.pdf").write_bytes(b"%PDF-1.4 dummy")
    (tmp_path / "PO-1002").mkdir()
    (tmp_path / "PO-1002" / "Tax Invoice.pdf").write_bytes(b"%PDF-1.4 dummy")

    # Build an already-annotated workbook: Row 2 (PO-1001) is Green, Row 3 (PO-1002) had Red on col 6
    from openpyxl.comments import Comment
    from openpyxl.styles import PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["PO Number", "Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"])
    ws.append(["PO-1001", "INV-1001", "2026-11-10", "Alpha Corp", "180", "1180"])
    ws.append(["PO-1002", "INV-1002", "2026-11-12", "Beta Ltd", "100", "2000"])

    green_fill = PatternFill(start_color=ExcelColors.GREEN, end_color=ExcelColors.GREEN, fill_type="solid")
    red_fill = PatternFill(start_color=ExcelColors.RED, end_color=ExcelColors.RED, fill_type="solid")
    for c in range(1, 7):
        ws.cell(row=2, column=c).fill = green_fill
    for c in range(2, 6):
        ws.cell(row=3, column=c).fill = green_fill
    ws.cell(row=3, column=6).fill = red_fill
    ws.cell(row=3, column=6).comment = Comment("Old mismatch", "PO Matcher AI")

    buf = io.BytesIO()
    wb.save(buf)

    class CountingOcr:
        def __init__(self) -> None:
            self.calls: list[str] = []

        def extract_text(self, file_path: Path) -> str:
            self.calls.append(str(file_path))
            return "TAX INVOICE\nInvoice Number: INV-1002"

    class AllMatchComparator:
        def compare(self, po_number: str, excel_params: dict[str, str], invoice_ocr_text: str):
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]

    ocr = CountingOcr()
    result = run_matching_pipeline(
        excel_bytes=buf.getvalue(),
        po_column="PO Number",
        parameter_columns=["Invoice Number", "Invoice Date", "Vendor Name", "Tax Amount", "Total Amount"],
        drive=LocalDriveConnector(tmp_path),
        ocr_engine=ocr,
        comparator=AllMatchComparator(),
    )

    # Row 2 (PO-1001) was skipped; only Row 3 (PO-1002) triggered OCR
    assert len(ocr.calls) == 1
    assert "PO-1002" in ocr.calls[0]
    assert result.matched_count == 2

    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    out_ws = out_wb["Sheet1"]
    # PO-1002 entire row now has Green fill, dark-green medium border, and "Mismatch corrected" comment on PO
    assert result.summaries[1].overall_status == "FIXED_MATCHED"
    for c in range(1, 7):
        assert out_ws.cell(row=3, column=c).fill.start_color.rgb.endswith(ExcelColors.GREEN)
        assert out_ws.cell(row=3, column=c).border.left.style == "medium"
        assert out_ws.cell(row=3, column=c).border.left.color.rgb.endswith("006100")
    assert "corrected" in out_ws.cell(row=3, column=1).comment.text.lower()
    # Old Red comment on col 6 was cleared
    assert out_ws.cell(row=3, column=6).comment is None


def test_month_purchase_orders_random_filename_and_hsn_parts(tmp_path: Path) -> None:
    # Drive structure: <root>/April/Purchase Orders/PO-3001/<random filenames>
    po_dir = tmp_path / "April" / "Purchase Orders" / "PO-3001"
    po_dir.mkdir(parents=True)
    (po_dir / "po_copy_88.pdf").write_bytes(b"%PDF-1.4 dummy")
    (po_dir / "weighbridge_slip.pdf").write_bytes(b"%PDF-1.4 dummy")
    (po_dir / "doc_random_991.pdf").write_bytes(b"%PDF-1.4 dummy")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = ["Month", "PO Number", "HSN", "Invoice Number", "Material", "Quantity", "Rate"]
    ws.append(headers)
    ws.append(["April", "PO-3001", "85491900", "INV-3001", "Black Mass", "500", "750"])
    ws.append(["April", "PO-3001", "76020010", "INV-3001", "Aluminium Scrap", "200", "210"])
    ws.append(["April", "PO-3001", "76020010", "INV-3001", "Aluminium Scrap", "200", "210"])
    buf = io.BytesIO()
    wb.save(buf)

    class RandomFilesOcr:
        def extract_text(self, file_path: Path) -> str:
            if file_path.name == "po_copy_88.pdf":
                return "PURCHASE ORDER\nPO-3001"
            if file_path.name == "weighbridge_slip.pdf":
                return "WEIGHBRIDGE SLIP\nGross Weight: 700 Kg"
            if file_path.name == "doc_random_991.pdf":
                return "TAX INVOICE\nInvoice Number: INV-3001\nHSN 85491900 Black Mass\nHSN 76020010 Aluminium Scrap"
            return ""

    class HsnComparator:
        def __init__(self) -> None:
            self.seen_hsns: list[str | None] = []

        def compare(self, po_number: str, excel_params: dict[str, str], invoice_ocr_text: str, hsn_code: str | None = None):
            self.seen_hsns.append(hsn_code)
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]

    comp = HsnComparator()
    result = run_matching_pipeline(
        excel_bytes=buf.getvalue(),
        po_column="PO Number",
        parameter_columns=["Invoice Number", "Material", "Quantity", "Rate"],
        drive=LocalDriveConnector(tmp_path),
        ocr_engine=RandomFilesOcr(),
        comparator=comp,
        month_column="Month",
        hsn_column="HSN",
    )

    assert result.total_rows == 3
    assert result.matched_count == 2
    assert result.duplicate_count == 1
    assert comp.seen_hsns == ["85491900", "76020010"]
    assert result.summaries[0].po_number == "PO-3001 (Part A)"
    assert result.summaries[0].invoice_file == "doc_random_991.pdf"
    assert result.summaries[1].po_number == "PO-3001 (Part B)"
    assert result.summaries[1].invoice_file == "doc_random_991.pdf"
    assert result.summaries[2].overall_status == "DUPLICATE_PO"


def test_title_banner_row_skipped_for_header_detection() -> None:
    from src.excel_processor import read_excel_headers, read_excel_rows

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PO_Tax_Invoice_Master"
    ws.append(["MINIMINES CLEANTECH SOLUTIONS PVT. LTD. - PO & TAX INVOICE REGISTER"])
    ws.merge_cells("A1:E1")
    ws.append([])
    ws.append(["Month", "PO Number", "HSN", "Invoice Number", "Vendor Name"])
    ws.append(["April", "PO-4001", "85491900", "INV-4001", "Alpha Corp"])

    buf = io.BytesIO()
    wb.save(buf)

    headers, sheet = read_excel_headers(buf.getvalue())
    assert sheet == "PO_Tax_Invoice_Master"
    assert headers == ["Month", "PO Number", "HSN", "Invoice Number", "Vendor Name"]

    rows, _ = read_excel_rows(buf.getvalue(), "PO Number", ["Month", "HSN", "Invoice Number", "Vendor Name"])
    assert len(rows) == 1
    assert rows[0].row_index == 4
    assert rows[0].po_number == "PO-4001"
    assert rows[0].parameters["Month"] == "April"


def test_display_only_columns_uncolored_and_po_copy_ignored(tmp_path: Path) -> None:
    po_dir = tmp_path / "April" / "Purchase Orders" / "PO-5001"
    po_dir.mkdir(parents=True)
    (po_dir / "PO-5001.pdf").write_bytes(b"%PDF-1.4 dummy po")
    (po_dir / "RE_CAPS_011.pdf").write_bytes(b"%PDF-1.4 dummy inv")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["PO Number", "Month of Purchase", "Invoice Number", "Invoice Date", "Vendor", "QTY in (Kg)", "Purpose"])
    ws.append(["PO-5001", "April", "RECAPUP/011", "2026-07-15", "RE CAP SYSTEM", "49", "Testing"])
    buf = io.BytesIO()
    wb.save(buf)

    class MultiPageOcr:
        def extract_text(self, file_path: Path) -> str:
            if file_path.name == "PO-5001.pdf":
                return "PURCHASE ORDER\nPO-5001"
            return "Page 1 PO\n\n---\n\nPage 2 Eway\n\n---\n\nTAX INVOICE\nInvoice No: RECAPUP/011\nQty: 49"

    class AllMatchComparator:
        def compare(self, po_number: str, excel_params: dict[str, str], invoice_ocr_text: str):
            assert "Purpose" not in excel_params
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]

    result = run_matching_pipeline(
        excel_bytes=buf.getvalue(),
        po_column="PO Number",
        parameter_columns=["Month of Purchase", "Invoice Number", "Invoice Date", "Vendor", "QTY in (Kg)"],
        drive=LocalDriveConnector(tmp_path),
        ocr_engine=MultiPageOcr(),
        comparator=AllMatchComparator(),
        month_column="Month of Purchase",
        display_only_columns=["Purpose"],
    )

    assert result.matched_count == 1
    assert result.summaries[0].invoice_file == "RE_CAPS_011.pdf"
    assert result.summaries[0].parameter_display["Purpose"] == "Testing"
    assert "Purpose" not in (result.summaries[0].parameter_statuses or {})

    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    out_ws = out_wb["Sheet1"]
    # Purpose (col 7) must have NO fill color
    assert out_ws.cell(row=2, column=7).fill.fill_type is None
