"""Create sample Drive folders, Tax Invoice PDFs, and an input Excel file for testing."""

from __future__ import annotations

from pathlib import Path
import openpyxl
import pymupdf


def _create_pdf_invoice(dest: Path, lines: list[str]) -> None:
    """Create a simple digital PDF Tax Invoice using PyMuPDF."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page()
    y = 60
    for line in lines:
        page.insert_text((50, y), line, fontsize=12)
        y += 22
    doc.save(dest)
    doc.close()


def main() -> None:
    base = Path(__file__).resolve().parent.parent
    drive_root = base / "sample_drive"
    drive_root.mkdir(parents=True, exist_ok=True)

    # 1. PO-1001: All 5 parameters match
    _create_pdf_invoice(
        drive_root / "PO-1001" / "Tax Invoice.pdf",
        [
            "TAX INVOICE",
            "PO Number: PO-1001",
            "Invoice Number: INV-2026-001",
            "Invoice Date: 2026-11-15",
            "Vendor Name: Acme Supplies Pvt Ltd",
            "Tax Amount: 1800.00",
            "Total Amount: 11800.00",
        ],
    )

    # 2. PO-1002: Total Amount mismatch + Tax Amount missing on invoice
    _create_pdf_invoice(
        drive_root / "PO-1002" / "Tax_Invoice_PO1002.pdf",
        [
            "TAX INVOICE",
            "PO Number: PO-1002",
            "Invoice Number: INV-2026-002",
            "Invoice Date: 2026-11-18",
            "Vendor Name: Zenith Traders",
            "Total Amount: 5500.00",
        ],
    )

    # 3. PO-1003: Intentionally NOT created in sample_drive (triggers Yellow)

    # Create sample input Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PO_Matching"
    headers = [
        "PO Number",
        "Invoice Number",
        "Invoice Date",
        "Vendor Name",
        "Tax Amount",
        "Total Amount",
    ]
    ws.append(headers)
    ws.append(["PO-1001", "INV-2026-001", "2026-11-15", "Acme Supplies Pvt Ltd", "1800.00", "11800.00"])
    ws.append(["PO-1002", "INV-2026-002", "2026-11-18", "Zenith Traders", "900.00", "5900.00"])
    ws.append(["PO-1003", "INV-2026-003", "2026-11-20", "Nova Corp", "450.00", "2950.00"])

    excel_path = base / "sample_input.xlsx"
    wb.save(excel_path)
    print(f"Created sample Drive at: {drive_root}")
    print(f"Created sample Excel at: {excel_path}")


if __name__ == "__main__":
    main()
