"""Generate matching Tax Invoice PDFs for SAMPLE-PO-020..050 and upload to Google Drive."""

from __future__ import annotations

from pathlib import Path
import io
import sys

from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
import pymupdf

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR))

from src.config import AppConfig
from src.excel_processor import read_excel_headers, read_excel_rows


VENDOR_META = {
    "Sample Vendor A": ("Sector A-11, Test Industrial Area", "Karnataka - 000000", "29XXXXX0001X1ZX", "Karnataka, Code: 29"),
    "Sample Vendor B": ("Plot B-22, Test Industrial Area", "Tamil Nadu - 000000", "33XXXXX0002X1ZX", "Tamil Nadu, Code: 33"),
    "Sample Vendor C": ("Unit C-33, Test Industrial Area", "Maharashtra - 000000", "27XXXXX0003X1ZX", "Maharashtra, Code: 27"),
    "Sample Vendor D": ("Block D-44, Test Industrial Area", "Gujarat - 000000", "24XXXXX0004X1ZX", "Gujarat, Code: 24"),
    "Sample Vendor E": ("Plot E-00, Test Industrial Area", "Karnataka - 000000", "29XXXXX0005X1ZX", "Karnataka, Code: 29"),
}


def _build_invoice_pdf_bytes(
    po_number: str,
    month_of_purchase: str,
    invoice_date: str,
    invoice_number: str,
    vendor: str,
    purchase_category: str,
    qty_kg: float,
    total_with_gst: float,
) -> bytes:
    """Create a clean A4 Tax Invoice PDF matching the d:\\Data_matching\\tax_invoice format."""
    taxable = round(total_with_gst / 1.18, 2)
    rate = round(taxable / qty_kg, 2) if qty_kg else 0.0
    gst_total = round(total_with_gst - taxable, 2)
    tcs = round(total_with_gst * 0.02, 2)
    grand_total = round(total_with_gst + tcs, 2)
    is_local = "local" in purchase_category.lower()

    addr1, addr2, gstin, state_line = VENDOR_META.get(
        vendor,
        ("Plot 00, Test Industrial Area", "Karnataka - 000000", "29XXXXX0000X1ZX", "Karnataka, Code: 29"),
    )

    doc = pymupdf.open()
    page = doc.new_page(width=595.28, height=841.89)

    def txt(x: float, y: float, s: str, size: float = 10, bold: bool = False) -> None:
        font = "helv" if not bold else "hebo"
        page.insert_text((x, y), s, fontsize=size, fontname=font)

    txt(40, 35, "SAMPLE FOR SOFTWARE TESTING - NOT A VALID TAX INVOICE - NO GOODS OR PAYMENT", 8)
    txt(245, 62, "TAX INVOICE", 15, bold=True)

    # Outer header box
    page.draw_rect(pymupdf.Rect(40, 75, 555, 200), width=0.8)
    page.draw_line((300, 75), (300, 200), width=0.8)

    # Left: Vendor
    txt(48, 94, vendor, 11, bold=True)
    txt(48, 110, addr1, 9.5)
    txt(48, 125, addr2, 9.5)
    txt(48, 140, f"GSTIN (dummy): {gstin}", 9.5)
    txt(48, 155, f"State: {state_line}", 9.5)

    # Right: Invoice Metadata
    txt(310, 94, f"Invoice No.: {invoice_number}", 10, bold=True)
    txt(310, 112, f"Invoice Date: {invoice_date}", 10, bold=True)
    txt(310, 130, f"Buyer's Order (PO) No.: {po_number}", 10, bold=True)
    txt(310, 148, f"Month of Purchase: {month_of_purchase}", 9.5)
    txt(310, 165, "Purpose: Production", 9.5)
    txt(310, 182, f"Purchase Category: {purchase_category}", 9.5)

    # Buyer / Consignee box
    page.draw_rect(pymupdf.Rect(40, 205, 555, 295), width=0.8)
    page.draw_line((300, 205), (300, 295), width=0.8)
    for x_off, heading in ((48, "Buyer (Bill to)"), (310, "Consignee (Ship to)")):
        txt(x_off, 222, heading, 10, bold=True)
        txt(x_off, 238, "Sample Buyer Private Limited", 9.5)
        txt(x_off, 252, "Unit 00, Demo Industrial Area", 9.5)
        txt(x_off, 266, "Karnataka - 000000", 9.5)
        txt(x_off, 280, "GSTIN (dummy): 29XXXXX9999X1ZX | State: Karnataka (29)", 8.5)

    # Line items table
    page.draw_rect(pymupdf.Rect(40, 308, 555, 540), width=0.8)
    page.draw_line((40, 332), (555, 332), width=0.8)
    txt(48, 324, "Sl", 9.5, bold=True)
    txt(78, 324, "Description of Goods", 9.5, bold=True)
    txt(250, 324, "HSN/SAC", 9.5, bold=True)
    txt(325, 324, "Quantity (Kg)", 9.5, bold=True)
    txt(408, 324, "Rate (Rs./Kg)", 9.5, bold=True)
    txt(485, 324, "Amount (Rs.)", 9.5, bold=True)

    txt(48, 354, "1", 9.5)
    txt(78, 354, "Black Mass", 9.5, bold=True)
    txt(250, 354, "85491900", 9.5)
    txt(325, 354, f"{qty_kg:,.2f}", 9.5)
    txt(408, 354, f"{rate:,.2f}", 9.5)
    txt(485, 354, f"{taxable:,.2f}", 9.5)

    y = 390
    txt(78, y, "Taxable Value", 9.5)
    txt(485, y, f"{taxable:,.2f}", 9.5)
    y += 22

    if is_local:
        half_gst = round(gst_total / 2, 2)
        other_half = round(gst_total - half_gst, 2)
        txt(78, y, "CGST @ 9%", 9.5)
        txt(485, y, f"{half_gst:,.2f}", 9.5)
        y += 20
        txt(78, y, "SGST @ 9%", 9.5)
        txt(485, y, f"{other_half:,.2f}", 9.5)
        y += 22
    else:
        txt(78, y, "IGST @ 18%", 9.5)
        txt(485, y, f"{gst_total:,.2f}", 9.5)
        y += 22

    txt(78, y, "Total Value with GST", 10, bold=True)
    txt(485, y, f"{total_with_gst:,.2f}", 10, bold=True)
    y += 22

    txt(78, y, "TCS on scrap @ 2%", 9.5)
    txt(485, y, f"{tcs:,.2f}", 9.5)
    y += 24

    txt(78, y, "Grand Total", 10, bold=True)
    txt(325, y, f"{qty_kg:,.2f}", 10, bold=True)
    txt(470, y, f"Rs. {grand_total:,.2f}", 10, bold=True)

    # Footer declaration
    txt(40, 575, "Declaration: This is fictitious data created for testing. It records no real sale.", 9)
    txt(410, 575, f"For {vendor}", 9.5, bold=True)
    txt(410, 610, "Authorised Signatory: (not signed - sample)", 8.5)
    txt(40, 810, "SAMPLE FOR SOFTWARE TESTING - NOT A VALID TAX INVOICE - NO GOODS OR PAYMENT", 8)

    return doc.tobytes()


def main() -> None:
    excel_path = Path(r"C:\Users\hp\Downloads\Scrap_Purchase_Register_Sample_50.xlsx")
    excel_bytes = excel_path.read_bytes()
    headers, sheet = read_excel_headers(excel_bytes)
    param_cols = [h for h in headers if h != "PO Number"]
    rows, _ = read_excel_rows(excel_bytes, "PO Number", param_cols, sheet)

    target_rows = [
        r for r in rows
        if r.po_number.startswith("SAMPLE-PO-") and int(r.po_number.split("-")[-1]) >= 20
    ]

    local_folders_dir = ROOT_DIR / "generated_po_folders"
    local_folders_dir.mkdir(parents=True, exist_ok=True)
    local_out_dir = ROOT_DIR / "tax_invoice"
    local_out_dir.mkdir(parents=True, exist_ok=True)

    # Generate SAMPLE-PO-020..050 folders + Tax Invoice PDFs locally

    for row in target_rows:
        po_num = row.po_number
        num_int = int(po_num.split("-")[-1])
        pdf_name = f"tax_invoice_{num_int}.pdf"
        pdf_bytes = _build_invoice_pdf_bytes(
            po_number=po_num,
            month_of_purchase=row.parameters["Month of Purchase"],
            invoice_date=row.parameters["Invoice Date"],
            invoice_number=row.parameters["Invoice Number"],
            vendor=row.parameters["Vendor"],
            purchase_category=row.parameters["Purchase Category"],
            qty_kg=float(row.parameters["QTY in (Kg)"]),
            total_with_gst=float(row.parameters["Total Value with GST (Rs.)"]),
        )
        (local_out_dir / pdf_name).write_bytes(pdf_bytes)
        po_dir = local_folders_dir / po_num
        po_dir.mkdir(parents=True, exist_ok=True)
        (po_dir / pdf_name).write_bytes(pdf_bytes)
        print(f"OK: {po_dir / pdf_name}")


if __name__ == "__main__":
    main()
