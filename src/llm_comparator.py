"""LLM parameter extraction and comparison using gemini-2.5-flash-lite."""

from __future__ import annotations

from typing import Literal, Protocol
from pydantic import BaseModel, Field


class ParameterComparisonResult(BaseModel):
    """Comparison outcome for a single Excel parameter against the Tax Invoice."""

    parameter_name: str = Field(description="Exact parameter/column name from Excel.")
    excel_value: str = Field(description="Expected value from the Excel sheet.")
    invoice_value: str | None = Field(
        default=None,
        description="Value found in the Tax Invoice OCR text, or null if not present.",
    )
    status: Literal["MATCH", "MISMATCH", "MISSING"] = Field(
        description=(
            "MATCH if semantically equal (ignoring minor date/currency formatting differences); "
            "MISMATCH if present in invoice with a different value; "
            "MISSING if missing in Excel or not found in the Tax Invoice."
        )
    )
    comment: str = Field(
        default="",
        description="Clear explanation of what is wrong when status is MISMATCH or MISSING; empty if MATCH.",
    )


class InvoiceComparisonResponse(BaseModel):
    """Structured comparison response across all target parameters."""

    results: list[ParameterComparisonResult]


class InvoiceComparator(Protocol):
    """Abstract comparator interface."""

    def compare(
        self,
        po_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        """Compare Excel parameter values against extracted Tax Invoice text."""
        ...


class GeminiInvoiceComparator:
    """Uses gemini-3.5-flash-lite via google-genai to compare Excel parameters against OCR text."""

    def __init__(self, api_key: str, model: str = "gemini-3.5-flash-lite") -> None:
        if not api_key:
            raise ValueError("GEMINI_API_KEY is required for GeminiInvoiceComparator.")
        from google import genai

        self._client = genai.Client(api_key=api_key)
        self._model = model

    @staticmethod
    def _build_prompt(
        po_number: str,
        excel_params: dict[str, str],
        invoice_section: str,
        hsn_code: str | None = None,
    ) -> str:
        params_block = "\n".join(
            f"- {name}: {val if val != '' else '<EMPTY IN EXCEL>'}"
            for name, val in excel_params.items()
        )
        hsn_instruction = (
            f"Target Line-Item HSN/SAC Code (PRIMARY KEY): {hsn_code}\n"
            "IMPORTANT: If this Tax Invoice contains multiple line items/products, you MUST use HSN/SAC Code "
            f"'{hsn_code}' as the PRIMARY KEY to identify the target line item row in the invoice table. "
            "Compare Quantity, Rate, Material/Item, Taxable Value, and line-item values ONLY from the row matching "
            f"HSN/SAC '{hsn_code}' — do NOT use any other HSN row on the invoice.\n\n"
            if hsn_code
            else "\n"
        )
        return (
            "You are a precise financial document auditor.\n"
            f"PO Number: {po_number}\n"
            f"{hsn_instruction}"
            "Compare the following parameters from the Excel sheet against the Tax Invoice.\n"
            "Rules:\n"
            "1. Return one result per parameter using the exact same parameter_name.\n"
            "2. Match parameters semantically by meaning, not just exact label:\n"
            "   - 'Vendor' / 'Supplier' matches the vendor/seller name on the invoice.\n"
            "   - 'QTY in (Kg)' / 'Qty' matches 'Quantity (Kg)' or 'Quantity'.\n"
            "   - 'TCS' / 'TCS Amount' matches 'TCS on scrap @ 2%', 'TCS @ ...', or any TCS tax line.\n"
            "   - 'CGST' / 'SGST' / 'IGST' / 'Taxable Value' / 'Grand Total' match their corresponding invoice lines "
            "(even if the invoice adds '@ 9%' or 'Rs.').\n"
            "3. Mark status as MATCH if the invoice value matches the Excel value "
            "(treat equivalent formats like '01/11/2026' vs '2026-11-01', '1,847,795.60' / '18,47,795.60' vs '1847795.6', "
            "'Rs. 22,24,006.79' vs '2224006.79', or minor whitespace/casing/unit differences like '500 kg' vs '500' as MATCH).\n"
            "4. Special rule for month/period parameters (e.g., 'Month of Purchase', 'Month', 'Billing Month'): "
            "If the invoice has a Month field, use it; otherwise derive the month and year from the Invoice Date "
            "and mark MATCH if it corresponds to the Excel month (e.g., 'May-26', 'May 2026', 'May', '05-2026', "
            "or '2026-05-01' for an invoice dated '19-May-26'). Only mark MISMATCH if the month/year differs.\n"
            "5. Mark status as MISMATCH if the parameter exists in the invoice but has a different value, "
            "and write a concise comment (e.g., \"Mismatch: Excel='12500.00' vs Invoice='12000.00'\").\n"
            "6. For all numeric values (amounts, quantities, rates, taxes), format invoice_value and comment numbers "
            "as a plain full number with a full stop '.' for decimals and NO commas or currency symbols "
            "(e.g., '1433966.66' instead of 'Rs. 1,433,966.66').\n"
            "7. Mark status as MISSING if the value is empty in Excel OR cannot be found/derived in the Tax Invoice, "
            "and write a concise comment explaining what is missing.\n"
            "8. If MATCH, leave comment empty.\n\n"
            f"Excel Parameters:\n{params_block}\n\n"
            f"{invoice_section}"
        )

    def _run_comparison(self, contents: object) -> list[ParameterComparisonResult]:
        from google.genai import types
        from src.gemini_utils import generate_with_retry_and_fallback

        response = generate_with_retry_and_fallback(
            client=self._client,
            primary_model=self._model,
            contents=contents,
            config=types.GenerateContentConfig(
                temperature=0.0,
                response_mime_type="application/json",
                response_schema=InvoiceComparisonResponse,
            ),
        )
        parsed = response.parsed
        if parsed is None:
            parsed = InvoiceComparisonResponse.model_validate_json(response.text)
        return parsed.results

    def compare(
        self,
        po_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        prompt = self._build_prompt(
            po_number=po_number,
            excel_params=excel_params,
            invoice_section=f"Tax Invoice OCR Text:\n{invoice_ocr_text}",
            hsn_code=hsn_code,
        )
        return self._run_comparison(prompt)

    def compare_images(
        self,
        po_number: str,
        excel_params: dict[str, str],
        images: list[object],
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        """Directly compare Excel parameters against scanned Tax Invoice page images in one call."""
        prompt = self._build_prompt(
            po_number=po_number,
            excel_params=excel_params,
            invoice_section="Read the attached Tax Invoice page image(s) carefully and compare all parameters.",
            hsn_code=hsn_code,
        )
        return self._run_comparison([prompt, *images])
