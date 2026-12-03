"""OCR engine using Chandra 2 OCR (datalab-to/chandra-ocr-2) with PDF rendering."""

from __future__ import annotations

from pathlib import Path
from typing import Protocol
from PIL import Image


class OcrEngine(Protocol):
    """Abstract OCR interface returning extracted markdown/text for an invoice."""

    def extract_text(self, file_path: Path) -> str:
        """Extract structured text/markdown from a PDF or image file."""
        ...


def _pdf_to_images(pdf_path: Path, dpi: int = 200) -> list[Image.Image]:
    """Render each page of a PDF into a PIL Image using PyMuPDF."""
    import pymupdf

    images: list[Image.Image] = []
    with pymupdf.open(pdf_path) as doc:
        for page in doc:
            pix = page.get_pixmap(dpi=dpi)
            mode = "RGBA" if pix.alpha else "RGB"
            img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
            if img.mode != "RGB":
                img = img.convert("RGB")
            images.append(img)
    return images


def _load_images(file_path: Path) -> list[Image.Image]:
    """Load an invoice (PDF or image) as a list of RGB PIL Images."""
    if file_path.suffix.lower() == ".pdf":
        return _pdf_to_images(file_path)
    img = Image.open(file_path)
    if img.mode != "RGB":
        img = img.convert("RGB")
    return [img]


class Chandra2OcrEngine:
    """Chandra 2 OCR wrapper supporting chandra-ocr (hf / vllm) and PyMuPDF text fallback."""

    _manager_cache: dict[str, object] = {}

    def __init__(
        self,
        method: str = "hf",
        model_id: str = "datalab-to/chandra-ocr-2",
        gemini_api_key: str = "",
        gemini_model: str = "gemini-3.5-flash-lite",
    ) -> None:
        self.method = method.lower().strip()
        self.model_id = model_id
        self.gemini_api_key = gemini_api_key
        self.gemini_model = gemini_model

    def extract_text(self, file_path: Path) -> str:
        """Extract markdown/text from a Tax Invoice using the configured OCR backend."""
        if self.method == "pymupdf_fallback":
            return self._extract_with_pymupdf(file_path)

        images = _load_images(file_path)
        if not images:
            return ""

        if self.method in ("hf", "vllm"):
            return self._extract_with_chandra_manager(images, self.method)
        if self.method == "gemini_vision":
            return self._extract_with_gemini_vision(images)
        if self.method == "transformers":
            return self._extract_with_transformers(images)

        raise ValueError(
            f"Unsupported CHANDRA_OCR_METHOD '{self.method}'. "
            "Use 'hf', 'vllm', 'gemini_vision', 'transformers', or 'pymupdf_fallback'."
        )

    def _extract_with_gemini_vision(self, images: list[Image.Image]) -> str:
        """Extract structured Markdown from scanned invoice images using Gemini Vision."""
        if not self.gemini_api_key:
            raise ValueError("GEMINI_API_KEY is required for 'gemini_vision' OCR mode.")
        from google import genai
        from src.gemini_utils import generate_with_retry_and_fallback

        client = genai.Client(api_key=self.gemini_api_key)
        prompt = (
            "Extract all text, tables, headers, and key-value fields from this tax invoice image "
            "into clean Markdown. Preserve exact numbers, dates, PO numbers, GST/tax values, and totals."
        )
        pages_text: list[str] = []
        for img in images:
            resp = generate_with_retry_and_fallback(
                client=client,
                primary_model=self.gemini_model,
                contents=[prompt, img],
            )
            if resp.text:
                pages_text.append(resp.text.strip())
        return "\n\n---\n\n".join(pages_text)

    def _extract_with_chandra_manager(self, images: list[Image.Image], method: str) -> str:
        try:
            from chandra.model import InferenceManager
            from chandra.model.schema import BatchInputItem
        except ImportError as exc:
            raise ImportError(
                f"Chandra 2 OCR ('{method}' mode) requires 'chandra-ocr'. "
                "Install with: pip install \"chandra-ocr[hf]\""
            ) from exc

        if method not in self._manager_cache:
            self._manager_cache[method] = InferenceManager(method=method)

        manager = self._manager_cache[method]
        batch = [BatchInputItem(image=img, prompt_type="ocr_layout") for img in images]
        results = manager.generate(batch)
        return "\n\n---\n\n".join(r.markdown for r in results if getattr(r, "markdown", ""))

    def _extract_with_transformers(self, images: list[Image.Image]) -> str:
        import torch
        from transformers import AutoModelForImageTextToText, AutoProcessor

        processor = AutoProcessor.from_pretrained(self.model_id)
        dtype = torch.bfloat16 if torch.cuda.is_available() else torch.float32
        model = AutoModelForImageTextToText.from_pretrained(
            self.model_id,
            torch_dtype=dtype,
            device_map="auto" if torch.cuda.is_available() else None,
        )

        pages_text: list[str] = []
        for img in images:
            messages = [
                {
                    "role": "user",
                    "content": [
                        {"type": "image", "image": img},
                        {
                            "type": "text",
                            "text": "Extract all text, tables, and key-value fields from this tax invoice in Markdown.",
                        },
                    ],
                }
            ]
            prompt = processor.apply_chat_template(messages, tokenize=False, add_generation_prompt=True)
            inputs = processor(text=[prompt], images=[img], return_tensors="pt").to(model.device)
            generated_ids = model.generate(**inputs, max_new_tokens=2048)
            trimmed = generated_ids[:, inputs["input_ids"].shape[1] :]
            output_text = processor.batch_decode(trimmed, skip_special_tokens=True)[0]
            pages_text.append(output_text.strip())
        return "\n\n---\n\n".join(pages_text)

    @staticmethod
    def _extract_with_pymupdf(file_path: Path) -> str:
        """Fast digital-PDF text extraction fallback for local testing without GPU/weights."""
        if file_path.suffix.lower() != ".pdf":
            raise RuntimeError(
                "pymupdf_fallback only supports digital PDFs. Use 'hf', 'vllm', or 'transformers' for images."
            )
        import pymupdf

        with pymupdf.open(file_path) as doc:
            return "\n\n---\n\n".join(page.get_text("text") for page in doc).strip()
