"""Application configuration and Excel styling constants."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from dotenv import load_dotenv

load_dotenv()


@dataclass(frozen=True)
class ExcelColors:
    """Hex fill colors (ARGB without #) for Excel cell annotations."""

    GREEN: str = "C6EFCE"   # All parameters matched
    RED: str = "FFC7CE"     # Specific parameter mismatched or missing
    YELLOW: str = "FFEB9C"  # PO folder or Tax Invoice missing in Drive


@dataclass
class AppConfig:
    """Runtime configuration for the PO & Tax Invoice matching pipeline."""

    gemini_api_key: str = field(default_factory=lambda: os.getenv("GEMINI_API_KEY", ""))
    gemini_model: str = field(default_factory=lambda: os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"))

    drive_mode: str = field(default_factory=lambda: os.getenv("DRIVE_MODE", "local"))
    drive_root_path: str = field(default_factory=lambda: os.getenv("DRIVE_ROOT_PATH", "./sample_drive"))
    google_service_account_file: str = field(
        default_factory=lambda: os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "")
    )
    google_drive_root_folder_id: str = field(
        default_factory=lambda: os.getenv("GOOGLE_DRIVE_ROOT_FOLDER_ID", "")
    )

    chandra_ocr_method: str = field(default_factory=lambda: os.getenv("CHANDRA_OCR_METHOD", "hf"))
    chandra_model_id: str = field(
        default_factory=lambda: os.getenv("CHANDRA_MODEL_ID", "datalab-to/chandra-ocr-2")
    )
    backup_ocr_url: str = field(
        default_factory=lambda: os.getenv("BACKUP_OCR_URL", "https://ocr.m-mines.in/ocr")
    )

    database_url: str = field(default_factory=lambda: os.getenv("DATABASE_URL", "sqlite:///./po_matching.db"))

    supported_invoice_extensions: tuple[str, ...] = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff")
    comment_author: str = "PO Matcher AI"
