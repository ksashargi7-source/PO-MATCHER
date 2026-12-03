"""Drive connector for locating PO folders and Tax Invoice files."""

from __future__ import annotations

import io
import os
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol


@dataclass
class InvoiceLookupResult:
    """Result of looking up a PO folder and its Tax Invoice in the Drive."""

    po_number: str
    po_folder_found: bool
    invoice_found: bool
    invoice_path: Path | None = None
    invoice_name: str | None = None
    error_reason: str | None = None


class DriveConnector(Protocol):
    """Abstract interface for PO folder / Tax Invoice lookup."""

    def find_tax_invoice(self, po_number: str) -> InvoiceLookupResult:
        """Locate the PO folder and the Tax Invoice file inside it."""
        ...


def _normalize_name(value: str) -> str:
    """Normalize folder/file names for resilient matching."""
    return " ".join(value.strip().lower().split())


def _is_tax_invoice_filename(filename: str, supported_exts: tuple[str, ...]) -> bool:
    """Check if a filename looks like a Tax Invoice with a supported extension."""
    lower = filename.lower()
    if not lower.endswith(supported_exts):
        return False
    return "tax" in lower and "invoice" in lower


def _is_any_invoice_filename(filename: str, supported_exts: tuple[str, ...]) -> bool:
    """Fallback check if no explicit 'tax invoice' file is named, e.g. 'invoice.pdf'."""
    lower = filename.lower()
    return lower.endswith(supported_exts) and "invoice" in lower


class LocalDriveConnector:
    """Looks up PO folders and Tax Invoices on a local or mounted Drive directory."""

    def __init__(
        self,
        root_path: str | Path,
        supported_extensions: tuple[str, ...] = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff"),
    ) -> None:
        self.root_path = Path(root_path)
        self.supported_extensions = supported_extensions
        self._folder_index: dict[str, Path] | None = None

    def _build_folder_index(self) -> dict[str, Path]:
        """Cache top-level PO folders under root_path for fast lookup."""
        if not self.root_path.exists() or not self.root_path.is_dir():
            return {}
        index: dict[str, Path] = {}
        for entry in self.root_path.iterdir():
            if entry.is_dir():
                index[_normalize_name(entry.name)] = entry
        return index

    def refresh(self) -> None:
        """Clear cached folder index."""
        self._folder_index = None

    def find_tax_invoice(self, po_number: str) -> InvoiceLookupResult:
        po_clean = str(po_number).strip()
        if not po_clean:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason="PO number is empty in Excel.",
            )

        if not self.root_path.exists():
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason=f"Drive root folder does not exist: {self.root_path}",
            )

        if self._folder_index is None:
            self._folder_index = self._build_folder_index()

        po_folder = self._folder_index.get(_normalize_name(po_clean))
        if po_folder is None:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason=f"PO folder '{po_clean}' not found in Drive.",
            )

        files = [f for f in po_folder.iterdir() if f.is_file()]
        tax_invoices = [f for f in files if _is_tax_invoice_filename(f.name, self.supported_extensions)]
        if not tax_invoices:
            tax_invoices = [f for f in files if _is_any_invoice_filename(f.name, self.supported_extensions)]

        if not tax_invoices:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=True,
                invoice_found=False,
                error_reason=f"Tax Invoice file not found inside PO folder '{po_folder.name}'.",
            )

        selected = sorted(tax_invoices, key=lambda p: p.name.lower())[0]
        return InvoiceLookupResult(
            po_number=po_clean,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=selected,
            invoice_name=selected.name,
        )


class GoogleDriveConnector:
    """Looks up PO folders and Tax Invoices in Google Drive via google-api-python-client."""

    def __init__(
        self,
        root_folder_id: str,
        service_account_file: str,
        supported_extensions: tuple[str, ...] = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff"),
    ) -> None:
        self.root_folder_id = root_folder_id
        self.service_account_file = service_account_file
        self.supported_extensions = supported_extensions
        self._service = None
        self._temp_dir = Path(tempfile.mkdtemp(prefix="po_gdrive_"))

    def _get_service(self):
        if self._service is not None:
            return self._service
        try:
            from google.oauth2 import service_account
            from googleapiclient.discovery import build
        except ImportError as exc:
            raise ImportError(
                "Google Drive mode requires 'google-api-python-client' and 'google-auth'. "
                "Install them or switch to local/mounted Drive mode."
            ) from exc

        creds = service_account.Credentials.from_service_account_file(
            self.service_account_file,
            scopes=["https://www.googleapis.com/auth/drive.readonly"],
        )
        self._service = build("drive", "v3", credentials=creds)
        return self._service

    def find_tax_invoice(self, po_number: str) -> InvoiceLookupResult:
        po_clean = str(po_number).strip()
        if not po_clean:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason="PO number is empty in Excel.",
            )

        service = self._get_service()
        from googleapiclient.http import MediaIoBaseDownload

        # 1. Find PO folder under root_folder_id
        folder_query = (
            f"'{self.root_folder_id}' in parents and "
            "mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        )
        resp = service.files().list(q=folder_query, fields="files(id, name)", pageSize=1000).execute()
        folders = resp.get("files", [])
        target_folder = next(
            (f for f in folders if _normalize_name(f["name"]) == _normalize_name(po_clean)),
            None,
        )
        if target_folder is None:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason=f"PO folder '{po_clean}' not found in Google Drive.",
            )

        # 2. Find Tax Invoice file inside PO folder
        file_query = (
            f"'{target_folder['id']}' in parents and "
            "mimeType != 'application/vnd.google-apps.folder' and trashed = false"
        )
        file_resp = service.files().list(q=file_query, fields="files(id, name)", pageSize=100).execute()
        files = file_resp.get("files", [])
        candidates = [f for f in files if _is_tax_invoice_filename(f["name"], self.supported_extensions)]
        if not candidates:
            candidates = [f for f in files if _is_any_invoice_filename(f["name"], self.supported_extensions)]

        if not candidates:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=True,
                invoice_found=False,
                error_reason=f"Tax Invoice file not found inside Google Drive folder '{target_folder['name']}'.",
            )

        selected = sorted(candidates, key=lambda f: f["name"].lower())[0]
        local_dest = self._temp_dir / f"{po_clean}_{selected['name']}"
        request = service.files().get_media(fileId=selected["id"])
        with io.FileIO(local_dest, "wb") as fh:
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                _, done = downloader.next_chunk()

        return InvoiceLookupResult(
            po_number=po_clean,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=local_dest,
            invoice_name=selected["name"],
        )
