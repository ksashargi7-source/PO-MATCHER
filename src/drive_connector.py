"""Drive connector for locating PO folders and Tax Invoice files."""

from __future__ import annotations

import calendar
from datetime import datetime
import io
import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Protocol


@dataclass
class InvoiceLookupResult:
    """Result of looking up a PO folder and its candidate invoice files in the Drive."""

    po_number: str
    po_folder_found: bool
    invoice_found: bool
    invoice_path: Path | None = None
    invoice_name: str | None = None
    error_reason: str | None = None
    candidate_files: list[tuple[str, Path]] = field(default_factory=list)


class DriveConnector(Protocol):
    """Abstract interface for PO folder / Tax Invoice lookup."""

    def find_tax_invoice(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        """Locate the PO folder and the Tax Invoice file inside it."""
        ...

    def list_po_files(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        """Locate the PO folder (via Month -> Purchase Orders -> PO Number) and return all supported files."""
        ...


def _normalize_name(value: str) -> str:
    """Normalize folder/file names for resilient matching."""
    return " ".join(value.strip().lower().split())


def _month_search_terms(month_val: str) -> tuple[str, str, str]:
    """Return (full_name, abbr_name, two_digit) in lowercase for an Excel Month cell value."""
    s = str(month_val).strip()
    if not s:
        return "", "", ""

    # Try full/abbr month names directly (e.g., 'April', 'Apr', 'Apr-26', 'April 2026')
    low = s.lower()
    for m_num in range(1, 13):
        full = calendar.month_name[m_num].lower()
        abbr = calendar.month_abbr[m_num].lower()
        if re.search(rf"\b{full}\b", low) or re.search(rf"\b{abbr}\b", low):
            return full, abbr, f"{m_num:02d}"

    # Try parsing numeric date formats (e.g., '2026-04-01', '01/04/2026', '04-2026')
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%Y", "%m-%Y", "%Y-%m"):
        try:
            dt = datetime.strptime(s, fmt)
            return (
                calendar.month_name[dt.month].lower(),
                calendar.month_abbr[dt.month].lower(),
                f"{dt.month:02d}",
            )
        except ValueError:
            continue

    # Pure numeric month 1..12
    if re.fullmatch(r"0?[1-9]|1[0-2]", s):
        m_num = int(s)
        return (
            calendar.month_name[m_num].lower(),
            calendar.month_abbr[m_num].lower(),
            f"{m_num:02d}",
        )

    return low, low[:3], ""


def _match_month_folder_name(folder_name: str, month_val: str) -> int:
    """Return match priority (higher = better, 0 = no match) for a Drive folder name vs Excel Month."""
    norm_f = _normalize_name(folder_name)
    norm_m = _normalize_name(month_val)
    if not norm_m:
        return 0
    if norm_f == norm_m:
        return 100

    full, abbr, num2 = _month_search_terms(month_val)
    if full and norm_f == full:
        return 95
    if full and re.search(rf"\b{re.escape(full)}\b", norm_f):
        return 85
    if abbr and norm_f == abbr:
        return 80
    if abbr and re.search(rf"\b{re.escape(abbr)}\b", norm_f):
        return 70
    if num2 and re.match(rf"^{num2}(?:\b|[\s._-])", norm_f):
        return 60
    return 0


def _is_purchase_orders_folder(folder_name: str) -> bool:
    norm = _normalize_name(folder_name)
    return norm in ("purchase orders", "purchase order", "po", "pos")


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

    def _resolve_po_folder(self, po_clean: str, month: str | None = None) -> tuple[Path | None, str | None]:
        """Navigate root -> [Month -> Purchase Orders] -> PO Number folder."""
        if month is not None and str(month).strip():
            month_clean = str(month).strip()
            month_candidates = [
                ( _match_month_folder_name(e.name, month_clean), e )
                for e in self.root_path.iterdir()
                if e.is_dir()
            ]
            month_candidates = [(score, e) for score, e in month_candidates if score > 0]
            if not month_candidates:
                return None, f"Month folder '{month_clean}' not found in Drive."
            month_folder = max(month_candidates, key=lambda x: x[0])[1]

            po_root = next(
                (e for e in month_folder.iterdir() if e.is_dir() and _is_purchase_orders_folder(e.name)),
                None,
            )
            if po_root is None:
                return None, f"'Purchase Orders' folder not found inside Month folder '{month_folder.name}'."

            po_folder = next(
                (e for e in po_root.iterdir() if e.is_dir() and _normalize_name(e.name) == _normalize_name(po_clean)),
                None,
            )
            if po_folder is None:
                return None, f"PO folder '{po_clean}' not found inside '{month_folder.name}/{po_root.name}'."
            return po_folder, None

        if self._folder_index is None:
            self._folder_index = self._build_folder_index()
        po_folder = self._folder_index.get(_normalize_name(po_clean))
        if po_folder is not None:
            return po_folder, None

        # Search across all <Month>/<Purchase Orders>/<PO> folders when no month is specified
        for m_dir in sorted([e for e in self.root_path.iterdir() if e.is_dir()], key=lambda p: p.name.lower()):
            po_root = next(
                (e for e in m_dir.iterdir() if e.is_dir() and _is_purchase_orders_folder(e.name)),
                None,
            )
            if po_root is None:
                continue
            po_folder = next(
                (e for e in po_root.iterdir() if e.is_dir() and _normalize_name(e.name) == _normalize_name(po_clean)),
                None,
            )
            if po_folder is not None:
                return po_folder, None

        return None, f"PO folder '{po_clean}' not found in Drive."

    def list_po_files(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        """Locate the PO folder (via Month -> Purchase Orders -> PO Number) and return all supported files."""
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

        po_folder, err = self._resolve_po_folder(po_clean, month=month)
        if po_folder is None:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason=err,
            )

        supported = sorted(
            [
                f
                for f in po_folder.iterdir()
                if f.is_file() and f.name.lower().endswith(self.supported_extensions)
            ],
            key=lambda p: p.name.lower(),
        )
        if not supported:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=True,
                invoice_found=False,
                error_reason=f"No PDF or image files found inside PO folder '{po_folder.name}'.",
            )

        return InvoiceLookupResult(
            po_number=po_clean,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=supported[0],
            invoice_name=supported[0].name,
            candidate_files=[(f.name, f) for f in supported],
        )

    def find_tax_invoice(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        res = self.list_po_files(po_number, month=month)
        if not res.po_folder_found or not res.candidate_files:
            return res

        files = [p for _, p in res.candidate_files]
        tax_invoices = [f for f in files if _is_tax_invoice_filename(f.name, self.supported_extensions)]
        if not tax_invoices:
            tax_invoices = [f for f in files if _is_any_invoice_filename(f.name, self.supported_extensions)]
        if not tax_invoices:
            tax_invoices = files

        selected = sorted(tax_invoices, key=lambda p: p.name.lower())[0]
        return InvoiceLookupResult(
            po_number=res.po_number,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=selected,
            invoice_name=selected.name,
            candidate_files=res.candidate_files,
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
        self._folders_cache: dict[str, list[dict]] = {}
        self._files_cache: dict[str, list[dict]] = {}
        self._download_cache: dict[str, Path] = {}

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

    def _list_subfolders(self, parent_id: str) -> list[dict]:
        if parent_id in self._folders_cache:
            return self._folders_cache[parent_id]
        service = self._get_service()
        query = (
            f"'{parent_id}' in parents and "
            "mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        )
        folders: list[dict] = []
        page_token: str | None = None
        while True:
            resp = (
                service.files()
                .list(
                    q=query,
                    fields="nextPageToken, files(id, name)",
                    pageSize=1000,
                    pageToken=page_token,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                .execute()
            )
            folders.extend(resp.get("files", []))
            page_token = resp.get("nextPageToken")
            if not page_token:
                break
        self._folders_cache[parent_id] = folders
        return folders

    def _list_child_files(self, parent_id: str) -> list[dict]:
        if parent_id in self._files_cache:
            return self._files_cache[parent_id]
        service = self._get_service()
        query = (
            f"'{parent_id}' in parents and "
            "mimeType != 'application/vnd.google-apps.folder' and trashed = false"
        )
        resp = (
            service.files()
            .list(
                q=query,
                fields="files(id, name)",
                pageSize=200,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        files = resp.get("files", [])
        self._files_cache[parent_id] = files
        return files

    def _download_file(self, file_id: str, filename: str, prefix: str) -> Path:
        if file_id in self._download_cache and self._download_cache[file_id].exists():
            return self._download_cache[file_id]
        service = self._get_service()
        from googleapiclient.http import MediaIoBaseDownload

        safe_prefix = re.sub(r"[^A-Za-z0-9_.-]+", "_", prefix)
        local_dest = self._temp_dir / f"{safe_prefix}_{file_id}_{filename}"
        request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
        with io.FileIO(local_dest, "wb") as fh:
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                _, done = downloader.next_chunk()
        self._download_cache[file_id] = local_dest
        return local_dest

    def _resolve_po_folder(self, po_clean: str, month: str | None = None) -> tuple[dict | None, str | None]:
        if month is not None and str(month).strip():
            month_clean = str(month).strip()
            root_folders = self._list_subfolders(self.root_folder_id)
            month_candidates = [
                (_match_month_folder_name(f["name"], month_clean), f)
                for f in root_folders
            ]
            month_candidates = [(s, f) for s, f in month_candidates if s > 0]
            if not month_candidates:
                return None, f"Month folder '{month_clean}' not found in Google Drive."
            month_folder = max(month_candidates, key=lambda x: x[0])[1]

            month_subfolders = self._list_subfolders(month_folder["id"])
            po_root = next(
                (f for f in month_subfolders if _is_purchase_orders_folder(f["name"])),
                None,
            )
            if po_root is None:
                return None, f"'Purchase Orders' folder not found inside Google Drive folder '{month_folder['name']}'."

            po_folders = self._list_subfolders(po_root["id"])
            target_folder = next(
                (f for f in po_folders if _normalize_name(f["name"]) == _normalize_name(po_clean)),
                None,
            )
            if target_folder is None:
                return None, f"PO folder '{po_clean}' not found inside '{month_folder['name']}/{po_root['name']}'."
            return target_folder, None

        folders = self._list_subfolders(self.root_folder_id)
        target_folder = next(
            (f for f in folders if _normalize_name(f["name"]) == _normalize_name(po_clean)),
            None,
        )
        if target_folder is not None:
            return target_folder, None

        for m_dir in folders:
            month_subfolders = self._list_subfolders(m_dir["id"])
            po_root = next(
                (f for f in month_subfolders if _is_purchase_orders_folder(f["name"])),
                None,
            )
            if po_root is None:
                continue
            po_folders = self._list_subfolders(po_root["id"])
            target_folder = next(
                (f for f in po_folders if _normalize_name(f["name"]) == _normalize_name(po_clean)),
                None,
            )
            if target_folder is not None:
                return target_folder, None

        return None, f"PO folder '{po_clean}' not found in Google Drive."

    def list_po_files(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        """Locate the PO folder (via Month -> Purchase Orders -> PO Number) and download all supported files."""
        po_clean = str(po_number).strip()
        if not po_clean:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason="PO number is empty in Excel.",
            )

        target_folder, err = self._resolve_po_folder(po_clean, month=month)
        if target_folder is None:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=False,
                invoice_found=False,
                error_reason=err,
            )

        files = self._list_child_files(target_folder["id"])
        supported = sorted(
            [f for f in files if f["name"].lower().endswith(self.supported_extensions)],
            key=lambda f: f["name"].lower(),
        )
        if not supported:
            return InvoiceLookupResult(
                po_number=po_clean,
                po_folder_found=True,
                invoice_found=False,
                error_reason=f"No PDF or image files found inside Google Drive folder '{target_folder['name']}'.",
            )

        candidate_files: list[tuple[str, Path]] = []
        for f in supported:
            local_path = self._download_file(f["id"], f["name"], po_clean)
            candidate_files.append((f["name"], local_path))

        return InvoiceLookupResult(
            po_number=po_clean,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=candidate_files[0][1],
            invoice_name=candidate_files[0][0],
            candidate_files=candidate_files,
        )

    def find_tax_invoice(self, po_number: str, month: str | None = None) -> InvoiceLookupResult:
        res = self.list_po_files(po_number, month=month)
        if not res.po_folder_found or not res.candidate_files:
            return res

        candidates = [
            (name, path)
            for name, path in res.candidate_files
            if _is_tax_invoice_filename(name, self.supported_extensions)
        ]
        if not candidates:
            candidates = [
                (name, path)
                for name, path in res.candidate_files
                if _is_any_invoice_filename(name, self.supported_extensions)
            ]
        if not candidates:
            candidates = res.candidate_files

        selected_name, selected_path = sorted(candidates, key=lambda x: x[0].lower())[0]
        return InvoiceLookupResult(
            po_number=res.po_number,
            po_folder_found=True,
            invoice_found=True,
            invoice_path=selected_path,
            invoice_name=selected_name,
            candidate_files=res.candidate_files,
        )
