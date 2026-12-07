"""Enterprise UI for PO & Tax Invoice Data Matching."""

from __future__ import annotations

import json
from pathlib import Path
import re
import tempfile
import threading
import time

import pandas as pd
import streamlit as st

from src.config import AppConfig
from src.database import DatabaseStore
from src.drive_connector import GoogleDriveConnector, LocalDriveConnector
from src.excel_processor import read_excel_headers
from src.llm_comparator import GeminiInvoiceComparator
from src.ocr_engine import Chandra2OcrEngine
from src.pipeline import run_matching_pipeline

st.set_page_config(
    page_title="PO-Invoice Auditor",
    page_icon="📑",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Industry-grade styling: hide left sidebar, remove "Press Enter to apply", polish cards & tables
st.markdown(
    """
    <style>
        /* Completely remove left sidebar and its toggle button */
        [data-testid="stSidebar"],
        [data-testid="stSidebarCollapsedControl"] {
            display: none !important;
        }
        /* Remove "Press Enter to apply" / "Press Enter to submit" hints on all inputs */
        [data-testid="InputInstructions"] {
            display: none !important;
        }
        /* Hide default Streamlit menu/footer/deploy clutter */
        #MainMenu, footer, [data-testid="stAppDeployButton"] {
            display: none !important;
        }
        header[data-testid="stHeader"] {
            background: transparent !important;
        }
        /* Clean neutral slate background + crisp dark text */
        .stApp {
            background: #f1f5f9 !important;
            color: #18181b !important;
        }
        .stApp h1, .stApp h2, .stApp h3, .stApp p, .stApp label,
        [data-testid="stWidgetLabel"] p,
        [data-testid="stMetricLabel"] p,
        [data-testid="stMetricValue"] {
            color: #18181b !important;
        }
        .app-header h1 {
            margin: 0;
            font-size: 1.6rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            color: #ffffff !important;
        }
        .app-header p {
            margin: 0.3rem 0 0 0;
            font-size: 0.92rem;
            color: #d4d4d8 !important;
        }
        .block-container {
            padding-top: 1.75rem;
            padding-bottom: 2.5rem;
            max-width: 1240px;
        }
        .app-header {
            background: linear-gradient(135deg, #18181b 0%, #27272a 100%);
            color: #fafafa;
            padding: 1.35rem 1.65rem;
            border-radius: 12px;
            margin-bottom: 1.25rem;
            border: 1px solid #3f3f46;
            border-bottom: 3px solid #0f766e;
            box-shadow: 0 6px 18px -4px rgba(24, 24, 27, 0.16);
        }
        .login-card {
            background: #ffffff;
            border: 1px solid #e4e4e7;
            border-top: 4px solid #0f766e;
            border-radius: 14px;
            padding: 1.85rem 2rem 1.4rem 2rem;
            box-shadow: 0 12px 28px -6px rgba(24, 24, 27, 0.08);
            margin-top: 2.5rem;
            margin-bottom: 0.75rem;
        }
        .login-title {
            font-size: 1.45rem;
            font-weight: 700;
            color: #18181b;
            margin-bottom: 0.25rem;
        }
        .login-sub {
            font-size: 0.88rem;
            color: #71717a;
            margin-bottom: 0.25rem;
        }
        /* Primary & secondary buttons in muted corporate teal / charcoal */
        button[kind="primary"] {
            background: linear-gradient(135deg, #0f766e 0%, #0d9488 100%) !important;
            border: 1px solid #0f766e !important;
            color: #ffffff !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            transition: all 0.18s ease !important;
            box-shadow: 0 2px 6px rgba(15, 118, 110, 0.2) !important;
        }
        button[kind="primary"]:hover {
            background: linear-gradient(135deg, #115e59 0%, #0f766e 100%) !important;
            transform: translateY(-1px);
            box-shadow: 0 6px 14px rgba(15, 118, 110, 0.25) !important;
        }
        button[kind="secondary"] {
            background-color: #ffffff !important;
            border: 1px solid #d4d4d8 !important;
            color: #18181b !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            transition: all 0.18s ease !important;
        }
        button[kind="secondary"]:hover {
            border-color: #0f766e !important;
            color: #0f766e !important;
            background-color: #f8fafc !important;
        }
        /* Clean interactive tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
            border-bottom: 1px solid #d4d4d8;
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 8px 8px 0 0;
            padding: 0.55rem 1.15rem;
            font-weight: 600;
            color: #52525b;
            transition: all 0.15s ease;
        }
        .stTabs [data-baseweb="tab"]:hover {
            color: #0f766e;
            background-color: rgba(255, 255, 255, 0.7);
        }
        .stTabs [aria-selected="true"] {
            color: #0f766e !important;
            background-color: #ffffff !important;
        }
        /* Interactive file uploader dropzone */
        [data-testid="stFileUploader"] section {
            background-color: #ffffff;
            border: 1.5px dashed #cbd5e1;
            border-radius: 12px;
            transition: all 0.2s ease;
        }
        [data-testid="stFileUploader"] section:hover {
            border-color: #0f766e;
            background-color: #f8fafc;
            box-shadow: 0 4px 14px rgba(15, 118, 110, 0.08);
        }
        /* Cohesive soft teal/slate multiselect tags */
        span[data-baseweb="tag"] {
            background-color: #f0fdfa !important;
            color: #115e59 !important;
            border: 1px solid #99f6e4 !important;
            border-radius: 6px !important;
            font-weight: 500 !important;
        }
        span[data-baseweb="tag"] svg {
            fill: #115e59 !important;
        }
        /* Crisp input focus ring */
        [data-baseweb="input"] > div,
        [data-baseweb="select"] > div {
            background-color: #ffffff !important;
            border-radius: 8px !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease !important;
        }
        [data-baseweb="input"] > div:focus-within,
        [data-baseweb="select"] > div:focus-within {
            border-color: #0f766e !important;
            box-shadow: 0 0 0 2px rgba(15, 118, 110, 0.15) !important;
        }
        /* KPI Metric cards with interactive hover */
        div[data-testid="stMetric"] {
            background: #ffffff;
            border: 1px solid #e4e4e7;
            border-left: 4px solid #0f766e;
            border-radius: 10px;
            padding: 0.9rem 1.05rem;
            box-shadow: 0 2px 6px rgba(24, 24, 27, 0.04);
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }
        div[data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 14px rgba(24, 24, 27, 0.08);
        }
    </style>
    """,
    unsafe_allow_html=True,
)

config = AppConfig()


def _extract_drive_folder_id(raw: str) -> str:
    """Extract a Google Drive folder ID from a full Drive URL or return the trimmed ID."""
    val = raw.strip()
    if not val:
        return ""
    match = re.search(r"/folders/([a-zA-Z0-9_-]+)", val)
    if match:
        return match.group(1)
    match_id = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", val)
    if match_id:
        return match_id.group(1)
    return val


@st.cache_data(ttl=60, show_spinner=False)
def _load_db_settings_cached(db_url: str) -> dict[str, str]:
    """Fetch persisted admin settings with 60s cache to keep UI clicks instant."""
    return DatabaseStore(db_url).get_settings()


@st.cache_data(show_spinner=False)
def _cached_read_excel_headers(excel_bytes: bytes) -> tuple[list[str], str]:
    """Cache Excel header detection so dropdown clicks do not re-parse the workbook."""
    return read_excel_headers(excel_bytes)


def _apply_db_settings(cfg: AppConfig) -> None:
    """Overlay persisted admin settings from the database onto AppConfig."""
    if not cfg.database_url:
        return
    try:
        saved = _load_db_settings_cached(cfg.database_url)
    except Exception:
        return

    if saved.get("GEMINI_API_KEY"):
        cfg.gemini_api_key = saved["GEMINI_API_KEY"]
    if saved.get("GEMINI_MODEL"):
        cfg.gemini_model = saved["GEMINI_MODEL"]
    if saved.get("DRIVE_MODE"):
        cfg.drive_mode = saved["DRIVE_MODE"]
    if saved.get("DRIVE_ROOT_PATH"):
        cfg.drive_root_path = saved["DRIVE_ROOT_PATH"]
    if saved.get("GOOGLE_DRIVE_ROOT_FOLDER_ID"):
        cfg.google_drive_root_folder_id = _extract_drive_folder_id(saved["GOOGLE_DRIVE_ROOT_FOLDER_ID"])
    sa_json = saved.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if sa_json:
        sa_path = Path(tempfile.gettempdir()) / "po_matcher_service_account.json"
        sa_path.write_text(sa_json, encoding="utf-8")
        cfg.google_service_account_file = str(sa_path)


_apply_db_settings(config)

if "auth_user" not in st.session_state:
    st.session_state["auth_user"] = None
if "auth_role" not in st.session_state:
    st.session_state["auth_role"] = None
if "audit_job" not in st.session_state:
    st.session_state["audit_job"] = None
if "drive_folders_cache" not in st.session_state:
    st.session_state["drive_folders_cache"] = None


def _render_login_gate() -> None:
    """Render a centered enterprise sign-in card."""
    if st.session_state["auth_user"]:
        return

    _, center_col, _ = st.columns([1.2, 1.3, 1.2])
    with center_col:
        st.markdown(
            """
            <div class="login-card">
                <div class="login-title">PO-Invoice Auditor</div>
                <div class="login-sub">Sign in to access automated PO &amp; Tax Invoice verification</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.form("login_form", clear_on_submit=False):
            username = st.text_input(
                "Username",
                key="login_username",
                placeholder="Enter your username",
                autocomplete="username",
            )
            password = st.text_input(
                "Password",
                type="password",
                key="login_password",
                placeholder="Enter your password",
                autocomplete="current-password",
            )
            submitted = st.form_submit_button("Sign In", type="primary", width="stretch")

        if submitted:
            if not config.database_url:
                st.error("Database connection (`DATABASE_URL`) is not configured.")
            else:
                try:
                    db_store = DatabaseStore(config.database_url)
                    auth_result = db_store.authenticate_user(username, password)
                    if auth_result is not None:
                        st.session_state["auth_user"], st.session_state["auth_role"] = auth_result
                        st.rerun()
                    else:
                        st.error("Invalid username or password.")
                except Exception as exc:
                    st.error(f"Authentication error: {exc}")

    st.stop()


_render_login_gate()

# Runtime configuration stays purely backend (.env) and is never exposed in the UI
hdr_left, hdr_right = st.columns([5.2, 1])
with hdr_left:
    st.markdown(
        """
        <div class="app-header">
            <h1>PO-Invoice Auditor</h1>
            <p>Automated Purchase Order &amp; Tax Invoice Reconciliation</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
with hdr_right:
    st.write("")
    if st.button("Sign Out", width="stretch"):
        st.session_state["auth_user"] = None
        st.session_state["auth_role"] = None
        st.rerun()

tab_audit, tab_drive, tab_users = st.tabs(["Run Audit", "Drive Explorer", "Admin & Users"])

# ---------------------------------------------------------------------------
# TAB 1: RUN AUDIT
# ---------------------------------------------------------------------------
with tab_audit:
    uploaded_file = st.file_uploader(
        "Step 1 — Upload Input Excel Workbook (.xlsx)",
        type=["xlsx"],
        help="Upload the Excel sheet containing PO Numbers and your 5 comparison parameters.",
    )

    if uploaded_file is not None:
        excel_bytes = uploaded_file.getvalue()
        headers, sheet_name = _cached_read_excel_headers(excel_bytes)

        if not headers:
            st.error("No column headers found in the first row of the uploaded Excel file.")
        else:
            st.success(f"Loaded **{uploaded_file.name}**")

            month_col_area, _ = st.columns([1.6, 2.4])
            with month_col_area:
                month_names = [
                    "April",
                    "May",
                    "June",
                    "July",
                    "August",
                    "September",
                    "October",
                    "November",
                    "December",
                    "January",
                    "February",
                    "March",
                ]
                selected_drive_months = st.multiselect(
                    "Month Name (Drive Folder — unselect all to fetch & match all data)",
                    options=month_names,
                    default=[],
                    help="Select specific month(s) to check, or leave empty (no month selected) to fetch and match all data across all months.",
                )
            month_column = next((h for h in headers if "month" in h.lower()), None)

            col1, col2, col3 = st.columns([1, 1, 2])
            with col1:
                default_po_idx = next(
                    (i for i, h in enumerate(headers) if "po" in h.lower()),
                    0,
                )
                po_column = st.selectbox(
                    "Step 2 — PO Number (Key)",
                    options=headers,
                    index=default_po_idx,
                )

            with col2:
                hsn_options = ["(None)"] + [h for h in headers if h != po_column]
                default_hsn_idx = next(
                    (i for i, h in enumerate(hsn_options) if "hsn" in h.lower() or "sac" in h.lower()),
                    0,
                )
                selected_hsn = st.selectbox(
                    "HSN Code (Primary Key for Multi-Item)",
                    options=hsn_options,
                    index=default_hsn_idx,
                    help="When a PO/Tax Invoice has multiple items, HSN Code is used as the primary key to match each item (Part A, Part B, ...) and detect duplicates.",
                )
                hsn_column = None if selected_hsn == "(None)" else selected_hsn

            with col3:
                remaining_cols = [h for h in headers if h != po_column]

                def _is_default_5_param(col_name: str) -> bool:
                    low = col_name.lower()
                    return (
                        ("invoice" in low and ("no" in low or "num" in low or "date" in low))
                        or ("vendor" in low or "supplier" in low)
                        or ("qty" in low or "quantity" in low)
                        or ("month" in low)
                    )

                default_5_params = [h for h in remaining_cols if _is_default_5_param(h)] or remaining_cols[:5]
                parameter_columns = st.multiselect(
                    "Step 3 — Parameters to Compare (Default: 5 Core Parameters)",
                    options=remaining_cols,
                    default=default_5_params,
                )
                display_only_columns = [h for h in remaining_cols if h not in parameter_columns]

            job = st.session_state.get("audit_job")
            is_running = bool(job and job.get("running"))

            run_clicked = st.button(
                "Run Verification Pipeline",
                type="primary",
                disabled=(not parameter_columns) or is_running,
            )

            if run_clicked:
                if not config.gemini_api_key:
                    st.error("Service configuration error: Gemini API key is not configured.")
                else:
                    if config.drive_mode == "local":
                        drive = LocalDriveConnector(
                            root_path=Path(config.drive_root_path),
                            supported_extensions=config.supported_invoice_extensions,
                        )
                    else:
                        drive = GoogleDriveConnector(
                            root_folder_id=config.google_drive_root_folder_id,
                            service_account_file=config.google_service_account_file,
                            supported_extensions=config.supported_invoice_extensions,
                        )

                    ocr_engine = Chandra2OcrEngine(
                        method=config.chandra_ocr_method,
                        model_id=config.chandra_model_id,
                        gemini_api_key=config.gemini_api_key,
                        gemini_model=config.gemini_model,
                        backup_ocr_url=config.backup_ocr_url,
                    )
                    comparator = GeminiInvoiceComparator(
                        api_key=config.gemini_api_key,
                        model=config.gemini_model,
                    )

                    now_ts = time.monotonic()
                    job_state: dict[str, object] = {
                        "running": True,
                        "current": 0,
                        "total": 1,
                        "started_at": now_ts,
                        "phase_started_at": now_ts,
                        "finished_at": None,
                        "message": "Initializing verification...",
                        "result": None,
                        "error": None,
                        "parameter_columns": list(parameter_columns),
                        "display_columns": list(remaining_cols),
                        "output_name": f"{Path(uploaded_file.name).stem}_matched.xlsx",
                        "original_filename": uploaded_file.name,
                    }
                    st.session_state["audit_job"] = job_state

                    def _run_in_background() -> None:
                        try:
                            def on_progress(current: int, total: int, message: str) -> None:
                                norm_total = max(total, 1)
                                prev_curr = int(job_state.get("current", 0))
                                prev_tot = int(job_state.get("total", 1))
                                if norm_total != prev_tot or current < prev_curr:
                                    job_state["phase_started_at"] = time.monotonic()
                                job_state["current"] = current
                                job_state["total"] = norm_total
                                job_state["message"] = message

                            res = run_matching_pipeline(
                                excel_bytes=excel_bytes,
                                po_column=po_column,
                                parameter_columns=list(parameter_columns),
                                drive=drive,
                                ocr_engine=ocr_engine,
                                comparator=comparator,
                                month_column=month_column,
                                selected_months=list(selected_drive_months),
                                hsn_column=hsn_column,
                                display_only_columns=list(display_only_columns),
                                sheet_name=sheet_name,
                                comment_author=config.comment_author,
                                progress_callback=on_progress,
                            )
                            job_state["result"] = res

                            if config.database_url:
                                try:
                                    db_store = DatabaseStore(config.database_url)
                                    db_store.save_run(
                                        original_filename=str(job_state["original_filename"]),
                                        output_filename=str(job_state["output_name"]),
                                        total_rows=res.total_rows,
                                        matched_count=res.matched_count,
                                        red_count=res.red_count,
                                        yellow_count=res.yellow_count,
                                        output_excel=res.annotated_excel_bytes,
                                    )
                                except Exception:
                                    pass
                        except Exception as exc:
                            job_state["error"] = str(exc)
                        finally:
                            job_state["finished_at"] = time.monotonic()
                            job_state["running"] = False

                    threading.Thread(target=_run_in_background, daemon=True).start()
                    st.rerun()

    @st.fragment(run_every=1)
    def _render_audit_status_and_results() -> None:
        job = st.session_state.get("audit_job")
        if not job:
            return

        def _fmt_duration(seconds: float) -> str:
            secs = max(0, int(round(seconds)))
            mins, rem = divmod(secs, 60)
            if mins >= 60:
                hrs, mins = divmod(mins, 60)
                return f"{hrs}h {mins}m {rem}s"
            if mins > 0:
                return f"{mins}m {rem}s"
            return f"{rem}s"

        if job.get("running"):
            curr = int(job.get("current", 0))
            tot = max(int(job.get("total", 1)), 1)
            msg = str(job.get("message", "Auditing PO folders and Tax Invoices..."))
            started_at = float(job.get("started_at") or time.monotonic())
            phase_started_at = float(job.get("phase_started_at") or started_at)
            total_elapsed = time.monotonic() - started_at
            phase_elapsed = time.monotonic() - phase_started_at
            if curr >= 1 and tot > curr:
                eta_seconds = (phase_elapsed / curr) * (tot - curr)
                eta_label = f" · Elapsed: {_fmt_duration(total_elapsed)} · Est. remaining: ~{_fmt_duration(eta_seconds)}"
            else:
                eta_label = f" · Elapsed: {_fmt_duration(total_elapsed)} · Estimating time..."
            st.progress(min(curr / tot, 1.0), text=f"{msg}{eta_label}")
            st.info("Verification is running in the background. You can safely switch tabs without stopping it.")
            return

        if job.get("error"):
            st.error(f"Verification failed: {job['error']}")
            return

        result = job.get("result")
        if result is None:
            return

        param_cols: list[str] = list(job.get("parameter_columns") or [])
        display_cols: list[str] = list(job.get("display_columns") or param_cols)
        output_name = str(job.get("output_name") or "matched_output.xlsx")

        st.subheader("Audit Summary")
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Rows", result.total_rows)
        m2.metric("All Matched (Green)", result.matched_count)
        m3.metric("Discrepancies (Red)", result.red_count)
        m4.metric("Missing PO/Invoice (Yellow)", result.yellow_count)
        m5.metric("Duplicate POs (Yellow)", getattr(result, "duplicate_count", 0))

        summary_records = []
        status_lookup: dict[int, dict[str, str]] = {}
        for row_pos, s in enumerate(result.summaries):
            status_lookup[row_pos] = s.parameter_statuses or {}
            rec = {
                "Row": s.row_index,
                "PO Number": s.po_number,
                "Status": s.overall_status,
                "Tax Invoice File": s.invoice_file or "-",
            }
            for p in display_cols:
                rec[p] = (s.parameter_display or {}).get(p, "-")
            rec["Details"] = s.details
            summary_records.append(rec)

        summary_df = pd.DataFrame(summary_records)

        def _style_summary_row(row: pd.Series) -> list[str]:
            styles: list[str] = []
            status = row["Status"]
            row_param_statuses = status_lookup.get(row.name, {})
            for col in row.index:
                if status in ("PO_OR_INVOICE_MISSING", "DUPLICATE_PO"):
                    if col in ("PO Number", "Status"):
                        styles.append("background-color: #FFEB9C; color: #000000;")
                    else:
                        styles.append("")
                elif status == "FIXED_MATCHED":
                    styles.append(
                        "background-color: #A7F3D0; color: #064E3B; font-weight: 600; border-top: 2px solid #047857; border-bottom: 2px solid #047857;"
                    )
                elif status == "MATCHED":
                    if col in ("PO Number", "Status", *param_cols):
                        styles.append("background-color: #C6EFCE; color: #000000;")
                    else:
                        styles.append("")
                else:  # DISCREPANCY
                    if col in param_cols:
                        p_status = row_param_statuses.get(col, "MISSING")
                        if p_status == "MATCH":
                            styles.append("background-color: #C6EFCE; color: #000000;")
                        else:
                            styles.append("background-color: #FFC7CE; color: #000000;")
                    elif col == "Status":
                        styles.append("background-color: #FFC7CE; color: #000000;")
                    else:
                        styles.append("")
            return styles

        styled_df = summary_df.style.apply(_style_summary_row, axis=1)
        st.dataframe(styled_df, width="stretch", hide_index=True)

        st.download_button(
            label="Download Annotated Excel Copy (.xlsx)",
            data=result.annotated_excel_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    _render_audit_status_and_results()

# ---------------------------------------------------------------------------
# TAB 2: DRIVE EXPLORER
# ---------------------------------------------------------------------------
with tab_drive:
    st.subheader("PO Folders in Drive")
    if config.drive_mode == "local":
        root_p = Path(config.drive_root_path)
        if root_p.exists() and root_p.is_dir():
            preview_conn = LocalDriveConnector(
                root_path=root_p,
                supported_extensions=config.supported_invoice_extensions,
            )
            po_dirs = sorted([d for d in root_p.iterdir() if d.is_dir()], key=lambda d: d.name)
            if not po_dirs:
                st.info("No PO subfolders found.")
            else:
                preview_rows = []
                for d in po_dirs:
                    res = preview_conn.find_tax_invoice(d.name)
                    preview_rows.append(
                        {
                            "PO Folder": d.name,
                            "Tax Invoice Found": "Yes" if res.invoice_found else "No",
                            "Matched File": res.invoice_name or (res.error_reason or "-"),
                        }
                    )
                st.dataframe(pd.DataFrame(preview_rows), width="stretch", hide_index=True)
        else:
            st.warning("Drive folder is currently unavailable.")
    else:
        if st.button("Refresh PO Folders", type="primary"):
            try:
                gdrive_preview = GoogleDriveConnector(
                    root_folder_id=config.google_drive_root_folder_id,
                    service_account_file=config.google_service_account_file,
                    supported_extensions=config.supported_invoice_extensions,
                )
                service = gdrive_preview._get_service()
                q = (
                    f"'{config.google_drive_root_folder_id}' in parents and "
                    "mimeType = 'application/vnd.google-apps.folder' and trashed = false"
                )
                resp = service.files().list(q=q, fields="files(id, name)", pageSize=100).execute()
                folders = sorted(resp.get("files", []), key=lambda f: f["name"])
                st.session_state["drive_folders_cache"] = [{"PO Folder": f["name"]} for f in folders]
            except Exception as exc:
                st.error(f"Could not load Drive folders: {exc}")

        cached_folders = st.session_state.get("drive_folders_cache")
        if cached_folders is not None:
            if not cached_folders:
                st.warning("No PO folders found in Drive.")
            else:
                st.dataframe(pd.DataFrame(cached_folders), width="stretch", hide_index=True)
        else:
            st.caption("Click **Refresh PO Folders** to view available Purchase Order folders.")

# ---------------------------------------------------------------------------
# TAB 3: ADMIN & USERS
# ---------------------------------------------------------------------------
with tab_users:
    current_user = st.session_state.get("auth_user") or ""
    current_role = st.session_state.get("auth_role") or "user"

    if not config.database_url:
        st.error("Database connection (`DATABASE_URL`) is not configured.")
    else:
        user_db = DatabaseStore(config.database_url)

        if current_role == "admin":
            st.subheader("API & Drive Integration Settings")
            try:
                saved_settings = user_db.get_settings()
            except Exception:
                saved_settings = {}

            key_configured = bool(config.gemini_api_key)
            sa_raw = saved_settings.get("GOOGLE_SERVICE_ACCOUNT_JSON", "")
            sa_email = ""
            if sa_raw:
                try:
                    sa_email = json.loads(sa_raw).get("client_email", "")
                except Exception:
                    sa_email = ""

            with st.form("admin_integration_settings_form", clear_on_submit=False):
                s_col1, s_col2 = st.columns(2)
                with s_col1:
                    new_gemini_key = st.text_input(
                        "Gemini API Key",
                        type="password",
                        placeholder="Configured — leave blank to keep current key"
                        if key_configured
                        else "AIza...",
                    )
                    new_gemini_model = st.text_input(
                        "Gemini Model",
                        value=config.gemini_model,
                    )
                    drive_options = ["gdrive", "local"]
                    default_drive_idx = (
                        drive_options.index(config.drive_mode)
                        if config.drive_mode in drive_options
                        else 0
                    )
                    new_drive_mode = st.selectbox(
                        "Drive Source Mode",
                        options=drive_options,
                        index=default_drive_idx,
                    )
                    new_drive_folder = st.text_input(
                        "Google Drive Folder Link or ID",
                        value=config.google_drive_root_folder_id,
                        placeholder="https://drive.google.com/drive/folders/... or Folder ID",
                    )
                    new_local_path = st.text_input(
                        "Local Drive Root Path (used when mode is 'local')",
                        value=config.drive_root_path,
                    )

                with s_col2:
                    sa_upload = st.file_uploader(
                        "Upload Service Account JSON (.json)",
                        type=["json"],
                        help="Upload a Google Cloud service account key JSON file.",
                    )
                    sa_paste = st.text_area(
                        "Or Paste Service Account JSON",
                        value="",
                        height=155,
                        placeholder=(
                            f"Currently configured for: {sa_email}\nLeave blank to keep existing JSON."
                            if sa_email
                            else '{\n  "type": "service_account",\n  "client_email": "...",\n  ...\n}'
                        ),
                    )
                    if sa_email:
                        st.caption(f"Active Service Account: `{sa_email}` (share your Drive folder with this email)")

                if st.form_submit_button("Save Integration Settings", type="primary"):
                    updates: dict[str, str] = {
                        "GEMINI_MODEL": new_gemini_model.strip() or "gemini-3.5-flash-lite",
                        "DRIVE_MODE": new_drive_mode,
                        "DRIVE_ROOT_PATH": new_local_path.strip() or "./sample_drive",
                        "GOOGLE_DRIVE_ROOT_FOLDER_ID": _extract_drive_folder_id(new_drive_folder),
                    }
                    if new_gemini_key.strip():
                        updates["GEMINI_API_KEY"] = new_gemini_key.strip()

                    new_sa_json = ""
                    if sa_upload is not None:
                        new_sa_json = sa_upload.getvalue().decode("utf-8")
                    elif sa_paste.strip():
                        new_sa_json = sa_paste.strip()

                    if new_sa_json:
                        try:
                            parsed_sa = json.loads(new_sa_json)
                            if "client_email" not in parsed_sa or "private_key" not in parsed_sa:
                                st.error("Invalid Service Account JSON: missing `client_email` or `private_key`.")
                                st.stop()
                            updates["GOOGLE_SERVICE_ACCOUNT_JSON"] = json.dumps(parsed_sa)
                        except json.JSONDecodeError as exc:
                            st.error(f"Invalid JSON: {exc}")
                            st.stop()

                    user_db.set_settings(updates)
                    _load_db_settings_cached.clear()
                    st.session_state["drive_folders_cache"] = None
                    st.success("Integration settings saved and applied.")
                    st.rerun()

            st.divider()

        st.subheader("Account & User Management")

        col_pw, col_create = st.columns(2)
        with col_pw:
            st.markdown("#### Change My Password")
            with st.form("change_own_password_form", clear_on_submit=True):
                curr_pw = st.text_input("Current Password", type="password")
                new_pw = st.text_input("New Password", type="password")
                confirm_pw = st.text_input("Confirm New Password", type="password")
                if st.form_submit_button("Update My Password", type="primary"):
                    if not curr_pw or not new_pw:
                        st.error("Please fill in all password fields.")
                    elif new_pw != confirm_pw:
                        st.error("New passwords do not match.")
                    elif user_db.authenticate_user(current_user, curr_pw) is None:
                        st.error("Current password is incorrect.")
                    elif user_db.update_password(current_user, new_pw):
                        st.success("Password updated successfully.")
                    else:
                        st.error("Could not update password.")

        with col_create:
            if current_role == "admin":
                st.markdown("#### Create New User")
                with st.form("create_user_form", clear_on_submit=True):
                    new_username = st.text_input("New Username", placeholder="e.g. auditor1")
                    new_user_pw = st.text_input("Initial Password", type="password")
                    new_user_role = st.selectbox("Role", options=["user", "admin"])
                    if st.form_submit_button("Create User", type="primary"):
                        if not new_username.strip() or not new_user_pw:
                            st.error("Username and password are required.")
                        elif user_db.ensure_user(new_username, new_user_pw, role=new_user_role):
                            st.success(f"User `{new_username.strip()}` created ({new_user_role}).")
                        else:
                            st.warning(f"User `{new_username.strip()}` already exists.")
            else:
                st.info("Sign in as an **admin** to create users or reset other accounts.")

        if current_role == "admin":
            st.divider()
            users = user_db.list_users()
            col_list, col_reset = st.columns(2)
            with col_list:
                st.markdown("#### Existing Users")
                if users:
                    st.dataframe(
                        pd.DataFrame(
                            [
                                {
                                    "Username": uname,
                                    "Role": urole,
                                    "Created": created_at.strftime("%Y-%m-%d %H:%M")
                                    if created_at
                                    else "-",
                                }
                                for uname, urole, created_at in users
                            ]
                        ),
                        width="stretch",
                        hide_index=True,
                    )
                else:
                    st.info("No users found.")

            with col_reset:
                st.markdown("#### Reset User Password")
                usernames = [u[0] for u in users]
                if usernames:
                    with st.form("admin_reset_password_form", clear_on_submit=True):
                        target_user = st.selectbox("Select User", options=usernames)
                        reset_pw = st.text_input("New Password", type="password", key="admin_reset_pw")
                        if st.form_submit_button("Reset Password"):
                            if not reset_pw:
                                st.error("New password is required.")
                            elif user_db.update_password(target_user, reset_pw):
                                st.success(f"Password updated for `{target_user}`.")
                            else:
                                st.error("Could not update password.")
