"""Enterprise UI for PO & Tax Invoice Data Matching."""

from __future__ import annotations

from pathlib import Path
import threading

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

tab_audit, tab_drive = st.tabs(["Run Audit", "Drive Explorer"])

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
        headers, sheet_name = read_excel_headers(excel_bytes)

        if not headers:
            st.error("No column headers found in the first row of the uploaded Excel file.")
        else:
            st.success(
                f"Loaded **{uploaded_file.name}** · Sheet: `{sheet_name}` · {len(headers)} columns detected"
            )

            col1, col2 = st.columns([1, 2])
            with col1:
                default_po_idx = next(
                    (i for i, h in enumerate(headers) if "po" in h.lower()),
                    0,
                )
                po_column = st.selectbox(
                    "Step 2 — PO Number Column",
                    options=headers,
                    index=default_po_idx,
                )

            with col2:
                remaining_cols = [h for h in headers if h != po_column]
                parameter_columns = st.multiselect(
                    "Step 3 — Parameters to Compare",
                    options=remaining_cols,
                    default=remaining_cols,
                )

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
                    )
                    comparator = GeminiInvoiceComparator(
                        api_key=config.gemini_api_key,
                        model=config.gemini_model,
                    )

                    job_state: dict[str, object] = {
                        "running": True,
                        "current": 0,
                        "total": 1,
                        "message": "Initializing verification...",
                        "result": None,
                        "error": None,
                        "parameter_columns": list(parameter_columns),
                        "output_name": f"{Path(uploaded_file.name).stem}_matched.xlsx",
                        "original_filename": uploaded_file.name,
                    }
                    st.session_state["audit_job"] = job_state

                    def _run_in_background() -> None:
                        try:
                            def on_progress(current: int, total: int, message: str) -> None:
                                job_state["current"] = current
                                job_state["total"] = max(total, 1)
                                job_state["message"] = message

                            res = run_matching_pipeline(
                                excel_bytes=excel_bytes,
                                po_column=po_column,
                                parameter_columns=list(parameter_columns),
                                drive=drive,
                                ocr_engine=ocr_engine,
                                comparator=comparator,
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
                            job_state["running"] = False

                    threading.Thread(target=_run_in_background, daemon=True).start()
                    st.rerun()

    @st.fragment(run_every=1)
    def _render_audit_status_and_results() -> None:
        job = st.session_state.get("audit_job")
        if not job:
            return

        if job.get("running"):
            curr = int(job.get("current", 0))
            tot = max(int(job.get("total", 1)), 1)
            msg = str(job.get("message", "Auditing PO folders and Tax Invoices..."))
            st.progress(min(curr / tot, 1.0), text=msg)
            st.info("Verification is running in the background. You can safely switch tabs without stopping it.")
            return

        if job.get("error"):
            st.error(f"Verification failed: {job['error']}")
            return

        result = job.get("result")
        if result is None:
            return

        param_cols: list[str] = list(job.get("parameter_columns") or [])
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
            for p in param_cols:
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
