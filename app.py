import re
import streamlit as st
from pathlib import Path
from datetime import datetime
from backend.engine.processor import process_file, export_dataframe

# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="Fusion Data Cleaner",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# PATHS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
HISTORY_DIR = BASE_DIR / "history"

DATA_DIR.mkdir(exist_ok=True)
HISTORY_DIR.mkdir(exist_ok=True)

# ============================================================
# CUSTOM CSS
# ============================================================

st.markdown(
    """
    <style>

    /* ---------- GLOBAL ---------- */

    .stApp {
        background:
            radial-gradient(circle at 85% 5%, rgba(99,102,241,0.10), transparent 28%),
            radial-gradient(circle at 10% 90%, rgba(16,185,129,0.06), transparent 25%),
            #0a0d12;
        color: #f4f7fb;
    }

    [data-testid="stHeader"] {
        background: rgba(10,13,18,0.85);
    }

    [data-testid="stSidebar"] {
        background: #0d1117;
        border-right: 1px solid rgba(255,255,255,0.07);
    }

    [data-testid="stSidebar"] > div:first-child {
        padding-top: 1.5rem;
    }

    /* ---------- SIDEBAR ---------- */

    .brand {
        padding: 4px 8px 24px 8px;
    }

    .brand-title {
        font-size: 21px;
        font-weight: 750;
        letter-spacing: -0.5px;
        color: #ffffff;
    }

    .brand-subtitle {
        font-size: 12px;
        color: #7f8a9a;
        margin-top: 3px;
    }

    .sidebar-section {
        color: #687384;
        font-size: 10px;
        font-weight: 700;
        letter-spacing: 1.4px;
        margin: 22px 8px 8px;
        text-transform: uppercase;
    }

    /* ---------- MAIN HEADER ---------- */

    .page-kicker {
        color: #818cf8;
        font-size: 11px;
        font-weight: 750;
        letter-spacing: 2px;
        text-transform: uppercase;
        margin-bottom: 8px;
    }

    .page-title {
        font-size: 38px;
        line-height: 1.1;
        font-weight: 800;
        letter-spacing: -1.5px;
        color: #ffffff;
        margin: 0;
    }

    .page-description {
        color: #8d98a8;
        font-size: 14px;
        margin-top: 10px;
        margin-bottom: 30px;
        max-width: 760px;
    }

    /* ---------- CARDS ---------- */

    .metric-card {
        background: linear-gradient(
            145deg,
            rgba(255,255,255,0.045),
            rgba(255,255,255,0.018)
        );
        border: 1px solid rgba(255,255,255,0.075);
        border-radius: 14px;
        padding: 18px 20px;
        min-height: 105px;
        box-shadow: 0 10px 30px rgba(0,0,0,0.14);
    }

    .metric-label {
        color: #7f8a9a;
        font-size: 11px;
        font-weight: 650;
        text-transform: uppercase;
        letter-spacing: 0.8px;
    }

    .metric-value {
        color: #ffffff;
        font-size: 26px;
        font-weight: 750;
        margin-top: 8px;
    }

    .metric-note {
        color: #657181;
        font-size: 11px;
        margin-top: 3px;
    }

    /* ---------- UPLOAD ---------- */

    .upload-container {
        margin-top: 28px;
        margin-bottom: 25px;
    }

    .section-title {
        font-size: 17px;
        font-weight: 720;
        color: #ffffff;
        margin-bottom: 5px;
    }

    .section-description {
        color: #778292;
        font-size: 12px;
        margin-bottom: 14px;
    }

    [data-testid="stFileUploader"] {
        background: rgba(255,255,255,0.025);
        border: 1px dashed rgba(129,140,248,0.35);
        border-radius: 16px;
        padding: 10px;
    }

    [data-testid="stFileUploader"] section {
        background: transparent;
        border: none;
    }

    /* ---------- BUTTONS ---------- */

    .stButton > button {
        border-radius: 9px;
        min-height: 42px;
        font-weight: 650;
        border: 1px solid rgba(255,255,255,0.09);
        transition: all 0.18s ease;
    }

    .stButton > button:hover {
        border-color: rgba(129,140,248,0.55);
        transform: translateY(-1px);
    }

    /* ---------- RULES ---------- */

    .rule-card {
        background: rgba(255,255,255,0.025);
        border: 1px solid rgba(255,255,255,0.065);
        border-radius: 12px;
        padding: 14px 16px;
        margin-bottom: 9px;
    }

    .rule-name {
        color: #e9edf4;
        font-size: 13px;
        font-weight: 650;
    }

    .rule-arrow {
        color: #818cf8;
        padding: 0 8px;
    }

    .rule-source {
        color: #8a95a5;
        font-size: 12px;
    }

    .status-active {
        float: right;
        color: #34d399;
        font-size: 10px;
        font-weight: 700;
        letter-spacing: 0.7px;
        text-transform: uppercase;
    }

    /* ---------- HISTORY ---------- */

    .history-card {
        background: rgba(255,255,255,0.025);
        border: 1px solid rgba(255,255,255,0.065);
        border-radius: 13px;
        padding: 16px 18px;
        margin-bottom: 10px;
    }

    .history-file {
        color: #eef2f7;
        font-weight: 650;
        font-size: 13px;
    }

    .history-meta {
        color: #717d8d;
        font-size: 11px;
        margin-top: 5px;
    }

    .empty-state {
        text-align: center;
        padding: 55px 20px;
        color: #657181;
    }

    .empty-icon {
        font-size: 35px;
        margin-bottom: 12px;
    }

    .empty-title {
        color: #b7c0cc;
        font-size: 15px;
        font-weight: 650;
    }

    .empty-description {
        font-size: 12px;
        margin-top: 5px;
    }

    /* ---------- FOOTER ---------- */

    .footer {
        text-align: center;
        color: #4f5967;
        font-size: 10px;
        padding: 35px 0 15px;
    }
    /* ---------- HISTORY ACTIONS ---------- */

.history-card {
    margin-bottom: 0;
    min-height: 72px;
    display: flex;
    flex-direction: column;
    justify-content: center;
}

.history-action-marker {
    display: none;
}

[data-testid="stDownloadButton"] > button,
.history-action-button {
    min-height: 42px;
    height: 42px;
    padding: 0 !important;
    border-radius: 9px;
}

    </style>
    """,
    unsafe_allow_html=True,
)

# ============================================================
# SESSION STATE
# ============================================================

if "active_page" not in st.session_state:
    st.session_state.active_page = "Dashboard"

if "uploaded_file" not in st.session_state:
    st.session_state.uploaded_file = None
if "processed_df" not in st.session_state:
    st.session_state.processed_df = None

if "diagnostics" not in st.session_state:
    st.session_state.diagnostics = None

if "output_path" not in st.session_state:
    st.session_state.output_path = None

if "processing_error" not in st.session_state:
    st.session_state.processing_error = None
if "delete_history_file" not in st.session_state:
    st.session_state.delete_history_file = None

# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:

    st.markdown(
        """
        <div class="brand">
            <div class="brand-title">✦ Fusion Data Cleaner</div>
            <div class="brand-subtitle">Excel automation workspace</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sidebar-section">Workspace</div>', unsafe_allow_html=True)

    if st.button("⌂   Dashboard", use_container_width=True):
        st.session_state.active_page = "Dashboard"
        st.rerun()

    if st.button("↻   Processing", use_container_width=True):
        st.session_state.active_page = "Processing"
        st.rerun()

    if st.button("◷   History", use_container_width=True):
        st.session_state.active_page = "History"
        st.rerun()

    st.markdown('<div class="sidebar-section">Configuration</div>', unsafe_allow_html=True)

    if st.button("⚙   Fusion Rules", use_container_width=True):
        st.session_state.active_page = "Rules"
        st.rerun()

    if st.button("ⓘ   System Info", use_container_width=True):
        st.session_state.active_page = "System"
        st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown(
        """
        <div style="
            padding:14px;
            border-radius:12px;
            background:rgba(255,255,255,0.025);
            border:1px solid rgba(255,255,255,0.06);
        ">
            <div style="font-size:11px;color:#657181;">HISTORY RETENTION</div>
            <div style="font-size:20px;font-weight:750;color:#fff;margin-top:5px;">
                15 Days
            </div>
            <div style="font-size:10px;color:#596473;margin-top:3px;">
                Automatic cleanup enabled
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ============================================================
# DASHBOARD
# ============================================================

if st.session_state.active_page == "Dashboard":

    st.markdown('<div class="page-kicker">DATA AUTOMATION</div>', unsafe_allow_html=True)

    st.markdown(
        '<div class="page-title">Clean your Excel data.<br>Automatically.</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Upload any compatible inventory Excel file and apply the configured
            Fusion data rules consistently. Your original file remains untouched.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Metrics
    c1, c2, c3, c4 = st.columns(4)

    with c1:
        st.markdown(
            """
            <div class="metric-card">
                <div class="metric-label">Fusion Rules</div>
                <div class="metric-value">6</div>
                <div class="metric-note">Currently active</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c2:
        st.markdown(
            """
            <div class="metric-card">
                <div class="metric-label">Files Processed</div>
                <div class="metric-value">0</div>
                <div class="metric-note">This session</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c3:
        st.markdown(
            """
            <div class="metric-card">
                <div class="metric-label">History</div>
                <div class="metric-value">15 Days</div>
                <div class="metric-note">Automatic retention</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c4:
        st.markdown(
            """
            <div class="metric-card">
                <div class="metric-label">Original Files</div>
                <div class="metric-value">Safe</div>
                <div class="metric-note">Never overwritten</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # Upload
    st.markdown('<div class="upload-container">', unsafe_allow_html=True)

    st.markdown(
        '<div class="section-title">Upload inventory file</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="section-description">Supported formats: XLSX, XLS and CSV</div>',
        unsafe_allow_html=True,
    )

    uploaded_file = st.file_uploader(
        "Drop your Excel file here",
        type=["xlsx", "xls", "csv"],
        label_visibility="collapsed",
    )

    st.markdown("</div>", unsafe_allow_html=True)

    if uploaded_file:

        st.session_state.uploaded_file = uploaded_file

        file_size_mb = uploaded_file.size / (1024 * 1024)

        st.success(
            f"File ready: {uploaded_file.name}  •  {file_size_mb:.2f} MB"
        )

        col_a, col_b = st.columns([3, 1])

        with col_a:
            if st.button(
                "Analyze & Process  →",
                type="primary",
                use_container_width=True,
            ):
                st.session_state.active_page = "Processing"
                st.rerun()

        with col_b:
            if st.button("Clear", use_container_width=True):
                st.session_state.uploaded_file = None
                st.rerun()

    # Rules
    st.markdown("<br>", unsafe_allow_html=True)

    st.markdown(
        '<div class="section-title">Active Fusion Rules</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="section-description">'
        'These rules will be applied to every compatible Excel file.'
        '</div>',
        unsafe_allow_html=True,
    )

    rules = [
        ("Fusion Itemname", "ITEMNAME → THREAD / ZIPPER extraction"),
        ("Fusion Size", "ITEMNAME → Size extraction"),
        ("Fusion Color", "ITEMNAME → Color extraction"),
        ("Fusion Part", "ITEMNAME → Part / code extraction"),
        ("Fusion Brand", "ITEMNAME → Brand extraction"),
        ("Fusion Others", "ITEMNAME → Remaining description"),
    ]

    for name, source in rules:
        st.markdown(
            f"""
            <div class="rule-card">
                <span class="status-active">ACTIVE</span>
                <span class="rule-name">{name}</span>
                <span class="rule-arrow">←</span>
                <span class="rule-source">{source}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

# ============================================================
# PROCESSING PAGE
# ============================================================

elif st.session_state.active_page == "Processing":

    st.markdown(
        '<div class="page-kicker">PROCESSING</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="page-title">Process Excel File</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            The processing engine analyzes THREAD and ZIPPER item descriptions,
            fills the active Fusion fields, and preserves existing workbook data.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --------------------------------------------------------
    # NO FILE
    # --------------------------------------------------------

    if st.session_state.uploaded_file is None:

        st.markdown(
            """
            <div class="empty-state">
                <div class="empty-icon">📂</div>
                <div class="empty-title">No file selected</div>
                <div class="empty-description">
                    Return to Dashboard and upload an Excel file.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if st.button("← Back to Dashboard"):
            st.session_state.active_page = "Dashboard"
            st.rerun()

    # --------------------------------------------------------
    # FILE READY
    # --------------------------------------------------------

    else:

        file = st.session_state.uploaded_file

        st.markdown(
            f"""
            <div class="history-card">
                <div class="history-file">📄 {file.name}</div>
                <div class="history-meta">
                    Ready for processing •
                    {file.size / (1024 * 1024):.2f} MB
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # ----------------------------------------------------
        # PROCESS BUTTON
        # ----------------------------------------------------

        st.markdown("### Excel Transformation")

        st.markdown(
            """
            <div class="section-description">
                The processor will work directly on the uploaded file's
                structure. Existing non-blank Fusion values will be preserved.
            </div>
            """,
            unsafe_allow_html=True,
        )

        col_process, col_back = st.columns([3, 1])

        with col_process:

            process_clicked = st.button(
                "⚡ Analyze & Process Excel",
                type="primary",
                use_container_width=True,
            )

        with col_back:

            if st.button(
                "← Dashboard",
                use_container_width=True,
            ):
                st.session_state.active_page = "Dashboard"
                st.rerun()

        # ----------------------------------------------------
        # PROCESS FILE
        # ----------------------------------------------------

        if process_clicked:

            try:

                # Reset previous result
                st.session_state.processed_df = None
                st.session_state.diagnostics = None
                st.session_state.output_path = None
                st.session_state.processing_error = None

                progress = st.progress(0)

                status = st.empty()

                status.info("Loading uploaded Excel file...")
                progress.progress(15)

                # IMPORTANT:
                # Streamlit UploadedFile is file-like.
                # process_file loads it without modifying it.

                processed_df, diagnostics = process_file(
                    file_source=file,
                    filename=file.name,
                )

                progress.progress(70)

                status.info("Validating processed data...")

                # ------------------------------------------------
                # OUTPUT FILE NAME
                # ------------------------------------------------

                original_name = Path(file.name)

                output_name = (
                    f"{original_name.stem}_cleaned.xlsx"
                )

                output_path = DATA_DIR / output_name

                # ------------------------------------------------
                # EXPORT
                # ------------------------------------------------

                export_data_path = export_dataframe(
                    df=processed_df,
                    output_path=output_path,
                    diagnostics=diagnostics,
                )

                # ------------------------------------------------
                # IMPORTANT:
                # The processor may temporarily keep the openpyxl
                # workbook inside DataFrame.attrs so export can
                # preserve the original workbook formatting.
                #
                # pandas .head() / .copy() deep-copies attrs.
                # openpyxl workbook objects cannot be deep-copied
                # safely and can raise:
                #
                # DimensionHolder.__init__() missing 'worksheet'
                #
                # Export is already complete at this point, so the
                # workbook metadata is no longer needed by the UI.
                # ------------------------------------------------
                processed_df.attrs.clear()

                progress.progress(90)

                status.info("Saving processing history...")

                # ------------------------------------------------
                # SAVE HISTORY DIAGNOSTICS
                # ------------------------------------------------

                timestamp = datetime.now().strftime(
                    "%Y%m%d_%H%M%S"
                )

                history_file = (
                    HISTORY_DIR
                    / f"{original_name.stem}_{timestamp}.txt"
                )

                filled = diagnostics.get(
                    "filled",
                    {},
                )

                history_text = (
                    "Fusion Data Cleaner Processing History\n"
                    "========================================\n\n"
                    f"Original File: {file.name}\n"
                    f"Processed At: "
                    f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
                    f"Rows: {len(processed_df)}\n"
                    f"Columns: {len(processed_df.columns)}\n\n"
                    "Filled Cells:\n"
                    f"Fusion Itemname: "
                    f"{filled.get('Fusion Itemname', 0)}\n"
                    f"Fusion Size: "
                    f"{filled.get('Fusion Size', 0)}\n"
                    f"Fusion Color: "
                    f"{filled.get('Fusion Color', 0)}\n"
                    f"Fusion Part: "
                    f"{filled.get('Fusion Part', 0)}\n"
                    f"Fusion Brand: "
                    f"{filled.get('Fusion Brand', 0)}\n"
                    f"Fusion Others: "
                    f"{filled.get('Fusion Others', 0)}\n\n"
                    "Disabled Field:\n"
                    "Fusion Specification\n"
                )

                history_file.write_text(
                    history_text,
                    encoding="utf-8",
                )

                progress.progress(100)

                status.success(
                    "Excel processing completed successfully."
                )

                # Save result in session
                st.session_state.processed_df = processed_df
                st.session_state.diagnostics = diagnostics
                st.session_state.output_path = export_data_path

                st.rerun()

            except Exception as exc:

                st.session_state.processing_error = str(exc)

                st.error(
                    f"Processing failed: {exc}"
                )

        # ----------------------------------------------------
        # ERROR
        # ----------------------------------------------------

        if st.session_state.processing_error:

            st.error(
                "The Excel file could not be processed."
            )

            with st.expander("Technical details"):

                st.code(
                    st.session_state.processing_error
                )

        # ----------------------------------------------------
        # PROCESSING RESULT
        # ----------------------------------------------------

        if st.session_state.processed_df is not None:

            processed_df = st.session_state.processed_df
            diagnostics = st.session_state.diagnostics

            st.markdown("---")

            st.markdown("### ✅ Processing Complete")

            # ------------------------------------------------
            # RESULT METRICS
            # ------------------------------------------------

            total_rows = diagnostics.get(
                "total_rows",
                len(processed_df),
            )

            filled_stats = diagnostics.get(
                "filled",
                {},
            )

            total_filled = sum(
                int(value)
                for value in filled_stats.values()
            )

            m1, m2, m3, m4 = st.columns(4)

            with m1:

                st.markdown(
                    f"""
                    <div class="metric-card">
                        <div class="metric-label">
                            Rows Processed
                        </div>
                        <div class="metric-value">
                            {total_rows:,}
                        </div>
                        <div class="metric-note">
                            Source rows
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with m2:

                st.markdown(
                    f"""
                    <div class="metric-card">
                        <div class="metric-label">
                            Cells Filled
                        </div>
                        <div class="metric-value">
                            {total_filled:,}
                        </div>
                        <div class="metric-note">
                            Blank Fusion cells only
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with m3:

                st.markdown(
                    f"""
                    <div class="metric-card">
                        <div class="metric-label">
                            Fusion Fields
                        </div>
                        <div class="metric-value">
                            6
                        </div>
                        <div class="metric-note">
                            Active rules
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with m4:

                st.markdown(
                    """
                    <div class="metric-card">
                        <div class="metric-label">
                            Original File
                        </div>
                        <div class="metric-value">
                            Safe
                        </div>
                        <div class="metric-note">
                            Never overwritten
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            # ------------------------------------------------
            # FILL STATISTICS
            # ------------------------------------------------

            st.markdown("### Fusion Fill Statistics")

            stat_columns = st.columns(6)

            active_fields = [
                "Fusion Itemname",
                "Fusion Size",
                "Fusion Color",
                "Fusion Part",
                "Fusion Brand",
                "Fusion Others",
            ]

            for column, field in zip(
                stat_columns,
                active_fields,
            ):

                with column:

                    count = int(
                        filled_stats.get(field, 0)
                    )

                    st.metric(
                        label=field,
                        value=count,
                    )

            # ------------------------------------------------
            # PREVIEW
            # ------------------------------------------------

            st.markdown("### Processed Preview")

            preview_rows = min(
                25,
                len(processed_df),
            )

            st.dataframe(
                processed_df.head(preview_rows),
                use_container_width=True,
                height=450,
            )

            st.caption(
                f"Showing first {preview_rows:,} rows of "
                f"{len(processed_df):,} processed rows."
            )

            # ------------------------------------------------
            # DOWNLOAD
            # ------------------------------------------------

            st.markdown("### Export")

            output_path = st.session_state.output_path

            if output_path and Path(output_path).exists():

                with open(
                    output_path,
                    "rb",
                ) as output_file:

                    st.download_button(
                        label="⬇ Download Cleaned Excel",
                        data=output_file.read(),
                        file_name=Path(
                            output_path
                        ).name,
                        mime=(
                            "application/vnd.openxmlformats-"
                            "officedocument.spreadsheetml.sheet"
                        ),
                        type="primary",
                        use_container_width=True,
                    )

            # ------------------------------------------------
            # RULE SAFETY INFORMATION
            # ------------------------------------------------

            st.markdown("### Transformation Summary")

            st.success(
                "Only blank Fusion cells were filled. "
                "Existing Fusion values were preserved."
            )

            st.info(
                "Fusion Specification is no longer part of the cleaning logic. "
                "If present in a processed THREAD/ZIPPER workbook, the processor "
                "handles its removal according to the active backend rules."
            )


# ============================================================
# HISTORY PAGE
# ============================================================

elif st.session_state.active_page == "History":

    st.markdown(
        '<div class="page-kicker">FILE HISTORY</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="page-title">Processing History</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Processed files and their records are retained for 15 days and
            automatically removed after expiry.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --------------------------------------------------------
    # DELETE CONFIRMATION
    # --------------------------------------------------------

    delete_file = st.session_state.delete_history_file

    if delete_file is not None:

        history_path = Path(delete_file)

        # Original Excel filename is everything before timestamp.
        # Example:
        #
        # PR Items (1)_20260811_143339.txt
        #
        # becomes:
        #
        # PR Items (1)_cleaned.xlsx
        #
        history_stem = history_path.stem

        match = re.match(
            r"^(.*)_\d{8}_\d{6}$",
            history_stem,
        )

        if match:
            original_stem = match.group(1)
            cleaned_path = DATA_DIR / f"{original_stem}_cleaned.xlsx"
        else:
            cleaned_path = None

        st.warning(
            "Are you sure you want to delete cleaned file?"
        )

        confirm_col, cancel_col = st.columns([1, 1])

        with confirm_col:

            if st.button(
                "Yes",
                type="primary",
                use_container_width=True,
                key="confirm_delete_history",
            ):

                # Delete cleaned Excel file
                if cleaned_path and cleaned_path.exists():

                    try:
                        cleaned_path.unlink()
                    except Exception as exc:

                        st.error(
                            f"Could not delete cleaned file: {exc}"
                        )

                # Delete history record
                if history_path.exists():

                    try:
                        history_path.unlink()
                    except Exception as exc:

                        st.error(
                            f"Could not delete history record: {exc}"
                        )

                st.session_state.delete_history_file = None

                st.success(
                    "Cleaned file deleted successfully."
                )

                st.rerun()

        with cancel_col:

            if st.button(
                "No",
                use_container_width=True,
                key="cancel_delete_history",
            ):

                st.session_state.delete_history_file = None

                st.rerun()

    # --------------------------------------------------------
    # HISTORY FILES
    # --------------------------------------------------------

    history_items = sorted(
        [
            item
            for item in HISTORY_DIR.iterdir()
            if item.is_file() and item.suffix.lower() == ".txt"
        ],
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )

    if not history_items:

        st.markdown(
            """
            <div class="empty-state">
                <div class="empty-icon">◷</div>
                <div class="empty-title">
                    No processing history yet
                </div>
                <div class="empty-description">
                    Once you process an Excel file, its history will appear here.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    else:

        for item in history_items:

            # ------------------------------------------------
            # Determine cleaned Excel file
            # ------------------------------------------------

            match = re.match(
                r"^(.*)_\d{8}_\d{6}$",
                item.stem,
            )

            cleaned_path = None

            if match:

                original_stem = match.group(1)

                cleaned_path = (
                    DATA_DIR
                    / f"{original_stem}_cleaned.xlsx"
                )
            # History card + action buttons

            history_col, download_col, delete_col = st.columns([0.88, 0.06, 0.06])

            # ------------------------------------------------
            # HISTORY CARD
            # ------------------------------------------------

            with history_col:

                st.components.v1.html(
                    f"""
                    <style>
                        .history-card {{
                            padding: 12px 8px;
                            border-radius: 10px;
                            background: rgba(255,255,255,0.01);
                        }}
                        .history-file {{
                            color: #eef2f7;
                            font-weight: 650;
                            font-size: 13px;
                        }}
                        .history-meta {{
                            color: #9aa6b4;
                            font-size: 12px;
                            margin-top: 4px;
                        }}
                    </style>

                    <div class="history-card">

                        <div class="history-file">
                            📄 {item.name}
                        </div>

                        <div class="history-meta">
                            Stored in local history
                        </div>

                    </div>
                    """,
                    height=84,
                    scrolling=False,
                )

            # ------------------------------------------------
            # DOWNLOAD BUTTON
            # ------------------------------------------------

            with download_col:

                if cleaned_path and cleaned_path.exists():

                    with open(
                        cleaned_path,
                        "rb",
                    ) as cleaned_file:

                        st.download_button(
                            label="↓",
                            data=cleaned_file.read(),
                            file_name=cleaned_path.name,
                            mime=(
                                "application/vnd.openxmlformats-"
                                "officedocument.spreadsheetml.sheet"
                            ),
                            key=f"download_{item.name}",
                            help="Download cleaned Excel",
                            use_container_width=True,
                        )

                else:

                    st.button(
                        "↓",
                        disabled=True,
                        key=f"download_disabled_{item.name}",
                        help="Cleaned file is not available",
                        use_container_width=True,
                    )

            # ------------------------------------------------
            # DELETE BUTTON
            # ------------------------------------------------

            with delete_col:

                if st.button(
                    "🗑",
                    key=f"delete_{item.name}",
                    help="Delete cleaned file",
                    use_container_width=True,
                ):

                    st.session_state.delete_history_file = str(item)

                    st.rerun()
    # --------------------------------------------------------
    # FOOTER
    # --------------------------------------------------------

# ============================================================
# RULES PAGE
# ============================================================

elif st.session_state.active_page == "Rules":

    st.markdown('<div class="page-kicker">CONFIGURATION</div>', unsafe_allow_html=True)

    st.markdown(
        '<div class="page-title">Fusion Rules</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Current transformation rules configured for the cleaning engine.
        </div>
        """,
        unsafe_allow_html=True,
    )

    rules = [
        ("Fusion Itemname", "ITEMNAME", "THREAD / ZIPPER item extraction"),
        ("Fusion Size", "ITEMNAME", "Size extraction"),
        ("Fusion Color", "ITEMNAME", "Color extraction"),
        ("Fusion Part", "ITEMNAME", "Part / code extraction"),
        ("Fusion Brand", "ITEMNAME", "Brand extraction"),
        ("Fusion Others", "ITEMNAME", "Remaining-description extraction"),
    ]

    for name, source, method in rules:

        st.markdown(
            f"""
            <div class="history-card">
                <div class="history-file">{name}</div>
                <div class="history-meta">
                    Source: <strong style="color:#aab4c2;">{source}</strong>
                    &nbsp; • &nbsp;
                    Method: {method}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.info(
        "Fusion Specification has been removed from the active cleaning logic."
    )

# ============================================================
# SYSTEM PAGE
# ============================================================

elif st.session_state.active_page == "System":

    st.markdown('<div class="page-kicker">SYSTEM</div>', unsafe_allow_html=True)

    st.markdown(
        '<div class="page-title">System Information</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Fusion Data Cleaner workspace configuration.
        </div>
        """,
        unsafe_allow_html=True,
    )

    info = [
        ("Application", "Fusion Data Cleaner"),
        ("Version", "0.1.0"),
        ("Platform", "Windows"),
        ("History retention", "15 days"),
        ("Original files", "Never overwritten"),
        ("Active Fusion fields", "6"),
        ("Disabled field", "Fusion Specification"),
    ]

    for label, value in info:
        st.markdown(
            f"""
            <div class="rule-card">
                <span style="color:#788494;font-size:12px;">{label}</span>
                <span style="float:right;color:#e5eaf1;font-size:12px;font-weight:650;">
                    {value}
                </span>
            </div>
            """,
            unsafe_allow_html=True,
        )


# ============================================================
# FOOTER
# ============================================================

st.markdown(
    """
    <div class="footer">
        Fusion Data Cleaner • Automated Excel Transformation Workspace
    </div>
    """,
    unsafe_allow_html=True,
)
