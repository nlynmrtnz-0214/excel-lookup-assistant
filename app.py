import streamlit as st
import pandas as pd
import io

# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="Excel Lookup Assistant",
    page_icon="📊",
    layout="wide"
)

# ==========================================
# CUSTOM CSS
# ==========================================

st.markdown("""
<style>
.stApp {
    background: #f7faf8;
}

header[data-testid="stHeader"] {
    background: transparent;
}

.block-container {
    max-width: 1250px;
    padding-top: 1.5rem;
    padding-bottom: 2rem;
}

/* ---------- Header ---------- */

.header-box {
    background: linear-gradient(110deg, #087443, #168956);
    padding: 26px 40px;
    border-radius: 17px;
    color: white;
    margin-bottom: 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 20px;
}

.header-left {
    display: flex;
    align-items: center;
    gap: 22px;
}

.header-divider {
    border-left: 2px solid rgba(255,255,255,0.4);
    padding-left: 22px;
}

.header-title {
    font-size: 34px;
    font-weight: 750;
    color: white;
    margin: 0;
    padding: 0;
    line-height: 1.15;
}

.header-subtitle {
    color: #e4f5eb;
    font-size: 17px;
    margin-top: 4px;
}

.header-icon svg {
    display: block;
}

.header-badge {
    background: #35ad7b;
    color: white;
    padding: 12px 20px;
    border-radius: 30px;
    font-size: 14px;
    font-weight: 600;
    white-space: nowrap;
    display: flex;
    align-items: center;
    gap: 8px;
}

/* ---------- Main card ---------- */

div[data-testid="stVerticalBlockBorderWrapper"] {
    background: white;
    border-radius: 16px;
    border: 1px solid #eef2ef;
    box-shadow: 0 2px 10px rgba(16, 24, 40, 0.04);
    padding: 12px 22px;
}

/* ---------- Steps ---------- */

.step-row {
    display: flex;
    align-items: center;
    gap: 18px;
}

.step-number {
    background: #168956;
    color: white;
    min-width: 42px;
    width: 42px;
    height: 42px;
    border-radius: 50%;
    display: flex;
    justify-content: center;
    align-items: center;
    font-size: 20px;
    font-weight: bold;
}

.step-title {
    font-size: 21px;
    font-weight: 700;
    color: #172033;
    line-height: 1.25;
}

.step-description {
    font-size: 15px;
    color: #5d6878;
    margin-top: 3px;
}

/* ---------- File uploader (one-line field + Browse button) ---------- */

div[data-testid="stFileUploader"] section {
    border: 1px solid #d5ded9;
    border-radius: 10px;
    background: #f1f5f4;
    padding: 8px 10px 8px 16px;
    min-height: 62px;
    align-items: center;
}

div[data-testid="stFileUploaderDropzoneInstructions"] svg {
    display: none;
}

div[data-testid="stFileUploaderDropzoneInstructions"] span {
    color: #5d6878;
    font-size: 15px;
}

div[data-testid="stFileUploaderDropzoneInstructions"] small {
    color: #8a94a3;
}

div[data-testid="stFileUploader"] button {
    border: 1px solid #168956;
    color: #087443;
    border-radius: 10px;
    background: white;
    font-weight: 600;
    min-height: 46px;
    padding: 0 22px;
}

div[data-testid="stFileUploader"] button:hover {
    border-color: #087443;
    background: #f0faf5;
    color: #087443;
}

/* ---------- Inputs ---------- */

div[data-baseweb="select"] > div {
    border-radius: 10px;
    min-height: 52px;
    background: white;
    border: 1px solid #d5ded9;
}

div[data-testid="stTextInput"] input {
    border-radius: 10px;
    min-height: 52px;
    background: #f1f5f4;
    border: 1px solid #d5ded9;
}

div[data-testid="stAlert"] {
    border-radius: 10px;
}

/* ---------- Run button ---------- */

div.stButton > button {
    background: #168956;
    color: white;
    border: none;
    border-radius: 35px;
    font-size: 19px;
    font-weight: 700;
    padding: 13px 35px;
    min-height: 60px;
    transition: 0.2s;
    box-shadow: 0 4px 12px rgba(22, 137, 86, 0.25);
}

div.stButton > button:hover {
    background: #087443;
    color: white;
    border: none;
}

/* ---------- Status bar ---------- */

.status-bar {
    background: #e4f5ec;
    color: #087443;
    border-radius: 10px;
    padding: 16px 22px;
    font-size: 16px;
    display: flex;
    align-items: center;
    gap: 16px;
    margin-top: 10px;
}

.status-bar svg {
    flex-shrink: 0;
}

/* ---------- Footer ---------- */

.footer-wrap {
    display: flex;
    justify-content: center;
    align-items: center;
    margin-top: 10px;
    padding: 18px 0 8px 0;
    border-top: 1px solid #e3e9e5;
}

.footer-item {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 14px;
    color: #344054;
    font-size: 18px;
    padding: 6px 48px;
}

.footer-item + .footer-item {
    border-left: 1px solid #dfe5e1;
}

@media (max-width: 700px) {
    .header-box {
        flex-direction: column;
        align-items: flex-start;
        padding: 25px;
    }

    .header-title {
        font-size: 24px;
    }

    .header-badge {
        white-space: normal;
    }

    .footer-wrap {
        flex-direction: column;
        align-items: flex-start;
    }

    .footer-item + .footer-item {
        border-left: none;
    }
}
</style>
""", unsafe_allow_html=True)


# ==========================================
# HELPER FUNCTIONS
# ==========================================

def show_step(number, title, description):

    st.markdown(
        f'''
        <div class="step-row">
            <div class="step-number">{number}</div>
            <div>
                <div class="step-title">{title}</div>
                <div class="step-description">{description}</div>
            </div>
        </div>
        ''',
        unsafe_allow_html=True
    )


def step_columns():
    """Left: step title. Right: the control for that step."""
    return st.columns([1, 1.45], vertical_alignment="center")


def show_status(message):

    st.markdown(
        f'''
        <div class="status-bar">
            <svg width="30" height="30" viewBox="0 0 24 24">
                <circle cx="12" cy="12" r="12" fill="#168956"/>
                <path d="M7 12.5l3.2 3.2L17 9"
                      stroke="white" stroke-width="2.4" fill="none"
                      stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            <span>{message}</span>
        </div>
        ''',
        unsafe_allow_html=True
    )


# ==========================================
# HEADER
# ==========================================

st.markdown("""
<div class="header-box">
    <div class="header-left">
        <div class="header-icon">
            <svg width="86" height="86" viewBox="0 0 86 86" fill="none">
                <rect x="6" y="8" width="44" height="58" rx="5"
                      stroke="white" stroke-width="3.5"/>
                <text x="14" y="49" font-size="30" font-weight="800"
                      fill="white" font-family="Arial">X</text>
                <rect x="52" y="12" width="26" height="4" rx="2" fill="white"/>
                <rect x="52" y="22" width="26" height="4" rx="2" fill="white"/>
                <rect x="52" y="32" width="26" height="4" rx="2" fill="white"/>
                <circle cx="56" cy="54" r="14" fill="#0f7c4d"
                        stroke="white" stroke-width="3.5"/>
                <line x1="66" y1="64" x2="77" y2="75"
                      stroke="white" stroke-width="4.5" stroke-linecap="round"/>
            </svg>
        </div>
        <div class="header-divider">
            <h1 class="header-title">Excel Lookup Assistant</h1>
            <div class="header-subtitle">
                Find and fill in missing information from your spreadsheets
            </div>
        </div>
    </div>
    <div class="header-badge">
        <svg width="22" height="22" viewBox="0 0 24 24">
            <circle cx="12" cy="12" r="12" fill="white"/>
            <path d="M7 12.5l3.2 3.2L17 9" stroke="#35ad7b" stroke-width="2.6"
                  fill="none" stroke-linecap="round" stroke-linejoin="round"/>
        </svg>
        Fast &bull; Simple &bull; Reliable
    </div>
</div>
""", unsafe_allow_html=True)


# ==========================================
# MAIN APPLICATION
# ==========================================

with st.container(border=True):

    # ==========================================
    # STEP 1: MASTER SPREADSHEET
    # ==========================================

    left, right = step_columns()

    with left:
        show_step(
            1,
            "Select Master Spreadsheet",
            "Choose the file containing the complete information."
        )

    with right:
        source_file = st.file_uploader(
            "Master Spreadsheet",
            type=["xlsx"],
            label_visibility="collapsed",
            key="source"
        )

    st.write("")

    # ==========================================
    # STEP 2: LOOKUP SPREADSHEET
    # ==========================================

    left, right = step_columns()

    with left:
        show_step(
            2,
            "Select Lookup Spreadsheet",
            "Choose the file that needs information."
        )

    with right:
        lookup_file = st.file_uploader(
            "Lookup Spreadsheet",
            type=["xlsx"],
            label_visibility="collapsed",
            key="lookup"
        )

    st.write("")

    # ==========================================
    # READ SPREADSHEETS
    # ==========================================

    source_df = None
    lookup_df = None

    source_columns = []
    lookup_columns = []

    if source_file is not None and lookup_file is not None:

        try:

            source_file.seek(0)
            lookup_file.seek(0)

            source_df = pd.read_excel(
                source_file,
                dtype=str,
                keep_default_na=False
            )

            lookup_df = pd.read_excel(
                lookup_file,
                dtype=str,
                keep_default_na=False
            )

            source_columns = list(source_df.columns)
            lookup_columns = list(lookup_df.columns)

            if not source_columns or not lookup_columns:
                st.error("One or both spreadsheets contain no columns.")

        except Exception as error:

            st.error(
                f"Unable to read spreadsheets: {error}"
            )

    # ==========================================
    # STEP 3: MATCHING COLUMNS
    # ==========================================

    left, right = step_columns()

    with left:
        show_step(
            3,
            "Select Matching Columns",
            "Choose the columns that contain corresponding reference values."
        )

    with right:

        if source_df is not None and lookup_df is not None:

            match_col1, match_col2 = st.columns(2)

            with match_col1:

                st.markdown("**Master Excel Column**")

                master_matching_column = st.selectbox(
                    "Master matching column",
                    options=source_columns,
                    key="master_match",
                    label_visibility="collapsed"
                )

                st.caption(
                    "Reference column from your complete spreadsheet."
                )

            with match_col2:

                st.markdown("**Lookup Excel Column**")

                lookup_matching_column = st.selectbox(
                    "Lookup matching column",
                    options=lookup_columns,
                    key="lookup_match",
                    label_visibility="collapsed"
                )

                st.caption(
                    "Corresponding column from the spreadsheet to update."
                )

        else:

            master_matching_column = None
            lookup_matching_column = None

            st.info(
                "Upload both spreadsheets to select matching columns."
            )

    st.write("")

    # ==========================================
    # STEP 4: DATA TO RETRIEVE
    # ==========================================

    left, right = step_columns()

    with left:
        show_step(
            4,
            "Customize Data to Retrieve",
            "Select the information you want to retrieve from the Master Excel."
        )

    with right:

        if source_df is not None and master_matching_column is not None:

            # Exclude matching column from retrieval options
            available_retrieval_columns = [
                column
                for column in source_columns
                if column != master_matching_column
            ]

            st.caption(
                "Select one or more columns. "
                "You can choose multiple fields from the dropdown."
            )

            selected_columns = st.multiselect(
                "Select columns to retrieve",
                options=available_retrieval_columns,
                placeholder="Choose the information you want to retrieve...",
                key="retrieve_fields"
            )

            if selected_columns:

                st.success(
                    f"{len(selected_columns)} column(s) selected."
                )

            else:

                st.info(
                    "No retrieval columns selected yet."
                )

        else:

            selected_columns = []

            st.info(
                "Upload both spreadsheets and select your Master matching "
                "column to see the available retrieval fields."
            )

    st.write("")

    # ==========================================
    # STEP 5: OUTPUT FILE NAME
    # ==========================================

    left, right = step_columns()

    with left:
        show_step(
            5,
            "Choose Output File Name",
            "Name your completed spreadsheet."
        )

    with right:
        output_name = st.text_input(
            "Output File Name",
            value="Completed_Lookup.xlsx",
            label_visibility="collapsed"
        )

    st.write("")

    # ==========================================
    # RUN LOOKUP BUTTON
    # ==========================================

    _, button_col, _ = st.columns([1, 1.1, 1])

    with button_col:

        run_lookup = st.button(
            "▶  Run Lookup",
            use_container_width=True
        )

    # ==========================================
    # PROCESS SPREADSHEETS
    # ==========================================

    if run_lookup:

        # Clear previous results
        for result_key in [
            "completed_file",
            "completed_name",
            "completed_df",
            "matched_count",
            "unmatched_count"
        ]:

            st.session_state.pop(result_key, None)

        if source_df is None or lookup_df is None:

            st.error("Please upload both spreadsheets.")

        elif master_matching_column is None or lookup_matching_column is None:

            st.error("Please select both matching columns.")

        elif not selected_columns:

            st.error("Please select at least one field to retrieve.")

        elif not output_name.strip():

            st.error("Please enter an output file name.")

        else:

            try:

                # ==========================================
                # VALIDATE SELECTED COLUMNS
                # ==========================================

                invalid_columns = [
                    column
                    for column in selected_columns
                    if column not in source_df.columns
                ]

                if invalid_columns:

                    st.error(
                        "Some selected columns are no longer available "
                        "in the Master Excel."
                    )

                else:

                    # ==========================================
                    # GET MATCHING VALUES
                    # ==========================================

                    source_keys = (
                        source_df[master_matching_column]
                        .astype(str)
                        .str.strip()
                    )

                    lookup_keys = (
                        lookup_df[lookup_matching_column]
                        .astype(str)
                        .str.strip()
                    )

                    # Check empty matching values
                    if source_keys.eq("").any():

                        raise ValueError(
                            "The Master Excel contains empty matching values."
                        )

                    if lookup_keys.eq("").any():

                        raise ValueError(
                            "The Lookup Excel contains empty matching values."
                        )

                    # Check duplicate Master keys
                    if source_keys.duplicated().any():

                        raise ValueError(
                            "Duplicate matching values were found in "
                            "the Master Excel. Please correct them first."
                        )

                    # ==========================================
                    # BUILD LOOKUP INDEX
                    # ==========================================

                    source_index = source_df.copy()

                    source_index["_temporary_key"] = source_keys

                    source_index = source_index.set_index(
                        "_temporary_key"
                    )

                    # Preserve original Lookup Spreadsheet
                    lookup_result = lookup_df.copy()

                    lookup_result["_temporary_key"] = lookup_keys

                    # ==========================================
                    # COUNT MATCHED RECORDS
                    # ==========================================

                    matched_count = int(
                        lookup_keys.isin(source_index.index).sum()
                    )

                    unmatched_count = (
                        len(lookup_result) - matched_count
                    )

                    # ==========================================
                    # RETRIEVE SELECTED INFORMATION
                    # ==========================================

                    for column in selected_columns:

                        retrieved_data = lookup_result[
                            "_temporary_key"
                        ].map(source_index[column])

                        # Do not overwrite existing information
                        if column in lookup_result.columns:

                            existing_data = lookup_result[column].replace(
                                r"^\s*$",
                                pd.NA,
                                regex=True
                            )

                            lookup_result[column] = (
                                existing_data.fillna(retrieved_data)
                            )

                        else:

                            lookup_result[column] = retrieved_data

                    # Remove temporary column
                    lookup_result = lookup_result.drop(
                        columns=["_temporary_key"]
                    )

                    # ==========================================
                    # PREPARE OUTPUT FILE
                    # ==========================================

                    final_name = output_name.strip()

                    if not final_name.lower().endswith(".xlsx"):

                        final_name += ".xlsx"

                    output = io.BytesIO()

                    with pd.ExcelWriter(
                        output,
                        engine="openpyxl"
                    ) as writer:

                        lookup_result.to_excel(
                            writer,
                            index=False,
                            sheet_name="Completed Lookup"
                        )

                    # ==========================================
                    # SAVE RESULTS
                    # ==========================================

                    st.session_state["completed_file"] = (
                        output.getvalue()
                    )

                    st.session_state["completed_name"] = final_name

                    st.session_state["completed_df"] = lookup_result

                    st.session_state["matched_count"] = matched_count

                    st.session_state["unmatched_count"] = unmatched_count

                    st.success(
                        "Lookup completed successfully!"
                    )

            except Exception as error:

                st.error(
                    f"Lookup failed: {error}"
                )

    # ==========================================
    # STATUS MESSAGE
    # ==========================================

    if "completed_file" in st.session_state:

        show_status("Your spreadsheet is ready for download.")

    elif source_df is not None and lookup_df is not None:

        show_status(
            "Both spreadsheets are loaded. "
            "Configure your matching columns and retrieval fields."
        )

    elif source_file is None or lookup_file is None:

        show_status(
            "Ready to help! Upload both spreadsheets to begin."
        )


# ==========================================
# DOWNLOAD RESULTS
# ==========================================

if "completed_file" in st.session_state:

    st.markdown("## Your Completed Spreadsheet")

    result_col1, result_col2 = st.columns(2)

    with result_col1:

        st.metric(
            "Matched Records",
            st.session_state["matched_count"]
        )

    with result_col2:

        st.metric(
            "Unmatched Records",
            st.session_state["unmatched_count"]
        )

    st.markdown("### Preview Results")

    st.dataframe(
        st.session_state["completed_df"],
        use_container_width=True,
        hide_index=True
    )

    st.download_button(
        label="⬇ Download Completed Excel File",
        data=st.session_state["completed_file"],
        file_name=st.session_state["completed_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )


# ==========================================
# FOOTER
# ==========================================

st.markdown("""
<div class="footer-wrap">
    <div class="footer-item">
        <svg width="34" height="34" viewBox="0 0 24 24" fill="#168956">
            <path d="M13 2L4 14h6l-1 8 9-12h-6z"/>
        </svg>
        Quick Results
    </div>
    <div class="footer-item">
        <svg width="34" height="34" viewBox="0 0 24 24" fill="none"
             stroke="#168956" stroke-width="2" stroke-linejoin="round"
             stroke-linecap="round">
            <path d="M12 2l8 3v6c0 5-3.5 9-8 11-4.5-2-8-6-8-11V5z"/>
            <path d="M8.5 12l2.5 2.5 4.5-5"/>
        </svg>
        Data Safe &amp; Secure
    </div>
    <div class="footer-item">
        <svg width="34" height="34" viewBox="0 0 24 24" fill="#168956">
            <rect x="3" y="13" width="4" height="8" rx="1"/>
            <rect x="10" y="8" width="4" height="13" rx="1"/>
            <rect x="17" y="3" width="4" height="18" rx="1"/>
        </svg>
        Export Your Results
    </div>
</div>
""", unsafe_allow_html=True)

st.caption("Excel Lookup Assistant | Version 2.1")