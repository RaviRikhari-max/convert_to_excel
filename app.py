from __future__ import annotations

import streamlit as st

from portal_core import (
    DEFAULT_HEADERS,
    SAMPLE_INPUT,
    clean_headers,
    dataframe_to_excel_bytes,
    parse_company_records,
    records_to_dataframe,
    safe_filename,
)

def initialise_state() -> None:
    if "parsed_df" not in st.session_state:
        st.session_state.parsed_df = None
    if "parse_warnings" not in st.session_state:
        st.session_state.parse_warnings = []
    if "effective_headers" not in st.session_state:
        st.session_state.effective_headers = DEFAULT_HEADERS.copy()


st.set_page_config(page_title="Company Data to Excel", page_icon="📊", layout="wide")
initialise_state()

st.title("Company Data to Excel Portal")
st.caption(
    "Paste company records in Header = value format, review the table, and download a formatted Excel workbook."
)

with st.sidebar:
    st.header("Excel settings")
    output_filename = st.text_input("Excel filename", value="company_data.xlsx")
    worksheet_name = st.text_input("Worksheet name", value="Company Data")

    st.header("Column order")
    header_text = st.text_area(
        "One header per line",
        value="\n".join(DEFAULT_HEADERS),
        height=330,
        help="Headers not listed here are still retained and added at the end.",
    )
    preferred_headers = clean_headers(header_text.splitlines())

st.subheader("1. Paste your records")
raw_input = st.text_area(
    "Input records",
    value=SAMPLE_INPUT,
    height=430,
    placeholder="Company = ABC Industries\nAddress = 10 Main Street\nCity = Houston\n...",
    label_visibility="collapsed",
)

button_col1, button_col2 = st.columns([1, 4])
with button_col1:
    convert_clicked = st.button("Convert and preview", type="primary", use_container_width=True)
with button_col2:
    st.info("Separate records with a blank line. The portal also detects repeated Company fields.")

if convert_clicked:
    if not preferred_headers:
        st.error("Add at least one header in the sidebar.")
    elif not raw_input.strip():
        st.error("Paste at least one company record.")
    else:
        records, extra_headers, warnings = parse_company_records(raw_input, preferred_headers)
        effective_headers = preferred_headers + [
            header for header in extra_headers if header not in preferred_headers
        ]

        if not records:
            st.session_state.parsed_df = None
            st.error("No valid records were found. Each data line must contain '='.")
        else:
            st.session_state.parsed_df = records_to_dataframe(records, effective_headers)
            st.session_state.parse_warnings = warnings
            st.session_state.effective_headers = effective_headers

if st.session_state.parsed_df is not None:
    st.subheader("2. Review and edit")
    st.success(
        f"Parsed {len(st.session_state.parsed_df):,} record(s) into "
        f"{len(st.session_state.parsed_df.columns):,} column(s)."
    )

    for warning in st.session_state.parse_warnings[:10]:
        st.warning(warning)
    if len(st.session_state.parse_warnings) > 10:
        st.warning(
            f"{len(st.session_state.parse_warnings) - 10} additional parsing warning(s) were hidden."
        )

    edited_df = st.data_editor(
        st.session_state.parsed_df,
        hide_index=True,
        num_rows="dynamic",
        use_container_width=True,
        key="company_data_editor",
    )
    edited_df = edited_df.fillna("").astype(str)

    st.subheader("3. Download Excel")
    excel_bytes = dataframe_to_excel_bytes(edited_df, worksheet_name)
    final_filename = safe_filename(output_filename)

    st.download_button(
        label="Download Excel file",
        data=excel_bytes,
        file_name=final_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    st.caption(
        "All exported cells are stored as text to preserve ZIP/postal codes, SIC, NAICS, and leading zeroes."
    )
