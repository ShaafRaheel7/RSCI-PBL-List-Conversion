from __future__ import annotations

import io

import streamlit as st

from converter import MissingColumnsError, convert_uploaded_file

st.set_page_config(page_title="RSCI PBL List Converter", page_icon="📄", layout="centered")

st.title("RSCI PBL List Converter")
st.write(
    "Upload your Google Form responses (`.csv` or `.xlsx`), click **Convert**, "
    "and download the filled university PBL template."
)

uploaded_file = st.file_uploader(
    "Upload Google Form Responses",
    type=["csv", "xlsx"],
    help="Accepted formats: CSV or Excel (.xlsx). Files are processed in memory only.",
)

# Clear previous result if a different file is uploaded or the file is removed.
current_file_key = (uploaded_file.name, uploaded_file.size) if uploaded_file else None
if st.session_state.get("last_file_key") != current_file_key:
    st.session_state["last_file_key"] = current_file_key
    st.session_state.pop("conversion_result", None)
    st.session_state.pop("conversion_error", None)

convert_clicked = st.button("Convert", type="primary", disabled=uploaded_file is None)

if convert_clicked and uploaded_file is not None:
    try:
        file_buffer = io.BytesIO(uploaded_file.getvalue())
        result = convert_uploaded_file(file_buffer, uploaded_file.name)
        st.session_state["conversion_result"] = result
        st.session_state.pop("conversion_error", None)
    except MissingColumnsError as exc:
        st.session_state.pop("conversion_result", None)
        st.session_state["conversion_error"] = str(exc)
    except Exception as exc:
        st.session_state.pop("conversion_result", None)
        st.session_state["conversion_error"] = f"Failed to process file: {exc}"

if error_msg := st.session_state.get("conversion_error"):
    st.error(error_msg)

if result := st.session_state.get("conversion_result"):
    for warning_msg in result.warnings:
        st.warning(warning_msg)

    st.success(
        f"Converted {result.group_count} group(s) and {result.student_count} student(s)."
    )

    st.download_button(
        label="Download Filled Template (.xlsx)",
        data=result.excel_bytes,
        file_name="filled_pbl_list.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
