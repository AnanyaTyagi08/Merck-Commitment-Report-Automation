"""Streamlit user interface and entry point for Merck Commitment Report Automation."""

import io

import pandas as pd
import streamlit as st

from src.excel_generator import apply_sheet_layout, highlight_overdue_rows
from src.pipeline import prepare_vq_reports
from src.ui_styles import CUSTOM_CSS, format_file_size


def main() -> None:
    """Run the Streamlit application."""
    st.set_page_config(
        page_title="Merck Commitment Report Automation",
        layout="wide",
    )
    st.title("Merck Commitment Report Automation")
    st.write("Upload raw commitment reports to automate filtering and formatting.")
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

    uploaded_file = st.file_uploader(
        "Upload VQ - Commitment Query Excel file",
        type=["xlsx"],
    )

    if uploaded_file is None:
        st.info("No file uploaded yet.")
    else:
        st.success(f"File uploaded: {uploaded_file.name}")
        st.caption(f"Size: {format_file_size(uploaded_file.size)}")

    # Clear previous results when a different filename is uploaded.
    if uploaded_file and uploaded_file.name != st.session_state.get(
        "last_uploaded_file"
    ):
        st.session_state.clear()
        st.session_state["last_uploaded_file"] = uploaded_file.name

    if st.button(
        "Generate Report",
        type="primary",
        disabled=uploaded_file is None,
    ):
        try:
            with st.spinner("Processing spreadsheet..."):
                # The Export sheet has its column headers on row 2.
                raw_df = pd.read_excel(
                    uploaded_file,
                    sheet_name="Export",
                    header=1,
                )

                # Coordinate report transformations through the pipeline.
                cleaned_df, report_2_df = prepare_vq_reports(raw_df)

                # Export Report 1.
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    cleaned_df.to_excel(
                        writer,
                        index=False,
                        sheet_name="GRT-SPMT",
                    )
                    ws = writer.sheets["GRT-SPMT"]
                    apply_sheet_layout(ws, header_row=1)

                # Export Report 2 and highlight overdue rows.
                buffer_2 = io.BytesIO()
                with pd.ExcelWriter(buffer_2, engine="openpyxl") as writer:
                    report_2_df.to_excel(
                        writer,
                        index=False,
                        sheet_name="Ongoing-Upcoming",
                    )
                    ws2 = writer.sheets["Ongoing-Upcoming"]
                    apply_sheet_layout(ws2, header_row=1)
                    highlight_overdue_rows(
                        ws2,
                        report_2_df,
                        header_row=1,
                    )

                # Preserve downloads across Streamlit reruns.
                st.session_state["report_1_data"] = buffer.getvalue()
                st.session_state["report_2_data"] = buffer_2.getvalue()

        except Exception as e:
            st.error(f"Error processing file: {e}")

    if (
        "report_1_data" in st.session_state
        and "report_2_data" in st.session_state
    ):
        st.success("File processed successfully!")

        current_month_year = pd.Timestamp.now().strftime("%b%Y")
        col1, col2 = st.columns(2)

        with col1:
            st.download_button(
                label="Download Report",
                data=st.session_state["report_1_data"],
                file_name="Cleaned_Commitments.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
            )

        with col2:
            st.download_button(
                label="Download Report 2 (Ongoing & Overdue)",
                data=st.session_state["report_2_data"],
                file_name=(
                    "Commitments Overdue and due in the "
                    f"next 6 months-{current_month_year}.xlsx"
                ),
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
            )


if __name__ == "__main__":
    main()
