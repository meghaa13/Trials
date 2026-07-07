import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Timesheet Consolidator", page_icon="📊")

st.title("📊 Timesheet Consolidator")
st.write("Upload the Excel file with each user's timesheet in a separate tab. "
         "This tool will merge all tabs into a single consolidated sheet.")

uploaded_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"])

if uploaded_file is not None:
    try:
        all_sheets = pd.read_excel(uploaded_file, sheet_name=None)
        sheet_names = list(all_sheets.keys())
        st.success(f"Found {len(sheet_names)} sheet(s): {', '.join(sheet_names)}")

        # Preserve first-seen order of columns across sheets (no alphabetical sorting)
        all_columns = []
        for df in all_sheets.values():
            for col in df.columns:
                if col not in all_columns:
                    all_columns.append(col)

        columns_to_drop = st.multiselect(
            "Select column(s) to drop from all tabs before consolidating",
            options=all_columns
        )

        cleaned_sheets = {
            name: df.drop(
                columns=[col for col in ["Source_Sheet", "source_sheet"] if col in df.columns] + columns_to_drop,
                errors="ignore"
            )
            for name, df in all_sheets.items()
        }

        combined_df = pd.concat(cleaned_sheets.values(), ignore_index=True)

        st.subheader("Preview of Consolidated Data")
        st.dataframe(combined_df, use_container_width=True)

        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            combined_df.to_excel(writer, index=False, sheet_name="Consolidated")
            for name, df in cleaned_sheets.items():
                df.to_excel(writer, index=False, sheet_name=name[:31])

        output.seek(0)

        st.download_button(
            label="⬇️ Download Consolidated Excel File",
            data=output,
            file_name="consolidated_timesheet.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Something went wrong reading the file: {e}")

else:
    st.info("Waiting for a file to be uploaded.")