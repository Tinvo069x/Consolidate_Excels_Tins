import streamlit as st
import pandas as pd
import zipfile
from io import BytesIO
from openpyxl import load_workbook

st.title("📊 Consolidate Excel Tool (Streamlit)")

uploaded_files = st.file_uploader(
    "📂 Upload nhiều file Excel",
    type=["xlsx", "xls"],
    accept_multiple_files=True
)

header_row = st.number_input("Header row (1 = dòng đầu)", min_value=1, value=1, step=1)

if uploaded_files and st.button("🚀 Run Consolidate"):
    all_data = []
    error_files = []

    for file in uploaded_files:
        try:
            # Xác định active sheet bằng openpyxl
            wb = load_workbook(file, read_only=True)
            active_sheet = wb.active.title
            wb.close()

            # Đọc Excel với pandas
            df = pd.read_excel(file, sheet_name=active_sheet, header=header_row-1)
            df["Source_File"] = file.name
            all_data.append(df)
        except Exception as e:
            error_files.append((file.name, str(e)))

    if all_data:
        final_df = pd.concat(all_data, ignore_index=True)

        # Xuất file excel vào memory
        excel_buffer = BytesIO()
        final_df.to_excel(excel_buffer, index=False)
        excel_buffer.seek(0)

        st.success(f"✅ Đã gộp {len(all_data)} file thành công!")
        st.download_button(
            label="⬇️ Download Consolidated Excel",
            data=excel_buffer,
            file_name="Consolidated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    if error_files:
        st.error("⚠️ Một số file lỗi khi đọc:")
        for fname, err in error_files:
            st.write(f"- {fname}: {err}")
