import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook

def consolidate_excels(folder_path, header_row, output_file="Consolidated.xlsx"):
    all_data = []

    for file in os.listdir(folder_path):
        if file.endswith((".xlsx", ".xls")):
            file_path = os.path.join(folder_path, file)

            try:
                wb = load_workbook(file_path, read_only=True)
                active_sheet = wb.active.title  # Lấy sheet active
                wb.close()

                df = pd.read_excel(file_path, sheet_name=active_sheet, header=header_row-1)
                df["Source_File"] = file  # Thêm cột để biết dữ liệu từ file nào
                all_data.append(df)

            except Exception as e:
                print(f"Lỗi khi đọc {file}: {e}")

    if all_data:
        final_df = pd.concat(all_data, ignore_index=True)
        final_df.to_excel(output_file, index=False)
        messagebox.showinfo("Thành công", f"Đã gộp {len(all_data)} file → {output_file}")
    else:
        messagebox.showerror("Lỗi", "Không tìm thấy file Excel hợp lệ!")

def run_gui():
    root = tk.Tk()
    root.withdraw()

    folder = filedialog.askdirectory(title="Chọn folder chứa Excel")
    if not folder:
        return

    header_row = tk.simpledialog.askinteger("Header", "Nhập số dòng header (VD: 1 hoặc 2):", minvalue=1, initialvalue=1)
    if not header_row:
        return

    consolidate_excels(folder, header_row)

if __name__ == "__main__":
    run_gui()
