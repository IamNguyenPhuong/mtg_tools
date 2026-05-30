import tkinter as tk
from tkinter import filedialog, messagebox
import lxml.html
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

danh_sach_file = []


def them_file():
    global danh_sach_file
    filetypes = (
        ('HTML & Text files', '*.html *.htm *.txt'),
        ('All files', '*.*')
    )
    filenames = filedialog.askopenfilenames(
        title='Chọn thêm file dữ liệu',
        initialdir='/',
        filetypes=filetypes
    )

    if filenames:
        so_luong_them_moi = 0
        for f in filenames:
            if f not in danh_sach_file:
                danh_sach_file.append(f)
                # Chỉ hiển thị tên file cho gọn gàng (thay vì toàn bộ đường dẫn dài)
                ten_file = os.path.basename(f)
                # Đánh số thứ tự cho trực quan
                stt = len(danh_sach_file)
                hien_thi = f"[{stt}] - {ten_file}"

                listbox_files.insert(tk.END, hien_thi)
                so_luong_them_moi += 1

        if len(danh_sach_file) > 0:
            lbl_trang_thai.config(text=f"Đã thêm tổng cộng {len(danh_sach_file)} file.", fg="blue")
            btn_xuat_excel.config(state=tk.NORMAL)
            btn_xoa_danh_sach.config(state=tk.NORMAL)


def xoa_danh_sach():
    global danh_sach_file
    danh_sach_file.clear()
    listbox_files.delete(0, tk.END)  # Xóa sạch hiển thị trên giao diện

    lbl_trang_thai.config(text="Đã làm sạch danh sách.", fg="gray")
    btn_xuat_excel.config(state=tk.DISABLED)
    btn_xoa_danh_sach.config(state=tk.DISABLED)


def xu_ly_va_xuat_excel():
    global danh_sach_file
    if not danh_sach_file:
        messagebox.showwarning("Cảnh báo", "Vui lòng chọn ít nhất 1 file nguồn!")
        return

    output_path = filedialog.asksaveasfilename(
        title="Lưu file Excel tổng hợp",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )

    if not output_path:
        return

    try:
        lbl_trang_thai.config(text=f"Đang xử lý gộp {len(danh_sach_file)} file...", fg="blue")
        root.update()

        all_data_rows = []
        headers = []
        so_file_thanh_cong = 0

        # Xử lý tuần tự theo đúng danh sách
        for file_path in danh_sach_file:
            with open(file_path, 'r', encoding='utf-8', errors='replace') as f:
                tree = lxml.html.fromstring(f.read())

            table = tree.xpath('//table[@id="gvDanhmuc_ThuocBV"]')

            if not table:
                continue

            table = table[0]

            # Chỉ lấy Headers từ file đầu tiên (index 0)
            if not headers:
                header_row = table.xpath('.//tr[@id="gvDanhmuc_ThuocBV_DXHeadersRow0"]/td')
                for th in header_row:
                    headers.append(th.text_content().strip())

            rows = table.xpath('.//tr[contains(@id, "gvDanhmuc_ThuocBV_DXDataRow")]')
            for row in rows:
                cells = row.xpath('./td')
                row_data = [cell.text_content().strip() for cell in cells]
                all_data_rows.append(row_data)

            so_file_thanh_cong += 1

        if not all_data_rows:
            messagebox.showerror("Lỗi", "Không thu thập được dữ liệu nào từ các file.")
            lbl_trang_thai.config(text="Lỗi: Dữ liệu trống.", fg="red")
            return

        lbl_trang_thai.config(text="Đang định dạng Excel...", fg="blue")
        root.update()

        max_cols = max(len(headers), max((len(r) for r in all_data_rows), default=0))
        while len(headers) < max_cols:
            headers.append(f"Col_{len(headers)}")

        df = pd.DataFrame(all_data_rows)
        df.columns = headers[:df.shape[1]]

        cols_to_drop = [col for col in df.columns if
                        col == '' or str(col).startswith('Col_') or col == 'U' or 'Sửa' in str(col) or 'Xóa' in str(
                            col)]
        df.drop(columns=cols_to_drop, inplace=True, errors='ignore')

        df.to_excel(output_path, index=False, sheet_name='Danh muc Tong hop')

        wb = openpyxl.load_workbook(output_path)
        ws = wb.active

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                             top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        for col in range(1, len(df.columns) + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.column_dimensions[get_column_letter(col)].width = 20

        alt_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        for row in range(2, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col)
                cell.border = thin_border
                if row % 2 == 0:
                    cell.fill = alt_fill

        ws.freeze_panes = "A2"
        wb.save(output_path)

        lbl_trang_thai.config(text=f"Hoàn tất! Gộp thành công {so_file_thanh_cong} trang ({len(df)} dòng).", fg="green")
        messagebox.showinfo("Thành công",
                            f"Đã gộp {so_file_thanh_cong} file ({len(df)} dòng thuốc).\nĐã lưu tại:\n{output_path}")

    except Exception as e:
        lbl_trang_thai.config(text="Có lỗi xảy ra!", fg="red")
        messagebox.showerror("Lỗi", f"Đã xảy ra lỗi:\n{str(e)}")


# --- GIAO DIỆN CHÍNH ---
root = tk.Tk()
root.title("Công cụ GỘP & Xuất dữ liệu Thuốc ra Excel")
# Mở rộng cửa sổ một chút để chứa danh sách
root.geometry("550x450")
root.eval('tk::PlaceWindow . center')

frame = tk.Frame(root, padx=20, pady=10)
frame.pack(expand=True, fill=tk.BOTH)

lbl_title = tk.Label(frame, text="GỘP NHIỀU TRANG HTML SANG 1 FILE EXCEL", font=("Arial", 11, "bold"), fg="#1F4E78")
lbl_title.pack(pady=(0, 10))

# Khu vực chứa các nút bấm thêm/xóa
frame_buttons = tk.Frame(frame)
frame_buttons.pack(fill=tk.X, pady=5)

btn_chon_file = tk.Button(frame_buttons, text="[+] Thêm file HTML/TXT", command=them_file, bg="#e0e0e0", width=25)
btn_chon_file.pack(side=tk.LEFT, padx=(0, 5))

btn_xoa_danh_sach = tk.Button(frame_buttons, text="[x] Xóa làm lại", command=xoa_danh_sach, bg="#ffcccc", width=15,
                              state=tk.DISABLED)
btn_xoa_danh_sach.pack(side=tk.LEFT)

# Khu vực hiển thị danh sách file (Listbox + Scrollbar)
frame_list = tk.Frame(frame)
frame_list.pack(expand=True, fill=tk.BOTH, pady=10)

lbl_danh_sach = tk.Label(frame_list, text="Thứ tự file sẽ được xử lý (File [1] lấy Tiêu đề):",
                         font=("Arial", 9, "italic"), fg="gray")
lbl_danh_sach.pack(anchor="w")

scrollbar = tk.Scrollbar(frame_list)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

listbox_files = tk.Listbox(frame_list, yscrollcommand=scrollbar.set, width=50, height=8, selectmode=tk.EXTENDED)
listbox_files.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
scrollbar.config(command=listbox_files.yview)

# Khu vực thực thi
btn_xuat_excel = tk.Button(frame, text="Tiến hành Gộp & Lưu Excel", command=xu_ly_va_xuat_excel, bg="#4CAF50",
                           fg="white", font=("Arial", 10, "bold"), height=2, state=tk.DISABLED)
btn_xuat_excel.pack(fill=tk.X, pady=10)

lbl_trang_thai = tk.Label(frame, text="Chưa có file nào trong danh sách.", font=("Arial", 9))
lbl_trang_thai.pack()

root.mainloop()