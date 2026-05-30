import tkinter as tk
from tkinter import filedialog, messagebox
import os
import threading
from datetime import datetime

# Thư viện xử lý logic cũ
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl.styles import Border, Side, Alignment, Font, PatternFill


# =========================================================================
# PHẦN 1: LOGIC XỬ LÝ (CORE - TỪ CODE CŨ CỦA BẠN)
# =========================================================================

class ErrorLogic:
    def apply_excel_format(self, ws, title_text, title_color, count):
        """Hàm định dạng Excel (Giữ nguyên logic cũ)"""
        # Tiêu đề lớn
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
        title_cell = ws.cell(row=1, column=1)
        title_cell.value = title_text
        title_cell.font = Font(size=14, bold=True, color="FFFFFF")
        title_cell.fill = PatternFill("solid", fgColor=title_color)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        # Dòng tổng số
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
        count_cell = ws.cell(row=2, column=1)
        count_cell.value = f"Tổng số lỗi: {count}"
        count_cell.font = Font(size=11, bold=True)
        count_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[2].height = 22

        # Kẻ bảng và format dữ liệu
        thin_border = Border(left=Side(style="thin"), right=Side(style="thin"),
                             top=Side(style="thin"), bottom=Side(style="thin"))

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=5):
            for cell in row:
                cell.border = thin_border
                # Header bảng (Dòng 3)
                if cell.row == 3:
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.fill = PatternFill("solid", fgColor="D9E1F2")
                # Dữ liệu (Dòng 4 trở đi)
                elif cell.row >= 4:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

        # Độ rộng cột
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 25
        ws.column_dimensions["E"].width = 120
        ws.freeze_panes = "A4"

    def process_data(self, html_path, user_filename=None):
        """
        Đọc HTML -> Phân loại -> Xuất 3 sheet Excel
        """
        if not os.path.exists(html_path):
            raise FileNotFoundError("Không tìm thấy file đầu vào")

        # 1. ĐỌC VÀ PARSE HTML
        with open(html_path, "r", encoding="utf-8") as f:
            soup = BeautifulSoup(f.read(), "html.parser")

        table = soup.find("table", {"id": "tbl_DataTable"}) or soup.find("table")
        if not table:
            raise ValueError("Không tìm thấy bảng dữ liệu trong file HTML.")

        tbody = table.find("tbody") or table
        data_all, data_enabled, data_disabled = [], [], []

        # Quét từng dòng tr
        for tr in tbody.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 8: continue

            # Logic check checkbox
            checkbox = tr.find("input", {"type": "checkbox"})
            is_checked = checkbox.has_attr('checked') if checkbox else False

            # Lấy dữ liệu các cột quan trọng
            row = [
                tds[2].get_text(strip=True),  # STT/Mã
                tds[3].get_text(strip=True),  # Mã lỗi
                tds[5].get_text(strip=True),  # Lỗi từ file
                tds[6].get_text(strip=True),  # Trường lỗi
                tds[7].get_text(strip=True)  # Nội dung lỗi
            ]

            data_all.append(row)
            if is_checked:
                data_enabled.append(row)
            else:
                data_disabled.append(row)

        # 2. XÁC ĐỊNH ĐƯỜNG DẪN OUTPUT (Lưu cùng thư mục input)
        folder = os.path.dirname(html_path)

        if user_filename:
            out_name = user_filename if user_filename.lower().endswith(".xlsx") else user_filename + ".xlsx"
        else:
            # Tên mặc định có timestamp
            timestamp = datetime.now().strftime('%H%M%S')
            base_name = os.path.splitext(os.path.basename(html_path))[0]
            out_name = f"{base_name}_phan_loai_{timestamp}.xlsx"

        output_path = os.path.join(folder, out_name)

        # 3. GHI FILE EXCEL (3 Sheets)
        cols = ["STT", "Mã lỗi", "Lỗi từ file", "Trường lỗi", "Nội dung lỗi"]
        configs = [
            (data_all, "Toàn bộ lỗi", "DANH MỤC TẤT CẢ LỖI TẠI MTG", "1F4E78", False),
            (data_enabled, "Lỗi đang bật", "LỖI ĐANG BẬT TẠI CƠ SỞ KCB", "2E7D32", True),
            (data_disabled, "Lỗi chưa dùng", "LỖI CHƯA SỬ DỤNG", "BF9000", True)
        ]

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for data, s_name, t_text, color, reset_stt in configs:
                df = pd.DataFrame(data, columns=cols)

                # Xử lý numeric cho Mã lỗi để Excel không báo warning
                df['Mã lỗi'] = pd.to_numeric(df['Mã lỗi'], errors='coerce')

                # Xử lý STT
                if reset_stt and not df.empty:
                    df['STT'] = range(1, len(df) + 1)
                else:
                    df['STT'] = pd.to_numeric(df['STT'], errors='coerce')

                # Ghi ra sheet (chừa dòng 1, 2 cho header tùy chỉnh)
                df.to_excel(writer, sheet_name=s_name, index=False, startrow=2)

                # Gọi hàm format
                self.apply_excel_format(writer.sheets[s_name], t_text, color, len(df))

        return output_path


# =========================================================================
# PHẦN 2: GIAO DIỆN (GUI) - CHUẨN THIẾT KẾ MỚI
# =========================================================================

class ErrorModuleFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")
        self.logic = ErrorLogic()
        self.html_path = None
        self.last_output_folder = None

        # --- 1. TIÊU ĐỀ ---
        tk.Label(self, text="HỆ THỐNG PHÂN LOẠI DANH MỤC LỖI MTG",
                 font=("Segoe UI", 18, "bold"), bg="white", fg="#2c3e50").pack(pady=(30, 40))

        # --- 2. KHUNG CHÍNH (CONTAINER) ---
        container = tk.Frame(self, bg="white")
        container.pack(fill="x", padx=50)

        # === 2.1. CỘT TRÁI: CẤU HÌNH XỬ LÝ ===
        config_frame = tk.LabelFrame(container, text=" Cấu hình xử lý ",
                                     font=("Segoe UI", 10, "bold"), bg="white", padx=20, pady=20)
        config_frame.pack(side="left", fill="both", expand=True)

        # Hàng 1: Chọn file
        self.btn_select = tk.Button(config_frame, text="Chọn file HTML", command=self.select_file,
                                    bg="#ecf0f1", fg="black", font=("Segoe UI", 10), width=18)
        self.btn_select.grid(row=0, column=0, padx=5, pady=10, sticky="w")

        self.lbl_filename = tk.Label(config_frame, text="Chưa chọn file",
                                     font=("Segoe UI", 10, "italic"), bg="white", fg="#7f8c8d")
        self.lbl_filename.grid(row=0, column=1, padx=10, sticky="w")

        # Hàng 2: Tên file lưu
        tk.Label(config_frame, text="Tên file Excel lưu (tùy chọn):", bg="white", font=("Segoe UI", 10)).grid(row=1,
                                                                                                              column=0,
                                                                                                              columnspan=2,
                                                                                                              sticky="w",
                                                                                                              padx=5,
                                                                                                              pady=(15,
                                                                                                                    0))

        self.ent_filename = tk.Entry(config_frame, font=("Segoe UI", 10), bd=1, relief="solid")
        self.ent_filename.grid(row=2, column=0, columnspan=2, sticky="ew", padx=5, pady=5)

        # === 2.2. CỘT PHẢI: NÚT HÀNH ĐỘNG ===
        # pady=(25, 0) để đẩy nút xuống ngang hàng với khung bên trái
        action_frame = tk.Frame(container, bg="white")
        action_frame.pack(side="right", fill="y", padx=(20, 0), pady=(25, 0))

        # Nút Xuất Excel
        self.btn_export = tk.Button(action_frame, text="Xuất Excel", command=self.start_processing,
                                    bg="#27ae60", fg="white", font=("Segoe UI", 11, "bold"),
                                    width=20, height=2, cursor="hand2")
        self.btn_export.pack(pady=(0, 10))

        # Nút Mở thư mục (Mặc định khóa - Disabled)
        self.btn_open_folder = tk.Button(action_frame, text="Mở thư mục lưu", command=self.open_folder,
                                         bg="#95a5a6", fg="white", font=("Segoe UI", 11, "bold"),
                                         width=20, height=2, cursor="hand2",
                                         state="disabled")
        self.btn_open_folder.pack()

        # --- 3. NÚT LÀM MỚI (Ở GIỮA DƯỚI) ---
        self.btn_reset = tk.Button(self, text="Làm mới", command=self.reset_form,
                                   bg="#f39c12", fg="white", font=("Segoe UI", 10, "bold"),
                                   width=15, height=2, cursor="hand2")
        self.btn_reset.pack(pady=40)

    # =====================================================================
    # CÁC HÀM XỬ LÝ SỰ KIỆN
    # =====================================================================

    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("HTML files", "*.html;*.htm"), ("All files", "*.*")])
        if path:
            self.html_path = path
            filename = os.path.basename(path)
            # Cắt ngắn tên hiển thị nếu quá dài
            display_name = (filename[:25] + '...') if len(filename) > 25 else filename

            # Cập nhật nhãn hiển thị tên file
            self.lbl_filename.config(text=display_name, fg="black", font=("Segoe UI", 10, "bold"))

            # Mở khóa nút "Mở thư mục" và đổi màu
            self.btn_open_folder.config(state="normal", bg="#34495e")

    def start_processing(self):
        if not self.html_path:
            messagebox.showwarning("Chưa chọn file", "Vui lòng chọn file HTML trước!")
            return

        user_filename = self.ent_filename.get().strip()

        # Khóa nút bấm để tránh double-click
        self.btn_export.config(state="disabled", text="Đang xử lý...", bg="#95a5a6")

        # Chạy luồng riêng để không đơ giao diện
        threading.Thread(target=self.run_logic, args=(user_filename,), daemon=True).start()

    def run_logic(self, user_filename):
        try:
            # Gọi logic xử lý từ class ErrorLogic
            output_path = self.logic.process_data(self.html_path, user_filename)
            self.last_output_folder = os.path.dirname(output_path)

            # Cập nhật UI từ luồng phụ an toàn
            self.after(0, lambda: self.on_success(output_path))
        except Exception as e:
            self.after(0, lambda: self.on_error(str(e)))

    def on_success(self, output_path):
        self.btn_export.config(state="normal", text="Xuất Excel", bg="#27ae60")
        messagebox.showinfo("Thành công", f"Đã xuất file 3 Sheet tại:\n{output_path}")

        # Tự động mở file (nếu muốn) hoặc chỉ cần thông báo là đủ.
        # Ở đây tôi giữ nguyên logic chỉ thông báo để người dùng tự quyết định.

    def on_error(self, error_msg):
        self.btn_export.config(state="normal", text="Xuất Excel", bg="#27ae60")
        messagebox.showerror("Lỗi", str(error_msg))

    def open_folder(self):
        # Ưu tiên mở folder chứa file output
        if self.last_output_folder and os.path.exists(self.last_output_folder):
            os.startfile(self.last_output_folder)
        # Nếu chưa chạy xong nhưng đã chọn file input, mở folder chứa input
        elif self.html_path:
            os.startfile(os.path.dirname(self.html_path))
        else:
            messagebox.showinfo("Thông báo", "Chưa có đường dẫn thư mục để mở.")

    def reset_form(self):
        self.html_path = None
        self.last_output_folder = None
        self.lbl_filename.config(text="Chưa chọn file", fg="#7f8c8d", font=("Segoe UI", 10, "italic"))
        self.ent_filename.delete(0, tk.END)

        # Khóa lại nút mở thư mục
        self.btn_open_folder.config(state="disabled", bg="#95a5a6")


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Test Error Module")
    root.geometry("900x500")
    app = ErrorModuleFrame(root)
    app.pack(fill="both", expand=True)
    root.mainloop()