import os
import datetime
from pathlib import Path
from typing import Optional
import threading

# Thư viện xử lý dữ liệu
import pandas as pd
import openpyxl
from openpyxl.styles import Border, Side, Font, Alignment
from openpyxl.utils import get_column_letter

# Thư viện giao diện
import tkinter as tk
from tkinter import filedialog, messagebox


# =========================================================================
# PHẦN 1: LOGIC XỬ LÝ (GIỮ NGUYÊN)
# =========================================================================

def cell_has_activity(v: Optional[str]) -> bool:
    """Kiểm tra ô có hoạt động hay không"""
    if not isinstance(v, str):
        return False
    text = v.strip()
    if "Có đẩy XML" in text:
        return True
    if "Hoạt động" in text and "Không hoạt động" not in text:
        return True
    return False


def style_excel(ws) -> None:
    """Tô màu và kẻ bảng Excel"""
    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    # Header
    header_font = Font(bold=True)
    for cell in ws[2]:  # Header thật nằm ở hàng 2 do hàng 1 là Title
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # Data
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for idx, cell in enumerate(row, start=1):
            cell.border = border
            # Cột ngày (từ cột 3 trở đi)
            if idx >= 3:
                v = cell.value
                if isinstance(v, str):
                    text = v.strip()
                    if ("Có đẩy XML" in text) or ("Hoạt động" in text and "Không hoạt động" not in text):
                        cell.font = Font(color="00008000")  # Xanh
                    elif ("Không đẩy XML" in text) or ("Không hoạt động" in text):
                        cell.font = Font(color="00FF0000")  # Đỏ

    # Auto width
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(2, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[letter].width = max_len * 1.1 + 2


def build_output_path(input_path: Path) -> Path:
    now = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    return input_path.with_name(f"Active_hospital_7days_{now}.xlsx")


def process_html_to_excel(html_path: Path) -> Path:
    if not html_path.exists():
        raise FileNotFoundError(f"Không tìm thấy file: {html_path}")

    # Đọc HTML (Yêu cầu cài lxml: pip install lxml)
    try:
        tables = pd.read_html(str(html_path), encoding="utf-8")
    except ImportError:
        raise ImportError("Thiếu thư viện 'lxml' hoặc 'html5lib'. Hãy chạy: pip install lxml")
    except Exception as e:
        raise ValueError(f"Lỗi đọc file HTML: {str(e)}")

    if len(tables) == 0:
        raise ValueError("Không tìm thấy bảng nào trong file HTML.")

    df = tables[0]
    if df.shape[1] < 3:
        raise ValueError("Cấu trúc bảng không đúng (ít hơn 3 cột).")

    # Lọc dữ liệu
    date_cols = df.columns[2:]
    activity_mask = df[date_cols].apply(lambda col: col.map(cell_has_activity)).any(axis=1)
    active_df = df[activity_mask].copy()

    # Xuất Excel
    output_path = build_output_path(html_path)
    active_df.to_excel(output_path, index=False, startrow=1)  # startrow=1 để chừa dòng 1 cho Title

    # Style
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active
    ws.title = "CSKCB_hoat_dong"

    # Thêm Title
    total_count = active_df.shape[0]
    ws["A1"] = f"Danh sách CSKCB có hoạt động (>= 1 ngày), Tổng: {total_count}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
    ws["A1"].font = Font(bold=True, size=14, color="0000FF")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    style_excel(ws)
    wb.save(output_path)
    return output_path


# =========================================================================
# PHẦN 2: GIAO DIỆN TÍCH HỢP (TKINTER FRAME)
# =========================================================================

class ActiveHospitalFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")
        self.html_path = None

        # --- Header ---
        tk.Label(self, text="LỌC HOẠT ĐỘNG BỆNH VIỆN (7 NGÀY)",
                 font=("Segoe UI", 18, "bold"), bg="white", fg="#8e44ad").pack(pady=30)

        # --- Khu vực chọn file ---
        input_frame = tk.LabelFrame(self, text=" Dữ liệu đầu vào ", font=("Segoe UI", 10, "bold"), bg="white", padx=20,
                                    pady=20)
        input_frame.pack(fill="x", padx=50)

        self.btn_select = tk.Button(input_frame, text="CHỌN FILE HTML", command=self.select_file,
                                    bg="#8e44ad", fg="white", font=("Segoe UI", 10, "bold"), width=20)
        self.btn_select.grid(row=0, column=0, padx=10)

        self.lbl_path = tk.Label(input_frame, text="Chưa chọn file...", bg="white", fg="gray",
                                 font=("Segoe UI", 10, "italic"))
        self.lbl_path.grid(row=0, column=1, sticky="w", padx=10)

        # Gợi ý
        tk.Label(input_frame, text="(File báo cáo 'test_7_ngay.html')", bg="white", fg="#7f8c8d",
                 font=("Segoe UI", 9)).grid(row=1, column=1, sticky="w", padx=10)

        # --- Nút chạy ---
        action_frame = tk.Frame(self, bg="white")
        action_frame.pack(pady=30)

        self.btn_run = tk.Button(action_frame, text="XỬ LÝ & XUẤT EXCEL", command=self.start_thread,
                                 bg="#27ae60", fg="white", font=("Segoe UI", 12, "bold"), width=30, height=2,
                                 state="disabled")  # Mặc định ẩn
        self.btn_run.pack()

        self.lbl_status = tk.Label(self, text="Sẵn sàng", font=("Segoe UI", 11), bg="white", fg="#2c3e50")
        self.lbl_status.pack(pady=10)

    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="Chọn file HTML",
            filetypes=[("HTML files", "*.html;*.htm"), ("All files", "*.*")]
        )
        if file_path:
            self.html_path = Path(file_path)
            self.lbl_path.config(text=self.html_path.name, fg="black")
            self.btn_run.config(state="normal", bg="#27ae60")
            self.lbl_status.config(text="Đã chọn file. Nhấn nút để xử lý.", fg="#2c3e50")

    def start_thread(self):
        if not self.html_path:
            messagebox.showwarning("Thiếu file", "Vui lòng chọn file HTML trước!")
            return

        # Khóa nút bấm
        self.btn_run.config(state="disabled", text="ĐANG XỬ LÝ...")
        self.lbl_status.config(text="Đang đọc file HTML và xử lý dữ liệu...", fg="#e67e22")

        # Chạy luồng riêng
        threading.Thread(target=self.process_logic, daemon=True).start()

    def process_logic(self):
        try:
            # Gọi hàm logic ở phần 1
            output_path = process_html_to_excel(self.html_path)

            # === [FIX LỖI NAME ERROR Ở ĐÂY] ===
            # Dùng self.after(delay, callback, *args) thay vì lambda
            self.after(0, self.on_success, output_path)

        except Exception as e:
            # Lưu lỗi vào biến string ngay lập tức
            error_str = str(e)
            # Truyền biến string đó vào callback
            self.after(0, self.on_error, error_str)

    def on_success(self, output_path):
        self.lbl_status.config(text=f"Thành công! File lưu tại:\n{output_path}", fg="#27ae60")
        self.btn_run.config(state="normal", text="XỬ LÝ & XUẤT EXCEL")

        msg = messagebox.askyesno("Thành công",
                                  f"Đã xuất file Excel:\n{output_path.name}\n\nBạn có muốn mở file ngay không?")
        if msg:
            try:
                os.startfile(str(output_path))
            except Exception:
                pass

    def on_error(self, error_msg):
        self.lbl_status.config(text="Gặp lỗi trong quá trình xử lý!", fg="red")
        self.btn_run.config(state="normal", text="XỬ LÝ & XUẤT EXCEL")
        messagebox.showerror("Lỗi", f"Chi tiết lỗi:\n{error_msg}")


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Test Module 7 Days")
    root.geometry("600x400")
    app = ActiveHospitalFrame(root)
    app.pack(fill="both", expand=True)
    root.mainloop()