import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import os
from datetime import datetime
import threading


class ManualServiceFilterFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")

        # Màu sắc chủ đạo
        self.primary_color = "#0056b3"
        self.bg_color = "white"

        # --- TIÊU ĐỀ ---
        tk.Label(self, text="BỘ LỌC DỊCH VỤ THỦ CÔNG (TỪ WHITELIST)",
                 font=("Segoe UI", 16, "bold"), bg=self.bg_color, fg=self.primary_color).pack(pady=(20, 15))

        # --- KHUNG CẤU HÌNH ---
        config_frame = tk.Frame(self, bg=self.bg_color)
        config_frame.pack(fill="x", padx=50)

        # 1. File Chuẩn (Whitelist)
        group_wl = tk.LabelFrame(config_frame, text=" 1. File Chuẩn (Whitelist - Danh mục cho phép) ",
                                 font=("Segoe UI", 10, "bold"), bg=self.bg_color, fg="#d63384", padx=10, pady=10)
        group_wl.pack(fill="x", pady=5)

        self.entry_whitelist = tk.Entry(group_wl, font=("Segoe UI", 10))
        self.entry_whitelist.pack(side="left", fill="x", expand=True, padx=(0, 10))

        btn_browse_wl = tk.Button(group_wl, text="📂 Chọn File Excel/CSV", command=self.browse_whitelist,
                                  bg="#ecf0f1", font=("Segoe UI", 9), cursor="hand2")
        btn_browse_wl.pack(side="right")

        # 2. File Dữ liệu Tổng (Input)
        group_in = tk.LabelFrame(config_frame, text=" 2. File Dữ liệu Tổng (Cần lọc) ",
                                 font=("Segoe UI", 10, "bold"), bg=self.bg_color, fg=self.primary_color, padx=10,
                                 pady=10)
        group_in.pack(fill="x", pady=10)

        self.entry_input = tk.Entry(group_in, font=("Segoe UI", 10))
        self.entry_input.pack(side="left", fill="x", expand=True, padx=(0, 10))

        btn_browse_in = tk.Button(group_in, text="📂 Chọn File Excel/CSV", command=self.browse_input,
                                  bg="#ecf0f1", font=("Segoe UI", 9), cursor="hand2")
        btn_browse_in.pack(side="right")

        # --- NÚT XỬ LÝ ---
        self.btn_process = tk.Button(self, text="🚀 CHẠY LỌC DỮ LIỆU NGAY",
                                     font=("Segoe UI", 12, "bold"), bg=self.primary_color, fg="white",
                                     height=2, command=self.start_processing_thread, cursor="hand2")
        self.btn_process.pack(fill="x", padx=50, pady=20)

        # --- KHUNG LOG ---
        log_frame = tk.LabelFrame(self, text=" Nhật ký xử lý ", font=("Segoe UI", 9, "bold"), bg=self.bg_color)
        log_frame.pack(fill="both", expand=True, padx=50, pady=(0, 20))

        self.txt_log = scrolledtext.ScrolledText(log_frame, height=10, state='disabled', font=("Consolas", 10))
        self.txt_log.pack(fill="both", expand=True, padx=5, pady=5)

    # --- LOGIC ---

    def log(self, message):
        self.txt_log.configure(state='normal')
        self.txt_log.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state='disabled')

    def browse_whitelist(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls *.csv")])
        if filename:
            self.entry_whitelist.delete(0, tk.END)
            self.entry_whitelist.insert(0, filename)

    def browse_input(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls *.csv")])
        if filename:
            self.entry_input.delete(0, tk.END)
            self.entry_input.insert(0, filename)

    def start_processing_thread(self):
        threading.Thread(target=self.process_data, daemon=True).start()

    def process_data(self):
        wl_path = self.entry_whitelist.get()
        in_path = self.entry_input.get()

        if not wl_path or not in_path:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn đủ cả 2 file!")
            return

        self.btn_process.config(state="disabled", text="⏳ ĐANG XỬ LÝ...", bg="#95a5a6")
        self.log(">>> BẮT ĐẦU TIẾN TRÌNH...")

        try:
            # 1. Đọc Whitelist
            self.log(f"Đọc whitelist: {os.path.basename(wl_path)}")
            if wl_path.endswith('.csv'):
                df_wl = pd.read_csv(wl_path)
            else:
                df_wl = pd.read_excel(wl_path)

            col_wl_id = df_wl.columns[0]
            valid_ids = set(df_wl[col_wl_id].astype(str).str.strip())
            self.log(f"-> Đã tải {len(valid_ids)} mã chuẩn.")

            # 2. Đọc Input
            self.log(f"Đọc file tổng: {os.path.basename(in_path)}")
            if in_path.endswith('.csv'):
                df_in = pd.read_csv(in_path)
            else:
                df_in = pd.read_excel(in_path)

            total_rows = len(df_in)

            # Tìm cột Mã dịch vụ thông minh (Ưu tiên MA_DICH_VU -> MA... -> Cột đầu)
            col_in_id = None
            possible_names = ["MA_DICH_VU", "MA_DV", "MADICHVU", "MA_VATTU", "MA_THUOC"]

            for col in df_in.columns:
                if str(col).strip().upper() in possible_names:
                    col_in_id = col
                    break
            if not col_in_id:
                for col in df_in.columns:
                    if "MA" in str(col).upper():
                        col_in_id = col
                        break
            if not col_in_id:
                col_in_id = df_in.columns[0]
                self.log(f"⚠️ Cảnh báo: Dùng cột đầu tiên '{col_in_id}' làm mã.")
            else:
                self.log(f"-> Cột mã xác định: {col_in_id}")

            # 3. Lọc dữ liệu
            df_in['Check_ID'] = df_in[col_in_id].astype(str).str.strip()
            df_output = df_in[df_in['Check_ID'].isin(valid_ids)].copy()
            df_output.drop(columns=['Check_ID'], inplace=True)

            filtered_rows = len(df_output)

            # 4. Xuất file
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_filename = f"KetQua_Loc_ThuCong_{timestamp}.xlsx"
            save_path = os.path.join(os.path.dirname(in_path), output_filename)

            self.log("Đang lưu file...")
            df_output.to_excel(save_path, index=False)

            self.log(f"✅ XONG! Giữ lại {filtered_rows} dòng.")
            self.log(f"Lưu tại: {output_filename}")

            messagebox.showinfo("Thành công", f"Đã lọc xong!\nFile lưu tại:\n{save_path}")

        except Exception as e:
            self.log(f"❌ LỖI: {str(e)}")
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra:\n{str(e)}")

        finally:
            self.btn_process.config(state="normal", text="🚀 CHẠY LỌC DỮ LIỆU NGAY", bg=self.primary_color)