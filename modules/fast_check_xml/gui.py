import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import requests
import threading
import os
import time
# Đảm bảo bạn import đúng đường dẫn logic
from .logic import build_payload

# =========================================================================
# === CẤU HÌNH API ===
# =========================================================================
URL_LOGIN = "https://mdinsight.vn/Api/SignIn"
URL_PUSH = "https://mdinsight.vn/Api/UploadFile"


class FastCheckXMLFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")
        self.xml_paths = []
        self.current_token = None
        self.is_running = False

        # --- TIÊU ĐỀ ---
        tk.Label(self, text="HỆ THỐNG KIỂM TRA XML TỰ ĐỘNG",
                 font=("Segoe UI", 16, "bold"), bg="white", fg="#c0392b").pack(pady=(20, 15))

        # =================================================================
        # 1. KHUNG XÁC THỰC (Hàng ngang - Tiết kiệm diện tích)
        # =================================================================
        auth_frame = tk.LabelFrame(self, text=" 1. Thiết lập kết nối ", font=("Segoe UI", 10, "bold"), bg="white",
                                   padx=10, pady=10)
        auth_frame.pack(fill="x", padx=30)

        # Container hàng ngang
        h_frame = tk.Frame(auth_frame, bg="white")
        h_frame.pack(fill="x")

        # Email
        tk.Label(h_frame, text="Email:", bg="white").pack(side="left")
        self.ent_email = tk.Entry(h_frame, width=25, font=("Consolas", 10))
        self.ent_email.pack(side="left", padx=(5, 15))

        # Pass
        tk.Label(h_frame, text="Pass:", bg="white").pack(side="left")
        self.ent_pass = tk.Entry(h_frame, width=20, font=("Consolas", 10), show="*")
        self.ent_pass.pack(side="left", padx=(5, 15))

        # Nút Login
        self.btn_login = tk.Button(h_frame, text="Kết nối Server", command=self.start_login_thread,
                                   bg="#2980b9", fg="white", font=("Segoe UI", 9, "bold"), width=15)
        self.btn_login.pack(side="left")

        # Trạng thái Token (Nhỏ gọn bên phải)
        self.lbl_token_status = tk.Label(h_frame, text="⚪ Chưa kết nối", font=("Segoe UI", 9, "italic"), bg="white",
                                         fg="gray")
        self.lbl_token_status.pack(side="left", padx=15)

        # =================================================================
        # 2. KHUNG DANH SÁCH FILE (Treeview)
        # =================================================================
        list_frame = tk.Frame(self, bg="white")
        list_frame.pack(fill="both", expand=True, padx=30, pady=15)

        # Toolbar nhỏ ở trên bảng
        toolbar = tk.Frame(list_frame, bg="white")
        toolbar.pack(fill="x", pady=(0, 5))

        # NÚT CHỌN FILE (Ghi rõ chức năng làm mới)
        self.btn_select = tk.Button(toolbar, text="📂 2. CHỌN FILE (Tạo danh sách mới)", command=self.select_files,
                                    bg="#7f8c8d", fg="white", font=("Segoe UI", 10), cursor="hand2")
        self.btn_select.pack(side="left")

        self.lbl_count = tk.Label(toolbar, text="Số lượng: 0 file", bg="white", font=("Segoe UI", 10, "bold"))
        self.lbl_count.pack(side="right")

        # Bảng Treeview
        columns = ("stt", "filename", "status", "detail")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=10)

        # Định nghĩa cột
        self.tree.heading("stt", text="#")
        self.tree.heading("filename", text="Tên File XML")
        self.tree.heading("status", text="Trạng thái")
        self.tree.heading("detail", text="Chi tiết Server trả về")

        self.tree.column("stt", width=40, anchor="center")
        self.tree.column("filename", width=250)
        self.tree.column("status", width=100, anchor="center")
        self.tree.column("detail", width=300)

        # Thanh cuộn
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # =================================================================
        # 3. TIẾN TRÌNH & HÀNH ĐỘNG
        # =================================================================
        bottom_frame = tk.Frame(self, bg="white")
        bottom_frame.pack(fill="x", padx=30, pady=(0, 20))

        # Thanh tiến trình (Progress Bar)
        self.progress = ttk.Progressbar(bottom_frame, orient="horizontal", length=100, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 10))

        # Nút Chạy (To & Nổi bật)
        self.btn_push = tk.Button(bottom_frame, text="🚀 3. BẮT ĐẦU ĐẨY DỮ LIỆU", command=self.start_push_thread,
                                  bg="#e74c3c", fg="white", font=("Segoe UI", 12, "bold"), height=2,
                                  state="disabled", cursor="hand2")
        self.btn_push.pack(fill="x")

        # Dòng trạng thái cuối cùng
        self.lbl_final_status = tk.Label(self, text="Sẵn sàng", bg="white", fg="gray")
        self.lbl_final_status.pack(side="bottom", pady=5)

    # =====================================================================
    # LOGIC XỬ LÝ
    # =====================================================================

    # --- 1. Đăng nhập ---
    def start_login_thread(self):
        threading.Thread(target=self.process_login, daemon=True).start()

    def process_login(self):
        email = self.ent_email.get().strip()
        password = self.ent_pass.get().strip()

        if not email or not password:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Email và Mật khẩu.")
            return

        self.lbl_token_status.config(text="⏳ Đang kết nối...", fg="#e67e22")
        try:
            resp = requests.post(URL_LOGIN, json={"email": email, "password": password}, timeout=10)
            data = resp.json()

            if resp.status_code == 200 and data.get("code") == 200:
                self.current_token = data.get("token")
                self.lbl_token_status.config(text="🟢 Đã kết nối", fg="#27ae60")
                if self.xml_paths:
                    self.btn_push.config(state="normal")
            else:
                self.lbl_token_status.config(text="🔴 Sai TK/MK", fg="red")
        except:
            self.lbl_token_status.config(text="🔴 Lỗi mạng", fg="red")

    # --- 2. Chọn file (Làm mới danh sách) ---
    def select_files(self):
        if self.is_running:
            return  # Không cho chọn khi đang chạy

        files = filedialog.askopenfilenames(filetypes=[("XML files", "*.xml")])
        if files:
            self.xml_paths = list(files)
            self.lbl_count.config(text=f"Số lượng: {len(files)} file")

            # Xóa sạch bảng cũ (Đây chính là logic 'Làm mới' tự động)
            for item in self.tree.get_children():
                self.tree.delete(item)

            # Nạp dữ liệu mới vào bảng (Trạng thái chờ)
            for idx, f in enumerate(files, start=1):
                fname = os.path.basename(f)
                self.tree.insert("", "end", iid=idx - 1, values=(idx, fname, "Chờ", "-"))

            # Reset thanh tiến trình
            self.progress['value'] = 0
            self.lbl_final_status.config(text="Đã chọn file mới. Sẵn sàng chạy.", fg="#2980b9")

            # Nếu đã có token thì bật nút chạy
            if self.current_token:
                self.btn_push.config(state="normal")
        else:
            # Nếu người dùng bấm hủy chọn, giữ nguyên danh sách cũ hoặc không làm gì
            pass

    # --- 3. Chạy tiến trình ---
    def start_push_thread(self):
        if not self.xml_paths: return
        self.is_running = True
        self.btn_push.config(state="disabled", text="⏳ ĐANG XỬ LÝ...", bg="#95a5a6")
        self.btn_select.config(state="disabled")  # Khóa nút chọn file

        threading.Thread(target=self.process_queue, daemon=True).start()

    def process_queue(self):
        total = len(self.xml_paths)
        headers = {"Content-Type": "application/json"}

        for i, xml_path in enumerate(self.xml_paths):
            # Cập nhật trạng thái "Đang chạy" trên bảng
            self.tree.set(i, column="status", value="⏳ Đang gửi...")
            self.tree.see(i)  # Tự động cuộn xuống dòng đang chạy

            file_name = os.path.basename(xml_path)
            status_text = "Lỗi"
            detail_text = ""

            try:
                # Gọi hàm build_payload từ logic.py
                payload = build_payload(xml_path, self.current_token)

                if payload:
                    resp = requests.post(URL_PUSH, data=payload, headers=headers, timeout=30)
                    if resp.status_code in [200, 201]:
                        status_text = "✅ Thành công"
                        detail_text = "Code 200 (OK)"
                    else:
                        status_text = "❌ Thất bại"
                        detail_text = f"HTTP {resp.status_code}"
                else:
                    detail_text = "Lỗi đọc file/đóng gói Base64"

            except Exception as e:
                detail_text = str(e)

            # Cập nhật kết quả vào bảng
            self.tree.set(i, column="status", value=status_text)
            self.tree.set(i, column="detail", value=detail_text)

            # Cập nhật thanh tiến trình
            percent = ((i + 1) / total) * 100
            self.progress['value'] = percent

            time.sleep(0.2)  # Nghỉ xíu cho giao diện mượt

        # --- KẾT THÚC ---
        self.is_running = False
        self.after(0, self.on_finish)

    def on_finish(self):
        self.btn_push.config(state="normal", text="🚀 3. BẮT ĐẦU ĐẨY DỮ LIỆU", bg="#e74c3c")
        self.btn_select.config(state="normal")  # Mở khóa nút chọn file

        # THÔNG BÁO ĐIỀU HƯỚNG NGƯỜI DÙNG
        self.lbl_final_status.config(text="Đã chạy xong. Hãy bấm 'CHỌN FILE' để làm danh sách mới.", fg="#27ae60",
                                     font=("Segoe UI", 10, "bold"))
        messagebox.showinfo("Hoàn tất", "Quá trình kiểm tra đã hoàn thành!\nVui lòng kiểm tra trạng thái trên bảng.")