import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import os
import math
import threading  # Dùng để chạy ngầm tiến trình nhập liệu


class ViewMasterFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")

        # Đường dẫn file chuẩn
        self.db_path = os.path.join("assets/sample_data", "Toan_Bo_Dich_Vu_KCB.xlsx")
        self.df_data = None
        self.df_filtered = None

        # Cấu hình phân trang
        self.current_page = 1
        self.rows_per_page = 50
        self.total_pages = 1

        # --- TOOLBAR ---
        toolbar = tk.Frame(self, bg="white", pady=10)
        toolbar.pack(fill="x", padx=20)

        tk.Label(toolbar, text="🔍 Tìm kiếm:", bg="white", font=("Segoe UI", 10)).pack(side="left")

        self.entry_search = tk.Entry(toolbar, width=30, font=("Segoe UI", 10))
        self.entry_search.pack(side="left", padx=10)
        self.entry_search.bind("<Return>", lambda e: self.search_data())

        btn_search = tk.Button(toolbar, text="Tìm", command=self.search_data, bg="#3498db", fg="white", width=8)
        btn_search.pack(side="left")

        # --- CÁC NÚT CHỨC NĂNG (Bên phải) ---

        # 1. Nút Tải lại
        btn_reload = tk.Button(toolbar, text="🔄 Tải lại", command=self.load_data, bg="#27ae60", fg="white")
        btn_reload.pack(side="right", padx=2)

        # 2. Nút Xuất Excel
        btn_export = tk.Button(toolbar, text="📥 Xuất Excel", command=self.export_to_excel, bg="#217346", fg="white")
        btn_export.pack(side="right", padx=2)

        # 3. [MỚI] Nút Nạp Dữ Liệu (Màu Tím nổi bật)
        btn_import = tk.Button(toolbar, text="➕ Nạp Dữ Liệu", command=self.import_data, bg="#8e44ad", fg="white")
        btn_import.pack(side="right", padx=2)

        # --- TABLE ---
        table_frame = tk.Frame(self, bg="white")
        table_frame.pack(fill="both", expand=True, padx=20, pady=10)

        columns = ("stt", "ma", "ten")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=18)

        self.tree.heading("stt", text="#")
        self.tree.heading("ma", text="MÃ DỊCH VỤ")
        self.tree.heading("ten", text="TÊN DỊCH VỤ")

        # Cấu hình cột
        self.tree.column("stt", width=50, minwidth=50, stretch=False, anchor="center")
        self.tree.column("ma", width=150, minwidth=150, stretch=False, anchor="center")
        self.tree.column("ten", width=500, minwidth=300, stretch=True)

        # Cấu hình màu sắc
        self.tree.tag_configure('odd', background='white')
        self.tree.tag_configure('even', background='#e8f0fe')

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- CONTEXT MENU ---
        self.context_menu = tk.Menu(self, tearoff=0)
        self.context_menu.add_command(label="📋 Copy Mã dịch vụ", command=self.copy_ma)
        self.context_menu.add_command(label="📝 Copy Tên dịch vụ", command=self.copy_ten)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📑 Copy Cả dòng", command=self.copy_row)

        self.tree.bind("<Button-3>", self.show_context_menu)
        self.tree.bind("<Control-c>", lambda e: self.copy_ma())

        # --- PAGINATION ---
        pagination_frame = tk.Frame(self, bg="#f8f9fa", pady=5, padx=10)
        pagination_frame.pack(fill="x", padx=20, pady=(0, 10), side="bottom")

        self.btn_first = tk.Button(pagination_frame, text="<<", command=self.first_page, width=4)
        self.btn_first.pack(side="left", padx=2)

        self.btn_prev = tk.Button(pagination_frame, text="<", command=self.prev_page, width=4)
        self.btn_prev.pack(side="left", padx=2)

        self.lbl_page_info = tk.Label(pagination_frame, text="Trang 0/0", bg="#f8f9fa", font=("Segoe UI", 10, "bold"),
                                      width=15)
        self.lbl_page_info.pack(side="left", padx=10)

        self.btn_next = tk.Button(pagination_frame, text=">", command=self.next_page, width=4)
        self.btn_next.pack(side="left", padx=2)

        self.btn_last = tk.Button(pagination_frame, text=">>", command=self.last_page, width=4)
        self.btn_last.pack(side="left", padx=2)

        tk.Label(pagination_frame, text="Hiển thị:", bg="#f8f9fa").pack(side="left", padx=(20, 5))
        self.cmb_rows = ttk.Combobox(pagination_frame, values=[20, 50, 100, 200, 500, 1000], width=5, state="readonly")
        self.cmb_rows.set(50)
        self.cmb_rows.pack(side="left")
        self.cmb_rows.bind("<<ComboboxSelected>>", self.change_rows_per_page)

        self.lbl_status = tk.Label(self, text="Sẵn sàng", bg="white", fg="gray", font=("Segoe UI", 9, "italic"))
        self.lbl_status.pack(side="bottom", pady=2)

        self.load_data()

    # ==========================================================
    # PHẦN 1: LOGIC NẠP DỮ LIỆU (IMPORT) - ĐÃ GỘP TỪ FILE CŨ
    # ==========================================================
    def import_data(self):
        # 1. Chọn file
        file_path = filedialog.askopenfilename(
            title="Chọn file danh mục để nạp",
            filetypes=[("Data Files", "*.xlsx *.xls *.csv")]
        )
        if not file_path:
            return

        # 2. Chuyển trạng thái sang "Đang xử lý"
        self.lbl_status.config(text="⏳ Đang xử lý gộp dữ liệu... Vui lòng đợi.", fg="#d35400")

        # 3. Chạy luồng riêng để không đơ giao diện
        threading.Thread(target=self.process_import_thread, args=(file_path,), daemon=True).start()

    def process_import_thread(self, file_path):
        try:
            # Đọc file mới
            if file_path.lower().endswith(".csv"):
                df_new = pd.read_csv(file_path)
            else:
                df_new = pd.read_excel(file_path)

            # Chuẩn hóa tên cột
            df_new.columns = [str(col).strip().upper() for col in df_new.columns]

            # Kiểm tra cột bắt buộc
            required_cols = ["MA_DICH_VU", "TEN_DICH_VU"]
            missing = [col for col in required_cols if col not in df_new.columns]
            if missing:
                raise ValueError(f"File thiếu cột: {', '.join(missing)}")

            df_new = df_new[required_cols].copy()
            df_new.dropna(subset=['MA_DICH_VU'], inplace=True)
            df_new['MA_DICH_VU'] = df_new['MA_DICH_VU'].astype(str).str.strip()

            # Đọc kho cũ
            df_old = pd.DataFrame()
            if os.path.exists(self.db_path):
                try:
                    df_old = pd.read_excel(self.db_path)
                    df_old['MA_DICH_VU'] = df_old['MA_DICH_VU'].astype(str).str.strip()
                except:
                    pass  # Nếu lỗi thì coi như kho trống

            # Gộp và lọc trùng (Ưu tiên cái mới nhất)
            if not df_old.empty:
                df_combined = pd.concat([df_old, df_new], ignore_index=True)
            else:
                df_combined = df_new

            df_final = df_combined.drop_duplicates(subset=['MA_DICH_VU'], keep='last')

            # Thống kê
            total_rows = len(df_final)
            added_rows = total_rows - len(df_old)

            # Lưu lại
            folder = os.path.dirname(self.db_path)
            if not os.path.exists(folder):
                os.makedirs(folder)

            df_final.to_excel(self.db_path, index=False)

            # Báo thành công (Quay về luồng chính UI)
            self.after(0, lambda: self.import_success(total_rows, added_rows))

        except Exception as e:
            self.after(0, lambda: self.import_error(str(e)))

    def import_success(self, total, added):
        msg = f"✅ Đã gộp xong!\nTổng số: {total:,} dịch vụ.\nĐã thêm/cập nhật: {added} dòng."
        messagebox.showinfo("Thành công", msg)

        # Tự động reload lại bảng để thấy dữ liệu mới ngay lập tức
        self.load_data()

    def import_error(self, error_msg):
        self.lbl_status.config(text="❌ Lỗi khi nhập liệu", fg="red")
        messagebox.showerror("Lỗi Import", f"Chi tiết lỗi:\n{error_msg}")

    # ==========================================================
    # PHẦN 2: LOGIC XUẤT EXCEL (GIỮ NGUYÊN)
    # ==========================================================
    def export_to_excel(self):
        if self.df_filtered is None or self.df_filtered.empty:
            messagebox.showwarning("Cảnh báo", "Không có dữ liệu để xuất!")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")],
            title="Lưu file Danh sách Dịch vụ"
        )

        if file_path:
            try:
                self.df_filtered.to_excel(file_path, index=False)
                messagebox.showinfo("Thành công", f"Đã xuất file thành công tại:\n{file_path}")
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể lưu file:\n{str(e)}")

    # ==========================================================
    # PHẦN 3: LOGIC HIỂN THỊ VÀ XỬ LÝ UI (GIỮ NGUYÊN)
    # ==========================================================
    def show_context_menu(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.context_menu.post(event.x_root, event.y_root)

    def copy_to_clipboard(self, content):
        self.clipboard_clear()
        self.clipboard_append(content)
        self.update()
        self.lbl_status.config(text=f"✅ Đã copy: {content}", fg="#27ae60")

    def get_selected_values(self):
        selected_item = self.tree.selection()
        if selected_item:
            return self.tree.item(selected_item[0], 'values')
        return None

    def copy_ma(self):
        values = self.get_selected_values()
        if values:
            self.copy_to_clipboard(values[1])

    def copy_ten(self):
        values = self.get_selected_values()
        if values:
            self.copy_to_clipboard(values[2])

    def copy_row(self):
        values = self.get_selected_values()
        if values:
            text = f"{values[1]}\t{values[2]}"
            self.copy_to_clipboard(text)

    def load_data(self):
        # Reset status
        self.lbl_status.config(text="Đang tải dữ liệu...", fg="blue")
        self.update()

        if not os.path.exists(self.db_path):
            self.lbl_status.config(text="⚠️ Chưa có file dữ liệu chuẩn (Hãy bấm Nạp Dữ Liệu).", fg="red")
            # Clear bảng
            for item in self.tree.get_children(): self.tree.delete(item)
            return

        try:
            self.df_data = pd.read_excel(self.db_path)
            self.df_data.columns = [str(col).strip().upper() for col in self.df_data.columns]

            self.df_data['MA_DICH_VU'] = self.df_data['MA_DICH_VU'].astype(str)
            self.df_data['TEN_DICH_VU'] = self.df_data['TEN_DICH_VU'].astype(str)
            self.df_data.sort_values(by='MA_DICH_VU', ascending=True, inplace=True)

            self.df_filtered = self.df_data.copy()
            self.search_data()

        except Exception as e:
            self.lbl_status.config(text="Lỗi đọc file!", fg="red")
            messagebox.showerror("Lỗi", f"Không đọc được file Excel:\n{e}")

    def search_data(self):
        if self.df_data is None: return

        keyword = self.entry_search.get().lower().strip()

        if not keyword:
            self.df_filtered = self.df_data.copy()
        else:
            mask = self.df_data['MA_DICH_VU'].str.lower().str.contains(keyword, regex=False, na=False) | \
                   self.df_data['TEN_DICH_VU'].str.lower().str.contains(keyword, regex=False, na=False)
            self.df_filtered = self.df_data[mask]

        self.current_page = 1
        self.update_table()

    def update_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        total_rows = len(self.df_filtered)
        if total_rows == 0:
            self.lbl_page_info.config(text="0/0")
            self.lbl_status.config(text="Không tìm thấy kết quả nào.")
            self.toggle_buttons(state="disabled")
            return

        try:
            self.rows_per_page = int(self.cmb_rows.get())
        except:
            self.rows_per_page = 50

        self.total_pages = math.ceil(total_rows / self.rows_per_page)

        if self.current_page > self.total_pages: self.current_page = self.total_pages
        if self.current_page < 1: self.current_page = 1

        start_index = (self.current_page - 1) * self.rows_per_page
        end_index = start_index + self.rows_per_page

        df_page = self.df_filtered.iloc[start_index:end_index]

        for i, (idx, row) in enumerate(df_page.iterrows()):
            stt = start_index + i + 1
            ma = str(row.get("MA_DICH_VU", ""))
            ten = str(row.get("TEN_DICH_VU", ""))

            tag = 'even' if i % 2 == 0 else 'odd'
            self.tree.insert("", "end", values=(stt, ma, ten), tags=(tag,))

        self.lbl_page_info.config(text=f"Trang {self.current_page}/{self.total_pages}")
        self.lbl_status.config(
            text=f"Hiển thị dòng {start_index + 1} - {min(end_index, total_rows)} trên tổng {total_rows} kết quả.")

        self.update_buttons_state()

    def update_buttons_state(self):
        if self.current_page == 1:
            self.btn_first.config(state="disabled")
            self.btn_prev.config(state="disabled")
        else:
            self.btn_first.config(state="normal")
            self.btn_prev.config(state="normal")

        if self.current_page == self.total_pages:
            self.btn_next.config(state="disabled")
            self.btn_last.config(state="disabled")
        else:
            self.btn_next.config(state="normal")
            self.btn_last.config(state="normal")

    def toggle_buttons(self, state):
        self.btn_first.config(state=state)
        self.btn_prev.config(state=state)
        self.btn_next.config(state=state)
        self.btn_last.config(state=state)

    def prev_page(self):
        if self.current_page > 1:
            self.current_page -= 1
            self.update_table()

    def next_page(self):
        if self.current_page < self.total_pages:
            self.current_page += 1
            self.update_table()

    def first_page(self):
        self.current_page = 1
        self.update_table()

    def last_page(self):
        self.current_page = self.total_pages
        self.update_table()

    def change_rows_per_page(self, event):
        self.current_page = 1
        self.update_table()