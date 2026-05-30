import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET
import base64
import os
import threading


class BatchEditXMLFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")
        self.xml_paths = []
        self.target_code_old = "25012"
        self.target_code_new = "250122"

        # --- TIÊU ĐỀ ---
        tk.Label(self, text="CÔNG CỤ SỬA HÀNG LOẠT MÃ CSKCB (XML1)",
                 font=("Segoe UI", 16, "bold"), bg="white", fg="#d35400").pack(pady=(20, 15))

        # --- 1. CẤU HÌNH ---
        config_frame = tk.LabelFrame(self, text=" 1. Cấu hình thay đổi ", font=("Segoe UI", 10, "bold"), bg="white",
                                     padx=15, pady=10)
        config_frame.pack(fill="x", padx=30)

        # Hiển thị quy tắc đổi
        f_rule = tk.Frame(config_frame, bg="white")
        f_rule.pack(fill="x")

        tk.Label(f_rule, text="Đổi giá trị thẻ ", bg="white", font=("Segoe UI", 10)).pack(side="left")
        tk.Label(f_rule, text="<MA_CSKCB>", bg="#ecf0f1", fg="#c0392b", font=("Consolas", 10, "bold")).pack(side="left")
        tk.Label(f_rule, text=" trong ", bg="white", font=("Segoe UI", 10)).pack(side="left")
        tk.Label(f_rule, text="XML1", bg="#ecf0f1", fg="blue", font=("Consolas", 10, "bold")).pack(side="left")

        tk.Label(f_rule, text=f": {self.target_code_old}  ➜  ", bg="white", font=("Segoe UI", 10)).pack(side="left")
        tk.Label(f_rule, text=self.target_code_new, bg="yellow", fg="red", font=("Segoe UI", 10, "bold")).pack(
            side="left")

        # --- 2. DANH SÁCH FILE ---
        list_frame = tk.Frame(self, bg="white")
        list_frame.pack(fill="both", expand=True, padx=30, pady=15)

        # Toolbar
        toolbar = tk.Frame(list_frame, bg="white")
        toolbar.pack(fill="x", pady=(0, 5))

        self.btn_select = tk.Button(toolbar, text="📂 Chọn nhiều file XML", command=self.select_files,
                                    bg="#3498db", fg="white", font=("Segoe UI", 10, "bold"), cursor="hand2")
        self.btn_select.pack(side="left")

        self.lbl_count = tk.Label(toolbar, text="0 file", bg="white", font=("Segoe UI", 10, "bold"))
        self.lbl_count.pack(side="right")

        # Treeview
        columns = ("stt", "filename", "status", "note")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=10)

        self.tree.heading("stt", text="#")
        self.tree.heading("filename", text="Tên File")
        self.tree.heading("status", text="Trạng thái")
        self.tree.heading("note", text="Ghi chú")

        self.tree.column("stt", width=40, anchor="center")
        self.tree.column("filename", width=300)
        self.tree.column("status", width=120, anchor="center")
        self.tree.column("note", width=250)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- 3. NÚT CHẠY ---
        bottom_frame = tk.Frame(self, bg="white")
        bottom_frame.pack(fill="x", padx=30, pady=(0, 20))

        self.progress = ttk.Progressbar(bottom_frame, orient="horizontal", length=100, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 10))

        self.btn_run = tk.Button(bottom_frame, text="🚀 THỰC HIỆN ĐỔI MÃ & LƯU FILE", command=self.start_processing,
                                 bg="#27ae60", fg="white", font=("Segoe UI", 11, "bold"), height=2, state="disabled")
        self.btn_run.pack(fill="x")

    # --- LOGIC ---
    def select_files(self):
        files = filedialog.askopenfilenames(filetypes=[("XML Files", "*.xml")])
        if files:
            self.xml_paths = list(files)
            self.lbl_count.config(text=f"{len(files)} file")
            self.btn_run.config(state="normal")

            # Xóa cũ nạp mới
            for item in self.tree.get_children():
                self.tree.delete(item)

            for idx, f in enumerate(files, 1):
                self.tree.insert("", "end", iid=idx - 1, values=(idx, os.path.basename(f), "Chờ", ""))

            self.progress['value'] = 0

    def start_processing(self):
        if not self.xml_paths: return
        self.btn_run.config(state="disabled", text="Đang xử lý...")
        self.btn_select.config(state="disabled")

        threading.Thread(target=self.process_thread, daemon=True).start()

    def process_thread(self):
        total = len(self.xml_paths)
        success_count = 0

        for i, xml_path in enumerate(self.xml_paths):
            fname = os.path.basename(xml_path)
            try:
                # 1. Tạo thư mục Output
                output_dir = os.path.join(os.path.dirname(xml_path), "Output_XML")
                if not os.path.exists(output_dir):
                    os.makedirs(output_dir)

                # 2. Parse XML Chính
                tree = ET.parse(xml_path)
                root = tree.getroot()

                is_modified = False

                # 3. Duyệt tìm XML1
                # Tìm tất cả thẻ HOSO -> FILEHOSO
                for hoso in root.findall(".//HOSO"):
                    for file_hoso in hoso.findall("FILEHOSO"):
                        loai_hs = file_hoso.find("LOAIHOSO")
                        noidung_tag = file_hoso.find("NOIDUNGFILE")

                        # Chỉ xử lý nếu là XML1
                        if loai_hs is not None and loai_hs.text.strip().upper() == "XML1" and noidung_tag is not None:
                            # 3a. Decode Base64
                            b64_str = noidung_tag.text
                            if not b64_str: continue

                            try:
                                decoded_xml = base64.b64decode(b64_str).decode('utf-8')

                                # 3b. Sửa nội dung bên trong XML1
                                # Cách an toàn: Parse XML con
                                inner_root = ET.fromstring(decoded_xml)

                                # Tìm thẻ MA_CSKCB (Lưu ý: XML1 có thể có namespace hoặc không, tìm mọi level)
                                # Thường XML1 cấu trúc phẳng, thẻ nằm ngay dưới root
                                ma_tag = inner_root.find(".//MA_CSKCB")

                                if ma_tag is not None and ma_tag.text == self.target_code_old:
                                    # THỰC HIỆN ĐỔI
                                    ma_tag.text = self.target_code_new
                                    is_modified = True

                                    # 3c. Encode lại Base64
                                    # Lưu ý encoding='unicode' để trả về string, không phải bytes
                                    new_inner_xml = ET.tostring(inner_root, encoding='unicode')
                                    new_b64 = base64.b64encode(new_inner_xml.encode('utf-8')).decode('utf-8')

                                    # Cập nhật lại vào thẻ gốc
                                    noidung_tag.text = new_b64

                            except Exception as inner_e:
                                print(f"Lỗi parse nội dung XML1 của {fname}: {inner_e}")
                                continue

                # 4. Lưu file nếu có thay đổi
                status = "Không có XML1/Không khớp mã"
                note = "Bỏ qua"

                if is_modified:
                    save_path = os.path.join(output_dir, fname)
                    tree.write(save_path, encoding="utf-8", xml_declaration=True)
                    status = "✅ Đã sửa"
                    note = f"Lưu tại Output_XML/{fname}"
                    success_count += 1

                self.tree.set(i, column="status", value=status)
                self.tree.set(i, column="note", value=note)

            except Exception as e:
                self.tree.set(i, column="status", value="❌ Lỗi File")
                self.tree.set(i, column="note", value=str(e))

            # Cập nhật tiến trình
            self.progress['value'] = ((i + 1) / total) * 100

        self.btn_run.config(state="normal", text="🚀 THỰC HIỆN ĐỔI MÃ & LƯU FILE")
        self.btn_select.config(state="normal")
        messagebox.showinfo("Hoàn tất", f"Đã xử lý xong {total} file.\nSửa thành công: {success_count} file.")


# Test
if __name__ == "__main__":
    root = tk.Tk()
    root.geometry("800x600")
    app = BatchEditXMLFrame(root)
    app.pack(fill="both", expand=True)
    root.mainloop()