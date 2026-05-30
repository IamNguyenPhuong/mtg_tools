import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET
import base64
import os


class XMLEditorFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")
        self.tree = None
        self.root_xml = None
        self.current_file_path = None
        self.file_map = {}  # Mapping: Tên hiển thị -> Element XML
        self.current_key = None  # Key hiện tại đang chọn trong Dropdown

        # --- GIAO DIỆN ---
        tk.Label(self, text="TRÌNH CHỈNH SỬA XML QĐ130 (AUTO BASE64)",
                 font=("Segoe UI", 16, "bold"), bg="white", fg="#8e44ad").pack(pady=10)

        # 1. KHUNG CHỌN FILE
        top_frame = tk.Frame(self, bg="white")
        top_frame.pack(fill="x", padx=20)

        self.btn_select = tk.Button(top_frame, text="1. Chọn File XML Gốc", command=self.load_xml,
                                    bg="#2980b9", fg="white", font=("Segoe UI", 10, "bold"), width=20)
        self.btn_select.pack(side="left", padx=5)

        self.lbl_path = tk.Label(top_frame, text="Chưa chọn file", font=("Segoe UI", 9, "italic"), bg="white",
                                 fg="gray")
        self.lbl_path.pack(side="left", padx=10)

        # 2. KHUNG CHỌN LOẠI HỒ SƠ
        nav_frame = tk.LabelFrame(self, text=" 2. Chọn dữ liệu bên trong để sửa ", font=("Segoe UI", 10, "bold"),
                                  bg="white", padx=10, pady=5)
        nav_frame.pack(fill="x", padx=20, pady=5)

        self.combo_files = ttk.Combobox(nav_frame, state="readonly", font=("Segoe UI", 10), width=50)
        self.combo_files.pack(side="left", fill="x", expand=True, padx=5)
        self.combo_files.bind("<<ComboboxSelected>>", self.on_file_select)

        # =================================================================
        # [MỚI] 3. KHUNG TÌM KIẾM & EDITOR
        # =================================================================
        editor_group = tk.LabelFrame(self, text=" 3. Nội dung (Đã tự động giải mã) ", font=("Segoe UI", 10, "bold"),
                                     bg="white", padx=10, pady=5)
        editor_group.pack(fill="both", expand=True, padx=20, pady=5)

        # --- Thanh tìm kiếm (Mới thêm) ---
        search_frame = tk.Frame(editor_group, bg="white")
        search_frame.pack(fill="x", pady=(0, 5))

        tk.Label(search_frame, text="Tìm kiếm:", bg="white", font=("Segoe UI", 9)).pack(side="left")

        self.ent_search = tk.Entry(search_frame, font=("Segoe UI", 9), width=30)
        self.ent_search.pack(side="left", padx=5)
        self.ent_search.bind("<Return>", lambda event: self.perform_search())  # Enter để tìm

        self.btn_search = tk.Button(search_frame, text="Tìm & Tô màu", command=self.perform_search,
                                    bg="#f1c40f", fg="black", font=("Segoe UI", 9), width=12)
        self.btn_search.pack(side="left", padx=2)

        self.btn_clear_search = tk.Button(search_frame, text="Xóa tô màu", command=self.clear_highlight,
                                          bg="#ecf0f1", fg="black", font=("Segoe UI", 9))
        self.btn_clear_search.pack(side="left", padx=2)

        # --- Editor ---
        scrollbar = tk.Scrollbar(editor_group)
        scrollbar.pack(side="right", fill="y")

        self.text_editor = tk.Text(editor_group, font=("Consolas", 10), undo=True, yscrollcommand=scrollbar.set)
        self.text_editor.pack(fill="both", expand=True)
        scrollbar.config(command=self.text_editor.yview)

        # Cấu hình màu highlight (Màu vàng, chữ đen)
        self.text_editor.tag_config("search_highlight", background="#ffff00", foreground="black")

        # 4. KHUNG NÚT LƯU
        btn_frame = tk.Frame(self, bg="white")
        btn_frame.pack(fill="x", padx=20, pady=15)

        self.btn_save = tk.Button(btn_frame, text="LƯU FILE XML (ENCODE & SAVE)", command=self.save_to_disk,
                                  bg="#27ae60", fg="white", font=("Segoe UI", 11, "bold"), height=2)
        self.btn_save.pack(fill="x")

    # --- LOGIC TÌM KIẾM (MỚI) ---
    def perform_search(self):
        """Tìm kiếm text và highlight"""
        # 1. Xóa highlight cũ
        self.clear_highlight()

        keyword = self.ent_search.get()
        if not keyword:
            return

        # 2. Bắt đầu tìm kiếm
        start_pos = '1.0'
        first_match = None
        count = 0

        while True:
            # Tìm vị trí xuất hiện tiếp theo
            start_pos = self.text_editor.search(keyword, start_pos, stopindex=tk.END)
            if not start_pos:
                break

            # Tính vị trí kết thúc của từ khóa (start + độ dài)
            end_pos = f"{start_pos}+{len(keyword)}c"

            # Thêm tag highlight
            self.text_editor.tag_add("search_highlight", start_pos, end_pos)

            # Lưu vị trí đầu tiên tìm thấy để cuộn tới
            if first_match is None:
                first_match = start_pos

            count += 1
            start_pos = end_pos  # Tiếp tục tìm từ sau vị trí này

        # 3. Thông báo và cuộn
        if count > 0:
            self.text_editor.see(first_match)  # Cuộn đến kết quả đầu tiên
            messagebox.showinfo("Kết quả", f"Tìm thấy {count} kết quả.")
        else:
            messagebox.showinfo("Kết quả", "Không tìm thấy từ khóa này.")

    def clear_highlight(self):
        """Xóa toàn bộ màu tô"""
        self.text_editor.tag_remove("search_highlight", "1.0", tk.END)

    # --- LOGIC XỬ LÝ XML (GIỮ NGUYÊN) ---

    def load_xml(self):
        file_path = filedialog.askopenfilename(filetypes=[("XML Files", "*.xml")])
        if not file_path:
            return

        try:
            self.tree = ET.parse(file_path)
            self.root_xml = self.tree.getroot()
            self.current_file_path = file_path
            self.lbl_path.config(text=os.path.basename(file_path), fg="black")

            self.text_editor.delete("1.0", tk.END)
            self.ent_search.delete(0, tk.END)  # Xóa ô tìm kiếm
            self.current_key = None

            self.scan_inner_files()

        except Exception as e:
            messagebox.showerror("Lỗi đọc file", f"Không thể đọc file XML:\n{str(e)}")

    def scan_inner_files(self):
        self.file_map = {}
        values = []

        for h_idx, hoso in enumerate(self.root_xml.findall('.//HOSO')):
            for f_idx, file_hoso in enumerate(hoso.findall('FILEHOSO')):
                loai_tag = file_hoso.find('LOAIHOSO')
                noidung_tag = file_hoso.find('NOIDUNGFILE')

                if loai_tag is not None and noidung_tag is not None:
                    loai_text = loai_tag.text
                    key = f"[HS {h_idx + 1}] {loai_text}"
                    values.append(key)
                    self.file_map[key] = noidung_tag

        if values:
            self.combo_files['values'] = values
            self.combo_files.current(0)
            self.load_content_to_editor(values[0])
            messagebox.showinfo("Thành công", f"Đã tìm thấy {len(values)} file thành phần.")
        else:
            messagebox.showwarning("Cảnh báo", "Không tìm thấy thẻ <FILEHOSO> nào trong file này.")

    def on_file_select(self, event):
        new_key = self.combo_files.get()
        if self.current_key:
            self.commit_changes_to_memory(self.current_key)
        self.load_content_to_editor(new_key)

    def load_content_to_editor(self, key):
        self.current_key = key
        element = self.file_map.get(key)
        if element is None: return

        base64_str = element.text if element.text else ""

        self.text_editor.delete("1.0", tk.END)
        self.clear_highlight()  # Xóa highlight cũ khi chuyển file

        try:
            if not base64_str.strip(): return
            decoded_bytes = base64.b64decode(base64_str)
            decoded_text = decoded_bytes.decode('utf-8')
            self.text_editor.insert("1.0", decoded_text)
        except Exception as e:
            self.text_editor.insert("1.0", f"ERROR DECODING: {str(e)}")

    def commit_changes_to_memory(self, key):
        if key not in self.file_map: return
        content = self.text_editor.get("1.0", tk.END).strip()
        try:
            encoded_bytes = base64.b64encode(content.encode('utf-8'))
            encoded_str = encoded_bytes.decode('utf-8')
            self.file_map[key].text = encoded_str
        except Exception as e:
            print(f"Lỗi encode: {e}")

    def save_to_disk(self):
        if not self.current_file_path: return
        if self.current_key:
            self.commit_changes_to_memory(self.current_key)

        try:
            save_path = filedialog.asksaveasfilename(defaultextension=".xml",
                                                     filetypes=[("XML Files", "*.xml")],
                                                     initialfile=f"EDITED_{os.path.basename(self.current_file_path)}")
            if save_path:
                self.tree.write(save_path, encoding="utf-8", xml_declaration=True)
                messagebox.showinfo("Thành công", f"Đã Encode và Lưu file tại:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Lỗi Lưu", f"Không thể ghi file:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = XMLEditorFrame(root)
    app.pack(fill="both", expand=True)
    root.mainloop()