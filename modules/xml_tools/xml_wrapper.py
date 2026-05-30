import tkinter as tk
from tkinter import ttk
# Import 2 module con (Dùng dấu chấm . để biểu thị cùng thư mục)
from .xml_editor import XMLEditorFrame
from .xml_batch_edit import BatchEditXMLFrame


class XMLToolboxFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")

        # Tiêu đề chung (Tùy chọn, có thể bỏ nếu thấy thừa)
        # tk.Label(self, text="BỘ CÔNG CỤ XỬ LÝ XML QĐ130", font=("Segoe UI", 14, "bold"), bg="white", fg="#2c3e50").pack(pady=10)

        # TẠO HỆ THỐNG TAB
        style = ttk.Style()
        style.configure('TNotebook.Tab', font=('Segoe UI', 10, 'bold'), padding=[10, 5])

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=5)

        # --- TAB 1: SOI & SỬA CHI TIẾT ---
        self.tab1 = XMLEditorFrame(self.notebook)
        self.notebook.add(self.tab1, text="🔍 Soi & Sửa chi tiết (Editor)")

        # --- TAB 2: XỬ LÝ HÀNG LOẠT ---
        self.tab2 = BatchEditXMLFrame(self.notebook)
        self.notebook.add(self.tab2, text="⚡ Sửa hàng loạt (Batch)")