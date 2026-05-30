import tkinter as tk
from .view_master import ViewMasterFrame

class DatabaseWrapperFrame(tk.Frame):
    def __init__(self, parent):
        super().__init__(parent, bg="white")

        # Tiêu đề chung
        tk.Label(self, text="QUẢN TRỊ DỮ LIỆU DANH MỤC (MASTER DATA)",
                 font=("Segoe UI", 14, "bold"), bg="white", fg="#8e44ad").pack(pady=(10, 5))

        # Gọi thẳng Frame View (Vì giờ nó đã cân tất cả mọi việc)
        self.view_frame = ViewMasterFrame(self)
        self.view_frame.pack(fill="both", expand=True, padx=10, pady=5)