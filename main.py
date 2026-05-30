import tkinter as tk
import os
import sys

# =========================================================================
# 1. IMPORT CÁC MODULE
# =========================================================================

# --- NHÓM BÁO CÁO (HTML REPORTS) ---
try:
    from modules.html_reports.mtg_error_list import ErrorModuleFrame
except ImportError:
    ErrorModuleFrame = None

try:
    from modules.html_reports.active_hospital import ActiveHospitalFrame
except ImportError:
    ActiveHospitalFrame = None



# --- NHÓM CHECK NHANH (FAST CHECK) ---
try:
    from modules.fast_check_xml.gui import FastCheckXMLFrame
except ImportError:
    FastCheckXMLFrame = None

# --- NHÓM CÔNG CỤ XML (XML TOOLS - WRAPPER) ---
# Đây là module chứa 2 Tab: Editor & Batch Edit
try:
    from modules.xml_tools.xml_wrapper import XMLToolboxFrame
except ImportError:
    XMLToolboxFrame = None

# --- MODULES: EXCEL TOOLS ---
try:
    from modules.excel_tools.manual_service_filter import ManualServiceFilterFrame
except ImportError:
    ManualServiceFilterFrame = None

# --- MODULE: DATABASE MANAGER ---
try:
    from modules.database_manager.import_master import ImportMasterFrame
except ImportError:
    ImportMasterFrame = None

# --- MODULE: DATABASE MANAGER (WRAPPER) ---
try:
    from modules.database_manager.db_wrapper import DatabaseWrapperFrame
except ImportError:
    DatabaseWrapperFrame = None
# =========================================================================

class MainApplication:
    def __init__(self, root):
        self.root = root
        self.root.title("MTG Tools Dashboard v3.0 - Professional")
        self.root.geometry("1150x700")
        self.root.configure(bg="#f4f7f6")

        self.load_app_icon()

        # --- SIDEBAR ---
        self.sidebar = tk.Frame(self.root, bg="#2c3e50", width=260)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        # Logo
        tk.Label(self.sidebar, text="MTG TOOLS", font=("Segoe UI", 18, "bold"),
                 bg="#2c3e50", fg="#1abc9c", pady=40).pack()

        self.menu_buttons = {}  # Lưu các nút thường
        self.sub_menu_buttons = {}  # Lưu các nút con trong menu xổ xuống
        self.current_key = None
        self.is_report_menu_open = False  # Trạng thái menu con (Đóng/Mở)

        # =================================================================
        # CẤU TRÚC MENU (ĐÃ TỐI ƯU GỌN GÀNG)
        # =================================================================

        # 1. MENU GROUP: "Lấy Báo Cáo" (Nút Cha)
        self.btn_reports = tk.Button(self.sidebar, text=" Lấy Báo Cáo", font=("Segoe UI", 11, "bold"),
                                     bg="#34495e", fg="#ecf0f1", bd=0, padx=25, pady=15,
                                     anchor="w", command=self.toggle_report_menu, cursor="hand2")
        self.btn_reports.pack(fill="x", pady=(0, 1))

        # Frame chứa các nút con (Mặc định ẩn)
        self.frame_sub_menu = tk.Frame(self.sidebar, bg="#2c3e50")

        # Các nút con
        self.create_sub_menu_button("Phân Loại Lỗi BHYT", "error_tool", self.show_error_module)
        self.create_sub_menu_button("Hoạt động 7 ngày", "active_hospital", self.show_active_hospital)


        # 2. CÁC MENU CHỨC NĂNG CHÍNH
        self.create_menu_button("Kiểm Tra Nhanh XML", "fast_check", self.show_fast_check)

        # [MỚI] Nút này sẽ mở giao diện có 2 Tab (Editor + Batch)
        self.create_menu_button("Bộ Công Cụ XML", "xml_tools", self.show_xml_tools)

        # Thêm vào dưới cùng sidebar
        self.create_menu_button("Lọc Dịch vụ Thủ công", "excel_filter", self.show_excel_filter)

        self.create_menu_button("Nạp Danh mục Chuẩn", "db_master", self.show_db_master)
        # Footer
        tk.Label(self.sidebar, text="v3.0 Stable", font=("Segoe UI", 8),
                 bg="#2c3e50", fg="#95a5a6").pack(side="bottom", pady=10)

        # --- CONTENT AREA ---
        self.content_area = tk.Frame(self.root, bg="white", bd=0)
        self.content_area.pack(side="right", expand=True, fill="both", padx=20, pady=20)

        self.welcome_msg = tk.Label(self.content_area, text="Chào mừng!\nVui lòng chọn chức năng từ menu.",
                                    font=("Segoe UI", 14), bg="white", fg="#bdc3c7", justify="center")
        self.welcome_msg.pack(expand=True)
        self.active_module = None

    # --- LOGIC MENU ĐA CẤP ---
    def toggle_report_menu(self):
        if self.is_report_menu_open:
            self.frame_sub_menu.pack_forget()
            self.btn_reports.config(text=" Lấy Báo Cáo", bg="#34495e")
            self.is_report_menu_open = False
        else:
            self.frame_sub_menu.pack(fill="x", after=self.btn_reports)
            self.btn_reports.config(text="▼ Lấy Báo Cáo", bg="#2c3e50")  # Thêm dấu mũi tên cho đẹp
            self.is_report_menu_open = True

    def create_sub_menu_button(self, text, key, command):
        btn = tk.Button(self.frame_sub_menu, text=f"      • {text}", font=("Segoe UI", 10),
                        bg="#233140", fg="#bdc3c7", bd=0, padx=25, pady=10,
                        anchor="w", command=command, cursor="hand2")
        btn.pack(fill="x")

        # Hover effect
        btn.bind("<Enter>", lambda e: btn.config(fg="white", bg="#1abc9c") if key != self.current_key else None)
        btn.bind("<Leave>", lambda e: btn.config(fg="#bdc3c7", bg="#233140") if key != self.current_key else None)
        self.sub_menu_buttons[key] = btn

    # --- HÀM HỖ TRỢ ---
    def load_app_icon(self):
        try:
            if getattr(sys, 'frozen', False):
                base_dir = sys._MEIPASS
            else:
                base_dir = os.path.dirname(os.path.abspath(__file__))
            icon_path = os.path.join(base_dir, "assets", "mtg_icon.ico")
            if os.path.exists(icon_path): self.root.iconbitmap(icon_path)
        except Exception:
            pass

    def create_menu_button(self, text, key, command):
        btn = tk.Button(self.sidebar, text=f"  {text}", font=("Segoe UI", 11),
                        bg="#2c3e50", fg="#ecf0f1", bd=0, padx=25, pady=15,
                        anchor="w", command=command, cursor="hand2")
        btn.pack(fill="x")

        # Hover effect
        btn.bind("<Enter>", lambda e: btn.config(bg="#34495e") if key != self.current_key else None)
        btn.bind("<Leave>", lambda e: btn.config(bg="#2c3e50") if key != self.current_key else None)
        self.menu_buttons[key] = btn

    def update_highlight(self, active_key):
        self.current_key = active_key

        # Reset nút chính
        for key, btn in self.menu_buttons.items():
            btn.config(bg="#1abc9c" if key == active_key else "#2c3e50",
                       fg="white" if key == active_key else "#ecf0f1")

        # Reset nút con
        for key, btn in self.sub_menu_buttons.items():
            btn.config(bg="#16a085" if key == active_key else "#233140",
                       fg="white" if key == active_key else "#bdc3c7")

    def clear_content(self):
        if self.welcome_msg:
            self.welcome_msg.destroy()
            self.welcome_msg = None
        if self.active_module:
            self.active_module.destroy()
            self.active_module = None

    # --- CÁC HÀM HIỂN THỊ MODULE ---
    def show_error_module(self):
        self.update_highlight("error_tool")
        self.clear_content()
        if ErrorModuleFrame:
            self.active_module = ErrorModuleFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("html_reports/mtg_error_list.py")

    def show_active_hospital(self):
        self.update_highlight("active_hospital")
        self.clear_content()
        if ActiveHospitalFrame:
            self.active_module = ActiveHospitalFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("html_reports/active_hospital.py")


    def show_fast_check(self):
        self.update_highlight("fast_check")
        self.clear_content()
        if FastCheckXMLFrame:
            self.active_module = FastCheckXMLFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("fast_check_xml/gui.py")

    # [MỚI] Hàm hiển thị Bộ công cụ XML (Tabbed Wrapper)
    def show_xml_tools(self):
        self.update_highlight("xml_tools")
        self.clear_content()
        if XMLToolboxFrame:
            self.active_module = XMLToolboxFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("modules/xml_tools/xml_wrapper.py")

    def show_excel_filter(self):
        self.update_highlight("excel_filter")
        self.clear_content()
        if ManualServiceFilterFrame:
            self.active_module = ManualServiceFilterFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("modules/excel_tools/manual_service_filter.py")

    def show_db_master(self):
        self.update_highlight("db_master")
        self.clear_content()
        if DatabaseWrapperFrame:
            self.active_module = DatabaseWrapperFrame(self.content_area)
            self.active_module.pack(expand=True, fill="both")
        else:
            self.show_error_message("modules/database_manager/db_wrapper.py")

    def show_error_message(self, path):
        tk.Label(self.content_area, text=f"LỖI: Không tìm thấy module {path}\nVui lòng kiểm tra lại thư mục code.",
                 fg="red", font=("Segoe UI", 12)).pack(pady=50)


if __name__ == "__main__":
    root = tk.Tk()
    app = MainApplication(root)
    root.mainloop()