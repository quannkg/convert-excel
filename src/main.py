import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime
import threading
import os
import sys
import json
from pathlib import Path
from converter import ExcelConverter

# Constant mappings from user screenshot
TYPE_LABELS = {
    "1": "Tài sản đặc biệt",
    "2": "Tài sản chuyên dùng",
    "3": "Tài sản phục vụ công tác quản lý"
}

GROUP_LABELS = {
    "01": "01 - Đất",
    "02": "02 - Nhà, công trình xây dựng",
    "03": "03 - Vật kiến trúc",
    "04": "04 - Xe ô tô",
    "05": "05 - Xe mô tô",
    "06": "06 - Phương tiện đường thủy",
    "07": "07 - Phương tiện đường không",
    "08": "08 - Phương tiện vận tải khác",
    "09": "09 - Vũ khí, khí tài, công cụ hỗ trợ",
    "10": "10 - Thiết bị kỹ thuật nghiệp vụ",
    "11": "11 - Máy móc thiết bị",
    "12": "12 - Tài sản khác",
    "13": "13 - Vật tiêu hao"
}

# Mapping Type to Groups based on user provided lists
TYPE_TO_GROUPS = {
    "1": ["01", "02", "04", "06", "07", "08", "09", "10", "13"],
    "2": ["01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "13"],
    "3": ["01", "02", "03", "04", "05", "06", "08", "11", "12", "13"]
}

class ExcelConvertTool:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Excel Template Conversion Tool - H01 TSC")
        self.root.geometry("900x750")
        self.root.resizable(True, True)

        # Base paths - Handle both script and frozen EXE modes
        if getattr(sys, 'frozen', False):
            # If running as a PyInstaller EXE, use the directory of the executable
            self.base_dir = Path(sys.executable).parent
        else:
            # If running as a script, use the project root (parent of src/)
            self.base_dir = Path(__file__).resolve().parent.parent
            
        # Schema paths - Look for schema files in the base directory
        sys_std = str(self.base_dir / "asset-import-schemas.json")
        sys_open = str(self.base_dir / "asset-import-open-balance-schemas.json")

        self.schema_paths = {
            "Mẫu Import Tài Sản (Mặc định)": sys_std,
            "Mẫu Import Số Dư Đầu Kỳ": sys_open
        }

        # Variables
        self.schema_name_var = tk.StringVar(value="Mẫu Import Tài Sản (Mặc định)")
        self.type_var = tk.StringVar(value="Tất cả")
        self.group_var = tk.StringVar(value="Tất cả")
        
        self.source_file_var = tk.StringVar(value="")
        self.output_path_var = tk.StringVar(value="")
        self.config_file_var = tk.StringVar(value="") 
        
        self._auto_detect_config()
        self.setup_ui()

    def _auto_detect_config(self):
        # Look for config in base directory or current working directory
        candidates = [
            self.base_dir / "tool-config.json", 
            Path.cwd() / "tool-config.json"
        ]
        for p in candidates:
            if p.exists():
                self.config_file_var.set(str(p))
                return

    def update_group_options(self, *args):
        """Filters the Group list based on selected Type"""
        selected_type = self.type_var.get()
        
        available_groups = ["Tất cả"]
        if selected_type == "Tất cả":
            available_groups.extend([GROUP_LABELS[k] for k in sorted(GROUP_LABELS.keys())])
        else:
            # Re-map "Tài sản đặc biệt" -> "1"
            type_code = next((k for k, v in TYPE_LABELS.items() if v == selected_type), None)
            if type_code:
                group_codes = TYPE_TO_GROUPS.get(type_code, [])
                available_groups.extend([GROUP_LABELS[c] for c in group_codes if c in GROUP_LABELS])
        
        self.group_dropdown['values'] = available_groups
        self.group_var.set("Tất cả")

    def setup_ui(self):
        # Header
        header = tk.Frame(self.root, bg="#f0f0f0", pady=10)
        header.pack(fill="x")
        tk.Label(header, text="CÔNG CỤ CHUYỂN ĐỔI DỮ LIỆU EXCEL (MAPPING CỘT TỰ ĐỘNG)", 
                 font=("Arial", 14, "bold"), bg="#f0f0f0", fg="#1a237e").pack()
        
        # 1. Selection Frame
        sel_frame = tk.LabelFrame(self.root, text=" 1. THIẾT LẬP PHÂN LOẠI TÀI SẢN ", font=("Arial", 10, "bold"), padx=15, pady=15)
        sel_frame.pack(padx=20, pady=10, fill="x")

        # Row 1: Source JSON
        tk.Label(sel_frame, text="Mẫu Excel Đích:").grid(row=0, column=0, sticky="w", pady=5)
        schema_cb = ttk.Combobox(sel_frame, textvariable=self.schema_name_var, values=list(self.schema_paths.keys()), width=40, state="readonly")
        schema_cb.grid(row=0, column=1, sticky="w", padx=10)

        # Row 2: Type & Group
        tk.Label(sel_frame, text="Loại tài sản (TYPE):").grid(row=1, column=0, sticky="w", pady=10)
        type_values = ["Tất cả"] + list(TYPE_LABELS.values())
        self.type_dropdown = ttk.Combobox(sel_frame, textvariable=self.type_var, values=type_values, width=30, state="readonly")
        self.type_dropdown.grid(row=1, column=1, sticky="w", padx=10)
        self.type_var.trace('w', self.update_group_options)

        tk.Label(sel_frame, text="Nhóm tài sản (GROUP):").grid(row=1, column=2, sticky="w", padx=(20, 0))
        self.group_dropdown = ttk.Combobox(sel_frame, textvariable=self.group_var, width=35, state="readonly")
        self.group_dropdown['values'] = ["Tất cả"] + [GROUP_LABELS[k] for k in sorted(GROUP_LABELS.keys())]
        self.group_dropdown.grid(row=1, column=3, sticky="w", padx=10)

        # 2. Files Frame
        file_frame = tk.LabelFrame(self.root, text=" 2. FILE DỮ LIỆU ĐẦU VÀO & ĐẦU RA ", font=("Arial", 10, "bold"), padx=15, pady=15)
        file_frame.pack(padx=20, pady=10, fill="x")

        # Excel Source
        tk.Label(file_frame, text="File Excel Gốc:").grid(row=0, column=0, sticky="w", pady=5)
        fsrc_frame = tk.Frame(file_frame)
        fsrc_frame.grid(row=0, column=1, columnspan=3, sticky="ew", padx=10)
        tk.Entry(fsrc_frame, textvariable=self.source_file_var, width=80).pack(side="left", fill="x", expand=True)
        tk.Button(fsrc_frame, text="📂 Chọn file", command=self.select_source_file).pack(side="left", padx=5)

        # Tool Config
        tk.Label(file_frame, text="Tool Config JSON:").grid(row=1, column=0, sticky="w", pady=5)
        fcfg_frame = tk.Frame(file_frame)
        fcfg_frame.grid(row=1, column=1, columnspan=3, sticky="ew", padx=10)
        tk.Entry(fcfg_frame, textvariable=self.config_file_var, width=80).pack(side="left", fill="x", expand=True)
        tk.Button(fcfg_frame, text="⚙️ Cấu hình", command=self.select_config_file).pack(side="left", padx=5)

        # Output Dir
        tk.Label(file_frame, text="Lưu kết quả tại:").grid(row=2, column=0, sticky="w", pady=5)
        fout_frame = tk.Frame(file_frame)
        fout_frame.grid(row=2, column=1, columnspan=3, sticky="ew", padx=10)
        tk.Entry(fout_frame, textvariable=self.output_path_var, width=80).pack(side="left", fill="x", expand=True)
        tk.Button(fout_frame, text="📁 Chọn folder", command=self.select_output_folder).pack(side="left", padx=5)

        # 3. Log Frame
        log_frame = tk.LabelFrame(self.root, text=" 3. TIẾN TRÌNH XỬ LÝ ", font=("Arial", 10, "bold"))
        log_frame.pack(padx=20, pady=10, fill="both", expand=True)
        self.log_text = tk.Text(log_frame, height=12, bg="#fafafa", font=("Consolas", 9))
        self.log_text.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        sb = tk.Scrollbar(log_frame, command=self.log_text.yview)
        sb.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=sb.set)

        # Footer Button
        self.start_btn = tk.Button(self.root, text="🚀 BẮT ĐẦU CHUYỂN ĐỔI NGAY", font=("Arial", 12, "bold"), 
                                   bg="#4caf50", fg="white", pady=10, command=self.start_conversion)
        self.start_btn.pack(pady=15, fill="x", padx=20)

    def log(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{ts}] {msg}\n")
        self.log_text.see(tk.END)
        self.root.update()

    def select_source_file(self):
        f = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls;*.xlsm")])
        if f:
            self.source_file_var.set(f)
            if not self.output_path_var.get(): self.output_path_var.set(os.path.dirname(f))

    def select_config_file(self):
        f = filedialog.askopenfilename(filetypes=[("JSON files", "*.json")])
        if f: self.config_file_var.set(f)
            
    def select_output_folder(self):
        d = filedialog.askdirectory()
        if d: self.output_path_var.set(d)

    def start_conversion(self):
        src = self.source_file_var.get()
        out = self.output_path_var.get()
        cfg = self.config_file_var.get()
        sch = self.schema_paths.get(self.schema_name_var.get())
        group_sel = self.group_var.get()
        
        if not src or not os.path.exists(src):
            messagebox.showerror("Lỗi", "Vui lòng chọn file Excel nguồn.")
            return

        # Map group label back to code
        target_code = None
        if group_sel != "Tất cả":
            target_code = group_sel.split(" - ")[0] # Extracts "01" from "01 - Đất"

        self.start_btn.config(state="disabled", text="ĐANG XỬ LÝ DỮ LIỆU...")
        self.log_text.delete(1.0, tk.END)
        self.log("🚀 Bắt đầu quá trình mapping dữ liệu...")

        def run():
            try:
                cv = ExcelConverter(sch, cfg if cfg else None, self.log)
                cv.convert(src, out, target_code)
                self.root.after(0, lambda: messagebox.showinfo("Hoàn tất", "Đã chuyển đổi thành công!"))
            except Exception as e:
                err_str = str(e)
                self.log(f"❌ Lỗi: {err_str}")
                self.root.after(0, lambda msg=err_str: messagebox.showerror("Lỗi", f"Có lỗi xảy ra: {msg}"))
            finally:
                self.root.after(0, lambda: self.start_btn.config(state="normal", text="🚀 BẮT ĐẦU CHUYỂN ĐỔI NGAY"))

        threading.Thread(target=run, daemon=True).start()

if __name__ == "__main__":
    ExcelConvertTool().root.mainloop()
