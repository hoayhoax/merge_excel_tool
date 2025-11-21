"""
Excel Merge Tool 
hoa6.nguyen

Cách dùng:
1. Chọn file gốc (master file)
2. Chọn file clone của bạn (đã có data)
3. Nhập tên của bạn (phải khớp chính xác với tên trong cột Assignee)
4. Chọn cột Assignee (mặc định M)
5. Chọn các cột cần merge (ví dụ: G, H, I)
6. Click "Merge Data"
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
import os


class ExcelMergeTool:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Merge Tool ")
        self.root.geometry("700x550")
        self.root.resizable(True, True)
        
        # Variables
        self.master_file_path = tk.StringVar()
        self.clone_file_path = tk.StringVar()
        self.assignee_name = tk.StringVar()
        self.assignee_column = tk.StringVar(value="M")
        self.columns_to_merge = tk.StringVar(value="G, H, I")
        self.sheet_name = tk.StringVar(value="Sheet1")
        self.header_row = tk.IntVar(value=1)
        
        self.create_widgets()
    
    def create_widgets(self):
        # Main frame with padding
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky="nsew")
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        row = 0
        
        # Title
        title_label = ttk.Label(main_frame, text="Excel Merge Tool", font=("Helvetica", 16, "bold"))
        title_label.grid(row=row, column=0, columnspan=3, pady=(0, 15))
        row += 1
        
        # Subtitle
        subtitle = ttk.Label(main_frame, text="hoa6.nguyen", font=("Helvetica", 10))
        subtitle.grid(row=row, column=0, columnspan=3, pady=(0, 15))
        row += 1
        
        # Master file selection
        ttk.Label(main_frame, text="File gốc (Master):").grid(row=row, column=0, sticky="w", pady=5)
        ttk.Entry(main_frame, textvariable=self.master_file_path, width=50).grid(row=row, column=1, sticky="ew", padx=5)
        ttk.Button(main_frame, text="Browse...", command=self.browse_master).grid(row=row, column=2, padx=5)
        row += 1
        
        # Clone file selection
        ttk.Label(main_frame, text="File clone (của bạn):").grid(row=row, column=0, sticky="w", pady=5)
        ttk.Entry(main_frame, textvariable=self.clone_file_path, width=50).grid(row=row, column=1, sticky="ew", padx=5)
        ttk.Button(main_frame, text="Browse...", command=self.browse_clone).grid(row=row, column=2, padx=5)
        row += 1
        
        # Separator
        ttk.Separator(main_frame, orient="horizontal").grid(row=row, column=0, columnspan=3, sticky="ew", pady=15)
        row += 1
        
        # Settings frame
        settings_frame = ttk.LabelFrame(main_frame, text="Cài đặt", padding="10")
        settings_frame.grid(row=row, column=0, columnspan=3, sticky="ew", pady=5)
        settings_frame.columnconfigure(1, weight=1)
        row += 1
        
        # Sheet name
        ttk.Label(settings_frame, text="Tên Sheet:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(settings_frame, textvariable=self.sheet_name, width=20).grid(row=0, column=1, sticky="w", padx=5)
        
        # Header row
        ttk.Label(settings_frame, text="Dòng tiêu đề (Header row):").grid(row=0, column=2, sticky="w", pady=3, padx=(20, 0))
        ttk.Spinbox(settings_frame, textvariable=self.header_row, from_=1, to=100, width=5).grid(row=0, column=3, sticky="w", padx=5)
        
        # Assignee name
        ttk.Label(settings_frame, text="Tên của bạn (Assignee):").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(settings_frame, textvariable=self.assignee_name, width=30).grid(row=1, column=1, sticky="w", padx=5)
        
        # Assignee column
        ttk.Label(settings_frame, text="Cột Assignee:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(settings_frame, textvariable=self.assignee_column, width=10).grid(row=2, column=1, sticky="w", padx=5)
        ttk.Label(settings_frame, text="(ví dụ: M)").grid(row=2, column=2, sticky="w")
        
        # Columns to merge
        ttk.Label(settings_frame, text="Các cột cần merge:").grid(row=3, column=0, sticky="w", pady=3)
        ttk.Entry(settings_frame, textvariable=self.columns_to_merge, width=30).grid(row=3, column=1, sticky="w", padx=5)
        ttk.Label(settings_frame, text="(ví dụ: G, H, I)").grid(row=3, column=2, sticky="w")
        
        # Buttons frame
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=row, column=0, columnspan=3, pady=20)
        row += 1
        
        ttk.Button(button_frame, text="Preview", command=self.preview_merge, width=15).pack(side="left", padx=5)
        ttk.Button(button_frame, text="Merge Data", command=self.merge_data, width=15).pack(side="left", padx=5)
        ttk.Button(button_frame, text="Reset", command=self.reset_form, width=15).pack(side="left", padx=5)
        
        # Log frame
        log_frame = ttk.LabelFrame(main_frame, text="Log", padding="5")
        log_frame.grid(row=row, column=0, columnspan=3, sticky="nsew", pady=5)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        main_frame.rowconfigure(row, weight=1)
        
        self.log_text = tk.Text(log_frame, height=10, width=80, state="disabled")
        self.log_text.grid(row=0, column=0, sticky="nsew")
        
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)
    
    def log(self, message):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        self.root.update()
    
    def clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
    
    def browse_master(self):
        filename = filedialog.askopenfilename(
            title="Chọn file gốc (Master)",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.master_file_path.set(filename)
            self.log(f"Đã chọn file gốc: {os.path.basename(filename)}")
    
    def browse_clone(self):
        filename = filedialog.askopenfilename(
            title="Chọn file clone của bạn",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.clone_file_path.set(filename)
            self.log(f"Đã chọn file clone: {os.path.basename(filename)}")
    
    def parse_columns(self, columns_str):
        """Parse column string like 'G, H, I' to list of column letters"""
        columns = []
        for col in columns_str.replace(" ", "").split(","):
            col = col.strip().upper()
            if col:
                columns.append(col)
        return columns
    
    def validate_inputs(self):
        if not self.master_file_path.get():
            messagebox.showerror("Lỗi", "Vui lòng chọn file gốc (Master)")
            return False
        if not self.clone_file_path.get():
            messagebox.showerror("Lỗi", "Vui lòng chọn file clone")
            return False
        if not self.assignee_name.get().strip():
            messagebox.showerror("Lỗi", "Vui lòng nhập tên của bạn (Assignee)")
            return False
        if not self.assignee_column.get().strip():
            messagebox.showerror("Lỗi", "Vui lòng nhập cột Assignee")
            return False
        if not self.columns_to_merge.get().strip():
            messagebox.showerror("Lỗi", "Vui lòng nhập các cột cần merge")
            return False
        return True
    
    def preview_merge(self):
        """Preview what will be merged without actually changing files"""
        if not self.validate_inputs():
            return
        
        self.clear_log()
        self.log("=" * 50)
        self.log("PREVIEW MODE - Không thay đổi file")
        self.log("=" * 50)
        
        try:
            # Load workbooks
            self.log(f"Đang đọc file clone...")
            clone_wb = openpyxl.load_workbook(self.clone_file_path.get(), data_only=True)
            
            sheet_name = self.sheet_name.get()
            if sheet_name not in clone_wb.sheetnames:
                self.log(f"Lỗi: Không tìm thấy sheet '{sheet_name}' trong file clone")
                self.log(f"Các sheet có sẵn: {', '.join(clone_wb.sheetnames)}")
                return
            
            clone_ws = clone_wb[sheet_name]
            
            assignee_col = self.assignee_column.get().strip().upper()
            assignee_col_idx = column_index_from_string(assignee_col)
            columns_to_merge = self.parse_columns(self.columns_to_merge.get())
            target_name = self.assignee_name.get().strip()
            header_row = self.header_row.get()
            
            self.log(f"\nCài đặt:")
            self.log(f"  - Tên Assignee: '{target_name}'")
            self.log(f"  - Cột Assignee: {assignee_col}")
            self.log(f"  - Các cột merge: {', '.join(columns_to_merge)}")
            self.log(f"  - Header row: {header_row}")
            
            # Find matching rows in clone
            matching_rows = []
            for row_idx in range(header_row + 1, clone_ws.max_row + 1):
                cell_value = clone_ws.cell(row=row_idx, column=assignee_col_idx).value
                if cell_value and str(cell_value).strip() == target_name:
                    row_data = {}
                    for col in columns_to_merge:
                        col_idx = column_index_from_string(col)
                        value = clone_ws.cell(row=row_idx, column=col_idx).value
                        row_data[col] = value
                    matching_rows.append((row_idx, row_data))
            
            self.log(f"\nTìm thấy {len(matching_rows)} dòng của '{target_name}' trong file clone:")
            for row_idx, data in matching_rows[:10]:  # Show first 10
                data_str = ", ".join([f"{k}={v}" for k, v in data.items()])
                self.log(f"  Row {row_idx}: {data_str}")
            
            if len(matching_rows) > 10:
                self.log(f"  ... và {len(matching_rows) - 10} dòng khác")
            
            clone_wb.close()
            self.log("\n✓ Preview hoàn tất. Click 'Merge Data' để thực hiện merge.")
            
        except Exception as e:
            self.log(f"\nLỗi: {str(e)}")
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra: {str(e)}")
    
    def merge_data(self):
        """Merge data from clone file to master file"""
        if not self.validate_inputs():
            return
        
        # Confirm
        if not messagebox.askyesno("Xác nhận", "Bạn có chắc muốn merge data vào file gốc?\n\nLưu ý: File gốc sẽ được lưu backup trước khi merge."):
            return
        
        self.clear_log()
        self.log("=" * 50)
        self.log("MERGE DATA")
        self.log("=" * 50)
        
        try:
            master_path = self.master_file_path.get()
            clone_path = self.clone_file_path.get()
            
            # Create backup of master file
            backup_path = master_path.replace(".xlsx", "_backup.xlsx")
            self.log(f"Đang tạo backup: {os.path.basename(backup_path)}")
            
            import shutil
            shutil.copy2(master_path, backup_path)
            self.log("✓ Backup đã được tạo")
            
            # Load workbooks
            self.log(f"Đang đọc files...")
            master_wb = openpyxl.load_workbook(master_path)
            clone_wb = openpyxl.load_workbook(clone_path, data_only=True)
            
            sheet_name = self.sheet_name.get()
            
            if sheet_name not in master_wb.sheetnames:
                self.log(f"Lỗi: Không tìm thấy sheet '{sheet_name}' trong file gốc")
                return
            if sheet_name not in clone_wb.sheetnames:
                self.log(f"Lỗi: Không tìm thấy sheet '{sheet_name}' trong file clone")
                return
            
            master_ws = master_wb[sheet_name]
            clone_ws = clone_wb[sheet_name]
            
            assignee_col = self.assignee_column.get().strip().upper()
            assignee_col_idx = column_index_from_string(assignee_col)
            columns_to_merge = self.parse_columns(self.columns_to_merge.get())
            target_name = self.assignee_name.get().strip()
            header_row = self.header_row.get()
            
            # Build a map of clone data: row_identifier -> data
            # We'll use the row number relative to assignee's rows
            clone_data = {}
            clone_row_count = 0
            
            for row_idx in range(header_row + 1, clone_ws.max_row + 1):
                cell_value = clone_ws.cell(row=row_idx, column=assignee_col_idx).value
                if cell_value and str(cell_value).strip() == target_name:
                    row_data = {}
                    for col in columns_to_merge:
                        col_idx = column_index_from_string(col)
                        value = clone_ws.cell(row=row_idx, column=col_idx).value
                        row_data[col] = value
                    clone_data[clone_row_count] = row_data
                    clone_row_count += 1
            
            self.log(f"Tìm thấy {clone_row_count} dòng của '{target_name}' trong file clone")
            
            # Find matching rows in master and update
            updated_count = 0
            master_row_count = 0
            
            for row_idx in range(header_row + 1, master_ws.max_row + 1):
                cell_value = master_ws.cell(row=row_idx, column=assignee_col_idx).value
                if cell_value and str(cell_value).strip() == target_name:
                    if master_row_count in clone_data:
                        row_data = clone_data[master_row_count]
                        for col, value in row_data.items():
                            if value is not None:  # Only update if clone has data
                                col_idx = column_index_from_string(col)
                                master_ws.cell(row=row_idx, column=col_idx).value = value
                        updated_count += 1
                    master_row_count += 1
            
            # Save master file
            self.log(f"Đang lưu file gốc...")
            master_wb.save(master_path)
            
            master_wb.close()
            clone_wb.close()
            
            self.log(f"\n{'=' * 50}")
            self.log(f"✓ MERGE HOÀN TẤT!")
            self.log(f"  - Số dòng đã cập nhật: {updated_count}")
            self.log(f"  - Các cột đã merge: {', '.join(columns_to_merge)}")
            self.log(f"  - File backup: {os.path.basename(backup_path)}")
            self.log(f"{'=' * 50}")
            
            messagebox.showinfo("Thành công", f"Merge hoàn tất!\n\nĐã cập nhật {updated_count} dòng.\nBackup đã được lưu.")
            
        except Exception as e:
            self.log(f"\nLỗi: {str(e)}")
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra: {str(e)}")
    
    def reset_form(self):
        self.master_file_path.set("")
        self.clone_file_path.set("")
        self.assignee_name.set("")
        self.assignee_column.set("M")
        self.columns_to_merge.set("G, H, I")
        self.sheet_name.set("Sheet1")
        self.header_row.set(1)
        self.clear_log()
        self.log("Form đã được reset.")


def main():
    root = tk.Tk()
    app = ExcelMergeTool(root)
    root.mainloop()


if __name__ == "__main__":
    main()
