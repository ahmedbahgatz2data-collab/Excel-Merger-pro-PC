import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl


def merge_excel_files(
    folder_path,
    output_name="merged_output.xlsx",
    add_source_col=True,
    merge_all_sheets=True,
    progress_callback=None,
):
    if not folder_path or not os.path.isdir(folder_path):
        raise ValueError("يرجى اختيار مجلد صحيح أولاً.")

    output_name = output_name.strip() or "merged_output.xlsx"
    if not output_name.lower().endswith(".xlsx"):
        output_name += ".xlsx"

    output_path = os.path.join(folder_path, output_name)

    files = sorted(
        f for f in os.listdir(folder_path)
        if f.lower().endswith(".xlsx") and not f.startswith("~$") and f != output_name
    )

    if not files:
        raise FileNotFoundError("لم يتم العثور على ملفات .xlsx صالحة للدمج في هذا المجلد.")

    combined_wb = openpyxl.Workbook(write_only=True)
    combined_ws = combined_wb.create_sheet(title="Merged")

    header_written = False
    merged_sheets_count = 0
    total_files = len(files)

    try:
        for idx, filename in enumerate(files, start=1):
            if progress_callback:
                progress_callback(f"جاري قراءة ({idx}/{total_files}): {filename}")

            file_path = os.path.join(folder_path, filename)
            source_wb = openpyxl.load_workbook(file_path, read_only=True, data_only=False)
            try:
                sheet_names = (
                    source_wb.sheetnames
                    if merge_all_sheets
                    else ([source_wb.active.title] if source_wb.active is not None else [])
                )

                for sheet_name in sheet_names:
                    source_ws = source_wb[sheet_name]
                    rows_iter = source_ws.iter_rows(values_only=True)

                    header_row = None
                    for row in rows_iter:
                        if row and any(cell is not None for cell in row):
                            header_row = row
                            break

                    if header_row is None:
                        continue

                    if not header_written:
                        prefix_headers = []
                        if add_source_col:
                            prefix_headers.append("Source_File")
                        if merge_all_sheets:
                            prefix_headers.append("Sheet_Name")
                        combined_ws.append(prefix_headers + list(header_row))
                        header_written = True

                    added_rows = 0
                    for row in rows_iter:
                        if row and any(cell is not None for cell in row):
                            prefix_values = []
                            if add_source_col:
                                prefix_values.append(filename)
                            if merge_all_sheets:
                                prefix_values.append(sheet_name)
                            combined_ws.append(prefix_values + list(row))
                            added_rows += 1

                    if added_rows > 0:
                        merged_sheets_count += 1
            finally:
                source_wb.close()

        if not header_written:
            raise ValueError("الملفات الموجودة فارغة ولا تحتوي على بيانات لدمجها.")

        if progress_callback:
            progress_callback("جاري حفظ ملف الإخراج...")

        combined_wb.save(output_path)
    finally:
        combined_wb.close()

    return output_path, total_files, merged_sheets_count


class ExcelMergerApp:
    def __init__(self, root, default_folder=""):
        self.root = root
        self.root.title("Excel Merger Pro - ENG Ahmed Bahgat")
        self.root.geometry("560x310")
        self.root.resizable(False, False)

        tk.Label(root, text=":مجلد ملفات Excel", font=("Arial", 10, "bold")).pack(
            anchor="e", padx=15, pady=(15, 3)
        )

        folder_frame = tk.Frame(root)
        folder_frame.pack(fill="x", padx=15)

        self.folder_var = tk.StringVar(value=default_folder)
        tk.Button(folder_frame, text="استعراض", command=self.browse_folder, width=10).pack(
            side="left", padx=(0, 8)
        )
        tk.Entry(folder_frame, textvariable=self.folder_var, font=("Arial", 10)).pack(
            side="left", fill="x", expand=True
        )

        tk.Label(root, text=":اسم الملف الناتج", font=("Arial", 10, "bold")).pack(
            anchor="e", padx=15, pady=(12, 3)
        )

        output_frame = tk.Frame(root)
        output_frame.pack(fill="x", padx=15)

        self.output_var = tk.StringVar(value="merged_output.xlsx")
        tk.Entry(output_frame, textvariable=self.output_var, font=("Arial", 10)).pack(fill="x")

        options_frame = tk.Frame(root)
        options_frame.pack(fill="x", padx=15, pady=(12, 0))

        self.add_source_var = tk.BooleanVar(value=True)
        self.all_sheets_var = tk.BooleanVar(value=True)

        tk.Checkbutton(
            options_frame,
            text="إضافة اسم الملف الأصلي في بداية كل صف",
            variable=self.add_source_var,
            font=("Arial", 9),
        ).pack(anchor="e")

        tk.Checkbutton(
            options_frame,
            text="دمج جميع الشيتات داخل كل ملف (وليس الشيت النشط فقط)",
            variable=self.all_sheets_var,
            font=("Arial", 9),
        ).pack(anchor="e")

        self.merge_btn = tk.Button(
            root,
            text="دمج الملفات",
            command=self.run_merge,
            font=("Arial", 10, "bold"),
            bg="#2e7d32",
            fg="white",
            height=2,
        )
        self.merge_btn.pack(pady=14, ipadx=20)

        self.status_var = tk.StringVar(value="جاهز")
        tk.Label(root, textvariable=self.status_var, font=("Arial", 9), fg="#444444").pack()

    def browse_folder(self):
        selected = filedialog.askdirectory(initialdir=self.folder_var.get() or os.getcwd())
        if selected:
            self.folder_var.set(selected)
            self.status_var.set("تم اختيار المجلد")

    def update_status(self, text):
        self.root.after(0, lambda: self.status_var.set(text))

    def run_merge(self):
        folder_path = self.folder_var.get()
        output_name = self.output_var.get()
        add_source = self.add_source_var.get()
        all_sheets = self.all_sheets_var.get()

        self.merge_btn.config(state="disabled")
        self.status_var.set("جاري الدمج...")

        def worker():
            try:
                output_path, files_count, sheets_count = merge_excel_files(
                    folder_path,
                    output_name,
                    add_source_col=add_source,
                    merge_all_sheets=all_sheets,
                    progress_callback=self.update_status,
                )
                self.root.after(
                    0,
                    lambda: self._on_success(output_path, files_count, sheets_count),
                )
            except Exception as exc:
                self.root.after(0, lambda: self._on_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, output_path, files_count, sheets_count):
        self.merge_btn.config(state="normal")
        self.status_var.set(f"تم دمج {sheets_count} شيت من {files_count} ملف بنجاح")
        messagebox.showinfo(
            "تم بنجاح",
            f"تم دمج {sheets_count} شيت من {files_count} ملف وحفظ النتيجة في:\n{output_path}",
        )

    def _on_error(self, error_msg):
        self.merge_btn.config(state="normal")
        self.status_var.set("حدث خطأ أثناء الدمج")
        messagebox.showerror("خطأ", error_msg)


if __name__ == "__main__":
    default_dir = r"D:\Work\Upgrades\Renesas\New folder"
    root = tk.Tk()
    app = ExcelMergerApp(root, default_folder=default_dir)
    root.mainloop()
