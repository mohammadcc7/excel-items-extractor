import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def normalize_ar(text):
    if text is None:
        return ""
    s = str(text).strip()
    s = re.sub(r"[إأآا]", "ا", s)
    s = re.sub(r"ى", "ي", s)
    s = re.sub(r"ة", "ه", s)
    s = re.sub(r"\s+", " ", s)
    return s.lower()


def extract_store_name(filename, allowed_stores):
    base_name = os.path.splitext(filename)[0]
    norm_file = normalize_ar(base_name)
    for store in allowed_stores:
        norm_store = normalize_ar(store)
        if norm_store and norm_store in norm_file:
            return store.strip()
    cleaned = re.sub(r"[_-]+", " ", base_name).strip()
    return cleaned if cleaned else base_name


def parse_lines(raw_text):
    parts = re.split(r"[\r\n,،]+", raw_text)
    return [p.strip() for p in parts if p.strip()]


def style_output_excel(output_path):
    wb = load_workbook(output_path)
    ws = wb.active
    ws.title = "النتائج المجمعة"
    ws.views.sheetView[0].rightToLeft = True

    header_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    body_font = Font(name="Calibri", size=11, bold=False, color="000000")
    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    max_row = ws.max_row
    max_col = ws.max_column

    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 28

    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 22
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, min(max_row + 1, 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 6, 14), 45)

    wb.save(output_path)


def run_extraction(folder_path, items_raw, stores_raw, match_mode, status_callback):
    if not folder_path or not os.path.isdir(folder_path):
        messagebox.showerror("خطأ", "يرجى اختيار مجلد صحيح يحتوي على ملفات الإكسيل.")
        return

    items = parse_lines(items_raw)
    if not items:
        messagebox.showerror("خطأ", "يرجى إدخال اسم صنف واحد على الأقل للبحث عنه.")
        return

    allowed_stores = parse_lines(stores_raw)
    norm_items = [normalize_ar(it) for it in items]

    excel_files = [
        f for f in sorted(os.listdir(folder_path))
        if f.lower().endswith((".xlsx", ".xls")) and not f.startswith("~$")
    ]

    if not excel_files:
        messagebox.showwarning("تنبيه", "لم يتم العثور على ملفات إكسيل في المجلد المحدد.")
        return

    collected_rows = []
    matched_files_count = 0

    for fname in excel_files:
        fpath = os.path.join(folder_path, fname)
        store_name = extract_store_name(fname, allowed_stores)
        file_has_match = False

        try:
            df = pd.read_excel(fpath, sheet_name=0)
            if df.empty:
                continue

            for _, row in df.iterrows():
                row_values_norm = [normalize_ar(v) for v in row.values if pd.notna(v)]
                if not row_values_norm:
                    continue

                is_match = False
                for target in norm_items:
                    if not target:
                        continue
                    if match_mode == "contains":
                        if any(target in cell_val for cell_val in row_values_norm):
                            is_match = True
                            break
                    else:
                        if any(target == cell_val for cell_val in row_values_norm):
                            is_match = True
                            break

                if is_match:
                    file_has_match = True
                    out_row = {"اسم المحل": store_name, "اسم الملف": os.path.splitext(fname)[0]}
                    for col_name, val in row.items():
                        out_row[str(col_name)] = "" if pd.isna(val) else val
                    collected_rows.append(out_row)

            if file_has_match:
                matched_files_count += 1

        except Exception as exc:
            status_callback(f"تعذر قراءة الملف {fname}: {exc}")

    if not collected_rows:
        messagebox.showinfo("النتيجة", "لم يتم العثور على أي صفوف مطابقة للأصناف المدخلة.")
        return

    save_path = filedialog.asksaveasfilename(
        title="حفظ ملف النتائج المجمعة",
        defaultextension=".xlsx",
        initialfile="الأصناف_المجمعة.xlsx",
        filetypes=[("Excel Workbook", "*.xlsx")],
    )
    if not save_path:
        return

    result_df = pd.DataFrame(collected_rows)
    result_df.to_excel(save_path, index=False)
    style_output_excel(save_path)

    msg = (
        f"تم الانتهاء بنجاح!\n"
        f"• عدد الصفوف المستخرجة: {len(collected_rows)}\n"
        f"• عدد الملفات التي ظهرت فيها نتائج: {matched_files_count} من أصل {len(excel_files)}\n"
        f"• تم الحفظ في: {save_path}"
    )
    status_callback(msg)
    messagebox.showinfo("تم بنجاح", msg)


def build_ui():
    root = tk.Tk()
    root.title("مستخرج الأصناف من ملفات الإكسيل")
    root.geometry("680x640")
    root.minsize(600, 560)

    folder_var = tk.StringVar()
    match_mode_var = tk.StringVar(value="contains")

    pad_x = 14
    pad_y = 6

    tk.Label(root, text="1. مجلد ملفات الإكسيل:", font=("Arial", 10, "bold"), anchor="e").pack(fill="x", padx=pad_x, pady=(10, 2))
    folder_frame = tk.Frame(root)
    folder_frame.pack(fill="x", padx=pad_x, pady=pad_y)

    tk.Button(folder_frame, text="استعراض المجلد", command=lambda: folder_var.set(filedialog.askdirectory(title="اختر مجلد ملفات الإكسيل") or folder_var.get()), width=14).pack(side="left")
    tk.Entry(folder_frame, textvariable=folder_var, font=("Arial", 10), justify="right").pack(side="right", fill="x", expand=True, padx=(8, 0))

    top_items_frame = tk.Frame(root)
    top_items_frame.pack(fill="x", padx=pad_x, pady=(8, 2))

    tk.Label(top_items_frame, text="2. الأصناف المطلوب استخراجها (صنف في كل سطر):", font=("Arial", 10, "bold")).pack(side="right")

    mode_frame = tk.Frame(top_items_frame)
    mode_frame.pack(side="left")
    tk.Radiobutton(mode_frame, text="يحتوي على النص", variable=match_mode_var, value="contains").pack(side="right")
    tk.Radiobutton(mode_frame, text="مطابقة تامة", variable=match_mode_var, value="exact").pack(side="right")

    items_box = scrolledtext.ScrolledText(root, height=6, font=("Arial", 10))
    items_box.pack(fill="x", padx=pad_x, pady=pad_y)
    items_box.insert("1.0", "فستق")

    tk.Label(root, text="3. أسماء المحلات المراد التقاطها من اسم الملف (اختياري - اسم في كل سطر):", font=("Arial", 10, "bold"), anchor="e").pack(fill="x", padx=pad_x, pady=(8, 2))

    stores_box = scrolledtext.ScrolledText(root, height=5, font=("Arial", 10))
    stores_box.pack(fill="x", padx=pad_x, pady=pad_y)

    status_box = scrolledtext.ScrolledText(root, height=6, font=("Arial", 9), state="disabled")
    status_box.pack(fill="both", expand=True, padx=pad_x, pady=pad_y)

    def set_status(text):
        status_box.config(state="normal")
        status_box.delete("1.0", "end")
        status_box.insert("1.0", text)
        status_box.config(state="disabled")

    tk.Button(
        root,
        text="بدء الاستخراج والتجميع في ملف إكسيل واحد",
        font=("Arial", 11, "bold"),
        bg="#1F2937",
        fg="white",
        height=2,
        command=lambda: run_extraction(
            folder_var.get().strip(),
            items_box.get("1.0", "end"),
            stores_box.get("1.0", "end"),
            match_mode_var.get(),
            set_status,
        ),
    ).pack(fill="x", padx=pad_x, pady=(6, 12))

    root.mainloop()


if __name__ == "__main__":
    build_ui()
