import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import date, datetime
import re

import openpyxl
import jdatetime
from openpyxl.utils.cell import range_boundaries, get_column_letter


APP_TITLE = "JalaliDateDiff - Excel"
DATE_PATTERN = re.compile(r"^(\d{4})/(\d{1,2})/(\d{1,2})$")


def parse_jalali_date(value):
    """Parse a Jalali date in YYYY/MM/DD format."""
    if isinstance(value, (datetime, date)):
        raise ValueError("مقدار سلول باید تاریخ شمسی متنی با قالب YYYY/MM/DD باشد.")

    text = str(value).strip()
    match = DATE_PATTERN.fullmatch(text)
    if not match:
        raise ValueError("قالب تاریخ باید YYYY/MM/DD باشد.")

    year, month, day = map(int, match.groups())
    try:
        return jdatetime.date(year, month, day)
    except ValueError as exc:
        raise ValueError("تاریخ شمسی معتبر نیست.") from exc


def system_jalali_today():
    return jdatetime.date.fromgregorian(date=date.today())


def normalize_range(value):
    """Accept A1:A5, A1 تا A5, or A1-A5 and return normalized Excel range."""
    value = value.strip().upper().replace(" ", "")
    value = value.replace("تا", ":").replace("TO", ":")
    value = value.replace("–", ":").replace("—", ":")
    if "-" in value and ":" not in value:
        value = value.replace("-", ":")
    if ":" not in value:
        value = f"{value}:{value}"
    return value


def get_range_cells(ws, range_text):
    normalized = normalize_range(range_text)
    try:
        min_col, min_row, max_col, max_row = range_boundaries(normalized)
    except Exception as exc:
        raise ValueError(
            f"بازه «{range_text}» معتبر نیست. نمونه صحیح: A1:A5"
        ) from exc

    if None in (min_col, min_row, max_col, max_row):
        raise ValueError(f"بازه «{range_text}» معتبر نیست.")

    cells = []
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cells.append(ws.cell(row=row, column=col))
    return cells, normalized


class JalaliDateDiffApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("720x600")
        self.root.minsize(650, 520)

        self.file_path = None
        self.workbook = None

        self.file_var = tk.StringVar(value="فایلی انتخاب نشده است")
        self.sheet_var = tk.StringVar()
        self.source_range_var = tk.StringVar(value="A1:A5")
        self.target_range_var = tk.StringVar(value="B1:B5")
        self.date_mode_var = tk.StringVar(value="system")
        self.output_mode_var = tk.StringVar(value="new")
        self.copy_data_var = tk.BooleanVar(value=False)
        self.manual_date_var = tk.StringVar(
            value=system_jalali_today().strftime("%Y/%m/%d")
        )
        self.status_var = tk.StringVar(value="ابتدا فایل Excel را انتخاب کنید.")

        self._build_ui()

    def _build_ui(self):
        # Scrollable page: keeps every setting reachable on smaller displays.
        container = ttk.Frame(self.root)
        container.pack(fill="both", expand=True)

        canvas = tk.Canvas(container, highlightthickness=0, borderwidth=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        outer = ttk.Frame(canvas, padding=18)
        window_id = canvas.create_window((0, 0), window=outer, anchor="nw")

        def update_scroll_region(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def fit_content_width(event):
            canvas.itemconfigure(window_id, width=event.width)

        outer.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", fit_content_width)

        # Mouse-wheel support on Windows and macOS; scrollbar remains available.
        def on_mousewheel(event):
            if getattr(event, "delta", 0):
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", on_mousewheel)

        ttk.Label(
            outer,
            text="محاسبه اختلاف روز تاریخ‌های شمسی در Excel",
            font=("Segoe UI", 15, "bold")
        ).pack(anchor="e", pady=(0, 16))

        file_frame = ttk.LabelFrame(outer, text="۱. انتخاب فایل Excel", padding=12)
        file_frame.pack(fill="x", pady=6)
        ttk.Button(file_frame, text="انتخاب فایل", command=self.choose_file).pack(side="right")
        ttk.Label(file_frame, textvariable=self.file_var, wraplength=480).pack(
            side="right", padx=12
        )

        sheet_frame = ttk.LabelFrame(outer, text="۲. انتخاب Sheet و محدوده سلول‌ها", padding=12)
        sheet_frame.pack(fill="x", pady=6)

        sheet_row = ttk.Frame(sheet_frame)
        sheet_row.pack(fill="x", pady=5)
        ttk.Label(sheet_row, text="Sheet:", width=20, anchor="e").pack(side="right", padx=(0, 8))
        self.sheet_combo = ttk.Combobox(
            sheet_row, textvariable=self.sheet_var, state="readonly", width=42
        )
        self.sheet_combo.pack(side="right")

        self._add_range_entry(
            sheet_frame, "بازه تاریخ شمسی:", self.source_range_var
        )
        self._add_range_entry(
            sheet_frame, "بازه نتیجه:", self.target_range_var
        )

        date_frame = ttk.LabelFrame(outer, text="۳. تعیین تاریخ مرجع (امروز)", padding=12)
        date_frame.pack(fill="x", pady=6)

        ttk.Radiobutton(
            date_frame, text="استفاده از تاریخ سیستم",
            variable=self.date_mode_var, value="system",
            command=self._update_manual_state
        ).pack(anchor="e", pady=3)

        ttk.Radiobutton(
            date_frame, text="ورود دستی تاریخ شمسی",
            variable=self.date_mode_var, value="manual",
            command=self._update_manual_state
        ).pack(anchor="e", pady=3)

        manual_row = ttk.Frame(date_frame)
        manual_row.pack(anchor="e", fill="x", pady=(4, 0))
        ttk.Label(manual_row, text="تاریخ مرجع (YYYY/MM/DD):").pack(
            side="right", padx=(0, 8)
        )
        self.manual_entry = ttk.Entry(
            manual_row, textvariable=self.manual_date_var, width=18, justify="center"
        )
        self.manual_entry.pack(side="right")
        self._update_manual_state()

        output_frame = ttk.LabelFrame(outer, text="۴. محل ذخیره نتیجه", padding=12)
        output_frame.pack(fill="x", pady=6)

        ttk.Radiobutton(
            output_frame,
            text="ذخیره نتیجه در فایل Excel جدید (پیش‌فرض)",
            variable=self.output_mode_var,
            value="new",
            command=self._update_output_state
        ).pack(anchor="e", pady=3)

        self.copy_data_check = ttk.Checkbutton(
            output_frame,
            text="کپی سایر داده‌ها و Sheetهای فایل اصلی در فایل جدید",
            variable=self.copy_data_var
        )
        self.copy_data_check.pack(anchor="e", pady=3)

        ttk.Radiobutton(
            output_frame,
            text="ذخیره نتیجه در همان فایل Excel انتخابی",
            variable=self.output_mode_var,
            value="same",
            command=self._update_output_state
        ).pack(anchor="e", pady=3)

        self._update_output_state()

        action_frame = ttk.Frame(outer)
        action_frame.pack(fill="x", pady=(16, 8))
        ttk.Button(
            action_frame, text="محاسبه و ذخیره فایل خروجی",
            command=self.process_file
        ).pack(side="right")

        ttk.Label(
            outer,
            text=(
                "نمونه: اگر تاریخ‌ها در سلول‌های A1 تا A5 باشند، در بازه اول A1:A5 "
                "و برای نوشتن نتایج در B1 تا B5، در بازه دوم B1:B5 را وارد کنید. "
                "تعداد سلول‌های دو بازه باید برابر باشد."
            ),
            wraplength=660,
            justify="right"
        ).pack(anchor="e", pady=(8, 4))

        ttk.Separator(outer).pack(fill="x", pady=8)
        ttk.Label(outer, textvariable=self.status_var, wraplength=660).pack(anchor="e")

    def _add_range_entry(self, parent, label, variable):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=5)
        ttk.Label(row, text=label, width=20, anchor="e").pack(side="right", padx=(0, 8))
        ttk.Entry(row, textvariable=variable, width=45, justify="center").pack(side="right")

    def _update_manual_state(self):
        state = "normal" if self.date_mode_var.get() == "manual" else "disabled"
        self.manual_entry.configure(state=state)

    def _update_output_state(self):
        self.copy_data_check.configure(
            state="normal" if self.output_mode_var.get() == "new" else "disabled"
        )

    def choose_file(self):
        selected = filedialog.askopenfilename(
            title="انتخاب فایل Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if not selected:
            return

        try:
            keep_vba = selected.lower().endswith(".xlsm")
            workbook = openpyxl.load_workbook(selected, keep_vba=keep_vba)
        except Exception as exc:
            messagebox.showerror("خطا", f"امکان باز کردن فایل وجود ندارد:\n{exc}")
            return

        self.file_path = Path(selected)
        self.workbook = workbook
        self.file_var.set(self.file_path.name)
        self.sheet_combo.configure(values=workbook.sheetnames)
        self.sheet_var.set(workbook.sheetnames[0] if workbook.sheetnames else "")
        self.status_var.set("فایل انتخاب شد. Sheet و دو بازه سلولی را مشخص کنید.")

    def _get_reference_date(self):
        if self.date_mode_var.get() == "system":
            return system_jalali_today()
        return parse_jalali_date(self.manual_date_var.get())

    def process_file(self):
        if not self.file_path or not self.workbook:
            messagebox.showwarning("توجه", "ابتدا یک فایل Excel انتخاب کنید.")
            return

        sheet_name = self.sheet_var.get()
        source_text = self.source_range_var.get()
        target_text = self.target_range_var.get()

        if not sheet_name or not source_text.strip() or not target_text.strip():
            messagebox.showwarning("توجه", "Sheet و هر دو بازه سلولی را وارد کنید.")
            return

        try:
            reference_jalali = self._get_reference_date()
        except ValueError as exc:
            messagebox.showerror("تاریخ مرجع نامعتبر", str(exc))
            return

        source_sheet = self.workbook[sheet_name]
        try:
            source_cells, source_normalized = get_range_cells(source_sheet, source_text)
            target_cells, target_normalized = get_range_cells(source_sheet, target_text)
        except ValueError as exc:
            messagebox.showerror("بازه نامعتبر", str(exc))
            return

        if len(source_cells) != len(target_cells):
            messagebox.showerror(
                "عدم تطابق بازه‌ها",
                f"تعداد سلول‌های دو بازه باید برابر باشد.\n"
                f"بازه مبدأ: {len(source_cells)} سلول\n"
                f"بازه مقصد: {len(target_cells)} سلول"
            )
            return

        if {c.coordinate for c in source_cells} & {c.coordinate for c in target_cells}:
            messagebox.showerror(
                "بازه‌های متداخل",
                "بازه نتیجه نباید با بازه تاریخ شمسی هم‌پوشانی داشته باشد."
            )
            return

        # Calculate results before writing, so source and target ranges remain safe.
        results = []
        valid_count = empty_count = invalid_count = 0
        reference_gregorian = reference_jalali.togregorian()

        for source_cell in source_cells:
            value = source_cell.value
            if value is None or str(value).strip() == "":
                results.append(None)
                empty_count += 1
            else:
                try:
                    input_jalali = parse_jalali_date(value)
                    results.append(
                        (reference_gregorian - input_jalali.togregorian()).days
                    )
                    valid_count += 1
                except ValueError:
                    results.append("تاریخ نامعتبر")
                    invalid_count += 1

        same_file = self.output_mode_var.get() == "same"
        copy_data = self.copy_data_var.get() if not same_file else False

        if same_file:
            if not messagebox.askyesno(
                "تأیید تغییر فایل اصلی",
                "نتایج مستقیماً در فایل اصلی نوشته می‌شوند و فایل اصلی تغییر خواهد کرد.\n"
                "پیشنهاد می‌شود پیش از ادامه یک نسخه پشتیبان داشته باشید.\n\n"
                "آیا ادامه می‌دهید؟"
            ):
                return
            output_workbook = self.workbook
            output_sheet = output_workbook[sheet_name]
            output_cells = [output_sheet[c.coordinate] for c in target_cells]
            output_path = self.file_path

        elif copy_data:
            try:
                output_workbook = openpyxl.load_workbook(
                    self.file_path,
                    keep_vba=self.file_path.suffix.lower() == ".xlsm"
                )
            except Exception as exc:
                messagebox.showerror("خطا", f"بازخوانی فایل اصلی ممکن نیست:\n{exc}")
                return
            output_sheet = output_workbook[sheet_name]
            output_cells = [output_sheet[c.coordinate] for c in target_cells]
            output_path = self.file_path.with_name(
                f"{self.file_path.stem}_JalaliDateDiff{self.file_path.suffix}"
            )

        else:
            # Create a minimal workbook containing the selected input dates
            # and the calculated results at their original cell coordinates.
            output_workbook = openpyxl.Workbook()
            output_sheet = output_workbook.active
            output_sheet.title = sheet_name

            for source_cell in source_cells:
                output_sheet[source_cell.coordinate] = source_cell.value

            output_cells = [output_sheet[c.coordinate] for c in target_cells]
            output_path = self.file_path.with_name(
                f"{self.file_path.stem}_JalaliDateDiff.xlsx"
            )

        occupied = [
            c.coordinate for c in output_cells
            if c.value is not None and str(c.value).strip() != ""
        ]
        if occupied and (same_file or copy_data):
            preview = ", ".join(occupied[:10])
            if len(occupied) > 10:
                preview += "، ..."
            if not messagebox.askyesno(
                "تأیید بازنویسی",
                f"بازه مقصد شامل سلول‌های دارای مقدار است ({preview}).\n"
                "آیا می‌خواهید مقادیر قبلی بازنویسی شوند؟"
            ):
                return

        for target_cell, result in zip(output_cells, results):
            target_cell.value = result

        try:
            output_workbook.save(output_path)
        except PermissionError:
            messagebox.showerror(
                "خطای ذخیره‌سازی",
                "ذخیره فایل ممکن نیست. اگر فایل مقصد باز است، آن را ببندید و دوباره تلاش کنید."
            )
            return
        except Exception as exc:
            messagebox.showerror("خطای ذخیره‌سازی", str(exc))
            return

        if same_file:
            try:
                self.workbook = openpyxl.load_workbook(
                    self.file_path,
                    keep_vba=self.file_path.suffix.lower() == ".xlsm"
                )
            except Exception:
                self.workbook = None

        if same_file:
            mode_description = "فایل اصلی به‌روزرسانی شد."
        elif copy_data:
            mode_description = "فایل جدید همراه با تمام داده‌ها و Sheetهای فایل اصلی ساخته شد."
        else:
            mode_description = (
                "فایل جدید شامل داده‌های بازه تاریخ ورودی و نتایج محاسبه‌شده ساخته شد."
            )

        self.status_var.set(
            f"پایان محاسبه | موفق: {valid_count} | خالی: {empty_count} | نامعتبر: {invalid_count}"
        )
        messagebox.showinfo(
            "عملیات با موفقیت انجام شد",
            f"{mode_description}\n\n"
            f"مسیر فایل:\n{output_path}\n\n"
            f"بازه مبدأ: {source_normalized}\n"
            f"بازه مقصد: {target_normalized}\n\n"
            f"محاسبه‌شده: {valid_count}\n"
            f"سلول خالی: {empty_count}\n"
            f"تاریخ نامعتبر: {invalid_count}"
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = JalaliDateDiffApp(root)
    root.mainloop()
