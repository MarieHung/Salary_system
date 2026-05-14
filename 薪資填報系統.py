import os
import calendar
import tkinter as tk
from datetime import date
from tkinter import messagebox, ttk

import xlrd


SHEET_NAME = "薪資檢核"
HEADER_ROW_INDEX = 0
CODE_ROW_INDEX = 1
DATA_START_ROW_INDEX = 2

SEARCH_COLUMN = "姓名"
MANUAL_EDIT_COLUMNS = ["薪俸額", "專業加給/學術研究費", "主管加給"]
CHECK_SUM_COLUMNS = MANUAL_EDIT_COLUMNS
CHECK_TARGET_COLUMN = "應付款項"
EDIT_COLUMNS = [*MANUAL_EDIT_COLUMNS, CHECK_TARGET_COLUMN]
MODIFY_DATE_COLUMN = "修改日期"
DISPLAY_COLUMNS = [*EDIT_COLUMNS, MODIFY_DATE_COLUMN]
DATABASE_FILENAME = "芳淳_202606.xls"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_PATH = os.path.join(BASE_DIR, DATABASE_FILENAME)


def format_cell_value(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if value is None:
        return ""
    return str(value)


def parse_number(text, field_name):
    clean_text = str(text).strip().replace(",", "")
    if clean_text == "":
        raise ValueError(f"{field_name}不可空白")
    try:
        value = float(clean_text)
    except ValueError as exc:
        raise ValueError(f"{field_name}必須是數字") from exc
    return int(value) if value.is_integer() else value


class SalaryWorkbook:
    def __init__(self):
        self.path = ""
        self.sheet_name = ""
        self.headers = []
        self.header_to_col = {}
        self.records = []
        self.datemode = 0

    def load(self, path):
        workbook = xlrd.open_workbook(path)
        if SHEET_NAME in workbook.sheet_names():
            sheet = workbook.sheet_by_name(SHEET_NAME)
        else:
            sheet = workbook.sheet_by_index(0)

        if sheet.nrows < DATA_START_ROW_INDEX:
            raise ValueError("檔案缺少欄名列或資料列，請確認格式是否正確。")

        headers = [str(sheet.cell_value(HEADER_ROW_INDEX, col)).strip() for col in range(sheet.ncols)]
        header_to_col = {header: index for index, header in enumerate(headers) if header}
        missing_columns = [column for column in [SEARCH_COLUMN, *EDIT_COLUMNS] if column not in header_to_col]
        if missing_columns:
            raise ValueError("檔案缺少必要欄位：" + "、".join(missing_columns))

        records = []
        for row_index in range(DATA_START_ROW_INDEX, sheet.nrows):
            row_values = [sheet.cell_value(row_index, col) for col in range(sheet.ncols)]
            if all(format_cell_value(value).strip() == "" for value in row_values):
                continue
            records.append({"excel_row": row_index + 1, "values": row_values})

        self.path = path
        self.sheet_name = sheet.name
        self.headers = headers
        self.header_to_col = header_to_col
        self.records = records
        self.datemode = workbook.datemode

    def find_by_name(self, name):
        keyword = name.strip()
        if not keyword:
            return []

        name_col = self.header_to_col[SEARCH_COLUMN]
        exact_matches = [
            record
            for record in self.records
            if format_cell_value(record["values"][name_col]).strip() == keyword
        ]
        if exact_matches:
            return exact_matches

        return [
            record
            for record in self.records
            if keyword in format_cell_value(record["values"][name_col]).strip()
        ]

    def record_to_display(self, record):
        values = record["values"]
        return [format_cell_value(values[self.header_to_col[column]]) for column in EDIT_COLUMNS]

    def get_record_value(self, record, column_name):
        column_index = self.header_to_col.get(column_name)
        if column_index is None or column_index >= len(record["values"]):
            return ""
        value = record["values"][column_index]
        if column_name == MODIFY_DATE_COLUMN and isinstance(value, float):
            try:
                return xlrd.xldate_as_datetime(value, self.datemode).strftime("%Y-%m-%d")
            except (ValueError, OverflowError):
                return format_cell_value(value)
        return format_cell_value(value)

    def update_record(self, excel_row, updates):
        try:
            import win32com.client
        except ImportError as exc:
            raise RuntimeError("找不到 pywin32/win32com，無法直接寫回 .xls 檔。") from exc

        excel = None
        workbook = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.DisplayAlerts = False
            excel.Visible = False
            workbook = excel.Workbooks.Open(os.path.abspath(self.path))
            worksheet = workbook.Worksheets(self.sheet_name)

            for column_name, value in updates.items():
                if column_name not in self.header_to_col:
                    excel_col = len(self.header_to_col) + 1
                    worksheet.Cells(HEADER_ROW_INDEX + 1, excel_col).Value = column_name
                    self.header_to_col[column_name] = excel_col - 1
                    self.headers.append(column_name)
                excel_col = self.header_to_col[column_name] + 1
                if column_name == MODIFY_DATE_COLUMN:
                    worksheet.Cells(excel_row, excel_col).NumberFormat = "@"
                    worksheet.Cells(excel_row, excel_col).Value = str(value)
                else:
                    worksheet.Cells(excel_row, excel_col).Value = value

            workbook.Save()
        except Exception as exc:
            raise RuntimeError(f"寫入 Excel 失敗：\n{exc}") from exc
        finally:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
            if excel is not None:
                excel.Quit()

        self.load(self.path)


class SalaryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("薪資填報系統")
        self.root.geometry("1180x640")
        self.root.minsize(1080, 580)

        self.workbook = SalaryWorkbook()
        self.current_matches = []
        self.selected_record = None
        self.entry_vars = {column: tk.StringVar() for column in EDIT_COLUMNS}
        for column in MANUAL_EDIT_COLUMNS:
            self.entry_vars[column].trace_add("write", lambda *_: self.update_check_status())

        self.file_var = tk.StringVar(value=DATABASE_PATH)
        self.name_var = tk.StringVar()
        self.action_var = tk.StringVar(value="修改")
        self.check_var = tk.StringVar(value="尚未查詢資料")
        today = date.today()
        self.calendar_year = today.year
        self.calendar_month = today.month
        self.selected_date_var = tk.StringVar(value="")
        self.calendar_title_var = tk.StringVar()
        self.calendar_buttons = []

        self.build_ui()
        self.try_load_default_file()

    def build_ui(self):
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True)

        salary_tab = ttk.Frame(notebook)
        ntnu_tab = ttk.Frame(notebook)
        notebook.add(salary_tab, text="薪資填報")
        notebook.add(ntnu_tab, text="NTNU系統代碼")

        main = ttk.Frame(salary_tab, padding=16)
        main.pack(fill=tk.BOTH, expand=True)

        title = ttk.Label(main, text="薪資填報系統", font=("Microsoft JhengHei", 18, "bold"))
        title.pack(anchor=tk.W)

        file_frame = ttk.LabelFrame(main, text="資料庫 Excel 檔案", padding=10)
        file_frame.pack(fill=tk.X, pady=(12, 8))
        ttk.Entry(file_frame, textvariable=self.file_var, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(file_frame, text="重新載入", command=self.load_file).pack(side=tk.LEFT, padx=(8, 0))

        query_frame = ttk.LabelFrame(main, text="查詢與動作", padding=10)
        query_frame.pack(fill=tk.X, pady=8)
        ttk.Label(query_frame, text="姓名：").grid(row=0, column=0, sticky=tk.W, padx=(0, 6), pady=4)
        name_entry = ttk.Entry(query_frame, textvariable=self.name_var, width=24)
        name_entry.grid(row=0, column=1, sticky=tk.W, pady=4)
        name_entry.bind("<Return>", lambda _event: self.search())
        ttk.Button(query_frame, text="查詢", command=self.search).grid(row=0, column=2, padx=8, pady=4)
        ttk.Label(query_frame, text="執行的動作：").grid(row=0, column=3, sticky=tk.W, padx=(24, 6), pady=4)
        action_box = ttk.Combobox(
            query_frame,
            textvariable=self.action_var,
            values=["修改"],
            state="readonly",
            width=12,
        )
        action_box.grid(row=0, column=4, sticky=tk.W, pady=4)
        query_frame.columnconfigure(5, weight=1)

        content = ttk.Frame(main)
        content.pack(fill=tk.BOTH, expand=True, pady=8)
        content.columnconfigure(0, weight=1, uniform="content")
        content.columnconfigure(1, weight=1, uniform="content")
        content.rowconfigure(0, weight=1)

        result_frame = ttk.LabelFrame(content, text="查詢結果", padding=10)
        result_frame.grid(row=0, column=0, sticky=tk.NSEW, padx=(0, 6))

        columns = ["excel_row", SEARCH_COLUMN, "單位", "職稱", *DISPLAY_COLUMNS]
        self.result_tree = ttk.Treeview(result_frame, columns=columns, show="headings", height=14)
        headings = {
            "excel_row": "Excel列",
            SEARCH_COLUMN: "姓名",
            "單位": "單位",
            "職稱": "職稱",
        }
        for column in columns:
            self.result_tree.heading(column, text=headings.get(column, column))
            width = 90
            if column in ("專業加給/學術研究費", CHECK_TARGET_COLUMN, MODIFY_DATE_COLUMN):
                width = 150
            elif column in ("excel_row", "姓名"):
                width = 70
            self.result_tree.column(column, width=width, minwidth=60, stretch=True)
        self.result_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.result_tree.bind("<<TreeviewSelect>>", self.on_result_selected)

        tree_scroll = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, command=self.result_tree.yview)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        tree_hscroll = ttk.Scrollbar(result_frame, orient=tk.HORIZONTAL, command=self.result_tree.xview)
        tree_hscroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.result_tree.configure(yscrollcommand=tree_scroll.set, xscrollcommand=tree_hscroll.set)

        edit_frame = ttk.LabelFrame(content, text="修改資料", padding=10)
        edit_frame.grid(row=0, column=1, sticky=tk.NSEW, padx=(6, 0))
        edit_frame.columnconfigure(2, weight=1)

        for row, column in enumerate(EDIT_COLUMNS):
            ttk.Label(edit_frame, text=f"{column}：").grid(row=row, column=0, sticky=tk.E, pady=6, padx=(0, 8))
            state = "readonly" if column == CHECK_TARGET_COLUMN else "normal"
            ttk.Entry(edit_frame, textvariable=self.entry_vars[column], width=22, state=state).grid(
                row=row, column=1, sticky=tk.W, pady=6
            )

        ttk.Separator(edit_frame).grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=10)

        self.check_label = ttk.Label(edit_frame, textvariable=self.check_var, wraplength=260)
        self.check_label.grid(row=5, column=0, columnspan=2, sticky=tk.W, pady=6)

        ttk.Button(edit_frame, text="確定修改資料", command=self.confirm_update).grid(
            row=6, column=0, columnspan=2, sticky=tk.EW, pady=(16, 0)
        )

        hint = ttk.Label(
            edit_frame,
            text="檢核公式：應付款項 = 薪俸額 + 專業加給/學術研究費 + 主管加給",
            foreground="gray",
            wraplength=260,
        )
        hint.grid(row=7, column=0, columnspan=2, sticky=tk.W, pady=(12, 0))

        calendar_frame = ttk.LabelFrame(edit_frame, text="修改日期", padding=8)
        calendar_frame.grid(row=0, column=2, rowspan=8, sticky=tk.NSEW, padx=(16, 0))
        self.build_calendar(calendar_frame)

        status_frame = ttk.Frame(main)
        status_frame.pack(fill=tk.X, pady=(8, 0))
        self.status_var = tk.StringVar(value="請載入資料庫檔案")
        ttk.Label(status_frame, textvariable=self.status_var, foreground="gray").pack(anchor=tk.W)

        self.build_ntnu_tab(ntnu_tab)

    def build_ntnu_tab(self, parent):
        main = ttk.Frame(parent, padding=16)
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="NTNU系統代碼", font=("Microsoft JhengHei", 18, "bold")).pack(anchor=tk.W)
        ttk.Label(main, text="此分頁已建立，可在這裡加入 NTNU 系統代碼功能。").pack(anchor=tk.W, pady=(12, 0))

    def build_calendar(self, parent):
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, columnspan=7, sticky=tk.EW)
        ttk.Button(header, text="<", width=3, command=lambda: self.change_calendar_month(-1)).pack(side=tk.LEFT)
        ttk.Label(header, textvariable=self.calendar_title_var, anchor=tk.CENTER).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=6
        )
        ttk.Button(header, text=">", width=3, command=lambda: self.change_calendar_month(1)).pack(side=tk.RIGHT)

        weekdays = ["一", "二", "三", "四", "五", "六", "日"]
        for col, label in enumerate(weekdays):
            ttk.Label(parent, text=label, anchor=tk.CENTER, width=4).grid(row=1, column=col, padx=1, pady=(8, 2))

        for row in range(6):
            row_buttons = []
            for col in range(7):
                button = ttk.Button(parent, text="", width=4)
                button.grid(row=row + 2, column=col, padx=1, pady=1)
                row_buttons.append(button)
            self.calendar_buttons.append(row_buttons)

        ttk.Label(parent, text="已選日期：").grid(row=8, column=0, columnspan=2, sticky=tk.W, pady=(10, 2))
        ttk.Label(parent, textvariable=self.selected_date_var, width=14).grid(
            row=8, column=2, columnspan=3, sticky=tk.W, pady=(10, 2)
        )
        ttk.Button(parent, text="清除日期", command=self.clear_selected_date).grid(
            row=8, column=5, columnspan=2, sticky=tk.EW, pady=(10, 2)
        )
        self.refresh_calendar()

    def change_calendar_month(self, offset):
        month = self.calendar_month + offset
        year = self.calendar_year
        if month < 1:
            month = 12
            year -= 1
        elif month > 12:
            month = 1
            year += 1
        self.calendar_year = year
        self.calendar_month = month
        self.refresh_calendar()

    def refresh_calendar(self):
        self.calendar_title_var.set(f"{self.calendar_year}-{self.calendar_month:02d}")
        weeks = calendar.monthcalendar(self.calendar_year, self.calendar_month)
        for row_index, row_buttons in enumerate(self.calendar_buttons):
            week = weeks[row_index] if row_index < len(weeks) else [0] * 7
            for col_index, button in enumerate(row_buttons):
                day = week[col_index]
                if day == 0:
                    button.configure(text="", state=tk.DISABLED, command=lambda: None)
                else:
                    button.configure(
                        text=str(day),
                        state=tk.NORMAL,
                        command=lambda selected_day=day: self.select_calendar_date(selected_day),
                    )

    def select_calendar_date(self, day):
        self.selected_date_var.set(f"{self.calendar_year}-{self.calendar_month:02d}-{day:02d}")

    def clear_selected_date(self):
        self.selected_date_var.set("")

    def try_load_default_file(self):
        if os.path.exists(self.file_var.get()):
            self.load_file()

    def load_file(self):
        file_path = DATABASE_PATH
        self.file_var.set(file_path)
        if not file_path:
            messagebox.showwarning("提醒", "請先選擇 Excel 檔案。")
            return
        if not os.path.exists(file_path):
            messagebox.showerror("錯誤", f"找不到檔案：\n{file_path}")
            return
        try:
            self.workbook.load(file_path)
        except Exception as exc:
            messagebox.showerror("載入失敗", str(exc))
            return

        self.clear_results()
        self.status_var.set(
            f"已載入：{os.path.basename(file_path)}，工作表：{self.workbook.sheet_name}，資料筆數：{len(self.workbook.records)}"
        )

    def clear_results(self):
        self.current_matches = []
        self.selected_record = None
        for item in self.result_tree.get_children():
            self.result_tree.delete(item)
        for var in self.entry_vars.values():
            var.set("")
        self.check_var.set("尚未選取資料")

    def search(self):
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("提醒", "請輸入姓名。")
            return

        try:
            self.workbook.load(DATABASE_PATH)
        except Exception as exc:
            messagebox.showerror("載入失敗", str(exc))
            return
        self.file_var.set(DATABASE_PATH)

        self.clear_results()
        matches = self.workbook.find_by_name(name)
        self.current_matches = matches

        if not matches:
            self.status_var.set(f"查無姓名包含「{name}」的資料。")
            self.check_var.set("查無資料")
            return

        for index, record in enumerate(matches):
            values = record["values"]
            row_values = [
                record["excel_row"],
                self.get_value(values, SEARCH_COLUMN),
                self.get_value(values, "單位"),
                self.get_value(values, "職稱"),
                *[self.get_value(values, column) for column in DISPLAY_COLUMNS],
            ]
            self.result_tree.insert("", tk.END, iid=str(index), values=row_values)

        first_item = self.result_tree.get_children()[0]
        self.result_tree.selection_set(first_item)
        self.result_tree.focus(first_item)
        self.status_var.set(f"找到 {len(matches)} 筆資料。")

    def get_value(self, values, column_name):
        column_index = self.workbook.header_to_col.get(column_name)
        if column_index is None or column_index >= len(values):
            return ""
        return format_cell_value(values[column_index])

    def on_result_selected(self, _event=None):
        selected = self.result_tree.selection()
        if not selected:
            return
        index = int(selected[0])
        self.selected_record = self.current_matches[index]
        for column, value in zip(EDIT_COLUMNS, self.workbook.record_to_display(self.selected_record)):
            self.entry_vars[column].set(value)
        self.selected_date_var.set(self.workbook.get_record_value(self.selected_record, MODIFY_DATE_COLUMN))
        self.update_check_status()

    def update_check_status(self):
        try:
            values = {
                column: parse_number(self.entry_vars[column].get(), column)
                for column in MANUAL_EDIT_COLUMNS
            }
        except ValueError as exc:
            self.check_var.set(f"檢核：{exc}")
            return False

        total = self.calculate_payable(values)
        self.entry_vars[CHECK_TARGET_COLUMN].set(f"{total:g}")

        try:
            target = parse_number(self.entry_vars[CHECK_TARGET_COLUMN].get(), CHECK_TARGET_COLUMN)
        except ValueError as exc:
            self.check_var.set(f"檢核：{exc}")
            return False

        if self.numbers_equal(target, total):
            self.check_var.set(f"內部檢核通過：應付款項 {target:g} = 三項合計 {total:g}")
            return True

        difference = target - total
        self.check_var.set(f"內部檢核不符：應付款項 {target:g}，三項合計 {total:g}，差額 {difference:g}")
        return False

    def calculate_payable(self, values):
        return sum(values[column] for column in CHECK_SUM_COLUMNS)

    def build_updates(self):
        manual_values = {
            column: parse_number(self.entry_vars[column].get(), column)
            for column in MANUAL_EDIT_COLUMNS
        }
        payable = self.calculate_payable(manual_values)
        self.entry_vars[CHECK_TARGET_COLUMN].set(f"{payable:g}")
        return {
            **manual_values,
            CHECK_TARGET_COLUMN: payable,
            MODIFY_DATE_COLUMN: self.selected_date_var.get().strip(),
        }

    def internal_check_updates(self, updates):
        expected_payable = self.calculate_payable(updates)
        return self.numbers_equal(updates[CHECK_TARGET_COLUMN], expected_payable)

    def numbers_equal(self, left, right):
        return abs(left - right) < 0.000001

    def confirm_update(self):
        if self.action_var.get() != "修改":
            messagebox.showwarning("提醒", "請選擇執行的動作。")
            return
        if self.selected_record is None:
            messagebox.showwarning("提醒", "請先查詢並選取要修改的資料。")
            return

        try:
            updates = self.build_updates()
        except ValueError as exc:
            messagebox.showerror("資料格式錯誤", str(exc))
            return

        if not self.internal_check_updates(updates):
            messagebox.showerror("內部檢核錯誤", "應付款項加總結果不正確，未寫入資料。")
            return

        name = self.get_value(self.selected_record["values"], SEARCH_COLUMN)
        excel_row = self.selected_record["excel_row"]
        confirmed = messagebox.askyesno(
            "確認修改",
            f"確定要修改「{name}」在 Excel 第 {excel_row} 列的薪資資料嗎？",
        )
        if not confirmed:
            return

        try:
            self.workbook.update_record(excel_row, updates)
        except Exception as exc:
            messagebox.showerror("修改失敗", str(exc))
            return

        messagebox.showinfo("完成", "資料已直接修改並存回原檔。")
        self.search()


def main():
    root = tk.Tk()
    try:
        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except tk.TclError:
        pass
    app = SalaryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
