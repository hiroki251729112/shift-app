import tkinter as tk
from tkinter import ttk, messagebox
import re
import json
import os
import calendar
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


EMPLOYEE_FILE = "employees.json"
OUTPUT_DIR = "shift_outputs"

DEFAULT_NO_TIME_SHIFT = "17-24"

WEEKDAY_JP = ["月", "火", "水", "木", "金", "土", "日"]


def load_employees():
    if not os.path.exists(EMPLOYEE_FILE):
        default_employees = ["松本", "田村", "中村", "遠藤", "坂本", "小川"]
        save_employees(default_employees)
        return default_employees

    with open(EMPLOYEE_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_employees(employees):
    with open(EMPLOYEE_FILE, "w", encoding="utf-8") as f:
        json.dump(employees, f, ensure_ascii=False, indent=2)


def get_period_range(year, month, period):
    if period == "前半":
        return 1, 15

    last_day = calendar.monthrange(year, month)[1]
    return 16, last_day


def normalize_text(text):
    table = str.maketrans({
        "０": "0", "１": "1", "２": "2", "３": "3", "４": "4",
        "５": "5", "６": "6", "７": "7", "８": "8", "９": "9",
        "：": ":", "〜": "-", "～": "-", "－": "-", "ー": "-",
        "，": ",", "、": ","
    })
    return text.translate(table)


def normalize_japanese_time(text):
    text = re.sub(r"(\d{1,2})時半", r"\1:30", text)
    text = re.sub(r"(\d{1,2})時(\d{1,2})分", r"\1:\2", text)
    text = re.sub(r"(\d{1,2})時", r"\1:00", text)
    return text


def convert_time_to_shift_format(time_text):
    """
    17:00 -> 17
    17:30 -> 17.5
    18:00 -> 18
    23:30 -> 23.5
    17.5 -> 17.5
    """

    time_text = time_text.strip()

    if "." in time_text:
        hour, decimal = time_text.split(".", 1)
        if decimal == "5":
            return f"{int(hour)}.5"
        return time_text

    if ":" in time_text:
        hour, minute = time_text.split(":", 1)
        hour = int(hour)
        minute = int(minute)

        if minute == 0:
            return str(hour)
        elif minute == 30:
            return f"{hour}.5"
        else:
            value = hour + minute / 60
            return str(round(value, 2))

    return str(int(time_text))


def parse_time_from_context(context):
    """
    文中の時間表現をシフト表用に変換する。

    時間なし -> 17-24
    18時から -> 18-
    18:00 -> 18-
    17:30から -> 17.5-
    17時から23時まで -> 17-23
    17:30-23:30 -> 17.5-23.5
    """

    context = normalize_text(context)
    context = normalize_japanese_time(context)

    time_pattern = r"\d{1,2}(?::\d{1,2}|\.5)?"

    range_pattern = re.compile(
        rf"(?P<start>{time_pattern})\s*(?:-|から)\s*(?P<end>{time_pattern})\s*(?:まで)?"
    )
    range_match = range_pattern.search(context)

    if range_match:
        start = convert_time_to_shift_format(range_match.group("start"))
        end = convert_time_to_shift_format(range_match.group("end"))
        return f"{start}-{end}"

    single_pattern = re.compile(rf"(?P<start>{time_pattern})\s*(?:から|以降|入り|出勤|で)?")
    single_match = single_pattern.search(context)

    if single_match:
        start = convert_time_to_shift_format(single_match.group("start"))
        return f"{start}-"

    return DEFAULT_NO_TIME_SHIFT


def add_unique_shift(shifts_dict, day, time_text):
    if day not in shifts_dict:
        shifts_dict[day] = time_text
    else:
        if time_text not in shifts_dict[day].split(", "):
            shifts_dict[day] += f", {time_text}"


def get_weekday_for_day(year, month, day):
    weekday_index = calendar.weekday(year, month, day)
    return WEEKDAY_JP[weekday_index]


def extract_except_all_pattern(text, year, month, start_day, end_day):
    """
    例：
    17日以外すべて出勤可能です
    17日と18日以外全部出れます
    """

    text = normalize_text(text)

    if "以外" not in text:
        return None

    if not any(word in text for word in ["すべて", "全て", "全部", "出勤可能", "出れ", "出られ"]):
        return None

    before_except = text.split("以外")[0]
    excluded_days = [int(d) for d in re.findall(r"(\d{1,2})日", before_except)]

    time_text = parse_time_from_context(text)

    shifts = {}

    for day in range(start_day, end_day + 1):
        if day not in excluded_days:
            add_unique_shift(shifts, day, time_text)

    excluded = [
        {"day": day, "time": time_text}
        for day in excluded_days
        if start_day <= day <= end_day
    ]

    return shifts, excluded


def extract_weekly_pattern(text, year, month, start_day, end_day):
    """
    例：
    毎週水曜と金曜でお願いします
    毎週水曜日、金曜日出れます
    """

    text = normalize_text(text)

    if "毎週" not in text:
        return None

    target_weekdays = []

    for wd in WEEKDAY_JP:
        if f"{wd}曜" in text or f"{wd}曜日" in text:
            target_weekdays.append(wd)

    if not target_weekdays:
        return None

    time_text = parse_time_from_context(text)

    shifts = {}

    for day in range(start_day, end_day + 1):
        weekday = get_weekday_for_day(year, month, day)
        if weekday in target_weekdays:
            add_unique_shift(shifts, day, time_text)

    return shifts, []


def extract_normal_date_patterns(text, start_day, end_day):
    """
    通常の日付指定に対応する。

    例：
    6日（土）18:00
    13日 18:00
    12日と15日の18時から
    """

    text = normalize_text(text)
    text = normalize_japanese_time(text)

    shifts = {}
    excluded = []

    date_token = r"\d{1,2}日(?:\s*[（(][月火水木金土日][）)])?"
    separator = r"(?:\s*(?:と|,|・|や|または)\s*)"

    pattern = re.compile(
        rf"(?P<dates>{date_token}(?:{separator}{date_token})*)"
        rf"\s*(?:の)?"
        rf"(?P<context>[^\n。]*)"
    )

    for match in pattern.finditer(text):
        dates_part = match.group("dates")
        context = match.group("context")

        days = [int(d) for d in re.findall(r"(\d{1,2})日", dates_part)]
        time_text = parse_time_from_context(context)

        for day in days:
            data = {"day": day, "time": time_text}

            if start_day <= day <= end_day:
                add_unique_shift(shifts, day, time_text)
            else:
                excluded.append(data)

    return shifts, excluded


def extract_shift_dates(text, year, month, start_day, end_day):
    """
    文章から出勤可能日を抽出するメイン処理。
    """

    text = normalize_text(text)

    except_result = extract_except_all_pattern(text, year, month, start_day, end_day)
    if except_result is not None:
        shifts_dict, excluded = except_result
        results = [{"day": day, "time": shifts_dict[day]} for day in sorted(shifts_dict.keys())]
        return results, excluded

    weekly_result = extract_weekly_pattern(text, year, month, start_day, end_day)
    if weekly_result is not None:
        shifts_dict, excluded = weekly_result
        results = [{"day": day, "time": shifts_dict[day]} for day in sorted(shifts_dict.keys())]
        return results, excluded

    shifts_dict, excluded = extract_normal_date_patterns(text, start_day, end_day)
    results = [{"day": day, "time": shifts_dict[day]} for day in sorted(shifts_dict.keys())]

    return results, excluded


def create_or_load_workbook(file_path, year, month, start_day, end_day):
    if os.path.exists(file_path):
        wb = load_workbook(file_path)
        ws = wb.active
        return wb, ws

    wb = Workbook()
    ws = wb.active
    ws.title = "シフト希望"

    ws.cell(row=1, column=1, value="日付")
    ws.cell(row=2, column=1, value="曜日")

    col = 2
    for day in range(start_day, end_day + 1):
        ws.cell(row=1, column=col, value=f"{day}日")
        ws.cell(row=2, column=col, value=get_weekday_for_day(year, month, day))
        col += 1

    apply_excel_style(ws, start_day, end_day)

    return wb, ws


def apply_excel_style(ws, start_day, end_day):
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill("solid", fgColor="FCE4D6")
    weekday_fill = PatternFill("solid", fgColor="E2F0D9")
    name_fill = PatternFill("solid", fgColor="FFF2CC")

    max_col = end_day - start_day + 2

    for row in range(1, 3):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(bold=True)
            cell.border = border
            if row == 1:
                cell.fill = header_fill
            else:
                cell.fill = weekday_fill

    ws.column_dimensions["A"].width = 14

    for col in range(2, max_col + 1):
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = 10

    for row in range(3, ws.max_row + 1):
        ws.cell(row=row, column=1).fill = name_fill


def find_employee_row(ws, employee_name):
    for row in range(3, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == employee_name:
            return row

    new_row = ws.max_row + 1
    if new_row < 3:
        new_row = 3

    ws.cell(row=new_row, column=1, value=employee_name)
    return new_row


def save_to_excel(year, month, period, employee_name, shifts):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    start_day, end_day = get_period_range(year, month, period)

    file_name = f"{year}_{month:02d}_{period}_shift.xlsx"
    file_path = os.path.join(OUTPUT_DIR, file_name)

    wb, ws = create_or_load_workbook(file_path, year, month, start_day, end_day)

    employee_row = find_employee_row(ws, employee_name)

    for shift in shifts:
        day = shift["day"]
        time_text = shift["time"]

        col = day - start_day + 2
        current_value = ws.cell(row=employee_row, column=col).value

        if current_value:
            if time_text not in str(current_value).split(", "):
                ws.cell(row=employee_row, column=col, value=f"{current_value}, {time_text}")
        else:
            ws.cell(row=employee_row, column=col, value=time_text)

    apply_excel_style(ws, start_day, end_day)

    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    name_fill = PatternFill("solid", fgColor="FFF2CC")

    for row in range(3, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        ws.cell(row=row, column=1).fill = name_fill

    wb.save(file_path)
    return file_path


class ShiftApp:
    def __init__(self, root):
        self.root = root
        self.root.title("シフト希望整理アプリ")
        self.root.geometry("760x580")

        now = datetime.now()
        self.year = now.year
        self.month = now.month
        self.period = "前半"

        self.employees = load_employees()

        self.selected_employee = None
        self.current_shifts = []
        self.excluded_shifts = []

        self.show_period_screen()

    def clear_screen(self):
        for widget in self.root.winfo_children():
            widget.destroy()

    def show_period_screen(self):
        self.clear_screen()

        title = tk.Label(self.root, text="シフト対象期間を選択", font=("Meiryo", 18, "bold"))
        title.pack(pady=30)

        frame = tk.Frame(self.root)
        frame.pack(pady=20)

        tk.Label(frame, text="年：", font=("Meiryo", 12)).grid(row=0, column=0, padx=10, pady=10)

        current_year = datetime.now().year
        year_values = [str(y) for y in range(current_year - 1, current_year + 4)]
        self.year_var = tk.StringVar(value=str(self.year))

        year_combo = ttk.Combobox(
            frame,
            textvariable=self.year_var,
            values=year_values,
            state="readonly",
            width=15
        )
        year_combo.grid(row=0, column=1, padx=10, pady=10)

        tk.Label(frame, text="月：", font=("Meiryo", 12)).grid(row=1, column=0, padx=10, pady=10)

        self.month_var = tk.StringVar(value=f"{self.month}月")
        month_values = [f"{i}月" for i in range(1, 13)]
        month_combo = ttk.Combobox(
            frame,
            textvariable=self.month_var,
            values=month_values,
            state="readonly",
            width=15
        )
        month_combo.grid(row=1, column=1, padx=10, pady=10)

        tk.Label(frame, text="期間：", font=("Meiryo", 12)).grid(row=2, column=0, padx=10, pady=10)

        self.period_var = tk.StringVar(value=self.period)
        period_combo = ttk.Combobox(
            frame,
            textvariable=self.period_var,
            values=["前半", "後半"],
            state="readonly",
            width=15
        )
        period_combo.grid(row=2, column=1, padx=10, pady=10)

        next_button = tk.Button(
            self.root,
            text="次へ",
            font=("Meiryo", 13),
            width=15,
            command=self.set_period
        )
        next_button.pack(pady=30)

    def set_period(self):
        self.year = int(self.year_var.get())
        self.month = int(self.month_var.get().replace("月", ""))
        self.period = self.period_var.get()
        self.show_input_screen()

    def show_input_screen(self):
        self.clear_screen()

        start_day, end_day = get_period_range(self.year, self.month, self.period)

        title_text = f"対象：{self.year}年{self.month}月 {self.period} {start_day}日〜{end_day}日"
        title = tk.Label(self.root, text=title_text, font=("Meiryo", 16, "bold"))
        title.pack(pady=15)

        top_frame = tk.Frame(self.root)
        top_frame.pack(pady=5)

        tk.Label(top_frame, text="名前：", font=("Meiryo", 12)).grid(row=0, column=0, padx=5)

        self.employee_var = tk.StringVar()
        if self.employees:
            self.employee_var.set(self.employees[0])
        else:
            self.employee_var.set("")

        self.employee_combo = ttk.Combobox(
            top_frame,
            textvariable=self.employee_var,
            values=self.employees,
            state="readonly",
            width=25
        )
        self.employee_combo.grid(row=0, column=1, padx=5)

        text_label = tk.Label(self.root, text="シフト希望文を入力", font=("Meiryo", 12))
        text_label.pack(pady=10)

        self.shift_text = tk.Text(self.root, width=74, height=16, font=("Meiryo", 11))
        self.shift_text.pack(pady=5)

        example_label = tk.Label(
            self.root,
            text="例：12日と15日の18時から / 17日以外すべて出勤可能 / 毎週水曜と金曜",
            font=("Meiryo", 9),
            fg="gray"
        )
        example_label.pack(pady=3)

        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=15)

        complete_button = tk.Button(
            button_frame,
            text="完了",
            font=("Meiryo", 12),
            width=12,
            command=self.analyze_text
        )
        complete_button.grid(row=0, column=0, padx=6)

        add_employee_button = tk.Button(
            button_frame,
            text="従業員追加",
            font=("Meiryo", 12),
            width=12,
            command=self.show_add_employee_screen
        )
        add_employee_button.grid(row=0, column=1, padx=6)

        delete_employee_button = tk.Button(
            button_frame,
            text="従業員削除",
            font=("Meiryo", 12),
            width=12,
            command=self.show_delete_employee_screen
        )
        delete_employee_button.grid(row=0, column=2, padx=6)

        change_period_button = tk.Button(
            button_frame,
            text="期間変更",
            font=("Meiryo", 12),
            width=12,
            command=self.show_period_screen
        )
        change_period_button.grid(row=0, column=3, padx=6)

    def analyze_text(self):
        employee_name = self.employee_var.get()
        text = self.shift_text.get("1.0", tk.END).strip()

        if not employee_name:
            messagebox.showwarning("確認", "従業員を選択してください。")
            return

        if not text:
            messagebox.showwarning("確認", "シフト希望文を入力してください。")
            return

        start_day, end_day = get_period_range(self.year, self.month, self.period)

        shifts, excluded = extract_shift_dates(
            text,
            self.year,
            self.month,
            start_day,
            end_day
        )

        if not shifts:
            messagebox.showwarning(
                "確認",
                "対象期間内の出勤可能日が見つかりませんでした。"
            )
            return

        self.selected_employee = employee_name
        self.current_shifts = shifts
        self.excluded_shifts = excluded

        self.show_result_screen()

    def show_result_screen(self):
        self.clear_screen()

        start_day, end_day = get_period_range(self.year, self.month, self.period)

        title = tk.Label(
            self.root,
            text=f"対象：{self.year}年{self.month}月 {self.period} {start_day}日〜{end_day}日",
            font=("Meiryo", 15, "bold")
        )
        title.pack(pady=15)

        name_label = tk.Label(
            self.root,
            text=f"{self.selected_employee}さんの出勤可能日",
            font=("Meiryo", 14)
        )
        name_label.pack(pady=10)

        result_frame = tk.Frame(self.root)
        result_frame.pack(pady=10)

        for shift in self.current_shifts:
            weekday = get_weekday_for_day(self.year, self.month, shift["day"])
            text = f"{self.month}月{shift['day']}日（{weekday}）　{shift['time']}"
            tk.Label(result_frame, text=text, font=("Meiryo", 12)).pack(anchor="w")

        if self.excluded_shifts:
            warning = tk.Label(
                self.root,
                text="※対象期間外の日付は除外しました。",
                font=("Meiryo", 10),
                fg="red"
            )
            warning.pack(pady=10)

        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=25)

        back_button = tk.Button(
            button_frame,
            text="戻る",
            font=("Meiryo", 12),
            width=12,
            command=self.show_input_screen
        )
        back_button.grid(row=0, column=0, padx=10)

        save_button = tk.Button(
            button_frame,
            text="追加",
            font=("Meiryo", 12),
            width=12,
            command=self.save_result
        )
        save_button.grid(row=0, column=1, padx=10)

    def save_result(self):
        file_path = save_to_excel(
            self.year,
            self.month,
            self.period,
            self.selected_employee,
            self.current_shifts
        )

        messagebox.showinfo(
            "保存完了",
            f"保存しました。\n\n{file_path}"
        )

        self.show_input_screen()

    def show_add_employee_screen(self):
        self.clear_screen()

        title = tk.Label(self.root, text="従業員追加", font=("Meiryo", 18, "bold"))
        title.pack(pady=30)

        frame = tk.Frame(self.root)
        frame.pack(pady=20)

        tk.Label(frame, text="名前：", font=("Meiryo", 12)).grid(row=0, column=0, padx=10)

        self.new_employee_var = tk.StringVar()
        entry = tk.Entry(frame, textvariable=self.new_employee_var, font=("Meiryo", 12), width=25)
        entry.grid(row=0, column=1, padx=10)
        entry.focus()

        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=30)

        complete_button = tk.Button(
            button_frame,
            text="完了",
            font=("Meiryo", 12),
            width=12,
            command=self.add_employee
        )
        complete_button.grid(row=0, column=0, padx=10)

        back_button = tk.Button(
            button_frame,
            text="戻る",
            font=("Meiryo", 12),
            width=12,
            command=self.show_input_screen
        )
        back_button.grid(row=0, column=1, padx=10)

    def add_employee(self):
        new_name = self.new_employee_var.get().strip()

        if not new_name:
            messagebox.showwarning("確認", "名前を入力してください。")
            return

        if new_name in self.employees:
            messagebox.showwarning("確認", "すでに登録されています。")
            return

        self.employees.append(new_name)
        save_employees(self.employees)

        messagebox.showinfo("追加完了", f"{new_name}さんを追加しました。")
        self.show_input_screen()

    def show_delete_employee_screen(self):
        self.clear_screen()

        title = tk.Label(self.root, text="従業員削除", font=("Meiryo", 18, "bold"))
        title.pack(pady=30)

        if not self.employees:
            message = tk.Label(
                self.root,
                text="削除できる従業員が登録されていません。",
                font=("Meiryo", 12)
            )
            message.pack(pady=20)

            back_button = tk.Button(
                self.root,
                text="戻る",
                font=("Meiryo", 12),
                width=12,
                command=self.show_input_screen
            )
            back_button.pack(pady=30)
            return

        frame = tk.Frame(self.root)
        frame.pack(pady=20)

        tk.Label(frame, text="削除する従業員：", font=("Meiryo", 12)).grid(row=0, column=0, padx=10)

        self.delete_employee_var = tk.StringVar(value=self.employees[0])

        delete_combo = ttk.Combobox(
            frame,
            textvariable=self.delete_employee_var,
            values=self.employees,
            state="readonly",
            width=25
        )
        delete_combo.grid(row=0, column=1, padx=10)

        note_label = tk.Label(
            self.root,
            text="※従業員リストから削除します。保存済みのExcelファイルの内容は削除されません。",
            font=("Meiryo", 10),
            fg="gray"
        )
        note_label.pack(pady=10)

        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=30)

        delete_button = tk.Button(
            button_frame,
            text="削除",
            font=("Meiryo", 12),
            width=12,
            command=self.delete_employee
        )
        delete_button.grid(row=0, column=0, padx=10)

        back_button = tk.Button(
            button_frame,
            text="戻る",
            font=("Meiryo", 12),
            width=12,
            command=self.show_input_screen
        )
        back_button.grid(row=0, column=1, padx=10)

    def delete_employee(self):
        delete_name = self.delete_employee_var.get()

        if not delete_name:
            messagebox.showwarning("確認", "削除する従業員を選択してください。")
            return

        confirm = messagebox.askyesno(
            "削除確認",
            f"{delete_name}さんを従業員リストから削除しますか？\n\n"
            "※保存済みのExcelファイルの内容は削除されません。"
        )

        if not confirm:
            return

        if delete_name in self.employees:
            self.employees.remove(delete_name)
            save_employees(self.employees)

            messagebox.showinfo("削除完了", f"{delete_name}さんを削除しました。")
            self.show_input_screen()
        else:
            messagebox.showwarning("確認", "選択した従業員が見つかりませんでした。")


if __name__ == "__main__":
    root = tk.Tk()
    app = ShiftApp(root)
    root.mainloop()