from collections import defaultdict
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal
from html import escape
from html.parser import HTMLParser
import json
from pathlib import Path
import os
import re
from tempfile import TemporaryDirectory, mkdtemp



APP_VERSION = "2.1"
RESULT_FOLDER = "S7_차감결과"


class StockTable(HTMLParser):
    def __init__(self, source):
        super().__init__()
        self.rows = []
        self.row = None
        self.cell = None
        self.feed(source)

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None:
            self.row.append("".join(self.cell).strip())
            self.cell = None
        elif tag == "tr" and self.row is not None:
            if self.row:
                self.rows.append(self.row)
            self.row = None


def stock_columns(header):
    labels = [re.sub(r"[\s\ufeff]+", "", str(value or "")) for value in header]
    for code_label in ("품목번호", "품번", "품목코드"):
        if code_label in labels:
            break
    else:
        return None
    for amount_label in ("재고량", "재고수량", "입고수량", "입고량"):
        if amount_label in labels:
            return labels.index(code_label), labels.index(amount_label)
    return None


def find_stock_table(rows):
    for index, row in enumerate(rows):
        if stock_columns(row) is not None:
            return row, rows[index + 1:]
    return None


def read_stock(path):
    raw = path.read_bytes()
    if raw.startswith(b"PK\x03\x04"):
        from io import BytesIO

        book = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        try:
            for sheet in book.worksheets:
                table = find_stock_table(list(sheet.values))
                if table is not None:
                    return *table, None
        finally:
            book.close()
        file_format = "Excel .xlsx"
    elif raw.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        import xlrd

        with xlrd.open_workbook(file_contents=raw, on_demand=True) as book:
            for sheet in book.sheets():
                table = find_stock_table([sheet.row_values(i) for i in range(sheet.nrows)])
                if table is not None:
                    return *table, None
        file_format = "Excel .xls"
    else:
        for encoding in ("utf-8-sig", "cp949", "utf-16", "utf-16-le", "utf-16-be"):
            try:
                source = raw.decode(encoding)
            except UnicodeError:
                continue
            table = find_stock_table(StockTable(source).rows)
            if table is not None:
                return *table, encoding
        file_format = "HTML 또는 기타 형식"
    raise ValueError(
        f"입고 목록에서 품목번호와 재고량 열을 찾을 수 없습니다.\n"
        f"파일: {path.name}\n확인한 형식: {file_format}\n"
        "Excel에서 해당 열이 있는 ERP 입고 목록인지 확인해 주세요."
    )


def part(value):
    return str(value if value is not None else "").strip().upper()


def quantity(value):
    text = re.sub(r"\s+", "", str(value if value is not None else "")).replace(",", "")
    match = re.fullmatch(r"([0-9]+(?:\.0+)?)(?:EA)?", text, re.I)
    return int(Decimal(match[1])) if match else 0


def is_schedule(value):
    label = re.sub(r"\s+", "", str(value or ""))
    return bool(re.fullmatch(r"조(?:WW-DD|\d{1,2}[-./]\d{1,2})(?:@+)?", label, re.I)
                or re.match(r"^(?:조립|협력사입고)", label)
                or re.fullmatch(r"(?:(?:0?[1-9]|1[0-2])월)?(?:두영|세영|광진|홍린|재성)@*", label)
                or re.fullmatch(r"서(?:\d{1,4}@*|@+)", label))


@dataclass
class Entry:
    row: int
    part: str
    amount: int


def read_plan(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if "S7계획" not in book.sheetnames:
            raise ValueError("선택한 파일에서 S7계획 시트를 찾을 수 없습니다.")
        rows = book["S7계획"].iter_rows(min_col=5, max_col=10, values_only=True)
        header = next(rows, ())
        if not header or tuple(part(header[i]) for i in (0, 4, 5)) != ("P/NO", "생산", "납품"):
            raise ValueError("S7계획의 E열(P/NO), I열(생산), J열(납품)을 확인해 주세요.")
        entries = []
        for number, row in enumerate(rows, 2):
            code, amount = part(row[0]), quantity(row[4])
            if code and amount and is_schedule(row[5]):
                entries.append(Entry(number, code, amount))
        return entries
    finally:
        book.close()


def totals(entries):
    result = defaultdict(int)
    for entry in entries:
        result[entry.part] += entry.amount
    return result


def deduct(entries, available):
    changes = {}
    used = 0
    for entry in entries:
        amount = min(entry.amount, available.get(entry.part, 0))
        if amount:
            available[entry.part] -= amount
            changes[entry.row] = entry.amount - amount
            used += amount
    return changes, used


def write_stock(path, header, rows, encoding, changes):
    _, amount_col = stock_columns(header)
    if encoding is None and path.suffix.lower() == ".xls":
        import xlwt

        book = xlwt.Workbook()
        sheet = book.add_sheet("입고 목록")
        for column, value in enumerate(header):
            sheet.write(0, column, value)
        output_row = 1
        for index, row in enumerate(rows):
            if changes.get(index) == 0:
                continue
            for column, value in enumerate(row):
                if column == amount_col and index in changes:
                    value = changes[index]
                if value is not None:
                    sheet.write(output_row, column, value)
            output_row += 1
        book.save(str(path))
        return
    if encoding is None:
        book = Workbook()
        try:
            sheet = book.active
            sheet.title = "입고 목록"
            sheet.append(header)
            for index, row in enumerate(rows):
                if changes.get(index) == 0:
                    continue
                values = list(row)
                if index in changes:
                    values[amount_col] = changes[index]
                sheet.append(values)
                for cell in sheet[sheet.max_row]:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            book.save(path)
        finally:
            book.close()
        return
    lines = ['<table border="1" style="font-family:돋움;font-size:10pt">']
    lines.append('<tr align="center" bgcolor="LightGrey">' +
                 "".join(f"<td>{escape(value)}</td>" for value in header) + "</tr>")
    for index, row in enumerate(rows):
        if index in changes:
            if changes[index] == 0:
                continue
            row = list(row)
            row[amount_col] = f"{changes[index]:,}"
        lines.append("<tr>" + "".join(f"<td>{escape(value)}</td>" for value in row) + "</tr>")
    lines.append("</table>")
    path.write_text("".join(lines), encoding=encoding)


def run(plan_path, stock_path, output_path, mode, stock_data=None):
    if output_path.resolve() in {plan_path.resolve(), stock_path.resolve()}:
        raise ValueError("결과 파일은 원본과 다른 이름으로 저장해 주세요.")
    header, rows, encoding = stock_data if stock_data is not None else read_stock(stock_path)
    code_col, amount_col = stock_columns(header)
    stock = []
    for index, row in enumerate(rows):
        if len(row) > max(code_col, amount_col):
            code, amount = part(row[code_col]), quantity(row[amount_col])
            if code and amount:
                stock.append(Entry(index, code, amount))
    plan = read_plan(plan_path)
    target, source = (plan, stock) if mode == "plan" else (stock, plan)
    changes, used = deduct(target, totals(source))

    with TemporaryDirectory(dir=output_path.parent) as directory:
        temporary = Path(directory) / output_path.name
        if mode == "plan":
            if changes:
                book = load_workbook(plan_path)
                try:
                    sheet = book["S7계획"]
                    for row, remaining in changes.items():
                        sheet.cell(row, 9).value = remaining or None
                        if remaining == 0:
                            sheet.cell(row, 10).value = None
                    book.save(temporary)
                finally:
                    book.close()
            else:
                temporary.write_bytes(plan_path.read_bytes())
        elif changes or encoding is None:
            write_stock(temporary, header, rows, encoding, changes)
        else:
            temporary.write_bytes(stock_path.read_bytes())
        temporary.replace(output_path)
    details = [(entry.row, entry.part, entry.amount, entry.amount - changes[entry.row],
                changes[entry.row]) for entry in target if entry.row in changes]
    return details, used


def user_folder(name, registry_name):
    if os.name == "nt":
        import winreg

        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
            ) as key:
                folder, _ = winreg.QueryValueEx(key, registry_name)
            if folder:
                return Path(os.path.expandvars(folder))
        except OSError:
            pass
    return Path.home() / name


def downloads_folder():
    return user_folder("Downloads", "{374DE290-123F-4565-9164-39C4925E467B}")


def latest_input(folders, name_pattern, modified_on=None):
    for folder in dict.fromkeys(folders):
        try:
            matches = [
                (file.stat().st_mtime_ns, file.name.casefold(), file)
                for file in folder.iterdir()
                if name_pattern.fullmatch(file.name) and file.is_file()
            ]
        except OSError:
            continue
        if modified_on is not None:
            matches = [item for item in matches if date.fromtimestamp(item[0] / 1e9) == modified_on]
        if matches:
            return max(matches, key=lambda item: item[:2])[2]
    return None


def previous_workday(today=None):
    target = (today or date.today()) - timedelta(days=1)
    while target.weekday() >= 5:
        target -= timedelta(days=1)
    return target


def auto_inputs(settings, today=None, require_today_stock=False):
    today = today or date.today()
    yesterday = previous_workday(today)
    desktop = user_folder("Desktop", "Desktop")
    downloads = downloads_folder()
    defaults = {
        "plan": [desktop / "필수파일" / "s7계획서", desktop / "s7계획서"],
        "stock": [downloads],
    }
    patterns = {
        "plan": re.compile(
            rf"(?:{yesterday:%m%d}|{yesterday:%y%m%d}|{yesterday:%Y%m%d})s7\.xlsx", re.I
        ),
        "stock": re.compile(r"Stk_In_List(?:\s*\(\d+\)|_\d+)?\.xlsx?", re.I),
    }
    found = {}
    for key, folders in defaults.items():
        if settings.get(key):
            folders = [Path(settings[key]), *folders]
        if key == "plan":
            results = (downloads / RESULT_FOLDER).resolve()
            folders = [
                folder for folder in folders
                if results not in (folder.resolve(), *folder.resolve().parents)
                and not any(parent.name.startswith("S7_차감_") for parent in (folder, *folder.parents))
                and folder.resolve() != downloads.resolve()
            ]
        modified_on = today if key == "stock" and require_today_stock else None
        match = latest_input(folders, patterns[key], modified_on)
        found[key] = str(match) if match else ""
    return found


def run_and_save(plan_path, stock_path, mode, output_folder=None):
    stock_data = read_stock(stock_path)
    target = plan_path if mode == "plan" else stock_path
    folder = output_folder if output_folder is not None else downloads_folder()
    folder.mkdir(parents=True, exist_ok=True)
    output_path = folder / target.name
    if output_path.resolve() in {plan_path.resolve(), stock_path.resolve()}:
        raise ValueError("원본 파일이 결과 저장 경로와 같습니다. 원본 계획서를 계획서 폴더에 둔 뒤 실행해 주세요.")
    return output_path, run(plan_path, stock_path, output_path, mode, stock_data)


def gui(auto_start=False):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title(f"S7 조립·협력사 입고 차감 v{APP_VERSION}")
    root.columnconfigure(1, weight=1)
    root.minsize(620, 135)
    config = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "S7Deduct" / "paths.json"
    try:
        settings = json.loads(config.read_text(encoding="utf-8"))
        if not isinstance(settings, dict):
            settings = {}
        settings = {key: value for key, value in settings.items() if isinstance(value, str)}
    except (OSError, ValueError):
        settings = {}
    found = auto_inputs(settings, require_today_stock=auto_start)
    plan = tk.StringVar(value=found["plan"])
    stock = tk.StringVar(value=found["stock"])

    def choose(variable, pattern):
        filename = filedialog.askopenfilename(filetypes=[("Excel", pattern)])
        if filename:
            variable.set(filename)

    def execute():
        if not plan.get():
            yesterday = previous_workday()
            messagebox.showerror("파일 선택", f"직전 근무일 S7 계획서({yesterday:%m%d}s7.xlsx)를 찾지 못했습니다.\n찾아보기에서 계획서를 선택해 주세요.")
            return
        if not stock.get():
            messagebox.showerror("파일 선택", "ERP 입고 목록을 자동으로 선택하지 못했습니다. 오늘 목록을 다운로드한 뒤 다시 열거나 찾아보기에서 선택해 주세요.")
            return
        plan_path, stock_path = Path(plan.get()), Path(stock.get())
        try:
            output_path, (details, amount) = run_and_save(
                plan_path, stock_path, "plan", downloads_folder()
            )
        except Exception as error:
            messagebox.showerror("처리 실패", str(error))
            return
        try:
            config.parent.mkdir(parents=True, exist_ok=True)
            config.write_text(json.dumps({
                "plan": str(plan_path.resolve().parent),
                "stock": str(stock_path.resolve().parent),
            }, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
        result = tk.Toplevel(root)
        result.title("차감 결과")
        result.columnconfigure(0, weight=1)
        result.rowconfigure(1, weight=1)
        summary = f"{len(details):,}행 · 총 {amount:,}EA 차감" if details else "차감된 품번이 없습니다."
        ttk.Label(result, text=summary, padding=8).grid(row=0, column=0, sticky="w")
        columns = ("S7 행", "품번", "차감 전", "차감량", "잔량")
        table = ttk.Treeview(result, columns=columns, show="headings", height=min(18, max(3, len(details))))
        for column, width in zip(columns, (65, 160, 95, 95, 95)):
            table.heading(column, text=column)
            table.column(column, width=width, anchor="w" if column == "품번" else "e")
        for row, code, before, taken, left in details:
            table.insert("", "end", values=(row, code, f"{before:,}", f"{taken:,}", f"{left:,}"))
        table.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(result, orient="vertical", command=table.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        table.configure(yscrollcommand=scroll.set)
        ttk.Label(result, text=str(output_path.resolve()), padding=8).grid(row=2, column=0, sticky="w")
        ttk.Button(result, text="확인", command=result.destroy).grid(row=3, column=0, pady=6)
        result.transient(root)
        result.grab_set()

    for number, (title, variable, pattern) in enumerate([
        ("S7 계획서", plan, "*.xlsx"), ("ERP 입고 목록", stock, ("*.xls", "*.xlsx"))
    ]):
        ttk.Label(root, text=title).grid(row=number, column=0, padx=10, pady=8, sticky="w")
        ttk.Entry(root, textvariable=variable).grid(row=number, column=1, padx=4, sticky="ew")
        ttk.Button(root, text="찾아보기", command=lambda v=variable, p=pattern: choose(v, p)).grid(
            row=number, column=2, padx=10)
    ttk.Button(root, text="차감 실행 · 자동 저장", command=execute).grid(row=2, column=1, pady=10)
    if auto_start:
        root.after_idle(execute)
    root.mainloop()


import importlib.util
import subprocess
import sys
from tkinter import messagebox


def main(auto_start=False):
    if any(importlib.util.find_spec(name) is None for name in ("openpyxl", "xlrd", "xlwt")):
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install", "openpyxl>=3.1,<4", "xlrd>=2,<3", "xlwt==1.3.0"],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if result.returncode:
            raise RuntimeError("Excel 읽기 구성 요소 설치에 실패했습니다.\n\n" + result.stdout[-1500:])

    global Workbook, load_workbook
    from openpyxl import Workbook, load_workbook

    gui(auto_start=auto_start)


def launch(auto_start=False):
    try:
        main(auto_start=auto_start)
    except Exception as error:
        messagebox.showerror("S7 실행 오류", str(error))


if __name__ == "__main__":
    launch(auto_start=False)
