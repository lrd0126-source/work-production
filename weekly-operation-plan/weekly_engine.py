# -*- coding: utf-8 -*-
"""
주간운영계획 자동작성 - 계산/파일 처리 엔진 (화면은 주간운영계획.py)

매주 규칙
  [운영계획]  ERP계획(원본)에 ERP 일일생산계획 파일을 그대로 넣고
              O열 = SL점유율, P열 = 대상 주 수~화(7일) 합계, R열 = P×O
              마스터시트(주간) D5 = 근무일이 더 많은 달 'N월 생산목표'
  [이슈 파일] '1월' 시트: 왼쪽(A~J)에 있던 지난 계획 → 오른쪽(L~V)으로 옮기고
              왼쪽에 이번 주 마스터시트(주간) 내용. 공휴일·회사 휴무일 요일은 빨간색
  [소진율]    시트 하나 덮어쓰기: G→C, 입고 리스트(등록인 3명) → E, ERP 재고 → G
  [발주비율]  ERP 품번 중 '전체 발주비율'에 없는 것 → 영업사원 마감시트(문서\\네이트온 받은 파일,
              직전 영업일 날짜)의 '발주비율' 시트에서 찾아 SL 점유율로 맨 아래에 추가 (연두색)
"""
import os
import re
import csv
import io
import json
import shutil
import datetime as dt
from collections import defaultdict
from html.parser import HTMLParser

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import PatternFill, Font, Alignment
from copy import copy

VERSION = "2.1.5"

DAY_NAMES = ["월", "화", "수", "목", "금", "토", "일"]
HR_CHOICES = ["", "0HR", "2HR", "3HR", "4HR"]
LINES = ["조립2반", "검사반"]

MASTER_WEEK = "마스터시트(주간)"
ERP_SHEET = "ERP계획(원본)"
REQ_SHEET = "전체소요량"
RATIO_SHEET = "전체 발주비율"

YELLOW = PatternFill("solid", fgColor="FFFF99")
GRAY_FONT = Font(color="808080", italic=True)


class EngineError(Exception):
    """사용자에게 그대로 보여줄 오류"""


# ──────────────────────────────────────────────────────────────
# 공통 도우미
# ──────────────────────────────────────────────────────────────
def norm(v):
    if v is None:
        return ""
    return re.sub(r"\s+", "", str(v)).upper()


def pn_key(v):
    """품번 비교용 (엑셀 VLOOKUP/SUMIF처럼 대소문자 무시)"""
    if v is None:
        return ""
    return str(v).strip().upper()


def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def hr_norm(v):
    """'0hr', '2Hr ', '2' → '0HR', '2HR' / 빈칸·X → ''"""
    s = norm(v)
    if s in ("", "X", "-", "NONE"):
        return ""
    m = re.match(r"^(\d+)(HR|H)?$", s)
    if m:
        return m.group(1) + "HR"
    return s


def monday_of(d):
    return d - dt.timedelta(days=d.weekday())


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        try:
            return dt.date.fromisoformat(v[:10])
        except ValueError:
            return None
    return None


def week_label(monday):
    """그 주 목요일이 속한 달 기준 'N월 M주차' (예: 11/30~12/6 → 12월 1주차)"""
    thu = monday + dt.timedelta(days=3)
    n = (thu.day - 1) // 7 + 1
    return thu.year, thu.month, n


def iso_week(monday):
    """그 주의 주 번호 (W51 같은 번호, 월~일 한 주 기준)"""
    return (monday + dt.timedelta(days=3)).isocalendar()[1]


def excel_serial_to_date(v):
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))


def safe_save(wb, path):
    try:
        wb.save(path)
    except PermissionError:
        raise EngineError(
            f"'{os.path.basename(path)}' 파일이 엑셀에서 열려 있어서 저장을 못 했어요.\n"
            "엑셀에서 그 파일을 닫고 다시 눌러주세요.")


def backup_file(path, backup_dir):
    os.makedirs(backup_dir, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(path))
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(backup_dir, f"{base}_{stamp}{ext}")
    shutil.copy2(path, dst)
    return dst


RESULT_DIR_NAME = "작성결과"      # 작성한 파일이 들어가는 폴더
PREV_DIR_NAME = "이전버전"        # 작성결과 안에서, 덮어쓰기 전 파일을 한 부씩 남겨두는 폴더


def clean_name(path):
    """파일 이름 끝에 붙은 _20261214_105530 같은 날짜·시간 꼬리표를 떼어낸 이름"""
    base, ext = os.path.splitext(os.path.basename(path))
    base = re.sub(r"(_\d{8}_\d{6})+$", "", base)
    return (base or os.path.splitext(os.path.basename(path))[0]) + ext


def result_dir_for(path):
    """작성결과 폴더 위치: 운영계획 파일이 있는 폴더 안의 '작성결과' (이미 그 폴더 안이면 그대로,
    예전 '백업' 폴더 안이면 그 윗 폴더)"""
    d = os.path.dirname(os.path.abspath(path))
    name = os.path.basename(d)
    if name == RESULT_DIR_NAME:
        return d
    if name in ("백업", PREV_DIR_NAME):
        d = os.path.dirname(d)
    return os.path.join(d, RESULT_DIR_NAME)


def keep_previous(dst, prev_dir):
    """작성결과에 같은 이름 파일이 이미 있으면, 덮어쓰기 전에 '이전버전'에 한 부 남기기"""
    if dst and os.path.exists(dst):
        return backup_file(dst, prev_dir)
    return None


# ──────────────────────────────────────────────────────────────
# 1. ERP 다운로드 파일 읽기 (xlsx / xls / html로 된 xls / csv)
# ──────────────────────────────────────────────────────────────
class _HtmlTables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables = []
        self._stack = []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self._stack.append({"rows": [], "row": None, "cell": None})
        elif not self._stack:
            return
        elif tag == "tr":
            self._stack[-1]["row"] = []
        elif tag in ("td", "th"):
            t = self._stack[-1]
            if t["row"] is None:
                t["row"] = []
            t["cell"] = {"text": "",
                         "colspan": int(a.get("colspan", "1") or 1),
                         "rowspan": int(a.get("rowspan", "1") or 1)}
        elif tag == "br" and self._stack[-1]["cell"] is not None:
            self._stack[-1]["cell"]["text"] += " "

    def handle_endtag(self, tag):
        if not self._stack:
            return
        t = self._stack[-1]
        if tag in ("td", "th") and t["cell"] is not None:
            t["row"].append(t["cell"])
            t["cell"] = None
        elif tag == "tr" and t["row"] is not None:
            t["rows"].append(t["row"])
            t["row"] = None
        elif tag == "table":
            self.tables.append(self._grid(self._stack.pop()["rows"]))

    def handle_data(self, data):
        if self._stack and self._stack[-1]["cell"] is not None:
            self._stack[-1]["cell"]["text"] += data

    @staticmethod
    def _grid(rows):
        grid, pending = [], {}
        for r, cells in enumerate(rows):
            line, c = [], 0
            it = iter(cells)
            cell = next(it, None)
            while cell is not None or (r, c) in pending:
                if (r, c) in pending:
                    line.append(pending.pop((r, c)))
                    c += 1
                    continue
                txt = cell["text"].strip()
                for k in range(cell["colspan"]):
                    v = txt if k == 0 else None
                    line.append(v)
                    for rr in range(1, cell["rowspan"]):
                        pending[(r + rr, c)] = None
                    c += 1
                cell = next(it, None)
            grid.append(line)
        return grid


def _has_pn_header(rows):
    for row in rows[:15]:
        for v in row:
            if norm(v) in PN_HEADERS:
                return True
    return False


def read_table(path):
    """파일 형식에 상관없이 2차원 리스트로 읽기"""
    with open(path, "rb") as f:
        raw = f.read()
    head = raw[:8]
    if head.startswith(b"PK"):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        if MASTER_WEEK in wb.sheetnames or "해외 입고수량" in str(wb.sheetnames):
            wb.close()
            raise EngineError("운영계획(또는 보고용) 엑셀 파일이에요. ERP에서 받은 파일을 골라주세요.")
        try:
            cand = []
            for ws in wb.worksheets:
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                cand.append(rows)
                if _has_pn_header(rows):
                    return rows
            return cand[0] if cand else []
        finally:
            wb.close()
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        try:
            import xlrd
        except ImportError:
            raise EngineError("xls 파일을 읽으려면 xlrd가 필요해요. '설치.bat'를 한 번 실행해 주세요.")
        book = xlrd.open_workbook(file_contents=raw)
        first = None
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                line = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            line.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                        except Exception:
                            line.append(cell.value)
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        line.append(None)
                    else:
                        line.append(cell.value)
                rows.append(line)
            if first is None:
                first = rows
            if _has_pn_header(rows):
                return rows
        return first or []
    # 텍스트 (html로 된 xls 또는 csv)
    text = None
    for enc in ("utf-8-sig", "cp949", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise EngineError("ERP 파일을 읽을 수 없어요 (알 수 없는 형식).")
    if "urn:schemas-microsoft-com:office:spreadsheet" in text[:3000]:
        return _read_xml2003(text)
    if "<table" in text.lower():
        p = _HtmlTables()
        p.feed(text)
        for g in p.tables:
            if _has_pn_header(g):
                return g
        return p.tables[0] if p.tables else []
    dialect = "excel-tab" if text.count("\t") > text.count(",") else "excel"
    return [row for row in csv.reader(io.StringIO(text), dialect=dialect)]


def _read_xml2003(text):
    import xml.etree.ElementTree as ET
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    body = re.sub(r"^\s*(<\?[^>]*\?>\s*)+", "", text)
    root = ET.fromstring(body)
    best = None
    for wsx in root.iter("{urn:schemas-microsoft-com:office:spreadsheet}Worksheet"):
        rows = []
        for rx in wsx.iter("{urn:schemas-microsoft-com:office:spreadsheet}Row"):
            line, c = [], 0
            for cx in rx.findall("ss:Cell", ns):
                idx = cx.get("{urn:schemas-microsoft-com:office:spreadsheet}Index")
                if idx:
                    while c < int(idx) - 1:
                        line.append(None)
                        c += 1
                d = cx.find("ss:Data", ns)
                v = None
                if d is not None:
                    v = "".join(d.itertext())
                    t = d.get("{urn:schemas-microsoft-com:office:spreadsheet}Type")
                    if t == "Number":
                        try:
                            v = float(v)
                        except ValueError:
                            pass
                    elif t == "DateTime":
                        try:
                            v = dt.datetime.fromisoformat(v[:19])
                        except ValueError:
                            pass
                line.append(v)
                c += 1
                span = int(cx.get("{urn:schemas-microsoft-com:office:spreadsheet}MergeAcross", "0") or 0)
                for _ in range(span):
                    line.append(None)
                    c += 1
            rows.append(line)
        if best is None:
            best = rows
        if _has_pn_header(rows):
            return rows
    return best or []


# ──────────────────────────────────────────────────────────────
# 2. ERP 데이터 해석
# ──────────────────────────────────────────────────────────────
PN_HEADERS = {"P/NO", "PNO", "P/N", "PN", "품번", "PARTNO", "PART NO"}
TOTAL_ROW_KEYS = {"GRANDTOTAL", "TOTAL", "합계", "총계", "소계"}

# 기존 'ERP계획(원본)' 시트의 열 배치 (열, 윗줄 머리글, 아랫줄 머리글)
CANON = [
    ("C", "서초", "발주잔량"), ("D", "한화", "발주잔량"), ("E", "필리핀", "발주잔량"),
    ("F", "베트남", "발주잔량"), ("G", "협력사", "발주잔량"),
    ("H", "1공장", "재고"), ("I", "1공장", "재공품"),
    ("J", "2공장", "재고"), ("K", "2공장", "재공품"),
    ("L", "3공장", "재고"),
    ("M", "서초", "선적"), ("N", "한화", "선적"),
    ("Q", "총재고", None), ("S", "과부족", None),
]
CANON_OFFSET = {"C": 1, "D": 2, "E": 3, "F": 4, "G": 5, "H": 6, "I": 7, "J": 8,
                "K": 9, "L": 10, "M": 11, "N": 12, "Q": 15, "S": 17}


def parse_date_header(v, ref_year):
    """머리글 칸 → date (아니면 None)"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 40000 < v < 60000:
            return excel_serial_to_date(v)
        return None
    if isinstance(v, str):
        s = v.strip()
        m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
        if m:
            try:
                return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
        m = re.match(r"^(\d{1,2})\s*[/.\-월]\s*(\d{1,2})\s*일?", s)
        if m:
            try:
                return dt.date(ref_year, int(m.group(1)), int(m.group(2)))
            except ValueError:
                return None
        if re.match(r"^\d{5}(\.0)?$", s):
            return parse_date_header(float(s), ref_year)
    return None


class ErpData:
    def __init__(self):
        self.rows = []          # dict(line, pn, vals{C..N,Q,S}, daily{date:qty}, lg, note, is_total)
        self.dates = []         # 일일계획 날짜 (순서대로)
        self.warnings = []
        self.source = ""

    @property
    def first_date(self):
        return self.dates[0] if self.dates else None

    def part_rows(self):
        return [r for r in self.rows if not r["is_total"]]

    def total_stock(self):
        """품번별 총재고 합"""
        out = defaultdict(float)
        for r in self.part_rows():
            out[pn_key(r["pn"])] += num(r["vals"].get("Q"))
        return out


def parse_erp(rows, today=None):
    today = today or dt.date.today()
    erp = ErpData()
    # 머리글 찾기
    hdr_r = pn_c = None
    for i, row in enumerate(rows[:15]):
        for j, v in enumerate(row):
            if norm(v) in PN_HEADERS:
                hdr_r, pn_c = i, j
                break
        if hdr_r is not None:
            break
    if hdr_r is None:
        raise EngineError("ERP 파일에서 'P/NO' 머리글을 못 찾았어요. ERP '일일생산계획' 다운로드 파일이 맞는지 확인해 주세요.")

    width = max(len(r) for r in rows) if rows else 0
    top = list(rows[hdr_r]) + [None] * (width - len(rows[hdr_r]))
    sub = [None] * width
    if hdr_r + 1 < len(rows):
        nxt = list(rows[hdr_r + 1]) + [None] * (width - len(rows[hdr_r + 1]))
        if nxt[pn_c] in (None, ""):        # 두 줄 머리글(발주잔량/재고, 날짜)일 때만
            sub = nxt
    # 병합된 윗줄 머리글은 오른쪽으로 채우기 (날짜 영역 제외)
    top_ff, last = [], None
    for v in top:
        if v not in (None, ""):
            last = v
        top_ff.append(v if v not in (None, "") else last)

    # 날짜 열: 같은 칸이나 아랫줄에서 날짜로 읽히는 연속 구간
    ref_year = today.year
    date_cols = {}
    for j in range(width):
        if j <= pn_c:
            continue
        for v in (sub[j], top[j]):
            d = parse_date_header(v, ref_year)
            if d:
                date_cols[j] = d
                break
    if not date_cols:
        raise EngineError("ERP 파일에서 날짜(일일계획) 열을 못 찾았어요.")
    # 가장 긴 연속 구간만 사용
    cols = sorted(date_cols)
    runs, cur = [], [cols[0]]
    for c in cols[1:]:
        if c == cur[-1] + 1:
            cur.append(c)
        else:
            runs.append(cur)
            cur = [c]
    runs.append(cur)
    run = max(runs, key=len)
    # 연도 보정: 날짜는 계속 증가해야 함 (12/31 다음 1/1 → 다음 해)
    dates = []
    for j in run:
        d = date_cols[j]
        if dates:
            while d <= dates[-1]:
                try:
                    d = d.replace(year=d.year + 1)
                except ValueError:
                    d = d + dt.timedelta(days=365)
        else:
            # 연도 없는 날짜가 오늘보다 6개월 넘게 뒤면 작년 것
            if (d - today).days > 183:
                d = d.replace(year=d.year - 1)
            elif (today - d).days > 183:
                d = d.replace(year=d.year + 1)
        dates.append(d)
    erp.dates = dates
    date_idx = dict(zip(run, dates))

    # 열 매핑
    colmap = {}
    for letter, t, s in CANON:
        found = None
        for j in range(width):
            if j in date_idx or j == pn_c:
                continue
            tt, ss = norm(top_ff[j]), norm(sub[j])
            if s is None:
                if t in norm(top[j]) or t in ss:
                    found = j
                    break
            elif t in tt and (s in ss or s in norm(top[j])):
                found = j
                break
        if found is None:
            found = pn_c + CANON_OFFSET[letter]
            if found >= width or found in date_idx:
                found = None
            erp.warnings.append(f"ERP 머리글 '{t}{('/' + s) if s else ''}'을 못 찾아서 기존 위치로 읽었어요.")
        colmap[letter] = found
    line_c = None
    for j in range(pn_c):
        if norm(top[j]) in ("LINE", "라인"):
            line_c = j
    if line_c is None and pn_c > 0:
        line_c = pn_c - 1
    after = [j for j in range(run[-1] + 1, width)]
    lg_c = next((j for j in after if norm(top[j]) == "LG" or norm(sub[j]) == "LG"), None)
    note_c = next((j for j in range(width) if norm(top[j]) == "비고" or norm(sub[j]) == "비고"), None)

    for row in rows[hdr_r + 1:]:
        row = list(row) + [None] * (width - len(row))
        pn = row[pn_c]
        if pn in (None, "") or norm(pn) in PN_HEADERS:
            continue
        pn_s = str(pn).strip()
        rec = {
            "line": row[line_c] if line_c is not None else None,
            "pn": pn_s,
            "vals": {k: (row[j] if j is not None else None) for k, j in colmap.items()},
            "daily": {date_idx[j]: row[j] for j in run},
            "lg": row[lg_c] if lg_c is not None else None,
            "note": row[note_c] if note_c is not None else None,
            "is_total": norm(pn_s) in TOTAL_ROW_KEYS,
            "cells": row,
        }
        erp.rows.append(rec)
    if not erp.part_rows():
        raise EngineError("ERP 파일에 품번 데이터가 없어요.")
    erp.width, erp.pn_col, erp.hdr_r = width, pn_c, hdr_r
    erp.date_by_col = date_idx
    erp.lg_col, erp.note_col = lg_c, note_c
    return erp


def load_erp(path, today=None):
    erp = parse_erp(read_table(path), today=today)
    erp.source = path
    return erp


# ──────────────────────────────────────────────────────────────
# 3. 작은 수식 계산기 (마스터 파일의 합계 수식을 그대로 따라가기 위함)
# ──────────────────────────────────────────────────────────────
_TOK = re.compile(r"""
    (?P<num>\d+(\.\d+)?%?)
  | (?P<ref>(('[^']+'|[^\s!(),+\-*/=:'"&<>]+)!)?\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?)
  | (?P<func>[A-Z]+(?=\())
  | (?P<str>"[^"]*")
  | (?P<op>[+\-*/(),])
  | (?P<ws>\s+)
""", re.X)


class FormulaEval:
    """SUM / SUMIF / 셀참조 / 사칙연산만 지원"""

    def __init__(self, wb_formula, wb_value, overrides):
        self.wf = wb_formula
        self.wv = wb_value
        self.ov = overrides          # {(sheet, col, row): value}
        self.depth = 0

    def cell(self, sheet, col, row):
        key = (sheet, col, row)
        if key in self.ov:
            return self.ov[key]
        ws = self.wf[sheet]
        v = ws[f"{col}{row}"].value
        if isinstance(v, str) and v.startswith("="):
            self.depth += 1
            if self.depth > 50:
                raise EngineError(f"수식이 너무 깊어요: {sheet}!{col}{row}")
            try:
                return self.eval(v[1:], sheet)
            finally:
                self.depth -= 1
        return v

    @staticmethod
    def _split_ref(ref, cur_sheet):
        sheet = cur_sheet
        if "!" in ref:
            sheet, ref = ref.rsplit("!", 1)
            sheet = sheet.strip("'")
        ref = ref.replace("$", "")
        if ":" in ref:
            a, b = ref.split(":")
        else:
            a = b = ref
        ma = re.match(r"([A-Z]+)(\d+)", a)
        mb = re.match(r"([A-Z]+)(\d+)", b)
        return sheet, ma.group(1), int(ma.group(2)), mb.group(1), int(mb.group(2))

    def _range_cells(self, ref, cur_sheet):
        sheet, c1, r1, c2, r2 = self._split_ref(ref, cur_sheet)
        i1, i2 = column_index_from_string(c1), column_index_from_string(c2)
        out = []
        for r in range(r1, r2 + 1):
            for ci in range(i1, i2 + 1):
                out.append(self.cell(sheet, get_column_letter(ci), r))
        return out

    def eval(self, expr, sheet):
        toks = []
        pos = 0
        while pos < len(expr):
            m = _TOK.match(expr, pos)
            if not m:
                raise EngineError(f"지원하지 않는 수식이에요: ={expr}")
            pos = m.end()
            if m.lastgroup == "ws":
                continue
            toks.append((m.lastgroup, m.group(m.lastgroup)))
        saved = (getattr(self, "_t", None), getattr(self, "_i", 0), getattr(self, "_sheet", None))
        self._t, self._i, self._sheet = toks, 0, sheet
        try:
            return self._expr()
        finally:
            self._t, self._i, self._sheet = saved

    def _peek(self):
        return self._t[self._i] if self._i < len(self._t) else (None, None)

    def _take(self):
        t = self._peek()
        self._i += 1
        return t

    def _expr(self):
        v = num(self._term())
        while self._peek()[1] in ("+", "-"):
            op = self._take()[1]
            r = num(self._term())
            v = v + r if op == "+" else v - r
        return v

    def _term(self):
        v = self._factor()
        while self._peek()[1] in ("*", "/"):
            op = self._take()[1]
            r = num(self._factor())
            v = num(v) * r if op == "*" else (num(v) / r if r else 0.0)
        return v

    def _args(self):
        args = []
        self._take()  # (
        while True:
            kind, val = self._peek()
            if kind == "ref":
                self._take()
                args.append(("ref", val))
            elif kind == "str":
                self._take()
                args.append(("str", val.strip('"')))
            else:
                args.append(("val", self._expr()))
            k = self._take()[1]
            if k == ")":
                return args
            if k != ",":
                raise EngineError("수식 해석 실패")

    def _factor(self):
        kind, val = self._take()
        if kind == "num":
            return float(val.rstrip("%")) / (100 if val.endswith("%") else 1)
        if val == "-":
            return -num(self._factor())
        if val == "(":
            v = self._expr()
            self._take()
            return v
        if kind == "str":
            return val.strip('"')
        if kind == "ref":
            if ":" in val:
                return sum(num(x) for x in self._range_cells(val, self._sheet))
            sheet, c, r, _, _ = self._split_ref(val, self._sheet)
            return self.cell(sheet, c, r)
        if kind == "func":
            fname = val
            saved = (self._t, self._i, self._sheet)
            args = self._args()
            after = self._i
            self._t, self._i, self._sheet = saved[0], after, saved[2]
            if fname == "SUM":
                tot = 0.0
                for k, a in args:
                    if k == "ref":
                        if ":" in a:
                            tot += sum(num(x) for x in self._range_cells(a, self._sheet))
                        else:
                            s, c, r, _, _ = self._split_ref(a, self._sheet)
                            tot += num(self.cell(s, c, r))
                    else:
                        tot += num(a)
                return tot
            if fname == "SUMIF":
                rng = self._range_cells(args[0][1], self._sheet)
                k, cv = args[1]
                if k == "ref":
                    s, c, r, _, _ = self._split_ref(cv, self._sheet)
                    crit = self.cell(s, c, r)
                else:
                    crit = cv
                srng = self._range_cells(args[2][1], self._sheet) if len(args) > 2 else rng
                tot = 0.0
                for a, b in zip(rng, srng):
                    if isinstance(crit, str):
                        if isinstance(a, str) and a.strip().upper() == crit.strip().upper():
                            tot += num(b)
                    elif a is not None and num(a) == num(crit):
                        tot += num(b)
                return tot
            raise EngineError(f"지원하지 않는 함수예요: {fname}")
        raise EngineError("수식 해석 실패")


# ──────────────────────────────────────────────────────────────
# 4. 공휴일 / 회사 휴무일
# ──────────────────────────────────────────────────────────────
# 우주항공청 월력요항 기준 (대체공휴일·선거일 포함). 2028년부터는 화면의 [휴무일]에 넣어주세요.
PUBLIC_HOLIDAYS = {
    # 2026
    "2026-01-01": "신정", "2026-02-16": "설날", "2026-02-17": "설날", "2026-02-18": "설날",
    "2026-03-01": "삼일절", "2026-03-02": "대체공휴일", "2026-05-01": "노동절", "2026-05-05": "어린이날",
    "2026-05-24": "부처님오신날", "2026-05-25": "대체공휴일", "2026-06-03": "지방선거", "2026-06-06": "현충일",
    "2026-07-17": "제헌절", "2026-08-15": "광복절", "2026-08-17": "대체공휴일",
    "2026-09-24": "추석", "2026-09-25": "추석", "2026-09-26": "추석",
    "2026-10-03": "개천절", "2026-10-05": "대체공휴일", "2026-10-09": "한글날", "2026-12-25": "성탄절",
    # 2027
    "2027-01-01": "신정", "2027-02-06": "설날", "2027-02-07": "설날", "2027-02-08": "설날", "2027-02-09": "대체공휴일",
    "2027-03-01": "삼일절", "2027-05-01": "노동절", "2027-05-03": "대체공휴일", "2027-05-05": "어린이날",
    "2027-05-13": "부처님오신날", "2027-06-06": "현충일", "2027-07-17": "제헌절", "2027-07-19": "대체공휴일",
    "2027-08-15": "광복절", "2027-08-16": "대체공휴일",
    "2027-09-14": "추석", "2027-09-15": "추석", "2027-09-16": "추석",
    "2027-10-03": "개천절", "2027-10-04": "대체공휴일", "2027-10-09": "한글날", "2027-10-11": "대체공휴일",
    "2027-12-25": "성탄절", "2027-12-27": "대체공휴일",
}
HOLIDAY_YEARS = {2026, 2027}


def parse_day(s, ref=None):
    """'2026-12-31', '2026.12.31', '12/31', '12월31일' → date"""
    ref = ref or dt.date.today()
    s = str(s or "").strip()
    m = re.match(r"^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})\s*[-./월]\s*(\d{1,2})", s)
    if m:
        try:
            d = dt.date(ref.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
        if (ref - d).days > 183:
            d = d.replace(year=d.year + 1)
        return d
    return None


def parse_company_holidays(text):
    """줄마다 '날짜 [메모]' → {date: 메모}"""
    out, bad = {}, []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = line.split(None, 1)
        d = parse_day(parts[0])
        if d is None:
            bad.append(line)
            continue
        out[d] = parts[1].strip() if len(parts) > 1 else "회사 휴무"
    return out, bad


class Holidays:
    def __init__(self, company=None):
        self.company = dict(company or {})

    def name(self, d):
        if d is None:
            return None
        if d in self.company:
            return self.company[d]
        return PUBLIC_HOLIDAYS.get(d.isoformat())

    def is_holiday(self, d):
        return self.name(d) is not None

    def red(self, d):
        """요일 칸을 빨간색으로 칠할 날 (토·일·공휴일·회사 휴무일)"""
        return d is not None and (d.weekday() >= 5 or self.is_holiday(d))


def month_for_week(monday, plan=None, holidays=None):
    """근무일이 더 많은 달 (근무일 = 잔업 계획을 넣은 날, 같으면 앞달)"""
    days = [monday + dt.timedelta(days=i) for i in range(7)]
    work = []
    if plan:
        work = [d for i, d in enumerate(days) if any(hr_norm((plan.get(l) or [""] * 7)[i]) for l in LINES)]
    if not work:
        work = [d for d in days[:5] if not (holidays and holidays.is_holiday(d))] or days[:5]
    cnt = {}
    for d in work:
        cnt[(d.year, d.month)] = cnt.get((d.year, d.month), 0) + 1
    best = max(cnt.values())
    return min(k for k, v in cnt.items() if v == best)


def hours_of(hrs, hour_table):
    return sum(num(hour_table.get(h, 0)) for h in hrs if h)


def xl_value(v):
    """ERP에서 글자로 온 숫자('345,000')를 엑셀 숫자로"""
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return None
        if re.match(r"^-?[\d,]+(\.\d+)?$", s) and re.search(r"\d", s):
            f = float(s.replace(",", ""))
            return int(f) if f.is_integer() else f
        return s
    return v


# ──────────────────────────────────────────────────────────────
# 5. 마스터 파일 (주간_월간_운영계획.xlsx)
# ──────────────────────────────────────────────────────────────
# ERP 원본에서 계획량(R열) = 대상 주 수~화(7일) 합계(P열) × SL점유율(O열)
COL_O = 14              # SL점유율 (0부터 센 열 번호, O열)
COL_P = 15              # 주간 합계 (P열)
COL_Q = 16              # 총재고 (Q열)
COL_R = 17              # 계획량 (R열)
SUM_COLS = range(24, 31)  # 기본값 Y ~ AE (날짜 헤더 없을 때만 폴백)


def plan_sum_cols(erp, monday=None):
    """ERP 일일생산계획에서 대상 주 수요일(월+2)~다음 주 화요일(월+8) 7일 열 인덱스 반환"""
    if erp is not None and getattr(erp, 'date_by_col', None):
        mon = monday or target_monday(erp)
        if mon is not None:
            start = mon + dt.timedelta(days=2)
            end = mon + dt.timedelta(days=8)
            cols = sorted(c for c, d in erp.date_by_col.items() if start <= d <= end)
            if cols:
                return cols
    return list(SUM_COLS)


class Master:
    def __init__(self, path, share_cache=None):
        self.share_cache = dict(share_cache or {})
        self._closing = None
        if not os.path.exists(path):
            raise EngineError(f"운영계획 파일이 없어요: {path}")
        self.path = path
        try:
            self.wf = openpyxl.load_workbook(path)
            self.wv = openpyxl.load_workbook(path, data_only=True)
        except PermissionError:
            raise EngineError("운영계획 파일이 엑셀에서 열려 있어요. 닫고 다시 해주세요.")
        for s in (MASTER_WEEK, ERP_SHEET, REQ_SHEET, RATIO_SHEET):
            if s not in self.wf.sheetnames:
                raise EngineError(f"운영계획 파일에 '{s}' 시트가 없어요.")
        self._read_ratio()
        self._read_req()
        self._read_tables()

    # 전체 발주비율: 품번 → (원래 품번, 유형, 단가, SL점유율)  (VLOOKUP처럼 첫 번째 것)
    def _read_ratio(self):
        ws, wf = self.wv[RATIO_SHEET], self.wf[RATIO_SHEET]
        self.ratio = {}
        self.share_missing = []
        for r in range(3, ws.max_row + 1):
            pn = ws.cell(r, 2).value
            if pn in (None, ""):
                continue
            k = pn_key(pn)
            if k in self.ratio:
                continue
            share = ws.cell(r, 5).value
            f = wf.cell(r, 5).value
            if isinstance(f, str) and f.startswith("="):
                # 다른 파일을 참조하는 칸: 엑셀이 저장해 둔 값이 없으면 지난번 값 사용
                if isinstance(share, (int, float)):
                    self.share_cache[k] = share
                elif k in self.share_cache:
                    share = self.share_cache[k]
                else:
                    share = None
                    self.share_missing.append(str(pn))
            self.ratio[k] = {"pn": str(pn).strip(), "type": ws.cell(r, 3).value,
                             "price": ws.cell(r, 4).value, "share": share}

    # ERP 품번 중 '전체 발주비율'에 없는 것을 마감시트 '발주비율' 시트 값으로 맨 아래에 추가
    def add_missing_ratio(self, erp, source):
        """같은 ERP·같은 마감시트로 다시 불러도 한 번만 추가하고 같은 결과를 돌려줌"""
        key = (id(erp), source.key if source is not None else None)
        if self._closing is not None and self._closing["key"] == key:
            return self._closing["report"]
        seen, missing = set(), []
        for rec in erp.part_rows():
            k = pn_key(rec["pn"])
            if k and k not in self.ratio and k not in seen:
                seen.add(k)
                missing.append(str(rec["pn"]).strip())
        rep = {"missing": missing, "added": [], "conflict": [], "blank": [], "none": [],
               "files": [], "notes": [], "no_source": False}
        if missing and (source is None or not source.folder):
            rep["no_source"] = True
        elif missing:
            source.load()
            rep["files"], rep["notes"] = list(source.files), list(source.notes)
            ws = self.wf[RATIO_SHEET]
            last = 2
            for r in range(ws.max_row, 2, -1):
                if ws.cell(r, 2).value not in (None, ""):
                    last = r
                    break
            style_row, row = max(last, 3), last
            for pn in missing:
                k = pn_key(pn)
                st, val, cands = source.lookup(k)
                if st != "ok":
                    rep[st].append({"pn": pn, "cands": cands})
                    continue
                row += 1
                for c in range(2, 6):
                    cell = ws.cell(row, c)
                    cell._style = copy(ws.cell(style_row, c)._style)
                    cell.fill = NEW_RATIO_FILL
                ws.cell(row, 2).value = pn
                ws.cell(row, 5).value = int(val) if val == int(val) else val
                self.ratio[k] = {"pn": pn, "type": None, "price": None, "share": val}
                rep["added"].append({"pn": pn, "ratio": val, "file": cands[0]["file"]})
        self._closing = {"key": key, "report": rep}
        return rep

    def _read_req(self):
        wf, wv = self.wf[REQ_SHEET], self.wv[REQ_SHEET]
        self.req_rows = []
        self.req_total_row = None
        for r in range(3, wf.max_row + 1):
            d = wv.cell(r, 4).value
            if d in (None, ""):
                d = wf.cell(r, 4).value
            if d in (None, ""):
                continue
            if norm(d) in TOTAL_ROW_KEYS:
                self.req_total_row = r
                break
            f_i = wf.cell(r, 9).value
            if isinstance(f_i, str) and f_i.startswith("="):
                mode = ("A",) if re.search(r"\*\s*\$?A\$?\d+", f_i) else ("plain",)
            elif f_i is None:
                mode = ("none",)
            else:
                mode = ("const", num(f_i))
            g_has = isinstance(wf.cell(r, 7).value, str)
            row = {"r": r, "pn": str(d).strip(), "A": num(wf.cell(r, 1).value),
                   "mode": mode, "has_gh": g_has}
            for col in "KLMNOP":
                row[col] = wf[f"{col}{r}"].value
            self.req_rows.append(row)
        self.req_last_row = self.req_rows[-1]["r"] if self.req_rows else 2
        self.req_pns = {pn_key(x["pn"]) for x in self.req_rows}
        self._fix_total_ranges()

    def _fix_total_ranges(self):
        """
        전체소요량 합계 수식(SUM/SUMIF)이 품번 마지막 행보다 위에서 끝나면 마지막 행까지 늘리기
        (품번을 아래에 계속 추가해도 생산목표에서 빠지지 않게)
        """
        self.range_fix = None
        if not self.req_total_row:
            return
        ws = self.wf[REQ_SHEET]
        last = self.req_last_row
        pat = re.compile(r"(\$?[A-Z]{1,3}\$?3:\$?[A-Z]{1,3}\$?)(\d+)(?!\d)")
        olds, n = set(), 0
        for r in range(self.req_total_row, ws.max_row + 1):
            for c in range(1, min(ws.max_column, 60) + 1):
                v = ws.cell(r, c).value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue

                def rep(m):
                    end = int(m.group(2))
                    if 3 < end < last:
                        olds.add(end)
                        return f"{m.group(1)}{last}"
                    return m.group(0)
                nv = pat.sub(rep, v)
                if nv != v:
                    ws.cell(r, c).value = nv
                    n += 1
        if n:
            self.range_fix = (sorted(olds), last, n)

    def _read_tables(self):
        ws = self.wf[MASTER_WEEK]
        self.capa = {}
        for line, row in (("조립2반", 6), ("검사반", 7)):
            self.capa[line] = {hr_norm(ws.cell(5, c).value): num(ws.cell(row, c).value) for c in range(15, 19)}
        self.hours = {hr_norm(ws.cell(5, c).value): num(ws.cell(6, c).value) for c in range(23, 27)}
        if not any(self.hours.values()):
            self.hours = {"0HR": 8, "2HR": 10, "3HR": 11, "4HR": 12}
        self.weekly_capa = {"조립2반": ws["K16"].value, "검사반": ws["K17"].value}

    def current_plan(self):
        """마스터에 지금 들어있는 주간 계획"""
        ws = self.wv[MASTER_WEEK]
        d0 = to_date(ws["D15"].value)
        if d0 is None:
            f = self.wf[MASTER_WEEK]["D15"].value
            m = re.match(r"^='?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)$", str(f or ""))
            if m and m.group(1) in self.wf.sheetnames:
                d0 = to_date(self.wf[m.group(1)][f"{m.group(2)}{m.group(3)}"].value)
            elif not isinstance(f, str):
                d0 = to_date(f)
        if d0 is None:
            return None
        plan = {}
        for line, row in (("조립2반", 16), ("검사반", 17)):
            plan[line] = [hr_norm(self.wf[MASTER_WEEK].cell(row, c).value) for c in range(4, 11)]
        return {"monday": monday_of(d0), "plan": plan,
                "capa": {"조립2반": ws["K16"].value, "검사반": ws["K17"].value}}

    # ── 계산 (엑셀 수식과 같은 결과) ──
    def compute(self, erp, monday=None):
        warn = []
        sum_cols = plan_sum_cols(erp, monday)
        sr, sq, sp = defaultdict(float), defaultdict(float), defaultdict(float)
        no_ratio = set()
        for rec in erp.part_rows():
            k = pn_key(rec["pn"])
            cells = rec["cells"]
            p = sum(num(cells[i]) for i in sum_cols if i < len(cells))
            is_stock_only = (norm(rec.get("line")) == "재고" and p == 0)
            info = self.ratio.get(k)
            o = num(info["share"]) if info else 0.0
            if info is None and not is_stock_only:
                no_ratio.add(rec["pn"])
            sr[k] += o * p
            sp[k] += p
            q_val = rec["vals"].get("Q") if "Q" in rec.get("vals", {}) else (cells[COL_Q] if COL_Q < len(cells) else 0.0)
            sq[k] += num(q_val)
        if self.share_missing:
            warn.append("'전체 발주비율' SL점유율을 못 읽은 품번(다른 파일 참조): " + ", ".join(self.share_missing[:10])
                        + " → 운영계획 파일을 엑셀로 한 번 열고 저장해 주세요.")
        if no_ratio:
            lst = sorted(no_ratio)
            warn.append(f"'전체 발주비율'에 없는 품번 {len(lst)}개 → ERP계획(원본) 계획량(R열)에 #N/A로 표시됨 "
                        f"(생산목표엔 0으로 계산): " + ", ".join(lst[:30]) + (" …" if len(lst) > 30 else ""))
            both = [p for p in lst if pn_key(p) in self.req_pns]
            if both:
                warn.append("위 품번 중 '전체소요량'에도 있는 품번 " + ", ".join(both)
                            + " → 발주비율에 추가하기 전까지 마스터시트 생산목표가 #N/A로 보일 수 있어요.")
        missing = sorted({r["pn"] for r in erp.part_rows()
                          if pn_key(r["pn"]) not in self.req_pns and sr.get(pn_key(r["pn"]), 0) > 0})
        if missing:
            warn.append(f"계획량은 있는데 '전체소요량'에 없는 품번 {len(missing)}개 (생산목표에 안 들어감): "
                        + ", ".join(missing[:15]) + (" …" if len(missing) > 15 else ""))

        ov = {}
        S = REQ_SHEET
        for row in self.req_rows:
            r, k = row["r"], pn_key(row["pn"])
            info = self.ratio.get(k) or {}
            s_r, s_q = sr.get(k, 0.0), sq.get(k, 0.0)
            K = num(row["K"])
            if row["has_gh"]:
                G = s_r
                H = max((s_r - s_q) if K > 0 else s_r, 0.0)
            else:
                G = H = 0.0
            mode = row["mode"]
            I = {"A": s_r * row["A"], "plain": s_r}.get(mode[0], mode[1] if mode[0] == "const" else 0.0)
            F = num(info.get("price"))
            vals = {"E": info.get("type"), "F": info.get("price"), "G": G, "H": H, "I": I,
                    "J": F * I, "Q": H * K}
            for src, dst in zip("LMNOP", "RSTUV"):
                vals[dst] = I * num(row[src])
            for src, dst in zip("QRSTUV", ["W", "X", "Y", "Z", "AA", "AB"]):
                vals[dst] = F * vals[src]
            for col, v in vals.items():
                ov[(S, col, r)] = v
        ev = FormulaEval(self.wf, self.wv, ov)
        sum_dates = [erp.date_by_col.get(i) for i in sum_cols]
        sum_dates = [d for d in sum_dates if d]
        res = {
            "target": {"조립2반": num(ev.cell(MASTER_WEEK, "D", 6)),
                       "검사반": num(ev.cell(MASTER_WEEK, "D", 7))},
            "period": (sum_dates[0], sum_dates[-1]) if sum_dates else None,
            "warnings": warn,
            "_ov": ov,
        }
        if self.range_fix:
            olds, last, n = self.range_fix
            res["info"] = (f"전체소요량 합계 수식 {n}개의 범위를 {', '.join(map(str, olds))}행 → {last}행으로 늘렸어요 "
                           f"(품번 {last - 2}개 전부 생산목표에 포함).")
        seen = defaultdict(list)
        for rr in self.req_rows:
            seen[pn_key(rr["pn"])].append(rr["r"])
        dups = {k: v for k, v in seen.items() if len(v) > 1}
        if dups:
            extra_q = sum(ov[(S, "Q", r)] for v in dups.values() for r in v[1:])
            extra_i = sum(ov[(S, "I", r)] for v in dups.values() for r in v[1:]
                          if str(ov[(S, "E", r)] or "").upper() in ("MAIN", "JOINT"))
            warn.append("전체소요량에 같은 품번이 두 번 있어서 두 번 더해지고 있어요: "
                        + ", ".join(f"{self.ratio.get(k, {}).get('pn', k)}({'·'.join(map(str, v))}행)" for k, v in dups.items())
                        + f" → 조립 {extra_q:,.0f} / 검사 {extra_i:,.0f} 중복. 엑셀에서 한 줄씩 지워주세요.")
        return res

    def plan_stats(self, plan):
        out = {}
        keymap = {("0HR", True): "평일(0hr)", ("2HR", True): "잔업(2Hr)", ("3HR", True): "잔업(3hr)",
                  ("0HR", False): "휴일(0hr)", ("2HR", False): "휴일(2Hr)", ("3HR", False): "휴일(3hr)"}
        for line in LINES:
            hrs = [hr_norm(h) for h in (plan.get(line) or [""] * 7)]
            capa_t = self.capa.get(line, {})
            daily_capa = [capa_t.get(h, 0.0) if h else 0.0 for h in hrs]
            daily_hours = [num(self.hours.get(h, 0)) if h else 0.0 for h in hrs]
            counts = {v: 0 for v in keymap.values()}
            for i, h in enumerate(hrs):
                key = keymap.get((h, i < 5))
                if key:
                    counts[key] += 1
            out[line] = {"daily_capa": daily_capa, "total_capa": sum(daily_capa),
                         "daily_hours": daily_hours, "hours": sum(daily_hours), "counts": counts}
        return out

    # ── 쓰기 ──
    def write(self, erp, monday, plan, weekly_capa, month):
        wb = self.wf
        ws = wb[ERP_SHEET]
        if erp.pn_col != 1:
            raise EngineError("ERP 파일의 P/NO가 B열이 아니에요. ERP에서 받은 파일 그대로인지 확인해 주세요.")
        # 기존 내용 지우기 (날짜 영역, O~P 머리글, 3행 이하 병합 셀 모두 해제)
        for rng in list(ws.merged_cells.ranges):
            touches_dates = (rng.min_row <= 2 and rng.max_col >= 20)
            touches_op = (rng.min_row <= 2 and rng.min_col <= COL_P + 1 and rng.max_col >= COL_O + 1)
            in_data = (rng.max_row >= 3)
            if touches_dates or touches_op or in_data:
                ws.unmerge_cells(str(rng))
        max_c = max(ws.max_column, erp.width)
        for r in range(1, ws.max_row + 1):
            for c in range(1, max_c + 1):
                if r <= 2 and c < 20:
                    continue
                cell = ws.cell(r, c)
                if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    cell.value = None
        hdr_src = ws.cell(2, 13)       # M2 (선적) 머리글 모양
        top_src = ws.cell(1, 13)
        # O, P열 머리글은 비워둠 (O=SL점유율 VLOOKUP, P=수~화 7일 SUM 수식용)
        for col in (COL_O + 1, COL_P + 1):
            for rr in (1, 2):
                cell = ws.cell(rr, col)
                if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    cell.value = None
        # 날짜 머리글
        dcols = sorted(erp.date_by_col)
        date_style = ws.cell(2, 20)
        for j in dcols:
            d = erp.date_by_col[j]
            c = ws.cell(2, j + 1)
            c.value = dt.datetime(d.year, d.month, d.day)
            if j + 1 != 20:
                c._style = copy(date_style._style)
            c.number_format = "m/d"
        last_dc = dcols[-1] + 1
        ws.cell(1, dcols[0] + 1).value = "일 일 생 산 계 획 서"
        lg_c = (erp.lg_col + 1) if erp.lg_col is not None else last_dc + 1
        ws.cell(2, lg_c).value = "LG"
        ws.cell(2, lg_c)._style = copy(date_style._style)
        ws.merge_cells(start_row=1, start_column=dcols[0] + 1, end_row=1, end_column=max(lg_c, last_dc))
        if erp.note_col is not None:
            nc = erp.note_col + 1
            ws.cell(1, nc).value = "비고"
            ws.cell(1, nc)._style = copy(top_src._style)
            ws.merge_cells(start_row=1, start_column=nc, end_row=2, end_column=nc)

        style_row = {c: copy(ws.cell(3, c)._style) for c in range(1, max_c + 1) if ws.cell(3, c).has_style}
        sum_cols = plan_sum_cols(erp, monday)
        sum_a, sum_b = get_column_letter(sum_cols[0] + 1), get_column_letter(sum_cols[-1] + 1)
        for i, rec in enumerate(erp.rows):
            r = 3 + i
            cells = rec["cells"]
            for j, v in enumerate(cells):
                cell = ws.cell(r, j + 1)
                if j in (0, 1) or j in (erp.lg_col, erp.note_col):
                    cell.value = (str(v).strip() or None) if v is not None else None
                else:
                    cell.value = xl_value(v)
                if not cell.has_style and (j + 1) in style_row:
                    cell._style = copy(style_row[j + 1])
            if not rec["is_total"]:
                p_sum = sum(num(cells[k]) for k in sum_cols if k < len(cells))
                ws.cell(r, COL_O + 1).value = f"=VLOOKUP(B{r},'{RATIO_SHEET}'!B:E,4,0)"
                ws.cell(r, COL_P + 1).value = f"=SUM({sum_a}{r}:{sum_b}{r})"
                if norm(rec.get("line")) == "재고" and p_sum == 0:
                    ws.cell(r, COL_R + 1).value = None
                else:
                    ws.cell(r, COL_R + 1).value = f"=P{r}*O{r}"

        # 마스터시트(주간)
        m = wb[MASTER_WEEK]
        m["D5"].value = f"{month[1]}월\n생산목표"
        for i in range(7):
            d = monday + dt.timedelta(days=i)
            c = m.cell(15, 4 + i)
            c.value = dt.datetime(d.year, d.month, d.day)
        for line, row in (("조립2반", 16), ("검사반", 17)):
            for i, h in enumerate(plan[line]):
                m.cell(row, 4 + i).value = h or None
            if weekly_capa.get(line) not in (None, ""):
                m.cell(row, 11).value = num(weekly_capa[line])
        stats = self.plan_stats(plan)
        keys = ["평일(0hr)", "잔업(2Hr)", "잔업(3hr)", "휴일(0hr)", "휴일(2Hr)", "휴일(3hr)"]
        for line, row in (("조립2반", 6), ("검사반", 7)):
            for j, key in enumerate(keys):
                m.cell(row, 5 + j).value = stats[line]["counts"][key]
        wb.calculation.fullCalcOnLoad = True

    def save(self, backup_dir, out_path=None):
        dst = out_path or self.path
        os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
        keep_previous(dst, backup_dir)
        safe_save(self.wf, dst)
        return dst


# ──────────────────────────────────────────────────────────────
# 6. 주간운영계획 이슈 파일 ('1월' 시트)
# ──────────────────────────────────────────────────────────────
def _find_report_sheet(wb, prefer="1월"):
    if prefer in wb.sheetnames:
        return wb[prefer]
    for ws in wb.worksheets:
        if norm(ws["A11"].value) == "요일" and norm(ws["L11"].value) == "요일":
            return ws
    raise EngineError("이슈 파일에서 '1월' 시트(요 일 / 날 짜 표)를 못 찾았어요.")


def _set_red(cell, red):
    f = copy(cell.font)
    f.color = "FFFF0000" if red else "FF000000"
    cell.font = f


def convert_xls_to_xlsx(path):
    """.xls → .xlsx (엑셀이 깔린 PC에서만)"""
    try:
        import win32com.client  # noqa
    except ImportError:
        raise EngineError("이슈 파일이 .xls예요. 엑셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 저장한 뒤 그 파일을 골라주세요.")
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(path))
        out = os.path.splitext(os.path.abspath(path))[0] + ".xlsx"
        wb.SaveAs(out, FileFormat=51)
        wb.Close(False)
    finally:
        xl.Quit()
    return out


NOTE_HEAD = "\n*특이사항\n\n"
# 오른쪽 특이사항은 매번 같은 문구를 사용한다.
DEFAULT_NOTE = (NOTE_HEAD + "1. 조립2반 - FX, SG물량 감소로 인하여 평일 잔업,특근 無\n\n"
                "2. 검사반 - FX, SG물량 감소로 인하여 평일 잔업,특근 無")


def resolve_path(p):
    """저장해 둔 경로의 파일이 없으면(폴더를 지웠거나 옮겼을 때) 같은 이름 파일을 근처에서 찾기"""
    if not p or os.path.exists(p):
        return p
    d = os.path.dirname(os.path.abspath(p))
    name = clean_name(p)
    cands = [os.path.join(result_dir_for(p), name), os.path.join(os.path.dirname(d), name),
             os.path.join(d, name)]
    for c in cands:
        if os.path.exists(c):
            return c
    return p


def update_report(path, this_week, holidays, backup_dir, sheet_name="1월", out_path=None):
    """
    1) 왼쪽(A~J)에 있던 지난 계획을 오른쪽(L~V)으로 옮김 (같은 주를 다시 만들 땐 안 옮김)
    2) 왼쪽에 이번 주 마스터시트(주간) 내용 넣기
    this_week: monday, month(y,m), plan, target, stats, weekly_capa, note
    """
    if path.lower().endswith(".xls"):
        raise EngineError("이슈 파일이 .xls예요. .xlsx로 바꾼 파일을 골라주세요.")
    if not os.path.exists(path):
        raise EngineError(f"이슈 파일이 없어요: {path}")
    try:
        wb = openpyxl.load_workbook(path)
        wv = openpyxl.load_workbook(path, data_only=True)
    except PermissionError:
        raise EngineError("이슈 파일이 엑셀에서 열려 있어요. 닫고 다시 해주세요.")
    ws = _find_report_sheet(wb, sheet_name)
    wsv = wv[ws.title]
    mon = this_week["monday"]
    old_dates = [to_date(wsv.cell(12, 2 + i).value) for i in range(7)]
    old_mon = monday_of(old_dates[0]) if old_dates[0] else None
    shifted = False
    if old_mon and old_mon > mon:
        raise EngineError(f"이슈 파일 왼쪽에 이미 더 뒤 주({old_mon:%m/%d}주)가 들어 있어요. "
                          f"{mon:%m/%d}주로 덮어쓰면 순서가 꼬여서 멈췄어요. 주차를 확인해 주세요.")
    if old_mon and old_mon != mon:
        # 오른쪽으로 옮기기
        ly, lmo, ln = week_label(old_mon)
        ws["N10"].value = f"{lmo}월"
        ws["O10"].value = f"{ln}주차 계획목표 / 실적현황"
        for i in range(7):
            ws.cell(12, 13 + i).value = wsv.cell(12, 2 + i).value
            _set_red(ws.cell(11, 13 + i), holidays.red(old_dates[i]))
        for r in (13, 14):
            ws.cell(r, 12).value = wsv.cell(r, 1).value
            for i in range(7):
                ws.cell(r, 13 + i).value = wsv.cell(r, 2 + i).value
            goal = wsv.cell(r, 10).value
            ws.cell(r, 20).value = goal
            ws.cell(r, 21).value = goal
            ws.cell(r, 22).value = f'=IFERROR(T{r}/U{r},"")'
            ws.cell(r, 22).number_format = "0%"
        shifted = True

    # 왼쪽: 이번 주
    ws["B6"].value = f"{this_week['month'][1]}월\n생산목표"
    keys = ["평일(0hr)", "잔업(2Hr)", "잔업(3hr)", "휴일(0hr)", "휴일(2Hr)", "휴일(3hr)"]
    for line, r, r2 in (("조립2반", 7, 13), ("검사반", 8, 14)):
        st = this_week["stats"][line]
        tgt = this_week["target"][line]
        ws.cell(r, 1).value = line
        ws.cell(r, 2).value = tgt
        for j, k in enumerate(keys):
            ws.cell(r, 3 + j).value = st["counts"][k]
        ws.cell(r, 9).value = st["total_capa"]
        ws.cell(r, 10).value = st["total_capa"] - tgt
        ws.cell(r2, 1).value = line
        for i, h in enumerate(this_week["plan"][line]):
            ws.cell(r2, 2 + i).value = h or None
        wc = this_week["weekly_capa"].get(line)
        ws.cell(r2, 9).value = num(wc) if wc not in (None, "") else st["total_capa"]
        ws.cell(r2, 10).value = st["hours"]
    for i in range(7):
        d = mon + dt.timedelta(days=i)
        ws.cell(12, 2 + i).value = dt.datetime(d.year, d.month, d.day)
        _set_red(ws.cell(11, 2 + i), holidays.red(d))
    # 지난주 표만 이동하고, 특이사항은 양쪽을 독립적으로 작성한다.
    note = (this_week.get("note") or "").strip()
    ws["A16"].value = NOTE_HEAD + (note or "1.")
    ws["L16"].value = DEFAULT_NOTE
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index(ws.title)
    for w in wb.worksheets:
        w.sheet_view.tabSelected = (w.title == ws.title)
    dst = out_path or path
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    bk = keep_previous(dst, backup_dir)
    safe_save(wb, dst)
    return {"sheet": ws.title, "shifted": shifted, "last_monday": old_mon if shifted else None,
            "backup": bk, "out": dst}


# ──────────────────────────────────────────────────────────────
# 7. 해외제품 소진율 (시트 하나를 매주 덮어쓰기)
# ──────────────────────────────────────────────────────────────
DEFAULT_REGISTRANTS = ["왕승준", "이동현", "최동진"]
NEW_FILL = PatternFill("solid", fgColor="C6EFCE")   # 새로 추가한 품번 (연두색)


def read_incoming(path):
    """Stk_In_List → [(날짜, 품번, 수량, 등록인)]"""
    rows = read_table(path)
    hdr_r = None
    for i, row in enumerate(rows[:10]):
        ns = [norm(v) for v in row]
        if "품목번호" in ns and "등록인" in ns:
            hdr_r = i
            break
    if hdr_r is None:
        raise EngineError("입고 리스트에서 '품목번호/등록인' 머리글을 못 찾았어요. Stk_In_List 파일이 맞는지 확인해 주세요.")
    ns = [norm(v) for v in rows[hdr_r]]
    ci = {k: ns.index(k) for k in ("일자", "품목번호", "재고량", "등록인") if k in ns}
    if len(ci) < 4:
        raise EngineError("입고 리스트에 '일자/품목번호/재고량/등록인' 열이 다 있어야 해요.")
    out = []
    for row in rows[hdr_r + 1:]:
        row = list(row) + [None] * (len(ns) - len(row))
        pn = row[ci["품목번호"]]
        if pn in (None, ""):
            continue
        d = _incoming_date(row[ci["일자"]])
        out.append((d, str(pn).strip(), num(row[ci["재고량"]]), str(row[ci["등록인"]] or "").strip()))
    return out


def _incoming_date(v):
    """'20261204', '2026-12-04', 엑셀 날짜, 날짜 숫자(46360) → date"""
    if isinstance(v, (dt.date, dt.datetime)):
        return to_date(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 40000 < v < 60000:
            return excel_serial_to_date(v)
        v = str(int(v))
    digits = re.sub(r"\D", "", str(v or ""))
    if len(digits) >= 8:
        try:
            return dt.date(int(digits[:4]), int(digits[4:6]), int(digits[6:8]))
        except ValueError:
            return None
    if len(digits) == 5:
        return excel_serial_to_date(int(digits))
    return None


def _is_soj_sheet(ws):
    return norm(ws["A3"].value) in PN_HEADERS


def _soj_date(v, ref):
    s = str(v or "")
    m = re.search(r"(\d{1,2})\s*월\s*(\d{1,2})\s*일", s)
    if not m:
        return None
    try:
        d = dt.date(ref.year, int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None
    if d > ref + dt.timedelta(days=31):
        d = d.replace(year=d.year - 1)
    return d


def _fmt_md(d):
    return f"{d.month}월{d.day:02d}일"


def soj_base_date(monday, holidays=None):
    """소진율 '기준 재고' 날짜 = 작성하는 주 월요일 직전 금요일.
    금요일이 공휴일/회사 휴무일이면 그 전날(주말·휴일은 건너뛰고 근무일까지)"""
    d = monday - dt.timedelta(days=3)
    for _ in range(14):
        red = holidays.red(d) if holidays is not None else d.weekday() >= 5
        if not red:
            break
        d -= dt.timedelta(days=1)
    return d


def update_soj(path, stock_erp, incoming_rows, ratio, exclusions, backup_dir,
               registrants=None, base_date=None, out_path=None):
    """
    시트 하나를 매주 덮어쓰기
      A1  W49 [11/27 ~ 12/04 ] → W50 [12/04 ~ 12/08 ]
      A2  전주 기준 재고 / E2 WXX 해외 입고수량/금액 / G2 이번 주 기준 재고
      C   ← 지난번 G
      E   ← 입고 리스트 (등록인 3명, 기간: 전주 기준일 다음날 ~ 이번 기준일)
      G   ← ERP 재고 파일 품번별 총재고 합 (없으면 0)
      전체 발주비율에 있는데 소진율에 없는 품번 중 '이번 기간 입고가 있는' 품번(제외 품번 빼고) → 맨 아래 추가 + 연두색
    """
    registrants = [r.strip() for r in (registrants or DEFAULT_REGISTRANTS) if r.strip()]
    if not os.path.exists(path):
        raise EngineError(f"소진율 파일이 없어요: {path}")
    try:
        wb = openpyxl.load_workbook(path)
        wbv = openpyxl.load_workbook(path, data_only=True)
    except PermissionError:
        raise EngineError("소진율 파일이 엑셀에서 열려 있어요. 닫고 다시 해주세요.")
    ws = None
    for w in wb.worksheets:
        if _is_soj_sheet(w):
            ws = w
    if ws is None:
        raise EngineError("소진율 파일에서 'P/NO' 표가 있는 시트를 못 찾았어요.")
    wv = wbv[ws.title]
    base = base_date or stock_erp.first_date
    cur_g = _soj_date(wv["G2"].value, base)
    cur_a = _soj_date(wv["A2"].value, base)
    if cur_g is None:
        raise EngineError(f"소진율 시트 G2('{wv['G2'].value}')에서 날짜를 못 읽었어요.")
    if base < cur_g and not (cur_a is not None and cur_a < base):
        raise EngineError(f"소진율 기준일({base:%m/%d})이 소진율 시트 기준일({cur_g:%m/%d})보다 예전이에요.")
    # 같은 주를 다시 돌리면(기준일이 같거나, 시트에 더 늦은 날짜가 잘못 들어가 있으면) C열은 그대로 두고 E, G만 새로
    roll = base > cur_g
    prev = cur_g if roll else (cur_a or cur_g - dt.timedelta(days=7))

    # 데이터 범위
    total_row, last = None, 3
    for r in range(4, ws.max_row + 1):
        a = wv.cell(r, 1).value
        if norm(a) in TOTAL_ROW_KEYS:
            total_row = r
            break
        if a not in (None, ""):
            last = r
    total_style = {c: copy(ws.cell(total_row, c)._style) for c in range(1, 11)} if total_row else {}
    old_end = max(total_row or 0, last)
    # 같은 주를 다시 돌릴 때: 지난번에 자동으로 붙인 연두색 새 품번(지난주 재고 0)은 일단 걷어내고
    # 아래 규칙(이번 기간 입고가 있는 품번만 추가)으로 다시 판단한다
    trimmed = []
    if not roll:
        while last >= 4 and _is_auto_new_row(ws, wv, last):
            trimmed.append(str(wv.cell(last, 1).value))
            last -= 1
    row_style = {c: copy(ws.cell(last, c)._style) for c in range(1, 11)}

    stock = stock_erp.total_stock()
    listed = {pn_key(wv.cell(r, 1).value) for r in range(4, last + 1) if wv.cell(r, 1).value not in (None, "")}
    # 입고수량
    regs = {norm(x) for x in registrants}
    inc = defaultdict(float)
    skipped_pn = defaultdict(float)
    n_lines = 0
    for d, pn, q, who in incoming_rows:
        if d is None or not (prev < d <= base) or norm(who) not in regs:
            continue
        k = pn_key(pn)
        if k not in ratio and k not in listed:
            skipped_pn[pn] += q
            continue
        inc[k] += q
        n_lines += 1

    soj_pns = set()
    for r in range(4, last + 1):
        pn = wv.cell(r, 1).value
        if pn in (None, ""):
            continue
        k = pn_key(pn)
        soj_pns.add(k)
        if roll:
            ws.cell(r, 3).value = num(wv.cell(r, 7).value)
        ws.cell(r, 5).value = inc.get(k) or 0          # 입고 없으면 0 → "-" 로 표시
        ws.cell(r, 7).value = stock.get(k, 0)
        _row_formulas(ws, r)
    # 새 품번
    excl = {pn_key(x) for x in exclusions}
    new = [info for k, info in ratio.items()
           if k not in soj_pns and k not in excl and inc.get(pn_key(info["pn"]), 0) > 0]
    total_merges = []
    if total_row:
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row <= total_row <= rng.max_row:
                total_merges.append((rng.min_col, rng.max_col))
                ws.unmerge_cells(str(rng))
        for c in range(1, 11):
            ws.cell(total_row, c).value = None
    r = last
    for info in new:
        r += 1
        k = pn_key(info["pn"])
        for c in range(1, 11):
            ws.cell(r, c)._style = copy(row_style[c])
            ws.cell(r, c).fill = copy(NEW_FILL)
        ws.cell(r, 1).value = info["pn"]
        ws.cell(r, 2).value = num(info["price"])
        ws.cell(r, 3).value = 0
        ws.cell(r, 5).value = inc.get(k) or 0
        ws.cell(r, 7).value = stock.get(k, 0)
        _row_formulas(ws, r)
    new_last = r
    placed = soj_pns | {pn_key(i["pn"]) for i in new}
    for k in list(inc):
        if k not in placed:
            skipped_pn[ratio[k]["pn"] if k in ratio else k] += inc.pop(k)
    tr = new_last + 1
    for c in range(1, 11):
        if c in total_style:
            ws.cell(tr, c)._style = copy(total_style[c])
    for c1, c2 in total_merges:
        if c2 > c1:
            ws.merge_cells(start_row=tr, start_column=c1, end_row=tr, end_column=c2)
    ws.cell(tr, 1).value = "소계"
    for c in range(3, 11):
        col = get_column_letter(c)
        ws.cell(tr, c).value = f"=SUM(${col}$4:${col}${new_last})"
    for c, src_col in zip("LMNOPQRS", "CDEFGHIJ"):
        ws[f"{c}4"].value = f"={src_col}{tr}"
    for rr in range(tr + 1, old_end + 1):          # 걷어낸 자리(예전 소계 줄 포함)는 비우기
        for c in range(1, 11):
            cell = ws.cell(rr, c)
            cell.value = None
            cell.style = "Normal"

    # 주차 번호: 시트에 있던 W번호에서 1씩 올리기 (W49 → W50). 같은 날짜로 다시 돌리면 그대로
    m_w = re.match(r"\s*W\s*(\d+)", str(wv["A1"].value or ""), re.I)
    old_w = int(m_w.group(1)) if m_w else None
    if old_w is None:
        iso = base.isocalendar()[1]
    elif not roll:
        iso = old_w
    else:
        iso = old_w + 1
        if base.year > cur_g.year and iso > 52:      # 해가 바뀌면 1주차부터
            iso = 1
    ws["A1"].value = f"W{iso} [{prev:%m/%d} ~ {base:%m/%d} ]"
    ws["A2"].value = f"{_fmt_md(prev)} 기준 재고"
    ws["E2"].value = f"W{iso} 해외 입고수량/금액"
    ws["G2"].value = f"{_fmt_md(base)} 기준 재고"
    wb.calculation.fullCalcOnLoad = True
    dst = out_path or path
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    bk = keep_previous(dst, backup_dir)
    safe_save(wb, dst)
    in_period = [d for d, _, _, _ in incoming_rows if d and prev < d <= base]
    last_in = max((d for d, _, _, _ in incoming_rows if d), default=None)
    return {"sheet": ws.title, "week": f"W{iso}", "prev": prev, "base": base, "rolled": roll,
            "rows_in_period": len(in_period), "incoming_last_date": last_in,
            "incoming_parts": len(inc), "incoming_qty": sum(inc.values()), "incoming_lines": n_lines,
            "skipped": dict(skipped_pn), "new_parts": [i["pn"] for i in new], "trimmed": trimmed, "backup": bk, "out": dst}


def _is_auto_new_row(ws, wv, r):
    """프로그램이 새 품번으로 붙인 줄인지 (A칸 연두색 + 지난주 재고 0)"""
    f = ws.cell(r, 1).fill
    return (f is not None and f.fill_type == "solid" and str(f.fgColor.rgb or "").upper().endswith("C6EFCE")
            and num(wv.cell(r, 3).value) == 0)


def _row_formulas(ws, r):
    ws.cell(r, 4).value = f"=B{r}*C{r}"
    ws.cell(r, 6).value = f"=E{r}*B{r}"
    ws.cell(r, 8).value = f"=B{r}*G{r}"
    ws.cell(r, 9).value = f"=C{r}+E{r}-G{r}"
    ws.cell(r, 10).value = f"=D{r}+F{r}-H{r}"


def read_exclusions(path):
    out = []
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            for line in f:
                s = line.split("#", 1)[0].strip()
                if s:
                    out.append(s.split()[0])
    return out


# ──────────────────────────────────────────────────────────────
# 8. 기록
# ──────────────────────────────────────────────────────────────
class History:
    def __init__(self, path):
        self.path = path
        self.data = {"weeks": {}}
        if os.path.exists(path):
            try:
                with open(path, encoding="utf-8") as f:
                    self.data = json.load(f)
            except Exception:
                pass
        self.data.setdefault("weeks", {})

    def get(self, monday):
        return self.data["weeks"].get(monday.isoformat())

    def extra(self, key, default=None):
        return self.data.get(key, default)

    def set_extra(self, key, value):
        self.data[key] = value
        self._write()

    def _write(self):
        try:
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def put(self, monday, rec):
        cur = self.data["weeks"].get(monday.isoformat(), {})
        cur.update(rec)
        self.data["weeks"][monday.isoformat()] = cur
        self._write()


# ──────────────────────────────────────────────────────────────
# 8-2. 영업사원 마감시트의 '발주비율' 시트 → 전체 발주비율에 없는 품번 자동 추가
#      (문서\네이트온 받은 파일 안, 이름 끝에 날짜가 붙은 마감시트. 날짜는 보통 직전 영업일)
# ──────────────────────────────────────────────────────────────
CLOSING_FOLDER_KEY = "네이트온받은파일"       # 공백 없이 비교
CLOSING_SHEET_KEY = "발주비율"
CLOSING_WINDOW_DAYS = 14                    # 직전 영업일 파일이 없으면 이 기간 안의 가장 최근 파일 사용
NEW_RATIO_FILL = PatternFill("solid", fgColor="C6EFCE")   # 연두색 (소진율의 새 품번과 같은 색)
_PN_HEADERS = {"P/NO", "P/N", "PNO", "P/NO.", "품번"}


def _docs_dirs():
    """'문서' 폴더 후보 (윈도우 기본 / OneDrive로 옮겨진 경우 / 영문 이름)"""
    home = os.path.expanduser("~")
    out = []
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(1024)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:  # 5 = 내 문서
                out.append(buf.value)
        except Exception:
            pass
    for sub in ("Documents", "문서"):
        out.append(os.path.join(home, sub))
    try:
        for n in os.listdir(home):
            if n.lower().startswith("onedrive"):
                for sub in ("Documents", "문서"):
                    out.append(os.path.join(home, n, sub))
    except OSError:
        pass
    res = []
    for d in out:
        if d and os.path.isdir(d) and os.path.normcase(os.path.abspath(d)) not in [os.path.normcase(x) for x in res]:
            res.append(os.path.abspath(d))
    return res


def find_closing_dir(configured=None):
    """마감시트가 들어오는 폴더: 설정에 있으면 그것, 없으면 문서\\네이트온 받은 파일 자동 찾기"""
    if configured and os.path.isdir(configured):
        return os.path.abspath(configured)
    for base in _docs_dirs():
        try:
            names = os.listdir(base)
        except OSError:
            continue
        for n in names:
            if re.sub(r"\s+", "", n) == CLOSING_FOLDER_KEY and os.path.isdir(os.path.join(base, n)):
                return os.path.join(base, n)
    return None


def prev_business_day(d, holidays=None):
    """직전 영업일 (토·일·공휴일·회사 휴무일 건너뛰기)"""
    x = d - dt.timedelta(days=1)
    for _ in range(15):
        red = holidays.red(x) if holidays is not None else x.weekday() >= 5
        if not red:
            return x
        x -= dt.timedelta(days=1)
    return x


def _mk_date(ref, m, d, y=None):
    try:
        if y is not None:
            return dt.date(y, m, d)
        x = dt.date(ref.year, m, d)
        if x > ref + dt.timedelta(days=3):     # 1월에 12월 파일을 읽는 경우
            x = dt.date(ref.year - 1, m, d)
        return x
    except ValueError:
        return None


def closing_date_from_name(name, ref):
    """파일 이름 속 날짜 → (date, 날짜 글자 위치). 1211 / (1211) / 20261211 / 12월11일 / 12.11 모두 인식"""
    stem = os.path.splitext(os.path.basename(name))[0]
    for pat, kind in ((r"(?<!\d)(20\d{2})[.\-_/]?(\d{2})[.\-_/]?(\d{2})(?!\d)", "ymd"),
                      (r"(?<!\d)(\d{1,2})\s*월\s*(\d{1,2})\s*일?", "md"),
                      (r"(?<!\d)(\d{1,2})[./\-](\d{1,2})(?!\d)", "md"),
                      (r"(?<!\d)(\d{2})(\d{2})(?!\d)", "md")):
        for m in reversed(list(re.finditer(pat, stem))):
            g = [int(x) for x in m.groups()]
            d = _mk_date(ref, g[1], g[2], g[0]) if kind == "ymd" else _mk_date(ref, g[0], g[1])
            if d:
                return d, stem[:m.start()] + stem[m.end():]
    return None, stem


def _stem_key(s):
    return re.sub(r"[\s_\-\(\)\[\]\.]+", "", s).upper()


def _sheet_names(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path, on_demand=True)
        try:
            return wb.sheet_names()
        finally:
            wb.release_resources()
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _ratio_sheet_name(names):
    exact = [n for n in names if norm(n) == CLOSING_SHEET_KEY]
    if exact:
        return exact[0]
    part = [n for n in names if CLOSING_SHEET_KEY in norm(n)]
    return part[0] if part else None


def _ratio_value(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 6)
    s = str(v).strip().replace(",", "")
    if not s:
        return None
    try:
        if s.endswith("%"):
            return round(float(s[:-1]) / 100, 6)
        return round(float(s), 6)
    except ValueError:
        return None


def read_closing_ratio(path):
    """마감시트 하나에서 '발주비율' 시트 읽기 → (시트이름, [(행번호, 품번, 발주비율 또는 None, 업체명)])"""
    sheet = _ratio_sheet_name(_sheet_names(path))
    if not sheet:
        return None, []
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path, on_demand=True)
        try:
            sh = wb.sheet_by_name(sheet)
            rows = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
        finally:
            wb.release_resources()
    else:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            rows = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
        finally:
            wb.close()
    hdr = None
    for i, row in enumerate(rows[:10]):
        cells = [norm(c) for c in row]
        if CLOSING_SHEET_KEY in cells and any(c in _PN_HEADERS for c in cells):
            hdr = i
            break
    if hdr is None:
        raise EngineError(f"'{sheet}' 시트에서 P/NO, 발주비율 제목 줄을 못 찾았어요.")
    cells = [norm(c) for c in rows[hdr]]
    pc = next(i for i, c in enumerate(cells) if c in _PN_HEADERS)
    rc = cells.index(CLOSING_SHEET_KEY)
    vc = cells.index("업체명") if "업체명" in cells else None
    out = []
    for i in range(hdr + 1, len(rows)):
        row = rows[i]
        pn = row[pc] if pc < len(row) else None
        if isinstance(pn, float) and pn == int(pn):
            pn = int(pn)
        pn = str(pn).strip() if pn not in (None, "") else ""
        if not pn:
            continue
        ratio = _ratio_value(row[rc] if rc < len(row) else None)
        vend = str(row[vc]).strip() if vc is not None and vc < len(row) and row[vc] not in (None, "") else ""
        out.append((i + 1, pn, ratio, vend))
    return sheet, out


class ClosingSource:
    """
    마감시트 폴더에서 직전 영업일 마감시트들을 찾아 '발주비율' 시트를 읽어 둔다 (처음 필요할 때 한 번만 읽음).
    data: 품번(대문자) → [{ratio, file, row, vendor}, ...]
    """

    def __init__(self, folder, today, holidays=None):
        self.folder = folder
        self.today = today
        self.holidays = holidays
        self.want = prev_business_day(today, holidays)
        self.key = (os.path.normcase(os.path.abspath(folder)) if folder else None, today, self.want)
        self.loaded = False
        self.files = []        # {name, date, sheet, rows}
        self.data = {}
        self.notes = []        # 사용자에게 알릴 내용

    def find_files(self):
        """같은 이름(날짜만 다른) 파일 묶음마다 가장 최근 것. 직전 영업일 것이 있으면 그것"""
        groups = {}
        lo = self.want - dt.timedelta(days=CLOSING_WINDOW_DAYS)
        try:
            entries = list(os.scandir(self.folder))
        except OSError as e:
            raise EngineError(f"마감시트 폴더를 열 수 없어요: {self.folder} ({e})")
        for en in entries:
            n = en.name
            if n.startswith("~$") or not en.is_file():
                continue
            if os.path.splitext(n)[1].lower() not in (".xls", ".xlsx", ".xlsm"):
                continue
            d, rest = closing_date_from_name(n, self.today)
            if d is None or not (lo <= d <= self.today):
                continue
            try:
                mt = en.stat().st_mtime
            except OSError:
                mt = 0
            groups.setdefault(_stem_key(rest), []).append((d, mt, en.path, n))
        # '마감'이 이름에 든 묶음을 먼저, 거기서 못 찾으면 나머지도 확인
        order = sorted(groups, key=lambda k: ("마감" not in k, k))
        picked, tried = [], 0
        for phase in (0, 1):
            for stem in order:
                if ("마감" in stem) != (phase == 0):
                    continue
                if phase == 1 and picked:
                    break
                for d, mt, path, n in sorted(groups[stem], reverse=True)[:3]:
                    tried += 1
                    if tried > 60:
                        break
                    try:
                        sheet = _ratio_sheet_name(_sheet_names(path))
                    except Exception:
                        sheet = None
                    if sheet:
                        picked.append((d, path, n, sheet))
                        break
        return picked

    def load(self):
        if self.loaded:
            return self
        self.loaded = True
        if not self.folder:
            return self
        try:
            picked = self.find_files()
        except Exception as e:
            self.notes.append(str(e))
            return self
        if not picked:
            self.notes.append(f"마감시트 폴더({self.folder})에서 {self.want:%m/%d}쯤 날짜가 붙은 '발주비율' 시트 파일을 못 찾았어요.")
            return self
        for d, path, n, sheet in sorted(picked, key=lambda x: x[2]):
            try:
                sh, rows = read_closing_ratio(path)
            except EngineError as e:
                self.notes.append(f"마감시트 '{n}': {e}")
                continue
            except Exception as e:
                self.notes.append(f"마감시트 '{n}'을(를) 읽지 못했어요 ({e}). 엑셀에서 열려 있거나 파일이 깨졌는지 확인해 주세요.")
                continue
            label = re.sub(r"[\s_\-]*\(?\d{4,8}\)?\s*$", "", os.path.splitext(n)[0]).strip(" _-") or n
            self.files.append({"name": n, "label": label, "date": d, "sheet": sh, "rows": len(rows)})
            if d < self.want:
                self.notes.append(f"'{n}'은(는) 직전 영업일({self.want:%m/%d})보다 예전인 {d:%m/%d} 파일이에요.")
            for r, pn, ratio, vend in rows:
                self.data.setdefault(pn_key(pn), []).append({"ratio": ratio, "file": label, "row": r, "vendor": vend})
        return self

    def lookup(self, key):
        """→ (상태, 값, 후보들)  상태: ok / conflict / blank / none"""
        cands = self.data.get(key) or []
        if not cands:
            return "none", None, []
        vals = {c["ratio"] for c in cands if c["ratio"] is not None}
        if not vals:
            return "blank", None, cands
        if len(vals) > 1:
            return "conflict", None, cands
        return "ok", next(iter(vals)), cands


def _fmt_ratio(v):
    return f"{v:g}"


def describe_candidates(cands):
    by = {}
    for c in cands:
        if c["ratio"] is not None:
            by.setdefault(c["file"], []).append(_fmt_ratio(c["ratio"]))
    return " / ".join(f"{f} {', '.join(v)}" for f, v in by.items())

def summarize_ratio(rep):
    """add_missing_ratio 결과 → (기록 줄들, 확인할 내용들)"""
    info, warns = [], []
    if not rep or not rep["missing"]:
        return info, warns
    n = len(rep["missing"])
    if rep["no_source"]:
        warns.append(f"'전체 발주비율'에 없는 품번 {n}개를 마감시트에서 찾으려 했는데 마감시트 폴더를 못 찾았어요 "
                     "(문서\\네이트온 받은 파일). 화면의 '마감시트 폴더'에서 폴더를 골라주세요.")
        return info, warns
    if rep["files"]:
        info.append("마감시트 " + ", ".join(f"{f['label']}({f['date']:%m/%d})" for f in rep["files"])
                    + f" 의 발주비율 시트 확인 → 없던 품번 {n}개 중 {len(rep['added'])}개 찾음")
    for t in rep["notes"]:
        warns.append(t)
    if rep["added"]:
        warns.append(f"'전체 발주비율'에 마감시트에서 찾은 품번 {len(rep['added'])}개를 맨 아래에 추가하고 연두색으로 표시했어요: "
                     + ", ".join(f"{a['pn']}({a['ratio'] * 100:g}%·{a['file']})" for a in rep["added"][:20])
                     + (" …" if len(rep["added"]) > 20 else "") + " / 유형·단가는 비워뒀어요.")
    if rep["conflict"]:
        warns.append("마감시트끼리(또는 한 시트 안에서) 발주비율이 달라서 못 넣은 품번: "
                     + ", ".join(f"{x['pn']}({describe_candidates(x['cands'])})" for x in rep["conflict"][:15])
                     + " → 계획량이 #N/A로 남아요. 맞는 값을 전체 발주비율에 직접 넣어주세요.")
    if rep["blank"]:
        warns.append("마감시트에 있지만 발주비율 칸이 비어 있어서 못 넣은 품번: " + ", ".join(x["pn"] for x in rep["blank"][:15]))
    if rep["none"]:
        warns.append(f"마감시트에도 없는 품번 {len(rep['none'])}개: " + ", ".join(x["pn"] for x in rep["none"][:15])
                     + (" …" if len(rep["none"]) > 15 else ""))
    return info, warns



# ──────────────────────────────────────────────────────────────
# 9. 전체 실행
# ──────────────────────────────────────────────────────────────
def check_writable(paths):
    """엑셀에서 열려 있는 파일이 있으면 아무것도 바꾸기 전에 멈추기"""
    busy = []
    for p in paths:
        if not p or not os.path.exists(p):
            continue
        try:
            with open(p, "r+b"):
                pass
        except PermissionError:
            busy.append(os.path.basename(p))
        except OSError:
            pass
    if busy:
        raise EngineError("엑셀에서 열려 있는 파일이 있어요. 닫고 다시 눌러주세요:\n" + "\n".join(busy))


def target_monday(erp):
    d0 = erp.first_date
    return d0 + dt.timedelta(days=(7 - d0.weekday()) % 7)


def run_all(*, master, plan_erp, monday, plan, weekly_capa, note, holidays,
            report_path=None, soj_path=None, stock_erp=None, incoming_path=None,
            registrants=None, exclusions=(), out_dir=None, backup_dir=None, do_master=True,
            closing=None, auto_ratio=True, history=None, log=print):
    warnings = []
    done = {}
    weekly_capa = {line: (weekly_capa.get(line) if weekly_capa.get(line) not in (None, "")
                          else master.weekly_capa.get(line)) for line in LINES}
    # 결과는 모두 작성결과 폴더에 같은 이름(날짜 꼬리표 뗀)으로 저장. 원래 파일은 건드리지 않음
    out_dir = out_dir or result_dir_for(master.path)
    prev_dir = backup_dir or os.path.join(out_dir, PREV_DIR_NAME)
    out_report = os.path.join(out_dir, clean_name(report_path)) if report_path else None
    out_soj = os.path.join(out_dir, clean_name(soj_path)) if soj_path else None
    out_master = os.path.join(out_dir, clean_name(master.path)) if do_master else None
    check_writable([out_report, out_soj, out_master])
    soj_base = soj_base_date(monday, holidays)
    if stock_erp is not None and soj_path and stock_erp.first_date < soj_base:
        warnings.append(f"재고 파일을 받은 날({stock_erp.first_date:%m/%d})이 소진율 기준일({soj_base:%m/%d})보다 예전이에요. "
                        "기준일 이후에 받은 재고 파일인지 확인해 주세요.")
    ratio_rep = None
    if auto_ratio:
        # 전체 발주비율에 없는 품번 → 마감시트 '발주비율' 시트에서 찾아 추가 (계산 전에 해야 계획량이 맞음)
        ratio_rep = master.add_missing_ratio(plan_erp, closing)
        r_info, r_warn = summarize_ratio(ratio_rep)
        for t in r_info:
            log(t)
        warnings += r_warn
        if ratio_rep["added"] and not do_master:
            warnings.append("'운영계획 파일 반영'을 꺼 두어서 추가한 발주비율은 파일에 저장되지 않아요.")
    log("생산목표 계산 중…")
    res = master.compute(plan_erp, monday=monday)
    warnings += plan_erp.warnings + res["warnings"]
    if res.get("info"):
        log(res["info"])
    stats = master.plan_stats(plan)
    month = month_for_week(monday, plan, holidays)
    if monday.year not in HOLIDAY_YEARS or (monday + dt.timedelta(days=6)).year not in HOLIDAY_YEARS:
        warnings.append(f"{monday.year}년 공휴일은 프로그램에 아직 없어요. [휴무일]에 넣어주세요.")

    if report_path:
        log("이슈 파일(1월 시트) 작성 중…")
        done["report"] = update_report(report_path, {
            "monday": monday, "month": month, "plan": plan, "target": res["target"], "stats": stats,
            "weekly_capa": weekly_capa, "note": note}, holidays, prev_dir, out_path=out_report)
    if do_master:
        log("운영계획 파일에 ERP·잔업 반영 중…")
        master.write(plan_erp, monday, plan, weekly_capa, month)
        done["master"] = master.save(prev_dir, out_path=out_master)
    if soj_path:
        if stock_erp is None or not incoming_path:
            warnings.append("소진율은 건너뛰었어요: ERP 재고 파일과 입고 리스트가 둘 다 있어야 해요.")
        else:
            log(f"해외제품 소진율 작성 중… (기준일 {soj_base:%m/%d} {'월화수목금토일'[soj_base.weekday()]}요일)")
            try:
                rows = read_incoming(incoming_path)
                s = update_soj(soj_path, stock_erp, rows, master.ratio, exclusions, prev_dir,
                               registrants=registrants, base_date=soj_base, out_path=out_soj)
                done["soj"] = s
                if s["skipped"]:
                    warnings.append(f"소진율: 전체 발주비율에 없어서 뺀 입고 품번 {len(s['skipped'])}개: "
                                    + ", ".join(f"{k}({v:,.0f})" for k, v in list(s["skipped"].items())[:10]))
                if s["rows_in_period"] == 0:
                    last_in = s["incoming_last_date"]
                    warnings.append(f"소진율: 입고 리스트에 {s['prev'] + dt.timedelta(days=1):%m/%d}~{s['base']:%m/%d} 입고가 한 줄도 없어요"
                                    + (f" (리스트 마지막 날짜 {last_in:%m/%d})" if last_in else "")
                                    + ". 입고 리스트를 새로 받았는지 확인해 주세요.")
                if s["new_parts"]:
                    warnings.append(f"소진율: 새 품번 {len(s['new_parts'])}개를 맨 아래에 추가하고 연두색으로 표시했어요: "
                                    + ", ".join(s["new_parts"][:15]))
            except EngineError as e:
                warnings.append(f"소진율은 건너뛰었어요: {e}")
    if history is not None:
        history.put(monday, {"plan": plan, "capa": weekly_capa, "note": note, "target": res["target"],
                             "saved": dt.datetime.now().isoformat(timespec="seconds")})
    log("완료")
    return {"target": res["target"], "stats": stats, "month": month, "period": res["period"], "info": res.get("info"),
            "warnings": warnings, "out_dir": out_dir, "ratio": ratio_rep, **done}
