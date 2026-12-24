# -*- coding: utf-8 -*-
"""
주간운영계획 자동작성 (화면)

매주
  1) ERP에서 파일 3개 다운로드 (일일생산계획 / 재고(STK) / 입고 리스트)
     → 프로그램이 다운로드 폴더에서 자동으로 찾아요
  2) 이번 주 요일별 잔업 선택 + 특이사항
  3) [작성하기] → 운영계획 파일 / 이슈 파일(1월 시트) / 해외제품 소진율 한 번에
     (전체 발주비율에 없는 품번은 문서\\네이트온 받은 파일의 마감시트 '발주비율' 시트에서 찾아 자동 추가)
"""
import os
import sys
import glob
import json
import traceback
import subprocess
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

APP_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, APP_DIR)

try:
    import weekly_engine as E
except ImportError as _e:  # openpyxl 미설치
    _r = tk.Tk()
    _r.withdraw()
    messagebox.showerror("설치 필요", f"필요한 프로그램이 없어요 ({_e}).\n같은 폴더의 '설치.bat'를 한 번 실행해 주세요.")
    sys.exit(1)

SETTINGS = os.path.join(APP_DIR, "설정.json")
HISTORY = os.path.join(APP_DIR, "기록.json")
EXCLUDE = os.path.join(APP_DIR, "제외품번.txt")
ERROR_LOG = os.path.join(APP_DIR, "오류기록.txt")
FONT = ("맑은 고딕", 9)
FONT_B = ("맑은 고딕", 10, "bold")
ERP_EXT = (".xls", ".xlsx", ".xlsm", ".csv", ".htm", ".html")


def fmt(v, digits=0, sign=False):
    """엑셀처럼 반올림 (9,090.5 → 9,091)"""
    if v is None or v == "":
        return "-"
    try:
        q = Decimal(str(float(v))).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
    except (TypeError, ValueError, ArithmeticError):
        return str(v)
    return f"{q:+,.{digits}f}" if sign else f"{q:,.{digits}f}"


def open_path(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


def write_error(text):
    try:
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n===== {dt.datetime.now():%Y-%m-%d %H:%M:%S} =====\n{text}\n")
    except Exception:
        pass


class App:
    def __init__(self, root):
        self.root = root
        root.title(f"주간운영계획 자동작성 v{E.VERSION}")
        root.report_callback_exception = self._on_error
        self.settings = self._load_settings()
        self.history = E.History(HISTORY)
        self.master = None
        self.master_key = None
        self.plan_erp = None
        self.stock_erp = None
        self.calc_cache = {}
        self._src = None            # 마감시트 읽기 (같은 날·같은 폴더면 한 번만)
        self._ratio_logged = set()
        self.drafts = {}
        self.holidays = self._make_holidays()
        today = dt.date.today()
        self.monday = today if today.weekday() == 0 else E.monday_of(today) + dt.timedelta(days=7)
        self._build()
        self.root.after(150, self._startup)

    def _on_error(self, exc, val, tb):
        text = "".join(traceback.format_exception(exc, val, tb))
        write_error(text)
        try:
            self.log("※ 오류: " + text)
        except Exception:
            pass
        messagebox.showerror("오류", f"문제가 생겼어요: {val}\n\n자세한 내용은 '오류기록.txt'에 저장했어요.")

    # ───────── 설정 ─────────
    def _load_settings(self):
        s = {}
        if os.path.exists(SETTINGS):
            try:
                with open(SETTINGS, encoding="utf-8") as f:
                    s = json.load(f)
            except Exception:
                s = {}
        for k in ("master", "soj", "report"):
            s.setdefault(k, "")
            s[k] = E.resolve_path(s[k])      # 폴더를 지우거나 옮겼으면 같은 이름 파일을 근처에서 찾기
        s.setdefault("download_dir", os.path.join(os.path.expanduser("~"), "Downloads"))
        s.setdefault("registrants", ", ".join(E.DEFAULT_REGISTRANTS))
        s.setdefault("company_holidays", "")
        s.setdefault("update_master", True)
        s.setdefault("closing_dir", "")
        s.setdefault("auto_ratio", True)
        return s

    def _save_settings(self):
        self.settings["master"] = self.var_master.get().strip()
        self.settings["soj"] = self.var_soj.get().strip()
        self.settings["report"] = self.var_report.get().strip()
        self.settings["registrants"] = self.var_regs.get().strip()
        self.settings["update_master"] = bool(self.var_upd.get())
        self.settings["closing_dir"] = self.var_closing.get().strip()
        self.settings["auto_ratio"] = bool(self.var_auto.get())
        try:
            with open(SETTINGS, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=1)
        except Exception:
            pass

    def _make_holidays(self):
        company, _ = E.parse_company_holidays(self.settings.get("company_holidays", ""))
        return E.Holidays(company)

    # ───────── 화면 ─────────
    def _build(self):
        pad = dict(padx=8, pady=4)
        f = ttk.LabelFrame(self.root, text=" 파일 ")
        f.pack(fill="x", **pad)
        self.var_planf = tk.StringVar()
        self.var_stockf = tk.StringVar()
        self.var_incf = tk.StringVar()
        self.var_master = tk.StringVar(value=self.settings["master"])
        self.var_soj = tk.StringVar(value=self.settings["soj"])
        self.var_report = tk.StringVar(value=self.settings["report"])
        rows = [
            ("ERP 일일생산계획", self.var_planf, lambda: self.pick_download("plan")),
            ("ERP 재고 (STK)", self.var_stockf, lambda: self.pick_download("stock")),
            ("입고 리스트", self.var_incf, lambda: self.pick_download("inc")),
            ("주간_월간_운영계획", self.var_master, lambda: self.pick_keep("master")),
            ("해외제품 소진율", self.var_soj, lambda: self.pick_keep("soj")),
            ("주간운영계획 이슈", self.var_report, lambda: self.pick_keep("report")),
        ]
        for i, (label, var, cmd) in enumerate(rows):
            ttk.Label(f, text=label, width=17).grid(row=i, column=0, sticky="w", padx=4, pady=1)
            ttk.Entry(f, textvariable=var, width=78).grid(row=i, column=1, sticky="we", pady=1)
            ttk.Button(f, text="찾기", width=6, command=cmd).grid(row=i, column=2, padx=2)
        ttk.Button(f, text="다운로드 폴더에서\n다시 찾기", command=lambda: self.find_downloads(False)).grid(
            row=0, column=3, rowspan=3, padx=4, sticky="ns")
        ttk.Label(f, text="↑ ERP에서 매주 받는 파일\n↓ 한 번 고르면 기억해요", foreground="#555555").grid(
            row=3, column=3, rowspan=3, padx=4)
        self.var_closing = tk.StringVar(value=E.find_closing_dir(self.settings.get("closing_dir")) or "")
        ttk.Label(f, text="마감시트 폴더", width=17).grid(row=len(rows), column=0, sticky="w", padx=4, pady=1)
        ttk.Entry(f, textvariable=self.var_closing, width=78).grid(row=len(rows), column=1, sticky="we", pady=1)
        ttk.Button(f, text="찾기", width=6, command=self.pick_closing).grid(row=len(rows), column=2, padx=2)
        ttk.Label(f, text="발주비율 자동 추가용", foreground="#555555").grid(row=len(rows), column=3, padx=4)
        f.columnconfigure(1, weight=1)

        w = ttk.LabelFrame(self.root, text=" 이번 주 계획 ")
        w.pack(fill="x", **pad)
        top = ttk.Frame(w)
        top.grid(row=0, column=0, columnspan=13, sticky="w", pady=(2, 4))
        ttk.Button(top, text="◀", width=3, command=lambda: self.shift_week(-7)).pack(side="left")
        self.lbl_week = ttk.Label(top, text="", font=FONT_B, width=38, anchor="center")
        self.lbl_week.pack(side="left", padx=4)
        ttk.Button(top, text="▶", width=3, command=lambda: self.shift_week(7)).pack(side="left")
        self.lbl_month = ttk.Label(top, text="", font=FONT_B, foreground="#1a5fb4")
        self.lbl_month.pack(side="left", padx=14)
        self.lbl_period = ttk.Label(top, text="", foreground="#555555")
        self.lbl_period.pack(side="left", padx=6)

        heads = ["", "월", "화", "수", "목", "금", "토", "일", "주간CAPA", "생산목표", "Capa 합계", "목표대비", "주52시간"]
        self.day_heads = []
        for c, h in enumerate(heads):
            lb = ttk.Label(w, text=h, anchor="center")
            lb.grid(row=1, column=c, padx=2)
            if 1 <= c <= 7:
                self.day_heads.append(lb)
        self.var_plan, self.var_capa, self.out = {}, {}, {}
        for i, line in enumerate(E.LINES):
            r = 2 + i
            ttk.Label(w, text=line, width=8).grid(row=r, column=0, sticky="w", padx=4)
            self.var_plan[line] = []
            for d in range(7):
                v = tk.StringVar()
                cb = ttk.Combobox(w, textvariable=v, values=E.HR_CHOICES, width=5, state="readonly")
                cb.grid(row=r, column=1 + d, padx=1, pady=1)
                cb.bind("<<ComboboxSelected>>", lambda e: self.update_preview())
                self.var_plan[line].append(v)
            vc = tk.StringVar()
            ttk.Entry(w, textvariable=vc, width=10, justify="right").grid(row=r, column=8, padx=2)
            self.var_capa[line] = vc
            self.out[line] = {}
            for key, c in (("target", 9), ("capa", 10), ("diff", 11), ("hours", 12)):
                lb = ttk.Label(w, text="-", width=10, anchor="e")
                lb.grid(row=r, column=c, padx=2)
                self.out[line][key] = lb
        ttk.Label(w, text="특이사항\n(왼쪽에 넣을 내용\n비우면 1.만 표시)").grid(row=4, column=0, sticky="nw", padx=4, pady=4)
        self.txt_note = tk.Text(w, height=4, width=90, font=FONT, wrap="word")
        self.txt_note.grid(row=4, column=1, columnspan=12, sticky="we", pady=4, padx=(0, 4))

        o = ttk.LabelFrame(self.root, text=" 설정 ")
        o.pack(fill="x", **pad)
        ttk.Label(o, text="입고 등록인").pack(side="left", padx=(6, 2), pady=4)
        self.var_regs = tk.StringVar(value=self.settings["registrants"])
        ttk.Entry(o, textvariable=self.var_regs, width=26).pack(side="left", padx=2)
        ttk.Button(o, text="회사 휴무일", command=self.edit_holidays).pack(side="left", padx=(14, 2))
        ttk.Button(o, text="제외 품번", command=self.edit_exclusions).pack(side="left", padx=2)
        self.var_upd = tk.IntVar(value=1 if self.settings.get("update_master", True) else 0)
        ttk.Checkbutton(o, text="운영계획 파일 반영", variable=self.var_upd).pack(side="left", padx=(14, 4))
        self.var_soj_on = tk.IntVar(value=1)
        ttk.Checkbutton(o, text="해외제품 소진율 작성 (주 1회)", variable=self.var_soj_on).pack(side="left", padx=4)
        self.var_auto = tk.IntVar(value=1 if self.settings.get("auto_ratio", True) else 0)
        ttk.Checkbutton(o, text="마감시트로 발주비율 자동 추가", variable=self.var_auto,
                        command=self.reset_master).pack(side="left", padx=4)

        b = ttk.Frame(self.root)
        b.pack(fill="x", **pad)
        self.btn_run = ttk.Button(b, text="   작성하기   ", command=self.run)
        self.btn_run.pack(side="right", ipady=5)
        self.btn_open = ttk.Button(b, text="이슈 파일 열기", command=self.open_report, state="disabled")
        self.btn_open.pack(side="right", padx=6)
        self.btn_folder = ttk.Button(b, text="작성결과 폴더 열기", command=self.open_results, state="disabled")
        self.btn_folder.pack(side="right", padx=6)
        self.lbl_status = ttk.Label(b, text="", foreground="#1a5fb4")
        self.lbl_status.pack(side="left", padx=6)

        lg = ttk.LabelFrame(self.root, text=" 기록 ")
        lg.pack(fill="both", expand=True, **pad)
        self.txt_log = tk.Text(lg, height=8, font=FONT, state="disabled", wrap="word", background="#f7f7f7")
        sb = ttk.Scrollbar(lg, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        self.txt_log.pack(side="left", fill="both", expand=True, padx=(4, 0), pady=4)
        sb.pack(side="right", fill="y", pady=4)

    # ───────── 공통 ─────────
    def log(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"[{dt.datetime.now():%H:%M:%S}] {msg}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.root.update_idletasks()

    def status(self, msg):
        self.lbl_status.configure(text=msg)
        self.root.update_idletasks()

    def busy(self, on):
        try:
            self.root.configure(cursor="watch" if on else "")
        except tk.TclError:
            pass
        self.btn_run.configure(state="disabled" if on else "normal")
        self.root.update_idletasks()

    def _startup(self):
        if self.var_master.get().strip():
            self.ensure_master(quiet=True)
        self.find_downloads(silent=True)
        if not self.plan_erp:
            self.set_week(self.monday)
        missing = [n for n, v in (("주간_월간_운영계획", self.var_master), ("해외제품 소진율", self.var_soj),
                                  ("주간운영계획 이슈", self.var_report)) if not v.get().strip()]
        if missing:
            self.log("처음 한 번만 [찾기]로 골라주세요: " + ", ".join(missing) + " (다음부터는 기억해요)")
        self.refresh_buttons()

    # ───────── 파일 ─────────
    def _dl_dirs(self):
        home = os.path.expanduser("~")
        out = []
        for d in (self.settings.get("download_dir"), os.path.join(home, "Downloads"), os.path.join(home, "다운로드")):
            if d and os.path.isdir(d) and os.path.abspath(d) not in out:
                out.append(os.path.abspath(d))
        return out

    def _kind_of(self, path):
        """파일 종류 판단: plan / stock / inc / None"""
        name = os.path.basename(path).lower()
        if name.startswith("stk_in_list") or "입고" in name:
            try:
                E.read_incoming(path)
                return "inc", None
            except Exception:
                return None, None
        try:
            erp = E.load_erp(path)
        except Exception:
            try:
                E.read_incoming(path)
                return "inc", None
            except Exception:
                return None, None
        return ("stock" if "stk" in name else "plan"), erp

    def find_downloads(self, silent=False):
        """다운로드 폴더에서 최근 7일 안에 받은 ERP 파일 3종 자동 찾기"""
        own = {os.path.normcase(os.path.abspath(v.get().strip()))
               for v in (self.var_master, self.var_soj, self.var_report) if v.get().strip()}
        files = []
        for d in self._dl_dirs():
            for p in glob.glob(os.path.join(d, "*")):
                b = os.path.basename(p)
                if not p.lower().endswith(ERP_EXT) or b.startswith("~$"):
                    continue
                if os.path.normcase(os.path.abspath(p)) in own:
                    continue
                try:
                    files.append((os.path.getmtime(p), p))
                except OSError:
                    pass
        files.sort(reverse=True)
        limit = dt.datetime.now().timestamp() - 7 * 86400
        recent = [p for mt, p in files[:40] if mt >= limit]
        # ERP 이름(PLAN_LIST…, Stk_In_List…)인 파일을 먼저 보고, 없을 때만 다른 파일도 확인
        named = [p for p in recent if os.path.basename(p).lower().startswith(("plan_list", "stk_in_list"))]
        others = [p for p in recent if p not in named]
        found = {}
        for p in named + others:
            if len(found) == 3:
                break
            kind, erp = self._kind_of(p)
            if kind and kind not in found:
                found[kind] = (p, erp)
        # STK 통합 파일(예: PLAN_LIST(...)S2,S7,STK_DFZ.xls)에 생산계획 행이 들어 있고,
        # 별도 비-STK 일일생산계획 파일이 없거나 더 예전 파일이면 통합 파일을 일일생산계획에도 사용
        if "stock" in found:
            sp, serp = found["stock"]
            has_plan = any(E.norm(r.get("line")) != "재고" for r in serp.part_rows())
            if has_plan:
                if "plan" not in found:
                    found["plan"] = (sp, serp)
                else:
                    pp, perp = found["plan"]
                    sp_is_plan = os.path.basename(sp).lower().startswith("plan_list")
                    pp_is_plan = os.path.basename(pp).lower().startswith("plan_list")
                    if (sp_is_plan and not pp_is_plan) or (serp.first_date and perp.first_date and serp.first_date > perp.first_date):
                        found["plan"] = (sp, serp)
        if "stock" in found:
            self._set_stock(found["stock"][0], found["stock"][1])
        if "inc" in found:
            self.var_incf.set(found["inc"][0])
            self.log(f"입고 리스트: {os.path.basename(found['inc'][0])}")
        if "plan" in found:
            self._set_plan(found["plan"][0], found["plan"][1])
        lack = [n for k, n in (("plan", "일일생산계획"), ("stock", "재고(STK)"), ("inc", "입고 리스트")) if k not in found]
        if lack:
            msg = "다운로드 폴더에서 최근 7일 안의 파일을 못 찾았어요: " + ", ".join(lack)
            if silent:
                self.log(msg)
            else:
                messagebox.showinfo("ERP 파일", msg + "\n[찾기]로 직접 골라주세요.")

    def pick_download(self, kind):
        title = {"plan": "ERP 일일생산계획 파일 (PLAN_LIST…S7)", "stock": "ERP 재고 파일 (…STK…)",
                 "inc": "입고 리스트 (Stk_In_List)"}[kind]
        dirs = self._dl_dirs()
        p = filedialog.askopenfilename(title=title, initialdir=dirs[0] if dirs else os.path.expanduser("~"),
                                       filetypes=[("엑셀/ERP 파일", "*.xls *.xlsx *.xlsm *.csv *.htm *.html"),
                                                  ("모든 파일", "*.*")])
        if not p:
            return
        self.settings["download_dir"] = os.path.dirname(p)   # 다음부터 이 폴더에서 자동으로 찾기
        self._save_settings()
        try:
            if kind == "inc":
                E.read_incoming(p)
                self.var_incf.set(p)
                self.log(f"입고 리스트: {os.path.basename(p)}")
            elif kind == "stock":
                self._set_stock(p, E.load_erp(p))
            else:
                erp = E.load_erp(p)
                has_plan = any(E.norm(r.get("line")) != "재고" for r in erp.part_rows())
                if not has_plan and "stk" in os.path.basename(p).lower():
                    if not messagebox.askyesno("확인", "생산계획 행이 없고 재고(STK)만 있는 파일 같아요.\n일일생산계획 칸에 넣을까요?"):
                        return
                self._set_plan(p, erp)
        except E.EngineError as e:
            messagebox.showerror("파일", str(e))
        except Exception as e:
            messagebox.showerror("파일", f"파일을 읽다가 문제가 생겼어요.\n{e}")

    def _set_plan(self, path, erp):
        self.var_planf.set(path)
        self.plan_erp = erp
        self.calc_cache.clear()
        self.log(f"일일생산계획: {os.path.basename(path)} (품번 {len(erp.part_rows())}행, "
                 f"{erp.dates[0]:%m/%d}~{erp.dates[-1]:%m/%d})")
        for w in erp.warnings:
            self.log("  ※ " + w)
        self.set_week(E.target_monday(erp))

    def _set_stock(self, path, erp):
        self.var_stockf.set(path)
        self.stock_erp = erp
        self.log(f"재고(STK): {os.path.basename(path)} (품번 {len(erp.total_stock())}개, 받은 날 {erp.first_date:%m/%d})")

    def pick_keep(self, which):
        var = {"master": self.var_master, "soj": self.var_soj, "report": self.var_report}[which]
        title = {"master": "주간_월간_운영계획 파일", "soj": "해외제품 소진율 파일",
                 "report": "주간운영계획 이슈 파일 (.xlsx)"}[which]
        cur = var.get().strip()
        init = os.path.dirname(cur) if cur and os.path.isdir(os.path.dirname(cur)) else os.path.expanduser("~")
        p = filedialog.askopenfilename(title=title, initialdir=init,
                                       filetypes=[("엑셀 파일", "*.xlsx *.xlsm *.xls"), ("모든 파일", "*.*")])
        if not p:
            return
        if which in ("master", "soj") and p.lower().endswith(".xls"):
            messagebox.showwarning("파일", "옛날 엑셀(.xls) 파일이에요. .xlsx 파일을 골라주세요.\n"
                                         "(이슈 파일은 맨 아래 '주간운영계획 이슈' 칸에서 고르면 돼요)")
            return
        if which == "report" and p.lower().endswith(".xls"):
            try:
                self.status("xlsx로 바꾸는 중…")
                p = E.convert_xls_to_xlsx(p)
                self.log(f"이슈 파일을 xlsx로 바꿔 저장했어요: {os.path.basename(p)}")
            except E.EngineError as e:
                messagebox.showwarning("이슈 파일", str(e))
                return
            except Exception as e:
                messagebox.showwarning("이슈 파일", f"xlsx로 바꾸지 못했어요: {e}\n엑셀에서 .xlsx로 저장한 뒤 골라주세요.")
                return
            finally:
                self.status("")
        var.set(p)
        self._save_settings()
        self.refresh_buttons()
        if which == "master":
            self.master = None
            self.ensure_master()
            self.set_week(self.monday)

    def pick_closing(self):
        cur = self.var_closing.get().strip()
        init = cur if cur and os.path.isdir(cur) else os.path.expanduser("~")
        d = filedialog.askdirectory(title="영업사원 마감시트가 들어오는 폴더 (문서\\네이트온 받은 파일)", initialdir=init)
        if not d:
            return
        self.var_closing.set(os.path.normpath(d))
        self._save_settings()
        self.reset_master()

    def reset_master(self):
        """마감시트 설정이 바뀌면 운영계획 파일을 처음 상태로 다시 읽어 미리보기를 새로 계산"""
        self._save_settings()
        self._src = None
        self._ratio_logged.clear()
        self.master = None
        self.master_key = None
        self.calc_cache.clear()
        if self.var_master.get().strip():
            self.ensure_master(quiet=True)
        self.update_preview()

    def _closing_source(self):
        if not self.var_auto.get():
            return None
        folder = E.find_closing_dir(self.var_closing.get().strip() or None)
        if not folder:
            return None
        src = E.ClosingSource(folder, dt.date.today(), self.holidays)
        if self._src is not None and self._src.key == src.key:
            return self._src
        self._src = src
        return src

    def _apply_closing(self):
        """미리보기도 최종 결과와 같도록, 발주비율에 없는 품번을 마감시트 값으로 채운 뒤 계산"""
        if not (self.var_auto.get() and self.master and self.plan_erp):
            return
        self.status("마감시트에서 발주비율 찾는 중…")
        try:
            rep = self.master.add_missing_ratio(self.plan_erp, self._closing_source())
        finally:
            self.status("")
        k = (id(self.plan_erp), self.master_key)
        if k in self._ratio_logged:
            return
        self._ratio_logged.add(k)
        if not rep["missing"]:
            return
        if rep["files"]:
            self.log(f"전체 발주비율에 없던 품번 {len(rep['missing'])}개 중 {len(rep['added'])}개를 마감시트에서 찾았어요 "
                     "(작성하기를 누르면 파일에 넣어요)")
        left = len(rep["missing"]) - len(rep["added"])
        if rep["no_source"]:
            self.log("  ※ 마감시트 폴더를 못 찾았어요. [마감시트 폴더]에서 골라주세요.")
        elif left:
            self.log(f"  ※ 마감시트에서도 못 정한 품번 {left}개는 #N/A로 남아요 (작성 후 '기록'에 이유가 나와요)")

    def open_report(self):
        p = self.var_report.get().strip()
        if p and os.path.exists(p):
            open_path(p)

    def result_dir(self):
        m = self.var_master.get().strip()
        return E.result_dir_for(m) if m else None

    def open_results(self):
        d = self.result_dir()
        if d and os.path.isdir(d):
            open_path(d)
        else:
            messagebox.showinfo("작성결과", "아직 작성결과 폴더가 없어요. [작성하기]를 하면 만들어져요.")

    def refresh_buttons(self):
        d = self.result_dir()
        self.btn_folder.configure(state="normal" if d and os.path.isdir(d) else "disabled")
        p = self.var_report.get().strip()
        self.btn_open.configure(state="normal" if p and os.path.exists(p) else "disabled")

    def ensure_master(self, quiet=False):
        path = self.var_master.get().strip()
        if not path:
            return None
        if not os.path.exists(path):
            if not quiet:
                messagebox.showerror("운영계획 파일", f"파일이 없어요:\n{path}")
            return None
        key = (path, os.path.getmtime(path))
        if self.master is not None and self.master_key == key:
            return self.master
        self.status("운영계획 파일 읽는 중…")
        self.busy(True)
        try:
            self.master = E.Master(path, share_cache=self.history.extra("share_cache", {}))
            self.master_key = key
            self.history.set_extra("share_cache", self.master.share_cache)
            self.calc_cache.clear()
        except E.EngineError as e:
            self.master = None
            (self.log if quiet else lambda m: messagebox.showerror("운영계획 파일", m))(str(e))
        except Exception as e:
            self.master = None
            self.log("※ 운영계획 파일 읽기 실패: " + str(e))
        finally:
            self.busy(False)
            self.status("")
        return self.master

    # ───────── 휴무일 / 제외 품번 편집 ─────────
    def _editor(self, title, hint, text, on_save, height=18):
        win = tk.Toplevel(self.root)
        win.title(title)
        win.transient(self.root)
        ttk.Label(win, text=hint, foreground="#555555", justify="left").pack(anchor="w", padx=8, pady=(8, 4))
        fr = ttk.Frame(win)
        fr.pack(fill="both", expand=True, padx=8)
        t = tk.Text(fr, width=48, height=height, font=FONT)
        sb = ttk.Scrollbar(fr, command=t.yview)
        t.configure(yscrollcommand=sb.set)
        t.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        t.insert("1.0", text)

        def save():
            if on_save(t.get("1.0", "end")):
                win.destroy()
        bb = ttk.Frame(win)
        bb.pack(fill="x", padx=8, pady=8)
        ttk.Button(bb, text="저장", command=save).pack(side="right")
        ttk.Button(bb, text="닫기", command=win.destroy).pack(side="right", padx=6)

    def edit_holidays(self):
        def save(text):
            company, bad = E.parse_company_holidays(text)
            if bad:
                messagebox.showwarning("회사 휴무일", "날짜를 못 읽은 줄이 있어요:\n" + "\n".join(bad[:10]))
                return False
            self.settings["company_holidays"] = text.strip()
            self._save_settings()
            self.holidays = self._make_holidays()
            self.set_week(self.monday)
            self.log(f"회사 휴무일 {len(company)}일 저장")
            return True
        self._editor("회사 휴무일",
                     "한 줄에 하루씩. 날짜 뒤에 메모를 써도 돼요.\n예) 2026-12-31 연말 LINE OFF\n"
                     "법정 공휴일(설·추석·대체공휴일 등)은 이미 들어 있어요.",
                     self.settings.get("company_holidays", ""), save, height=12)

    def edit_exclusions(self):
        text = ""
        if os.path.exists(EXCLUDE):
            with open(EXCLUDE, encoding="utf-8") as f:
                text = f.read()

        def save(t):
            with open(EXCLUDE, "w", encoding="utf-8") as f:
                f.write(t.rstrip() + "\n")
            self.log(f"제외 품번 {len(E.read_exclusions(EXCLUDE))}개 저장")
            return True
        self._editor("제외 품번",
                     "소진율에 자동으로 추가하지 않을 품번 (한 줄에 하나)\n"
                     "'전체 발주비율'에 있는데 소진율에 없는 품번은, 이번 기간에 입고가 있고 여기 없으면 맨 아래에 추가돼요.",
                     text, save)

    # ───────── 주차 ─────────
    def shift_week(self, days):
        self.set_week(self.monday + dt.timedelta(days=days))

    def _keep_draft(self):
        """주를 옮기기 전에 지금 화면에 입력한 내용 기억"""
        if getattr(self, "_shown_monday", None) is None:
            return
        self.drafts[self._shown_monday] = {"plan": self._plan(), "capa": self._capa(),
                                           "note": self.txt_note.get("1.0", "end").strip()}

    def set_week(self, monday):
        self._keep_draft()
        self.monday = monday
        self._shown_monday = monday
        y, mo, n = E.week_label(monday)
        sun = monday + dt.timedelta(days=6)
        self.lbl_week.configure(text=f"{mo}월 {n}주차 · W{E.iso_week(monday)} ({monday:%m/%d} ~ {sun:%m/%d})")
        if self.plan_erp and self.plan_erp.date_by_col:
            scols = E.plan_sum_cols(self.plan_erp, monday)
            ds = [self.plan_erp.date_by_col.get(i) for i in scols]
            ds = [d for d in ds if d]
            if ds:
                col_a = E.get_column_letter(scols[0] + 1)
                col_b = E.get_column_letter(scols[-1] + 1)
                self.lbl_period.configure(text=f"계획량(R열) = {ds[0]:%m/%d}~{ds[-1]:%m/%d} ({col_a}~{col_b}) × SL점유율")
        for i, lb in enumerate(self.day_heads):
            d = monday + dt.timedelta(days=i)
            name = self.holidays.name(d)
            lb.configure(text=E.DAY_NAMES[i] + ("*" if name else ""),
                         foreground="#c01c28" if self.holidays.red(d) else "#000000")
        master = self.master
        rec = self.drafts.get(monday) or self.history.get(monday) or {}
        cur = master.current_plan() if master else None
        if rec.get("plan"):
            plan = rec["plan"]
        elif cur and cur["monday"] == monday:
            plan = cur["plan"]
        else:
            plan = {line: [("0HR" if i < 5 and not self.holidays.is_holiday(monday + dt.timedelta(days=i)) else "")
                           for i in range(7)] for line in E.LINES}
        capa = rec.get("capa") or (cur["capa"] if cur else None) or (master.weekly_capa if master else {}) or {}
        for line in E.LINES:
            for d in range(7):
                self.var_plan[line][d].set(E.hr_norm((plan.get(line) or [""] * 7)[d]))
            v = capa.get(line)
            self.var_capa[line].set("" if v in (None, "") else f"{E.num(v):g}")
        self.txt_note.delete("1.0", "end")
        if rec.get("note"):
            self.txt_note.insert("1.0", rec["note"])
        self.update_preview()

    # ───────── 미리보기 ─────────
    def _plan(self):
        return {line: [E.hr_norm(v.get()) for v in self.var_plan[line]] for line in E.LINES}

    def _capa(self):
        out = {}
        for line in E.LINES:
            s = self.var_capa[line].get().strip().replace(",", "")
            out[line] = E.num(s) if s else None
        return out

    def targets(self):
        if not (self.master and self.plan_erp):
            return None
        key = (id(self.plan_erp), self.master_key, self.monday)
        if key not in self.calc_cache:
            try:
                self._apply_closing()
                self.calc_cache[key] = self.master.compute(self.plan_erp, monday=self.monday)
            except Exception as e:
                self.log("※ 생산목표 계산 실패: " + str(e))
                return None
        return self.calc_cache[key]

    def update_preview(self):
        plan = self._plan()
        y, m = E.month_for_week(self.monday, plan, self.holidays)
        self.lbl_month.configure(text=f"→ {m}월 생산목표")
        if self.master is None:
            return
        res = self.targets()
        stats = self.master.plan_stats(plan)
        for line in E.LINES:
            st, o = stats[line], self.out[line]
            tgt = res["target"][line] if res else None
            o["target"].configure(text=fmt(tgt))
            o["capa"].configure(text=fmt(st["total_capa"]))
            if tgt is None:
                o["diff"].configure(text="-", foreground="#000000")
            else:
                diff = st["total_capa"] - tgt
                o["diff"].configure(text=fmt(diff), foreground="#c01c28" if diff < 0 else "#000000")
            o["hours"].configure(text=fmt(st["hours"], 1), foreground="#c01c28" if st["hours"] > 52 else "#000000")

    # ───────── 실행 ─────────
    def run(self):
        self._save_settings()
        if not self.plan_erp:
            messagebox.showwarning("확인", "ERP 일일생산계획 파일을 먼저 골라주세요.")
            return
        master = self.ensure_master()
        if master is None:
            messagebox.showwarning("확인", "'주간_월간_운영계획' 파일을 골라주세요.")
            return
        erp_week = E.target_monday(self.plan_erp)
        if self.monday != erp_week:
            if not messagebox.askyesno(
                    "주차 확인",
                    f"ERP 일일생산계획({self.plan_erp.first_date:%m/%d} 받은 파일) 기준으로는 {erp_week:%m/%d}주인데,\n"
                    f"화면은 {self.monday:%m/%d}주로 되어 있어요.\n\n{self.monday:%m/%d}주로 작성할까요?"):
                return
        report = self.var_report.get().strip() or None
        if report and not os.path.exists(report):
            xls = os.path.splitext(report)[0] + ".xls"
            if os.path.exists(xls) and messagebox.askyesno(
                    "이슈 파일", f"이슈 파일(.xlsx)이 없어요:\n{report}\n\n같은 이름의 .xls에서 다시 만들까요?"):
                try:
                    self.status("xlsx로 바꾸는 중…")
                    report = E.convert_xls_to_xlsx(xls)
                    self.var_report.set(report)
                    self._save_settings()
                    self.log(f"이슈 파일을 .xls에서 다시 만들었어요: {os.path.basename(report)}")
                except Exception as e:
                    messagebox.showerror("이슈 파일", f"xlsx로 바꾸지 못했어요: {e}")
                    return
                finally:
                    self.status("")
        soj = (self.var_soj.get().strip() or None) if self.var_soj_on.get() else None
        for name, p in (("이슈 파일", report), ("소진율 파일", soj)):
            if p and not os.path.exists(p):
                messagebox.showerror(name, f"파일이 없어요:\n{p}")
                return
        inc = self.var_incf.get().strip() or None
        out_dir = E.result_dir_for(self.var_master.get().strip())
        regs = [x.strip() for x in self.var_regs.get().replace("/", ",").split(",") if x.strip()]
        self.busy(True)
        try:
            res = E.run_all(
                master=master, plan_erp=self.plan_erp, monday=self.monday, plan=self._plan(),
                weekly_capa=self._capa(), note=self.txt_note.get("1.0", "end").strip(), holidays=self.holidays,
                report_path=report, soj_path=soj, stock_erp=self.stock_erp, incoming_path=inc,
                registrants=regs, exclusions=E.read_exclusions(EXCLUDE),
                out_dir=out_dir, do_master=bool(self.var_upd.get()),
                closing=self._closing_source(), auto_ratio=bool(self.var_auto.get()),
                history=self.history, log=self.log)
        except E.EngineError as e:
            self.log("※ " + str(e))
            messagebox.showerror("작성 실패", str(e))
            return
        except Exception as e:
            write_error(traceback.format_exc())
            self.log("※ 오류: " + traceback.format_exc())
            messagebox.showerror("작성 실패", f"예상 못 한 문제가 생겼어요.\n{e}\n\n'오류기록.txt'를 보내주세요.")
            return
        finally:
            self.busy(False)
            self.status("")
            self.master = None
            self.master_key = None
            self.calc_cache.clear()

        self.drafts.pop(self.monday, None)
        t, lines = res["target"], []
        lines.append(f"{res['month'][1]}월 생산목표 / {E.week_label(self.monday)[2]}주차 (W{E.iso_week(self.monday)})")
        for line in E.LINES:
            st = res["stats"][line]
            lines.append(f"{line}: 목표 {fmt(t[line])} / Capa {fmt(st['total_capa'])} "
                         f"(목표대비 {fmt(st['total_capa'] - t[line], sign=True)}) / {fmt(st['hours'])}시간")
        if res.get("report"):
            r = res["report"]
            lines.append(f"이슈 파일 '{r['sheet']}' 시트 작성"
                         + (f" (지난 계획표 {r['last_monday']:%m/%d}주 → 오른쪽으로 옮김)" if r["shifted"] else ""))
        if res.get("master"):
            lines.append("운영계획 파일 반영 (ERP 붙여넣기, R열 계산식, 잔업)")
        if res.get("ratio") and res["ratio"]["added"] and res.get("master"):
            lines.append(f"전체 발주비율에 {len(res['ratio']['added'])}개 품번 추가 (마감시트 값, 연두색)")
        if res.get("soj"):
            s = res["soj"]
            lines.append(f"소진율 {s['week']} [{s['prev']:%m/%d} ~ {s['base']:%m/%d}]: "
                         f"입고 {s['incoming_parts']}개 품번 {fmt(s['incoming_qty'])}개 반영")
        lines.append(f"작성결과 폴더: {res['out_dir']}")
        for s in lines:
            self.log(s)
        for w in res["warnings"]:
            self.log("  ※ " + w)
        # 다음 주에는 방금 작성한 파일(작성결과 안)에서 이어서 쓰도록 경로를 바꿔둠
        if res.get("report"):
            self.var_report.set(res["report"]["out"])
        if res.get("soj"):
            self.var_soj.set(res["soj"]["out"])
        if res.get("master"):
            self.var_master.set(res["master"])
        self._save_settings()
        self.ensure_master(quiet=True)
        self.refresh_buttons()
        done_msg = "작성 완료 – 결과는 작성결과 폴더에 있어요"
        if res["warnings"]:
            done_msg += f" (확인할 내용 {len(res['warnings'])}건은 '기록'에)"
        self.status(done_msg)


def main():
    if sys.platform.startswith("win"):
        try:  # 화면 글씨 흐릿함 방지
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    style = ttk.Style()
    if "vista" in style.theme_names():
        style.theme_use("vista")
    style.configure(".", font=FONT)
    style.configure("TLabelframe.Label", font=FONT_B)
    App(root)
    root.minsize(1000, 640)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        write_error(traceback.format_exc())
        raise
