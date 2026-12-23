import json
import os
import queue
import threading
import traceback
import uuid
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from core import fill_model_details, build_rows, enrich_model, formulas, number_format

BASE = Path(__file__).resolve().parent
DEFAULT_SOURCE = BASE / '물동 원본파일(발주비율)★.xlsx'
from closing import read_closings

from reference_path import load_inputs, save_inputs, find_closing_dir, closing_files, startup_paths
from core import rate_differences, apply_selected
from weekly_input import find_sheet, import_plan
from review import review_rates


class Cancelled(Exception):
    pass


def automate(source, destination, target_name, reference, log, plan='', review=None, files=()):
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        raise RuntimeError('pywin32가 필요합니다. 최초설치.bat를 실행하거나\n명령 프롬프트에서 python -m pip install pywin32 를 실행하세요.')
    source, destination = Path(source).resolve(), Path(destination).resolve()
    if source == destination:
        raise ValueError('원본 양식과 결과 파일 경로는 달라야 합니다.')
    if destination.exists():
        raise ValueError('결과 파일이 이미 있습니다. 다른 이름을 선택하세요.')
    if not source.is_file():
        raise ValueError('원본 양식을 찾을 수 없습니다.')
    paths = [Path(p).resolve() for p in files] or closing_files(reference)
    if not paths:
        raise ValueError('최근 14일 내 마감 파일이 없습니다. [파일 지정]에서 담당자 파일을 선택하세요.')
    if any(p in (source,destination) or not p.is_file() for p in paths):
        raise ValueError('마감 파일 경로를 확인하세요.')
    if plan:
        plan = Path(plan).resolve()
        if not plan.is_file() or plan in (source, destination, *paths):
            raise ValueError('원본 계획서는 별도 파일을 선택하세요. 양식에 포함된 경우 비워두세요.')
    destination.parent.mkdir(parents=True, exist_ok=True)
    config = json.loads((BASE / '설정.json').read_text(encoding='utf-8-sig'))
    temporary = destination.parent / ('물동_임시_' + uuid.uuid4().hex + '.xlsx')
    excel = book = check = None
    pythoncom.CoInitialize()
    try:
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        log('Excel에서 원본 양식을 읽는 중…')
        book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True)
        raw_sheet = find_sheet(book, 'Week_Plan_List')
        model_sheet = find_sheet(book, 'MODEL')
        if target_name.strip():
            target = find_sheet(book, target_name.strip())
        else:
            candidates = [s for s in book.Worksheets if '세탁기물동' in s.Name.replace(' ', '')]
            if len(candidates) != 1:
                raise ValueError('작성 대상 시트를 하나로 찾을 수 없습니다. 화면에서 시트명을 입력하세요.')
            target = candidates[0]
        if target.Name in (raw_sheet.Name, model_sheet.Name) or target.ProtectContents:
            raise ValueError('작성 대상 시트가 올바르지 않거나 보호되어 있습니다.')
        resolved_target_name = target.Name
        imported = None
        if plan:
            imported = import_plan(excel, plan, raw_sheet)
            log(f'원본 계획서 {len(imported)-2}행 적용: {plan}')
        last_raw = raw_sheet.Cells(raw_sheet.Rows.Count, 2).End(-4162).Row
        last_model = model_sheet.Cells(model_sheet.Rows.Count, 1).End(-4162).Row
        if last_raw < 3:
            raise ValueError('원본 시트에 데이터가 없습니다.')
        raw = raw_sheet.Range(f'A3:R{last_raw}').Value2
        models = model_sheet.Range(f'A2:G{last_model}').Value2 if last_model >= 2 else ()
        reference_rows, closing_warnings = read_closings(excel, paths, raw, log)
        overrides = config.get('발주비율_우선적용', {'EAQ61400805': 2})
        excluded = config.get('제외품번')
        original_models = models
        models, changes, ratio_warnings = enrich_model(raw, models, reference_rows, overrides, excluded)
        differences = rate_differences(raw, original_models, reference_rows, overrides, excluded)
        if differences and review:
            selected = review(differences)
            if selected is None:
                raise Cancelled()
            changes.extend(apply_selected(models, differences, selected))
            for p, (old, new) in differences.items():
                log(f'{p}: 기존 {old*100:.10g}% / 참고 {new*100:.10g}% → ' +
                    ('마감 비율 적용' if p in selected else '기존 유지'))
        edits, detail_warnings = fill_model_details(raw, models, original_models, changes, excluded)
        for idx, col, value in edits:
            model_sheet.Range(f"{col}{idx}").Value2 = value
        rows, warnings = build_rows(raw, models, overrides, excluded)
        warnings = closing_warnings + ratio_warnings + detail_warnings + warnings
        for index, part_no, ratio, added in changes:
            if added:
                model_sheet.Range(f'A{index}').Value2 = part_no
            model_sheet.Range(f'D{index}').Value2 = ratio
            log(f'발주비율 보완: {part_no} → {ratio:.8g} ({"MODEL 신규 등록" if added else "MODEL 반영"})')
        log(f'MODEL 발주비율 {len({p for _, p, _, _ in changes})}개 품번 보완')
        log(f'{len(rows)}개 품번 집계 완료. EAQ61400805 발주비율: 2 (200%).')
        count = len(rows)
        old_last = target.UsedRange.Row + target.UsedRange.Rows.Count - 1
        target.Range(f'A2:O{max(old_last, count+1)}').ClearContents()
        target.Range(f'A2:O{count+1}').Value2 = tuple(tuple(r) for r in rows)
        weighted, comparison = formulas(count)
        target.Range(f'I2:K{count+1}').Formula = weighted
        target.Range(f'O2:O{count+1}').Formula = comparison
        # 기존 양식에서 0을 '-'로 표시하던 숫자 서식을 변경한다.
        target.Range(f'D2:K{count+1}').NumberFormat = '#,##0'
        for row_index, row in enumerate(rows, 2):
            # 발주비율 D열은 소수를 유지하고 E~K열은 정수로 반올림 표시한다.
            fmt = number_format(row[3])
            if fmt != '#,##0':
                target.Range(f'D{row_index}').NumberFormat = fmt
        target.Range(f'O2:O{count+1}').NumberFormat = '0%;-0%;0'
        target.Activate()
        excel.Goto(target.Range('A2'), True)
        excel.ActiveWindow.ScrollRow = 2
        excel.ActiveWindow.ScrollColumn = 1
        # Excel이 지원하는 재계산 메서드로 저장 전 수식 결과를 갱신한다.
        excel.CalculateFullRebuild()
        log('Excel 형식으로 저장하고 다시 열어 검증하는 중…')
        book.SaveAs(str(temporary), FileFormat=51)
        book.Close(SaveChanges=False)
        book = None
        check = excel.Workbooks.Open(str(temporary), UpdateLinks=0, ReadOnly=True)
        saved = find_sheet(check, resolved_target_name)
        if imported:
            weekly = find_sheet(check, 'Week_Plan_List')
            if weekly.Cells(weekly.Rows.Count, 2).End(-4162).Row != len(imported) or weekly.Range(f'B3:E{len(imported)}').Value2 != tuple(r[1:5] for r in imported[2:]):
                raise RuntimeError('저장 후 원본 계획서 품번과 수량 검증에 실패했습니다.')
        saved_model = find_sheet(check, 'MODEL')
        for index, part_no, ratio, _ in changes:
            if str(saved_model.Range(f'A{index}').Value2).strip().upper() != part_no or saved_model.Range(f'D{index}').Value2 != ratio:
                raise RuntimeError(f'{part_no}: 저장 후 MODEL 발주비율 검증에 실패했습니다.')
        for idx, col, value in edits:
            if saved_model.Range(f"{col}{idx}").Value2 != value:
                raise RuntimeError(f"저장 후 MODEL {col}{idx} 값 확인 실패")
        actual = saved.Range(f'A2:H{count+1}').Value2
        for expected, got in zip(rows, actual):
            if got[0] != expected[0] or any(abs(float(got[j] or 0)-float(expected[j] or 0)) > 1e-8 for j in (3,4,5,6)) or got[7] != 0:
                raise RuntimeError('저장 후 데이터 검증에 실패했습니다. 결과를 전달하지 않았습니다.')
        for expected, got in zip(rows, saved.Range(f'I2:K{count+1}').Value2):
            if any(not isinstance(v, (int, float)) or abs(v - expected[j] * expected[3]) > 1e-8 * max(1, abs(v)) for j, v in zip((4, 5, 6), got)):
                raise RuntimeError(f'{expected[0]}: 저장 후 발주비율 적용 물동 검증에 실패했습니다.')
        if saved.Range('I2').Formula != weighted[0][0] or saved.Range('O2').Formula != comparison[0][0]:
            raise RuntimeError('저장 후 수식 검증에 실패했습니다.')
        check.Close(SaveChanges=False)
        check = None
        if destination.exists():
            raise ValueError('저장 도중 같은 이름의 파일이 생성됐습니다. 다른 이름으로 다시 실행하세요.')
        os.rename(temporary, destination)
        try:
            save_inputs(source=str(source), folder=str(reference), plan=str(plan))
        except OSError:
            log('파일 경로를 기억하지 못했습니다. 다음 실행 시 다시 선택하세요.')
        for warning in warnings:
            log('확인: ' + warning)
        log('표 안의 공란은 숫자 0으로 표시했습니다. O열은 비교할 H값이 0이면 0입니다.')
        log('완료: ' + str(destination))
        return len(rows), warnings
    finally:
        for item in (check, book):
            if item is not None:
                try: item.Close(SaveChanges=False)
                except Exception: pass
        if excel is not None:
            try: excel.Quit()
            except Exception: pass
        pythoncom.CoUninitialize()
        if temporary.exists():
            try: temporary.unlink()
            except OSError: pass

class App:
    def __init__(self, root):
        self.root, self.events, self.busy = root, queue.Queue(), False
        root.title('세탁기 물동 자동작성')
        root.geometry('820x695')
        root.minsize(680, 585)
        self.source, self.output, self.target = tk.StringVar(), tk.StringVar(), tk.StringVar()
        saved = load_inputs()
        self.reference = tk.StringVar(value=saved.get('folder') or find_closing_dir() or '')
        self.files = ()
        source, plan = startup_paths(DEFAULT_SOURCE, saved)
        self.plan = tk.StringVar(value=plan)
        self.review = tk.BooleanVar(value=True)
        if source.is_file():
            self.set_source(source)
        frame = ttk.Frame(root, padding=20)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='세탁기 물동 자동작성', font=('맑은 고딕', 17, 'bold')).pack(anchor='w')
        ttk.Label(frame, text='다운로드 폴더에서 양식과 Week_Plan_List.xls를 먼저 찾습니다. 작성 전 경로를 확인하세요.').pack(anchor='w', pady=(4,15))
        for label, var, command in [('원본 양식',self.source,self.pick_source),('원본 계획서 (선택 · 비워두면 원본 양식의 Week_Plan_List 사용)',self.plan,self.pick_plan),('네이트온 받은 파일 폴더 · 최근 14일 내 담당자별 최신 마감 파일',self.reference,self.pick_reference),('결과 파일',self.output,self.pick_output)]:
            ttk.Label(frame,text=label).pack(anchor='w')
            line=ttk.Frame(frame);line.pack(fill='x',pady=(3,10))
            ttk.Entry(line,textvariable=var).pack(side='left',fill='x',expand=True)
            ttk.Button(line,text='선택',command=command).pack(side='left',padx=(8,0))
            if var is self.reference:
                self.manual = ttk.Button(line,text='파일 지정',command=self.pick_files)
                self.manual.pack(side='left',padx=(5,0))
                self.reference.trace_add('write',self.clear_files)
            if var is self.plan:
                ttk.Button(line,text='비우기',command=lambda:self.plan.set('')).pack(side='left')
        ttk.Checkbutton(frame, text='기존 발주비율과 마감 비율이 다르면 선택 창 표시 (해제 시 기존 유지)', variable=self.review).pack(anchor='w',pady=(0,8))
        ttk.Label(frame,text='작성 시트명 (공란이면 세탁기물동 시트를 자동으로 찾음)').pack(anchor='w')
        ttk.Entry(frame,textvariable=self.target).pack(fill='x',pady=(3,10))
        ttk.Label(frame,text='EAQ61400805 = 200% 적용 · 원본 유지 · 공란은 0 표시',foreground='#38547A').pack(anchor='w')
        self.run=ttk.Button(frame,text='물동 작성',command=self.start);self.run.pack(fill='x',pady=12)
        self.progress=ttk.Progressbar(frame,mode='indeterminate');self.progress.pack(fill='x')
        self.log=tk.Text(frame,height=10,wrap='word',font=('맑은 고딕',10));self.log.pack(fill='both',expand=True,pady=(10,0))
        root.protocol('WM_DELETE_WINDOW',self.close)
        root.after(100,self.poll)

    def pick_source(self):
        if self.busy:return
        path=filedialog.askopenfilename(filetypes=[('Excel 파일','*.xlsx *.xls'),('모든 파일','*.*')])
        if path:
            self.set_source(Path(path))
    def set_source(self, p):
        self.source.set(str(p))
        self.output.set(str(p.with_name(p.stem+'_자동작성_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.xlsx')))
    def pick_plan(self):
        if self.busy:return
        path=filedialog.askopenfilename(filetypes=[('Excel 파일','*.xlsx *.xls')])
        if path:self.plan.set(path)

    def pick_reference(self):
        if self.busy:return
        path=filedialog.askdirectory(title='네이트온 받은 파일 폴더 선택')
        if path:self.reference.set(path)

    def clear_files(self, *_):
        self.files = ()
        self.manual.config(text='파일 지정')

    def pick_files(self):
        if self.busy:return
        paths=filedialog.askopenfilenames(title='이번 작성에 사용할 마감 파일을 모두 선택하세요',
            initialdir=self.reference.get(), filetypes=[('Excel 파일','*.xlsx *.xls *.xlsm')])
        if paths:
            self.reference.set(str(Path(paths[0]).parent))
            self.files = paths
            self.manual.config(text=f'{len(paths)}개 지정')

    def pick_output(self):
        if self.busy:return
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel 파일','*.xlsx')],initialfile=Path(self.output.get()).name)
        if path:self.output.set(path)
    def start(self):
        if not self.source.get() or not self.output.get():
            messagebox.showinfo('파일 선택','원본 양식과 결과 파일을 선택하세요.');return
        files = self.files
        if not files and (not self.reference.get().strip() or not Path(self.reference.get()).is_dir()):
            messagebox.showinfo('마감시트', '네이트온 받은 파일 폴더 또는 마감 파일을 지정하세요.')
            return
        args=(self.source.get(),self.output.get(),self.target.get(),self.reference.get())
        plan = self.plan.get().strip()
        def request_review(differences):
            reply = queue.Queue()
            self.events.put(('review', (differences, reply)))
            return reply.get()
        review = request_review if self.review.get() else None
        self.busy=True;self.run.config(state='disabled');self.progress.start(15)
        self.log.delete('1.0','end')
        def worker():
            try:
                n,w=automate(*args,lambda text:self.events.put(('log',text)), plan, review, files)
                self.events.put(('done',(n,len(w))))
            except Cancelled:
                self.events.put(('cancel',None))
            except Exception as exc:
                error=traceback.format_exc()
                try:(BASE/'오류기록.txt').write_text(error,encoding='utf-8')
                except OSError:pass
                self.events.put(('error',str(exc)))
        threading.Thread(target=worker,daemon=True).start()
    def poll(self):
        while not self.events.empty():
            kind,value=self.events.get()
            if kind=='review':
                try:
                    review_rates(self.root, *value)
                except Exception:
                    value[1].put(None)
                    messagebox.showerror('비율 확인 실패','변경 확인 창을 열 수 없어 작성을 취소합니다.')
            elif kind=='log':self.log.insert('end',value+'\n');self.log.see('end')
            else:
                self.busy=False;self.run.config(state='normal');self.progress.stop()
                if kind=='cancel':self.log.insert('end','작성을 취소했습니다.\n')
                elif kind=='error':messagebox.showerror('작성 실패',value+'\n\n자세한 내용은 오류기록.txt를 확인하세요.')
                else:
                    self.clear_files()
                    messagebox.showinfo('작성 완료',f'{value[0]}개 품번 작성 완료.\n확인 사항 {value[1]}건은 화면 아래에 표시됩니다.')
        self.root.after(100,self.poll)
    def close(self):
        if self.busy:messagebox.showinfo('작성 중','저장이 끝난 뒤 창을 닫아주세요.')
        else:self.root.destroy()

def main():
    root=tk.Tk();App(root);root.mainloop()

if __name__=='__main__':main()
