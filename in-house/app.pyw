"""Windows + Microsoft Excel + pywin32. 원본을 복사한 뒤 사본만 처리."""
import os,sys,threading,queue,traceback,tempfile,uuid,time
from pathlib import Path
from collections import Counter
import tkinter as tk
from tkinter import ttk,filedialog,messagebox
from core import calculate,target_rows,error,groups,sort_mapping,completion_actions,cumulative_shortage
from shortage_format import repair, verify
import snorlax_skin
from row_sort import reorder

SHEET='★생산계획★'
def matrix(value, cols):
    return [list(row)+[None]*max(0,cols-len(row)) for row in value]
def rows_of(sheet,cols):
    end=sheet.UsedRange.Row+sheet.UsedRange.Rows.Count-1
    return matrix(sheet.Range(sheet.Cells(1,1),sheet.Cells(end,cols)).Value2,cols)
def rgb_yellow(color):
    if not isinstance(color,(int,float)):return False
    color=int(color);r=color&255;g=(color>>8)&255;b=(color>>16)&255
    return r>=220 and g>=180 and b<=210 and min(r,g)-b>=25
def first_yellow(sheet,r):
    # DisplayFormat은 기존 조건부 서식의 실제 표시색을 반환한다.
    for c in range(11,22):
        cell=sheet.Cells(r+1,c)
        if cell.FormatConditions.Count and rgb_yellow(cell.DisplayFormat.Interior.Color):
            date=sheet.Cells(5,c).Value2
            return float(date) if isinstance(date,(int,float)) else float(c)
    return float('inf')

def process(plan_path,s2_path,out_path,log):
    import pythoncom
    import win32com.client
    started=time.perf_counter()
    pythoncom.CoInitialize()
    excel=None;wb=None;source=None;temporary=None;temp_path=None
    try:
        plan_path=Path(plan_path).resolve();s2_path=Path(s2_path).resolve();out_path=Path(out_path).resolve()
        if out_path in (plan_path,s2_path):raise ValueError('원본과 다른 결과 파일명을 지정해 주세요.')
        if plan_path==s2_path:raise ValueError('S2 파일과 사내생산계획 파일을 각각 선택해 주세요.')
        if out_path.suffix.lower()!=plan_path.suffix.lower():raise ValueError('결과 파일 확장자는 생산계획 원본과 같아야 합니다.')
        if out_path.exists():raise ValueError('같은 이름의 결과 파일이 있습니다. 다른 이름을 선택해 주세요.')
        excel=win32com.client.DispatchEx('Excel.Application')
        excel.Visible=False;excel.DisplayAlerts=False;excel.ScreenUpdating=False
        excel.EnableEvents=False;excel.AutomationSecurity=3;excel.AskToUpdateLinks=False
        source=excel.Workbooks.Open(str(s2_path),UpdateLinks=0,ReadOnly=True,AddToMru=False)
        candidates=[];completion=None
        for i in range(1,source.Worksheets.Count+1):
            sh=source.Worksheets(i)
            if str(sh.Name).strip().lower()=='sheet1':
                completion=rows_of(sh,11)
                if str(completion[0][1]).strip().upper()!='PART NO' or str(completion[0][6]).strip()!='완료량':
                    raise ValueError('Sheet1 B열 PART NO / G열 완료량 제목을 확인해 주세요.')
            elif str(sh.Cells(1,5).Value2).strip().upper()=='P/NO':candidates.append(sh)
        if len(candidates)!=1:raise ValueError('E1이 P/NO인 S2 시트가 하나여야 합니다.')
        s2=rows_of(candidates[0],25)
        source.Close(False);source=None
        wb=excel.Workbooks.Open(str(plan_path),UpdateLinks=0,ReadOnly=True,AddToMru=False)
        # 사용자 원본에는 쓰지 않는다. 최종 저장도 임시 사본 검증 후 수행한다.
        fd,temp_path=tempfile.mkstemp(prefix='production_',suffix=plan_path.suffix,dir=str(out_path.parent));os.close(fd);os.unlink(temp_path)
        wb.SaveCopyAs(temp_path);wb.Close(False)
        wb=excel.Workbooks.Open(temp_path,UpdateLinks=0,ReadOnly=False,AddToMru=False)
        sheet=wb.Worksheets(SHEET)
        if sheet.ProtectContents:raise ValueError('생산계획 시트가 보호되어 있습니다. 담당자가 편집을 허용한 파일을 사용해 주세요.')
        ncols=max(74,sheet.UsedRange.Column+sheet.UsedRange.Columns.Count-1)
        before=rows_of(sheet,ncols);targets=target_rows(before)
        if not targets:raise ValueError('D열에서 생산계획 품번을 찾지 못했습니다.')
        original_errors={r for r in targets if any(error(v) for v in before[r])}
        original_formula=sheet.Range(sheet.Cells(1,1),sheet.Cells(len(before),ncols)).FormulaR1C1
        shortage_color=65535
        for r in targets:
            found=False
            for c in range(11,22):
                cell=sheet.Cells(r+1,c)
                for k in range(1,cell.FormatConditions.Count+1):
                    color=cell.FormatConditions(k).Interior.Color
                    if rgb_yellow(color):
                        shortage_color=int(color);found=True;break
                if found:break
            if found:break
        updates,audit=calculate(before,s2)
        excel.Calculation=-4135
        for r,value in updates.items():sheet.Cells(r+1,9).Value2=value
        sheet.Calculate()
        current=rows_of(sheet,ncols)
        fixed=original_errors|{r for r in targets if any(error(v) for v in current[r])}
        keys={r:cumulative_shortage(current[r]) for r in targets if r not in fixed}
        mapping=sort_mapping(current,keys,fixed)
        log('재고 처리: '+', '.join(f'{k} {v}건' for k,v in Counter(a[2] for a in audit).items()))
        log(f'구역 {len(groups(current))}개 / 오류 고정 {len(fixed)}행 / 이동 {sum(k!=v for k,v in mapping.items())}행')
        sheet_names=[wb.Worksheets(i).Name for i in range(1,wb.Worksheets.Count+1)]
        reorder(sheet,current,ncols,mapping,log)
        sheet.Calculate()
        after=rows_of(sheet,ncols)
        for dst,src in mapping.items():
            if after[dst][3]!=current[src][3] or after[dst][8]!=current[src][8]:
                raise RuntimeError(f'{dst+1}행 품번/재고 검증에 실패했습니다. 결과는 저장하지 않았습니다.')
        for r in fixed:
            if mapping.get(r,r)!=r:raise RuntimeError('오류 행 위치 검증 실패')
            for c,v in enumerate(before[r]):
                if error(v) and after[r][c]!=v:raise RuntimeError(f'{r+1}행 오류값이 변경되어 저장을 중단했습니다.')
        for group in groups(after):
            actual=[cumulative_shortage(after[r]) for r in group if r not in fixed]
            if actual!=sorted(actual):raise RuntimeError('기존 조건부 서식의 표시 날짜와 정렬 순서가 일치하지 않아 저장을 중단했습니다.')
        if [wb.Worksheets(i).Name for i in range(1,wb.Worksheets.Count+1)]!=sheet_names:raise RuntimeError('원본 시트 구성 검증 실패')
        delete=[]
        if completion is not None:
            delete,remaining,review,matched=completion_actions(after,completion)
            for r,value in remaining.items():sheet.Cells(r+1,6).Value2=value
            for r in sorted(delete,reverse=True):sheet.Rows(r+1).Delete()
            sheet.Calculate()
            final=rows_of(sheet,ncols)
            for r in target_rows(after):
                if r in delete:continue
                dest=r-sum(x<r for x in delete)
                if final[dest][3]!=after[r][3] or final[dest][5]!=remaining.get(r,after[r][5]):
                    raise RuntimeError('완료량 차감 후 품번/잔량 검증 실패')
            log(f'Sheet1 최신 날짜 적용: 완료 행 삭제 {len(delete)}건 / F열 잔량 변경 {len(remaining)}건')
            for r,key,reason in review:log(f'확인 필요(정렬 후 {r+1}행) {key}: {reason}')
        else:log('Sheet1이 없어 완료량 차감 단계는 생략했습니다.')
        final=rows_of(sheet,ncols)
        final_fixed={r-sum(d<r for d in delete) for r in fixed if r not in delete}
        log('노란색 서식 정리 중: 행 단위로 통합합니다.')
        repair(sheet,final,color=shortage_color,skip=final_fixed)
        excel.Calculation=-4105
        sheet.Calculate()
        verify(sheet,rows_of(sheet,ncols),skip=final_fixed)
        log('날짜 K:U 전체 셀: 부족일부터 끝까지 노란색 표시 검증 완료')
        sheet.Activate()
        wb.Save();wb.Close(False);wb=None
        # 다른 파일이 뒤늦게 생성되었어도 덮어쓰지 않는다 (Windows rename).
        os.rename(temp_path,out_path);temp_path=None
        unmatched=[f'{r+1}행 {pn}' for r,pn,status,v in audit if status in ('매칭 불명확','S2 재고 오류')]
        if unmatched:log('기존 I열 유지: '+', '.join(unmatched))
        log(f'총 처리 시간: {time.perf_counter()-started:.1f}초')
        log('완료: '+str(out_path))
    finally:
        for obj in (source,wb):
            if obj is not None:
                try:obj.Close(False)
                except Exception:pass
        if excel is not None:
            try:excel.Quit()
            except Exception:pass
        if temp_path:
            try:os.unlink(temp_path)
            except OSError:pass
        pythoncom.CoUninitialize()

class App(tk.Tk):
    def __init__(self):
        super().__init__();self.title('잠만보 · 사내생산계획 v4.1 복사오류개선');self.geometry('860x790');self.minsize(820,740)
        snorlax_skin.setup(self)
        self.events=queue.Queue();self.pathvars=[tk.StringVar() for _ in range(3)]
        box=ttk.Frame(self,padding=20);box.pack(fill='both',expand=True)
        snorlax_skin.header(box)
        ttk.Label(box,text='S2와 생산계획 선택 → 결과 위치 선택 → 작성 시작').pack(anchor='w',pady=(0,18))
        for i,label in enumerate(['① WWDD-S2 파일','② 사내생산계획 원본','③ 결과 파일']):
            ttk.Label(box,text=label).pack(anchor='w');row=ttk.Frame(box);row.pack(fill='x',pady=(4,12))
            ttk.Entry(row,textvariable=self.pathvars[i]).pack(side='left',fill='x',expand=True)
            ttk.Button(row,text='선택',command=lambda n=i:self.choose(n)).pack(side='left',padx=(8,0))
        ttk.Label(box,text='원본 서식 유지 · 재고/정렬 · 오류 행 유지 · Sheet1 완료량 차감').pack(anchor='w',pady=6)
        self.runbtn=ttk.Button(box,text='생산계획 작성 시작',style='Run.TButton',command=self.start);self.runbtn.pack(fill='x',pady=8)
        self.progress=ttk.Progressbar(box,mode='indeterminate');self.progress.pack(fill='x')
        self.logbox=tk.Text(box,height=8,wrap='word',font=('맑은 고딕',10),bg='#FFFFFF',fg='#203C49',relief='flat',padx=14,pady=12,insertbackground='#203C49');self.logbox.pack(fill='both',expand=True,pady=(10,0))
        self.busy=False;self.protocol('WM_DELETE_WINDOW',self.close);self.after(100,self.poll)
    def choose(self,n):
        if self.busy:return
        if n==2:
            suffix=Path(self.pathvars[1].get()).suffix or '.xls'
            value=filedialog.asksaveasfilename(title='새 결과 파일',defaultextension=suffix,filetypes=[('Excel','*'+suffix)])
        else:value=filedialog.askopenfilename(title='S2 선택' if n==0 else '사내생산계획 선택',filetypes=[('Excel','*.xls *.xlsx *.xlsm')])
        if value:
            self.pathvars[n].set(value)
            if n==1:
                p=Path(value);self.pathvars[2].set(str(p.with_name(p.stem+'_작성완료'+p.suffix)))
    def start(self):
        s2,plan,out=[v.get().strip() for v in self.pathvars]
        if not all((s2,plan,out)):messagebox.showinfo('파일 선택','세 항목을 모두 선택해 주세요.');return
        if not Path(s2).is_file() or not Path(plan).is_file():messagebox.showerror('파일 확인','입력 파일을 찾을 수 없습니다.');return
        self.busy=True;self.runbtn.state(['disabled']);self.progress.start();self.logbox.delete('1.0','end')
        self.events.put(('log','Excel로 파일을 확인하고 있습니다. 완료될 때까지 기다려 주세요.'))
        def worker():
            try:process(plan,s2,out,lambda s:self.events.put(('log',s)));self.events.put(('done',out))
            except ImportError:self.events.put(('error','필수 구성요소가 없습니다. 설치 안내를 확인해 주세요. 실행 파일 제작 시 pywin32를 포함해야 합니다.'))
            except Exception as exc:self.events.put(('error',str(exc)))
        threading.Thread(target=worker,daemon=False).start()
    def poll(self):
        try:
            while True:
                kind,msg=self.events.get_nowait()
                if kind=='log':self.logbox.insert('end',msg+'\n');self.logbox.see('end')
                else:
                    self.busy=False;self.runbtn.state(['!disabled']);self.progress.stop()
                    if kind=='done':messagebox.showinfo('작성 완료','저장했습니다.\n'+msg)
                    else:self.logbox.insert('end','중단: '+msg+'\n');messagebox.showerror('작업 중단',msg)
        except queue.Empty:pass
        self.after(150,self.poll)
    def close(self):
        if self.busy:messagebox.showinfo('처리 중','파일 보호를 위해 작업이 끝난 후 종료해 주세요.')
        else:self.destroy()
if __name__=='__main__':App().mainloop()
