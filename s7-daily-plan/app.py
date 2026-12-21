import json
import os
import queue
import re
import threading
import stop_flag
import traceback
from datetime import date,datetime,timedelta
from pathlib import Path
import tkinter as tk
from tkinter import ttk,filedialog,messagebox

from path_auto import clean, discover, file_date, discover_sources

ROOT=Path(__file__).resolve().parent

class App:
    def __init__(self,root):
        self.root=root;self.events=queue.Queue();self.running=False
        root.title('S7 계획작성 · 꼬부기 v1.0.66');root.geometry('920x820');root.minsize(880,800)
        self.apply_theme()
        root.protocol('WM_DELETE_WINDOW',self.close)
        try:
            self.config=json.loads((ROOT/'설정.json').read_text(encoding='utf-8'))
        except Exception as exc:
            raise ValueError('설정.json을 읽지 못했습니다. 원본 압축파일에서 복원하세요.') from exc
        try:
            self.path_settings=json.loads((ROOT/'경로설정.json').read_text(encoding='utf-8'))
            if not isinstance(self.path_settings,dict):self.path_settings={}
        except (OSError,ValueError):self.path_settings={}
        canvas=tk.Canvas(root,highlightthickness=0,bg='#EFF8FB')
        scroll=ttk.Scrollbar(root,orient='vertical',command=canvas.yview)
        scroll.pack(side='right',fill='y');canvas.pack(side='left',fill='both',expand=True)
        canvas.configure(yscrollcommand=scroll.set)
        frame=ttk.Frame(canvas,padding=24)
        window=canvas.create_window((0,0),window=frame,anchor='nw')
        frame.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfigure(window,width=e.width))
        root.bind('<MouseWheel>',lambda e:canvas.yview_scroll(int(-e.delta/120),'units'))
        header=tk.Frame(frame,bg='#D9F2FA',padx=22,pady=12);header.pack(fill='x',pady=(0,18))
        copy=tk.Frame(header,bg='#D9F2FA');copy.pack(side='left',fill='both',expand=True)
        tk.Label(copy,text='S7  /  SQUIRTLE EDITION',bg='#D9F2FA',fg='#27768D',font=('맑은 고딕',10,'bold')).pack(anchor='w')
        tk.Label(copy,text='오늘 계획도, 차근차근.',bg='#D9F2FA',fg='#173E50',font=('맑은 고딕',23,'bold')).pack(anchor='w',pady=(7,3))
        tk.Label(copy,text='후가공 + 계획작성  ·  꼬부기와 함께',bg='#D9F2FA',fg='#35758A',font=('맑은 고딕',11)).pack(anchor='w')
        from squirtle_skin import mascot
        self.mascot=mascot(header)
        self.mascot.pack(side='right',padx=(16,0))
        ttk.Label(frame,text='01   파일 준비',style='Section.TLabel').pack(anchor='w',pady=(0,5))
        ttk.Label(frame,text='마감자료 + 오늘 재고자료를 직접 읽습니다. Sheet1·2·3 복사가 필요 없습니다.').pack(anchor='w',pady=(0,10))
        self.vars={}
        ratio_default=ROOT/'발주비율.xls'
        for name,label,default in [('current','오늘 PLAN_LIST 원본',''),('previous','전날 계획서',''),('closing_direct','마감자료 1 (전날)',''),('closing_other','마감자료 2 (전날)',''),('inventory','재고 PLAN_LIST (오늘)',''),('ratio','발주비율 (.xls)',str(ratio_default)),('output','결과 저장 폴더',str(ROOT/'결과'))]:
            line=ttk.Frame(frame);line.pack(fill='x',pady=4)
            ttk.Label(line,text=label,width=18).pack(side='left')
            v=tk.StringVar(value=self.path_settings.get(name,default) if name in ('ratio','output') else default);self.vars[name]=v
            ttk.Entry(line,textvariable=v).pack(side='left',fill='x',expand=True,padx=6)
            ttk.Button(line,text='선택',command=lambda n=name:self.choose(n)).pack(side='right')
            if name=='output':
                ttk.Button(line,text='결과 폴더 열기',command=self.open_output_folder).pack(side='right',padx=(0,6))
        dates=ttk.Frame(frame);dates.pack(fill='x',pady=12)
        self.today=tk.StringVar(value=date.today().isoformat())
        self.prev=tk.StringVar(value=(date.today()-timedelta(days=1)).isoformat())
        for label,v in [('작성일',self.today),('전날 파일 기준일',self.prev)]:
            ttk.Label(dates,text=label).pack(side='left',padx=5)
            ttk.Entry(dates,textvariable=v,width=14).pack(side='left',padx=5)
        ttk.Button(dates,text='자동 찾기',command=self.auto_find).pack(side='right')
        download_row=ttk.Frame(frame);download_row.pack(fill='x',pady=(0,8))
        self.download_line=tk.StringVar(value='S7')
        self.download_closing=tk.StringVar(value='직거래')
        for label,var,values in [('원본 LINE',self.download_line,('S7','S2')),
                                 ('이세놀행 +',self.download_closing,('직거래','세테'))]:
            ttk.Label(download_row,text=label).pack(side='left',padx=(0,4))
            ttk.Combobox(download_row,textvariable=var,values=values,state='readonly',width=7).pack(side='left',padx=(0,14))
        self.download_button=ttk.Button(download_row,text='ERP·네이트온 자료 받기',command=self.start_download)
        self.download_button.pack(side='left',padx=(0,6))
        ttk.Button(download_row,text='자료 받기 설정',command=self.download_setup).pack(side='left')
        ttk.Label(frame,text='휴무일 (주말은 자동 제외, 공휴일·회사 휴무일을 YYYY-MM-DD로 입력)').pack(anchor='w',pady=(12,3))
        self.holidays=tk.Text(frame,height=3,font=('맑은 고딕',10),bg='#FFFFFF',fg='#173E50',insertbackground='#167C9F',relief='flat',highlightthickness=1,highlightbackground='#BCDCE7',highlightcolor='#258BA9',padx=10,pady=6);self.holidays.pack(fill='x')
        self.holidays.insert('1.0',', '.join(self.config.get('holidays',[])))
        self.checked=tk.BooleanVar(value=False)
        ttk.Checkbutton(frame,text='선행일 계산에 필요한 공휴일·회사 휴무일을 확인했습니다.',variable=self.checked).pack(anchor='w',pady=5)
        ttk.Label(frame,text='기본 D-2 / 지정 9품번 D-3. 추가 예외는 설정.json의 lead_days에서 수정합니다.').pack(anchor='w',pady=4)
        self.combined_button=ttk.Button(frame,text='자료 받기 + 계획작성 한 번에',style='Run.TButton',
                                        command=lambda:self.start_download(and_plan=True))
        self.combined_button.pack(fill='x',pady=(10,0))
        self.button=ttk.Button(frame,text='꼬부기와 계획작성 시작  →',style='Run.TButton',command=self.start);self.button.pack(fill='x',pady=12)
        bar_row=ttk.Frame(frame);bar_row.pack(fill='x')
        self.bar=ttk.Progressbar(bar_row,mode='indeterminate');self.bar.pack(side='left',fill='x',expand=True)
        self.stop_button=ttk.Button(bar_row,text='■ 실행 정지',command=self.request_stop)
        self.stop_button.pack(side='right',padx=(10,0));self.stop_button.state(['disabled'])
        self.mini=None
        self.status=tk.StringVar(value='대기 중 · Excel 데스크톱과 Python/pywin32가 필요합니다.')
        ttk.Label(frame,textvariable=self.status,wraplength=770).pack(anchor='w',pady=10)
        ttk.Button(frame,text='사용 안내 열기',command=lambda:os.startfile(str(ROOT/'사용방법.txt'))).pack(anchor='e')
        self.auto_find()
        root.after(200,self.poll)

    def download_setup(self):
        if self.running:return
        if os.name != 'nt':
            messagebox.showerror('자료 받기 설정','Windows 회사 PC에서 설정하세요.')
            return
        try:
            from daily_download import STEPS, WindowsScreen
            from path_auto import known_folder
            screen=WindowsScreen()
        except ImportError:
            messagebox.showerror('설치 필요','설치.py를 실행한 뒤 다시 열어 주세요.')
            return
        dialog=tk.Toplevel(self.root)
        dialog.title('자료 받기 설정')
        config=self.path_settings.get('download',{})
        legacy=tk.BooleanVar(value=config.get('erp_mode')=='coordinates')
        ttk.Label(dialog,text='평소 쓰는 Edge에서 ERP에 로그인해 두면, 그 창의 메뉴·버튼을 이름으로 찾아 누릅니다. '
                  '화면 좌표를 쓰지 않으므로 모니터·해상도·창 크기·PC가 달라도 됩니다. '
                  '아래 항목은 자동으로 못 찾을 때만 등록하세요 (등록 결과 ERP요소.json은 다른 PC에 복사해 사용 가능).',
                  wraplength=510).pack(anchor='w',padx=12,pady=5)
        from erp_uia import load_elements, save_elements, describe_at_cursor, STEP_LABELS, element_summary
        elements=load_elements()
        points={step:point for step,point in config.get('points',{}).items() if step in STEPS}
        title=tk.StringVar(value=config.get('erp_title',''))
        folder=tk.StringVar(value=config.get('downloads') or str(known_folder('Downloads')))
        nate_folder=tk.StringVar(value=config.get('nate_downloads',''))
        instruction=tk.StringVar(value='등록을 누른 뒤 8초 안에 Edge의 ERP 화면에서 해당 메뉴·버튼 글자 위에 마우스를 올려 두세요.')
        for label,var in [('Edge 다운로드 폴더',folder),('네이트온 기본 저장 폴더 (선택)',nate_folder),
                          ('ERP 창 제목에 포함된 문구 (선택 · Edge 창이 여러 개일 때)',title)]:
            ttk.Label(dialog,text=label).pack(anchor='w',padx=12)
            ttk.Entry(dialog,textvariable=var,width=66).pack(fill='x',padx=12,pady=(2,7))
        ttk.Label(dialog,textvariable=instruction,wraplength=510).pack(fill='x',padx=12,pady=5)
        ttk.Checkbutton(dialog,text='기존 좌표 방식 사용 (권장하지 않음 · 이 PC에서만 동작)',variable=legacy,
                        command=lambda:refresh()).pack(anchor='w',padx=12)
        rows=ttk.Frame(dialog);rows.pack(fill='x',padx=12)
        buttons={}
        def registered(step):
            return step in (points if legacy.get() else elements)
        def refresh():
            for step,button in buttons.items():
                button.configure(text='등록됨 · 다시 등록' if registered(step) else ('등록' if legacy.get() else '등록 (필요할 때만)'))
        def arm(step):
            handles=None
            if legacy.get():
                handles=screen.windows(title.get().strip()) if title.get().strip() else []
                if len(handles)!=1:
                    instruction.set('좌표 방식은 ERP 창을 하나로 특정할 수 있는 제목 문구가 필요합니다.')
                    return
            for item in buttons.values():item.state(['disabled'])
            instruction.set(f'8초 안에 ERP의 {STEP_LABELS.get(step,STEPS[step])} 위에 마우스를 올려 주세요.')
            def capture():
                try:
                    if legacy.get():
                        points[step]=screen.capture_point(handles[0])
                        instruction.set(f'등록됨 · {STEPS[step]}')
                    else:
                        elements[step]=describe_at_cursor()
                        instruction.set(f'등록됨 · {STEP_LABELS[step]} → {element_summary(elements[step])}')
                except Exception as exc:
                    instruction.set(str(exc) or type(exc).__name__)
                finally:
                    for item in buttons.values():item.state(['!disabled'])
                    refresh()
            dialog.after(8000,capture)
        for step,label in STEPS.items():
            row=ttk.Frame(rows);row.pack(fill='x')
            ttk.Label(row,text=label).pack(side='left')
            button=ttk.Button(row,command=lambda k=step:arm(k))
            button.pack(side='right')
            buttons[step]=button
        refresh()
        def save():
            if not Path(folder.get()).is_dir():
                instruction.set('Edge 다운로드 폴더 경로를 확인하세요.')
                return
            if legacy.get() and not title.get().strip():
                instruction.set('좌표 방식은 ERP 창 제목 문구가 필요합니다.')
                return
            nate_path=clean(nate_folder.get())
            if nate_path and not Path(nate_path).is_dir():
                instruction.set('네이트온 기본 저장 폴더 경로를 확인하세요.')
                return
            if elements:
                try:save_elements(elements)
                except OSError as exc:
                    instruction.set('ERP요소.json 저장 실패: '+str(exc));return
            self.path_settings['download']={'erp_title':title.get().strip(),'downloads':folder.get(),
                                            'nate_downloads':nate_path,'points':points,
                                            'erp_mode':'coordinates' if legacy.get() else 'elements'}
            self.remember_paths()
            dialog.destroy()
        ttk.Button(dialog,text='설정 저장',command=save).pack(anchor='e',padx=12,pady=8)

    def start_download(self,and_plan=False):
        if self.running:return
        try:
            from daily_download import STEPS
            today=date.fromisoformat(self.today.get())
            config=self.path_settings.get('download',{})
            if os.name!='nt':
                raise ValueError('ERP·네이트온 자동 다운로드는 Windows 회사 PC에서 실행하세요.')
            if config.get('erp_mode')=='coordinates':
                if not config.get('erp_title'):
                    raise ValueError('자료 받기 설정에서 ERP 창 제목을 먼저 등록하세요.')
                missing=[label for step,label in STEPS.items() if step not in config.get('points',{})]
                if missing:
                    raise ValueError('자료 받기 설정에서 아래 위치를 등록하세요.\n'+'\n'.join(missing))
            plan=self.prepare_plan(today) if and_plan else None
            holidays=self.read_holidays()
        except ImportError:
            messagebox.showerror('최초 설치 필요','설치.py를 실행해 pywin32를 설치한 후 다시 실행하세요.')
            return
        except ValueError as exc:
            messagebox.showerror('자료 받기 확인',str(exc))
            return
        line=self.download_line.get()
        second=self.download_closing.get()
        self.set_busy(True)
        self.status.set('자료 받기 실행 중 · 평소 쓰는 Edge의 ERP 화면과 네이트온을 조작합니다.')
        def work():
            try:
                from daily_download import download_daily
                paths,closed=download_daily(config,today,line,second,self.report,holidays=holidays)
                stop_flag.check()
                self.events.put(('downloaded',(today,paths,closed,plan)))
            except stop_flag.Stopped as exc:
                self.events.put(('stopped',getattr(exc,'paths',{})))
            except ImportError:
                self.events.put(('download_error','새 버전의 설치.py를 실행해 다운로드 및 Windows 화면 읽기 모듈을 설치하세요.'))
            except Exception as exc:
                self.events.put(('download_error',(str(exc) or type(exc).__name__,getattr(exc,'paths',{}))))
        threading.Thread(target=work,daemon=False).start()

    def apply_theme(self):
        bg='#EFF8FB';ink='#173E50';muted='#557986';blue='#167F9E'
        self.root.configure(bg=bg)
        style=ttk.Style(self.root)
        style.theme_use('clam')
        style.configure('.',font=('맑은 고딕',10),background=bg,foreground=ink)
        style.configure('TFrame',background=bg)
        style.configure('TLabel',background=bg,foreground=muted)
        style.configure('Section.TLabel',foreground=ink,font=('맑은 고딕',11,'bold'))
        style.configure('TEntry',fieldbackground='white',foreground=ink,bordercolor='#BCDCE7',padding=6)
        style.configure('TCombobox',fieldbackground='white',foreground=ink,padding=5)
        style.map('TCombobox',fieldbackground=[('readonly','white')],selectbackground=[('readonly','white')],selectforeground=[('readonly',ink)])
        style.configure('TButton',background='#D7EDF5',foreground='#205E74',borderwidth=0,padding=(14,7))
        style.map('TButton',background=[('active','#BCE2EE'),('disabled','#E0EAEE')])
        style.configure('Run.TButton',background=blue,foreground='white',font=('맑은 고딕',12,'bold'),padding=(16,12))
        style.map('Run.TButton',background=[('disabled','#A8C9D4'),('active','#106A88')],foreground=[('disabled','#F3F9FB')])
        style.configure('TCheckbutton',background=bg,foreground=ink,padding=(0,3))
        style.map('TCheckbutton',background=[('active',bg)])
        style.configure('Horizontal.TProgressbar',background='#42B4CE',troughcolor='#D9EDF3',borderwidth=0,thickness=7)

    def remember_paths(self):
        for key,v in self.vars.items():
            value=clean(v.get())
            if value:self.path_settings[key]=value
        path=ROOT/'경로설정.json'
        try:
            temp=path.with_suffix('.tmp')
            temp.write_text(json.dumps(self.path_settings,ensure_ascii=False,indent=2),encoding='utf-8')
            os.replace(temp,path)
        except OSError as exc:
            self.status.set('경로 기억 실패: '+str(exc))

    def auto_find(self):
        if self.running:return
        try:today=date.fromisoformat(self.today.get())
        except ValueError:
            messagebox.showerror('작성일 확인','작성일은 YYYY-MM-DD 형식으로 입력하세요.');return
        settings=dict(self.path_settings)
        settings.update({k:clean(v.get()) for k,v in self.vars.items() if v.get().strip()})
        found=discover(ROOT,settings,today,line=self.download_line.get(),closing=self.download_closing.get())
        try:
            found.update(discover_sources(ROOT,settings,today,holidays=self.read_holidays()))
        except ValueError:
            messagebox.showerror('휴무일 확인','휴무일을 YYYY-MM-DD 형식으로 입력하세요.');return
        for key,value in found.items():self.vars[key].set(value)
        previous=file_date(found['previous'],today) if found['previous'] else None
        self.prev.set(previous.isoformat() if previous else '')
        missing=[label for key,label in [('current','오늘 원본'),('previous','이전 계획서'),('closing_direct','직거래 마감'),('closing_other','이세놀행 마감'),('inventory','오늘 재고자료')] if not found[key]]
        self.status.set('자동 찾기: '+(' / '.join(missing)+' 없음 · 선택 버튼으로 지정하세요.' if missing else '완료 · 선택된 파일과 기준일을 확인하세요.'))

    def choose(self,name):
        if self.running:return
        types=[('Excel 97-2003 (*.xls)','*.xls'),('Excel 통합문서 (*.xlsx, *.xlsm)','*.xlsx *.xlsm')]
        if name=='previous':types.reverse()
        old=clean(self.vars[name].get() or self.path_settings.get(name,''))
        folder=(Path(old) if name=='output' else Path(old).parent) if old else ROOT
        options={'initialdir':str(folder)} if folder.is_dir() else {}
        path=filedialog.askdirectory(**options) if name=='output' else filedialog.askopenfilename(filetypes=types,**options)
        if not path:return
        self.vars[name].set(clean(path))
        try:
            today=date.fromisoformat(self.today.get())
            d=file_date(path,today)
            if name=='current' and d:
                self.today.set(d.isoformat())
                settings=dict(self.path_settings)
                settings.update({k:clean(v.get()) for k,v in self.vars.items() if v.get().strip()})
                found=discover(ROOT,settings,d,line=self.download_line.get(),closing=self.download_closing.get())
                for k,v in discover_sources(ROOT,settings,d,holidays=self.read_holidays()).items():self.vars[k].set(v)
                self.vars['previous'].set(found['previous'])
                prev=file_date(found['previous'],d) if found['previous'] else None
                self.prev.set(prev.isoformat() if prev else '')
            elif name=='previous' and d:self.prev.set(d.isoformat())
        except ValueError:pass
        self.remember_paths()

    def open_output_folder(self):
        path=clean(self.vars['output'].get())
        if not path:
            messagebox.showerror('결과 폴더 확인','결과 저장 폴더를 선택하세요.')
            return
        try:
            folder=Path(path).resolve()
            folder.mkdir(parents=True,exist_ok=True)
            os.startfile(str(folder))
        except OSError as exc:
            messagebox.showerror('결과 폴더 확인',f'결과 폴더를 열 수 없습니다.\n{exc}')

    def set_busy(self,busy):
        self.running=busy
        state='disabled' if busy else '!disabled'
        for button in (self.button,self.download_button,self.combined_button):
            button.state([state])
        self.stop_button.state(['!disabled' if busy else 'disabled'])
        if busy:
            stop_flag.reset()
            self.bar.start(12)
            self.show_mini()
        else:
            self.bar.stop()
            self.hide_mini()

    def show_mini(self):
        """작업 중에는 화면 오른쪽 아래에 항상 위에 뜨는 작은 정지 창을 띄웁니다.
        ERP(Edge)가 최대화돼 꼬부기 창이 가려져도 바로 멈출 수 있게 하기 위해서입니다."""
        if self.mini is not None:return
        mini=tk.Toplevel(self.root);self.mini=mini
        mini.title('꼬부기 실행 중');mini.resizable(False,False)
        try:mini.attributes('-toolwindow',True)
        except tk.TclError:pass
        mini.attributes('-topmost',True)
        mini.protocol('WM_DELETE_WINDOW',self.request_stop)
        body=tk.Frame(mini,bg='#D9F2FA',padx=12,pady=10);body.pack(fill='both',expand=True)
        self.mini_text=tk.StringVar(value='작업 중…')
        tk.Label(body,textvariable=self.mini_text,bg='#D9F2FA',fg='#173E50',font=('맑은 고딕',9),wraplength=230,justify='left',width=34,anchor='w').pack(anchor='w')
        self.mini_button=tk.Button(body,text='■  실행 정지',command=self.request_stop,bg='#B23A48',fg='#FFFFFF',activebackground='#8E2D39',activeforeground='#FFFFFF',relief='flat',font=('맑은 고딕',10,'bold'),padx=10,pady=4,cursor='hand2')
        self.mini_button.pack(fill='x',pady=(8,0))
        mini.update_idletasks()
        w,h=mini.winfo_reqwidth(),mini.winfo_reqheight()
        x=mini.winfo_screenwidth()-w-24;y=mini.winfo_screenheight()-h-90
        mini.geometry(f'+{x}+{y}')

    def hide_mini(self):
        if self.mini is not None:
            try:self.mini.destroy()
            except tk.TclError:pass
            self.mini=None

    def request_stop(self):
        if not self.running or stop_flag.requested():return
        stop_flag.request()
        self.stop_button.state(['disabled'])
        message='멈추는 중… 지금 하던 동작 하나를 마치고 멈춥니다.'
        self.status.set(message)
        if self.mini is not None:
            self.mini_text.set(message)
            self.mini_button.config(state='disabled',text='멈추는 중…')

    def report(self,msg):
        stop_flag.check()
        self.events.put(('progress',msg))

    def read_holidays(self):
        return {date.fromisoformat(x) for x in re.split(r'[,\s]+',self.holidays.get('1.0','end').strip()) if x}

    def prepare_plan(self,today):
        import win32com.client
        if os.name!='nt':
            raise ValueError('이 프로그램은 Windows용입니다.')
        paths={name:clean(self.vars[name].get()) for name in ('previous','ratio','output')}
        for name,label in [('previous','전날 계획서'),('ratio','발주비율')]:
            if not Path(paths[name]).is_file():
                raise ValueError(f'{label} 파일을 선택하세요.')
        if not paths['output']:
            raise ValueError('결과 저장 폴더를 선택하세요.')
        try:
            previous=date.fromisoformat(self.prev.get()) if self.prev.get().strip() else file_date(paths['previous'],today)
            if previous is None: raise ValueError
            self.prev.set(previous.isoformat())
        except ValueError as exc:
            raise ValueError('전날 파일 기준일을 YYYY-MM-DD 형식으로 입력하세요.') from exc
        if previous>=today:
            raise ValueError('전날 파일 기준일은 작성일보다 이전이어야 합니다.')
        if not self.checked.get():
            raise ValueError('선행일 계산에 필요한 휴무일을 확인한 뒤 확인란을 체크하세요.')
        holidays=self.read_holidays()
        overrides=dict(self.config.get('lead_days',{}))
        if any(not isinstance(v,int) or v<0 or v>30 for v in overrides.values()):
            raise ValueError('lead_days는 0~30의 정수로 입력하세요.')
        return (paths['previous'],paths['ratio'],paths['output'],today,previous,holidays,'external',overrides)

    def start(self):
        if self.running:return
        try:
            today=date.fromisoformat(self.today.get())
            plan=self.prepare_plan(today)
        except ImportError:
            messagebox.showerror('최초 설치 필요','설치.py를 실행해 pywin32를 설치한 후 다시 실행하세요.');return
        except Exception as exc:
            messagebox.showerror('입력 확인',str(exc));return
        self.launch_plan(plan,{k:clean(v.get()) for k,v in self.vars.items()})

    def launch_plan(self,plan,paths,*,room_closed=True):
        try:
            previous_path,_,_,today,previous,holidays,_,_=plan
            current=Path(paths['current'])
            if not current.is_file():
                raise ValueError('오늘 원본계획서 파일을 선택하세요.')
            if current.resolve()==Path(previous_path).resolve():
                raise ValueError('오늘 원본과 전날 계획서는 서로 다른 파일이어야 합니다.')
            from source_inputs import validate_sources
            sources={k:str(paths[k]) for k in ('closing_direct','closing_other','inventory')}
            validate_sources(sources,today)
            self.config['holidays']=sorted(d.isoformat() for d in holidays)
            (ROOT/'설정.json').write_text(json.dumps(self.config,ensure_ascii=False,indent=2),encoding='utf-8')
        except Exception as exc:
            self.status.set('계획작성 중단 · 입력을 확인하세요.')
            messagebox.showerror('계획작성 입력 확인',str(exc))
            return
        self.remember_paths()
        self.room_closed=room_closed
        self.set_busy(True)
        self.status.set('계획서를 작성하는 중입니다.')
        threading.Thread(target=self.worker,args=((str(current),*plan),sources),daemon=False).start()

    def worker(self,args,sources=None):
        try:
            from excel_io import run
            answer=run(*args,sources=sources,progress=self.report)
            self.events.put(('done',answer))
        except stop_flag.Stopped:
            self.events.put(('stopped',{}))
        except Exception as exc:
            try:(ROOT/'오류기록.txt').write_text(traceback.format_exc(),encoding='utf-8')
            except OSError:pass
            self.events.put(('error',str(exc)))

    def poll(self):
        try:
            while True:
                kind,payload=self.events.get_nowait()
                if kind=='progress':
                    self.status.set(payload)
                    if self.mini is not None and not stop_flag.requested():self.mini_text.set(payload)
                elif kind=='stopped':
                    self.set_busy(False)
                    for key,path in payload.items():
                        if key in self.vars:self.vars[key].set(str(path))
                    if payload:self.remember_paths()
                    self.status.set('실행을 멈췄습니다.'+(f' 받은 자료 {len(payload)}개는 입력칸에 넣었습니다.' if payload else '')+' 다시 시작하려면 버튼을 누르세요.')
                else:
                    self.set_busy(False)
                    if kind=='downloaded':
                        today,paths,closed,plan=payload
                        self.today.set(today.isoformat())
                        for key,path in paths.items():self.vars[key].set(str(path))
                        self.remember_paths()
                        self.status.set('자료 4개 받기 완료 · 전날 계획서와 휴무일을 확인한 뒤 계획작성을 시작하세요.')
                        if plan is not None:
                            self.launch_plan(plan,paths,room_closed=closed)
                        elif not closed:
                            messagebox.showinfo('자료 받기 완료','자료 4개를 받았습니다. 네이트온 마감시트전달 대화창은 닫히지 않았습니다.')
                    elif kind=='download_error':
                        message,partial=payload if isinstance(payload,tuple) else (payload,{})
                        for key in ('current','inventory','closing_direct','closing_other'):
                            self.vars[key].set(partial.get(key,''))
                        self.status.set('자료 받기 중단 · '+('받은 ERP 자료는 입력칸에 넣었습니다. ' if partial else '')+'나머지는 다시 받거나 직접 선택하세요.')
                        messagebox.showerror('자료 받기 중단',message)
                    elif kind=='error':
                        self.status.set('작업 중단 · 입력 파일은 변경하지 않았습니다.')
                        messagebox.showerror('실행 오류',payload+'\n\n자세한 내용: 오류기록.txt')
                    else:
                        target,report,r=payload
                        count=max(0,len(r['issues'])-1)
                        summary=f"완료: 이관 {len(r['placements'])}건 / 이관 제외 {len(r['excluded'])}건 / 확인항목 {count}건 / 추가행 {r['inserted']}개"
                        if not self.room_closed:
                            summary+='\n네이트온 마감시트전달 대화창은 닫히지 않았습니다.'
                        self.status.set(summary)
                        messagebox.showinfo('완료',summary+f'\n\n결과: {target}\n확인목록: {report}\n\n최초 사용 시 두 파일을 함께 검토하세요.')
        except queue.Empty:pass
        self.root.after(200,self.poll)

    def close(self):
        if self.running:
            messagebox.showinfo('작업 중','Excel 저장 및 정리가 진행 중입니다. 완료 또는 오류 안내 후 닫아주세요.');return
        self.remember_paths()
        self.root.destroy()

def main():
    if os.name=='nt':
        import ctypes
        try:ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except (AttributeError,OSError):pass
    root=tk.Tk()
    try:App(root)
    except Exception as exc:
        messagebox.showerror('시작 오류',str(exc));root.destroy();return
    root.mainloop()

if __name__=='__main__':main()
