import tkinter as tk
from tkinter import ttk


def review_rates(root, differences, reply):
    window = tk.Toplevel(root)
    window.title('발주비율 변경 확인')
    window.transient(root)
    frame = ttk.Frame(window, padding=16)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text=f'기존 비율과 다른 {len(differences)}개 품번 중 마감 비율을 적용할 행을 선택하세요.').pack(anchor='w')
    ttk.Label(frame, text='선택하지 않은 품번은 기존 비율을 유지합니다. Ctrl 또는 Shift로 여러 행을 선택할 수 있습니다.').pack(anchor='w', pady=(4,10))
    area = ttk.Frame(frame)
    area.pack(fill='both', expand=True)
    table = ttk.Treeview(area, columns=('part','old','new'), show='headings',
                         height=min(15,len(differences)), selectmode='extended')
    scroll = ttk.Scrollbar(area, command=table.yview)
    table.configure(yscrollcommand=scroll.set)
    scroll.pack(side='right',fill='y')
    table.pack(fill='both',expand=True)
    for key, title in zip(table['columns'], ('품번','기존 MODEL','마감 발주비율')):
        table.heading(key,text=title)
        table.column(key, width=180, anchor='center')
    for p,(old,new) in differences.items():
        table.insert('', 'end', iid=p, values=(p, f'{old*100:.10g}%', f'{new*100:.10g}%'))

    def finish(choice):
        window.destroy()
        reply.put(choice)

    bar = ttk.Frame(frame)
    bar.pack(fill='x',pady=(12,0))
    ttk.Button(bar,text='전체 선택',command=lambda:table.selection_set(table.get_children())).pack(side='left')
    ttk.Button(bar,text='선택 해제',command=lambda:table.selection_remove(table.selection())).pack(side='left')
    ttk.Button(bar,text='선택 반영 후 작성',command=lambda:finish(set(table.selection()))).pack(side='right')
    ttk.Button(bar,text='기존 유지 후 작성',command=lambda:finish(set())).pack(side='right')
    window.protocol('WM_DELETE_WINDOW',lambda:finish(None))
    window.grab_set()
