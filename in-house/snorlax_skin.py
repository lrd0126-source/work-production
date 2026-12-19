"""외부 이미지나 추가 라이브러리 없이 그리는 잠만보 테마."""
import tkinter as tk
from tkinter import ttk
NAVY='#203C49'
CREAM='#F5EBD2'
BG='#F6F3EA'
def setup(root):
    root.configure(bg=BG)
    root.option_add('*Font',('맑은 고딕',10))
    style=ttk.Style(root);style.theme_use('clam')
    style.configure('.',background=BG,foreground=NAVY)
    style.configure('TFrame',background=BG)
    style.configure('TLabel',background=BG,foreground=NAVY)
    style.configure('TEntry',fieldbackground='#FFFFFF',padding=9,bordercolor='#D9DDDA')
    style.configure('TButton',padding=(17,9),background='#E3E8E3',foreground=NAVY,borderwidth=0)
    style.map('TButton',background=[('active','#D1DDD6')])
    style.configure('Run.TButton',background=NAVY,foreground=CREAM,font=('맑은 고딕',12,'bold'),padding=13)
    style.map('Run.TButton',background=[('disabled','#A7B3B5'),('active','#315563')])
    style.configure('Horizontal.TProgressbar',background='#799E8A',troughcolor='#E4E7DD',borderwidth=0)

def header(parent):
    c=tk.Canvas(parent,height=172,bg=NAVY,highlightthickness=0)
    c.pack(fill='x',pady=(0,20))
    c.create_text(26,33,text='SNORLAX  /  PRODUCTION PLANNER',anchor='w',fill='#A8C3BC',font=('맑은 고딕',9,'bold'))
    c.create_text(26,75,text='사내생산계획 자동작성',anchor='w',fill=CREAM,font=('맑은 고딕',23,'bold'))
    c.create_text(26,116,text='오늘의 생산계획, 차근차근.',anchor='w',fill='#C5D5D2',font=('맑은 고딕',11))
    c.create_text(26,145,text='잠만보 에디션 · v4.1',anchor='w',fill='#A8C3BC',font=('맑은 고딕',9))
    # 잠만보: 뾰족한 귀, 크림색 얼굴과 배, 감은 눈과 작은 송곳니.
    x=525;y=7
    def oval(a,b,d,e,fill):c.create_oval(x+a,y+b,x+d,y+e,fill=fill,outline='')
    oval(2,132,210,157,'#18333F')
    oval(18,58,192,153,'#467180')
    oval(0,74,59,133,'#467180');oval(152,74,212,133,'#467180')
    c.create_polygon(x+45,y+46,x+43,y+3,x+75,y+26,fill='#467180')
    c.create_polygon(x+137,y+25,x+169,y+2,x+169,y+51,fill='#467180')
    oval(40,14,174,100,'#467180');oval(40,65,174,151,CREAM)
    c.create_polygon(x+55,y+34,x+80,y+30,x+106,y+45,x+130,y+30,x+157,y+35,x+161,y+78,x+139,y+93,x+71,y+92,x+49,y+76,fill=CREAM,smooth=True)
    c.create_line(x+67,y+58,x+84,y+61,fill=NAVY,width=3)
    c.create_line(x+128,y+61,x+145,y+58,fill=NAVY,width=3)
    c.create_line(x+91,y+76,x+121,y+76,fill=NAVY,width=2)
    for a in (92,116):c.create_polygon(x+a,y+75,x+a+3,y+69,x+a+6,y+75,fill='white')
    oval(23,125,75,162,CREAM);oval(141,125,193,162,CREAM)
    oval(37,138,61,156,'#B39876');oval(155,138,179,156,'#B39876')
    c.create_text(x+213,y+30,text='Z',fill=CREAM,font=('Arial',20,'bold'))
    c.create_text(x+236,y+10,text='z',fill='#A8C3BC',font=('Arial',13))
