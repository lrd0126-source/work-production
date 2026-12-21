"""Code-drawn mascot: no image downloads or extra packages required."""
import tkinter as tk


def mascot(parent):
    c=tk.Canvas(parent,width=156,height=150,bg='#D9F2FA',highlightthickness=0)
    outline='#24556A'
    def oval(box,fill,width=2):
        return c.create_oval(*box,fill=fill,outline=outline,width=width)
    def shape(points,fill):
        return c.create_polygon(*points,fill=fill,outline=outline,width=2,smooth=True)
    # Bubbles, curled tail, shell, feet and waving arms.
    for x,y,r in [(14,22,5),(139,14,7),(144,68,4)]:
        c.create_oval(x-r,y-r,x+r,y+r,outline='#85CADA',width=2)
    oval((109,98,150,137),'#87D9E8')
    c.create_line(123,126,138,125,141,114,132,110,126,116,smooth=True,fill=outline,width=2)
    oval((60,66,126,137),'#AE7953')
    c.create_line(96,75,107,94,121,98,107,112,109,131,fill='#734C39',width=2)
    oval((42,122,72,148),'#78D0E3')
    oval((91,123,119,147),'#78D0E3')
    shape([51,80,30,84,19,108,28,116,48,100,62,98],'#87D9E8')
    shape([106,82,118,73,119,49,128,40,137,45,139,63,130,88,114,101],'#87D9E8')
    oval((47,76,113,139),'#F7E5B1')
    c.create_line(53,99,77,104,108,99,smooth=True,fill='#C4AA75',width=2)
    c.create_line(52,118,78,122,108,115,smooth=True,fill='#C4AA75',width=2)
    c.create_line(80,103,80,138,fill='#C4AA75',width=2)
    # Large rounded blue head and expressive eyes.
    oval((29,13,116,88),'#87D9E8')
    oval((43,35,58,64),'#692C42',1)
    oval((87,33,102,62),'#692C42',1)
    c.create_oval(46,37,52,48,fill='white',outline='')
    c.create_oval(90,35,96,46,fill='white',outline='')
    c.create_oval(52,57,55,61,fill='#F7B3BE',outline='')
    c.create_oval(96,55,99,59,fill='#F7B3BE',outline='')
    c.create_oval(34,62,48,69,fill='#A6E6EB',outline='')
    c.create_oval(98,61,112,68,fill='#A6E6EB',outline='')
    c.create_arc(57,56,91,78,start=185,extent=170,style='arc',outline=outline,width=2)
    c.create_line(68,53,70,54,fill=outline,width=1)
    c.create_line(78,53,80,52,fill=outline,width=1)
    return c
