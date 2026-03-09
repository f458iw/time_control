
import tkinter as tk
from tkinter import ttk, messagebox
import datetime as dt
import json, os
from openpyxl import load_workbook

CATEGORY_OFFSET = {"初回":0,"変更":1,"手戻":2}

def find_date_column(ws, target_date):
    for c in range(1, ws.max_column+1):
        v = ws.cell(1,c).value
        if isinstance(v, (dt.date, dt.datetime)):
            if v.month == target_date.month and v.day == target_date.day:
                return c
        if isinstance(v,str):
            try:
                d = dt.datetime.strptime(v,"%m/%d")
                if d.month==target_date.month and d.day==target_date.day:
                    return c
            except:
                pass
    raise Exception("日付列が見つかりません")

def write_hours(path,target_date,category,hours,row):
    wb=load_workbook(path,keep_vba=True)
    ws=wb["任意A"]
    start=find_date_column(ws,target_date)
    col=start+CATEGORY_OFFSET[category]
    ws.cell(row=row,column=col).value=hours
    wb.save(path)

class App:

    def __init__(self,root,xlsm):

        self.root=root
        self.xlsm=xlsm
        root.title("工数入力ツール PRO")

        f=tk.Frame(root)
        f.pack(padx=10,pady=10)

        ttk.Label(f,text="日付(MM/DD)").grid(row=0,column=0)
        self.date=ttk.Entry(f,width=10)
        self.date.grid(row=0,column=1)
        self.date.insert(0,dt.date.today().strftime("%m/%d"))

        ttk.Label(f,text="行").grid(row=1,column=0)
        self.row=ttk.Entry(f,width=10)
        self.row.grid(row=1,column=1)

        ttk.Label(f,text="工数").grid(row=2,column=0)
        self.hours=ttk.Entry(f,width=10)
        self.hours.grid(row=2,column=1)

        ttk.Label(f,text="区分").grid(row=3,column=0)
        self.cat=ttk.Combobox(f,values=["初回","変更","手戻"],width=8)
        self.cat.grid(row=3,column=1)
        self.cat.current(0)

        ttk.Button(f,text="保存",command=self.save).grid(row=4,column=0,columnspan=2,pady=5)

        self.log=tk.Text(root,height=8,width=40)
        self.log.pack()

    def write_log(self,msg):
        self.log.insert("end",msg+"\n")
        self.log.see("end")

    def save(self):

        try:

            m,d=map(int,self.date.get().split("/"))
            td=dt.date(dt.date.today().year,m,d)
            row=int(self.row.get())
            hours=float(self.hours.get())
            cat=self.cat.get()

            write_hours(self.xlsm,td,cat,hours,row)

            self.write_log(f"保存成功 row={row} {td} {cat}={hours}")

        except Exception as e:
            messagebox.showerror("エラー",str(e))
            self.write_log("エラー:"+str(e))

if __name__=="__main__":

    xlsm=r"工数入力.xlsm"

    root=tk.Tk()
    App(root,xlsm)
    root.mainloop()
