import json, copy, openpyxl, PIL.Image
import openpyxl.drawing.image
import tkinter as tk, sys, os, io, runpy, traceback
from tkinter import filedialog, messagebox
FROZEN=getattr(sys,'frozen',False)
BASE=os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.abspath(__file__))
SCRIPT=os.path.join(getattr(sys,'_MEIPASS',BASE),'quote_builder.py')
r=tk.Tk();r.withdraw()
f=filedialog.askopenfilename(title="選擇案子資料檔(.json)",initialdir=BASE,filetypes=[("案子資料","*.json")])
if not f: sys.exit()
stamp=messagebox.askyesno("印章","要蓋印章嗎?\n是=蓋章  否=不蓋章")
sys.argv=["quote_builder.py",f]+([] if stamp else ["--no-stamp"])
os.chdir(os.path.dirname(f))
buf=io.StringIO();old=sys.stdout;sys.stdout=buf;ok=True;err=""
try: runpy.run_path(SCRIPT,run_name="__main__")
except SystemExit as e:
    if e.code not in (None,0): ok=False;err=str(e.code)
except Exception: ok=False;err=traceback.format_exc()[-800:]
sys.stdout=old
if ok: messagebox.showinfo("完成",buf.getvalue().strip()+"\n檔案在案子資料檔同一個資料夾")
else: messagebox.showerror("失敗",err)
