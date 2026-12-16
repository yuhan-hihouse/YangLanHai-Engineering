import os,sys
BASE=os.path.dirname(sys.executable) if getattr(sys,'frozen',False) else os.path.dirname(os.path.abspath(__file__))
"""陽嵐海報價單產生器:以公司 Excel 範本填入新案資料。
用法: quote_builder quote.json [輸出.xlsx] [--no-stamp] [--template 範本.xlsx]
預設:範本=同資料夾「報價單範本.xlsx」,輸出=「報價單_案名.xlsx」,預設蓋章,加 --no-stamp 不蓋章。"""
import json,copy
import openpyxl
SHEET='全室系統櫃';FIRST,LAST=6,26
args=[a for a in sys.argv[1:] if not a.startswith('--')]
STAMP='--no-stamp' not in sys.argv
HERE=BASE
TPL=os.path.join(HERE,'報價單範本.xlsx')
if '--template' in sys.argv: TPL=sys.argv[sys.argv.index('--template')+1];args=[a for a in args if a!=TPL]
d=json.load(open(args[0],encoding='utf-8'))
OUT=args[1] if len(args)>1 else f"報價單_{d.get('工程案名','未命名')}.xlsx"
wb=openpyxl.load_workbook(TPL)
for n in wb.sheetnames:
    if n!=SHEET: del wb[n]
ws=wb[SHEET]
ws.print_area='A1:U42'
import copy as _c
def label(cell,key,vcell,vend):
    ws[cell].value=str(ws[cell].value).split('：')[0].split(':')[0].strip()+'：'
    ws.merge_cells(f'{vcell}:{vend}');ws[vcell].value=d.get(key,'');ws[vcell].alignment=_c.copy(ws[cell].alignment)
    ws[vcell].font=_c.copy(ws[cell].font)
for c,k,v,e in [('A2','客戶名稱','C2','H2'),('A3','公司電話','C3','H3'),('A4','工程案名','C4','H4'),('M2','地址','Q2','U2'),('M3','統一編號','Q3','U3'),('M4','工地地址','Q4','U4')]: label(c,k,v,e)
ws['I1']=(d.get('工程案名','')+'\n' if d.get('工程案名') else '')+'工 程 專 案\n<本單亦視同正式合約>'
CL=json.load(open(os.path.join(BASE,'clauses.json'),encoding='utf-8'))
ver=d.get('說明版本','隔熱')
if ver not in CL['條文']: sys.exit(f"說明版本「{ver}」尚未整理,可用:{list(CL['條文'])}")
C=CL['條文'][ver]
ws['A27']=C['備註列']
ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=1;ws.sheet_properties.pageSetUpPr.fitToPage=True
items=d['項目']
if len(items)>LAST-FIRST+1: sys.exit(f'項目超過{LAST-FIRST+1}列,請分頁')
for i,it in enumerate(items):
    r=FIRST+i
    name=(it.get('工種','')+'｜' if it.get('工種') else '')+it['品名']
    ws[f'B{r}']=name;ws[f'I{r}']=it.get('規格','')
    ws[f'M{r}']=it.get('數量');ws[f'N{r}']=it.get('單位','')
    ws[f'T{r}']=it.get('備註','')
    p=it.get('單價')
    if p is None and it.get('金額') is None:
        ws[f'P{r}']='待報價'
    else:
        if p is not None: ws[f'P{r}']=p
        ws[f'R{r}']=it['金額'] if it.get('金額') is not None else f'=M{r}*P{r}'
ws['S27']=f'=SUM(R{FIRST}:R{LAST})'
if d.get('稅',True):
    ws['S28']='=ROUND(S27*0.05,0)';ws['S29']='=S27+S28'
else:
    ws['S28']=0;ws['S29']='=S27'
t='1、'+C['第1條']+'\n'+CL['付款']+'3、經 手 人：'+d.get('經手人','')+'\n4、報 價 日 期 ：'+d.get('報價日期','')
ws['A31']=t
ws['A34']='\n'.join(f'{i+5}、{x}' for i,x in enumerate(C['第5條起']))+'\n\n業務 ：'+d.get('經手人','')+' '*120+'審核：'
from openpyxl.drawing.image import Image as XI
here=BASE
def put(f,anchor,w):
    im=XI(os.path.join(here,f));im.height=int(im.height*w/im.width);im.width=w;im.anchor=anchor;ws.add_image(im)
put('logo.png','O1',190)
if STAMP: put('stamp.png','P36',130)
wb.save(OUT);print('已輸出',OUT)
