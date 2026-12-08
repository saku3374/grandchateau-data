"""さくの手書き分を新しいファイルに引き継ぐ。
使い方: python3 scripts/merge_user.py OLD_MASTER CURRENT NEW_MASTER OUT [--datecols シート:行,シート:行] [--skip シート,シート]
 OLD_MASTER=前回の元ファイル(手書きなし)  CURRENT=ドライブにある今のファイル(手書きあり)  NEW_MASTER=今回の元ファイル
 - NEW_MASTER に無いシート(複製した狙い台など)は丸ごとコピー
 - 既存シートは OLD_MASTER と CURRENT の差(値・セルの色)を NEW_MASTER に書き戻す。数式セルは値を触らない。
   NEW 側でも変わったセルは NEW を優先し CONFLICT と表示
 - --datecols: 日付の見出しで列を対応づけるシート(列がずれる表用)
"""
import sys,copy,datetime as dt
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula,DataTableFormula
def isf(v): return isinstance(v,(ArrayFormula,DataTableFormula)) or (isinstance(v,str) and v.startswith('='))
def norm(v):
    if v is None or v=='' : return None
    if isinstance(v,dt.date) and not isinstance(v,dt.datetime): v=dt.datetime(v.year,v.month,v.day)
    if isinstance(v,str): return v.replace('\r','').rstrip()
    if isinstance(v,float): return round(v,6)
    return v
def fillc(c):
    f=c.fill
    if f is None or f.fill_type!='solid': return None
    x=f.fgColor
    if x.type!='rgb' or not isinstance(x.rgb,str): return 'other'
    x=x.rgb[-6:].upper()
    return None if x=='FFFFFF' else x
def opts(flag):
    return sys.argv[sys.argv.index(flag)+1].split(',') if flag in sys.argv else []
def fval(v,coord):
    if isinstance(v,ArrayFormula): return v.text if (v.text or '').startswith('=') else '='+(v.text or '')
    return v
def copysheet(src,wb,title):
    d=wb.create_sheet(title)
    for row in src.iter_rows():
        for c in row:
            if type(c).__name__=='MergedCell': 
                if c.has_style:
                    x=d.cell(c.row,c.column); x.border=copy.copy(c.border); x.fill=copy.copy(c.fill)
                continue
            if c.value is None and not c.has_style: continue
            x=d.cell(c.row,c.column); x.value=fval(c.value,c.coordinate)
            if c.has_style:
                x.font=copy.copy(c.font);x.fill=copy.copy(c.fill);x.border=copy.copy(c.border)
                x.alignment=copy.copy(c.alignment);x.number_format=c.number_format
    for m in src.merged_cells.ranges: d.merge_cells(str(m))
    for k,v in src.column_dimensions.items():
        n=d.column_dimensions[k]; n.width=v.width; n.hidden=v.hidden; n.min=v.min; n.max=v.max
    for k,v in src.row_dimensions.items():
        d.row_dimensions[k].height=v.height; d.row_dimensions[k].hidden=v.hidden
    for cf in src.conditional_formatting:
        for r in cf.rules:
            r=copy.copy(r); d.conditional_formatting.add(str(cf.sqref),r)
    d.sheet_format=copy.copy(src.sheet_format); d.freeze_panes=src.freeze_panes
    d.sheet_view.zoomScale=src.sheet_view.zoomScale; d.sheet_view.showGridLines=src.sheet_view.showGridLines
    if src.sheet_properties.tabColor: d.sheet_properties.tabColor=copy.copy(src.sheet_properties.tabColor)
def main():
    o,c,n,out=sys.argv[1:5]
    O,C,N=load_workbook(o),load_workbook(c),load_workbook(n)
    dates=dict((x.split(':')[0],int(x.split(':')[1])) for x in opts('--datecols')); skip=set(opts('--skip'))
    for s in C.sheetnames:
        if s in O.sheetnames or s in N.sheetnames: continue
        copysheet(C[s],N,s); print('KEPT_SHEET',s)
    for s in C.sheetnames:
        if s not in O.sheetnames or s not in N.sheetnames or s in skip: continue
        oc,cc,nc=O[s],C[s],N[s]; k=0
        ocol=ncol=None
        if s in dates:
            hd=lambda w:{norm(w.cell(dates[s],j).value):j for j in range(1,w.max_column+1) if isinstance(norm(w.cell(dates[s],j).value),dt.datetime) or (isinstance(w.cell(dates[s],j).value,str) and '/' in w.cell(dates[s],j).value)}
            om,nm=hd(oc),hd(nc); inv={}
            for key,j in om.items():
                nx=[x for x in om.values() if x>j]; w=(min(nx)-j) if nx else 1
                for q in range(min(w,3)):
                    inv[j+q]=(nm[key]+q) if key in nm else None
        for row in cc.iter_rows():
            for x in row:
                if type(x).__name__=='MergedCell': continue
                a=oc.cell(x.row,x.column)
                if type(a).__name__=='MergedCell': continue
                j=x.column
                va,vx=norm(a.value),norm(x.value)
                dv=not isf(a.value) and not isf(x.value) and va!=vx
                df=fillc(a)!=fillc(x) and fillc(x)!='other' and fillc(a)!='other'
                if isinstance(va,dt.datetime) and isinstance(vx,(int,float)): dv=False
                if not(dv or df): continue
                if s in dates and j in inv: j=inv[j]
                if j is None: print('LOST',s,x.coordinate,vx); continue
                t=nc.cell(x.row,j)
                if type(t).__name__=='MergedCell': continue
                if dv:
                    if norm(t.value)!=va: print('CONFLICT',s,x.coordinate,'手書き',vx,'更新',t.value)
                    else: t.value=x.value; k+=1
                if df: t.fill=copy.copy(x.fill); k+=1
        if k: print('KEPT_CELLS',s,k)
    N.save(out); print('MERGED',out)
main()
