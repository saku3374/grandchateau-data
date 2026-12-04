"""グランシャトー 日次更新: inbox/gc_YYYYMMDD.csv と inbox/gc_osusume.csv を分析Excelに追加し、out/ に分析用と一覧を出す。
使い方: python3 scripts/update.py            # 追加して out/ を作る
        python3 scripts/update.py --last     # 履歴の最新日付を表示
"""
import openpyxl,datetime as dt,subprocess,shutil,os,sys,csv,glob,re
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XL=os.path.join(ROOT,'grandchateau.xlsx'); INBOX=os.path.join(ROOT,'inbox'); OUT=os.path.join(ROOT,'out')
RC='/tmp/gc_recalc'
CELLS=['B4','C4','D4','E4','F4','B5','C5','D5','E5','F5']
def recalc(p):
    shutil.rmtree(RC,ignore_errors=True); os.makedirs(RC)
    subprocess.run(['soffice','--headless','--calc','--convert-to','xlsx','--outdir',RC,p],check=True,capture_output=True,timeout=1200)
    return os.path.join(RC,os.path.basename(p))
def hist_dates(h):
    return {h.cell(1,c).value.date():c for c in range(8,h.max_column+1) if isinstance(h.cell(1,c).value,dt.datetime)}
def num(v):
    v=(v or '').strip().replace(',','')
    return int(v) if re.fullmatch(r'-?\d+',v) else None
def load_day(path):
    rows=[]
    with open(path,encoding='utf-8-sig') as f:
        for r in csv.DictReader(f):
            r={k.strip():(v or '').strip() for k,v in r.items() if k}
            s,g,seat=num(r.get('差枚')),num(r.get('G数')),num(r.get('台番'))
            rows.append((seat,r.get('機種名',''),s,g))
    return [x for x in rows if x[0]]
def load_osusume():
    p=os.path.join(INBOX,'gc_osusume.csv'); d={}
    if os.path.exists(p):
        with open(p,encoding='utf-8-sig') as f:
            for r in csv.DictReader(f):
                r={k.strip():(v or '').strip() for k,v in r.items() if k}
                try: day=dt.date.fromisoformat(r.get('日付',''))
                except ValueError: continue
                d[day]=(r.get('イベント',''),[x.strip() for x in re.split('[/／、,]',r.get('おすすめ機種','')) if x.strip()])
    return d
def main():
    wb=openpyxl.load_workbook(XL); h=wb['履歴']; known=hist_dates(h)
    last=max(known)
    if '--last' in sys.argv: print(last); return
    AB=wb['略称']
    def abmap(): return {AB.cell(r,1).value:AB.cell(r,2).value for r in range(2,AB.max_row+1) if AB.cell(r,1).value}
    osu=load_osusume(); notes=[]
    files=sorted(glob.glob(os.path.join(INBOX,'gc_[0-9]*.csv')))
    todo=[]
    for f in files:
        day=dt.datetime.strptime(os.path.basename(f)[3:11],'%Y%m%d').date()
        if day in known: continue
        if day<last: notes.append(f'{day} は最新日より前なので未追加（手動対応）'); continue
        todo.append((day,f))
    if not todo: print('NO_NEW_DAYS', last); return
    for day,f in todo:
        rows=load_day(f); m=abmap()
        for _,name,_,_ in rows:
            if name and name not in m:
                r=AB.max_row+1
                while AB.cell(r-1,1).value is None and r>2: r-=1
                AB.cell(r,1,name); AB.cell(r,2,name); m[name]=name; notes.append(f'新しい機種名を略称シートに追加: {name}（略称は仮）')
        ev,rec=osu.get(day,('',[]))
        recab=[]
        for x in rec:
            a=m.get(x) or next((v for k,v in m.items() if x and (x in k or k in x)),None) or next((v for v in m.values() if v and v==x),None)
            if a and a not in recab: recab.append(a)
            elif not a: notes.append(f'{day} おすすめ機種名が対応できず: {x}')
        P=wb['貼り付け用']
        for r in range(11,401):
            for c in range(12,17): P.cell(r,c).value=None
        for j,v in enumerate(['機種','台番','差枚','G数','出率']): P.cell(11,12+j,v)
        r=12; got=0
        for seat,name,s,g in sorted(rows):
            if s is None or g is None: continue
            P.cell(r,12,name);P.cell(r,13,seat);P.cell(r,14,s);P.cell(r,15,g)
            P.cell(r,16,f"{(3*g+s)/(3*g)*100:.1f}%" if g else '-'); r+=1; got+=1
        P['B1']=dt.datetime(day.year,day.month,day.day); P['B2']=ev or None
        for j,c in enumerate(CELLS): P[c]=recab[j] if j<len(recab) else None
        wb.save(XL)
        wv=openpyxl.load_workbook(recalc(XL),data_only=True,read_only=True)
        col=[x[0] for x in wv['貼り付け用'].iter_rows(min_row=1,max_row=2343,min_col=8,max_col=8,values_only=True)]
        lab=[x[0] for x in wv['貼り付け用'].iter_rows(min_row=1,max_row=2343,min_col=27,max_col=27,values_only=True)]
        warn=[x[0] for x in wv['貼り付け用'].iter_rows(min_row=2,max_row=7,min_col=12,max_col=12,values_only=True) if x[0]]
        wv.close()
        prevc=hist_dates(h)[max(hist_dates(h))]
        prev=[h.cell(188+i,prevc).value for i in range(85)]
        new=[col[187+i] for i in range(85)]
        changed=any(n and p and n!=p for n,p in zip(new,prev))
        def free():
            c=8
            while h.cell(1,c).value is not None or h.cell(11,c).value is not None: c+=1
            return c
        if changed:
            c=free()
            for i,v in enumerate(lab):
                if v not in (None,''): h.cell(i+1,c).value=v
            notes.append(f'{day} 機種の入れ替えあり（機種名の列を追加）')
        c=free()
        for i,v in enumerate(col):
            if v not in (None,''): h.cell(i+1,c).value=v
        wb.save(XL)
        print(f'ADDED {day} 台数{got} 総差枚{col[5]} おすすめ{recab} イベント{ev or "-"} {warn}',flush=True)
    final=recalc(XL)
    wv=openpyxl.load_workbook(final,data_only=True,read_only=True)
    stale=wv['更新チェック']['B1'].value; wv.close()
    os.makedirs(OUT,exist_ok=True)
    tag=max(d for d,_ in todo).strftime('%Y%m%d')
    for f in glob.glob(os.path.join(OUT,'*.xlsx')): os.remove(f)
    shutil.copy(XL,os.path.join(OUT,f'グランシャトー島図_{tag}.xlsx'))
    subprocess.run([sys.executable,os.path.join(ROOT,'scripts','build_list.py'),final,os.path.join(OUT,f'グランシャトー一覧_{tag}.xlsx')],check=True)
    for n in notes: print('NOTE',n)
    print('CHECK', 'OK' if not stale else f'要対応{stale}件')
    print('OUT',*sorted(os.listdir(OUT)))
if __name__=='__main__': main()
