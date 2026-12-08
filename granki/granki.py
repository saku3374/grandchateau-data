"""グランキコーナ大阪本店の島図 更新ツール
 status                         … 入っている最新日、今の配置(塊)を表示
 show HTML                      … 結果記事の本文と台数を表示
 add YYYY-MM-DD HTML "全:775-778;列:469-486;1/2:559-576;並:456-458"  … 差枚と仕掛けを追加(仕掛けなしは "")
 layout YYYY-MM-DD "541-558=番長番付;..."                           … その日からの新しい配置を追加
 hist YYYY-MM-DD "区分|機種|前|後|台番|メモ;..."                     … 入替履歴の一番上に追加
 counts OLD.csv NEW.csv         … 設置機種(46枚)の台数の差を表示
"""
import sys,re,html,copy,csv,unicodedata,os,datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter as L
XL=os.path.join(os.path.dirname(os.path.abspath(__file__)),'granki.xlsx')
D=lambda s:dt.datetime.strptime(s,'%Y-%m-%d')
def src(f): return re.sub(r'(?is)<(script|style).*?</\1>','',open(f,encoding='utf8').read())
def parse(f):
    rows={}
    for m in re.finditer(r'(?is)<tr[^>]*>(.*?)</tr>',src(f)):
        c=[html.unescape(re.sub(r'<[^>]+>','',x)).strip() for x in re.findall(r'(?is)<t[dh][^>]*>(.*?)</t[dh]>',m[1])]
        if len(c)>=4 and re.fullmatch(r'\d{3,4}',c[1]):
            v=re.sub('[−‐–]','-',c[3]).replace(',','').replace('+','')
            if re.fullmatch(r'-?\d+',v): rows[int(c[1])]=(c[0],int(v))
    return rows
def prose(f):
    s=re.sub(r'(?is)<table.*?</table>','[表]\n',src(f))
    t=re.sub(r'(?i)</(p|h\d|div|li)>|<br[^>]*>','\n',s); t=html.unescape(re.sub(r'<[^>]+>','',t)); t=re.sub(r'\n\s*\n+','\n',t)
    i=t.find('事前情報'); j=t.find('過去記事はこちら',i); return t[i:j if j>0 else i+3000]
LAY0=8   # 配置名 H列から右が配置(3行目=開始日)
def lays(H): return [c for c in range(LAY0,27) if isinstance(H.cell(3,c).value,dt.datetime)]
def seats(H): return {H.cell(r,1).value:r for r in range(4,544)}
def blocks(d):
    b=[]
    for k in sorted(d):
        if b and b[-1][2]==d[k] and b[-1][1]==k-1: b[-1][1]=k
        else: b.append([k,k,d[k]])
    return b
def layout_of(H,c): return {H.cell(r,1).value:H.cell(r,c).value for r in range(4,544)}
ST={'全':('FF0000','FFFFFF'),'1/2':('FFC000','000000'),'列':('7030A0','FFFFFF'),'並':('00B0F0','000000')}
def trend(wb):
    """推移シートを配置ごとに作り直す(新しい4配置まで)"""
    T=wb['推移'];H=wb['配置名']
    base={'h':[copy.copy(T.cell(5,c)._style) for c in range(1,20)],'r':[copy.copy(T.cell(6,c)._style) for c in range(1,20)]}
    for m in list(T.merged_cells.ranges): T.unmerge_cells(str(m))
    if T.max_row>=5: T.delete_rows(5,T.max_row)
    for c in range(6,20): T.cell(1,c).value=None
    ls=lays(H); r=5
    for i in range(len(ls)-1,max(-1,len(ls)-5),-1):
        st=H.cell(3,ls[i]).value; en=H.cell(3,ls[i+1]).value if i+1<len(ls) else dt.datetime(2099,1,1)
        h=r
        a='' if i==0 else f'{st.month}/{st.day}'; e='' if i+1==len(ls) else f'{(en-dt.timedelta(1)).month}/{(en-dt.timedelta(1)).day}'
        T.cell(r,1).value=f'▼ 配置 {a}〜{e}'
        for c in range(1,20): T.cell(r,c)._style=copy.copy(base['h'][c-1])
        T.cell(r,21).value=st;T.cell(r,22).value=en
        for c in(21,22): T.cell(r,c).number_format='yyyy/m/d'
        T.merge_cells(start_row=r,end_row=r,start_column=1,end_column=19); T.row_dimensions[r].height=14.15; r+=1
        for s,e2,m in blocks(layout_of(H,ls[i])):
            T.cell(r,1).value=m;T.cell(r,2).value=s;T.cell(r,3).value=e2
            S="貼り付け用!$C$4:$C$543"; W=f'{S},">="&$B{r},{S},"<="&$C{r}'
            for c in range(4,20):
                x=L(c); X=f"INDEX(貼り付け用!$A$4:$ZZ$543,0,{x}$3)"; N=f'COUNTIFS({W},{X},">-1000000")'
                T.cell(r,c).value=(f'=IF({x}$4="","",IF(OR({x}$4<$U${h},{x}$4>=$V${h}),"-",IF({N}=0,"",IF({N}>=$D$2*COUNTIFS({W}),SUMIFS({X},{W})/{N},"単"&{N}))))')
            for c in range(1,20): T.cell(r,c)._style=copy.copy(base['r'][c-1])
            T.row_dimensions[r].height=15; r+=1
    from openpyxl.formatting.formatting import ConditionalFormattingList
    rules=[q for x in T.conditional_formatting for q in x.rules]; cf=ConditionalFormattingList()
    for q in rules: cf.add(f'D5:S{max(r,400)}',q)
    T.conditional_formatting=cf
    for c in('T','U','V'): T.column_dimensions[c].hidden=True
def setnames(wb):
    H=wb['配置名']; cur=layout_of(H,lays(H)[-1]); P,K=wb['貼り付け用'],wb['仕掛け台番']
    for r in range(4,544):
        P.cell(r,1).value=cur[P.cell(r,3).value]; K.cell(r,1).value=cur[K.cell(r,2).value]
def add(wb,date,f,marks):
    d=D(date); P,K,H=wb['貼り付け用'],wb['仕掛け台番'],wb['配置名']
    if d in [P.cell(3,c).value for c in range(9,38)]: raise SystemExit(f'ALREADY {date}')
    new=P.cell(3,9).value
    if new and d<new: raise SystemExit(f'OLDER {date} は最新 {new:%Y-%m-%d} より前')
    data=parse(f); st=seats(H)
    if len(data)<20: raise SystemExit(f'TOO_FEW 台データが{len(data)}台しか読めない')
    mk={}
    for part in [x for x in marks.split(';') if x.strip()]:
        k,rg=part.split(':',1); assert k in ST,k
        for q in rg.split(','):
            a,b=(q.split('-')+[q])[:2]
            for n in range(int(a),int(b)+1):
                if n in st: mk[n]=k
    # 貼り付け用: I列に差し込み(右へ1列ずらす、AK列を超える古い日は過去差枚シートへ)
    if P.cell(3,37).value is not None:
        o=wb['過去差枚'] if '過去差枚' in wb.sheetnames else wb.create_sheet('過去差枚')
        if o['A3'].value is None:
            o['A3']='台番'
            for r in range(4,544): o.cell(r,1).value=P.cell(r,3).value
        j=o.max_column+1
        for r in range(3,544): o.cell(r,j).value=P.cell(r,37).value; o.cell(r,j).number_format=P.cell(r,37).number_format
    for c in range(37,9,-1):
        for r in range(1,544):
            if r in(1,2) : continue
            P.cell(r,c).value=P.cell(r,c-1).value; P.cell(r,c)._style=copy.copy(P.cell(r,c-1)._style)
        P.column_dimensions[L(c)].width=P.column_dimensions[L(c-1)].width
    P.cell(3,9).value=d; out=0
    for r in range(4,544):
        v=data.get(P.cell(r,3).value); P.cell(r,9).value=v[1] if v else None; P.cell(r,9).fill=PatternFill(fill_type=None); out+=bool(v)
    # 仕掛け台番: C列に差し込み
    for c in range(K.max_column+1,3,-1):
        for r in range(2,544):
            x,y=K.cell(r,c),K.cell(r,c-1); x.value=y.value; x._style=copy.copy(y._style)
            if y.comment:
                cm=y.comment.text; y.comment=None
                from openpyxl.comments import Comment
                x.comment=Comment(cm,'Claude')
        K.column_dimensions[L(c)].width=6.5
    K.cell(2,3).value=None; K.cell(3,3).value=d; K.cell(3,3).number_format='m/d'
    th=Side(style='thin',color='BFBFBF'); AL=Alignment(horizontal='center',vertical='center')
    for r in range(4,544):
        x=K.cell(r,3); k=mk.get(K.cell(r,2).value); x.value=k
        if k: x.fill=PatternFill('solid',fgColor=ST[k][0]); x.font=Font(size=9,color=ST[k][1]); x.alignment=AL
        else: x.fill=PatternFill(fill_type=None); x.font=Font(size=9)
    # 当りログ(1/2以外)
    r=4
    while P.cell(r,43).value is not None: r+=1
    for n in sorted(mk):
        if mk[n]!='1/2':
            P.cell(r,42).value=d;P.cell(r,42).number_format='m/d';P.cell(r,43).value=n; r+=1
    print(f'ADDED {date} 差枚{out}台 仕掛け', {k:sum(v==k for v in mk.values()) for k in ST})
    miss=[n for n in data if n not in st]
    if miss: print('NOTE 島図にない台番',miss)
def lay(wb,date,ch):
    H=wb['配置名'];ls=lays(H);d=D(date); assert d>H.cell(3,ls[-1]).value,'今の配置より前の日付'
    c=ls[-1]+1; cur=layout_of(H,ls[-1]); n0=len(cur)
    for p in ch.split(';'):
        if not p.strip(): continue
        rg,m=p.split('=',1); a,b=(rg.split('-')+[rg])[:2]
        for n in range(int(a),int(b)+1):
            assert n in cur,n
            cur[n]=m
    assert len(cur)==n0==540
    H.cell(3,c).value=d; H.cell(3,c).number_format='yyyy/m/d'
    for r in range(4,544): H.cell(r,c).value=cur[H.cell(r,1).value]
    setnames(wb); trend(wb); print('LAYOUT',date,len(blocks(cur)),'塊')
def hist(wb,date,s):
    W=wb['入替履歴']; rows=[x.split('|') for x in s.split(';') if x.strip()]; n=len(rows)
    old=[[ (W.cell(r,c).value,copy.copy(W.cell(r,c)._style)) for c in range(1,9)] for r in range(4,W.max_row+1)]
    tpl=[copy.copy(W.cell(4,c)._style) for c in range(1,9)]
    col={'新台':'FFF2CC','増台':'E2EFDA','減台':'FCE4D6','撤去':'D9D9D9','移動':'DDEBF7'}
    for i,row in enumerate(old):
        for c,(v,st) in enumerate(row,1):
            x=W.cell(4+n+i,c); x.value=f'=E{4+n+i}-D{4+n+i}' if c==6 and v is not None else v; x._style=st
    for i,(q,m,a,b,t,memo) in enumerate(rows):
        r=4+i
        for c,v in enumerate([D(date),q,m,int(a),int(b),f'=E{r}-D{r}',t,memo],1):
            x=W.cell(r,c); x._style=copy.copy(tpl[c-1]); x.value=v
        W.cell(r,2).fill=PatternFill('solid',fgColor=col.get(q,'FFFFFF'))
    print('HIST',n,'行')
def counts(a,b):
    def rd(f):
        o={}
        for r in csv.DictReader(open(f,encoding='utf-8-sig')):
            r={k.strip():(v or '').strip() for k,v in r.items() if k}
            if '46枚' in r.get('貸玉区分',''): o[re.sub(r'\s','',unicodedata.normalize('NFKC',r['機種名']))]=int(r['台数'])
        return o
    x,y=rd(a),rd(b); print('TOTAL',sum(x.values()),sum(y.values()))
    for k in sorted(set(x)|set(y)):
        if x.get(k,0)!=y.get(k,0): print('DIFF',k,x.get(k,0),'->',y.get(k,0))
def main():
    a=sys.argv[1:]
    if a[0]=='show': r=parse(a[1]); print(len(r),'台'); print(prose(a[1])); return
    if a[0]=='counts': return counts(a[1],a[2])
    wb=load_workbook(XL)
    if a[0]=='status':
        P,H=wb['貼り付け用'],wb['配置名']; print('LAST',P.cell(3,9).value.date()); c=lays(H)[-1]; print('配置',H.cell(3,c).value.date())
        for b in blocks(layout_of(H,c)): print(*b)
        return
    {'add':add,'layout':lay,'hist':hist}[a[0]](wb,*a[1:]); wb.save(XL)
if __name__=='__main__': main()
