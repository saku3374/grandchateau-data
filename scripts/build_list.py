import openpyxl,datetime as dt,sys
from openpyxl.styles import PatternFill,Font,Border,Side,Alignment
from openpyxl.utils import get_column_letter as L
src,out=sys.argv[1],sys.argv[2]
wb=openpyxl.load_workbook(src,data_only=True,read_only=True)
H=list(wb['履歴'].iter_rows(min_row=1,max_row=358,values_only=True))
ov={r[13]:r[14] for r in wb['略称'].iter_rows(min_row=2,max_row=21,values_only=True) if len(r)>14 and r[13] and r[14]}
isl={}
for r in wb['設置期間台帳'].iter_rows(min_row=1,max_row=120,values_only=True):
    if isinstance(r[0],int) and 489<=r[0]<=573: isl[r[0]]=r[2]
AB={r[0]:r[1] for r in wb['略称'].iter_rows(min_row=2,values_only=True) if r[0] and r[1]}
nm=lambda x:AB.get(x,x)
days=[]
for c in range(len(H[0])):
    d=H[0][c]
    if isinstance(d,dt.datetime):
        days.append(dict(d=d.date(),wd=H[1][c],kb=H[2][c],memo=H[3][c],
            s=[H[11+i][c] for i in range(85)],g=[H[101+i][c] for i in range(85)],
            m=[nm(H[187+i][c]) for i in range(85)],o=[H[273+i][c] for i in range(85)]))
days.sort(key=lambda x:x['d'])
cur=[None]*85
for i in range(85):
    for dd in reversed(days):
        if dd['m'][i]: cur[i]=dd['m'][i]; break
BANDS=[(10000,None,'7030A0','FFFF00'),(5000,9999,'FF0000','FFFFFF'),(4000,4999,'FFC000','000000'),(3000,3999,'FFE699','000000'),
       (2000,2999,'92D050','000000'),(1000,1999,'FFFF00','000000'),(1,999,'00B0F0','000000')]
def sfmt(v):
    if not isinstance(v,(int,float)): return None,None
    for lo,hi,f,c in BANDS:
        if v>=lo and (hi is None or v<=hi): return f,c
    if v==0: return None,'000000'
    return 'F2F2F2','C00000' if v<=-500 else '000000'
fill=lambda c:PatternFill('solid',fgColor=c)
thin=Side(style='thin',color='BFBFBF'); thick=Side(style='medium',color='000000'); pur=Side(style='medium',color='7030A0')
out_wb=openpyxl.Workbook(); out_wb.remove(out_wb.active)
for title,order in (('新しい順',list(reversed(days))),('古い順',days)):
    ws=out_wb.create_sheet(title)
    ws['A1']='台番';ws['B1']='今の機種'
    ws.column_dimensions['A'].width=5;ws.column_dimensions['B'].width=10
    for k,dd in enumerate(order):
        c=3+k*3
        tok=dd['kb']=='特日'
        ws.merge_cells(start_row=1,start_column=c,end_row=1,end_column=c+2)
        ws.merge_cells(start_row=2,start_column=c,end_row=2,end_column=c+2)
        ws.cell(1,c,f"{dd['d'].month}/{dd['d'].day}({dd['wd'] or ''})")
        ws.cell(2,c,dd['memo'] or ('特日' if tok else ''))
        for j,t in enumerate(('機種','差枚','G')):
            x=ws.cell(3,c+j,t); x.font=Font(size=8,color='808080'); x.alignment=Alignment(horizontal='center')
        for rr in (1,2):
            x=ws.cell(rr,c); x.alignment=Alignment(horizontal='center'); x.font=Font(bold=(rr==1),size=9,color='C00000' if tok else '000000')
            if tok:
                for j in range(3): ws.cell(rr,c+j).fill=fill('FCE4EC')
        ws.column_dimensions[L(c)].width=4.5;ws.column_dimensions[L(c+1)].width=6.5;ws.column_dimensions[L(c+2)].width=5.5
        six=dd['d'].day%10==6
        for i in range(85):
            r=4+i; m,s,g,o=dd['m'][i],dd['s'][i],dd['g'][i],dd['o'][i]
            diff=bool(m and m!=cur[i]); a=ws.cell(r,c,m if diff else None); a.font=Font(size=8,bold=bool(m and m!=cur[i]),color='000000' if m and m!=cur[i] else '808080')
            s=s if isinstance(g,(int,float)) and g>0 else None; b=ws.cell(r,c+1,s if isinstance(s,(int,float)) else None); b.number_format='+#,##0;-#,##0;0'
            f,fc=sfmt(s)
            if f: b.fill=fill(f)
            b.font=Font(size=9,color=fc or '000000',bold=isinstance(s,(int,float)) and s>=5000)
            gg=ws.cell(r,c+2,g if isinstance(g,(int,float)) and g>0 else None); gg.number_format='#,##0'; gg.font=Font(size=8)
            th=ov.get(m) or (7000 if six else 6000)
            if isinstance(g,(int,float)) and g>=th: gg.fill=fill('F4B183'); gg.font=Font(size=8,bold=True)
            if m and m!=cur[i]:
                a.fill=fill('D9D9D9')
                if not f: b.fill=fill('D9D9D9')
            bot=thick if i<84 and isl.get(489+i)!=isl.get(490+i) else thin
            for j,x in enumerate((a,b,gg)):
                x.border=Border(left=thick if j==0 else thin,right=thin,top=thin,bottom=bot)
            if o:
                for j,x in enumerate((a,b,gg)):
                    x.border=Border(left=pur if j==0 else None,right=pur if j==2 else None,top=pur,bottom=pur)
    for i in range(85):
        r=4+i
        ws.cell(r,1,489+i).font=Font(bold=True,size=9); ws.cell(r,2,cur[i]).font=Font(size=9)
        bot=thick if i<84 and isl.get(489+i)!=isl.get(490+i) else thin
        for cc in (1,2): ws.cell(r,cc).border=Border(right=thin,bottom=bot)
        ws.row_dimensions[r].height=15
    ws.freeze_panes='C4'
out_wb.save(out)
print(len(days),days[0]['d'],days[-1]['d'],len(ov),len(isl))
