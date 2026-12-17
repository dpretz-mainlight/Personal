#!/usr/bin/env python3
"""Build the annual Rental Budget vs Actual (net of credits) workbook with a
prior-year quarter comparison tab and YoY % (net actuals) on the Summary tab.

Input JSON schema:
{
  "target_year": 2026,
  "closed_through_month": 5,            # months 1..N closed/actual; >N = booked pipeline
  "data": { "DE":[ {budget,end_billed,end_credited,projected,projected_unconfirmed} x12 ], "NV":[...], "NJ":[...] },
  "prior_year": 2025,
  "prior_data": { "DE":[ {budget,end_billed,end_credited} x12 ], "NV":[...], "NJ":[...] }   # optional
}
A prior-year MONTH is auto-flagged "incomplete" when its summed end_billed == 0 while
budget > 0 (month-end snapshot never captured). Any quarter containing such a month is
flagged, and its YoY % is suppressed (n/a).
"""
import argparse, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

MONTHS=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
SITES=[('DE','Delaware'),('NV','Nevada'),('NJ','New Jersey')]
FONT='Arial'
navy='1F3864';teal='2E75B6';lgrey='D9E1F2';band='EAF0FA';white='FFFFFF';amber='FFF2CC'
thin=Side(style='thin',color='BFBFBF')
border=Border(left=thin,right=thin,top=thin,bottom=thin)
CUR='$#,##0;($#,##0);"-"';PCT='0.0%;(0.0%);"-"'

def c(ws,r,col,v,bold=False,color='000000',size=10,fill=None,align='right',num=None,wrap=False,bd=True):
    x=ws.cell(row=r,column=col,value=v)
    x.font=Font(name=FONT,bold=bold,color=color,size=size)
    x.alignment=Alignment(horizontal=align,vertical='center',wrap_text=wrap)
    if fill:x.fill=PatternFill('solid',start_color=fill)
    if num:x.number_format=num
    if bd:x.border=border
    return x

def build(payload,out):
    yr=payload['target_year']; closed=payload['closed_through_month']; D=payload['data']
    pyr=payload.get('prior_year'); PD=payload.get('prior_data')
    has_py = pyr is not None and PD is not None
    def g(src,site,m,key): return (src[site][m].get(key) if src[site][m] else 0) or 0

    wb=Workbook()

    # ---------------- DATA SHEET ----------------
    ds=wb.active; ds.title='Data'; ds.sheet_view.showGridLines=False
    HDR=['Site','Month','Budget','Gross Billed (end_billed)','Credits (end_credited)','Booked Confirmed (projected)','Booked Tentative (unconfirmed)','Net Actual / Booked']
    def write_block(top,year,src,closed_through,pipeline):
        c(ds,top,1,f'SOURCE — mli_site_budgets (order_type_id=1, RENT) — {year}',bold=True,color=white,size=11,fill=navy,align='left',bd=False)
        ds.merge_cells(start_row=top,start_column=1,end_row=top,end_column=8)
        for j,h in enumerate(HDR,1): c(ds,top+1,j,h,bold=True,color=white,fill=teal,align='center',wrap=True)
        rm={}; r=top+2
        for code,_ in SITES:
            for m in range(12):
                rm[(code,m)]=r; isclosed=(m+1)<=closed_through
                c(ds,r,1,code,align='center'); c(ds,r,2,MONTHS[m],align='center')
                c(ds,r,3,g(src,code,m,'budget'),color='0000FF',num=CUR)
                c(ds,r,4,(g(src,code,m,'end_billed') if isclosed else None),color='0000FF',num=CUR)
                c(ds,r,5,(g(src,code,m,'end_credited') if isclosed else None),color='0000FF',num=CUR)
                if pipeline:
                    c(ds,r,6,(None if isclosed else g(src,code,m,'projected')),color='0000FF',num=CUR)
                    c(ds,r,7,(None if isclosed else g(src,code,m,'projected_unconfirmed')),color='0000FF',num=CUR)
                    c(ds,r,8,(f'=D{r}-E{r}' if isclosed else f'=F{r}'),num=CUR)
                else:
                    c(ds,r,6,None); c(ds,r,7,None); c(ds,r,8,f'=D{r}-E{r}',num=CUR)
                r+=1
        return rm,r
    cur_rm,next_r=write_block(1,yr,D,closed,True)
    prior_rm=None
    if has_py:
        prior_rm,next_r=write_block(next_r+1,pyr,PD,12,False)
    for j,w in enumerate([8,8,13,20,18,20,20,18],1): ds.column_dimensions[get_column_letter(j)].width=w

    def ref(rm,code,m,col): return f"Data!{get_column_letter(col)}{rm[(code,m)]}"
    def s3(rm,m,col): return "+".join(ref(rm,cd,m,col) for cd,_ in SITES)

    # prior-year incompleteness (auto-detect)
    py_mon_incomplete=[False]*12; py_q_incomplete=[False]*4
    if has_py:
        for m in range(12):
            eb=sum(g(PD,cd,m,'end_billed') for cd,_ in SITES); bd=sum(g(PD,cd,m,'budget') for cd,_ in SITES)
            py_mon_incomplete[m]= (eb==0 and bd>0)
        for q in range(4):
            py_q_incomplete[q]=any(py_mon_incomplete[q*3+i] for i in range(3))

    # ---------------- PRIOR YEAR TAB ----------------
    py_q_netcell={}; py_year_netcell=None
    if has_py:
        pt=wb.create_sheet(f'Prior Year {pyr}'); pt.sheet_view.showGridLines=False
        for col,w in zip('ABCDEFG',[16,14,14,12,14,12,30]): pt.column_dimensions[col].width=w
        c(pt,1,1,f'PRIOR YEAR {pyr} — RENTAL REVENUE BY QUARTER (NET OF CREDITS)',bold=True,color=white,size=13,fill=navy,align='left',bd=False)
        pt.merge_cells('A1:G1')
        c(pt,2,1,'Actuals from RA month-end snapshots. Quarters with missing month-end data are flagged and understated.',color='000000',size=9,align='left',bd=False)
        pt.merge_cells('A2:G2')
        for j,h in enumerate(['Period','Budget','Gross Billed','Credits','Net Revenue','Attainment','Data Status'],1):
            c(pt,4,j,h,bold=True,color=white,fill=teal,align='center',wrap=True)
        rr=5
        for q in range(4):
            a=q*3; fl=band if q%2 else None
            mr=[prior_rm[(cd,a+i)] for cd,_ in SITES for i in range(3)]  # not used directly
            # sum via Data refs for the 3 months across 3 sites
            def qsum(col): return "+".join(f'Data!{get_column_letter(col)}{prior_rm[(cd,a+i)]}' for cd,_ in SITES for i in range(3))
            c(pt,rr,1,f'Q{q+1} {pyr}',bold=True,align='left',fill=fl)
            c(pt,rr,2,f'={qsum(3)}',num=CUR,fill=fl)
            c(pt,rr,4,f'={qsum(5)}',num=CUR,fill=fl)
            c(pt,rr,5,f'={qsum(8)}',num=CUR,fill=fl)            # net
            c(pt,rr,3,f'=E{rr}+D{rr}',num=CUR,fill=fl)          # gross = net + credits
            c(pt,rr,6,f'=IF(B{rr}=0,"-",E{rr}/B{rr})',num=PCT,fill=fl)
            miss=[MONTHS[a+i] for i in range(3) if py_mon_incomplete[a+i]]
            status=(f'INCOMPLETE — missing {", ".join(miss)}' if miss else 'Complete')
            c(pt,rr,7,status,align='left',color=('C00000' if miss else '2E7D32'),fill=(amber if miss else fl),wrap=True)
            py_q_netcell[q]=f"'Prior Year {pyr}'!E{rr}"
            rr+=1
        # full year
        c(pt,rr,1,f'FULL YEAR {pyr}',bold=True,color=white,fill=navy)
        for k,L in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]:
            c(pt,rr,k,f'=SUM({L}5:{L}{rr-1})',bold=True,color=white,fill=navy,num=CUR)
        c(pt,rr,6,f'=IF(B{rr}=0,"-",E{rr}/B{rr})',bold=True,color=white,fill=navy,num=PCT)
        anymiss=any(py_mon_incomplete)
        c(pt,rr,7,('INCOMPLETE — see flagged quarters' if anymiss else 'Complete'),bold=True,color=white,align='left',fill=navy)
        py_year_netcell=f"'Prior Year {pyr}'!E{rr}"

    # ---------------- SUMMARY SHEET ----------------
    sm=wb.create_sheet('Summary'); sm.sheet_view.showGridLines=False
    for col,w in zip('ABCDEFGH',[22,13,14,12,14,13,12,18]): sm.column_dimensions[col].width=w
    c(sm,1,1,f'MAIN LIGHT, LLC — RENTAL REVENUE: BUDGET vs ACTUAL (NET OF CREDITS) — {yr}',bold=True,color=white,size=14,fill=navy,align='left',bd=False)
    sm.merge_cells('A1:H1'); sm.row_dimensions[1].height=24
    sub=('Full year actual, net of customer credits' if closed>=12
         else f'Jan–{MONTHS[closed-1]} actual (net of credits) • {MONTHS[closed]}–Dec booked pipeline')
    c(sm,2,1,f'{sub} • Sites: DE + NV + NJ • Order type: RENT',color=white,size=10,fill=teal,align='left',bd=False)
    sm.merge_cells('A2:H2')

    row=4; c(sm,row,1,'BY MONTH & QUARTER',bold=True,color=navy,size=12,align='left',bd=False); row+=1
    for j,h in enumerate(['Period','Budget','Gross Billed','Credits','Net Revenue','Variance ($)','Attainment','Basis'],1):
        c(sm,row,j,h,bold=True,color=white,fill=teal,align='center',wrap=True)
    mhead=row; month_rows={}; q_rows={}; rr=row+1
    for q in range(4):
        qm=[]
        for mi in range(3):
            m=q*3+mi; isclosed=(m+1)<=closed; fl=band if mi%2 else None
            month_rows[m]=rr; qm.append(rr)
            bcol=f'B{rr}';crcol=f'D{rr}';ncol=f'E{rr}'
            c(sm,rr,1,f'{MONTHS[m]} {yr}',align='left',fill=fl)
            c(sm,rr,2,f'={s3(cur_rm,m,3)}',num=CUR,fill=fl)
            c(sm,rr,3,f'={ncol}+{crcol}',num=CUR,fill=fl)
            c(sm,rr,4,f'={s3(cur_rm,m,5)}',num=CUR,fill=fl)
            c(sm,rr,5,f'={s3(cur_rm,m,8)}',num=CUR,fill=fl)
            c(sm,rr,6,f'={ncol}-{bcol}',num=CUR,fill=fl)
            c(sm,rr,7,f'=IF({bcol}=0,"-",{ncol}/{bcol})',num=PCT,fill=fl)
            if isclosed: basis,bc='Actual (billed)','000000'
            else:
                anypipe=any((g(D,cd,m,'projected') or g(D,cd,m,'projected_unconfirmed')) for cd,_ in SITES)
                basis,bc=(('Booked pipeline','BF8F00') if anypipe else ('No pipeline yet','808080'))
            c(sm,rr,8,basis,align='center',color=bc,fill=fl); rr+=1
        q_rows[q]=rr; a,b=qm[0],qm[-1]
        c(sm,rr,1,f'Q{q+1} {yr}',bold=True,color=white,fill=teal)
        for k,L in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]: c(sm,rr,k,f'=SUM({L}{a}:{L}{b})',bold=True,color=white,fill=teal,num=CUR)
        c(sm,rr,6,f'=E{rr}-B{rr}',bold=True,color=white,fill=teal,num=CUR)
        c(sm,rr,7,f'=IF(B{rr}=0,"-",E{rr}/B{rr})',bold=True,color=white,fill=teal,num=PCT)
        allc=all((q*3+mi+1)<=closed for mi in range(3))
        c(sm,rr,8,('Actual' if allc else 'Mixed/Pipeline'),bold=True,color=white,align='center',fill=teal); rr+=1
    yrow=rr
    c(sm,rr,1,f'FULL YEAR {yr}',bold=True,color=white,fill=navy)
    for k,L in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]:
        cells="+".join(f'{L}{month_rows[m]}' for m in range(12)); c(sm,rr,k,f'={cells}',bold=True,color=white,fill=navy,num=CUR)
    c(sm,rr,6,f'=E{rr}-B{rr}',bold=True,color=white,fill=navy,num=CUR)
    c(sm,rr,7,f'=IF(B{rr}=0,"-",E{rr}/B{rr})',bold=True,color=white,fill=navy,num=PCT)
    c(sm,rr,8,('Actual' if closed>=12 else 'Mixed'),bold=True,color=white,align='center',fill=navy)

    # ---- Quarter summary w/ tentative upside ----
    row=yrow+3; c(sm,row,1,'QUARTER SUMMARY — incl. tentative pipeline upside',bold=True,color=navy,size=12,align='left',bd=False); row+=1
    for j,h in enumerate(['Period','Budget','Net (Confirmed)','+ Tentative Holds','Net incl. Tentative','Attainment (Conf.)','Attain (incl. Tent.)'],1):
        c(sm,row,j,h,bold=True,color=white,fill=teal,align='center',wrap=True)
    qs=row+1
    def tent_q(q): return "+".join(f'({s3(cur_rm,q*3+mi,7)})' for mi in range(3))
    for q in range(4):
        x=qs+q; src=q_rows[q]; fl=band if q%2 else None
        c(sm,x,1,f'Q{q+1} {yr}',align='left',fill=fl,bold=True)
        c(sm,x,2,f'=B{src}',num=CUR,fill=fl); c(sm,x,3,f'=E{src}',num=CUR,fill=fl)
        c(sm,x,4,f'={tent_q(q)}',num=CUR,fill=fl); c(sm,x,5,f'=C{x}+D{x}',num=CUR,fill=fl)
        c(sm,x,6,f'=IF(B{x}=0,"-",C{x}/B{x})',num=PCT,fill=fl); c(sm,x,7,f'=IF(B{x}=0,"-",E{x}/B{x})',num=PCT,fill=fl)
    yx=qs+4
    c(sm,yx,1,f'FULL YEAR {yr}',bold=True,color=white,fill=navy)
    c(sm,yx,2,f'=SUM(B{qs}:B{qs+3})',bold=True,color=white,fill=navy,num=CUR)
    c(sm,yx,3,f'=SUM(C{qs}:C{qs+3})',bold=True,color=white,fill=navy,num=CUR)
    c(sm,yx,4,f'=SUM(D{qs}:D{qs+3})',bold=True,color=white,fill=navy,num=CUR)
    c(sm,yx,5,f'=C{yx}+D{yx}',bold=True,color=white,fill=navy,num=CUR)
    c(sm,yx,6,f'=IF(B{yx}=0,"-",C{yx}/B{yx})',bold=True,color=white,fill=navy,num=PCT)
    c(sm,yx,7,f'=IF(B{yx}=0,"-",E{yx}/B{yx})',bold=True,color=white,fill=navy,num=PCT)

    # ---- YoY vs Prior Year (NET ACTUALS) ----
    yoy_top=yx+3
    if has_py:
        c(sm,yoy_top,1,f'YEAR-OVER-YEAR — NET REVENUE vs {pyr} (Actuals)',bold=True,color=navy,size=12,align='left',bd=False); 
        hrow=yoy_top+1
        for j,h in enumerate(['Period',f'{yr} Net',f'{pyr} Net','YoY Δ %','Note'],1):
            c(sm,hrow,j,h,bold=True,color=white,fill=teal,align='center',wrap=True)
        yy=hrow+1
        for q in range(4):
            x=yy+q; fl=band if q%2 else None; src=q_rows[q]
            c(sm,x,1,f'Q{q+1}',bold=True,align='left',fill=fl)
            c(sm,x,2,f'=E{src}',num=CUR,fill=fl)
            c(sm,x,3,f'={py_q_netcell[q]}',num=CUR,fill=fl)
            cy_future=(q*3+1)>closed
            cy_mixed=not all((q*3+mi+1)<=closed for mi in range(3)) and not cy_future
            if py_q_incomplete[q]:
                c(sm,x,4,'n/a',align='center',color='C00000',fill=fl)
                c(sm,x,5,f'Prior-year Q{q+1} data incomplete — not comparable',align='left',color='C00000',fill=fl,wrap=True)
            elif cy_future:
                c(sm,x,4,'n/a',align='center',color='808080',fill=fl)
                c(sm,x,5,f'{yr} Q{q+1} not started (no actuals yet)',align='left',color='808080',fill=fl,wrap=True)
            else:
                c(sm,x,4,f'=IF(C{x}=0,"-",B{x}/C{x}-1)',num=PCT,align='center',fill=fl)
                c(sm,x,5,('Includes booked pipeline for open month(s)' if cy_mixed else ''),align='left',fill=fl,wrap=True)
        # full year row
        x=yy+4
        c(sm,x,1,'Full Year',bold=True,color=white,fill=navy)
        c(sm,x,2,f'=E{yrow}',bold=True,color=white,fill=navy,num=CUR)
        c(sm,x,3,f'={py_year_netcell}',bold=True,color=white,fill=navy,num=CUR)
        if any(py_q_incomplete):
            c(sm,x,4,'n/a',bold=True,color=white,align='center',fill=navy)
            c(sm,x,5,f'{pyr} full-year actuals incomplete — not comparable',bold=True,color=white,align='left',fill=navy,wrap=True)
        else:
            c(sm,x,4,f'=IF(C{x}=0,"-",B{x}/C{x}-1)',bold=True,color=white,num=PCT,align='center',fill=navy)
            c(sm,x,5,'',fill=navy)
        notes_anchor=x+2
    else:
        notes_anchor=yx+3

    # ---- Notes ----
    nr=notes_anchor
    notes=[
     'METHODOLOGY & NOTES',
     '• Source: Rental Advantage mli_site_budgets, order_type_id = 1 (RENT). Rental contracts only — excludes Used Sales, Sub-Rental, Service, Production.',
     '• Net Revenue = Gross Billed (end_billed) − Customer Credits (end_credited). Credits are backed out of the corresponding month.',
     '• Sites: Delaware (1) + Nevada (3) + New Jersey (5). Corporate/MC (7) carries no rental revenue. FL and TN (closed 7/1/25) excluded.',
     '• Closed months shown at actual (net of credits). Not-yet-closed months use BOOKED PIPELINE = confirmed booked orders (RA "projected"); no credits on pipeline.',
     '• Tentative holds = RA "projected_unconfirmed", shown as upside in the Quarter Summary only.',
     '• YoY compares NET ACTUALS by quarter vs the prior year. Where prior-year month-end data is missing (incomplete quarter) or the current-year quarter has not started, YoY is shown as n/a. See the Prior Year tab.',
     '• Variance ($) = Net Revenue − Budget. Attainment = Net Revenue ÷ Budget.',
    ]
    c(sm,nr,1,notes[0],bold=True,color=navy,size=11,align='left',bd=False)
    for i,t in enumerate(notes[1:],1):
        c(sm,nr+i,1,t,size=9,align='left',bd=False,wrap=True); sm.merge_cells(start_row=nr+i,start_column=1,end_row=nr+i,end_column=8)

    # ---- Chart ----
    ch=BarChart(); ch.type='col'; ch.title=f'Rental Revenue — Budget vs Net by Month ({yr})'; ch.height=7.5; ch.width=20
    bud=Reference(sm,min_col=2,max_col=2,min_row=mhead,max_row=month_rows[11])
    net=Reference(sm,min_col=5,max_col=5,min_row=mhead,max_row=month_rows[11])
    cats=Reference(sm,min_col=1,min_row=month_rows[0],max_row=month_rows[11])
    ch.add_data(bud,titles_from_data=True); ch.add_data(net,titles_from_data=True); ch.set_categories(cats)
    ch.y_axis.numFmt='$#,##0'; ch.y_axis.title='Revenue ($)'; sm.add_chart(ch,'J5')

    # ---------------- BY SITE SHEET ----------------
    bs=wb.create_sheet('By Site'); bs.sheet_view.showGridLines=False
    for col,w in zip('ABCDEFG',[14,13,14,12,14,13,12]): bs.column_dimensions[col].width=w
    c(bs,1,1,f'RENTAL BUDGET vs ACTUAL (NET OF CREDITS) — BY SITE — {yr}',bold=True,color=white,size=13,fill=navy,align='left',bd=False)
    bs.merge_cells('A1:G1'); rr=3
    for code,name in SITES:
        c(bs,rr,1,f'{name} ({code})',bold=True,color=white,fill=teal,align='left'); bs.merge_cells(start_row=rr,start_column=1,end_row=rr,end_column=7); rr+=1
        for j,h in enumerate(['Month','Budget','Gross Billed','Credits','Net Revenue','Attainment','Basis'],1):
            c(bs,rr,j,h,bold=True,color=navy,fill=lgrey,align='center',wrap=True)
        msr={}; r0=rr+1
        for m in range(12):
            x=r0+m; isclosed=(m+1)<=closed; fl=band if m%2 else None; msr[m]=x
            c(bs,x,1,MONTHS[m],align='left',fill=fl)
            c(bs,x,2,f'={ref(cur_rm,code,m,3)}',num=CUR,fill=fl)
            c(bs,x,3,f'=E{x}+D{x}',num=CUR,fill=fl)
            c(bs,x,4,f'={ref(cur_rm,code,m,5)}',num=CUR,fill=fl)
            c(bs,x,5,f'={ref(cur_rm,code,m,8)}',num=CUR,fill=fl)
            c(bs,x,6,f'=IF(B{x}=0,"-",E{x}/B{x})',num=PCT,fill=fl)
            c(bs,x,7,('Actual' if isclosed else 'Pipeline'),align='center',color=('000000' if isclosed else 'BF8F00'),fill=fl)
        sub=r0+12
        for k,(lb,a,b) in enumerate([('Q1',msr[0],msr[2]),('Q2',msr[3],msr[5]),('Q3',msr[6],msr[8]),('Q4',msr[9],msr[11]),('FULL YEAR',msr[0],msr[11])]):
            x=sub+k; isyr='FULL' in lb; fill=navy if isyr else lgrey; col='FFFFFF' if isyr else '000000'
            c(bs,x,1,lb,bold=True,fill=fill,color=col,align='left')
            for kk,L in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]:
                if isyr:
                    cells="+".join(f'{L}{msr[mm]}' for mm in range(12)); c(bs,x,kk,f'={cells}',bold=True,fill=fill,color=col,num=CUR)
                else:
                    c(bs,x,kk,f'=SUM({L}{a}:{L}{b})',bold=True,fill=fill,color=col,num=CUR)
            c(bs,x,6,f'=IF(B{x}=0,"-",E{x}/B{x})',bold=True,fill=fill,color=col,num=PCT); c(bs,x,7,'',fill=fill)
        rr=sub+6

    order={'Summary':0,'By Site':1}
    if has_py: order[f'Prior Year {pyr}']=2
    order['Data']=3
    wb._sheets.sort(key=lambda s:order[s.title]); wb.active=0
    wb.save(out); return out

if __name__=='__main__':
    ap=argparse.ArgumentParser(); ap.add_argument('--data',required=True); ap.add_argument('--output',required=True)
    a=ap.parse_args(); print(build(json.load(open(a.data)),a.output))
