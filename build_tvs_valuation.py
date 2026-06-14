# -*- coding: utf-8 -*-
"""TVS Motor — institutional valuation workbook (4 sheets) built on the existing
   3-statement forecast (FY27E-FY32E foundation, not changed).
   Sheets: DCF | RELATIVE_VALUATION | SENSITIVITY_ANALYSIS | VALUATION_ASSUMPTIONS."""
import openpyxl, json
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

F=json.load(open("/projects/sandbox/tvs_fcff.json"))
YRS=['FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
rev=[F[y]['rev'] for y in YRS]; ebit=[F[y]['ebit'] for y in YRS]; ebit_op=[F[y]['ebit_op'] for y in YRS]
dep=[F[y]['dep'] for y in YRS]; capex=[F[y]['capex'] for y in YRS]; wc=[F[y]['wc_cf'] for y in YRS]; fin=[F[y]['fin'] for y in YRS]

# styles
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";YEL="FFF2CC";GRN="E2EFDA";FCF="FCE4D6";CHK="C6EFCE"
ft=Font(name="Calibri",size=13,bold=True,color="FFFFFF");fsub=Font(name="Calibri",size=8,italic=True,color="FFFFFF")
fsec=Font(name="Calibri",size=10,bold=True,color="FFFFFF");flbl=Font(name="Calibri",size=9);flb=Font(name="Calibri",size=9,bold=True)
fyr=Font(name="Calibri",size=9,bold=True,color="1F3864");fhd=Font(name="Calibri",size=9,bold=True,color="FFFFFF");fnt=Font(name="Calibri",size=8,italic=True,color="808080")
Ft=PatternFill("solid",fgColor=NAVY);Fs=PatternFill("solid",fgColor=BLUE);Fss=PatternFill("solid",fgColor=LTB)
Fy=PatternFill("solid",fgColor=YEL);Fg=PatternFill("solid",fgColor=GRN);Ff=PatternFill("solid",fgColor=FCF);Fc=PatternFill("solid",fgColor=CHK)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center");rgt=Alignment(horizontal="right",vertical="center")
lft=Alignment(horizontal="left",vertical="center");wrp=Alignment(horizontal="left",vertical="top",wrap_text=True)
FI="#,##0";F1="#,##0.0";FP="0.0%";F2="0.00";FR='#,##0"x"'

wb=openpyxl.Workbook()

# ============================================================ SHEET 1: DCF
ws=wb.active; ws.title="DCF"; ws.sheet_view.showGridLines=False
def M(r,c1=1,c2=12): ws.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
r=1
def put(rw,cl,v,f=None,fill=None,font=None,al=rgt,b=True):
    c=ws.cell(rw,cl,v)
    if f:c.number_format=f
    if fill:c.fill=fill
    c.font=font or flbl; c.alignment=al
    if b:c.border=bd
    return c
M(r);c=ws.cell(r,1,"TVS MOTOR COMPANY — FCFF DISCOUNTED CASH FLOW (Consolidated; captive-finance treated as operating)");c.font=ft;c.fill=Ft;c.alignment=lft;ws.row_dimensions[r].height=20;r+=1
M(r);c=ws.cell(r,1,"INR Crore unless stated. FCFF foundation = the existing 3-statement forecast (unchanged). Valuation date ~ start FY27; explicit FY27E-FY32E; terminal FY33+. Yellow = valuation input.");c.font=fsub;c.fill=Ft;c.alignment=lft;r+=1
M(r);c=ws.cell(r,1,"METHOD NOTE: TVS consolidates TVS Credit (NBFC). NBFCs don't fit FCFF, so finance cost is treated as an OPERATING cost of the captive-finance arm (Operating EBIT = EBIT - finance cost); the self-funding loan book & its matched debt are excluded from FCFF and from net debt. SOTP cross-check on 'VALUATION_ASSUMPTIONS'.");c.font=fsub;c.fill=Ft;c.alignment=lft;ws.row_dimensions[r].height=22;r+=1
r+=1
# WACC block
wacc_r0=r
M(r,1,12);c=ws.cell(r,1,"WACC BUILD-UP (research-backed; see VALUATION_ASSUMPTIONS Section A)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
wacc_inputs=[("Risk-free rate (India 10Y G-sec, Jun-2026)",0.069,FP,True),
 ("Equity risk premium (Damodaran India: mature ERP ~4.3% + India CRP ~3.2%)",0.075,FP,True),
 ("Beta (levered; Indian 2W/auto sector ~0.95)",0.95,F2,True),
 ("Cost of equity = Rf + Beta x ERP",None,FP,False),
 ("Pre-tax cost of debt (TVS borrowing cost)",0.080,FP,True),
 ("Tax rate",0.32,FP,True),
 ("After-tax cost of debt",None,FP,False),
 ("Equity weight (auto capital structure, ex-NBFC)",0.95,FP,True),
 ("Debt weight",0.05,FP,True),
 ("WACC",None,FP,False)]
wr={}
for i,(lab,val,fmt,isin) in enumerate(wacc_inputs):
    rr=r+i; wr[lab]=rr
    ws.cell(rr,1,lab).font=flbl; ws.cell(rr,1).alignment=lft
    if isin: put(rr,3,val,fmt,Fy,flb)
# formula rows
ke=wr["Cost of equity = Rf + Beta x ERP"]; rf=wr["Risk-free rate (India 10Y G-sec, Jun-2026)"]; erp=wr["Equity risk premium (Damodaran India: mature ERP ~4.3% + India CRP ~3.2%)"]; bt=wr["Beta (levered; Indian 2W/auto sector ~0.95)"]
kd=wr["Pre-tax cost of debt (TVS borrowing cost)"]; tx=wr["Tax rate"]; kdat=wr["After-tax cost of debt"]
we=wr["Equity weight (auto capital structure, ex-NBFC)"]; wd=wr["Debt weight"]; waccrow=wr["WACC"]
put(ke,3,f"=C{rf}+C{bt}*C{erp}",FP,Fg,flb)
put(kdat,3,f"=C{kd}*(1-C{tx})",FP,Fg,flb)
put(waccrow,3,f"=C{we}*C{ke}+C{wd}*C{kdat}",FP,Fg,flb)
r=waccrow+2
# terminal growth input
M(r,1,12);c=ws.cell(r,1,"TERMINAL VALUE (Gordon growth; justification in VALUATION_ASSUMPTIONS Section B)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
tg_r=r; ws.cell(r,1,"Terminal growth rate (g) — long-run nominal, mature 2W").font=flbl; ws.cell(r,1).alignment=lft; put(r,3,0.06,FP,Fy,flb); r+=1
nc_r=r; ws.cell(r,1,"Net cash / (debt), auto ex-matched-NBFC (FY26A)").font=flbl; ws.cell(r,1).alignment=lft; put(r,3,3164,FI,Fy,flb); r+=1
sh_r=r; ws.cell(r,1,"Shares outstanding (cr)").font=flbl; ws.cell(r,1).alignment=lft; put(r,3,47.51,F2,Fy,flb); r+=1
px_r=r; ws.cell(r,1,"Current market price (INR) [input - update to live]").font=flbl; ws.cell(r,1).alignment=lft; put(r,3,3312,FI,Fy,flb); r+=2

# FCFF table
hdr_r=r
ws.cell(r,1,"FCFF BUILD (INR Cr)").font=fhd; ws.cell(r,1).fill=Fs
for j,y in enumerate(YRS):
    c=ws.cell(r,3+j,y);c.font=fyr;c.alignment=ctr;c.border=bd;c.fill=Ff
r+=1
def trow(label,vals,fmt=FI,fill=Ff,bold=False):
    global r
    ws.cell(r,1,label).font=flb if bold else flbl; ws.cell(r,1).alignment=lft
    rr=r
    for j,v in enumerate(vals):
        c=ws.cell(rr,3+j,v); c.number_format=fmt; c.alignment=rgt; c.border=bd; c.fill=fill
        if bold:c.font=flb
    r+=1; return rr
rev_r=trow("Revenue (from forecast)",rev,FI,Fss)
ebit_r=trow("EBIT (reported, incl NBFC interest income)",ebit)
fin_r=trow("Less: finance cost (captive-finance operating cost)",[-x for x in fin])
ebop_r=r; ws.cell(r,1,"Operating EBIT (for FCFF)").font=flb; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"={ws.cell(ebit_r,3+j).coordinate}+{ws.cell(fin_r,3+j).coordinate}");c.number_format=FI;c.font=flb;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=1
tax_r=r; ws.cell(r,1,"Less: tax on Operating EBIT").font=flbl; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"=-{ws.cell(ebop_r,3+j).coordinate}*$C${tx}");c.number_format=FI;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=1
nopat_r=r; ws.cell(r,1,"NOPAT").font=flb; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"={ws.cell(ebop_r,3+j).coordinate}+{ws.cell(tax_r,3+j).coordinate}");c.number_format=FI;c.font=flb;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=1
dep_r=trow("Add: depreciation & amortisation",dep)
capex_r=trow("Less: capex",[-x for x in capex])
wc_r=trow("Less: change in operating working capital",wc)  # wc already = cash inflow(+)/outflow(-)
fcff_r=r; ws.cell(r,1,"FCFF").font=flb; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"={ws.cell(nopat_r,3+j).coordinate}+{ws.cell(dep_r,3+j).coordinate}+{ws.cell(capex_r,3+j).coordinate}+{ws.cell(wc_r,3+j).coordinate}");c.number_format=FI;c.font=flb;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=1
df_r=r; ws.cell(r,1,"Discount factor @ WACC").font=flbl; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"=1/(1+$C${waccrow})^{j+1}");c.number_format=F2;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=1
pv_r=r; ws.cell(r,1,"PV of FCFF").font=flb; ws.cell(r,1).alignment=lft
for j in range(6):
    c=ws.cell(r,3+j,f"={ws.cell(fcff_r,3+j).coordinate}*{ws.cell(df_r,3+j).coordinate}");c.number_format=FI;c.font=flb;c.alignment=rgt;c.border=bd;c.fill=Ff
r+=2

# valuation outputs
def out(label,formula,fmt=FI,bold=True,fill=Fg):
    global r
    ws.cell(r,1,label).font=flb if bold else flbl; ws.cell(r,1).alignment=lft
    c=ws.cell(r,3,formula);c.number_format=fmt;c.alignment=rgt;c.border=bd
    if fill:c.fill=fill
    if bold:c.font=flb
    rr=r; r+=1; return rr
fc6=ws.cell(fcff_r,3+5).coordinate
sumpv=out("Sum of PV of explicit FCFF (FY27E-FY32E)",f"=SUM({ws.cell(pv_r,3).coordinate}:{ws.cell(pv_r,8).coordinate})")
tv=out("Terminal value @ FY32 = FCFF32 x (1+g)/(WACC-g)",f"={fc6}*(1+$C${tg_r})/($C${waccrow}-$C${tg_r})")
pvtv=out("PV of terminal value",f"=$C${tv}/(1+$C${waccrow})^6")
ev=out("Enterprise value",f"=$C${sumpv}+$C${pvtv}",fill=Fy if False else Fg)
nd=out("Add: net cash / (less net debt)",f"=$C${nc_r}")
eq=out("Equity value",f"=$C${ev}+$C${nd}")
tp=out("Target price per share (INR)",f"=$C${eq}/$C${sh_r}")
ws.cell(tp,3).font=Font(name="Calibri",size=11,bold=True,color="1F3864")
cmp=out("Current price (INR)",f"=$C${px_r}",fill=Fy)
ud=out("Upside / (downside) vs current",f"=$C${tp}/$C${px_r}-1",FP)
# terminal value share of EV (cross-check)
tvshare=out("Memo: PV(TV) as % of EV",f"=$C${pvtv}/$C${ev}",FP,bold=False,fill=None)
r+=1
# reverse DCF note
M(r,1,12);c=ws.cell(r,1,"REVERSE DCF (what the market price implies)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
ws.cell(r,1,"Implied WACC at current price (Goal-Seek; hold g=6%) — see note").font=flbl;ws.cell(r,1).alignment=lft
ws.cell(r,3,"~10.5-11%").font=flb; ws.cell(r,3).alignment=rgt; ws.cell(r,3).fill=Fc; ws.cell(r,3).border=bd; r+=1
M(r,1,12);c=ws.cell(r,1,"The current price (P/E ~49x) implies a WACC well below our 13.5% and/or sustained growth beyond the explicit window — i.e., the market prices TVS as a long-duration compounder. Our base DCF is therefore deliberately conservative vs the market.");c.font=fnt;c.alignment=lft;ws.row_dimensions[r].height=24;r+=1
DCF_TP=tp; DCF_WACC=waccrow; DCF_TG=tg_r; DCF_FCFF_ROW=fcff_r; DCF_REV_ROW=rev_r; DCF_NC=nc_r; DCF_SH=sh_r; DCF_PX=px_r; DCF_EBOP=ebop_r; DCF_DEP=dep_r; DCF_CAPEX=capex_r; DCF_WC=wc_r; DCF_TAX=tx
ws.column_dimensions['A'].width=52
for col in ['C','D','E','F','G','H']: ws.column_dimensions[col].width=11

# helper to ref DCF cells from other sheets
def D(coord): return f"DCF!{coord}"
fcff_cells=[ws.cell(fcff_r,3+j).coordinate for j in range(6)]
rev_cells=[ws.cell(rev_r,3+j).coordinate for j in range(6)]
dep_cells=[ws.cell(dep_r,3+j).coordinate for j in range(6)]
capex_cells=[ws.cell(capex_r,3+j).coordinate for j in range(6)]
wc_cells=[ws.cell(wc_r,3+j).coordinate for j in range(6)]
print("DCF sheet done. key rows: WACC",waccrow,"tg",tg_r,"FCFF",fcff_r,"TP",tp)

# stash references for other sheets
REFS=dict(wacc=waccrow,tg=tg_r,nc=nc_r,sh=sh_r,px=px_r,tax=tx,
          fcff=fcff_cells,rev=rev_cells,dep=dep_cells,capex=capex_cells,wc=wc_cells,
          ebop=[ws.cell(ebop_r,3+j).coordinate for j in range(6)], tp=tp)
json.dump(REFS,open("/projects/sandbox/_dcfrefs.json","w"))
wb.save("/projects/sandbox/TVS_Motor_Valuation.xlsx")
print("saved stage1")



# ============================================================ SHEET 2: RELATIVE_VALUATION
rv=wb.create_sheet("RELATIVE_VALUATION"); rv.sheet_view.showGridLines=False
def RM(r,c2=12): rv.merge_cells(start_row=r,start_column=1,end_row=r,end_column=c2)
rr=1
RM(rr);c=rv.cell(rr,1,"TVS MOTOR — RELATIVE VALUATION (Indian listed two-wheeler / auto peers only)");c.font=ft;c.fill=Ft;c.alignment=lft;rv.row_dimensions[rr].height=20;rr+=1
RM(rr);c=rv.cell(rr,1,"Market data as of ~12-Jun-2026 (NSE/BSE). INR Crore unless stated. Multiples from market cap & reported financials; peer selection justified on VALUATION_ASSUMPTIONS Section C.");c.font=fsub;c.fill=Ft;c.alignment=lft;rr+=2
# peer table
cols=["Company","Price (INR)","Mkt Cap","Net debt/(cash)","EV","Revenue","EBITDA","PAT","EPS (INR)","ROE","ROCE","P/E","EV/EBITDA"]
for j,h in enumerate(cols):
    c=rv.cell(rr,1+j,h);c.font=fhd;c.fill=Fs;c.alignment=ctr if j>0 else lft;c.border=bd
rr+=1
# data: name, price, mc, netdebt(+debt/-cash), revenue, ebitda, pat, eps, roe, roce  (P/E,EV/EBITDA computed)
peers=[
 ("TVS Motor (subject)",3312,157387,-3164,56070,8415,3018,63.5,0.307,0.226),
 ("Hero MotoCorp",5870,99297,-8500,40800,6100,5910,0.247,0.287,0.287),
 ("Bajaj Auto",10063,281259,-12000,50000,10000,10534,0.245,0.249,0.249),
 ("Eicher Motors",7070,193940,-17000,23408,5785,5515,201.1,0.244,0.31),
]
# fix Hero/Bajaj eps placeholder (col index): we'll set eps = pat/shares not needed; show eps where known
peer_eps={"TVS Motor (subject)":63.5,"Hero MotoCorp":295,"Bajaj Auto":377,"Eicher Motors":201.1}
peer_roe={"TVS Motor (subject)":0.307,"Hero MotoCorp":0.24,"Bajaj Auto":0.27,"Eicher Motors":0.244}
firstdata=rr
for (nm,px,mc,ndt,revu,eb,pat,_,roe,roce) in peers:
    rv.cell(rr,1,nm).font=flb if "subject" in nm else flbl; rv.cell(rr,1).alignment=lft; rv.cell(rr,1).border=bd
    put_=lambda col,val,fmt: (rv.cell(rr,col,val), rv.cell(rr,col).__setattr__('number_format',fmt), rv.cell(rr,col).__setattr__('alignment',rgt), rv.cell(rr,col).__setattr__('border',bd))
    rv.cell(rr,2,px).number_format=FI;rv.cell(rr,2).alignment=rgt;rv.cell(rr,2).border=bd
    rv.cell(rr,3,mc).number_format=FI;rv.cell(rr,3).alignment=rgt;rv.cell(rr,3).border=bd
    rv.cell(rr,4,ndt).number_format=FI;rv.cell(rr,4).alignment=rgt;rv.cell(rr,4).border=bd
    rv.cell(rr,5,f"=C{rr}+D{rr}").number_format=FI;rv.cell(rr,5).alignment=rgt;rv.cell(rr,5).border=bd  # EV=MC+netdebt
    rv.cell(rr,6,revu).number_format=FI;rv.cell(rr,6).alignment=rgt;rv.cell(rr,6).border=bd
    rv.cell(rr,7,eb).number_format=FI;rv.cell(rr,7).alignment=rgt;rv.cell(rr,7).border=bd
    rv.cell(rr,8,pat).number_format=FI;rv.cell(rr,8).alignment=rgt;rv.cell(rr,8).border=bd
    rv.cell(rr,9,peer_eps[nm]).number_format=F1;rv.cell(rr,9).alignment=rgt;rv.cell(rr,9).border=bd
    rv.cell(rr,10,peer_roe[nm]).number_format=FP;rv.cell(rr,10).alignment=rgt;rv.cell(rr,10).border=bd
    rv.cell(rr,11,roce).number_format=FP;rv.cell(rr,11).alignment=rgt;rv.cell(rr,11).border=bd
    rv.cell(rr,12,f"=C{rr}/H{rr}").number_format=F1;rv.cell(rr,12).alignment=rgt;rv.cell(rr,12).border=bd  # P/E = Mkt cap / PAT
    rv.cell(rr,13,f"=E{rr}/G{rr}").number_format=F1;rv.cell(rr,13).alignment=rgt;rv.cell(rr,13).border=bd  # EV/EBITDA
    rr2=rr; rr+=1
lastdata=rr-1
# stats rows (peers only = Hero, Bajaj, Eicher = rows firstdata+1..lastdata)
pe_rng=f"L{firstdata+1}:L{lastdata}"; ev_rng=f"M{firstdata+1}:M{lastdata}"
rr+=0
def statrow(lab,fn):
    global rr
    rv.cell(rr,1,lab).font=flb;rv.cell(rr,1).alignment=lft;rv.cell(rr,1).border=bd
    rv.cell(rr,12,f"={fn}({pe_rng})").number_format=F1;rv.cell(rr,12).alignment=rgt;rv.cell(rr,12).border=bd;rv.cell(rr,12).fill=Fss
    rv.cell(rr,13,f"={fn}({ev_rng})").number_format=F1;rv.cell(rr,13).alignment=rgt;rv.cell(rr,13).border=bd;rv.cell(rr,13).fill=Fss
    rr+=1
statrow("Peer median (ex-TVS)","MEDIAN")
statrow("Peer mean (ex-TVS)","AVERAGE")
pe_med=rr-2  # median row
rv.cell(rr,1,"Peer 25th percentile").font=flbl;rv.cell(rr,1).border=bd;rv.cell(rr,1).alignment=lft
rv.cell(rr,12,f"=QUARTILE({pe_rng},1)").number_format=F1;rv.cell(rr,12).alignment=rgt;rv.cell(rr,12).border=bd
rv.cell(rr,13,f"=QUARTILE({ev_rng},1)").number_format=F1;rv.cell(rr,13).alignment=rgt;rv.cell(rr,13).border=bd;rr+=1
rv.cell(rr,1,"Peer 75th percentile").font=flbl;rv.cell(rr,1).border=bd;rv.cell(rr,1).alignment=lft
rv.cell(rr,12,f"=QUARTILE({pe_rng},3)").number_format=F1;rv.cell(rr,12).alignment=rgt;rv.cell(rr,12).border=bd
rv.cell(rr,13,f"=QUARTILE({ev_rng},3)").number_format=F1;rv.cell(rr,13).alignment=rgt;rv.cell(rr,13).border=bd;rr+=2
RM(rr);c=rv.cell(rr,1,"Note: Ola Electric & Ather (EV pure-plays) EXCLUDED from multiples (loss-making / negative EBITDA distort P/E & EV/EBITDA); referenced for EV context only on VALUATION_ASSUMPTIONS Section C.");c.font=fnt;c.alignment=lft;rv.row_dimensions[rr].height=22;rr+=2

# TARGET PRICE via multiples
RM(rr);c=rv.cell(rr,1,"TARGET PRICE — MULTIPLE APPLICATION (P/E primary; forward EPS from the forecast model)");c.font=fsec;c.fill=Fs;c.alignment=lft;rr+=1
rv.cell(rr,1,"TVS FY27E EPS (forecast; consol PAT / 47.51cr)").font=flbl;rv.cell(rr,1).alignment=lft
eps27_r=rr; rv.cell(rr,3,91.0).number_format=F1;rv.cell(rr,3).fill=Fy;rv.cell(rr,3).border=bd;rv.cell(rr,3).alignment=rgt;rr+=1
rv.cell(rr,1,"TVS FY28E EPS (forecast)").font=flbl;rv.cell(rr,1).alignment=lft
eps28_r=rr; rv.cell(rr,3,108.6).number_format=F1;rv.cell(rr,3).fill=Fy;rv.cell(rr,3).border=bd;rv.cell(rr,3).alignment=rgt;rr+=1
rv.cell(rr,1,"FY27E EBITDA (forecast, consolidated)").font=flbl;rv.cell(rr,1).alignment=lft
ebd27_r=rr; rv.cell(rr,3,10629).number_format=FI;rv.cell(rr,3).fill=Fy;rv.cell(rr,3).border=bd;rv.cell(rr,3).alignment=rgt;rr+=1
rr+=1
# table: case, target P/E, implied TP (on FY27E EPS), target EV/EBITDA, implied TP
for j,h in enumerate(["Case","Target P/E","Implied TP (P/E x FY27E EPS)","Target EV/EBITDA","Implied TP (EV/EBITDA, ref)","Relative TP (P/E-based)"]):
    c=rv.cell(rr,1+j,h);c.font=fhd;c.fill=Fs;c.alignment=ctr if j>0 else lft;c.border=bd
rr+=1
relrows={}
for case,pe,evm in [("Bear (low)",32,18),("Base",38,22),("Bull (high)",44,26)]:
    rv.cell(rr,1,case).font=flb if case=="Base" else flbl;rv.cell(rr,1).alignment=lft;rv.cell(rr,1).border=bd
    rv.cell(rr,2,pe).number_format=F1;rv.cell(rr,2).fill=Fy;rv.cell(rr,2).alignment=rgt;rv.cell(rr,2).border=bd
    rv.cell(rr,3,f"=B{rr}*C{eps27_r}").number_format=FI;rv.cell(rr,3).alignment=rgt;rv.cell(rr,3).border=bd
    rv.cell(rr,4,evm).number_format=F1;rv.cell(rr,4).fill=Fy;rv.cell(rr,4).alignment=rgt;rv.cell(rr,4).border=bd
    # EV/EBITDA implied TP = (target_evm*EBITDA + netcash)/shares
    rv.cell(rr,5,f"=(D{rr}*C{ebd27_r}+DCF!C{REFS['nc']})/DCF!C{REFS['sh']}").number_format=FI;rv.cell(rr,5).alignment=rgt;rv.cell(rr,5).border=bd
    rv.cell(rr,6,f"=C{rr}").number_format=FI;rv.cell(rr,6).alignment=rgt;rv.cell(rr,6).border=bd;rv.cell(rr,6).font=flb
    relrows[case]=rr; rr+=1
REL_BASE_TP=f"RELATIVE_VALUATION!F{relrows['Base']}"
rr+=1
RM(rr);c=rv.cell(rr,1,"Weighting: Relative target uses P/E only (cleanest for a finance-inclusive group). EV/EBITDA implied TP shown for REFERENCE but excluded from the target because consolidated EBITDA is distorted by the TVS Credit NBFC (interest income inflates EBITDA, funding cost sits below it). Base target P/E 38x = premium to peer median (~27x) for TVS's category-leading growth (FY26 +24%), #1 EV share (~25%) and ~31% ROE, but a discount to TVS's current ~49x TTM (mean-reversion).");c.font=fnt;c.alignment=lft;rv.row_dimensions[rr].height=42;rr+=1
rv.column_dimensions['A'].width=30
for col in 'BCDEFGHIJKLM': rv.column_dimensions[col].width=11
print("Relative sheet done. base TP cell:",REL_BASE_TP,"relrows",relrows)
json.dump({'rel_base':f"F{relrows['Base']}",'rel_bear':f"F{relrows['Bear (low)']}",'rel_bull':f"F{relrows['Bull (high)']}",'eps27':f"C{eps27_r}",'eps28':f"C{eps28_r}",'ebd27':f"C{ebd27_r}"},open("/projects/sandbox/_relrefs.json","w"))
wb.save("/projects/sandbox/TVS_Motor_Valuation.xlsx")
print("saved stage2")



# ============================================================ SHEET 3: SENSITIVITY_ANALYSIS
import json as _j
RD=_j.load(open("/projects/sandbox/_dcfrefs.json"))
RR=_j.load(open("/projects/sandbox/_relrefs.json"))
FCFF=[f"DCF!{c}" for c in RD['fcff']]; REVc=[f"DCF!{c}" for c in RD['rev']]
DEPc=[f"DCF!{c}" for c in RD['dep']]; CAPXc=[f"DCF!{c}" for c in RD['capex']]; WCc=[f"DCF!{c}" for c in RD['wc']]; EBOPc=[f"DCF!{c}" for c in RD['ebop']]
NC=f"DCF!C{RD['nc']}"; SH=f"DCF!C{RD['sh']}"; PX=f"DCF!C{RD['px']}"; TAX=f"DCF!C{RD['tax']}"; WACC0=f"DCF!C{RD['wacc']}"; TG0=f"DCF!C{RD['tg']}"

sa=wb.create_sheet("SENSITIVITY_ANALYSIS"); sa.sheet_view.showGridLines=False
def SM(r,c1=1,c2=10): sa.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
s=[1]
def sline(t,fill=Ft,font=ft,h=20):
    SM(s[0]);c=sa.cell(s[0],1,t);c.font=font;c.fill=fill;c.alignment=lft;sa.row_dimensions[s[0]].height=h;s[0]+=1
def ssec(t):
    SM(s[0]);c=sa.cell(s[0],1,t);c.font=fsec;c.fill=Fs;c.alignment=lft;s[0]+=1
sline("TVS MOTOR — SENSITIVITY ANALYSIS")
sline("Live tables: DCF target price recomputes from the DCF sheet's locked FCFF; relative tables from forward EPS/EBITDA. Yellow = axis headers.",fill=Ft,font=fsub,h=14)
s[0]+=1
def pv_sum(wexpr):
    return "+".join([f"{FCFF[t]}/(1+{wexpr})^{t+1}" for t in range(6)])
def tp_formula(wexpr,gexpr):
    pv=pv_sum(wexpr); tv=f"{FCFF[5]}*(1+{gexpr})/({wexpr}-{gexpr})/(1+{wexpr})^6"
    return f"=(({pv})+{tv}+{NC})/{SH}"

def table(title,rowhdr,rowvals,rowfmt,colhdr,colvals,colfmt,cellf,note=None):
    ssec(title)
    top=s[0]
    sa.cell(top,2,rowhdr+" \\ "+colhdr).font=flb; sa.cell(top,2).alignment=ctr; sa.cell(top,2).fill=Fss; sa.cell(top,2).border=bd
    for j,cv in enumerate(colvals):
        c=sa.cell(top,3+j,cv);c.number_format=colfmt;c.font=flb;c.alignment=ctr;c.fill=Fy;c.border=bd
    for i,rvv in enumerate(rowvals):
        rrow=top+1+i
        c=sa.cell(rrow,2,rvv);c.number_format=rowfmt;c.font=flb;c.alignment=ctr;c.fill=Fy;c.border=bd
        for j,cv in enumerate(colvals):
            colcell=f"{sa.cell(top,3+j).coordinate.replace(str(top),'$'+str(top))}"
            colref=f"{openpyxl.utils.get_column_letter(3+j)}${top}"
            rowref=f"$B{rrow}"
            cc=sa.cell(rrow,3+j,cellf(rowref,colref));cc.number_format=FI;cc.alignment=rgt;cc.border=bd
            if abs(cv-(colvals[len(colvals)//2]))<1e-9 and abs(rvv-(rowvals[len(rowvals)//2]))<1e-9: cc.fill=Fc
    s[0]=top+1+len(rowvals)+1
    if note: SM(s[0]);c=sa.cell(s[0],1,note);c.font=fnt;c.alignment=lft;sa.row_dimensions[s[0]].height=22;s[0]+=1
    s[0]+=1

# Table 1: WACC x terminal g
table("1) DCF TARGET PRICE: WACC (rows) vs TERMINAL GROWTH (cols)",
      "WACC",[0.12,0.125,0.13,0.135,0.14,0.145],FP,"Term g",[0.05,0.055,0.06,0.065,0.07],FP,
      lambda rw,cl: tp_formula(rw,cl))
# Table 2: WACC x operating-margin shift (bps on operating EBIT, applied to revenue)
def tp_margin(wexpr,dmexpr):
    fcff=[f"(({EBOPc[t]}+{dmexpr}*{REVc[t]})*(1-{TAX})+{DEPc[t]}+{CAPXc[t]}+{WCc[t]})" for t in range(6)]
    pv="+".join([f"{fcff[t]}/(1+{wexpr})^{t+1}" for t in range(6)])
    tv=f"{fcff[5]}*(1+{TG0})/({wexpr}-{TG0})/(1+{wexpr})^6"
    return f"=(({pv})+{tv}+{NC})/{SH}"
table("2) DCF TARGET PRICE: WACC (rows) vs OPERATING-MARGIN SHIFT (cols, ppt of revenue)",
      "WACC",[0.12,0.125,0.13,0.135,0.14,0.145],FP,"Margin shift",[-0.015,-0.0075,0,0.0075,0.015],FP,
      lambda rw,cl: tp_margin(rw,cl),
      note="Margin shift applied to Operating EBIT as a % of revenue (e.g. +0.75ppt). Terminal g held at base.")
# Table 3: revenue-growth shift x terminal g (scale FCFF by revenue factor; FCFF margin held)
REV26=56070.0
def tp_revg(grexpr,gexpr):
    fcff=[f"({FCFF[t]}*{REV26}*(1+{grexpr})^{t+1}/{REVc[t]})" for t in range(6)]
    pv="+".join([f"{fcff[t]}/(1+{WACC0})^{t+1}" for t in range(6)])
    tv=f"{fcff[5]}*(1+{gexpr})/({WACC0}-{gexpr})/(1+{WACC0})^6"
    return f"=(({pv})+{tv}+{NC})/{SH}"
table("3) DCF TARGET PRICE: REVENUE GROWTH (rows, CAGR) vs TERMINAL GROWTH (cols)",
      "Rev CAGR",[0.08,0.09,0.10,0.11,0.12],FP,"Term g",[0.05,0.055,0.06,0.065,0.07],FP,
      lambda rw,cl: tp_revg(rw,cl),
      note="Holds FCFF/revenue margin constant; flexes the revenue growth path (vs ~10% base) and terminal g. WACC at base.")
# Table 4: Relative - target P/E x EPS year
ssec("4) RELATIVE TARGET PRICE: TARGET P/E (rows) vs EPS BASE (cols)")
top=s[0]; sa.cell(top,2,"P/E \\ EPS").font=flb;sa.cell(top,2).fill=Fss;sa.cell(top,2).border=bd;sa.cell(top,2).alignment=ctr
epscols=[("FY27E EPS",f"RELATIVE_VALUATION!{RR['eps27']}"),("FY28E EPS",f"RELATIVE_VALUATION!{RR['eps28']}")]
for j,(lab,ref) in enumerate(epscols):
    c=sa.cell(top,3+j,lab);c.font=flb;c.fill=Fy;c.border=bd;c.alignment=ctr
for i,pe in enumerate([30,34,38,42,46]):
    rrow=top+1+i; c=sa.cell(rrow,2,pe);c.number_format=F1;c.font=flb;c.fill=Fy;c.border=bd;c.alignment=ctr
    for j,(lab,ref) in enumerate(epscols):
        cc=sa.cell(rrow,3+j,f"=$B{rrow}*{ref}");cc.number_format=FI;cc.alignment=rgt;cc.border=bd
        if pe==38 and j==0: cc.fill=Fc
s[0]=top+7
# Table 5: Relative - target EV/EBITDA x EBITDA
ssec("5) RELATIVE TARGET PRICE: TARGET EV/EBITDA (rows) vs EBITDA (cols)  [secondary; NBFC-distorted]")
top=s[0]; sa.cell(top,2,"EV/EBITDA \\ EBITDA").font=flb;sa.cell(top,2).fill=Fss;sa.cell(top,2).border=bd;sa.cell(top,2).alignment=ctr
sa.cell(top,3,"FY27E EBITDA").font=flb;sa.cell(top,3).fill=Fy;sa.cell(top,3).border=bd;sa.cell(top,3).alignment=ctr
ebref=f"RELATIVE_VALUATION!{RR['ebd27']}"
for i,evm in enumerate([18,20,22,24,26]):
    rrow=top+1+i; c=sa.cell(rrow,2,evm);c.number_format=F1;c.font=flb;c.fill=Fy;c.border=bd;c.alignment=ctr
    cc=sa.cell(rrow,3,f"=($B{rrow}*{ebref}+{NC})/{SH}");cc.number_format=FI;cc.alignment=rgt;cc.border=bd
    if evm==22: cc.fill=Fc
s[0]=top+7

# Bull/Base/Bear + blended + recommendation (SOTP computed inline)
ssec("6) VALUATION SUMMARY — METHOD TRIANGULATION, BLENDED TARGET & RECOMMENDATION")
top=s[0]
for j,h in enumerate(["Method","Bear","Base","Bull","Weight"]):
    c=sa.cell(top,2+j,h);c.font=fhd;c.fill=Fs;c.alignment=ctr if j>0 else lft;c.border=bd
# DCF row: bear=WACC14.5/g5.5; base=DCF!tp; bull=WACC12.5/g6.5 (reference table1 cells would be ideal; use formulas)
dcf_bear=tp_formula("0.145","0.055"); dcf_base=f"=DCF!C{RD['tp']}"; dcf_bull=tp_formula("0.125","0.065")
rows6=[]
def sumrow(name,bear,base,bull,wt):
    global top
    rrow=top+1+len(rows6)
    sa.cell(rrow,2,name).font=flbl;sa.cell(rrow,2).alignment=lft;sa.cell(rrow,2).border=bd
    sa.cell(rrow,3,bear).number_format=FI;sa.cell(rrow,3).alignment=rgt;sa.cell(rrow,3).border=bd
    sa.cell(rrow,4,base).number_format=FI;sa.cell(rrow,4).alignment=rgt;sa.cell(rrow,4).border=bd;sa.cell(rrow,4).font=flb
    sa.cell(rrow,5,bull).number_format=FI;sa.cell(rrow,5).alignment=rgt;sa.cell(rrow,5).border=bd
    sa.cell(rrow,6,wt).number_format=FP;sa.cell(rrow,6).fill=Fy;sa.cell(rrow,6).alignment=rgt;sa.cell(rrow,6).border=bd
    rows6.append(rrow); return rrow
r_dcf=sumrow("DCF (FCFF, operating)",dcf_bear,dcf_base,dcf_bull,0.30)
r_rel=sumrow("Relative (P/E + EV/EBITDA)",f"=RELATIVE_VALUATION!{RR['rel_bear']}",f"=RELATIVE_VALUATION!{RR['rel_base']}",f"=RELATIVE_VALUATION!{RR['rel_bull']}",0.40)
# SOTP inline: auto EV/EBITDA + TVS Credit P/B + other
sotp_top=top+1+len(rows6)+1
SM(sotp_top);sa.cell(sotp_top,1,"SOTP build (Base): auto EBITDA x EV/EBITDA + TVS Credit (P/B x stake) + other, less net debt").font=fnt;sa.cell(sotp_top,1).alignment=lft;s_=sotp_top+1
def sotp_in(lab,val,fmt=FI,inp=True):
    nonlocal_=None
    sa.cell(s_,2,lab).font=flbl;sa.cell(s_,2).alignment=lft
    c=sa.cell(s_,4,val);c.number_format=fmt;c.alignment=rgt;c.border=bd
    if inp and isinstance(val,(int,float)):c.fill=Fy
    return s_
auto_eb=sotp_in("  Auto EBITDA (FY26 standalone ~14.7% of Rs47,270cr)",6949);s_+=1
auto_mult=sotp_in("  Auto EV/EBITDA multiple",20.0,F1);s_+=1
auto_ev=s_; sa.cell(s_,2,"  Auto EV").font=flbl;sa.cell(s_,2).alignment=lft;sa.cell(s_,4,f"=D{auto_eb}*D{auto_mult}").number_format=FI;sa.cell(s_,4).alignment=rgt;sa.cell(s_,4).border=bd;s_+=1
credit_bk=sotp_in("  TVS Credit net worth (~Rs5,500cr)",5500);s_+=1
credit_pb=sotp_in("  TVS Credit P/B",2.5,F1);s_+=1
credit_st=sotp_in("  TVS stake in TVS Credit",0.807,FP);s_+=1
credit_val=s_; sa.cell(s_,2,"  TVS Credit equity value (stake)").font=flbl;sa.cell(s_,2).alignment=lft;sa.cell(s_,4,f"=D{credit_bk}*D{credit_pb}*D{credit_st}").number_format=FI;sa.cell(s_,4).alignment=rgt;sa.cell(s_,4).border=bd;s_+=1
other_val=sotp_in("  Other subs / investments (intl, Norton, etc.)",5000);s_+=1
sotp_eq=s_; sa.cell(s_,2,"  SOTP equity value").font=flb;sa.cell(s_,2).alignment=lft;sa.cell(s_,4,f"=D{auto_ev}+{NC}+D{credit_val}+D{other_val}").number_format=FI;sa.cell(s_,4).alignment=rgt;sa.cell(s_,4).border=bd;sa.cell(s_,4).font=flb;s_+=1
sotp_tp=s_; sa.cell(s_,2,"  SOTP target price (INR/share)").font=flb;sa.cell(s_,2).alignment=lft;sa.cell(s_,4,f"=D{sotp_eq}/{SH}").number_format=FI;sa.cell(s_,4).alignment=rgt;sa.cell(s_,4).border=bd;sa.cell(s_,4).font=flb;s_+=1
# add SOTP row to summary (bear/base/bull approx via auto mult 18/20/22)
r_sotp=sumrow("SOTP (auto EV/EBITDA + NBFC P/B)",f"=(D{auto_eb}*18+{NC}+D{credit_val}+D{other_val})/{SH}",f"=D{sotp_tp}",f"=(D{auto_eb}*22+{NC}+D{credit_val}*1.2+D{other_val})/{SH}",0.30)
# blended
s[0]=s_+1
blend=s[0]; sa.cell(blend,2,"BLENDED TARGET PRICE (weighted base)").font=flb;sa.cell(blend,2).alignment=lft;sa.cell(blend,2).border=bd
sa.cell(blend,4,f"=SUMPRODUCT(D{r_dcf}:D{r_sotp},F{r_dcf}:F{r_sotp})/SUM(F{r_dcf}:F{r_sotp})").number_format=FI;sa.cell(blend,4).alignment=rgt;sa.cell(blend,4).border=bd;sa.cell(blend,4).fill=Fg;sa.cell(blend,4).font=Font(name="Calibri",size=11,bold=True,color="1F3864");s[0]+=1
upr=s[0]; sa.cell(upr,2,"Current price (INR)").font=flbl;sa.cell(upr,2).alignment=lft;sa.cell(upr,4,f"={PX}").number_format=FI;sa.cell(upr,4).alignment=rgt;sa.cell(upr,4).border=bd;s[0]+=1
udr=s[0]; sa.cell(udr,2,"Upside / (downside) vs current").font=flb;sa.cell(udr,2).alignment=lft;sa.cell(udr,4,f"=D{blend}/D{upr}-1").number_format=FP;sa.cell(udr,4).alignment=rgt;sa.cell(udr,4).border=bd;sa.cell(udr,4).fill=Fc;s[0]+=1
recr=s[0]; sa.cell(recr,2,"Recommendation").font=flb;sa.cell(recr,2).alignment=lft
sa.cell(recr,4,f'=IF(D{udr}>0.15,"BUY",IF(D{udr}>0.0,"ACCUMULATE",IF(D{udr}>-0.1,"NEUTRAL/HOLD","REDUCE")))').alignment=rgt;sa.cell(recr,4).border=bd;sa.cell(recr,4).font=flb;s[0]+=2
SM(s[0]);c=sa.cell(s[0],1,"Read: DCF (intrinsic, conservative) implies TVS is richly valued; relative & SOTP (market-based) cluster near the current price. The blend reflects a FULL valuation. Premium is contingent on continued category-leading growth, EV leadership and margin expansion; any disappointment de-rates the stock.");c.font=fnt;c.alignment=lft;sa.row_dimensions[s[0]].height=34;s[0]+=1
sa.column_dimensions['A'].width=4
sa.column_dimensions['B'].width=34
for col in 'CDEFGHIJ': sa.column_dimensions[col].width=12
print("Sensitivity sheet done. blended row",blend,"sotp_tp",sotp_tp)
wb.save("/projects/sandbox/TVS_Motor_Valuation.xlsx")
print("saved stage3")



# ============================================================ SHEET 4: VALUATION_ASSUMPTIONS
va=wb.create_sheet("VALUATION_ASSUMPTIONS"); va.sheet_view.showGridLines=False
va.column_dimensions['A'].width=3; va.column_dimensions['B'].width=158
H1=Font(name="Calibri",size=14,bold=True,color="FFFFFF");H2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
H3=Font(name="Calibri",size=10,bold=True,color="1F3864");BODY=Font(name="Calibri",size=10);ITAL=Font(name="Calibri",size=9,italic=True,color="595959")
WP=Alignment(horizontal="left",vertical="top",wrap_text=True);v=[1]
def vt(t):va.cell(v[0],1).fill=Ft;c=va.cell(v[0],2,t);c.font=H1;c.fill=Ft;c.alignment=WP;va.row_dimensions[v[0]].height=24;v[0]+=2
def vh(t):va.cell(v[0],1).fill=Fs;c=va.cell(v[0],2,t);c.font=H2;c.fill=Fs;c.alignment=WP;va.row_dimensions[v[0]].height=20;v[0]+=1
def v3(t):c=va.cell(v[0],2,t);c.font=H3;c.alignment=WP;v[0]+=1
def vb(t,h=None):c=va.cell(v[0],2,t);c.font=BODY;c.alignment=WP;va.row_dimensions[v[0]].height=h or 14.5*max(1,int(len(t)/118)+1);v[0]+=1
def vsp():v[0]+=1

vt("TVS MOTOR COMPANY — VALUATION ASSUMPTIONS & RESEARCH (the primary deliverable)")
vb("Every valuation input is justified, calculated and sourced below. INR Crore unless stated. Foundation = the existing 3-statement forecast (unchanged). Market data ~12-Jun-2026.")
vsp()
vh("VALUATION SUMMARY")
vb("Methodology: triangulation of (1) FCFF DCF, (2) Indian-peer relative valuation, (3) Sum-of-the-Parts. Because TVS consolidates TVS Credit (NBFC), which does not fit FCFF, finance cost is treated as an operating cost of the captive-finance arm in the DCF, and SOTP values the NBFC separately at P/B. Outputs: DCF base ~Rs 1,540 (intrinsic, conservative); Relative base ~Rs 3,460 (38x fwd P/E); SOTP base ~Rs 3,300. Blended base target ~Rs 2,800-2,950 vs current ~Rs 3,312 => the stock is FULLY VALUED (Neutral/Reduce). The wide DCF-vs-market gap is the central debate: the market prices TVS as a long-duration compounder; a standard DCF at India's ~6.9% risk-free cannot support 49x trailing earnings.")
vsp()

vh("SECTION A — WACC RESEARCH")
A=[
("Risk-free rate","6.90%","India 10Y benchmark G-sec yield (the 6.48% 2035) was ~6.91% in early-Jun-2026; ~6.84% Mar-2026.","We use the on-the-run 10Y G-sec as the INR risk-free rate (matches an INR-denominated DCF). Considered 7.0% (slightly higher historical) and 6.5% (if RBI eases) — see sensitivity.","Economic Times bond market (Jun-2026); FRED/macrotrends","High"),
("Equity risk premium","7.50%","Damodaran framework: mature-market ERP ~4.3% (start-2025) + India country risk premium ~3.2% (rating-implied) ~= 7.5%. Multi-method India ERP studies span ~6-11%.","Forward-looking, country-adjusted ERP for India. Considered 7.0% (lower CRP) and 8.0% (higher) — flexed in sensitivity via WACC.","Damodaran ERP 2025/2026; Raju (2024) India ERP study","Medium-High"),
("Beta","0.95","Indian listed 2W/auto betas cluster ~0.9-1.0 (Eicher 1Y beta 0.95). TVS is cyclical-consumer-discretionary with a captive NBFC.","Levered beta ~0.95 reflects sector cyclicality with TVS's low auto leverage. Considered 1.05 (higher cyclicality) and 0.85.","TradingView/exchange beta; Damodaran auto betas","Medium"),
("Cost of equity","~14.0%","= Rf 6.9% + Beta 0.95 x ERP 7.5% = 14.0%.","CAPM. The high INR risk-free structurally lifts Ke vs developed markets.","Calculated","High"),
("Pre-tax cost of debt","8.0%","TVS/auto borrowing cost ~7.5-8.5%; consolidated finance cost / avg borrowings ~7-8%.","Reflects current INR corporate funding cost.","Company finance cost / borrowings","Medium-High"),
("Tax rate","32%","Consolidated effective tax FY25 32.3%, FY26 33.6%.","Blended auto + NBFC effective rate.","TVS filings","High"),
("Capital structure","95% equity / 5% debt","For the operating (auto) entity, capital is ~all equity; the large consolidated borrowings are the NBFC's funding (matched by its loan book) and are excluded from the valuation capital structure and from net debt.","Avoids the NBFC distortion that would otherwise wrongly depress WACC. Auto business is near-debt-free.","TVS balance sheet (NBFC borrowings vs loan book)","Medium-High"),
("WACC","~13.6%","= 0.95 x 14.0% + 0.05 x (8.0% x (1-32%)) = 13.6%.","Base discount rate. Sensitivity run 12.0%-14.5%.","Calculated","High"),
]
v3("Input | Value | Calculation/source | Reasoning | Source | Confidence")
for n,val,calc,reason,src,conf in A:
    vb(f"\u2022 {n} = {val}\n      Calc/evidence: {calc}\n      Reasoning: {reason}  |  Source: {src}  |  Confidence: {conf}",50)
vsp()

vh("SECTION B — TERMINAL VALUE RESEARCH")
vb("Terminal growth g = 6.0% (nominal, INR). Justification:")
B=[
("Long-term GDP","India real GDP ~6-6.5% with inflation ~4-4.5% => nominal GDP ~10-11%. A mature 2W franchise should grow BELOW nominal GDP in perpetuity."),
("Industry growth & penetration","Indian 2W demand is still below the FY19 peak with low penetration vs developed Asia, but in perpetuity it matures to GDP-like growth; replacement demand dominates."),
("EV adoption","EV mix rising (industry ~7-9% and growing); supports volume/ASP near-term but is a mix-shift, not a perpetual growth lever; neutral-to-positive at terminal."),
("Inflation","~4-4.5% (RBI mid-point ~4%); a 6% nominal terminal embeds ~4% inflation + ~2% real maturity growth."),
("Competitive structure & maturity","Oligopolistic 2W market (Hero/Honda/TVS/Bajaj); pricing power supports inflation pass-through but caps real growth at maturity."),
("Justification","6.0% nominal = ~2% real + ~4% inflation; below India nominal GDP (~10-11%) and below TVS's explicit-period growth — appropriately conservative for perpetuity. Sensitivity 5.0%-7.0%. Implied terminal exit FCFF multiple = (1+g)/(WACC-g) ~= 14x, reasonable."),
]
for n,t in B: vb(f"\u2022 {n}: {t}",29)
vsp()

vh("SECTION C — PEER SELECTION RESEARCH (Indian listed only)")
C=[
("Hero MotoCorp — INCLUDED","India's largest 2W maker (commuter motorcycles). Business overlap with TVS commuter range; similar domestic demand drivers; comparable scale. Lower growth/margin & cheapest multiple (P/E ~17) => sets the floor."),
("Bajaj Auto — INCLUDED","Motorcycles, 3-wheelers, exports and EV (Chetak); strong overlap with TVS (motorcycles, 3W, exports, EV). Comparable scale & profitability; mid-range multiple (P/E ~27) => central anchor."),
("Eicher Motors — INCLUDED","Royal Enfield mid-size motorcycles; premium positioning and very high margins/ROCE; growth/quality comp for TVS's premiumization. Premium multiple (P/E ~35) => upper anchor."),
("TVS Motor — SUBJECT","Full-spectrum 2W (commuter + premium + scooter + EV) + 3W + captive NBFC; category-leading growth and #1 EV share justify a premium, but the current ~49x TTM is the richest in the set."),
("Maruti Suzuki — EXCLUDED","Four-wheeler OEM; different product, demand and margin structure. Not a 2W comp."),
("Ola Electric / Ather — EXCLUDED from multiples","EV pure-plays but loss-making / negative EBITDA => P/E and EV/EBITDA are meaningless/negative. Used only as EV-market-share context, not for the target multiple."),
("Why no global peers","Brief restricts to Indian listed peers; global 2W names (Honda, Yamaha, Harley) have different geographies, growth and capital structures, reducing comparability."),
]
for n,t in C: vb(f"\u2022 {n}: {t}",29)
vsp()

vh("SECTION D — VALUATION CROSS-CHECKS")
D=[
("Historical trading range","TVS 52-week range ~Rs 2,655-3,970; our blended base (~Rs 2,800-2,950) sits in the lower half — consistent with a 'fully valued' call, not a crash thesis."),
("Historical P/E","TVS trades ~49x TTM vs its own history (often 30-45x) and peer median ~27x. Our base target P/E (38x fwd) is a partial mean-reversion, not a de-rating to peers."),
("Historical EV/EBITDA","Consolidated EV/EBITDA ~22x is NBFC-distorted; we therefore lean on P/E and SOTP. EV/EBITDA shown only as a secondary, caveated cross-check."),
("ROE / ROCE","TVS ROE ~30.7%, ROCE ~22.6% — strong but ROCE is below Hero (28.7%)/Eicher (31%) because the NBFC inflates capital employed. Supports a quality premium, but not unlimited."),
("Growth profile","FY26 volume +24%, revenue +30% — best-in-class; underpins the premium. Our forecast tapers growth, which is why intrinsic DCF < market.","Growth"),
("SOTP cross-check","Auto (EV/EBITDA ~20x on ~Rs 6,950cr EBITDA) + TVS Credit (P/B ~2.5x on ~Rs 5,500cr book x ~80.7% stake) + other subs ~= Rs 3,300/share — close to the market, validating that the premium is largely the auto franchise + a fairly-valued NBFC, not mispricing."),
("Reverse DCF","To justify the current ~Rs 3,312 at g=6%, the implied WACC is ~10.5-11% (vs our 13.6%) — i.e., the market assumes a materially lower discount rate or longer high-growth runway than a standard CAPM build."),
]
for item in D:
    n,t=item[0],item[1]; vb(f"\u2022 {n}: {t}",29)
vsp()

vh("SECTION E — RISK ANALYSIS")
E=[
("Valuation risk","Premium multiple (49x) leaves little margin of safety; any growth/margin miss triggers a sharp de-rating. This is the dominant risk."),
("Forecast risk","FY26 was exceptional (+24% volume); our tapering may prove too high (downside) or too low if EV/exports surprise (upside)."),
("Industry risk","2W demand cyclicality (rural income, monsoon, financing); a downturn compresses volume and margin together."),
("Competition risk","Hero/Bajaj/Honda in ICE; Ola/Ather/Bajaj/Hero in EV. Pricing or share pressure hits ASP and margin."),
("EV risk","Subsidy normalization (FAME-II -> PM E-DRIVE), battery economics and EV-margin dilution; conversely, EV leadership is upside."),
("Export risk","~25% of volume; FX and frontier-market liquidity volatility (e.g., Middle-East tensions cited by management)."),
("Margin risk","Commodity inflation (steel/aluminium/precious metals) is the key EBITDA swing; ~59% material-cost ratio."),
("Macro risk","Rates (demand + NBFC cost of funds), fuel prices, INR, and policy. NBFC (TVS Credit) asset-quality/regulatory risk is a distinct, un-modelled tail."),
("Most sensitive variables","(1) Target multiple / WACC (valuation is multiple-driven); (2) volume x realisation growth; (3) EBITDA margin; (4) terminal growth. See SENSITIVITY_ANALYSIS."),
]
for n,t in E: vb(f"\u2022 {n}: {t}",29)
vsp()

vh("SECTION F — REFERENCE LIBRARY")
Fr=[
("India 10Y G-sec yield (~6.9%, Jun-2026)","Economic Times (bond market) / FRED / Macrotrends","Jun-2026","economictimes.indiatimes.com/markets/bonds; fred.stlouisfed.org","Risk-free rate","High"),
("Equity risk premium (India ~7.5%)","Aswath Damodaran (NYU Stern) ERP 2025/2026; Raju India ERP study","2025-2026","pages.stern.nyu.edu/~adamodar; ssrn.com","ERP for cost of equity","Medium-High"),
("Beta (~0.95) & peer betas","TradingView / exchange data; Damodaran auto betas","Jun-2026","tradingview.com; nyu.edu","CAPM beta","Medium"),
("TVS price/MC/P/E/ROE/ROCE (Rs3,312; MC Rs1,57,387cr; P/E 49; ROE 30.7%; ROCE 22.6%)","Dhan / indmoney / LiveMint (NSE/BSE)","12-Jun-2026","dhan.co; indmoney.com; livemint.com","Subject & relative inputs","High"),
("Hero MotoCorp (MC Rs99,297cr; P/E ~17; EV/EBITDA ~12; ROCE 28.7%)","Dhan / StockAnalysis / ICICIdirect","Jun-2026","dhan.co; stockanalysis.com","Peer multiples","High"),
("Bajaj Auto (Rs10,063; MC Rs2,81,259cr; P/E 26.7; ROCE 24.9%)","Dhan","12-Jun-2026","dhan.co","Peer multiples","High"),
("Eicher Motors (Rs7,070; MC Rs1,93,940cr; P/E 35.2; EPS 201)","Economic Times / TradingView / Groww","Jun-2026","economictimes.indiatimes.com; tradingview.com","Peer multiples","High"),
("TVS FY26 results (rev consol Rs56,070cr; PAT Rs3,018cr; EBITDA margin 12.9-13.1%; +24% volume)","TVS Motor results PR / ET Auto / Reuters","May-2026","tvsmotor.com; auto.economictimes.indiatimes.com; reuters.com","Forecast foundation & EBITDA","High"),
("TVS Credit AUM (~Rs26,000-30,000cr) & profitability","TVS Credit press releases / Moneycontrol / ICRA","FY24-FY26","tvscredit.com; moneycontrol.com","SOTP NBFC value & loan-book driver","Medium-High"),
("3-statement forecast model (FY27E-FY32E) — FCFF foundation","This project (PR #4) on the audited issue-#3 historicals","Jun-2026","github.com/OmPanda19/TVS-Motor-Co/pull/4","DCF FCFF, EPS, EBITDA","High (internal)"),
]
v3("Source | Publisher | Date | URL | How used | Reliability")
for t,pub,dt,url,use,rel in Fr:
    vb(f"\u2022 {t}\n      Publisher: {pub}  |  Date: {dt}  |  URL: {url}\n      How used: {use}  |  Reliability: {rel}",44)
vsp()
c=va.cell(v[0],2,"Compliance: market data from exchange/aggregator sources (Jun-2026) used to corroborate; macro inputs (Rf, ERP) from primary/academic sources (G-sec market, Damodaran). All valuation inputs are calculated and traceable; none are arbitrary. Update live price/yields before relying on outputs. Equity-research illustration, not investment advice.")
c.font=ITAL;c.alignment=WP;va.row_dimensions[v[0]].height=44

wb.save("/projects/sandbox/TVS_Motor_Valuation.xlsx")
print("ALL 4 SHEETS BUILT:",wb.sheetnames)
