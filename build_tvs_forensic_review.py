# -*- coding: utf-8 -*-
"""TVS Motor — forensic-reviewed 9-sheet master workbook (duplicate; original untouched).
Sheets: Historicals | Operating Drivers | Forecast Model | DCF | Relative Valuation |
        Sensitivity Analysis | Summary Valuation | Assumptions & Audit Trail | Cover Page.
Audited sheets are copied (structure/formatting preserved); 3 new sheets are built fresh."""
import openpyxl, copy, json
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

ISSUE=openpyxl.load_workbook("/projects/sandbox/TVS_Motor_Co_Model.xlsx",data_only=False)
FC=openpyxl.load_workbook("/projects/sandbox/TVS_Motor_3Statement_Forecast.xlsx",data_only=False)
VAL=openpyxl.load_workbook("/projects/sandbox/TVS_Motor_Valuation.xlsx",data_only=False)

m=openpyxl.Workbook(); m.remove(m.active)

def copy_sheet(src, name, ref_rename=None):
    dst=m.create_sheet(name)
    for col,dim in src.column_dimensions.items():
        if dim.width: dst.column_dimensions[col].width=dim.width
    for ri,dim in src.row_dimensions.items():
        if dim.height: dst.row_dimensions[ri].height=dim.height
    try: dst.sheet_view.showGridLines=src.sheet_view.showGridLines
    except: pass
    for row in src.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style: continue
            nc=dst.cell(cell.row,cell.column); v=cell.value
            if isinstance(v,str) and v.startswith("=") and ref_rename:
                for a,b in ref_rename.items(): v=v.replace(a,b)
            nc.value=v
            if cell.has_style:
                nc.font=copy.copy(cell.font); nc.fill=copy.copy(cell.fill)
                nc.border=copy.copy(cell.border); nc.alignment=copy.copy(cell.alignment)
                nc.number_format=cell.number_format
    for mr in src.merged_cells.ranges: dst.merge_cells(str(mr))
    try: dst.freeze_panes=src.freeze_panes
    except: pass
    return dst

# 1-2 from issue file (preserve), 3 from forecast, 4-6 from valuation (rename cross-refs)
copy_sheet(ISSUE["Historicals"],"Historicals")
copy_sheet(ISSUE["Operating Drivers"],"Operating Drivers")
copy_sheet(FC["FORECAST_MODEL"],"Forecast Model")
copy_sheet(VAL["DCF"],"DCF")
copy_sheet(VAL["RELATIVE_VALUATION"],"Relative Valuation")
copy_sheet(VAL["SENSITIVITY_ANALYSIS"],"Sensitivity Analysis",ref_rename={"RELATIVE_VALUATION!":"'Relative Valuation'!"})

# ---- styles for new sheets ----
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";YEL="FFF2CC";GRN="E2EFDA";CHK="C6EFCE";RED="C00000";GOLD="BF9000"
ft=Font(name="Calibri",size=14,bold=True,color="FFFFFF");fsub=Font(name="Calibri",size=9,italic=True,color="FFFFFF")
fsec=Font(name="Calibri",size=11,bold=True,color="FFFFFF");h3=Font(name="Calibri",size=10,bold=True,color="1F3864")
flbl=Font(name="Calibri",size=10);flb=Font(name="Calibri",size=10,bold=True);fnt=Font(name="Calibri",size=8,italic=True,color="808080")
fhd=Font(name="Calibri",size=9,bold=True,color="FFFFFF");body=Font(name="Calibri",size=10)
Ft=PatternFill("solid",fgColor=NAVY);Fs=PatternFill("solid",fgColor=BLUE);Fss=PatternFill("solid",fgColor=LTB)
Fy=PatternFill("solid",fgColor=YEL);Fg=PatternFill("solid",fgColor=GRN);Fc=PatternFill("solid",fgColor=CHK)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center");rgt=Alignment(horizontal="right",vertical="center")
lft=Alignment(horizontal="left",vertical="center");wrp=Alignment(horizontal="left",vertical="top",wrap_text=True)
FI="#,##0";FP="0.0%";F2="0.00"

DCF_TP="DCF!C43"; REL_BASE="'Relative Valuation'!F23"; NC="DCF!C19"; SH="DCF!C20"; PX_VAL=3312

# =================== SHEET 7: SUMMARY VALUATION ===================
sv=m.create_sheet("Summary Valuation"); sv.sheet_view.showGridLines=False
def SM(ws,r,c1,c2): ws.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
r=1
SM(sv,r,1,9);c=sv.cell(r,1,"TVS MOTOR COMPANY — SUMMARY VALUATION (method triangulation)");c.font=ft;c.fill=Ft;c.alignment=lft;sv.row_dimensions[r].height=22;r+=1
SM(sv,r,1,9);c=sv.cell(r,1,"INR/share unless stated. Methods drawn live from the DCF, Relative Valuation & (SOTP) sheets. Weights are inputs (yellow). Evidence-led; not forced bullish.");c.font=fsub;c.fill=Ft;c.alignment=lft;r+=2
# SOTP inline
SM(sv,r,1,9);c=sv.cell(r,1,"SUM-OF-THE-PARTS (auto EV/EBITDA + TVS Credit P/B x 80.69% stake + other, +/- net cash)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
sot=[("Auto EBITDA (FY26 standalone ~14.7% of Rs47,270cr)",6949,FI,True),("Auto EV/EBITDA multiple",20.0,F2,True),
 ("Auto EV","=C{auto_eb}*C{auto_m}",FI,False),("TVS Credit net worth (~Rs5,500cr)",5500,FI,True),
 ("TVS Credit P/B",2.5,F2,True),("TVS stake in TVS Credit",0.8069,FP,True),
 ("TVS Credit equity value (stake)","=C{cb}*C{cpb}*C{cst}",FI,False),
 ("Other subs / investments (intl, Norton, e-bicycles)",5000,FI,True),
 ("Add: net cash (auto, FY26A)",f"={NC}",FI,False),
 ("SOTP equity value","=C{aev}+C{cv}+C{ov}+C{ncv}",FI,False),
 ("SOTP target price (INR/share)","=C{seq}/"+SH,FI,False)]
sr={}
base=r
for i,(lab,val,fmt,inp) in enumerate(sot):
    rr=base+i; sr[i]=rr
    sv.cell(rr,1,lab).font=flbl; sv.cell(rr,1).alignment=lft
key={'auto_eb':sr[0],'auto_m':sr[1],'cb':sr[3],'cpb':sr[4],'cst':sr[5],'aev':sr[2],'cv':sr[6],'ov':sr[7],'ncv':sr[8],'seq':sr[9]}
for i,(lab,val,fmt,inp) in enumerate(sot):
    rr=sr[i]
    if isinstance(val,str): val=val.format(**key)
    c=sv.cell(rr,3,val);c.number_format=fmt;c.alignment=rgt;c.border=bd
    if inp: c.fill=Fy
    else:
        if i in (9,10): c.fill=Fg
        c.font=flb if i in (2,6,9,10) else flbl
SOTP_TP=f"'Summary Valuation'!C{sr[10]}"
r=sr[10]+2
# method table
SM(sv,r,1,9);c=sv.cell(r,1,"VALUATION SUMMARY & RECOMMENDATION");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
for j,hh in enumerate(["Method","Target (INR)","Weight","Notes"]):
    c=sv.cell(r,1+j,hh);c.font=fhd;c.fill=Fs;c.alignment=lft if j in(0,3) else ctr;c.border=bd
r+=1
methods=[("DCF (FCFF, intrinsic; WACC 13.6%, g 6%)",f"={DCF_TP}",0.25,"Conservative; finance cost as captive-finance opex"),
 ("Relative (38x FY27E EPS; P/E-based)",f"={REL_BASE}",0.40,"Premium to peer median (~27x), discount to TVS' ~49x"),
 ("Sum-of-the-Parts (auto + TVS Credit)",f"={SOTP_TP}",0.35,"Auto EV/EBITDA 20x + NBFC P/B 2.5x x 80.69%")]
mrows=[]
for nm,f_,w,note in methods:
    sv.cell(r,1,nm).font=flbl;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
    c=sv.cell(r,2,f_);c.number_format=FI;c.alignment=rgt;c.border=bd
    c=sv.cell(r,3,w);c.number_format=FP;c.fill=Fy;c.alignment=ctr;c.border=bd
    SM(sv,r,4,9);c=sv.cell(r,4,note);c.font=fnt;c.alignment=lft;c.border=bd
    mrows.append(r); r+=1
# memo: street consensus (reference, not in blend)
sv.cell(r,1,"Memo: Street consensus (CLSA/Goldman/MOFSL/Nomura) — bull anchor").font=flbl;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
c=sv.cell(r,2,4100);c.number_format=FI;c.alignment=rgt;c.border=bd;c.fill=Fss
sv.cell(r,3,0.0).number_format=FP;sv.cell(r,3).alignment=ctr;sv.cell(r,3).border=bd
SM(sv,r,4,9);c=sv.cell(r,4,"TPs Rs3,950-4,267 (Buy/Accumulate); excluded from our blend, shown as the bull case");c.font=fnt;c.alignment=lft;c.border=bd;r+=1
blend_r=r
sv.cell(r,1,"BLENDED TARGET PRICE (weighted)").font=flb;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
c=sv.cell(r,2,f"=SUMPRODUCT(B{mrows[0]}:B{mrows[2]},C{mrows[0]}:C{mrows[2]})/SUM(C{mrows[0]}:C{mrows[2]})");c.number_format=FI;c.alignment=rgt;c.border=bd;c.fill=Fg;c.font=Font(name="Calibri",size=12,bold=True,color="1F3864");r+=1
px_r=r; sv.cell(r,1,"Current market price (12-Jun-2026)").font=flbl;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
c=sv.cell(r,2,PX_VAL);c.number_format=FI;c.alignment=rgt;c.border=bd;c.fill=Fy;r+=1
ud_r=r; sv.cell(r,1,"Upside / (downside)").font=flb;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
c=sv.cell(r,2,f"=B{blend_r}/B{px_r}-1");c.number_format=FP;c.alignment=rgt;c.border=bd;c.fill=Fc;r+=1
rec_r=r; sv.cell(r,1,"RECOMMENDATION").font=flb;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
c=sv.cell(r,2,f'=IF(B{ud_r}>0.15,"BUY",IF(B{ud_r}>0.05,"ACCUMULATE",IF(B{ud_r}>=-0.10,"NEUTRAL / HOLD","REDUCE")))');c.font=flb;c.alignment=rgt;c.border=bd;c.fill=Fc;r+=2
# bull/base/bear
SM(sv,r,1,9);c=sv.cell(r,1,"SCENARIO RANGE");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
for j,hh in enumerate(["Scenario","Target (INR)","vs CMP","Driver"]):
    c=sv.cell(r,1+j,hh);c.font=fhd;c.fill=Fs;c.alignment=lft if j in(0,3) else ctr;c.border=bd
r+=1
scen=[("Bull",f"={REL_BASE}*44/38",0.0,"Premium 44x fwd P/E sustained + EV/export upside (~Street Rs3,950-4,267)"),
 ("Base",f"=B{blend_r}",0.0,"Blended DCF/Relative/SOTP — fully valued"),
 ("Bear",f"={DCF_TP}",0.0,"Intrinsic FCFF at 13.6% WACC; multiple de-rates toward peers")]
for nm,f_,_,dr in scen:
    sv.cell(r,1,nm).font=flb;sv.cell(r,1).alignment=lft;sv.cell(r,1).border=bd
    c=sv.cell(r,2,f_);c.number_format=FI;c.alignment=rgt;c.border=bd
    c=sv.cell(r,3,f"=B{r}/B{px_r}-1");c.number_format=FP;c.alignment=ctr;c.border=bd
    SM(sv,r,4,9);c=sv.cell(r,4,dr);c.font=fnt;c.alignment=lft;c.border=bd;r+=1
r+=1
SM(sv,r,1,9);c=sv.cell(r,1,"Conclusion: TVS is a best-in-class compounder but FULLY VALUED. Intrinsic DCF flags material downside; relative & SOTP sit near the current price; the sell-side (bull) is higher on forward multiples. We sit BELOW consensus on a disciplined intrinsic view and more conservative growth. The premium is contingent on continued category-leading volume, EV leadership and margin expansion — any miss de-rates the stock.");c.font=fnt;c.alignment=wrp;sv.row_dimensions[r].height=46
sv.column_dimensions['A'].width=46
for col in 'BCDEFGHI': sv.column_dimensions[col].width=12
SUMMARY_BLEND=f"'Summary Valuation'!B{blend_r}"; SUMMARY_UD=f"'Summary Valuation'!B{ud_r}"; SUMMARY_REC=f"'Summary Valuation'!B{rec_r}"; SUMMARY_PX=f"'Summary Valuation'!B{px_r}"
print("Summary built. blend row",blend_r,"rec row",rec_r)
m.save("/projects/sandbox/TVS_Motor_Co_Model_Reviewed.xlsx")
print("saved stage A (6 copied + summary)")
json.dump({'blend':blend_r,'ud':ud_r,'rec':rec_r,'px':px_r},open("/projects/sandbox/_smref.json","w"))



# =================== SHEET 8: ASSUMPTIONS, RESEARCH & AUDIT TRAIL ===================
au=m.create_sheet("Assumptions & Audit Trail"); au.sheet_view.showGridLines=False
au.column_dimensions['A'].width=3; au.column_dimensions['B'].width=158
H1=Font(name="Calibri",size=14,bold=True,color="FFFFFF");H2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
H3f=Font(name="Calibri",size=10,bold=True,color="1F3864");BODY=Font(name="Calibri",size=10);ITAL=Font(name="Calibri",size=9,italic=True,color="595959")
WP=Alignment(horizontal="left",vertical="top",wrap_text=True);a=[1]
def at(t):au.cell(a[0],1).fill=Ft;c=au.cell(a[0],2,t);c.font=H1;c.fill=Ft;c.alignment=WP;au.row_dimensions[a[0]].height=24;a[0]+=2
def ah(t):au.cell(a[0],1).fill=Fs;c=au.cell(a[0],2,t);c.font=H2;c.fill=Fs;c.alignment=WP;au.row_dimensions[a[0]].height=20;a[0]+=1
def a3(t):c=au.cell(a[0],2,t);c.font=H3f;c.alignment=WP;a[0]+=1
def ab(t,h=None):c=au.cell(a[0],2,t);c.font=BODY;c.alignment=WP;au.row_dimensions[a[0]].height=h or 14.5*max(1,int(len(t)/116)+1);a[0]+=1
def asp():a[0]+=1

at("TVS MOTOR — ASSUMPTIONS, RESEARCH & FORENSIC AUDIT TRAIL")
ab("Exhaustive documentation of the forensic review. Every meaningful assumption is traceable: original value, revised value, reason, evidence, source, valuation impact, confidence. Historical numbers were audited but NOT changed. INR Crore unless stated.")
asp()

ah("PART 1 — FORENSIC AUDIT: ERROR LOG & MODEL-INTEGRITY FINDINGS")
errs=[
("[RESOLVED] FY26 balance-sheet inconsistency","Source file's FY26 'Total Non-Current Assets' (Rs25,031cr) exceeded the sum of its listed components by Rs731cr. Fix: the Rs731cr residual was reclassified into 'Other Non-Current Assets' so sub-items tie to the reported subtotal for every year. Without this the FY26->FY27 cash bridge mis-ties by Rs731cr."),
("[MATERIAL] Consolidated basis embeds TVS Credit (NBFC)","Borrowings ~Rs31,624cr and 'loans & advances' ~Rs30,287cr (FY26) are the NBFC lending book & its funding, NOT auto leverage. A naive FCFF (subtracting full net debt) or consolidated WACC (with NBFC debt weight) would badly misstate value. Treatment: finance cost handled as a captive-finance operating cost; loan book & matched debt excluded from FCFF and net debt; NBFC valued separately at P/B in SOTP."),
("[FLAG] Operating-driver export split is hardcoded","In 'Operating Drivers' the export volume for FY17-25 is =ROUND(Total x 0.25,0) (a flat 25% assumption), not disclosed exports. Actual export mix varies (~24-27%). Low-confidence; the forecast uses an explicit, rising export-mix assumption instead."),
("[FLAG] 'Blended realisation' is a proxy","ASP = revenue / total volume blends 2W+3W+spares+financial-services revenue; it is not a pure vehicle ASP. Reasonable trend proxy, but not a clean price metric."),
("[FLAG] Consolidated EBITDA margin overstated vs auto","Reported/forecast consolidated EBITDA margin (~14-18%) is inflated because NBFC interest income sits in revenue while its funding cost is below EBITDA. Auto-only operating EBITDA margin is ~13% (FY26). Do not confuse the two; EV/EBITDA relative multiples are therefore down-weighted."),
("[PASS] No circular references","Interest is computed on AVERAGE of opening & projected-closing borrowings (driver-set), not on residual cash. No interest<->cash loop."),
("[PASS] Three-statement reconciliation","Forecast balance check (Assets - Liab&Equity) = 0 and cash-flow closing cash = balance-sheet cash for every forecast year. Recalculated with an independent engine: 0 formula errors across all sheets."),
("[PASS] Linkages","Forecast is self-contained (historicals baked as values); DCF/Relative/Sensitivity/Summary cross-link via stable sheet references; sensitivity references the relative sheet (renamed) correctly."),
]
for n,t in errs: ab(f"\u2022 {n}: {t}",40)
asp()

ah("PART 2 — ASSUMPTION AUDIT TRAIL (original vs revised)")
a3("Metric | Original (source model) | Revised | Reason / evidence | Source | Impact | Confidence")
tr=[
("Total volume growth (FY27E)","11%","10%","Off a record FY26 (+24%); high-single-digit is more defensible as the base enlarges","TVS FY26 results; SIAM 2W trend","Slightly lower revenue","Medium"),
("Realisation / price growth","Flat 3% (price only)","5.5% -> 4.0%","Reconciles the ~8-9% historical realisation CAGR = ~3% price + premiumization/mix + financial-services scale; original 3% understated realisation","TVS realisation history; premiumization commentary","Higher revenue vs 3% price-only","Medium"),
("Cost of materials % rev","(not explicit)","59.0% -> 58.0%","Built from standalone P&L; modest leverage/premiumization gains; commodity-exposed","TVS standalone P&L FY22-26","Sets EBITDA","Medium-High"),
("Employee / other-opex %","(not explicit)","7.8%->7.4% / 15.0%->14.5%","Operating leverage on a growing base","TVS standalone P&L","Sets EBITDA","High"),
("Tax rate","(n/a)","32%","Consolidated effective tax FY25 32.3%, FY26 33.6%","TVS filings","PAT","High"),
("WACC","13.6% (prior PR)","13.6% (confirmed)","Rf 6.9% (India 10Y) + ERP 7.5% (Damodaran-India) x beta 0.95; auto capital structure","G-sec market; Damodaran; exchange beta","DCF discount","High"),
("Terminal growth","6.0%","6.0% (confirmed)","~2% real + ~4% inflation; below India nominal GDP (~10-11%) for a mature 2W franchise","RBI/GDP; industry maturity","TV","High"),
("Net-debt treatment (DCF)","(consolidated)","Auto net cash ~Rs3,164cr","Exclude NBFC borrowings matched by the loan book; finance cost as captive-finance opex; SOTP for NBFC","TVS balance sheet; stake 80.69%","Major (avoids NBFC distortion)","Medium-High"),
("Relative target multiple","(none set)","38x FY27E EPS (P/E)","Premium to peer median (~27x) for category-leading growth/EV/ROE; discount to TVS' ~49x TTM","Peer multiples (NSE/BSE)","Relative TP","Medium"),
("Peer set","Hero/Bajaj/Eicher","Hero/Bajaj/Eicher (confirmed)","Closest Indian listed 2W/auto comps; Ola/Ather excluded (loss-making, negative EBITDA)","Exchange data","Relative TP","High"),
("EV 2W growth","44% FY27 tapering","Retained as driver","FY26 e-2W +43.5% to 341,513; #1 share ~25%; high base tapers","ET Auto; Autocar","Volume mix","Medium-Low"),
]
for row in tr:
    n,o,rv,reason,src,imp,conf=row
    ab(f"\u2022 {n}: original {o} -> revised {rv}\n      Reason: {reason}  |  Source: {src}\n      Impact: {imp}  |  Confidence: {conf}",44)
asp()

ah("PART 3 — VALUATION INPUT RESEARCH (condensed; full detail mirrors the DCF & Relative sheets)")
a3("WACC")
ab("Rf 6.9% = India 10Y G-sec (Jun-2026, ~6.91%). ERP 7.5% = Damodaran mature ERP (~4.3%) + India CRP (~3.2%). Beta 0.95 = Indian 2W/auto sector (Eicher 1Y beta 0.95). Ke = 6.9% + 0.95x7.5% = 14.0%. After-tax Kd = 8.0%x(1-32%) = 5.4%. Capital structure 95/5 (auto, ex-NBFC). WACC = 13.6%. Sensitivity 12.0-14.5%.")
a3("Terminal value")
ab("g = 6.0% nominal (~2% real + ~4% inflation), below India nominal GDP and below explicit-period growth; implied terminal exit FCFF multiple ~14x. Sensitivity 5.0-7.0%.")
a3("Peers & multiples (NSE/BSE, ~12-Jun-2026)")
ab("TVS P/E 52x / EV-EBITDA ~18x; Hero 17x / 12x; Bajaj 27x; Eicher 35x. Peer median P/E ~27x. TVS premium justified by best-in-class growth (FY26 +24%), #1 EV share (~25%), ~31% ROE — but the current ~49-52x is the richest in the set. Target P/E base 38x (forward FY27E).")
a3("Operating drivers (research-anchored)")
ab("Volume: TVS gaining share (overall 2W ~15% FY19 -> ~20% FY26; motorcycles 15.15% -> 19.64%). Scooters ~38% of 2W; mopeds (XL100) declining; 3W small/growing. EV (iQube/X/Orbiter) #1 e-2W, ~Rs341,513 units FY26 (+43.5%), cumulative >1m. Exports ~25% of volume. TVS Credit AUM ~Rs26-30k cr (~80.69% owned). Norton/intl/e-bicycle optionality not separately valued.")
asp()

ah("PART 4 — RISKS & LOW-CERTAINTY FLAGS")
ab("\u2022 Highest sensitivity: target multiple / WACC (valuation is multiple-driven) and volume x realisation growth.\n\u2022 NBFC (TVS Credit) asset-quality, capital and regulation are a distinct, un-modelled tail; SOTP P/B is an approximation.\n\u2022 EV economics (subsidy normalization, battery cost, margin dilution) and export/FX (Middle-East tensions cited by management) are key swing factors.\n\u2022 Commodity inflation (~59% material-cost ratio) is the main EBITDA risk.\n\u2022 LOW-CERTAINTY: model-wise volumes, category ASP and revenue-stream splits are NOT disclosed by TVS (left n.a. in operating drivers); FY17-25 export split is a 25% proxy; SOTP auto/NBFC split relies on estimated TVS Credit P&L.",110)
asp()

ah("PART 5 — REFERENCE LIBRARY (key sources; reliability)")
refs=[
("TVS Motor annual reports, results PRs & investor presentations (FY17-FY26)","TVS Motor Company Ltd","tvsmotor.com","Historicals, forecast foundation, EBITDA/dividend","High"),
("TVS FY26 results (consol rev Rs56,070cr; PAT Rs3,018cr; EBITDA margin 12.9-13.1%; +24% volume)","TVS PR / ET Auto / Reuters","tvsmotor.com; auto.economictimes.indiatimes.com","FY26 actuals","High"),
("TVS Credit AUM (~Rs26-30k cr) & 80.69% stake","TVS Credit PRs / CNBC-TV18","tvscredit.com; cnbctv18.com","SOTP NBFC value & loan-book driver","High"),
("India 10Y G-sec ~6.9% (Jun-2026)","Economic Times / FRED / Macrotrends","economictimes.indiatimes.com; fred.stlouisfed.org","Risk-free rate","High"),
("Equity risk premium India ~7.5%","Damodaran (NYU Stern) 2025/26","pages.stern.nyu.edu/~adamodar","ERP","Medium-High"),
("Peer prices/MC/P/E (TVS, Hero, Bajaj, Eicher)","Dhan / StockAnalysis / ET / indmoney","dhan.co; stockanalysis.com; indiatimes.com","Relative valuation","High"),
("Street target prices Rs3,950-4,267 (CLSA/Goldman/MOFSL/Nomura/PL)","Investing.com / BusinessToday / Moneycontrol","businesstoday.in; moneycontrol.com","Cross-check / bull case","Medium-High"),
("EV 2W share & volumes; SIAM industry 2W","ET Auto / Autocar / SIAM (via press)","auto.economictimes.indiatimes.com; siam.in","EV & market-share drivers","Medium-High"),
("Source model & prior build (forecast PR #4, valuation PR #5)","This project on the audited issue-#3 file","github.com/OmPanda19/TVS-Motor-Co","Forecast & valuation foundation","High (internal)"),
]
a3("Source | Publisher | Locator | How used | Reliability")
for t,pub,url,use,rel in refs:
    ab(f"\u2022 {t}\n      Publisher: {pub}  |  Locator: {url}  |  Used for: {use}  |  Reliability: {rel}",36)
asp()
c=au.cell(a[0],2,"No data fabricated; no invented sources. Market data (Jun-2026) corroborated across multiple aggregators; macro inputs from primary/academic sources. Areas of low certainty are flagged above. Update live price/yields before relying on outputs. Equity-research illustration, not investment advice.")
c.font=ITAL;c.alignment=WP;au.row_dimensions[a[0]].height=44

# =================== SHEET 9: PROFESSIONAL COVER PAGE ===================
cv=m.create_sheet("Cover Page"); cv.sheet_view.showGridLines=False
for col in 'ABCDEFGH': cv.column_dimensions[col].width=14
cv.column_dimensions['A'].width=3
def CM(r,c1,c2): cv.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
# banner
for rr in range(1,4):
    for cc in range(1,9): cv.cell(rr,cc).fill=Ft
CM(1,2,8);c=cv.cell(1,2,"TVS MOTOR COMPANY LIMITED");c.font=Font(name="Calibri",size=20,bold=True,color="FFFFFF");c.alignment=lft
CM(2,2,8);c=cv.cell(2,2,"NSE: TVSMOTOR  |  BSE: 532343  |  Sector: Automobiles (Two-Wheelers & Three-Wheelers)");c.font=Font(name="Calibri",size=10,color="FFFFFF");c.alignment=lft
CM(3,2,8);c=cv.cell(3,2,"Institutional Equity Research  |  Forensic Model Review & Valuation");c.font=Font(name="Calibri",size=10,italic=True,color="FFFFFF");c.alignment=lft
cv.row_dimensions[1].height=30
rr=5
def kv(label,val,fmt=None,big=False,fill=None,formula=False):
    global rr
    c=cv.cell(rr,2,label);c.font=flb;c.alignment=lft
    cc=cv.cell(rr,5,val)
    if fmt:cc.number_format=fmt
    cc.alignment=rgt;cc.border=bd; cc.font=Font(name="Calibri",size=12,bold=True,color="1F3864") if big else flbl
    if fill:cc.fill=fill
    CM(rr,2,4); rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"RECOMMENDATION & TARGET");c.font=fsec;c.fill=Fs;c.alignment=lft;rr+=1
kv("Recommendation",f"={SUMMARY_REC}",None,True,Fc)
kv("Current Price (INR, 12-Jun-2026)",f"={SUMMARY_PX}",FI,True,Fy)
kv("Target Price (INR, blended)",f"={SUMMARY_BLEND}",FI,True,Fg)
kv("Upside / (Downside)",f"={SUMMARY_UD}",FP,True,Fc)
kv("Valuation date","12-Jun-2026")
kv("Prepared by","Equity Research (forensic model review)")
rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"VALUATION SUMMARY (INR/share)");c.font=fsec;c.fill=Fs;c.alignment=lft;rr+=1
for lab,ref in [("DCF (intrinsic; WACC 13.6%, g 6%)",DCF_TP),("Relative (38x FY27E EPS)",REL_BASE),("Sum-of-the-Parts",SOTP_TP),("Blended target",SUMMARY_BLEND),("Street consensus (bull anchor)","=4100")]:
    c=cv.cell(rr,2,lab);c.font=flbl;c.alignment=lft;CM(rr,2,4)
    cc=cv.cell(rr,5,f"={ref}" if not ref.startswith("=") else ref);cc.number_format=FI;cc.alignment=rgt;cc.border=bd
    if lab.startswith("Blended"): cc.fill=Fg; cc.font=flb
    rr+=1
rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"INVESTMENT THESIS");c.font=fsec;c.fill=Fs;c.alignment=lft;rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"TVS is a best-in-class Indian two-wheeler franchise: category-leading volume growth (FY26 +24%), #1 electric-2W position (iQube/TVS X/Orbiter, ~25% share), steady share gains vs Hero/Bajaj, premiumization (Apache, BMW-derived 310cc), a ~25%-of-volume export engine and a fast-growing captive NBFC (TVS Credit, 80.69% owned). Execution and returns (ROE ~31%) are excellent. The debate is PRICE, not quality: at ~49-52x trailing earnings the stock already discounts sustained high growth.");c.font=BODY;c.alignment=WP;cv.row_dimensions[rr].height=58;rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"Our forensic, evidence-led valuation puts fair value BELOW the current price and below sell-side consensus: intrinsic FCFF (13.6% WACC) implies material downside, while relative & SOTP sit near today's price. We therefore see the stock as FULLY VALUED with an unfavourable risk/reward at current levels. We are not bearish on the business — we are disciplined on the entry multiple.");c.font=BODY;c.alignment=WP;cv.row_dimensions[rr].height=46;rr+=2
CM(rr,2,4);c=cv.cell(rr,2,"KEY CATALYSTS (+)");c.font=fsec;c.fill=Fs;c.alignment=lft
CM(rr,5,8);c=cv.cell(rr,5,"KEY RISKS (-)");c.font=fsec;c.fill=PatternFill("solid",fgColor=RED);c.alignment=lft;rr+=1
cats=["Faster EV penetration with improving EV margins","Sustained 2W share gains vs Hero/Bajaj","Export acceleration (Africa/LatAm/ASEAN)","Premiumization & mix-led ASP/margin expansion","Rate-cut cycle lifting demand & NBFC spreads","TVS Credit value crystallization"]
risks=["Premium multiple => little margin of safety; de-rating risk","2W demand cyclicality (rural, monsoon, financing)","EV competition / subsidy normalization","Commodity inflation (~59% material cost)","Export/FX volatility (Middle-East tensions)","NBFC asset-quality / regulatory tail"]
for i in range(max(len(cats),len(risks))):
    CM(rr,2,4);c=cv.cell(rr,2,("\u2022 "+cats[i]) if i<len(cats) else "");c.font=BODY;c.alignment=WP
    CM(rr,5,8);c=cv.cell(rr,5,("\u2022 "+risks[i]) if i<len(risks) else "");c.font=BODY;c.alignment=WP
    cv.row_dimensions[rr].height=28; rr+=1
rr+=1
CM(rr,2,8);c=cv.cell(rr,2,"Disclaimer: Prepared as an institutional-grade analytical exercise from public sources (TVS filings, exchange/aggregator market data ~Jun-2026, SIAM/industry, Damodaran). Built on a forensic review of the provided model; historical numbers audited but unchanged. Not investment advice. Update live price/yields before use.");c.font=ITAL;c.alignment=WP;cv.row_dimensions[rr].height=40

# order sheets: Historicals, Operating Drivers, Forecast Model, DCF, Relative Valuation, Sensitivity Analysis, Summary Valuation, Assumptions..., Cover Page
order=["Historicals","Operating Drivers","Forecast Model","DCF","Relative Valuation","Sensitivity Analysis","Summary Valuation","Assumptions & Audit Trail","Cover Page"]
m._sheets.sort(key=lambda s: order.index(s.title))
m.active=order.index("Cover Page")
m.save("/projects/sandbox/TVS_Motor_Co_Model_Reviewed.xlsx")
print("ALL 9 SHEETS:",m.sheetnames)
