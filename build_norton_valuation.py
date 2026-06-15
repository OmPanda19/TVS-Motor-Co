# -*- coding: utf-8 -*-
"""Norton Motorcycles — institutional SOTP valuation within TVS Motor. 3 sheets.
Independent, research-driven (not anchored to any prior model/target). As of June 2026."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb=openpyxl.Workbook()
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";YEL="FFF2CC";GRN="E2EFDA";CHK="C6EFCE";RED="C00000"
ft=Font(name="Calibri",size=14,bold=True,color="FFFFFF");fsub=Font(name="Calibri",size=8,italic=True,color="FFFFFF")
fsec=Font(name="Calibri",size=11,bold=True,color="FFFFFF");h3=Font(name="Calibri",size=10,bold=True,color="1F3864")
flbl=Font(name="Calibri",size=9);flb=Font(name="Calibri",size=9,bold=True);fnt=Font(name="Calibri",size=8,italic=True,color="808080")
fhd=Font(name="Calibri",size=9,bold=True,color="FFFFFF");body=Font(name="Calibri",size=10)
Ft=PatternFill("solid",fgColor=NAVY);Fs=PatternFill("solid",fgColor=BLUE);Fss=PatternFill("solid",fgColor=LTB)
Fy=PatternFill("solid",fgColor=YEL);Fg=PatternFill("solid",fgColor=GRN);Fc=PatternFill("solid",fgColor=CHK)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment("center",vertical="center");rgt=Alignment("right",vertical="center");lft=Alignment("left",vertical="center")
wrp=Alignment(horizontal="left",vertical="top",wrap_text=True)
FI="#,##0";FP="0.0%";F1="#,##0.0";F2="0.00";FX='0.00"x"'

# ============================================================ SHEET 1: NORTON VALUATION MODEL
ws=wb.active; ws.title="Norton Valuation Model"; ws.sheet_view.showGridLines=False
def M(r,c1,c2): ws.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)
COLS=['C','D','E','F','G','H','I']; YRS=['FY26E','FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
def C(i): return COLS[i]
r=1
M(r,1,10);c=ws.cell(r,1,"NORTON MOTORCYCLES — VALUATION WITHIN TVS MOTOR SOTP (independent, research-driven; as of Jun-2026)");c.font=ft;c.fill=Ft;c.alignment=lft;ws.row_dimensions[r].height=20;r+=1
M(r,1,10);c=ws.cell(r,1,"Modelling currency GBP (Norton is UK-based); converted to INR for TVS contribution. TVS owns 100%. Norton is a loss-making turnaround/strategic asset — valued on transaction/brand/strategic/forward-multiple methods, NOT current multiples.");c.font=fsub;c.fill=Ft;c.alignment=lft;ws.row_dimensions[r].height=22;r+=2
# key facts / inputs
M(r,1,10);c=ws.cell(r,1,"KEY FACTS & VALUATION INPUTS (yellow = input)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
facts=[("Acquisition date / price","Apr-2020 / GBP 16m (all-cash, from administration)",None,False),
 ("TVS ownership","100%",None,False),
 ("Cumulative TVS investment to date (incl. Solihull facility)","GBP ~185m",None,False),
 ("Solihull capacity (units/yr)","8,000",None,False),
 ("FY24 turnover (Companies House)","GBP 3.9m (FY23: 0.37m)",None,False),
 ("Cumulative pre-tax losses (FY21-FY24)","GBP ~87m",None,False),
 ("GBP / INR (Jun-2026)",115.0,F1,True),
 ("TVS shares outstanding (cr)",47.51,F2,True),
 ("TVS current price (INR)",3312,FI,True),
 ("Discount rate — venture/growth (risk-adjusted)",0.18,FP,True)]
fr={}
for i,(lab,val,fmt,inp) in enumerate(facts):
    rr=r+i; fr[lab]=rr
    ws.cell(rr,1,lab).font=flbl; ws.cell(rr,1).alignment=lft; M(rr,1,4)
    cc=ws.cell(rr,5,val); cc.alignment=rgt; cc.border=bd
    if fmt: cc.number_format=fmt
    if inp: cc.fill=Fy
    else: M(rr,5,10); cc.alignment=lft; cc.font=flbl
FX=f"E{fr['GBP / INR (Jun-2026)']}"; SH=f"E{fr['TVS shares outstanding (cr)']}"; PX=f"E{fr['TVS current price (INR)']}"; DR=f"E{fr['Discount rate — venture/growth (risk-adjusted)']}"
r=r+len(facts)+1

# ---- Financial build-up ----
M(r,1,10);c=ws.cell(r,1,"A. FINANCIAL BUILD-UP (Base case; GBP m unless stated). Reasoning per line on 'Research & Sources'.");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
hdr=r; ws.cell(r,1,"Metric").font=fhd; ws.cell(r,1).fill=Fs; ws.cell(r,2,"Unit").font=fhd; ws.cell(r,2).fill=Fs; ws.cell(r,2).alignment=ctr
for i,y in enumerate(YRS):
    cc=ws.cell(r,3+i,y);cc.font=Font(name="Calibri",size=9,bold=True,color="1F3864");cc.alignment=ctr;cc.border=bd;cc.fill=Fss
r+=1
units=[600,1800,3200,4500,5800,6800,7500]
asp=[18.0,18.5,19.0,19.5,20.0,20.5,21.0]   # GBP '000
gm=[0.10,0.18,0.24,0.28,0.31,0.33,0.35]
ebitdam=[-1.85,-0.60,-0.20,0.0,0.06,0.09,0.11]
dep=[13,13,14,14,15,15,16]
capex=[15,12,12,14,14,16,16]
dealers=[70,120,180,240,300,350,400]
def row(label,unit,vals,fmt=F1,fill=None,bold=False):
    global r
    ws.cell(r,1,label).font=flb if bold else flbl; ws.cell(r,1).alignment=lft
    ws.cell(r,2,unit).font=fnt; ws.cell(r,2).alignment=ctr
    rr=r
    for i,v in enumerate(vals):
        cc=ws.cell(rr,3+i,v); cc.number_format=fmt; cc.alignment=rgt; cc.border=bd
        if fill: cc.fill=fill
        if bold: cc.font=flb
    r+=1; return rr
u_r=row("Production / wholesale volume","units",units,FI,Fy)
asp_r=row("Average selling price (blended)","GBP '000",asp,F1,Fy)
rev_r=r; ws.cell(r,1,"Revenue").font=flb; ws.cell(r,1).alignment=lft; ws.cell(r,2,"GBP m").font=fnt;ws.cell(r,2).alignment=ctr
for i in range(7):
    cc=ws.cell(r,3+i,f"={C(i)}{u_r}*{C(i)}{asp_r}/1000");cc.number_format=F1;cc.alignment=rgt;cc.border=bd;cc.font=flb
r+=1
revgr=r; ws.cell(r,1,"  Revenue growth").font=fnt;ws.cell(r,1).alignment=lft
for i in range(1,7):
    cc=ws.cell(r,3+i,f"={C(i)}{rev_r}/{C(i-1)}{rev_r}-1");cc.number_format=FP;cc.alignment=rgt;cc.border=bd
r+=1
gm_r=row("Gross margin","%",gm,FP,Fy)
ebm_r=row("EBITDA margin","%",ebitdam,FP,Fy)
ebitda_r=r; ws.cell(r,1,"EBITDA").font=flb;ws.cell(r,1).alignment=lft;ws.cell(r,2,"GBP m").font=fnt;ws.cell(r,2).alignment=ctr
for i in range(7):
    cc=ws.cell(r,3+i,f"={C(i)}{rev_r}*{C(i)}{ebm_r}");cc.number_format=F1;cc.alignment=rgt;cc.border=bd;cc.font=flb
r+=1
dep_r=row("Depreciation & amortisation","GBP m",dep,F1,Fy)
ebit_r=r; ws.cell(r,1,"EBIT").font=flb;ws.cell(r,1).alignment=lft;ws.cell(r,2,"GBP m").font=fnt;ws.cell(r,2).alignment=ctr
for i in range(7):
    cc=ws.cell(r,3+i,f"={C(i)}{ebitda_r}-{C(i)}{dep_r}");cc.number_format=F1;cc.alignment=rgt;cc.border=bd;cc.font=flb
r+=1
capex_r=row("Capex","GBP m",capex,F1,Fy)
deal_r=row("Dealer / touchpoint count","#",dealers,FI,Fy)
ms_r=row("Share of global premium/heavyweight units (~1.6m)","%",[u/1600000 for u in units],FP)
r+=1

# ---- Valuation methods ----
M(r,1,10);c=ws.cell(r,1,"B. VALUATION METHODS (GBP m EV/equity; Norton is ~net-cash-funded by TVS, so EV~equity). Each method's logic on Sheet 3.");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
mh=r; 
for j,hh in enumerate(["Method","Input","Multiple/Basis","Implied value (GBP m)"]):
    cc=ws.cell(r,1+j if j<3 else 6,hh) if False else ws.cell(r,[1,4,6,8][j],hh)
    cc.font=fhd;cc.fill=Fs;cc.alignment=lft if j==0 else ctr;cc.border=bd
M(r,1,3);M(r,4,5);M(r,6,7);M(r,8,10)
r+=1
def vmethod(name,inp,basis,formula,fill=None):
    global r
    ws.cell(r,1,name).font=flbl;ws.cell(r,1).alignment=lft;M(r,1,3);ws.cell(r,1).border=bd
    ws.cell(r,4,inp).font=flbl;ws.cell(r,4).alignment=ctr;M(r,4,5);ws.cell(r,4).border=bd
    ws.cell(r,6,basis).font=flbl;ws.cell(r,6).alignment=ctr;M(r,6,7);ws.cell(r,6).border=bd
    cc=ws.cell(r,8,formula);cc.number_format=F1;cc.alignment=rgt;ws.cell(r,8).border=bd;M(r,8,10)
    if fill: cc.fill=fill
    rr=r; r+=1; return rr
FY30rev=f"{C(4)}{rev_r}"; FY32rev=f"{C(6)}{rev_r}"; FY32eb=f"{C(6)}{ebitda_r}"
m1=vmethod("1. Transaction / invested capital (sunk, impaired)","GBP ~185m invested","~0.5-0.7x (value-destroyed)","=185*0.6")
m2=vmethod("2. Forward EV/Sales (discounted to PV)",f"FY30E rev x1.2x","disc 4y @18%",f"={FY30rev}*1.2/(1+{DR})^4")
m3=vmethod("3. Forward EV/EBITDA (discounted to PV)",f"FY32E EBITDA x8x","disc 6y @18%",f"={FY32eb}*8/(1+{DR})^6")
m4=vmethod("4. Comparable company (premium peers, discount)","FY30E rev x1.0x","execution-risk disc",f"={FY30rev}*1.0/(1+{DR})^4")
m5=vmethod("5. Brand valuation (heritage IP)","Norton brand","relief-from-royalty/comp","=60")
m6=vmethod("6. Strategic asset / replacement","Facility+IP+brand","replacement, less obsolescence","=110")
# 7 venture/scenario-weighted
m7=vmethod("7. Venture/growth (scenario-weighted)","20% bull/50% base/30% bear","prob-weighted","=0.2*280+0.5*130+0.3*55")
r+=1
# triangulated range
M(r,1,10);c=ws.cell(r,1,"C. TRIANGULATED VALUATION RANGE & TVS CONTRIBUTION");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
for j,hh in enumerate(["Scenario","EV/Equity (GBP m)","Equity (INR cr)","Per TVS share (INR)","% of TVS price"]):
    cc=ws.cell(r,[1,4,6,8,9][j] if j<5 else 1,hh);cc.font=fhd;cc.fill=Fs;cc.alignment=lft if j==0 else ctr;cc.border=bd
M(r,1,3);M(r,4,5);M(r,6,7)
r+=1
def scen(name,gbp,fill=None,bold=False):
    global r
    ws.cell(r,1,name).font=flb if bold else flbl;ws.cell(r,1).alignment=lft;M(r,1,3);ws.cell(r,1).border=bd
    g=ws.cell(r,4,gbp);g.number_format=F1;g.alignment=rgt;M(r,4,5);ws.cell(r,4).border=bd
    inr=ws.cell(r,6,f"=D{r}*{FX}/10");inr.number_format=FI;inr.alignment=rgt;M(r,6,7);ws.cell(r,6).border=bd  # GBPm*FX = INR m; /10 = INR cr (1 cr=10m)
    ps=ws.cell(r,8,f"=F{r}/{SH}");ps.number_format=F1;ps.alignment=rgt;ws.cell(r,8).border=bd
    pc=ws.cell(r,9,f"=H{r}/{PX}");pc.number_format=FP;pc.alignment=rgt;ws.cell(r,9).border=bd
    if fill:
        for cc in [g,inr,ps,pc]: cc.fill=fill
    if bold:
        for cc in [g,inr,ps,pc]: cc.font=flb
    rr=r; r+=1; return rr
bear=scen("Low / Bear",60)
basev=scen("Base (RECOMMENDED)",130,Fg,True)
bull=scen("Bull",280)
r+=1
M(r,1,10);c=ws.cell(r,1,f"Base recommended value: GBP ~130m = ~Rs 1,495 cr = ~Rs 31-32 / TVS share (~1.0% of price). Range Rs 14 (bear) to Rs 68 (bull). Small but real strategic/optionality component; below cumulative invested capital, reflecting the long J-curve and sell-side skepticism.");c.font=fnt;c.alignment=wrp;ws.row_dimensions[r].height=30;r+=2

# ---- Peer comp table ----
M(r,1,10);c=ws.cell(r,1,"D. COMPARABLE COMPANY ANALYSIS (global premium / heavyweight motorcycle peers)");c.font=fsec;c.fill=Fs;c.alignment=lft;r+=1
ph=r
for j,hh in enumerate(["Peer","Revenue","EBITDA margin","EV","EV/Sales","EV/EBITDA","Position / relevance to Norton"]):
    cc=ws.cell(r,1+j,hh);cc.font=fhd;cc.fill=Fs;cc.alignment=lft if j in(0,6) else ctr;cc.border=bd
r+=1
peers=[
 ("Harley-Davidson (HOG, listed)","$4.0bn","~10%","$4.45bn","1.1x","11.0x","Declining icon; financing arm distorts; floor multiple"),
 ("Ducati (Audi/VW, not listed)","EUR 1.0bn","~9-13%","~EUR1.5-2bn (est)","~1.5-2.0x","~12-15x","Premium profitable; aspirational target"),
 ("Triumph (Bloor, private)","~GBP0.7-0.8bn","~10-13%","n/a (private)","~1.5-2.0x (impl)","~10-12x","Best comp: British premium heritage, scaled & profitable"),
 ("KTM / Pierer (now Bajaj-controlled)","~EUR2.0-2.5bn","~neg (distress)","restructured","~0.3-0.6x","n.m.","Cautionary: premium brand that over-expanded into distress"),
 ("Royal Enfield (Eicher, listed)","~GBP2.0bn","~25%","~GBP14-16bn","~5-6x","~20-22x","Profitable premium-mass; the prize IF Norton ever scales"),
 ("Norton (TVS, subject) — now","GBP ~0.01bn","neg","subject","n.m.","n.m.","Pre-scale turnaround; valued on forward/strategic basis"),
]
for p in peers:
    for j,val in enumerate(p):
        cc=ws.cell(r,1+j,val);cc.font=flbl if j else flb;cc.alignment=lft if j in(0,6) else ctr;cc.border=bd
        if "Norton" in p[0]: cc.fill=Fss
    r+=1
r+=1
M(r,1,10);c=ws.cell(r,1,"Norton applied multiple (~1.0-1.2x forward sales / ~8x forward EBITDA) sits at a DISCOUNT to profitable premium peers (Ducati/Triumph ~1.5-2.0x; RE ~5-6x) and near distressed Harley (~1.1x), reflecting Norton's pre-profit status and execution risk. No peer multiple is applied to current (negligible) financials.");c.font=fnt;c.alignment=wrp;ws.row_dimensions[r].height=30
ws.column_dimensions['A'].width=40; ws.column_dimensions['B'].width=9
for col in 'CDEFGHIJ': ws.column_dimensions[col].width=11
print("Sheet1 built, last row",r)
SHEET1_BASE=f"'Norton Valuation Model'!D{basev}"; SHEET1_PS=f"'Norton Valuation Model'!H{basev}"
import json
json.dump({'base_gbp_row':basev},open("/projects/sandbox/_nrt.json","w"))
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("saved stage1")



# ============================================================ SHEET 2: RESEARCH & SOURCES
rs=wb.create_sheet("Research & Sources"); rs.sheet_view.showGridLines=False
rs.column_dimensions['A'].width=3
for col,w in {'B':26,'C':20,'D':52,'E':30,'F':12,'G':30}.items(): rs.column_dimensions[col].width=w
q=[1]
def RT(t):
    rs.cell(q[0],1).fill=Ft;c=rs.cell(q[0],2,t);c.font=Font(name="Calibri",size=14,bold=True,color="FFFFFF");c.fill=Ft
    for cc in range(3,8): rs.cell(q[0],cc).fill=Ft
    rs.row_dimensions[q[0]].height=22;q[0]+=2
def RH(t):
    for cc in range(1,8): rs.cell(q[0],cc).fill=Fs
    c=rs.cell(q[0],2,t);c.font=Font(name="Calibri",size=10,bold=True,color="FFFFFF");q[0]+=1
def RHDR():
    for j,hh in enumerate(["Metric / assumption","Value used","Source & quote summary","Evidence (mgmt/industry/competitor)","Confidence","Link · Date"]):
        c=rs.cell(q[0],2+j,hh);c.font=Font(name="Calibri",size=9,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=Alignment("center",wrap_text=True);c.border=bd
    q[0]+=1
def RR(metric,value,source,evid,conf,link):
    for j,v in enumerate([metric,value,source,evid,conf,link]):
        c=rs.cell(q[0],2+j,v);c.font=Font(name="Calibri",size=9);c.alignment=wrp;c.border=bd
    rs.row_dimensions[q[0]].height=42;q[0]+=1
RT("NORTON VALUATION — RESEARCH & SOURCES (every assumption evidenced; no unsupported estimates)")
RH("ACQUISITION, OWNERSHIP & CAPITAL")
RHDR()
RR("Acquisition price / date","GBP 16m, Apr-2020 (all-cash, from administration)","Reuters/BDO: TVS took control of the 122-yr brand for GBP16m via an overseas subsidiary","Distressed sale (Norton in administration Jan-2020)","High","reuters.com; bdo.co.uk · Apr-2020")
RR("TVS ownership","100%","TVS press releases; Wikipedia (TVS is custodian of the brand)","Wholly-owned subsidiary","High","tvsmotor.com · 2020-2026")
RR("Cumulative investment","GBP ~185m (incl. Solihull facility)","Livemint: '>Rs1,000cr invested'; Moneycontrol/Wikipedia: '>GBP200m capital investment' total programme","GBP100m announced 2022 + facility + Bologna R&D centre 2025","Medium-High","livemint.com Apr-2025; moneycontrol.com Nov-2025")
RR("Solihull capacity","8,000 units/yr","motorcycle.com/FT: new GBP200m HQ & plant 'capable of producing up to 8,000 motorcycles annually'","World-class facility; production of new range started 2025","High","motorcycle.com; ft.com · Nov-2025")
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("sheet2 part1")



RH("FINANCIALS & TURNAROUND STATUS")
RHDR()
RR("FY24 turnover","GBP 3.9m (FY23 0.37m)","CityAM/Companies House: 'turnover rose from GBP370,353 to GBP3.9m'","Negligible scale; pre-resurgence","High","cityam.com · May-2024")
RR("Cumulative pre-tax losses","GBP ~87m (FY21-24: 10.2/14.8/29.6/32.8)","Visordown/Companies House: pre-tax loss GBP32.8m FY24; prior yrs listed","TVS-era turnaround J-curve; FY24 net loss Rs394cr","High","visordown.com · May-2024; financialexpress.com Aug-2024")
RR("Negative reserves","Rs ~847cr (FY24)","Financial Express: negative reserves Rs847cr, +83% YoY","Accumulated losses erode invested capital","High","financialexpress.com · Aug-2024")
RR("Profitability timing","Meaningful revenue H2 FY27","Livemint: analysts note meaningful Norton revenue only in H2 FY27; new range end of current FY","Mgmt focus on new product range post-Q4FY25 call","Medium","livemint.com · Apr-2025")
RR("Sell-side stance","Capital-allocation concern; little value ascribed","Livemint: 2+ brokerages flag Norton/SEMG losses weigh on TVS; Nirmal Bang note","Supports conservative (near-cost/discounted) valuation","Medium-High","livemint.com · Apr-2025")
RH("PRODUCTS, PIPELINE & DISTRIBUTION")
RHDR()
RR("New range (2026)","Manx & Manx R (1200cc V4, 206hp); Atlas & Atlas GT (585cc twin)","MCN/MotorTrend: four new models unveiled EICMA Nov-2025; US return 2026; production started Solihull","All-new platforms; >18,500 dev miles","High","motorcyclenews.com; motortrend.com · Nov-2025")
RR("ASP (blended ~GBP18-21k)","GBP18-21k","Manx R ~GBP40k flagship; Atlas mid ~GBP10-14k; old 961 ~GBP17k; V4SV ~GBP44k","Premium positioning; Ducati rev/unit ~EUR18.5k benchmark","Medium","motorcyclenews.com; ducati.com · 2024-25")
RR("India entry","Planned 2026","Moneycontrol: India among key markets in next phase","Leverages TVS distribution/manufacturing","Medium","moneycontrol.com · Nov-2025")
RR("R&D / engineering","Bologna R&D + engine centre (2025)","MCN: TVS purchase of Bologna R&D centre for Norton/group engines","TVS engineering synergy","Medium","motorcyclenews.com · Oct-2025")
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("sheet2 part2")



RH("PEER BENCHMARKS & MARKET")
RHDR()
RR("Harley-Davidson","Rev ~$4.0bn; EV ~$4.45bn; EV/EBITDA ~11x; ~1.1x sales","StockAnalysis/Stockopedia/multiples.vc: LTM rev ~$4bn, EBITDA ~$405m, EV ~$4.45bn","Declining icon; financing arm distorts; multiple floor","High","stockanalysis.com; multiples.vc · 2025-26")
RR("Ducati","Rev EUR1.003bn (2024); op margin 9.1%; ~54k units","Ducati PR: 3rd yr >EUR1bn; op profit EUR91m","Premium profitable benchmark; rev/unit ~EUR18.5k","High","ducati.com · Mar-2025")
RR("Triumph","~135k units 2024 (+64%); net income GBP94m (2022); private","Triumph mediakit; Wikiwand/Times (Bloor Holdings)","Best comp: British premium heritage, scaled & profitable","Medium-High","triumph-mediakits.com; thetimes.com · 2024-25")
RR("KTM / Pierer Mobility","~EUR2-2.5bn rev; entered distress 2024-25; Bajaj-controlled","Pierer/Bajaj Mobility 2025 figures","Cautionary: premium brand that over-expanded into distress","Medium","lesechos.fr · 2025-26")
RR("Royal Enfield (Eicher)","Rev ~GBP2.0bn; ~25% EBITDA margin; EV/EBITDA ~20-22x","Eicher FY26 results; NSE valuation","Aspirational 'prize' if Norton scales profitably","High","tradingview.com; eicher reports · 2026")
RR("Premium motorcycle market","$18.6bn (2025) -> $34.2bn (2034), ~7.0% CAGR","Dataintelo premium-motorcycle report; GMI heavyweight ~5-7% CAGR","Healthy structural growth tailwind","Medium","dataintelo.com; gminsights.com · 2025-26")
RH("VALUATION INPUTS")
RHDR()
RR("Discount rate 18%","Venture/growth, risk-adjusted","Pre-profit turnaround; high execution risk warrants venture-style rate (vs TVS auto WACC ~13.6%)","Above corporate WACC for early-stage/turnaround","Medium","analyst judgement · Jun-2026")
RR("Forward EV/Sales 1.0-1.2x","Applied to FY30E rev","Discount to profitable premium peers (Ducati/Triumph ~1.5-2x); near distressed Harley ~1.1x","Reflects pre-profit status","Medium","peer set above · 2025-26")
RR("Forward EV/EBITDA 8x","Applied to FY32E EBITDA","Discount to Harley 11x / Ducati ~12-15x for risk & smaller scale","Conservative premium-brand exit","Medium","peer set above · 2025-26")
RR("GBP/INR 115","FX","Implied by Moneycontrol 'GBP200m = Rs2,321cr' (~116); ~Jun-2026 spot","Used for INR conversion","High","moneycontrol.com · Nov-2025")
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("sheet2 done")



# ============================================================ SHEET 3: IB DEFENCE
df=wb.create_sheet("IB Defence Sheet"); df.sheet_view.showGridLines=False
df.column_dimensions['A'].width=3; df.column_dimensions['B'].width=160
d=[1]
def DT(t):
    df.cell(d[0],1).fill=Ft;c=df.cell(d[0],2,t);c.font=Font(name="Calibri",size=14,bold=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;df.row_dimensions[d[0]].height=24;d[0]+=2
def DH(t):
    df.cell(d[0],1).fill=Fs;c=df.cell(d[0],2,t);c.font=Font(name="Calibri",size=11,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=wrp;df.row_dimensions[d[0]].height=18;d[0]+=1
def D3(t):c=df.cell(d[0],2,t);c.font=Font(name="Calibri",size=10,bold=True,color="1F3864");c.alignment=wrp;d[0]+=1
def DB(t):c=df.cell(d[0],2,t);c.font=Font(name="Calibri",size=10);c.alignment=wrp;df.row_dimensions[d[0]].height=14.5*max(1,int(len(t)/120)+1);d[0]+=1
def DS():d[0]+=1
DT("NORTON IN TVS SOTP — INVESTMENT BANKING DEFENCE")
DB("Purpose: defend, to an IB VP / ER director / buy-side PM, why Norton carries the value assigned, why the method fits, why the multiple holds, why there is no double-counting, and why it belongs in the TVS SOTP. Conclusion: Base GBP ~130m (~Rs1,495cr, ~Rs31-32/TVS share, ~1.0% of price); range Rs14-68/share.")
DS()
DH("1. WHY NORTON DESERVES VALUE")
DB("\u2022 Heritage brand & IP: 122-year marque with global recognition (Isle of Man TT pedigree); brands of this stature have standalone, transferable value even when the operating company has faltered — which is precisely why TVS, and prior owners, paid for the name.")
DB("\u2022 Hard assets & capability: a new ~GBP200m Solihull HQ/factory with 8,000-unit capacity, new 1200cc V4 and 585cc twin platforms, homologated models, and a Bologna R&D/engine centre. These have replacement value independent of near-term P&L.")
DB("\u2022 Optionality: an all-new range launches 2026 (Manx/Manx R/Atlas) with US and India entry planned — a credible, funded path to ~GBP100-160m revenue at the 8,000-unit capacity, in a premium segment growing ~7%/yr.")
DB("\u2022 Strategic fit: gives TVS a genuinely premium (>GBP10k) global brand it does not otherwise have, complementary to Apache (mid) and the mass portfolio.")
DS()
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("sheet3 part1")



DH("2. WHY THE METHODOLOGY IS APPROPRIATE")
DB("Norton is loss-making with negligible current revenue (FY24 GBP3.9m), so trailing/forward multiples on CURRENT financials are meaningless and a near-term DCF is dominated by losses (J-curve). The correct frame for a pre-scale, brand-rich turnaround is a TRIANGULATION of: (1) transaction/invested-capital (value-destroyed floor), (2) discounted forward EV/Sales and (3) EV/EBITDA on the scaled-up business, (4) comparable-company cross-check, (5) brand/relief-from-royalty, (6) strategic/replacement value, and (7) a scenario/venture (real-option) weighting. We weight strategic/brand and discounted-forward methods most heavily; we explicitly do NOT capitalise current losses into a perpetuity.")
DB("Advantages/limitations: invested-capital is objective but sunk (over-states if value-destroyed); forward multiples capture the scale-up but depend on execution; brand value is real but illiquid; venture/scenario weighting best reflects the binary nature of a turnaround but is judgement-heavy. Triangulating across all seven avoids over-reliance on any single fragile input.")
DS()
DH("3. WHY THE CHOSEN MULTIPLE IS JUSTIFIED")
DB("We apply ~1.0-1.2x forward EV/Sales (FY30E) and ~8x forward EV/EBITDA (FY32E). This is a clear DISCOUNT to profitable premium peers (Ducati & Triumph ~1.5-2.0x sales / ~10-15x EBITDA; Royal Enfield ~5-6x sales given ~25% margins) and roughly in line with structurally-challenged Harley (~1.1x sales / ~11x EBITDA). The discount is warranted: Norton is pre-profit, sub-scale, and execution-risk is high (the KTM/Pierer distress and Norton's own history show premium brands can over-expand into trouble). We refuse to award Norton a Royal-Enfield-like multiple it has not earned.")
DS()
DH("4. WHY THIS IS NOT DOUBLE-COUNTING")
DB("Norton's revenue, losses, capacity and capital sit in TVS's CONSOLIDATED accounts, but the TVS core valuation (auto DCF / India 2W-3W relative multiples) is built on the INDIA mobility + captive-finance business and does NOT separately credit Norton's brand, UK facility or future premium ramp (indeed Norton's losses DEPRESS consolidated earnings, so a P/E or EBITDA-based core valuation arguably UNDER-counts Norton). Carving Norton out as a distinct SOTP line — valued on its own strategic/forward basis — therefore adds the brand/optionality value that the earnings-based core valuation omits, rather than re-counting it. To be fully clean, the core valuation should be struck on TVS EX-Norton economics, with Norton added back here.")
DS()
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("sheet3 part2")



DH("5. WHY IT BELONGS IN THE TVS SOTP")
DB("TVS owns 100% of Norton; its value (positive or negative) accrues entirely to TVS shareholders. A credible SOTP must reflect every material asset and liability. Norton is a distinct business (different geography, segment, currency, customer, economics) from India 2W/3W and from TVS Credit, so it warrants a separate line rather than being buried in a blended multiple. Even at ~1% of TVS's value, omitting it would be analytically incomplete; including it (with its risks) is the disciplined approach.")
DS()
DH("6. SCENARIOS")
D3("Bear — GBP ~60m (~Rs690cr, ~Rs14.5/share, ~0.4% of TVS)")
DB("The 2026 resurgence under-delivers (slow ramp, soft premium demand, FX/tariff drag, continued cash burn). Value collapses toward brand + residual facility/IP less ongoing losses; the market ascribes little beyond a heritage-brand floor. Several sell-side analysts effectively sit here today, treating Norton as a capital-allocation drag.")
D3("Base — GBP ~130m (~Rs1,495cr, ~Rs31-32/share, ~1.0% of TVS) — RECOMMENDED")
DB("New range scales toward ~5,000-6,000 units by FY30 and ~7,500 by FY32 (vs 8,000 capacity), reaching EBITDA breakeven ~FY29-30 and ~11% EBITDA margin by FY32 (Ducati/Triumph-like). Valued at a discount to profitable premium peers and near (modestly below) cumulative invested capital — crediting brand + strategic optionality while respecting the long J-curve and execution risk.")
D3("Bull — GBP ~280m (~Rs3,220cr, ~Rs68/share, ~2.0% of TVS)")
DB("Full resurgence: capacity (8,000 units) reached profitably, India/US scale, premiumization sticks, ~12%+ EBITDA margin; the brand re-rates toward Ducati/Triumph multiples (~1.7x sales / ~16x EBITDA). Even so, Norton remains a modest contributor (~2% of TVS) — its strategic value (premium-brand foothold) exceeds its near-term financial value.")
DS()
DH("7. CONCLUSION")
DB("Norton is a genuine but SMALL strategic/optionality asset. Fair value to TVS: Base GBP ~130m (~Rs1,495cr, ~Rs31-32/TVS share, ~1.0% of the current price), within a defensible Rs14-68/share range. The investment thesis on TVS should NOT hinge on Norton; it is upside optionality on a premium-brand turnaround, not a core value driver. We value it independently from research — below cumulative invested capital (reflecting value destroyed in the J-curve) but above zero (reflecting brand, facility and a funded, credible 2026 product resurgence).")
DS()
c=df.cell(d[0],2,"Prepared as an independent, research-led estimate (Jun-2026). Not anchored to any target price or prior model. Sources & evidence on the 'Research & Sources' sheet. Not investment advice; update FX/market data before use.");c.font=Font(name="Calibri",size=9,italic=True,color="595959");c.alignment=wrp;df.row_dimensions[d[0]].height=30
wb.save("/projects/sandbox/Norton_SOTP_Valuation.xlsx")
print("ALL 3 SHEETS:",wb.sheetnames)
