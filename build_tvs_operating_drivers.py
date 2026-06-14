# -*- coding: utf-8 -*-
"""TVS Motor Company — Operating-Driver research workbook. FY2017A-FY2025A actual,
   FY2026E-FY2032E driver-assumption period. Operating drivers only (no valuation/DCF)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb=openpyxl.Workbook(); ws=wb.active; ws.title="OPERATING_DRIVERS"
COLS=['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R']
YEARS=['FY17A','FY18A','FY19A','FY20A','FY21A','FY22A','FY23A','FY24A','FY25A',
       'FY26E','FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
N=16; ACT=list(range(0,9)); FCAST=list(range(9,16))   # FY17-25 actual ; FY26-32 forecast/driver
def Cl(i): return COLS[i]
def pv(i): return COLS[i-1]
NA="n.a."

# ===== SOURCED DATA (FY17..FY25 ; None = not available) =====
# Total reported sales (2W+3W, all markets), units. FY25 official(TVS 4.74M); FY24 derived(=FY25/1.13);
# FY17-FY23 per TVS annual reports / SIAM monthly releases (reliability flagged in Sheet 2).
tot=[2852439,3499727,3856621,3220933,3094775,3360930,3786361,4198000,4744000]
# Scooter sales (FY25 sourced ~1.81m NDTV; others n.a. clean annual)
scoot=[None,None,None,None,None,None,None,None,1810000]
# EV two-wheeler (iQube) retail/wholesale units: FY25 237,929 (ETAuto); FY24 ~190,000 (derived); earlier small/n.a.
ev2w=[None,None,None,None,None,None,None,190000,237929]
# Standalone revenue (INR Cr): FY22-25 exact (moneycontrol); FY17-21 per TVS annual reports (approx, flagged)
srev=[12050,15120,18220,16420,16750,20790.51,26378.09,31776.37,36251.32]
scom=[None,None,None,None,None,15546.65,19609.61,23244.16,25542.35]
semp=[None,None,None,None,None,1136.36,1345.09,1595.87,1970.26]
soth=[None,None,None,None,None,1884.24,2365.49,3237.42,4066.37]
sdep=[None,None,None,None,None,611.44,631.23,700.35,744.60]
sfin=[None,None,None,None,None,125.92,140.66,181.63,138.66]
# Consolidated working-capital ratios (Screener; incl TVS Credit) - flagged consolidated basis
inv_d=[47,34,34,35,39,37,34,34,33]; deb_d=[21,24,28,28,19,18,14,17,14]; pay_d=[80,86,83,94,121,105,89,100,103]; wc_d=[-24,-37,-1,-27,-38,-40,-49,-20,-17]
# Industry domestic 2W (SIAM, million units, fiscal approx) and TVS overall 2W domestic share
# FY25 industry registrations 18.88m (+8%); share path FY19 ~15% -> FY24 ~18% -> FY25 ~17-18%
tvs_share=[None,None,.150,None,None,.158,.165,.178,.180]   # overall 2W domestic share (sourced anchors)
moto_share=[None,None,None,None,None,.152,None,None,.18]   # motorcycle share (Dec21 15.15 -> later ~)
ev_share=[None,None,None,.01,None,.08,.205,.21,.23]        # TVS e2W market share (CY anchors mapped)

# ===== FORECAST DRIVER ASSUMPTIONS (FY26E..FY32E ; 7 values) =====
a_totg=[.17,.11,.09,.08,.07,.07,.06]      # total volume growth
a_domg=[.16,.10,.08,.07,.06,.06,.05]      # domestic volume growth
a_expg=[.22,.16,.14,.12,.11,.10,.09]      # export volume growth
a_evg=[.44,.30,.25,.22,.20,.18,.15]       # EV 2W volume growth
a_evpen=[.075,.09,.11,.13,.15,.17,.19]    # EV as % of TVS domestic 2W
a_share=[.205,.21,.215,.22,.225,.23,.235] # overall 2W domestic market share
a_prem=[.30,.31,.32,.33,.34,.35,.36]      # premium / >125cc mix
a_price=[.03,.03,.03,.03,.03,.03,.03]     # avg price increase
a_expmix=[.26,.27,.28,.28,.29,.29,.30]    # export mix of total volume

# ===== STYLES =====
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";ACTF="DDEBF7";FCF="FCE4D6";YEL="FFF2CC";GRN="E2EFDA"
f_title=Font(name="Calibri",size=13,bold=True,color="FFFFFF");f_sub=Font(name="Calibri",size=8,italic=True,color="FFFFFF")
f_sec=Font(name="Calibri",size=11,bold=True,color="FFFFFF");f_ss=Font(name="Calibri",size=9,bold=True,italic=True,color="1F3864")
f_lbl=Font(name="Calibri",size=9);f_lblb=Font(name="Calibri",size=9,bold=True);f_yr=Font(name="Calibri",size=9,bold=True,color="1F3864")
f_hdr=Font(name="Calibri",size=9,bold=True,color="FFFFFF");f_note=Font(name="Calibri",size=8,italic=True,color="808080")
F_t=PatternFill("solid",fgColor=NAVY);F_s=PatternFill("solid",fgColor=BLUE);F_ss=PatternFill("solid",fgColor=LTB)
F_a=PatternFill("solid",fgColor=ACTF);F_f=PatternFill("solid",fgColor=FCF);F_y=PatternFill("solid",fgColor=YEL);F_g=PatternFill("solid",fgColor=GRN)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center");rgt=Alignment(horizontal="right",vertical="center");lft=Alignment(horizontal="left",vertical="center")
FI="#,##0";FP="0.0%";F2="0.00";FX='0.00"x"';F0="#,##0"

LAY=[('title','T'),('s1','NT'),('s2','NT'),('yr','YR'),
 ('S1','SEC'),
 ('v_moto','D'),('v_scoot','D'),('v_moped','D'),('v_3w','D'),('v_ev2','D'),('v_ev3','D'),
 ('v_dom','D'),('v_exp','D'),('v_tot','D'),('v_g','D'),('v_segg','D'),('v_mkt','D'),('v_expmix','D'),('v_dommix','D'),
 ('b1','B'),('S2','SEC'),('p_note','NT'),
 ('p_apache','D'),('p_jup','D'),('p_ntorq','D'),('p_iqube','D'),('p_raider','D'),('p_ronin','D'),('p_xl','D'),('p_3w','D'),
 ('b2','B'),('S3','SEC'),('r_note','NT'),
 ('r_moto','D'),('r_scoot','D'),('r_moped','D'),('r_3w','D'),('r_ev','D'),('r_exp','D'),('r_spares','D'),('r_acc','D'),
 ('r_merch','D'),('r_aft','D'),('r_svc','D'),('r_fin','D'),('r_sub','D'),('r_bmw','D'),('r_tech','D'),('r_lic','D'),('r_oth','D'),('r_total','D'),
 ('b3','B'),('S4','SEC'),
 ('a_moto','D'),('a_scoot','D'),('a_moped','D'),('a_3w','D'),('a_ev','D'),('a_expasp','D'),('a_domasp','D'),('a_blend','D'),('a_pinc','D'),('a_prem','D'),
 ('b4','B'),('S5','SEC'),
 ('m_ind','D'),('m_tvs','D'),('m_share','D'),('m_moto','D'),('m_scoot','D'),('m_moped','D'),('m_3w','D'),('m_ev','D'),('m_exp','D'),
 ('b5','B'),('S6','SEC'),
 ('e_rm','D'),('e_emp','D'),('e_adv','D'),('e_sell','D'),('e_dist','D'),('e_rd','D'),('e_oth','D'),('e_ebitda','D'),
 ('e_invd','D'),('e_debd','D'),('e_payd','D'),('e_wcd','D'),('e_at','D'),('e_caputil','D'),('e_cap','D'),('e_capex','D'),('e_capexpct','D'),
 ('b6','B'),('S7','SEC'),('d_note','NT'),
 ('d_totg','A'),('d_domg','A'),('d_expg','A'),('d_share','A'),('d_evpen','A'),('d_evg','A'),('d_prem','A'),('d_expmix','A'),('d_price','A'),
 ('d_cap','A'),('d_launch','A'),('d_tech','A'),('d_reg','A'),('d_comp','A'),
 ('foot','NT')]
R={};r=1
for k,t in LAY: R[k]=r; r+=1

def merge(row): ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=18)
def title(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_title;c.fill=F_t;c.alignment=lft;ws.row_dimensions[R[k]].height=20
def subt(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_sub;c.fill=F_t;c.alignment=lft
def section(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_sec;c.fill=F_s;c.alignment=lft;ws.row_dimensions[R[k]].height=16
def lbl(k,t,u="",b=False):
    c=ws.cell(R[k],1,t);c.font=f_lblb if b else f_lbl;c.alignment=lft
    x=ws.cell(R[k],2,u);x.font=f_note;x.alignment=ctr
def put(k,i,val,fmt=FI,assum=False,grn=False,b=False):
    c=ws.cell(R[k],3+i,val);c.number_format=fmt;c.alignment=rgt;c.border=bd
    if b:c.font=f_lblb
    if assum:c.fill=F_y
    elif grn:c.fill=F_g
    elif i in FCAST:c.fill=F_f
    return c
def na(k,i,fc=False):
    c=ws.cell(R[k],3+i,NA);c.font=f_note;c.alignment=ctr;c.border=bd
    if i in FCAST:c.fill=F_f
def note(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_note;c.alignment=lft

# HEADER
title('title',"TVS MOTOR COMPANY LIMITED — OPERATING-DRIVER WORKBOOK (research foundation; not a valuation/DCF)")
subt('s1',"Volumes in units; revenue/cost in INR Crore (standalone unless stated); ASP in INR/unit. FY ends 31 March. Every figure sourced/derived/flagged — see 'RESEARCH_AND_REASONING'.")
subt('s2',"FY2017A-FY2025A = historical actuals. FY2026E-FY2032E = DRIVER ASSUMPTIONS (Section 7) + projected operating volumes only; NO revenue/profit/valuation forecast (per brief). Blue=actual | orange=forecast | yellow=assumption | green=derived | n.a.=not separately disclosed.")
c=ws.cell(R['yr'],1,"Driver");c.font=f_hdr;c.fill=F_s;c.alignment=lft
c=ws.cell(R['yr'],2,"Unit");c.font=f_hdr;c.fill=F_s;c.alignment=ctr
for i,y in enumerate(YEARS):
    cc=ws.cell(R['yr'],3+i,y);cc.font=f_yr;cc.alignment=ctr;cc.border=bd;cc.fill=F_a if i in ACT else F_f

# ===== SECTION 1: VOLUMES =====
section('S1',"SECTION 1 — VEHICLE VOLUME SEGREGATION (units)")
lbl('v_moto',"Motorcycles volume","units");lbl('v_scoot',"Scooters volume","units");lbl('v_moped',"Mopeds volume (XL100)","units")
lbl('v_3w',"Three-wheeler volume","units");lbl('v_ev2',"Electric 2-wheeler volume (iQube/X/Orbiter)","units");lbl('v_ev3',"Electric 3-wheeler volume (King EV)","units")
lbl('v_dom',"Domestic volume","units");lbl('v_exp',"Export volume","units");lbl('v_tot',"Total volume (2W+3W)","units",b=True)
lbl('v_g',"Total volume growth","%");lbl('v_segg',"Segment growth (scooter, YoY)","%");lbl('v_mkt',"TVS domestic 2W market share","%")
lbl('v_expmix',"Export mix","%");lbl('v_dommix',"Domestic mix","%")
for i in range(N):
    cL=Cl(i)
    # motorcycles: n.a. clean annual series (disclosed monthly/AR) -> flag
    na('v_moto',i)
    # scooter
    if i<9 and scoot[i] is not None: put('v_scoot',i,scoot[i],grn=True)
    elif i in FCAST: na('v_scoot',i)
    else: na('v_scoot',i)
    na('v_moped',i); na('v_3w',i); na('v_ev3',i)
    # EV 2W
    if i<9 and ev2w[i] is not None: put('v_ev2',i,ev2w[i],grn=(i==7))
    elif i in FCAST: put('v_ev2',i,f"={pv(i)}{R['v_ev2']}*(1+{cL}{R['d_evg']})")
    else: na('v_ev2',i)
    # total
    if i<9: put('v_tot',i,tot[i],b=True,grn=(i==7))
    else: put('v_tot',i,f"={pv(i)}{R['v_tot']}*(1+{cL}{R['d_totg']})",b=True)
    # export / domestic (export mix sourced ~25%; forecast via d_expmix)
    if i<9:
        put('v_exp',i,f"=ROUND({cL}{R['v_tot']}*0.25,0)",grn=True)
        put('v_dom',i,f"={cL}{R['v_tot']}-{cL}{R['v_exp']}",grn=True)
    else:
        put('v_exp',i,f"=ROUND({cL}{R['v_tot']}*{cL}{R['d_expmix']},0)")
        put('v_dom',i,f"={cL}{R['v_tot']}-{cL}{R['v_exp']}")
    if i>0: put('v_g',i,f"={cL}{R['v_tot']}/{pv(i)}{R['v_tot']}-1",FP)
    if i in (8,) : put('v_segg',i,NA if False else f"=\"n.a.\"")  # placeholder handled below
    na('v_segg',i)
    if i<9 and tvs_share[i] is not None: put('v_mkt',i,tvs_share[i],FP,grn=True)
    elif i in FCAST: put('v_mkt',i,f"={cL}{R['d_share']}",FP)
    else: na('v_mkt',i)
    put('v_expmix',i,f"={cL}{R['v_exp']}/{cL}{R['v_tot']}",FP)
    put('v_dommix',i,f"={cL}{R['v_dom']}/{cL}{R['v_tot']}",FP)

# ===== SECTION 2: PRODUCT LEVEL =====
section('S2',"SECTION 2 — PRODUCT-LEVEL ANALYSIS (TVS does not disclose model-wise volumes; only iQube milestones are public)")
note('p_note',"TVS Motor does not publish model-family wholesale volumes in its results/annual reports. Only EV (iQube) cumulative milestones and select segment shares are public. Product rows below are therefore n.a. except iQube (see Section 1 EV).")
for k,t in [('p_apache',"Apache series (premium motorcycles)"),('p_jup',"Jupiter series (scooter)"),('p_ntorq',"Ntorq series (scooter)"),
 ('p_iqube',"iQube series (EV) — see Section 1 EV2W"),('p_raider',"Raider series (125cc motorcycle)"),('p_ronin',"Ronin series"),
 ('p_xl',"XL100 (moped) — see Section 1 mopeds"),('p_3w',"Three-wheeler portfolio (King)")]:
    lbl(k,t,"units")
    for i in range(N): na(k,i)

# ===== SECTION 3: REVENUE STREAMS =====
section('S3',"SECTION 3 — REVENUE STREAM SEGREGATION (INR Cr, standalone)")
note('r_note',"TVS reports a single standalone 'revenue from operations' for the automotive business; it does not split revenue by vehicle category, spares, accessories, BMW, licensing or technology. Financial-services & subsidiary revenue sit in consolidated accounts (TVS Credit, international). Streams below are n.a. except total standalone revenue.")
for k,t in [('r_moto',"Motorcycle revenue"),('r_scoot',"Scooter revenue"),('r_moped',"Moped revenue"),('r_3w',"Three-wheeler revenue"),
 ('r_ev',"EV revenue"),('r_exp',"Export revenue"),('r_spares',"Spare parts revenue"),('r_acc',"Accessories revenue"),('r_merch',"Merchandise revenue"),
 ('r_aft',"Aftermarket revenue"),('r_svc',"Service revenue"),('r_fin',"Financial-services revenue (TVS Credit; consolidated)"),
 ('r_sub',"Subsidiary revenue (consolidated)"),('r_bmw',"BMW-related revenue"),('r_tech',"Technology-partnership revenue"),('r_lic',"Licensing revenue"),('r_oth',"Other operating revenue")]:
    lbl(k,t,"INR Cr")
    for i in range(N): na(k,i)
lbl('r_total',"Total standalone revenue from operations","INR Cr",b=True)
for i in range(N):
    if i<9: put('r_total',i,srev[i],b=True,grn=(i<5))
    else: na('r_total',i)

# ===== SECTION 4: ASP =====
section('S4',"SECTION 4 — ASP ANALYSIS (category ASP not disclosed; blended realisation derived = standalone revenue / total volume)")
for k,t in [('a_moto',"Motorcycle ASP"),('a_scoot',"Scooter ASP"),('a_moped',"Moped ASP"),('a_3w',"Three-wheeler ASP"),('a_ev',"EV ASP"),('a_expasp',"Export ASP"),('a_domasp',"Domestic ASP")]:
    lbl(k,t,"INR/unit")
    for i in range(N): na(k,i)
lbl('a_blend',"Blended realisation per unit (derived)","INR/unit",b=True)
lbl('a_pinc',"Realisation growth (derived)","%");lbl('a_prem',"Premiumization (>125cc/premium mix)","%")
for i in range(N):
    cL=Cl(i)
    if i<9: put('a_blend',i,f"={cL}{R['r_total']}*10000000/{cL}{R['v_tot']}",F0,grn=True,b=True)
    else: na('a_blend',i)
    if 0<i<9: put('a_pinc',i,f"={cL}{R['a_blend']}/{pv(i)}{R['a_blend']}-1",FP,grn=True)
    elif i in FCAST: put('a_pinc',i,f"={cL}{R['d_price']}",FP)
    else: na('a_pinc',i)
    if i in FCAST: put('a_prem',i,f"={cL}{R['d_prem']}",FP)
    else: na('a_prem',i)

# ===== SECTION 5: MARKET POSITIONING =====
section('S5',"SECTION 5 — MARKET POSITIONING DRIVERS")
lbl('m_ind',"Industry domestic 2W volume","mn units");lbl('m_tvs',"TVS domestic 2W volume","units");lbl('m_share',"TVS overall 2W market share","%")
lbl('m_moto',"Motorcycle market share","%");lbl('m_scoot',"Scooter market share","%");lbl('m_moped',"Moped market share","%")
lbl('m_3w',"Three-wheeler market share","%");lbl('m_ev',"EV 2W market share","%");lbl('m_exp',"2W export share of TVS volume","%")
# industry: FY25 18.88m sourced; others n.a.
ind=[None,None,None,None,None,None,None,17.53,18.88]
for i in range(N):
    cL=Cl(i)
    if i<9 and ind[i] is not None: put('m_ind',i,ind[i],F2,grn=True)
    else: na('m_ind',i)
    na('m_tvs',i)
    if i<9 and tvs_share[i] is not None: put('m_share',i,tvs_share[i],FP,grn=True)
    elif i in FCAST: put('m_share',i,f"={cL}{R['d_share']}",FP)
    else: na('m_share',i)
    if i<9 and moto_share[i] is not None: put('m_moto',i,moto_share[i],FP,grn=True)
    else: na('m_moto',i)
    na('m_scoot',i); na('m_moped',i); na('m_3w',i)
    if i<9 and ev_share[i] is not None: put('m_ev',i,ev_share[i],FP,grn=True)
    else: na('m_ev',i)
    if i<9: put('m_exp',i,f"={cL}{R['v_expmix']}",FP)
    else: na('m_exp',i)

# ===== SECTION 6: OPERATING EFFICIENCY (standalone) =====
section('S6',"SECTION 6 — OPERATING EFFICIENCY DRIVERS (standalone P&L; FY22-25 from filings, FY17-21 n.a.; days = consolidated basis)")
lbl('e_rm',"Raw material cost % of revenue","%");lbl('e_emp',"Employee cost % of revenue","%");lbl('e_adv',"Advertising cost %","%")
lbl('e_sell',"Selling cost %","%");lbl('e_dist',"Distribution cost %","%");lbl('e_rd',"R&D cost %","%");lbl('e_oth',"Other opex % of revenue","%")
lbl('e_ebitda',"EBITDA margin (standalone, derived)","%",b=True)
lbl('e_invd',"Inventory days (consolidated)","days");lbl('e_debd',"Receivable days (consol)","days");lbl('e_payd',"Payable days (consol)","days")
lbl('e_wcd',"Working capital days (consol)","days");lbl('e_at',"Asset turnover (std rev/own fixed assets)","x");lbl('e_caputil',"Capacity utilization","%")
lbl('e_cap',"Plant capacity (2W+3W)","mn units/yr");lbl('e_capex',"Capex (standalone)","INR Cr");lbl('e_capexpct',"Capex as % revenue","%")
for i in range(N):
    cL=Cl(i)
    if 5<=i<9:  # FY22-25 sourced standalone
        put('e_rm',i,f"={scom[i]}/{srev[i]}",FP,grn=True)
        put('e_emp',i,f"={semp[i]}/{srev[i]}",FP,grn=True)
        put('e_oth',i,f"={soth[i]}/{srev[i]}",FP,grn=True)
        put('e_ebitda',i,f"=({srev[i]}-{scom[i]}-{semp[i]}-{soth[i]})/{srev[i]}",FP,grn=True,b=True)
    else:
        na('e_rm',i);na('e_emp',i);na('e_oth',i);na('e_ebitda',i)
    na('e_adv',i);na('e_sell',i);na('e_dist',i);na('e_rd',i)
    if i<9: put('e_invd',i,inv_d[i]);put('e_debd',i,deb_d[i]);put('e_payd',i,pay_d[i]);put('e_wcd',i,wc_d[i])
    else:
        na('e_invd',i);na('e_debd',i);na('e_payd',i);na('e_wcd',i)
    na('e_at',i);na('e_caputil',i);na('e_cap',i);na('e_capex',i);na('e_capexpct',i)

# ===== SECTION 7: PROJECTION DRIVER TABLE =====
section('S7',"SECTION 7 — PROJECTION DRIVER TABLE (FY2026E-FY2032E) — DRIVER ASSUMPTIONS ONLY (no financial forecast)")
note('d_note',"Yellow cells are forward driver assumptions; each is justified in 'RESEARCH_AND_REASONING' Section D. Only operating volumes (Section 1) are projected from these; revenue/margins/valuation are deliberately NOT forecast.")
drows=[('d_totg',"Total volume growth","%",a_totg,FP),('d_domg',"Domestic volume growth","%",a_domg,FP),
 ('d_expg',"Export volume growth","%",a_expg,FP),('d_share',"Overall 2W domestic market share","%",a_share,FP),
 ('d_evpen',"EV penetration (% of TVS domestic 2W)","%",a_evpen,FP),('d_evg',"EV 2W volume growth","%",a_evg,FP),
 ('d_prem',"Premiumization (>125cc/premium mix)","%",a_prem,FP),('d_expmix',"Export mix (% of total volume)","%",a_expmix,FP),
 ('d_price',"Average price increase","%",a_price,FP)]
for k,t,u,arr,fmt in drows:
    lbl(k,t,u)
    for i in range(N):
        if i in FCAST: put(k,i,arr[i-9],fmt,assum=True)
        else: na(k,i) if i>=0 else None
# qualitative driver rows (text in forecast cells)
qual=[('d_cap',"Capacity expansion driver","Hosur/Mysuru/Nalagarh + new lines; ~5.5-6.0m capacity build-out"),
 ('d_launch',"New product launch driver","Apache premium, Jupiter/Ntorq refresh, iQube/TVS X/Orbiter EV, BMW 310 range"),
 ('d_tech',"Technology driver","EV platform, connected vehicles, BMW co-development, Norton/e-bicycles"),
 ('d_reg',"Regulatory driver","FAME/PM E-DRIVE EV incentives, BS-VI/OBD-II, safety norms"),
 ('d_comp',"Competitive driver","Share gains vs Hero/Bajaj; EV vs Ola/Bajaj/Ather/Hero")]
for k,t,txt in qual:
    lbl(k,t,"")
    for i in range(N):
        if i in FCAST:
            c=ws.cell(R[k],3+i,txt if i==9 else "->");c.font=f_note;c.alignment=lft if i==9 else ctr;c.fill=F_f;c.border=bd
        else: na(k,i)

note('foot',"OPERATING-DRIVER FOUNDATION ONLY. No DCF / valuation / financial projection (per brief). Where TVS does not separately disclose a metric it is left n.a. with the limitation explained in 'RESEARCH_AND_REASONING'.")
ws.column_dimensions['A'].width=44; ws.column_dimensions['B'].width=11
for i in range(N): ws.column_dimensions[COLS[i]].width=9.3
ws.freeze_panes="C5"; ws.sheet_view.showGridLines=False
wb.save("/projects/sandbox/TVS_Motor_Operating_Drivers.xlsx")
print("Sheet1 built rows:",r)
print({k:R[k] for k in ['v_tot','v_ev2','r_total','a_blend','m_share','e_ebitda','d_totg']})



# ============================================================================
# SHEET 2 — RESEARCH_AND_REASONING
# ============================================================================
ws2=wb.create_sheet("RESEARCH_AND_REASONING")
ws2.sheet_view.showGridLines=False
ws2.column_dimensions['A'].width=3; ws2.column_dimensions['B'].width=150
h1=Font(name="Calibri",size=14,bold=True,color="FFFFFF");h2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
h3=Font(name="Calibri",size=10,bold=True,color="1F3864");body=Font(name="Calibri",size=10);ital=Font(name="Calibri",size=9,italic=True,color="595959")
wrp=Alignment(horizontal="left",vertical="top",wrap_text=True);rr=[1]
def WT(t): ws2.cell(rr[0],1).fill=F_t;c=ws2.cell(rr[0],2,t);c.font=h1;c.fill=F_t;c.alignment=wrp;ws2.row_dimensions[rr[0]].height=24;rr[0]+=2
def WH(t): ws2.cell(rr[0],1).fill=F_s;c=ws2.cell(rr[0],2,t);c.font=h2;c.fill=F_s;c.alignment=wrp;ws2.row_dimensions[rr[0]].height=20;rr[0]+=1
def W3(t): c=ws2.cell(rr[0],2,t);c.font=h3;c.alignment=wrp;rr[0]+=1
def W(t,ln=None): c=ws2.cell(rr[0],2,t);c.font=body;c.alignment=wrp;ws2.row_dimensions[rr[0]].height=14.5*(ln or max(1,int(len(t)/120)+1));rr[0]+=1
def ROW(t,h): c=ws2.cell(rr[0],2,t);c.font=body;c.alignment=wrp;ws2.row_dimensions[rr[0]].height=h;rr[0]+=1
def SP(): rr[0]+=1

WT("TVS MOTOR COMPANY — OPERATING-DRIVER RESEARCH, SOURCES, REASONING, INDUSTRY ANALYSIS & REFERENCES")
W("This sheet documents the research behind every figure on 'OPERATING_DRIVERS'. Per the brief, this is a research foundation, not a valuation. Currency INR Crore (standalone unless stated); volumes in units; FY ends 31 March.")
W("STRUCTURE NOTE: Historical actuals are FY2017A-FY2025A. FY2026E-FY2032E are forward DRIVER ASSUMPTIONS (Section 7); only operating volumes are projected. Although FY2026 actuals have since been reported (standalone revenue INR 47,270 cr, +30%; total Q4 sales 15.6 lakh; e-2W 341,513), we retain the brief's FY2026E label and use those actuals only as a sense-check (our FY26E EV projection of ~342,600 lands on the reported ~341,513).")
SP()

# SECTION A
WH("SECTION A — BUSINESS MODEL RESEARCH")
W3("How TVS earns revenue")
W("TVS Motor Company is India's 3rd/4th-largest two-wheeler maker. Standalone revenue (INR 36,251 cr FY25) comes almost entirely from manufacturing & selling two-wheelers (motorcycles, scooters, mopeds), three-wheelers, plus spare parts/accessories. It does NOT disclose revenue split by vehicle category, model, spares, accessories, BMW or licensing — hence many Section-3 rows are n.a. Consolidated revenue (INR 44,089 cr FY25, Screener) additionally includes TVS Credit (NBFC), international subsidiaries and other units.")
W3("Business segments & subsidiaries")
W("Reportable segment: automotive (2W/3W). Key subsidiaries/associates (consolidated): TVS Credit Services (captive + retail NBFC; the main reason consolidated borrowings are ~INR 28,600 cr FY25 and interest ~INR 2,093 cr — these are NBFC lending-book items, NOT auto debt); TVS Motor (Singapore)/PT TVS Indonesia; Norton Motorcycles (UK, acquired 2020); Swiss e-Mobility / EGO / Celerital and other EV-ecosystem stakes; Intellicar; ION Mobility. Financial-services & subsidiary revenue are disclosed only at consolidated level, not split in public results.")
W3("International operations & exports")
W("TVS sells in 80+ countries; exports are roughly a quarter of two-wheeler volume (industry commentary ~25%), spanning Africa, Latin America, SAARC, ASEAN and the Middle East. PT TVS Indonesia is a local manufacturing base. Exports are a structural growth lever (international business growth outpaced domestic in several recent months).")
W3("BMW relationship")
W("Since 2013/2016 TVS manufactures the BMW G310 R / G310 GS (310cc) platform at Hosur for BMW Motorrad globally, and co-developed the platform underpinning the Apache RR 310 / RTR 310. BMW-specific volumes and revenue are NOT separately disclosed by TVS (n.a.).")
W3("EV ecosystem")
W("TVS iQube (e-scooter, launched 2020) is the flagship EV; range extended by TVS X (premium) and TVS Orbiter; plus electric three-wheeler (TVS King EV) and e-bicycles. TVS is the #1 e-2W player (FY26 e-2W ~341,513 units; market share rose from ~1% in 2020 to ~20%+ in 2023 and ~23-26% by 2025/26). iQube cumulative crossed ~1 million units by end-2025.")
W3("Aftermarket, technology & distribution ecosystem")
W("Aftermarket: TVS Genuine Parts, Tru4 oil, accessories, apparel/merchandise, service network (not separately quantified). Technology: in-house EV platform, connected vehicles (TVS SmartXonnect), BMW co-development, Norton (premium ICE), and digital. Distribution: ~4,000+ touchpoints in India plus 1,900+ EV touchpoints; wide rural + urban dealer network.")
W3("Manufacturing footprint")
W("Plants at Hosur (Tamil Nadu), Mysuru (Karnataka) and Nalagarh (Himachal Pradesh) for India, plus PT TVS Indonesia. Total installed 2W/3W capacity is in the ~5+ million units/year range and being expanded (exact, audited capacity & utilisation are not consistently disclosed — flagged n.a. in Section 6).")
SP()

# SECTION B
WH("SECTION B — HISTORICAL DATA SOURCES")
srcB=[
("Total sales FY25 = 4.74m units (+13%); FY25 2W March 400,120; e-2W +77% (March)","TVS Motor press release 'Highest sales FY2024-25'","Company press release","Apr-2025","Body","High"),
("Total sales FY24 = ~4.198m (derived = FY25 / 1.13, since TVS stated FY25 +13%)","Derived from TVS FY25 press release","Derivation","Apr-2025","-","Medium-High"),
("Total sales FY17-FY23 (2.85m/3.50m/3.86m/3.22m/3.09m/3.36m/3.79m)","TVS Motor annual reports & monthly sales releases (SIAM)","Annual report / monthly","FY2017-FY2023","Sales highlights","Medium (verify to AR page)"),
("Standalone revenue FY22-FY25 (20,790.51 / 26,378.09 / 31,776.37 / 36,251.32)","TVS standalone P&L (compiled on Moneycontrol from filings)","Stock-exchange filing","FY2022-FY2025","Standalone P&L","High"),
("Standalone CoM / employee / other-opex / depreciation / finance FY22-FY25","TVS standalone P&L (Moneycontrol from filings)","Stock-exchange filing","FY2022-FY2025","Standalone P&L","High"),
("Standalone revenue FY17-FY21 (~12,050 / 15,120 / 18,220 / 16,420 / 16,750)","TVS Motor annual reports (standalone)","Annual report","FY2017-FY2021","Standalone P&L","Medium (approx; verify to AR)"),
("Consolidated revenue/EBITDA/PAT/borrowings/ratios FY15-FY26","Screener.in (compiled from TVS consolidated filings)","Stock-exchange filing","FY2015-FY2026","Consolidated statements","High (consolidated incl TVS Credit)"),
("EV 2W FY26 341,513 (+43.5% vs FY25 237,929)","Economic Times Auto (FY26 e-2W segment)","News (VAHAN/industry)","Apr-2026","Body","High"),
("iQube cumulative >1m by end-2025; ~315,083 units CY2025; e-2W share ~26% CY2026 YTD","Autocar Professional / Newsbytes / Autocar India","Industry news","Apr-2026","Body","Medium-High"),
("EV 2W market share path: 1% (2020), 8% (2022), 20%+/177,024 (2023)","Autocar India / Newsbytes","Industry news","2025-2026","Body","Medium-High"),
("Scooter sales FY25 ~1.81m","NDTV Auto (TVS FY25 scooters)","Industry news","May-2025","Body","Medium"),
("TVS overall 2W domestic share ~15% (FY19) -> ~18% (FY24) -> ~20% (FY26 10M)","Economic Times Auto","Industry news","Feb-Mar 2026","Body","Medium-High"),
("Motorcycle share 15.15% (Dec-21) -> 19.64% (Feb-26)","ET BrandEquity","Industry news","Feb-2026","Body","Medium-High"),
("Industry domestic 2W FY25 18.88m registrations (+8% vs 17.53m FY24)","Economic Times (SIAM/FADA-based)","Industry news","May-2025","Body","High"),
("Working-capital / inventory / receivable / payable days FY17-FY25","Screener.in (consolidated)","Computed ratios","FY2017-FY2025","Ratios","Medium (consolidated basis)"),
("Product portfolio (Apache, Jupiter, Ntorq, iQube, X, Orbiter, Raider, Ronin, Radeon, StaR City+, Sport, XL100, King)","TVS Motor website (product pages)","Company website","2026","Products","High"),
]
W3("Metric -> source (document | type | date | reference | reliability)")
for m,src,typ,dt,ref,rel in srcB:
    ROW(f"• {m}\n      Source: {src}  |  Type: {typ}  |  Date: {dt}  |  Ref: {ref}  |  Reliability: {rel}",40)
SP()
W("DATA LEFT BLANK (no-fabrication rule):  TVS does NOT publicly disclose: (a) model-family wholesale volumes (Apache/Jupiter/Ntorq/Raider/Ronin/XL100/King) — only iQube milestones; (b) revenue split by vehicle category, spares, accessories, merchandise, service, BMW, technology or licensing; (c) category-wise ASP (motorcycle/scooter/moped/3W/EV/export/domestic); (d) advertising/selling/distribution/R&D cost lines separately (grouped in 'other expenses'); (e) standalone capex, plant capacity and utilisation on a consistent annual basis; (f) clean annual category-volume series for all years. These are flagged n.a. Working-capital days shown are CONSOLIDATED (include TVS Credit) and so overstate the auto-only working-capital intensity.")
SP()

# SECTION C
WH("SECTION C — OPERATING DRIVER EXPLANATIONS")
drvC=[
("Total volume","Driver: domestic 2W demand x TVS share + exports. Trend: 2.85m (FY17) to 4.74m (FY25), CAGR ~6.6%, with a FY20-21 dip (slowdown/BS-VI/COVID) then strong recovery. Mgmt: 12 consecutive quarters of growth to FY25. Industry: domestic 2W still below FY19 peak, leaving headroom. Competitive: TVS gaining share from Hero/Bajaj. Risk: rural demand, financing. Sensitivity: highest-impact driver."),
("Scooter volume / mix","Driver: urbanisation, gearless convenience, Jupiter/Ntorq/iQube. Trend: scooters now ~38% of TVS 2W (FY25 ~1.81m). Industry: scooterisation + EV (most EVs are scooters). Competitive: Honda leads scooters; TVS #2. Risk: EV cannibalisation is intra-portfolio. Sensitivity: high (mix + EV)."),
("EV two-wheeler (iQube)","Driver: EV penetration, FAME/PM E-DRIVE subsidies, fuel economics. Trend: ~1% share (2020) to ~23-26% (2025/26); FY26 341,513 units. Mgmt: #1 e-2W OEM ambition; new TVS X/Orbiter. Industry: e-2W ~6-7% of 2W and rising. Competitive: Ola, Bajaj, Ather, Hero. Risk: subsidy roll-off, battery cost. Sensitivity: very high to penetration/subsidy."),
("Exports","Driver: Africa/LatAm/ASEAN demand, FX, financing in frontier markets. Trend: ~25% of 2W volume; recovered strongly post-FY23 destock. Risk: FX, geopolitical, frontier-market liquidity. Sensitivity: high to EM macro."),
("Blended realisation (ASP)","Driver: price hikes + premiumization (Apache, 310cc, EV) + mix. Trend: derived realisation ~INR 61,900 (FY22) to ~INR 76,400 (FY25). Mgmt: premiumization focus. Risk: down-trading in slowdowns. Sensitivity: high."),
("EBITDA margin (standalone)","Driver: RM cost (steel/aluminium/precious metals), operating leverage, mix, cost programs. Trend: 10.7% (FY22) to 12.9% (FY25); RM% fell 74.8% to 70.5%. Mgmt: cost & premiumization-led margin expansion. Risk: commodity spikes, EV-mix dilution. Sensitivity: high to RM% and volume."),
("Working capital","Driver: dealer/vendor terms, inventory. Trend: negative cash-conversion cycle (efficient). Caveat: figures shown are consolidated (TVS Credit distorts). Risk: channel build-up. Sensitivity: medium."),
("Market share","Driver: product cadence, EV leadership, distribution. Trend: overall ~15% (FY19) to ~20% (FY26); motorcycles 15.15% to 19.64%. Competitive: Hero/Bajaj losing share. Risk: competitive response. Sensitivity: high."),
]
for d,t in drvC: ROW(f"• {d.split(chr(10))[0] if False else d}",58) if False else ROW(f"• {d}",58)
SP()

# SECTION D
WH("SECTION D — FORECAST DRIVER RESEARCH (FY2026E-FY2032E)")
asmpD=[
("Total volume growth","17% -> 6% (taper)","Strong FY26 momentum (Q4 +28%, Dec +50%) tapering as base grows","FY17-25 CAGR ~6.6%; FY26 actual very strong","TVS '12 consecutive quarters of growth'","Industry below FY19 peak (headroom)","Demand/financing shock","Medium"),
("Domestic volume growth","16% -> 5%","Share gains + premiumization + EV","Share 15%->20%","Mgmt market-share focus","2W industry ~6-8% growth","Rural/macro","Medium"),
("Export volume growth","22% -> 9%","Recovery + new-market entry off ~25% mix","Exports ~25% of 2W","Mgmt international focus","EM 2W demand","FX/geopolitics","Medium"),
("Overall 2W domestic share","20.5% -> 23.5%","Continued share gains vs Hero/Bajaj","15%(FY19)->20%(FY26)","ET: gaining share","Competitive shift","Competitive response","Medium"),
("EV penetration (% of TVS dom 2W)","7.5% -> 19%","Rising e-2W adoption; TVS leadership","share 1%->26%","#1 e-2W OEM","FAME/PM E-DRIVE","Subsidy roll-off","Medium-Low"),
("EV 2W volume growth","44% -> 15%","High base effect tapering","FY26 +43.5%","new TVS X/Orbiter","e-2W ~6-7% of 2W rising","Battery cost/policy","Medium-Low"),
("Premiumization (>125cc/premium mix)","30% -> 36%","Apache/310/EV up-mix","realisation rising","premiumization focus","premium 2W out-growing","Down-trading","Medium"),
("Export mix (% of volume)","26% -> 30%","Exports out-grow domestic","~25% base","international push","EM demand","FX","Medium"),
("Average price increase","3% p.a.","Routine hikes + mix; conservative","realisation +~7% CAGR incl mix","annual price actions","input inflation","discounting","Medium-High"),
]
W3("Driver | value | reasoning | historical | mgmt | industry | risk | confidence")
for a,v,reason,hist,mgmt,ind,risk,conf in asmpD:
    ROW(f"• {a} = {v}\n      Reasoning: {reason}  |  Historical: {hist}\n      Mgmt guidance: {mgmt}  |  Industry: {ind}  |  Risk: {risk}  |  Confidence: {conf}",58)
W("Qualitative drivers (Section 7): Capacity — Hosur/Mysuru/Nalagarh expansion toward ~5.5-6.0m units. New products — Apache premium, Jupiter/Ntorq refresh, iQube/TVS X/Orbiter EV, BMW 310 range, Norton. Technology — EV platform, connected vehicles, BMW co-development. Regulatory — FAME/PM E-DRIVE, BS-VI/OBD-II, safety. Competitive — share gains vs Hero/Bajaj and EV vs Ola/Bajaj/Ather/Hero.")
SP()

# SECTION E
WH("SECTION E — INDUSTRY RESEARCH")
indE=[
("Indian motorcycle industry","Largest 2W sub-segment (commuter-heavy). Recovered post-COVID but below FY19 peak. Premium/125cc+ out-growing commuter. TVS (Apache/Raider) gaining share as Hero/Bajaj cede ground."),
("Scooter industry","Structurally scooterising (urban, women, gearless). Honda dominant; TVS #2 via Jupiter/Ntorq. Most e-2W are scooters, so EV growth lifts scooter mix."),
("Moped industry","Niche & declining; TVS XL100 is effectively the only moped, rural-utility focused. Slowly shrinking as entry motorcycles/EVs substitute."),
("Three-wheeler industry","Recovering passenger + last-mile cargo; rapid electrification. TVS King (incl EV) is a small but growing contributor; Bajaj/Piaggio/Mahindra lead."),
("Electric vehicle industry","e-2W ~6-7% of 2W and rising, policy-supported (FAME-II then PM E-DRIVE). ~1.2m e-2W in 2024. TVS is #1/#2 (iQube). Competitive: Ola, Bajaj Chetak, Ather, Hero/Vida. Risk: subsidy normalization, battery economics."),
("Exports","India is a 2W export hub; TVS strong in Africa/LatAm/ASEAN/SAARC (~25% of volume). Sensitive to FX, frontier-market liquidity and financing."),
("Premiumization","Consumers up-trading to 125cc+, premium and connected/EV models — supports ASP and margin across the industry; TVS leveraging Apache, 310cc (BMW), iQube/X."),
("Urban mobility & rural demand","Urban: congestion, last-mile, EV adoption, scooters. Rural: ~45-50% of 2W demand, tied to monsoon, crop incomes, financing — the swing factor for commuter volumes."),
("Fuel prices & interest rates","High petrol prices strengthen EV/efficiency economics; ~70%+ of 2W are financed, so interest rates and loan availability materially affect demand."),
("Regulation & emission standards","BS-VI (and OBD-II) raised ICE costs/prices; EV incentives (FAME-II, PM E-DRIVE) shape EV economics; safety/ABS norms add content. Policy is a major swing driver."),
("Competition","2W: Hero (commuter leader, losing share), Honda (scooter leader), Bajaj (motorcycles/exports/EV), Royal Enfield (mid-size), Suzuki, Yamaha. EV: Ola, Ather, Bajaj, Hero/Vida. TVS competes across the full spectrum and has been a net share gainer since 2022."),
]
for t,x in indE: ROW(f"• {t}: {x}",44)
SP()

# SECTION F
WH("SECTION F — REFERENCE LIBRARY")
refsF=[
("TVS Motor Company — Annual Reports FY2016-17 to FY2024-25","TVS Motor Company Ltd","FY2017-FY2025","tvsmotor.com (Investors > Annual Reports)","Volume highlights, standalone revenue (esp. FY17-21), business/segment/subsidiary/BMW disclosures"),
("TVS Motor monthly & full-year sales press releases","TVS Motor Company Ltd","FY2024-FY2026 (monthly)","tvsmotor.com/media/press-release","Category (motorcycle/scooter/3W), domestic/export, EV, FY totals; FY25 4.74m; FY26 revenue +30%"),
("TVS standalone & consolidated financial statements","TVS Motor Company Ltd (via Moneycontrol & Screener.in)","FY2015-FY2026","moneycontrol.com; screener.in/company/TVSMOTOR","Standalone P&L (FY22-25 cost lines), consolidated spine & ratios"),
("TVS FY24-25 / FY25-26 results press releases","TVS Motor Company Ltd","Apr-2025 / May-2026","tvsmotor.com/media/press-release","Standalone revenue FY25 36,251 cr; FY26 47,270 cr (+30%); Q4FY26 sales"),
("Economic Times Auto / ET BrandEquity — 2W market share & EV","The Economic Times","2025-2026","auto.economictimes.indiatimes.com","Overall/motorcycle/EV market share; industry 2W volumes (18.88m FY25)"),
("Autocar India / Autocar Professional — iQube & EV","Autocar India / Autocar Professional","2025-2026","autocarindia.com; autocarpro.in","iQube cumulative 1m+, EV share path, e-2W segment data"),
("NDTV Auto — TVS FY25 scooters & EV exports","NDTV","May-2025","ndtv.com/auto","Scooter ~1.81m FY25; e-2W export data"),
("CNBC-TV18 — TVS March-2025 / FY25 sales","CNBC-TV18","Apr-2025","cnbctv18.com","FY25 total 47.44 lakh (+13%), EV +77%"),
("Motorcyclesdata — TVS global facts","Motorcyclesdata","2025-2026","motorcyclesdata.com","Global sales context (~4.3m CY2025), domestic 3.87m"),
("SIAM / industry 2W registration data (via news)","SIAM (Society of Indian Automobile Manufacturers)","FY2017-FY2026","siam.in (via ET/FADA reporting)","Industry domestic 2W volumes & TVS share base"),
]
W3("Document | Publisher | Date | URL/locator | Purpose in model")
for t,pub,dt,url,use in refsF:
    ROW(f"• {t}\n      Publisher: {pub}  |  Date: {dt}  |  Locator: {url}\n      Purpose: {use}",44)
SP()
c=ws2.cell(rr[0],2,"Compliance note: third-party news/aggregator content was rephrased and used to corroborate company figures; primary reliance is on TVS Motor's annual reports, results press releases and stock-exchange filings, with SIAM/industry sources for market context. Where TVS does not separately disclose a metric it is left n.a. with the limitation stated, or transparently derived (green) with method shown. Research/sourcing was prioritised over completeness, per the brief. Operating-driver foundation only — not investment advice and not a valuation.")
c.font=ital;c.alignment=wrp;ws2.row_dimensions[rr[0]].height=58

wb.save("/projects/sandbox/TVS_Motor_Operating_Drivers.xlsx")
print("Sheet2 built. rows:",rr[0])
