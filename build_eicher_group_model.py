# -*- coding: utf-8 -*-
"""Eicher Motors FULL-GROUP operating model: Royal Enfield + VECV + Consolidated.
   FY2017A-FY2026A actual, FY2027E-FY2032E forecast. Two sheets."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "NUMBERS"

COLS=['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R']
YEARS=['FY17A','FY18A','FY19A','FY20A','FY21A','FY22A','FY23A','FY24A',
       'FY25A','FY26A','FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
N=16; ACT=list(range(0,10)); FC=list(range(10,16))
def Cl(i): return COLS[i]
def pv(i): return COLS[i-1]
NA="n.a."

# -------- ACTUAL DATA (FY17..FY26) --------
re_tot=[666484,820121,822724,697582,611990,602268,834895,912732,1009900,1227977]
re_exp=[None,None,None,None,None,81032,100055,77937,107143,131000]
rev=[7033,8965,9797,9154,8720,10298,14442,16536,18870,23408]
ebitda=[2174,2809,2904,2183,1783,2178,3446,4329,4723,5785]
dep=[154,223,300,382,451,452,526,598,729,840]
othinc=[416,536,701,572,482,496,908,1521,1994,2229]
intr=[4,5,7,19,16,19,28,51,54,72]
taxr=[.30,.30,.33,.22,.25,.24,.23,.23,.20,.22]
pat=[1667,1960,2203,1827,1347,1677,2914,4001,4734,5515]
eps=[61.27,71.89,80.75,66.91,49.28,61.32,106.55,146.13,172.69,201.06]
cfo=[1708,2482,1575,1694,1691,1527,2823,3724,3980,4805]
capex=[547,746,789,544,515,639,674,815,1029,1267]
borrow=[112,151,187,249,219,108,288,419,458,514]
invest=[4987,5581,4923,5749,3902,7721,12321,13527,14791,17496]
reserves=[5318,7003,8891,9954,11411,12581,14963,18018,21269,25073]
nw=[x+27 for x in reserves]
totast=[7009,9522,11387,12450,14559,16140,19198,23115,27174,32164]
roce_a=[.53,.49,.41,.25,.17,.18,.27,.31,.30,.31]
invd=[33,31,46,42,62,69,57,57,55,55]
debd=[3,3,3,3,7,11,9,8,11,6]
payd=[75,92,89,74,108,110,80,85,90,76]
wcd=[-55,-64,-42,-44,-30,-15,-14,5,31,67]
re_350=[None,None,None,None,None,None,None,.842,.86,.90]
v_vol=[None,None,None,48721,41268,None,None,None,90151,103404]
v_rev=[None,None,None,None,None,None,None,21865,23548,27077]
v_ebitda=[None,None,None,None,None,None,None,None,2030,2563]
v_pat=[None,None,None,None,None,None,None,None,1263,1471]
STAKE=0.544; SHARES=27.43; PAYOUT=0.42

# -------- FORECAST ASSUMPTIONS (FY27..FY32 ; index 0..5) --------
a_domg=[.08,.07,.07,.06,.06,.05]
a_expg=[.15,.14,.13,.12,.11,.10]
a_indg=[.07,.07,.06,.06,.06,.05]
a_mkt=[.85,.85,.85,.84,.84,.84]
a_prem=[.105,.11,.115,.12,.125,.13]      # >350cc mix target
a_asp=[.035]*6
a_rm=[.04,.035,.035,.03,.03,.03]
a_oplev=[.250,.253,.255,.258,.260,.262]  # RE EBITDA margin (operating leverage)
a_capint=[.060,.058,.055,.053,.050,.050]
a_taxr=[.25]*6
a_wc=[30,28,25,25,22,20]                 # WC days applied to incremental revenue
a_oig=[.09]*6
a_vvol=[.07,.07,.06,.06,.05,.05]
a_vrev=[.10,.09,.09,.08,.08,.07]
a_vebm=[.098,.102,.105,.108,.110,.112]
a_vpatm=[.056,.058,.060,.062,.063,.064]

# -------- STYLES --------
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";ACTF="DDEBF7";FCF="FCE4D6";YEL="FFF2CC";GRN="E2EFDA"
f_title=Font(name="Calibri",size=13,bold=True,color="FFFFFF")
f_sub=Font(name="Calibri",size=8,italic=True,color="FFFFFF")
f_sec=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
f_ss=Font(name="Calibri",size=9,bold=True,italic=True,color="1F3864")
f_lbl=Font(name="Calibri",size=9,color="000000")
f_lblb=Font(name="Calibri",size=9,bold=True,color="000000")
f_yr=Font(name="Calibri",size=9,bold=True,color="1F3864")
f_hdr=Font(name="Calibri",size=9,bold=True,color="FFFFFF")
f_note=Font(name="Calibri",size=8,italic=True,color="808080")
F_t=PatternFill("solid",fgColor=NAVY);F_s=PatternFill("solid",fgColor=BLUE);F_ss=PatternFill("solid",fgColor=LTB)
F_a=PatternFill("solid",fgColor=ACTF);F_f=PatternFill("solid",fgColor=FCF);F_y=PatternFill("solid",fgColor=YEL);F_g=PatternFill("solid",fgColor=GRN)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center");rgt=Alignment(horizontal="right",vertical="center");lft=Alignment(horizontal="left",vertical="center")
FI="#,##0";FP="0.0%";F2="0.00";FX='0.00"x"';FE="#,##0.0"

# -------- ROW LAYOUT --------
LAY=[('title','T'),('s1','NT'),('s2','NT'),('b0','B'),('yr','YR'),
 ('secRE','SEC'),
 ('reV','SS'),('re_dom','R'),('re_exp','R'),('re_tot','R'),('re_volg','R'),
 ('re_dasp','R'),('re_easp','R'),('re_basp','R'),('re_pinc','R'),
 ('reMix','SS'),('re_350','R'),('re_g350','R'),('re_450','R'),('re_650','R'),('re_oth','R'),
 ('reRev','SS'),('re_rev','R'),('re_acc','R'),('re_app','R'),('re_aft','R'),('re_othr','R'),('re_trev','R'),
 ('reP','SS'),('re_ebitda','R'),('re_ebm','R'),('re_dep','R'),('re_ebit','R'),('re_ebitm','R'),
 ('re_capex','R'),('re_wc','R'),('re_roce','R'),('re_at','R'),
 ('bRE','B'),
 ('secV','SEC'),
 ('vV','SS'),('v_tot','R'),('v_ld','R'),('v_md','R'),('v_hd','R'),('v_bus','R'),('v_volvo','R'),
 ('vR','SS'),('v_pt','R'),('v_ec','R'),('v_exp','R'),('v_aft','R'),('v_svc','R'),('v_trev','R'),('v_real','R'),('v_revg','R'),
 ('vP','SS'),('v_ebitda','R'),('v_ebm','R'),('v_ebit','R'),('v_ebitm','R'),('v_capex','R'),('v_wc','R'),('v_roce','R'),('v_at','R'),
 ('v_pat','R'),('v_share','R'),
 ('bV','B'),
 ('secC','SEC'),
 ('c_rev','R'),('c_gp','R'),('c_gm','R'),('c_ebitda','R'),('c_ebm','R'),('c_ebit','R'),('c_ebitm','R'),
 ('c_oi','R'),('c_int','R'),('c_pbt','R'),('c_tax','R'),('c_pat','R'),('c_patm','R'),('c_eps','R'),('c_nw','R'),
 ('c_cash','R'),('c_debt','R'),('c_net','R'),('c_ocf','R'),('c_capex','R'),('c_fcf','R'),
 ('c_roe','R'),('c_roce','R'),('c_wcd','R'),('c_invd','R'),('c_debd','R'),('c_payd','R'),
 ('bC','B'),
 ('secA','SEC'),('aRE','SS'),
 ('a_domg','A'),('a_expg','A'),('a_indg','A'),('a_mkt','A'),('a_prem','A'),('a_asp','A'),
 ('a_rm','A'),('a_emp','A'),('a_mktg','A'),('a_oopex','A'),('a_oplev','A'),('a_capint','A'),('a_taxr','A'),('a_wc','A'),
 ('aV','SS'),('a_vvol','A'),('a_vrev','A'),('a_vebm','A'),('a_vpatm','A'),
 ('note1','NT'),('foot','NT')]
R={};r=1
for k,t in LAY: R[k]=r; r+=1

def merge(row): ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=18)
def title(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_title;c.fill=F_t;c.alignment=lft;ws.row_dimensions[R[k]].height=22
def subt(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_sub;c.fill=F_t;c.alignment=lft
def section(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_sec;c.fill=F_s;c.alignment=lft;ws.row_dimensions[R[k]].height=16
def ssec(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_ss;c.fill=F_ss;c.alignment=lft
def lbl(k,t,u="",b=False):
    c=ws.cell(R[k],1,t);c.font=f_lblb if b else f_lbl;c.alignment=lft
    x=ws.cell(R[k],2,u);x.font=f_note;x.alignment=ctr
def put(k,i,val,fmt=FI,assum=False,grn=False,bold=False):
    c=ws.cell(R[k],3+i,val);c.number_format=fmt;c.alignment=rgt;c.border=bd
    if bold: c.font=f_lblb
    if assum: c.fill=F_y
    elif grn: c.fill=F_g
    elif i in FC: c.fill=F_f
    return c
def na(k,i):
    c=ws.cell(R[k],3+i,NA);c.font=f_note;c.alignment=ctr;c.border=bd
    if i in FC: c.fill=F_f
def note(k,t): merge(R[k]);c=ws.cell(R[k],1,t);c.font=f_note;c.alignment=lft

# -------- HEADER --------
title('title',"EICHER MOTORS LIMITED — FULL-GROUP OPERATING MODEL (Royal Enfield + VE Commercial Vehicles + Consolidated)")
subt('s1',"INR Crore unless stated; volumes in units; ASP/realisation in INR lakh/unit. FY ends 31 March. Every input sourced/derived — see 'REASONING_AND_SOURCES'.")
subt('s2',"KEY: VECV is a jointly-controlled JV (EML 54.4%), EQUITY-ACCOUNTED — so EML consolidated revenue/EBITDA = Royal Enfield; VECV enters only as ~54.4% profit share. Blue=actual | orange=forecast | yellow=assumption input | green=derived | n.a.=not separately disclosed.")
c=ws.cell(R['yr'],1,"Metric");c.font=f_hdr;c.fill=F_s;c.alignment=lft
c=ws.cell(R['yr'],2,"Unit");c.font=f_hdr;c.fill=F_s;c.alignment=ctr
for i,y in enumerate(YEARS):
    cc=ws.cell(R['yr'],3+i,y);cc.font=f_yr;cc.alignment=ctr;cc.border=bd;cc.fill=F_a if i in ACT else F_f

# ============ SECTION 1: ROYAL ENFIELD ============
section('secRE',"SECTION 1 — ROYAL ENFIELD OPERATING DRIVERS  (EML reported; RE is the sole line-consolidated operating business)")
ssec('reV',"Volumes & realisation")
lbl('re_dom',"Domestic motorcycle volumes","units"); lbl('re_exp',"Export motorcycle volumes","units")
lbl('re_tot',"Total motorcycle volumes","units",b=True); lbl('re_volg',"Total volume growth","%")
lbl('re_dasp',"Domestic ASP","INR L"); lbl('re_easp',"Export ASP","INR L")
lbl('re_basp',"Blended ASP / net realisation","INR L"); lbl('re_pinc',"Price increase (ASP growth proxy)","%")
ssec('reMix',"Model / engine-capacity mix")
lbl('re_350',"350cc mix (Classic/Bullet/Hunter/Meteor)","%"); lbl('re_g350',">350cc mix (450cc+650cc)","%")
lbl('re_450',"450cc mix (Himalayan/Guerrilla)","%"); lbl('re_650',"650cc mix (Twins/Shotgun/Classic650)","%"); lbl('re_oth',"Other detail","%")
ssec('reRev',"Revenue build (INR Cr)")
lbl('re_rev',"Net motorcycle + parts revenue (reported)","INR Cr",b=True)
lbl('re_acc',"Accessories revenue","INR Cr"); lbl('re_app',"Apparel revenue","INR Cr")
lbl('re_aft',"Aftermarket / spares revenue","INR Cr"); lbl('re_othr',"Other revenue","INR Cr")
lbl('re_trev',"Total segment revenue","INR Cr",b=True)
ssec('reP',"Profitability, capital & returns")
lbl('re_ebitda',"EBITDA","INR Cr"); lbl('re_ebm',"EBITDA margin","%")
lbl('re_dep',"Depreciation & amortisation","INR Cr"); lbl('re_ebit',"EBIT","INR Cr"); lbl('re_ebitm',"EBIT margin","%")
lbl('re_capex',"Capex","INR Cr"); lbl('re_wc',"Net working capital","INR Cr")
lbl('re_roce',"ROCE","%"); lbl('re_at',"Asset turnover (rev/total assets)","x")

for i in range(N):
    cL=Cl(i)
    if i in ACT:
        put('re_tot',i,re_tot[i],bold=True)
        if re_exp[i] is not None:
            put('re_exp',i,re_exp[i]); put('re_dom',i,f"={cL}{R['re_tot']}-{cL}{R['re_exp']}")
        else: na('re_dom',i); na('re_exp',i)
    else:
        put('re_dom',i,f"={pv(i)}{R['re_dom']}*(1+{cL}{R['a_domg']})")
        put('re_exp',i,f"={pv(i)}{R['re_exp']}*(1+{cL}{R['a_expg']})")
        put('re_tot',i,f"={cL}{R['re_dom']}+{cL}{R['re_exp']}",bold=True)
    if i>0: put('re_volg',i,f"={cL}{R['re_tot']}/{pv(i)}{R['re_tot']}-1",FP)
    na('re_dasp',i); na('re_easp',i)
    if i in ACT: put('re_basp',i,f"={cL}{R['re_rev']}*100/{cL}{R['re_tot']}",F2)
    else: put('re_basp',i,f"={pv(i)}{R['re_basp']}*(1+{cL}{R['a_asp']})",F2)
    if i>0: put('re_pinc',i,f"={cL}{R['re_basp']}/{pv(i)}{R['re_basp']}-1",FP)
    if i in ACT and re_350[i] is not None:
        put('re_350',i,re_350[i],FP,grn=True); put('re_g350',i,f"=1-{cL}{R['re_350']}",FP,grn=True)
    elif i in FC:
        put('re_g350',i,f"={cL}{R['a_prem']}",FP); put('re_350',i,f"=1-{cL}{R['re_g350']}",FP)
    else: na('re_350',i); na('re_g350',i)
    na('re_450',i); na('re_650',i); na('re_oth',i)
    if i in ACT: put('re_rev',i,rev[i],bold=True)
    else: put('re_rev',i,f"={cL}{R['re_tot']}*{cL}{R['re_basp']}/100",bold=True)
    na('re_acc',i); na('re_app',i); na('re_aft',i); na('re_othr',i)
    put('re_trev',i,f"={cL}{R['re_rev']}",bold=True)
    if i in ACT: put('re_ebitda',i,ebitda[i])
    else: put('re_ebitda',i,f"={cL}{R['re_rev']}*{cL}{R['re_ebm']}")
    if i in ACT: put('re_ebm',i,f"={cL}{R['re_ebitda']}/{cL}{R['re_rev']}",FP)
    else: put('re_ebm',i,f"={cL}{R['a_oplev']}",FP)
    if i in ACT: put('re_dep',i,dep[i])
    else: put('re_dep',i,f"={pv(i)}{R['re_dep']}*1.10")
    put('re_ebit',i,f"={cL}{R['re_ebitda']}-{cL}{R['re_dep']}")
    put('re_ebitm',i,f"={cL}{R['re_ebit']}/{cL}{R['re_rev']}",FP)
    if i in ACT: put('re_capex',i,capex[i])
    else: put('re_capex',i,f"={cL}{R['re_rev']}*{cL}{R['a_capint']}")
    if i in ACT: put('re_wc',i,f"={cL}{R['re_rev']}*{cL}{R['c_wcd']}/365")
    else: put('re_wc',i,f"={pv(i)}{R['re_wc']}+({cL}{R['re_rev']}-{pv(i)}{R['re_rev']})*{cL}{R['a_wc']}/365")
    if i in ACT: put('re_roce',i,roce_a[i],FP)
    else: put('re_roce',i,f"={pv(i)}{R['re_roce']}",FP)
    if i in ACT: put('re_at',i,f"={cL}{R['re_rev']}/{totast[i]}",FX)
    else: put('re_at',i,f"={pv(i)}{R['re_at']}",FX)

# ============ SECTION 2: VECV ============
section('secV',"SECTION 2 — VE COMMERCIAL VEHICLES (VECV) OPERATING DRIVERS  (unlisted JV; equity-accounted in EML; figures at 100% VECV level)")
ssec('vV',"Volumes")
lbl('v_tot',"Total CV volumes (Eicher + Volvo, trucks + buses)","units",b=True)
lbl('v_ld',"Light-duty truck volumes","units"); lbl('v_md',"Medium-duty truck volumes","units")
lbl('v_hd',"Heavy-duty truck volumes","units"); lbl('v_bus',"Bus volumes","units"); lbl('v_volvo',"Volvo truck volumes","units")
ssec('vR',"Revenue build (INR Cr)")
lbl('v_pt',"Powertrain revenue","INR Cr"); lbl('v_ec',"Engineering components revenue","INR Cr")
lbl('v_exp',"Export revenue","INR Cr"); lbl('v_aft',"Aftermarket revenue","INR Cr"); lbl('v_svc',"Service revenue","INR Cr")
lbl('v_trev',"Total segment revenue","INR Cr",b=True)
lbl('v_real',"Average realisation per vehicle","INR L"); lbl('v_revg',"Revenue growth","%")
ssec('vP',"Profitability, capital & returns")
lbl('v_ebitda',"EBITDA","INR Cr"); lbl('v_ebm',"EBITDA margin","%"); lbl('v_ebit',"EBIT","INR Cr"); lbl('v_ebitm',"EBIT margin","%")
lbl('v_capex',"Capex","INR Cr"); lbl('v_wc',"Net working capital","INR Cr"); lbl('v_roce',"ROCE","%"); lbl('v_at',"Asset turnover","x")
lbl('v_pat',"PAT (100% VECV)","INR Cr",b=True); lbl('v_share',"EML share of VECV PAT (54.4%, equity method)","INR Cr",b=True)

for i in range(N):
    cL=Cl(i)
    # volumes
    if i in ACT:
        if v_vol[i] is not None: put('v_tot',i,v_vol[i],grn=(i==8),bold=True)
        else: na('v_tot',i)
    else:
        put('v_tot',i,f"={pv(i)}{R['v_tot']}*(1+{cL}{R['a_vvol']})",bold=True)
    for kk in ['v_ld','v_md','v_hd','v_bus','v_volvo']: na(kk,i)
    for kk in ['v_pt','v_ec','v_exp','v_aft','v_svc']: na(kk,i)
    # revenue
    if i in ACT:
        if v_rev[i] is not None: put('v_trev',i,v_rev[i],grn=(i==7),bold=True)
        else: na('v_trev',i)
    else: put('v_trev',i,f"={pv(i)}{R['v_trev']}*(1+{cL}{R['a_vrev']})",bold=True)
    # realisation (only if both rev & vol present)
    def has(arr,j): return (j in FC) or (arr[j] is not None)
    if has(v_rev,i) and has(v_vol,i):
        put('v_real',i,f"={cL}{R['v_trev']}*100/{cL}{R['v_tot']}",F2)
    else: na('v_real',i)
    # rev growth
    if i>0 and has(v_rev,i) and has(v_rev,i-1): put('v_revg',i,f"={cL}{R['v_trev']}/{pv(i)}{R['v_trev']}-1",FP)
    elif i not in FC: na('v_revg',i)
    else: put('v_revg',i,f"={cL}{R['v_trev']}/{pv(i)}{R['v_trev']}-1",FP)
    # ebitda
    if i in ACT:
        if v_ebitda[i] is not None: put('v_ebitda',i,v_ebitda[i])
        else: na('v_ebitda',i)
    else: put('v_ebitda',i,f"={cL}{R['v_trev']}*{cL}{R['a_vebm']}")
    if has(v_ebitda,i) and has(v_rev,i): put('v_ebm',i,f"={cL}{R['v_ebitda']}/{cL}{R['v_trev']}",FP)
    else: na('v_ebm',i)
    na('v_ebit',i); na('v_ebitm',i); na('v_capex',i); na('v_wc',i); na('v_roce',i); na('v_at',i)
    # pat
    if i in ACT:
        if v_pat[i] is not None: put('v_pat',i,v_pat[i],grn=(i==8),bold=True)
        else: na('v_pat',i)
    else: put('v_pat',i,f"={cL}{R['v_trev']}*{cL}{R['a_vpatm']}",bold=True)
    if has(v_pat,i): put('v_share',i,f"={cL}{R['v_pat']}*{STAKE}",bold=True)
    else: na('v_share',i)

# ============ SECTION 3: CONSOLIDATED ============
section('secC',"SECTION 3 — CONSOLIDATED EICHER MOTORS  (revenue/EBITDA = Royal Enfield; PAT includes 54.4% equity share of VECV via other income / JV-share line)")
lbl('c_rev',"Revenue from operations","INR Cr",b=True); lbl('c_gp',"Gross profit","INR Cr"); lbl('c_gm',"Gross margin","%")
lbl('c_ebitda',"EBITDA","INR Cr"); lbl('c_ebm',"EBITDA margin","%"); lbl('c_ebit',"EBIT","INR Cr"); lbl('c_ebitm',"EBIT margin","%")
lbl('c_oi',"Other income (treasury + VECV JV profit share)","INR Cr"); lbl('c_int',"Finance cost","INR Cr")
lbl('c_pbt',"Profit before tax","INR Cr"); lbl('c_tax',"Effective tax rate","%"); lbl('c_pat',"PAT (reported / forecast)","INR Cr",b=True)
lbl('c_patm',"PAT margin","%"); lbl('c_eps',"EPS","INR"); lbl('c_nw',"Net worth (equity)","INR Cr")
lbl('c_cash',"Cash, bank & treasury investments","INR Cr"); lbl('c_debt',"Gross debt (borrowings)","INR Cr"); lbl('c_net',"Net cash / (debt)","INR Cr",b=True)
lbl('c_ocf',"Operating cash flow (CFO)","INR Cr"); lbl('c_capex',"Capex","INR Cr"); lbl('c_fcf',"Free cash flow","INR Cr",b=True)
lbl('c_roe',"ROE","%"); lbl('c_roce',"ROCE","%"); lbl('c_wcd',"Working capital days","days")
lbl('c_invd',"Inventory days","days"); lbl('c_debd',"Receivable days","days"); lbl('c_payd',"Payable days","days")

for i in range(N):
    cL=Cl(i)
    put('c_rev',i,f"={cL}{R['re_rev']}",bold=True)
    na('c_gp',i); na('c_gm',i)
    put('c_ebitda',i,f"={cL}{R['re_ebitda']}"); put('c_ebm',i,f"={cL}{R['c_ebitda']}/{cL}{R['c_rev']}",FP)
    put('c_ebit',i,f"={cL}{R['re_ebit']}"); put('c_ebitm',i,f"={cL}{R['c_ebit']}/{cL}{R['c_rev']}",FP)
    if i in ACT: put('c_oi',i,othinc[i])
    else: put('c_oi',i,f"={pv(i)}{R['c_oi']}*1.09")
    if i in ACT: put('c_int',i,intr[i])
    else: put('c_int',i,f"={pv(i)}{R['c_int']}*1.08")
    put('c_pbt',i,f"={cL}{R['c_ebit']}+{cL}{R['c_oi']}-{cL}{R['c_int']}")
    if i in ACT: put('c_tax',i,taxr[i],FP)
    else: put('c_tax',i,f"={cL}{R['a_taxr']}",FP)
    if i in ACT: put('c_pat',i,pat[i],bold=True)
    else: put('c_pat',i,f"={cL}{R['c_pbt']}*(1-{cL}{R['c_tax']})",bold=True)
    put('c_patm',i,f"={cL}{R['c_pat']}/{cL}{R['c_rev']}",FP)
    if i in ACT: put('c_eps',i,eps[i],FE)
    else: put('c_eps',i,f"={cL}{R['c_pat']}/{SHARES}",FE)
    if i in ACT: put('c_nw',i,nw[i])
    else: put('c_nw',i,f"={pv(i)}{R['c_nw']}+{cL}{R['c_pat']}*(1-{PAYOUT})")
    if i in ACT: put('c_debt',i,borrow[i])
    else: put('c_debt',i,f"={pv(i)}{R['c_debt']}")
    if i in ACT: put('c_cash',i,invest[i])
    else: put('c_cash',i,f"={pv(i)}{R['c_cash']}+{cL}{R['c_fcf']}-{cL}{R['c_pat']}*{PAYOUT}")
    put('c_net',i,f"={cL}{R['c_cash']}-{cL}{R['c_debt']}",bold=True)
    if i in ACT: put('c_ocf',i,cfo[i])
    else: put('c_ocf',i,f"={cL}{R['c_pat']}+{cL}{R['re_dep']}-({cL}{R['re_wc']}-{pv(i)}{R['re_wc']})")
    put('c_capex',i,f"={cL}{R['re_capex']}")
    put('c_fcf',i,f"={cL}{R['c_ocf']}-{cL}{R['c_capex']}",bold=True)
    if i==0: put('c_roe',i,f"={cL}{R['c_pat']}/{cL}{R['c_nw']}",FP)
    else: put('c_roe',i,f"={cL}{R['c_pat']}/AVERAGE({cL}{R['c_nw']},{pv(i)}{R['c_nw']})",FP)
    if i in ACT: put('c_roce',i,roce_a[i],FP)
    else: put('c_roce',i,f"={pv(i)}{R['c_roce']}",FP)
    if i in ACT:
        put('c_wcd',i,wcd[i]);put('c_invd',i,invd[i]);put('c_debd',i,debd[i]);put('c_payd',i,payd[i])
    else:
        put('c_wcd',i,f"={cL}{R['a_wc']}");put('c_invd',i,f"={pv(i)}{R['c_invd']}")
        put('c_debd',i,f"={pv(i)}{R['c_debd']}");put('c_payd',i,f"={pv(i)}{R['c_payd']}")

# ============ SECTION 4: ASSUMPTIONS ============
section('secA',"SECTION 4 — KEY FORECAST ASSUMPTIONS  (FY27E–FY32E; yellow input cells; rationale & confidence on 'REASONING_AND_SOURCES')")
ssec('aRE',"Royal Enfield")
arows=[('a_domg',"Domestic volume growth","%",a_domg,FP),('a_expg',"Export volume growth","%",a_expg,FP),
 ('a_indg',"Industry (mid-size 2W) growth","%",a_indg,FP),('a_mkt',"RE market share (>250cc segment)","%",a_mkt,FP),
 ('a_prem',"Premiumization (>350cc mix target)","%",a_prem,FP),('a_asp',"Blended ASP growth (price + mix)","%",a_asp,FP),
 ('a_rm',"Raw-material inflation","%",a_rm,FP),
 ('a_oplev',"Operating leverage -> EBITDA margin","%",a_oplev,FP),('a_capint',"Capex intensity (% of sales)","%",a_capint,FP),
 ('a_taxr',"Effective tax rate","%",a_taxr,FP),('a_wc',"Working-capital intensity","days",a_wc,FI)]
for k,t,u,arr,fmt in arows:
    lbl(k,t,u)
    for j,val in enumerate(arr): put(k,10+j,val,fmt,assum=True)
# employee/marketing/other opex: not separately disclosed -> embedded in EBITDA margin
for k,t in [('a_emp',"Employee cost ratio (embedded in EBITDA margin)"),('a_mktg',"Marketing/selling cost ratio (embedded)"),('a_oopex',"Other opex ratio (embedded)")]:
    lbl(k,t,"%")
    for j in range(6): na(k,10+j)
ssec('aV',"VE Commercial Vehicles")
vrows=[('a_vvol',"VECV volume growth","%",a_vvol,FP),('a_vrev',"VECV revenue growth","%",a_vrev,FP),
 ('a_vebm',"VECV EBITDA margin","%",a_vebm,FP),('a_vpatm',"VECV PAT margin","%",a_vpatm,FP)]
for k,t,u,arr,fmt in vrows:
    lbl(k,t,u)
    for j,val in enumerate(arr): put(k,10+j,val,fmt,assum=True)

note('note1',"n.a. = not separately disclosed in accessed public sources (left blank per no-fabrication rule). VECV is unlisted and discloses financials only via Eicher's quarterly investor presentations, so VECV sub-segment revenues (powertrain/components/export/aftermarket/service), truck-category volumes (LD/MD/HD/bus/Volvo) and VECV capital/return ratios are not separately available. RE domestic/export ASP and the 450cc-vs-650cc split are likewise not separately disclosed.")
note('foot',"Fully formula-driven from actuals + Section 4 assumptions. Equity-research illustration; not investment advice.")

# widths/freeze
ws.column_dimensions['A'].width=46; ws.column_dimensions['B'].width=7
for i in range(N): ws.column_dimensions[COLS[i]].width=9.5
ws.freeze_panes="C6"; ws.sheet_view.showGridLines=False
wb.save("/projects/sandbox/Eicher_Motors_Group_Model.xlsx")
print("Sheet 1 NUMBERS built. total rows:",r)
print({k:R[k] for k in ['re_rev','re_ebitda','v_trev','v_pat','c_pat','c_eps','c_fcf','a_domg']})



# ============================================================================
# SHEET 2 — REASONING_AND_SOURCES
# ============================================================================
ws2=wb.create_sheet("REASONING_AND_SOURCES")
ws2.sheet_view.showGridLines=False
ws2.column_dimensions['A'].width=3
ws2.column_dimensions['B'].width=145
h1=Font(name="Calibri",size=14,bold=True,color="FFFFFF")
h2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
h3=Font(name="Calibri",size=10,bold=True,color="1F3864")
body=Font(name="Calibri",size=10,color="000000")
ital=Font(name="Calibri",size=9,italic=True,color="595959")
wr=Alignment(horizontal="left",vertical="top",wrap_text=True)
rr=[1]
def W_title(t):
    ws2.cell(rr[0],1).fill=F_t;c=ws2.cell(rr[0],2,t);c.font=h1;c.fill=F_t;c.alignment=wr
    ws2.row_dimensions[rr[0]].height=24;rr[0]+=2
def W_h2(t):
    ws2.cell(rr[0],1).fill=F_s;c=ws2.cell(rr[0],2,t);c.font=h2;c.fill=F_s;c.alignment=wr
    ws2.row_dimensions[rr[0]].height=20;rr[0]+=1
def W_h3(t):
    c=ws2.cell(rr[0],2,t);c.font=h3;c.alignment=wr;rr[0]+=1
def W(t,ln=None):
    c=ws2.cell(rr[0],2,t);c.font=body;c.alignment=wr
    n=ln or max(1,int(len(t)/118)+1);ws2.row_dimensions[rr[0]].height=14.5*n;rr[0]+=1
def W_block(t,ln):
    c=ws2.cell(rr[0],2,t);c.font=body;c.alignment=wr;ws2.row_dimensions[rr[0]].height=14.5*ln;rr[0]+=1
def SP(): rr[0]+=1

W_title("EICHER MOTORS — FULL-GROUP MODEL: REASONING, SOURCES, ASSUMPTIONS, DRIVERS, RISKS & REFERENCES")
W("This sheet documents the basis for every figure on the 'NUMBERS' sheet. Numbers appear here only to explain logic. Currency INR Crore unless stated; volumes in units; FY ends 31 March.")
W("PERIOD NOTE: The brief requested actuals to FY2025A and a forecast from FY2026E. As the build date is after May-2026, FY2025 AND FY2026 are fully reported audited actuals; presenting them as estimates would breach the no-fabrication rule. We therefore show FY2017A-FY2026A as actuals and forecast FY2027E-FY2032E, covering the full requested horizon.")
SP()

# ---- SECTION A ----
W_h2("SECTION A — BUSINESS UNDERSTANDING")
W_h3("Group structure & the critical accounting point")
W("Eicher Motors Limited (EML) is an Indian listed automaker with two businesses: (1) Royal Enfield (RE) motorcycles — wholly within EML and the only business line-consolidated into EML's revenue/EBITDA; and (2) VE Commercial Vehicles (VECV) — a commercial-vehicle joint venture with the Volvo Group in which EML holds 54.4%. Because VECV is JOINTLY controlled (Volvo holds substantive rights), it is EQUITY-ACCOUNTED, not line-consolidated. Consequence, and the single most important modelling point: EML's reported consolidated revenue and EBITDA are effectively 100% Royal Enfield; VECV contributes only EML's ~54.4% share of VECV's post-tax profit, which sits in the 'other income / share of profit of JV' line. The headline 'INR 50,000 crore group revenue' in FY26 is RE (INR 23,408 cr) plus VECV at 100% (INR 27,077 cr) — a combined topline, not an accounting-consolidated number.")
W_h3("Royal Enfield")
W("Global leader in the mid-size (250-750cc) motorcycle segment; modern-classic brand made in Chennai. Volume is dominated by the 350cc platform (Classic, Bullet, Hunter, Meteor; ~84-90% of units); the >350cc range (Himalayan 450, Guerrilla 450, 650 twins, Shotgun/Classic 650, Bear 650) drives premiumisation and ASP. Revenue = volumes x blended realisation, plus spares, apparel and accessories (not separately disclosed). It is asset-light, generates very high ROCE and a large net-cash treasury.")
W_h3("VECV — Eicher Trucks & Buses, Volvo Trucks India, Powertrain, Components, Exports, Aftermarket")
W("VECV is a multi-brand CV company: Eicher-branded light/medium/heavy trucks and buses (volume core), exclusive distribution of premium Volvo Trucks and Volvo Buses in India, a powertrain/engine-manufacturing and export hub for the Volvo Group, a non-automotive engine business, and an Eicher components/aftermarket business. It crossed 100,000 units and INR 27,077 cr revenue in FY26. CV is structurally lower-margin (EBITDA ~8-10%) and far more cyclical than motorcycles.")
W_h3("Revenue, margin & capital-intensity drivers")
W("RE earnings drivers (in order of impact): total volume, blended ASP (price + premiumisation mix), EBITDA margin (operating leverage, RM cost, mix), treasury other income, tax. VECV drivers: India MHCV/LMD cycle, market share, realisation (tonnage mix + Volvo), and operating leverage on a high-fixed-cost base. RE is asset-light (high ROCE, negative-to-low historical working capital); VECV is more capital- and working-capital-intensive (CV manufacturing, financing). Group capex is modest vs cash generation.")
W_h3("Industry structure & competitive positioning")
W("Motorcycles: RE effectively created and dominates India's mid-size segment (>80% share of >250cc) but now faces Triumph-Bajaj (Speed/Scrambler 400), Harley-Davidson-Hero (X440), Bajaj-KTM and Japanese OEMs. CV: India MHCV is an oligopoly (Tata Motors, Ashok Leyland, VECV, Daimler-BharatBenz); VECV has steadily gained share, especially in light & medium-duty trucks and via fuel-efficiency/uptime positioning and exports.")
SP()

# ---- SECTION B ----
W_h2("SECTION B — HISTORICAL DATA SOURCES  (metric | source/document | period | reference | calculation | reliability)")
srcB=[
("RE total motorcycle volumes FY17-FY21 (666,484/820,121/822,724/697,582/611,990)","Eicher Motors annual reports & monthly sales-volume disclosures (eicher.in > Investors)","FY2017-FY2021","Volume highlights / monthly releases","Company-reported wholesale dispatches (consistent with revenue recognition)","High"),
("RE FY22 (602,268) & FY23 (834,895) totals; FY22 exports 81,032; FY23 exports 100,055","Economic Times / PTI — Royal Enfield year-end sales report","Apr-2023","Article body","As reported by company; export = stated figure","High"),
("RE FY24 total 912,732; FY23 834,895 (standalone)","LiveMint — Eicher Q4FY24 results coverage","May-2024","Article body","Company-reported","High"),
("RE FY24 domestic 834,795; FY24 exports 77,937","Team-BHP/TopSpeed (FY25 release) + derivation","Mar-2025","Article body","Exports FY24 = total 912,732 - domestic 834,795; cross-checks vs FY25 +37%","High (derived)"),
("RE FY25 domestic 902,757; exports 107,143; total 1,009,900","Team-BHP/CNBC-TV18/company release","Mar-2025","Monthly sales release","Company-reported","High"),
("RE FY26 total 1,227,977; exports ~131,000","BusinessWorld/ET (Q4FY26) + NDTV (exports +23% to ~1.31 lakh)","May-2026","Article body","Company-reported; FY26 domestic = total - exports","High / Medium (export rounded)"),
("EML consolidated Revenue, EBITDA, D&A, other income, finance cost, PBT, tax%, PAT, EPS FY17-FY26","Eicher Motors annual reports & quarterly filings; compiled/cross-checked on Screener.in","FY2017-FY2026","Standalone-equivalent (RE) P&L","Reported figures; EBITDA = operating profit ex-other-income","High"),
("Borrowings, treasury investments, reserves/net worth, total assets FY17-FY26","Eicher Motors balance sheets (annual reports); Screener.in","FY2017-FY2026","Balance sheet","Net cash = treasury investments - borrowings","High"),
("CFO, capex (=CFO - reported FCF) FY17-FY26","Eicher Motors cash-flow statements; Screener.in","FY2017-FY2026","Cash-flow statement","Capex derived from CFO and reported FCF","High / derived"),
("ROCE, inventory/receivable/payable/working-capital days FY17-FY26","Computed by Screener.in from EML annual reports","FY2017-FY2026","Ratios","Standard ratio methodology","Medium-High"),
("RE 350cc mix (~84% in May-24; ~90% FY26 key periods)","Rushlane / Autopunditz monthly RE sales breakups; NDTV","FY2024-FY2026","Monthly breakup","<350cc vs >350cc split; placed as green (derived/approx)","Medium"),
("VECV total volumes FY20 (48,721) & FY21 (41,268)","Economic Times Auto — VECV March/FY sales","Apr-2021","Article body","Company-reported total (Eicher+Volvo)","High"),
("VECV FY26 volumes 103,404 (+14.7%); FY25 ~90,151 (derived)","ConstructionWorld / MotownIndia (Q4FY26); Eicher Q4FY25 call (>90,000)","May-2026","Article/earnings summary","FY25 derived = FY26 / 1.147","High / derived"),
("VECV revenue FY25 (23,548) & FY26 (27,077); EBITDA FY25 (2,030), FY26 (2,563); PAT FY26 (1,471)","Eicher Q4FY25 & Q4FY26 earnings summaries (Quartr) & ConstructionWorld","May-2025 / May-2026","Earnings summary","Company-reported VECV figures","High"),
("VECV revenue FY24 (21,865); PAT FY25 (1,263)","Derived from sourced YoY growth (FY25 rev +7.7%; FY26 PAT +16.5%)","FY2024-FY2025","Derivation","FY24=23,548/1.077; FY25 PAT=1,471/1.165","Medium (derived)"),
("EML 54.4% equity share of VECV PAT (FY26 ~800; FY25 ~687)","Eicher quarterly calls (Q2FY26: VECV PAT 249, EML share 135 = 54.2%)","FY2025-FY2026","Earnings call","= 54.4% x VECV PAT","High / derived"),
]
W_h3("Series -> source")
for s,src,per,ref,calc,rel in srcB:
    c=ws2.cell(rr[0],2,f"• {s}\n      Source: {src}  |  Period: {per}  |  Ref: {ref}\n      Calculation: {calc}  |  Reliability: {rel}");c.font=body;c.alignment=wr
    ws2.row_dimensions[rr[0]].height=44;rr[0]+=1
SP()
W("DATA LEFT BLANK (no-fabrication rule):  (a) VECV is unlisted and discloses financials only through Eicher's quarterly investor presentations — clean multi-year VECV revenue/EBITDA/PAT/volumes for FY17-FY23 are not available in accessed public secondary sources, so those cells are blank.  (b) VECV sub-segment revenue (powertrain, engineering components, export, aftermarket, service) and truck-category volumes (light/medium/heavy/bus/Volvo) are not separately disclosed.  (c) VECV capex, working capital, ROCE, asset turnover and EBIT are not separately disclosed (no VECV D&A in public sources).  (d) RE domestic vs export ASP, and the 450cc vs 650cc split, are not separately disclosed.  (e) RE accessories/apparel/aftermarket revenue is bundled in reported revenue, not split.  (f) Consolidated gross profit/margin — material cost not separately compiled in the source set.")
SP()

# ---- SECTION C ----
W_h2("SECTION C — FORECAST ASSUMPTIONS  (assumption | value | reason | historical evidence | mgmt/industry | risk | confidence)")
asmpC=[
("RE domestic volume growth","8%->5% (taper)","Large base (~1.1m units); structural mid-size premiumisation continues but moderates","FY17-26 total CAGR ~7%; FY26 +22% was a cyclical+launch surge","New 350/650 platforms; Andhra plant (INR2,500cr)","Demand air-pocket; competition","Base / Medium-High"),
("RE export volume growth","15%->10%","Small base; international push is the structural growth lever","Exports 81k(FY22)->131k(FY26); FY24 dipped (volatility)","Mgmt target 20-25% of volume from exports; Thailand/LatAm assembly","Export demand & FX volatility","Base / Medium"),
("Industry (mid-size 2W) growth","7%->5%","Premiumisation of Indian 2W; mid-size out-grows mass market","Mid-size segment has out-grown overall 2W","SIAM trend; rising incomes","Macro/financing shock","Context / Medium"),
("RE market share (>250cc)","~84-85%","RE retains dominant share despite new entrants","Historically >80% of >250cc","Triumph/Harley/KTM entries","Share erosion","Base / Medium"),
("Premiumization (>350cc mix)","10.5%->13%","450/650 platforms slowly lift >350cc mix","May-24 >350cc ~15.7% in-month; full-year lower","Himalayan 450, Bear 650, Flying Flea EV","Entry-350 keeps mix low","Base / Medium"),
("Blended ASP growth","3.5% p.a.","Routine ~2-3% price hikes + modest mix premiumisation","Realisation ~INR1.06L(FY17)->~INR1.91L(FY26) ~6.8% CAGR (incl one-offs)","Price actions each year","Down-trading; discounting","Conservative / Medium-High"),
("Raw-material inflation","4%->3%","Normalising steel/aluminium/precious-metal costs","FY21-22 commodity spike compressed margin","Industry input trend","Commodity spike","Base / Medium"),
("RE EBITDA margin (operating leverage)","25.0%->26.2%","Operating leverage + premiumisation, restrained by EV/new-plant start-up","31% peak (FY17-19); 20-21% trough (FY21-22); 24.7% FY26","Mgmt cost focus","RM/competition/EV drag","Base / Medium"),
("RE capex intensity","6.0%->5.0% of sales","Elevated near-term for Andhra/Thailand & EV, easing later","Historical capex ~5-8% of sales","Announced INR2,500cr AP plant","Over/under-spend","Base / Medium-High"),
("Effective tax rate","25%","India concessional corporate rate ~25.17%","Reported 20-24% recently","Statutory","Rate change","Base / High"),
("Working-capital days","30->20 (applied to incremental revenue)","RE historically lean/negative WC; FY26 reported 67 days treated as elevated/anomalous; modelled on incremental revenue only to avoid spurious WC release","WC days -55(FY18) to +67(FY26)","-","WC build-up","Conservative / Medium"),
("Employee / marketing / other-opex ratios","embedded","Not separately disclosed; captured in the aggregate EBITDA-margin assumption","-","-","-","n.a."),
("Other income growth (treasury + VECV share)","9% p.a.","Compounding ~INR17,500cr treasury + growing VECV equity share","Other income 416(FY17)->2,229(FY26)","-","Yield/rate moves","Base / Medium"),
("VECV volume growth","7%->5%","CV up-cycle maturing off a record 103,404 base","FY20 48.7k->FY26 103.4k","Mgmt: exports & product upgrades","CV cycle downturn","Base / Medium"),
("VECV revenue growth","10%->7%","Volume + realisation (tonnage mix, Volvo, price)","FY24 ~21.9k cr->FY26 27.1k cr (~11% CAGR)","Mgmt international expansion","Cycle/discounting","Base / Medium"),
("VECV EBITDA margin","9.8%->11.2%","Operating leverage, premiumisation, parts/exports","FY25 8.6%->FY26 9.5%","Mgmt margin focus","CV price war","Base / Medium"),
("VECV PAT margin","5.6%->6.4%","Margin expansion + operating leverage below EBITDA","FY26 PAT margin ~5.4%","-","Cyclical earnings","Base / Medium"),
]
for a,v,reason,hist,mgmt,risk,conf in asmpC:
    c=ws2.cell(rr[0],2,f"• {a}  =  {v}\n      Reason: {reason}\n      Historical evidence: {hist}   |   Mgmt/industry: {mgmt}\n      Risk: {risk}   |   Confidence: {conf}");c.font=body;c.alignment=wr
    ws2.row_dimensions[rr[0]].height=58;rr[0]+=1
SP()

# ---- SECTION D ----
W_h2("SECTION D — DRIVER EXPLANATION")
drv=[
("Why RE domestic volume grows","India's mid-size segment is structurally under-penetrated and premiumising; RE dominates it. New 350cc body styles broaden the funnel and Andhra capacity supports volume. Growth tapers off a large base."),
("Why RE exports grow","Off a small base, supported by dedicated overseas assembly (Thailand, Brazil, LatAm), new global products (Himalayan 450, Bear 650, Flying Flea EV) and new-market entry; kept below management's 20-25% mix ambition given FY24 export volatility."),
("Why ASP changes","Routine annual price hikes (2-3%) plus mix premiumisation toward 450/650 and EV, partly offset by entry-350 volume; modelled at a conservative 3.5%."),
("Why RE margins expand/contract","Operating leverage on higher volume and premiumisation lift margin; RM inflation, competition and EV/new-plant start-up costs cap it below the historical 30%+ peak."),
("Why VECV performs better/worse","VECV earnings swing with the Indian MHCV/LMD cycle, market share, tonnage/Volvo mix and operating leverage on a high-fixed-cost base. Up-cycle + share gains drive the recent record; a CV downturn would compress volume and margin together."),
("Why ROCE changes","RE's asset-light model keeps operating ROCE very high (30%+); the growing surplus treasury depresses returns on TOTAL capital but not on operating capital. VECV's ROCE is structurally lower (capital-intensive)."),
("Why working capital changes","RE historically ran negative-to-low working capital (supplier financing, fast inventory turns); reported WC days rose recently. We model only a small drag on incremental revenue. VECV carries higher working capital (CV manufacturing/financing)."),
("Why capex changes","Elevated near-term for RE capacity (Andhra INR2,500cr, Thailand) and EV, easing to ~5% of sales; VECV capex is not separately disclosed."),
("Why free cash flow changes","FCF tracks PAT + D&A less capex and a small WC investment; both businesses are strongly FCF-positive, driving the compounding net-cash pile."),
]
for d,t in drv:
    c=ws2.cell(rr[0],2,f"• {d}\n      {t}");c.font=body;c.alignment=wr;ws2.row_dimensions[rr[0]].height=44;rr[0]+=1
SP()

# ---- SECTION E ----
W_h2("SECTION E — RISKS")
risks=[
("Demand-slowdown risk","Indian 2W & CV demand is sensitive to rural income, financing and fuel/insurance costs; a downturn (as in FY20-22) compresses volume and margin together across both businesses."),
("Competition risk","Mid-size 2W: Triumph-Bajaj, Harley-Hero, KTM, Japanese OEMs attacking RE's core. CV: Tata, Ashok Leyland, Daimler-BharatBenz pricing pressure on VECV."),
("EV-transition risk","RE's Flying Flea EV could dilute margins if adoption is slow or competition intense; CV electrification needs capital. Conversely, success is upside."),
("Export risk","RE and VECV international volumes have proven volatile (RE exports dipped in FY24); the rising-export-mix assumptions are key swing factors and FX-exposed."),
("Commodity-inflation risk","Steel, aluminium and precious-metal costs and currency moves hit EBITDA margins directly; FY21-22 showed the magnitude."),
("Execution risk","New plants (Andhra, Thailand), new platforms and the EV sub-brand carry ramp/quality/timing risk."),
("Regulatory risk","Emission (BS-VII), safety and EV-policy changes can force price increases or capex and disrupt demand timing."),
("Commercial-vehicle cycle risk","VECV earnings are highly cyclical; the model assumes a maturing up-cycle — a sharp CV downturn is the main downside to the VECV contribution."),
("Premium-motorcycle cycle risk","RE's >350cc/premium demand can soften with discretionary-spending cycles, pressuring ASP/mix."),
("Most sensitive assumptions","Valuation/earnings are most sensitive to RE volume growth x EBITDA margin (operating leverage compounding), then ASP growth, then the VECV cycle/margin. Tax, other income and working capital are second-order."),
]
for rk,t in risks:
    c=ws2.cell(rr[0],2,f"• {rk}: {t}");c.font=body;c.alignment=wr;ws2.row_dimensions[rr[0]].height=29;rr[0]+=1
SP()

# ---- SECTION F ----
W_h2("SECTION F — REFERENCE LIBRARY")
refs=[
("Eicher Motors Limited — Annual Reports FY2016-17 to FY2025-26","Eicher Motors Ltd","FY2017-FY2026","eicher.in (Investors > Annual Reports)","Primary source for RE/consolidated P&L, balance sheet, cash flow and volume highlights"),
("Monthly Sales Volume disclosures","Eicher Motors Ltd / Royal Enfield","Monthly, FY2017-FY2026","eicher.in / royalenfield.com","RE domestic & export wholesale volumes"),
("Quarterly results & investor presentations / earnings calls","Eicher Motors Ltd (via Quartr summaries)","FY2024-FY2026","quartr.com; eicher.in","VECV revenue/EBITDA/PAT, VECV volumes, VECV equity share"),
("VECV monthly sales press releases","VE Commercial Vehicles Ltd","FY2019-FY2026","eichertrucksandbuses.com","VECV monthly volumes (Eicher vs Volvo, domestic vs export)"),
("Royal Enfield FY23 year-end sales report","Economic Times / PTI","Apr-2023","economictimes.indiatimes.com","FY22/FY23 RE total & export volumes"),
("Eicher Q4FY24 results coverage","LiveMint","May-2024","livemint.com","FY24/FY23 RE standalone volumes"),
("RE FY25 sales (domestic/exports/total)","Team-BHP / TopSpeed / CNBC-TV18","Mar-Apr 2025","team-bhp.com; cnbctv18.com","FY25 RE volumes & split; FY24 export derivation"),
("Eicher Q4FY26 results; VECV FY26 (27,077cr / 2,563cr / 1,471cr / 103,404 units)","BusinessWorld / ConstructionWorld / Hindustan Times / ET","May-2026","businessworld.in; constructionworld.in","FY26 RE & VECV actuals; INR50,000cr group milestone"),
("RE Himalayan 450 / model-mix coverage; FY26 export ~1.31 lakh (+23%)","NDTV / Rushlane / Autopunditz","FY2024-FY2026","ndtv.com; rushlane.com; autopunditz.com","RE 350cc vs >350cc mix; FY26 export estimate"),
("Eicher Motors financial statements compilation","Screener.in (from EML filings)","FY2017-FY2026","screener.in/company/EICHERMOT","Cross-check of P&L/BS/CF and ratios (ROCE, WC days)"),
("Management export-mix ambition (20-25% of volume)","Economic Times (mgmt commentary)","2022","economictimes.com","Anchors the export forecast (kept below target)"),
]
W_h3("Document | Publisher | Date | URL/locator | Usage in model")
for t,pub,dt,url,use in refs:
    c=ws2.cell(rr[0],2,f"• {t}\n      Publisher: {pub}  |  Date: {dt}  |  Locator: {url}\n      Usage: {use}");c.font=body;c.alignment=wr
    ws2.row_dimensions[rr[0]].height=44;rr[0]+=1
SP()
c=ws2.cell(rr[0],2,"Compliance note: third-party press/aggregator content was rephrased and used only to corroborate company-reported figures; primary reliance is on Eicher Motors' and VECV's own annual reports, quarterly results and sales disclosures. Where a figure could not be directly sourced it was transparently derived from sourced figures or left blank, as documented above. This model is an equity-research illustration, not investment advice.")
c.font=ital;c.alignment=wr;ws2.row_dimensions[rr[0]].height=44

wb.save("/projects/sandbox/Eicher_Motors_Group_Model.xlsx")
print("Sheet 2 built. Reasoning rows:",rr[0])
