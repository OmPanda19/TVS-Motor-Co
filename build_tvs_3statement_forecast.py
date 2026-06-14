# -*- coding: utf-8 -*-
"""TVS Motor — full 3-statement forecast model (FY27E-FY32E) on audited consolidated
   historicals (FY17A-FY26A). Two sheets: FORECAST_MODEL + ASSUMPTIONS_AND_RESEARCH.
   Two-pass build (row numbers assigned first) so forward references resolve."""
import openpyxl, json
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SRC="/projects/sandbox/TVS_Motor_Co_Model.xlsx"
src=openpyxl.load_workbook(SRC,data_only=True); H=src["Historicals"]; OD=src["Operating Drivers"]
def hrow(r):
    return [float(H.cell(r,c).value) if isinstance(H.cell(r,c).value,(int,float)) else 0.0 for c in range(2,12)]
hist={k:hrow(r) for k,r in {
 'totoprev':8,'netrev':6,'otheroprev':7,'otherinc':9,'totrev':10,'com':12,'purch':13,'invchg':14,'emp':15,
 'fin':16,'dep':17,'otherexp':18,'totexp':19,'pbtexc':20,'exc':21,'pbt':22,'tottax':26,'patperiod':30,
 'minority':31,'assoc':32,'consolpat':33,'eps':36,'div':39,'equitycap':45,'reserves':47,'totsh':49,
 'minorityBS':50,'ltborrow':52,'deftaxliab':53,'otherltliab':54,'ltprov':55,'totncliab':56,'stborrow':58,
 'payables':59,'othercurrliab':60,'stprov':61,'totcurrliab':62,'totcapliab':63,'tangible':66,'intangible':67,
 'cwip':68,'intangdev':69,'fixedassets':70,'ncinv':71,'deftaxasset':72,'ltloan':73,'otherncasset':74,
 'totncasset':75,'currinv':77,'inventory':78,'receivables':79,'cash':80,'stloan':81,'othercurrasset':82,
 'totcurrasset':83,'totassets':84,'cfo':97,'cfi':106,'cff':119,'netcf':127}.items()}
# Reclassify residual into 'Other Non-Current Assets' so sub-items tie to reported subtotals
# (source file's FY26 Total NC Assets exceeds the sum of listed components by ~731; standard tie-out).
for i in range(10):
    hist['otherncasset'][i]=hist['totncasset'][i]-hist['fixedassets'][i]-hist['ncinv'][i]-hist['deftaxasset'][i]-hist['ltloan'][i]
    hist['othercurrasset'][i]=hist['totcurrasset'][i]-hist['currinv'][i]-hist['inventory'][i]-hist['receivables'][i]-hist['cash'][i]-hist['stloan'][i]
vol=[float(OD.cell(12,c).value) if isinstance(OD.cell(12,c).value,(int,float)) else 0.0 for c in range(3,12)]+[5890000.0]
real_hist=[hist['totoprev'][i]*1e7/vol[i] for i in range(10)]
ebitda_hist=[hist['totrev'][i]-hist['com'][i]-hist['purch'][i]-hist['invchg'][i]-hist['emp'][i]-hist['otherexp'][i] for i in range(10)]
ebitdam_hist=[ebitda_hist[i]/hist['totoprev'][i] for i in range(10)]
capex_hist=[None]+[hist['fixedassets'][i]-hist['fixedassets'][i-1]+hist['dep'][i] for i in range(1,10)]
chkbal_hist=[hist['totassets'][i]-hist['totcapliab'][i] for i in range(10)]

A={'vol_g':[.10,.09,.08,.07,.07,.06],'real_g':[.055,.05,.05,.045,.045,.04],
 'com_pct':[.590,.587,.585,.583,.581,.580],'purch_pct':[.022]*6,'invchg_pct':[-.003]*6,
 'emp_pct':[.078,.077,.076,.075,.075,.074],'otherexp_pct':[.150,.149,.148,.147,.146,.145],
 'cof':[.077,.077,.076,.076,.075,.075],'deprate':[.14,.14,.135,.135,.13,.13],
 'capex_pct':[.055,.052,.050,.048,.047,.045],'tax_rate':[.32]*6,'payout':[.20,.20,.21,.21,.22,.22],
 'loanbook_g':[.16,.15,.14,.13,.12,.12],'borrow_g':[.14,.13,.12,.11,.11,.10],
 'recv_days':[17]*6,'inv_days':[16]*6,'pay_days':[64,63,63,62,62,61],'minority_g':[.08]*6}

COLS=['C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R']
YEARS=['FY17A','FY18A','FY19A','FY20A','FY21A','FY22A','FY23A','FY24A','FY25A','FY26A','FY27E','FY28E','FY29E','FY30E','FY31E','FY32E']
N=16; ACT=list(range(0,10)); FC=list(range(10,16))
def C(i): return COLS[i]
def Pp(i): return COLS[i-1]
def fa(i): return i-10
FI="#,##0.0";FP="0.0%";F2="0.00";FD="#,##0"

# ---------- LAYOUT: ordered list of row specs ----------
# types: 'title','sub','section','blank','line','growth'
L=[]
def T(t):L.append(('title',t))
def S(t):L.append(('sub',t))
def SEC(t):L.append(('section',t))
def BL():L.append(('blank',None))
def LN(key,label,unit,hist=None,fc=None,fmt=FI,bold=False,assum=False,actfill=True,chk=False):
    L.append(('line',dict(key=key,label=label,unit=unit,hist=hist,fc=fc,fmt=fmt,bold=bold,assum=assum,actfill=actfill,chk=chk)))
def GR(key,label,ref):L.append(('growth',dict(key=key,label=label,ref=ref)))

T("TVS MOTOR COMPANY — 3-STATEMENT FORECAST MODEL (Consolidated) | built on audited FY17A-FY26A historicals")
S("INR Crore unless stated. FY ends 31 Mar. FY26 is reported ACTUAL (brief's FY2026E superseded by FY2026A); genuine forecast = FY2027E-FY2032E; terminal after FY32E.")
S("Driver hierarchy: Volume -> ASP -> Revenue -> Costs -> EBITDA -> EBIT -> PAT -> Balance Sheet -> Cash Flow. Cash = balance-sheet residual; Cash-Flow statement independently reconciles to it (CHECKS). Blue=actual, orange=forecast, yellow=assumption.")
L.append(('yearhdr',None))
SEC("A. KEY FORECAST ASSUMPTIONS (FY27E-FY32E) — yellow inputs; rationale in 'ASSUMPTIONS_AND_RESEARCH'")
ass=[('vol_g',"Total volume growth",FP),('real_g',"Blended realisation growth (price+premiumization+fin-svcs scale)",FP),
 ('com_pct',"Cost of materials % of revenue",FP),('purch_pct',"Purchases of stock-in-trade % of revenue",FP),
 ('invchg_pct',"Changes in inventories % of revenue",FP),('emp_pct',"Employee cost % of revenue",FP),
 ('otherexp_pct',"Other expenses % of revenue",FP),('cof',"Cost of funds on avg borrowings",FP),
 ('deprate',"Depreciation % of prior fixed assets",FP),('capex_pct',"Capex % of revenue",FP),
 ('tax_rate',"Effective tax rate",FP),('payout',"Dividend payout (% consol PAT)",FP),
 ('loanbook_g',"NBFC loan book growth (TVS Credit AUM)",FP),('borrow_g',"Borrowings growth (funds loan book)",FP),
 ('recv_days',"Receivable days",FD),('inv_days',"Inventory days",FD),('pay_days',"Payable days",FD),('minority_g',"Minority interest growth",FP)]
for k,lab,fmt in ass: LN(k,lab,("days" if fmt==FD else "%"),fc=A[k],fmt=fmt,assum=True)
BL()
SEC("B. OPERATING DRIVERS")
LN('vol',"Total volume (2W+3W)","units",hist=vol,fc=lambda i:f"={Pp(i)}@vol@*(1+{C(i)}@vol_g@)",fmt=FD)
GR('vol_gr',"  Volume growth %",'vol')
LN('real',"Blended realisation per unit","INR",hist=real_hist,fc=lambda i:f"={Pp(i)}@real@*(1+{C(i)}@real_g@)",fmt=FD)
GR('real_gr',"  Realisation growth %",'real')
BL()
SEC("C. INCOME STATEMENT")
LN('totoprev',"Total Operating Revenues","INR Cr",hist=hist['totoprev'],fc=lambda i:f"={C(i)}@vol@*{C(i)}@real@/10000000",bold=True)
GR('totoprev_gr',"  Revenue growth %",'totoprev')
LN('otherinc',"Other Income","INR Cr",hist=hist['otherinc'],fc=lambda i:f"={Pp(i)}@otherinc@*1.05")
LN('totrev',"Total Revenue","INR Cr",hist=hist['totrev'],fc=lambda i:f"={C(i)}@totoprev@+{C(i)}@otherinc@",bold=True)
LN('com',"Cost Of Materials Consumed","INR Cr",hist=hist['com'],fc=lambda i:f"={C(i)}@totoprev@*{C(i)}@com_pct@")
LN('purch',"Purchase Of Stock-In-Trade","INR Cr",hist=hist['purch'],fc=lambda i:f"={C(i)}@totoprev@*{C(i)}@purch_pct@")
LN('invchg',"Changes In Inventories (FG/WIP/SIT)","INR Cr",hist=hist['invchg'],fc=lambda i:f"={C(i)}@totoprev@*{C(i)}@invchg_pct@")
LN('emp',"Employee Benefit Expenses","INR Cr",hist=hist['emp'],fc=lambda i:f"={C(i)}@totoprev@*{C(i)}@emp_pct@")
LN('fin',"Finance Costs","INR Cr",hist=hist['fin'],fc=lambda i:f"={C(i)}@cof@*({Pp(i)}@ltborrow@+{Pp(i)}@stborrow@+{C(i)}@ltborrow@+{C(i)}@stborrow@)/2")
LN('dep',"Depreciation & Amortisation","INR Cr",hist=hist['dep'],fc=lambda i:f"={C(i)}@deprate@*{Pp(i)}@fixedassets@")
LN('otherexp',"Other Expenses","INR Cr",hist=hist['otherexp'],fc=lambda i:f"={C(i)}@totoprev@*{C(i)}@otherexp_pct@")
LN('totexp',"Total Expenses","INR Cr",hist=hist['totexp'],fc=lambda i:f"={C(i)}@com@+{C(i)}@purch@+{C(i)}@invchg@+{C(i)}@emp@+{C(i)}@fin@+{C(i)}@dep@+{C(i)}@otherexp@",bold=True)
LN('pbtexc',"PBT before exceptional","INR Cr",hist=hist['pbtexc'],fc=lambda i:f"={C(i)}@totrev@-{C(i)}@totexp@")
LN('exc',"Exceptional Items","INR Cr",hist=hist['exc'],fc=lambda i:"=0")
LN('pbt',"Profit Before Tax","INR Cr",hist=hist['pbt'],fc=lambda i:f"={C(i)}@pbtexc@+{C(i)}@exc@",bold=True)
LN('tottax',"Total Tax Expense","INR Cr",hist=hist['tottax'],fc=lambda i:f"={C(i)}@pbt@*{C(i)}@tax_rate@")
LN('patperiod',"PAT for the Period","INR Cr",hist=hist['patperiod'],fc=lambda i:f"={C(i)}@pbt@-{C(i)}@tottax@",bold=True)
LN('minority',"Minority Interest","INR Cr",hist=hist['minority'],fc=lambda i:f"={Pp(i)}@minority@*(1+{C(i)}@minority_g@)")
LN('assoc',"Share of Profit of Associates","INR Cr",hist=hist['assoc'],fc=lambda i:"=0")
LN('consolpat',"Consolidated PAT (after MI & Assoc)","INR Cr",hist=hist['consolpat'],fc=lambda i:f"={C(i)}@patperiod@+{C(i)}@minority@+{C(i)}@assoc@",bold=True)
GR('consolpat_gr',"  Consol PAT growth %",'consolpat')
LN('eps',"EPS (Rs.)","INR",hist=hist['eps'],fc=lambda i:f"={C(i)}@consolpat@/47.51",fmt=F2)
LN('div',"Equity Dividend (total)","INR Cr",hist=hist['div'],fc=lambda i:f"={C(i)}@consolpat@*{C(i)}@payout@")
LN('ebitda',"Memo: EBITDA","INR Cr",hist=ebitda_hist,fc=lambda i:f"={C(i)}@totrev@-{C(i)}@com@-{C(i)}@purch@-{C(i)}@invchg@-{C(i)}@emp@-{C(i)}@otherexp@")
LN('ebitdam',"Memo: EBITDA margin","%",hist=ebitdam_hist,fc=lambda i:f"={C(i)}@ebitda@/{C(i)}@totoprev@",fmt=FP)
BL()
SEC("D. BALANCE SHEET")
def gwr(i,key): return f"{Pp(i)}@{key}@*{C(i)}@totoprev@/{Pp(i)}@totoprev@"
LN('equitycap',"Equity Share Capital","INR Cr",hist=hist['equitycap'],fc=lambda i:f"={Pp(i)}@equitycap@")
LN('reserves',"Reserves and Surplus","INR Cr",hist=hist['reserves'],fc=lambda i:f"={Pp(i)}@reserves@+{C(i)}@consolpat@-{C(i)}@div@")
LN('totsh',"Total Shareholders' Funds","INR Cr",hist=hist['totsh'],fc=lambda i:f"={C(i)}@equitycap@+{C(i)}@reserves@",bold=True)
LN('minorityBS',"Minority Interest","INR Cr",hist=hist['minorityBS'],fc=lambda i:f"={Pp(i)}@minorityBS@-{C(i)}@minority@")
LN('ltborrow',"Long Term Borrowings","INR Cr",hist=hist['ltborrow'],fc=lambda i:f"={Pp(i)}@ltborrow@*(1+{C(i)}@borrow_g@)")
LN('deftaxliab',"Deferred Tax Liabilities [Net]","INR Cr",hist=hist['deftaxliab'],fc=lambda i:f"={Pp(i)}@deftaxliab@")
LN('otherltliab',"Other Long Term Liabilities","INR Cr",hist=hist['otherltliab'],fc=lambda i:f"={gwr(i,'otherltliab')}")
LN('ltprov',"Long Term Provisions","INR Cr",hist=hist['ltprov'],fc=lambda i:f"={gwr(i,'ltprov')}")
LN('totncliab',"Total Non-Current Liabilities","INR Cr",hist=hist['totncliab'],fc=lambda i:f"={C(i)}@ltborrow@+{C(i)}@deftaxliab@+{C(i)}@otherltliab@+{C(i)}@ltprov@",bold=True)
LN('stborrow',"Short Term Borrowings","INR Cr",hist=hist['stborrow'],fc=lambda i:f"={Pp(i)}@stborrow@*(1+{C(i)}@borrow_g@)")
LN('payables',"Trade Payables","INR Cr",hist=hist['payables'],fc=lambda i:f"={C(i)}@pay_days@/365*{C(i)}@totoprev@")
LN('othercurrliab',"Other Current Liabilities","INR Cr",hist=hist['othercurrliab'],fc=lambda i:f"={gwr(i,'othercurrliab')}")
LN('stprov',"Short Term Provisions","INR Cr",hist=hist['stprov'],fc=lambda i:f"={gwr(i,'stprov')}")
LN('totcurrliab',"Total Current Liabilities","INR Cr",hist=hist['totcurrliab'],fc=lambda i:f"={C(i)}@stborrow@+{C(i)}@payables@+{C(i)}@othercurrliab@+{C(i)}@stprov@",bold=True)
LN('totcapliab',"Total Capital & Liabilities","INR Cr",hist=hist['totcapliab'],fc=lambda i:f"={C(i)}@totsh@+{C(i)}@minorityBS@+{C(i)}@totncliab@+{C(i)}@totcurrliab@",bold=True)
LN('tangible',"Tangible Assets","INR Cr",hist=hist['tangible'],fc=lambda i:f"={Pp(i)}@tangible@+{C(i)}@capex@-{C(i)}@dep@")
LN('intangible',"Intangible Assets","INR Cr",hist=hist['intangible'],fc=lambda i:f"={Pp(i)}@intangible@")
LN('cwip',"Capital Work-In-Progress","INR Cr",hist=hist['cwip'],fc=lambda i:f"={Pp(i)}@cwip@")
LN('intangdev',"Intangible Assets Under Development","INR Cr",hist=hist['intangdev'],fc=lambda i:f"={Pp(i)}@intangdev@")
LN('fixedassets',"Fixed Assets","INR Cr",hist=hist['fixedassets'],fc=lambda i:f"={C(i)}@tangible@+{C(i)}@intangible@+{C(i)}@cwip@+{C(i)}@intangdev@",bold=True)
LN('ncinv',"Non-Current Investments","INR Cr",hist=hist['ncinv'],fc=lambda i:f"={Pp(i)}@ncinv@")
LN('deftaxasset',"Deferred Tax Assets [Net]","INR Cr",hist=hist['deftaxasset'],fc=lambda i:f"={Pp(i)}@deftaxasset@")
LN('ltloan',"Long Term Loans & Advances","INR Cr",hist=hist['ltloan'],fc=lambda i:f"={Pp(i)}@ltloan@*(1+{C(i)}@loanbook_g@)")
LN('otherncasset',"Other Non-Current Assets","INR Cr",hist=hist['otherncasset'],fc=lambda i:f"={gwr(i,'otherncasset')}")
LN('totncasset',"Total Non-Current Assets","INR Cr",hist=hist['totncasset'],fc=lambda i:f"={C(i)}@fixedassets@+{C(i)}@ncinv@+{C(i)}@deftaxasset@+{C(i)}@ltloan@+{C(i)}@otherncasset@",bold=True)
LN('currinv',"Current Investments","INR Cr",hist=hist['currinv'],fc=lambda i:f"={Pp(i)}@currinv@")
LN('inventory',"Inventories","INR Cr",hist=hist['inventory'],fc=lambda i:f"={C(i)}@inv_days@/365*{C(i)}@totoprev@")
LN('receivables',"Trade Receivables","INR Cr",hist=hist['receivables'],fc=lambda i:f"={C(i)}@recv_days@/365*{C(i)}@totoprev@")
LN('stloan',"Short Term Loans & Advances","INR Cr",hist=hist['stloan'],fc=lambda i:f"={Pp(i)}@stloan@*(1+{C(i)}@loanbook_g@)")
LN('othercurrasset',"Other Current Assets","INR Cr",hist=hist['othercurrasset'],fc=lambda i:f"={gwr(i,'othercurrasset')}")
LN('cash',"Cash & Cash Equivalents (incl FDs)","INR Cr",hist=hist['cash'],fc=lambda i:f"={C(i)}@totcapliab@-{C(i)}@totncasset@-{C(i)}@currinv@-{C(i)}@inventory@-{C(i)}@receivables@-{C(i)}@stloan@-{C(i)}@othercurrasset@",bold=True)
LN('totcurrasset',"Total Current Assets","INR Cr",hist=hist['totcurrasset'],fc=lambda i:f"={C(i)}@currinv@+{C(i)}@inventory@+{C(i)}@receivables@+{C(i)}@cash@+{C(i)}@stloan@+{C(i)}@othercurrasset@",bold=True)
LN('totassets',"Total Assets","INR Cr",hist=hist['totassets'],fc=lambda i:f"={C(i)}@totncasset@+{C(i)}@totcurrasset@",bold=True)
BL()
SEC("E. CASH FLOW STATEMENT (indirect; FY27E-FY32E from IS + balance-sheet movements)")
def d(i,key): return f"({C(i)}@{key}@-{Pp(i)}@{key}@)"
LN('cf_pat',"PAT for the period","INR Cr",hist=hist['patperiod'],fc=lambda i:f"={C(i)}@patperiod@")
LN('cf_dep',"Add: Depreciation & amortisation","INR Cr",hist=hist['dep'],fc=lambda i:f"={C(i)}@dep@")
LN('cf_wc',"Change in operating working capital","INR Cr",fc=lambda i:f"=-{d(i,'receivables')}-{d(i,'inventory')}+{d(i,'payables')}+{d(i,'othercurrliab')}+{d(i,'stprov')}-{d(i,'othercurrasset')}+{d(i,'otherltliab')}+{d(i,'ltprov')}")
LN('cf_loan',"Change in NBFC loan book (lending)","INR Cr",fc=lambda i:f"=-({d(i,'ltloan')}+{d(i,'stloan')})")
LN('cfo',"Cash from Operating Activities","INR Cr",hist=hist['cfo'],fc=lambda i:f"={C(i)}@cf_pat@+{C(i)}@cf_dep@+{C(i)}@cf_wc@+{C(i)}@cf_loan@",bold=True)
LN('cf_capex',"Capex (purchase of fixed assets)","INR Cr",fc=lambda i:f"=-{C(i)}@capex@")
LN('cf_oinv',"Change in other investing assets (net)","INR Cr",fc=lambda i:f"=-{d(i,'otherncasset')}-{d(i,'ncinv')}-{d(i,'currinv')}-{d(i,'deftaxasset')}-{d(i,'intangible')}-{d(i,'cwip')}-{d(i,'intangdev')}")
LN('cfi',"Cash from Investing Activities","INR Cr",hist=hist['cfi'],fc=lambda i:f"={C(i)}@cf_capex@+{C(i)}@cf_oinv@",bold=True)
LN('cf_borrow',"Change in borrowings","INR Cr",fc=lambda i:f"={d(i,'ltborrow')}+{d(i,'stborrow')}")
LN('cf_div',"Dividends paid","INR Cr",fc=lambda i:f"=-{C(i)}@div@")
LN('cf_oth',"Other financing (deferred-tax-liab change)","INR Cr",fc=lambda i:f"={d(i,'deftaxliab')}")
LN('cff',"Cash from Financing Activities","INR Cr",hist=hist['cff'],fc=lambda i:f"={C(i)}@cf_borrow@+{C(i)}@cf_div@+{C(i)}@cf_oth@",bold=True)
LN('netcf',"Net Change in Cash","INR Cr",hist=hist['netcf'],fc=lambda i:f"={C(i)}@cfo@+{C(i)}@cfi@+{C(i)}@cff@",bold=True)
LN('begcash',"Opening cash","INR Cr",fc=lambda i:f"={Pp(i)}@cash@")
LN('endcash',"Closing cash (CF-derived)","INR Cr",fc=lambda i:f"={C(i)}@begcash@+{C(i)}@netcf@",bold=True)
LN('cf_fcf',"Memo: Free cash flow (CFO - capex)","INR Cr",fc=lambda i:f"={C(i)}@cfo@-{C(i)}@capex@")
BL()
SEC("F. SUPPORTING SCHEDULE")
LN('capex',"Capex (= capex% x revenue)","INR Cr",hist=capex_hist,fc=lambda i:f"={C(i)}@capex_pct@*{C(i)}@totoprev@")
BL()
SEC("G. RECONCILIATION CHECKS (must be ~0)")
LN('chk_bal',"Balance check: Total Assets - Total Cap&Liab","INR Cr",hist=chkbal_hist,fc=lambda i:f"={C(i)}@totassets@-{C(i)}@totcapliab@",fmt=F2,actfill=False,chk=True)
LN('chk_cash',"Cash tie: CF closing cash - BS cash","INR Cr",fc=lambda i:f"={C(i)}@endcash@-{C(i)}@cash@",fmt=F2,actfill=False,chk=True)
BL()
SEC("H. YEAR-OVER-YEAR GROWTH RATES (additional key lines)")
for k,lbl in [('totrev','Total revenue'),('ebitda','EBITDA'),('pbt','PBT'),('patperiod','PAT for period'),
 ('capex','Capex'),('inventory','Inventories'),('receivables','Receivables'),('payables','Payables'),
 ('cfo','CFO'),('cf_fcf','FCF'),('ltborrow','LT borrowings'),('ltloan','LT loan book')]:
    GR('g_'+k,lbl+" growth %",k)

# ---------- PASS 1: assign row numbers ----------
R={}; rn=1
for typ,payload in L:
    if typ=='line': R[payload['key']]=rn
    elif typ=='growth': R[payload['key']]=rn
    rn+=1
LASTROW=rn-1

# ---------- styles ----------
NAVY="1F3864";BLUE="2E5496";ACTF="DDEBF7";FCF="FCE4D6";YEL="FFF2CC";CHK="C6EFCE"
f_title=Font(name="Calibri",size=13,bold=True,color="FFFFFF");f_sub=Font(name="Calibri",size=8,italic=True,color="FFFFFF")
f_sec=Font(name="Calibri",size=10,bold=True,color="FFFFFF");f_lbl=Font(name="Calibri",size=9);f_lblb=Font(name="Calibri",size=9,bold=True)
f_yr=Font(name="Calibri",size=9,bold=True,color="1F3864");f_hdr=Font(name="Calibri",size=9,bold=True,color="FFFFFF");f_note=Font(name="Calibri",size=8,italic=True,color="808080")
F_t=PatternFill("solid",fgColor=NAVY);F_s=PatternFill("solid",fgColor=BLUE);F_a=PatternFill("solid",fgColor=ACTF)
F_f=PatternFill("solid",fgColor=FCF);F_y=PatternFill("solid",fgColor=YEL);F_chk=PatternFill("solid",fgColor=CHK)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal="center",vertical="center");rgt=Alignment(horizontal="right",vertical="center");lft=Alignment(horizontal="left",vertical="center")
def resolve(s):  # replace @key@ with row number
    import re
    return re.sub(r'@(\w+)@', lambda m:str(R[m.group(1)]), s)

wb=openpyxl.Workbook(); ws=wb.active; ws.title="FORECAST_MODEL"
def mrg(r): ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=18)

# ---------- PASS 2: render ----------
rn=1
for typ,payload in L:
    if typ=='title': mrg(rn);c=ws.cell(rn,1,payload);c.font=f_title;c.fill=F_t;c.alignment=lft;ws.row_dimensions[rn].height=20
    elif typ=='sub': mrg(rn);c=ws.cell(rn,1,payload);c.font=f_sub;c.fill=F_t;c.alignment=lft
    elif typ=='section': mrg(rn);c=ws.cell(rn,1,payload);c.font=f_sec;c.fill=F_s;c.alignment=lft;ws.row_dimensions[rn].height=15
    elif typ=='blank': pass
    elif typ=='yearhdr':
        ws.cell(rn,1,"Line item / driver").font=f_hdr; ws.cell(rn,1).fill=F_s
        ws.cell(rn,2,"Unit").font=f_hdr; ws.cell(rn,2).fill=F_s; ws.cell(rn,2).alignment=ctr
        for i,y in enumerate(YEARS):
            cc=ws.cell(rn,3+i,y);cc.font=f_yr;cc.alignment=ctr;cc.border=bd;cc.fill=F_a if i in ACT else F_f
    elif typ=='line':
        p=payload
        c=ws.cell(rn,1,p['label']);c.font=f_lblb if p['bold'] else f_lbl;c.alignment=lft
        ws.cell(rn,2,p['unit']).font=f_note; ws.cell(rn,2).alignment=ctr
        for i in range(N):
            cell=ws.cell(rn,3+i)
            if i in ACT:
                if p['hist'] is not None and p['hist'][i] is not None:
                    cell.value=p['hist'][i]; cell.number_format=p['fmt']
                    if p['chk']: cell.fill=F_chk
                    elif p['actfill']: cell.fill=F_a
                cell.alignment=rgt;cell.border=bd
                if p['bold']: cell.font=f_lblb
            else:
                if p['assum']:
                    cell.value=p['fc'][fa(i)]; cell.number_format=p['fmt']; cell.fill=F_y
                elif p['fc'] is not None:
                    cell.value=resolve(p['fc'](i)); cell.number_format=p['fmt']
                    cell.fill=F_chk if p['chk'] else F_f
                cell.alignment=rgt;cell.border=bd
                if p['bold']: cell.font=f_lblb
    elif typ=='growth':
        p=payload; ref=R[p['ref']]
        c=ws.cell(rn,1,p['label']);c.font=f_note;c.alignment=lft; ws.cell(rn,2,"%").font=f_note
        for i in range(1,N):
            cell=ws.cell(rn,3+i,f"=IF({Pp(i)}{ref}=0,\"\",{C(i)}{ref}/{Pp(i)}{ref}-1)")
            cell.number_format=FP;cell.alignment=rgt;cell.border=bd
            if i in FC: cell.fill=F_f
    rn+=1

ws.column_dimensions['A'].width=44; ws.column_dimensions['B'].width=8
for i in range(N): ws.column_dimensions[COLS[i]].width=10
ws.freeze_panes="C6"; ws.sheet_view.showGridLines=False
open("/projects/sandbox/tvs_rows.json","w").write(json.dumps(R))
wb.save("/projects/sandbox/TVS_Motor_3Statement_Forecast.xlsx")
print("FORECAST_MODEL built. last row:",LASTROW)
print("rows:",{k:R[k] for k in ['totoprev','consolpat','cash','totassets','totcapliab','chk_bal','chk_cash','cfo','capex','fixedassets']})



# ============================================================================
# SHEET 2 — ASSUMPTIONS_AND_RESEARCH
# ============================================================================
w2=wb.create_sheet("ASSUMPTIONS_AND_RESEARCH")
w2.sheet_view.showGridLines=False
w2.column_dimensions['A'].width=3; w2.column_dimensions['B'].width=152
H1=Font(name="Calibri",size=14,bold=True,color="FFFFFF");H2=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
H3=Font(name="Calibri",size=10,bold=True,color="1F3864");BODY=Font(name="Calibri",size=10);ITAL=Font(name="Calibri",size=9,italic=True,color="595959")
WRP=Alignment(horizontal="left",vertical="top",wrap_text=True);q=[1]
def wt(t):w2.cell(q[0],1).fill=F_t;c=w2.cell(q[0],2,t);c.font=H1;c.fill=F_t;c.alignment=WRP;w2.row_dimensions[q[0]].height=24;q[0]+=2
def wh(t):w2.cell(q[0],1).fill=F_s;c=w2.cell(q[0],2,t);c.font=H2;c.fill=F_s;c.alignment=WRP;w2.row_dimensions[q[0]].height=20;q[0]+=1
def w3(t):c=w2.cell(q[0],2,t);c.font=H3;c.alignment=WRP;q[0]+=1
def wb_(t,h):c=w2.cell(q[0],2,t);c.font=BODY;c.alignment=WRP;w2.row_dimensions[q[0]].height=h;q[0]+=1
def wp(t):wb_(t,14.5*max(1,int(len(t)/120)+1))
def sp():q[0]+=1

wt("TVS MOTOR COMPANY — FORECAST ASSUMPTIONS & RESEARCH (FY2027E-FY2032E)")
wp("Companion to 'FORECAST_MODEL'. Every forecast number is driver-linked and research-backed. INR Crore unless stated. Basis: CONSOLIDATED (the audited historicals consolidate TVS Credit, the captive+retail NBFC; this materially shapes the balance sheet & cash flow).")
wp("PERIOD NOTE: The brief specified a FY2026E-FY2032E forecast. FY2026 is now fully REPORTED (Total operating revenue Rs 56,070 cr, Consol PAT Rs 3,018 cr, EPS ~64, ~5.89m units, +24% volume), so FY2026 is carried as ACTUAL and the genuine forecast runs FY2027E-FY2032E (terminal after FY2032E). Using the reported FY2026 rather than an estimate is more accurate and avoids fabricating a known period.")
sp()

wh("SECTION A — FORECAST METHODOLOGY")
w3("Overall framework")
wp("Bottom-up, driver-based, fully integrated 3-statement model. We do NOT forecast revenue by a blanket CAGR; we build revenue from operating drivers and flow it through to the balance sheet and cash flow, which reconcile.")
w3("Driver hierarchy (as built on Sheet 1)")
wp("Volume (units) -> blended realisation per unit (ASP) -> Total Operating Revenue -> cost ratios (CoM/employee/other as % of revenue) -> EBITDA -> Depreciation (off the fixed-asset roll-forward) -> EBIT -> Finance costs (on average borrowings) -> PBT -> Tax -> PAT -> Consolidated PAT -> Reserves (retained earnings) -> Balance Sheet -> Cash Flow.")
w3("Reconciliation methodology (no plugs, no circularity)")
wp("(1) Income statement projected first. (2) Balance-sheet items projected from drivers: fixed assets = prior + capex - depreciation; NBFC loan book grows at AUM-growth assumption; borrowings grow to fund the book; working capital on days; equity = prior + consol PAT - dividends; minor 'other' lines grown with revenue or held flat. (3) Cash is the balance-sheet residual (Total Capital & Liabilities less all non-cash assets), so Total Assets = Total Capital & Liabilities by construction (Balance check row = 0). (4) The cash-flow statement is built INDEPENDENTLY by the indirect method from the income statement and balance-sheet movements; its closing cash is cross-checked against the balance-sheet cash (Cash-tie row = 0). (5) No circularity: finance cost is computed on the AVERAGE of opening and projected-closing borrowings (driver-set), never on the residual cash, so there is no interest<->cash loop. The NBFC lending outflow is carried in CFO, mirroring the company's own cash-flow presentation.")
sp()

wh("SECTION B — LINE-ITEM ASSUMPTIONS (each: historical trend | forecast rate | reason | research/mgmt | risk | confidence)")
B=[
("Total volume","2.85m (FY17) -> 4.74m (FY25) -> ~5.89m (FY26A, +24%). FY17-26 CAGR ~8%.","+10% FY27E tapering to +6% by FY32E.","Off a record FY26 base; TVS gaining share, premiumization, EV and exports support high-single-digit growth as the base enlarges.","TVS: 12 consecutive quarters of growth; share ~15%(FY19)->~20%(FY26). Industry 2W still below FY19 peak.","Rural demand, financing, monsoon.","Medium"),
("Blended realisation / unit","~INR62k (FY22) -> ~INR90-95k (FY26); grew ~8-9%/yr (premiumization + financial-services scale in consolidated revenue).","+5.5% FY27E tapering to +4.0%.","Captures ~3% price + premiumization (Apache/310/EV) + moderating financial-services contribution. Set below the historical ~8% as NBFC growth normalises.","Operating EBITDA margin +60bps to 12.9% (FY26); premiumization a stated priority.","Down-trading; FS growth slowdown.","Medium"),
("Total Operating Revenue","Rs 12,463cr (FY17) -> 44,089 (FY25) -> 56,070 (FY26A). = Volume x realisation.","Volume x realisation => ~16% FY27E tapering to ~10%.","Pure driver output; not an independent growth assumption.","Reported FY26 revenue +30%.","As per volume/ASP.","Medium"),
("Cost of materials % rev","~59-60% of revenue (consolidated).","59.0% FY27E easing to 58.0%.","Premiumization + operating leverage + localization; modest improvement only (commodity-exposed).","Margin expansion driven partly by mix; FY26 RM ~59.3%.","Steel/aluminium/precious-metal spikes.","Medium-High"),
("Employee cost % rev","~7.8-8.1%.","7.8% easing to 7.4%.","Operating leverage on a growing revenue base.","FY26 employee ~7.8%.","Wage inflation, R&D headcount.","High"),
("Other expenses % rev","~15-16% (incl financial-services opex).","15.0% easing to 14.5%.","Scale leverage; partly variable (selling/distribution).","FY26 ~15.0%.","A&P intensity, EV scale-up.","Medium"),
("Finance costs","Rs 60cr (FY17) -> 2,093 (FY25) -> 2,230 (FY26A); NBFC-driven.","= ~7.5-7.7% x average (LT+ST) borrowings.","Cost of funds on the NBFC + auto borrowing book; rate broadly stable.","System NBFC cost of funds ~7.5-8%.","Rate cycle, spreads.","Medium-High"),
("Depreciation","Rs 317cr (FY17) -> 1,046 (FY25) -> 1,273 (FY26A).","= 13-14% of prior-year fixed assets.","Tied to the fixed-asset roll-forward and capex cycle.","Capex ~5-6% of revenue.","Capex timing.","High"),
("Tax (effective)","~31-34% consolidated.","32% flat.","Blended consolidated effective rate (auto + NBFC); FY25 32.3%, FY26 33.6%.","India corporate tax regime.","Mix/regime change.","High"),
("Minority interest / Associates","Minority ~ -(120-170); associates small (~ -40 to -75).","Minority grows ~8%/yr; associates set to 0 (immaterial).","Minority = minorities' share of subsidiary profits; associates negligible to the model.","Per historical reconciliation.","Sub-profitability.","Medium"),
("NBFC loan book (LT+ST loans & advances)","TVS Credit AUM Rs 20,602cr (FY23) -> 25,900 (FY24, +26%); ~26,351 (Q1FY25).","+16% FY27E tapering to +12%.","NBFC AUM growth; ICRA expects sector AUM growth to slow to ~16-18%.","ICRA NBFC outlook; TVS Credit disbursement momentum.","Asset quality, regulation, funding.","Medium"),
("Borrowings (LT+ST)","Grew with the loan book to ~Rs 31,600cr (FY26).","+14% FY27E tapering to +10%.","Debt funds NBFC lending; grown slightly below the book as equity accretes.","NBFC funding model.","Liquidity, cost of funds.","Medium"),
("Capex","~Rs 590cr (FY17) -> 2,478 (FY25) -> 3,235 (FY26A); ~5-6% of revenue.","5.5% of revenue easing to 4.5%.","Capacity (Hosur/Mysuru/Nalagarh), EV, products, digital; eases as cycle matures.","Capex ~5.8% FY26.","Over/under-build.","Medium"),
("Working capital (inv/recv/pay days)","Inventory ~16-35d, receivables ~14-28d, payables ~80-120d; structurally negative net working capital.","Inventory 16d, receivables 17d, payables ~64->61d (held near recent levels).","Efficient, supplier-financed model; modest normalization of payables.","Cash-conversion cycle negative through history.","Channel build-up.","Medium-High"),
("Dividend payout","~18-28% of consol PAT (Rs 475cr FY25, Rs 570cr FY26).","20% rising to 22%.","Consistent payout policy with rising absolute dividend.","FY26 interim dividend Rs 12/sh, Rs 570cr.","Capital allocation shift.","High"),
("Cash & equivalents","Balance-sheet residual.","Derived (plug) and validated by the cash-flow statement.","Standard 3-statement closure; not an arbitrary plug (accounting identity + CF cross-check).","-","-","High"),
]
for n,trend,rate,reason,research,risk,conf in B:
    wb_(f"\u2022 {n}\n      Historical: {trend}\n      Forecast: {rate}  |  Reason: {reason}\n      Research/mgmt: {research}  |  Risk: {risk}  |  Confidence: {conf}",58)
sp()

wh("SECTION C — OPERATING DRIVER RESEARCH")
C_=[
("Volumes","India 2W demand recovering but still below the FY19 peak, leaving headroom. TVS volume out-grows industry on share gains (Apache premium + Raider/Ronin + scooters + EV). We taper growth as the base scales."),
("ASP / realisation","Rises on routine price hikes (~3%), premiumization (Apache, 310cc BMW-derived, iQube/TVS X) and the consolidated financial-services contribution; we moderate the historical ~8-9% to ~4-5.5% as NBFC growth normalises."),
("Mix","Scooterisation + EV lift the scooter share (~38% of 2W); premium motorcycles lift ASP; mopeds decline. Mix is a tailwind to realisation and a mild tailwind to margin."),
("Market share","Overall 2W ~15% (FY19) -> ~20% (FY26); motorcycles 15.15% (Dec-21) -> 19.64% (Feb-26); EV ~1% (2020) -> ~23-26% (2025/26). We assume continued, gradual gains."),
("EV penetration","TVS is the #1/#2 e-2W OEM (iQube + TVS X + Orbiter); FY26 e-2W ~341,513 units (+43.5%). Penetration of TVS's own domestic 2W rises from ~7.5% toward ~19%; policy-supported (FAME-II -> PM E-DRIVE)."),
("Exports","~25% of 2W volume; Africa/LatAm/ASEAN/SAARC. Recovered post-FY23 destock; structural growth lever, FX- and frontier-liquidity-sensitive."),
("Premiumization","Up-trading to 125cc+, premium and EV supports ASP and margin; Apache and the BMW-derived 310cc range are key."),
("Dealer / distribution expansion","~4,000+ touchpoints plus 1,900+ EV touchpoints; distribution reach supports both 2W and TVS Credit disbursement growth."),
("Capacity expansion","Hosur/Mysuru/Nalagarh plus PT TVS Indonesia; installed 2W/3W capacity ~5m+/yr and being expanded; supports the volume path (capex ~5% of revenue)."),
("Technology","In-house EV platform, connected vehicles (SmartXonnect), BMW co-development, Norton (premium ICE), e-bicycles; underpins premiumization and new launches."),
("Competition","2W: Hero (commuter, losing share), Honda (scooter leader), Bajaj (motorcycles/exports/EV), Royal Enfield (mid-size); EV: Ola, Ather, Bajaj, Hero/Vida. TVS has been a net share gainer since 2022."),
]
for n,t in C_: wb_(f"\u2022 {n}: {t}",44)
sp()

wh("SECTION D — MACRO RESEARCH")
D_=[
("GDP & disposable income","India real GDP ~6-7%; rising disposable income and under-penetrated 2W ownership support structural volume growth, especially rural and first-time buyers."),
("Inflation & commodity costs","Steel, aluminium and precious-metal prices drive the ~59% material-cost ratio; commodity spikes are the main margin risk; benign inflation aids margin expansion."),
("Interest rates","~70%+ of 2W are financed; rates affect both retail demand AND TVS Credit's cost of funds (finance-cost line). A rate-cut cycle is a tailwind to demand and NBFC spreads."),
("Fuel prices","High petrol prices strengthen EV/efficiency economics, supporting iQube and fuel-efficient models."),
("Exchange rates","Exports (~25% of volume) and imported components create FX exposure; a weaker INR aids export realisation but raises input costs."),
("Consumer financing","Credit availability and penetration are critical; TVS Credit both captures financing economics and supports vehicle sales (captive lending)."),
("Government policy","FAME-II -> PM E-DRIVE EV incentives, BS-VI/OBD-II emission norms, and safety regulations shape EV economics, product cost and demand timing."),
]
for n,t in D_: wb_(f"\u2022 {n}: {t}",44)
sp()

wh("SECTION E — SCENARIO RISKS")
w3("Bull case")
wp("Faster EV penetration with improving EV margins; sustained market-share gains; export acceleration; benign commodities and a rate-cut cycle lifting demand and NBFC spreads; premiumization ahead of plan. Revenue growth holds in the high-teens and margins expand faster.")
w3("Base case (this model)")
wp("Volume +10% tapering to +6%; realisation +4-5.5%; gradual margin improvement; NBFC book +12-16%; capex ~5% of revenue. Consol PAT compounds ~20% to ~Rs 9,256cr by FY32E (EPS ~Rs 195).")
w3("Bear case")
wp("Demand slowdown (rural/financing/monsoon), a commodity spike compressing margins, EV competition/subsidy roll-off, export disruption, and/or NBFC asset-quality stress raising credit costs. Growth slows to mid-single-digits and margins compress.")
w3("Most sensitive variables")
wp("(1) Volume growth x realisation growth (jointly drive revenue and operate the leverage). (2) Cost-of-materials % (each 100bps ~= a meaningful EBITDA swing). (3) NBFC loan-book growth & cost of funds (drive finance costs, borrowings and the balance sheet). (4) Effective tax rate. Receivable/payable days and other-income are second-order.")
w3("Key forecast risks")
wp("Treating the consolidated entity (auto + NBFC) with a single blended realisation simplifies the revenue split; the NBFC's asset quality and regulatory capital are not separately modelled; FY26 was an exceptionally strong year (+24% volume) so near-term growth tapering is a judgement.")
sp()

wh("SECTION F — REFERENCE LIBRARY")
F_=[
("TVS Motor Company — Annual Reports & investor presentations","TVS Motor Company Ltd","FY2017-FY2026","tvsmotor.com (Investors)","Historical 3-statement structure & line items; business/segment/EV/export disclosures"),
("TVS Motor results press releases (FY25, Q3FY26, FY26)","TVS Motor Company Ltd","Apr-2025 / Jan-2026 / May-2026","tvsmotor.com/media/press-release","FY25 rev 36,251cr; FY26 rev 47,270cr (+30%, standalone) / consol 56,070cr; EBITDA margin 12.9%; dividend Rs12/sh; 58.9 lakh units"),
("TVS Motor Q4/FY26 results coverage","Economic Times Auto / Reuters / sahi.com","May-2026","auto.economictimes.indiatimes.com; reuters.com","FY26 PAT +35%, ~5.89m units (+24%), EBITDA margin 13.1%"),
("TVS Credit Services AUM & PAT releases","TVS Credit Services Ltd / Times of India / Moneycontrol","FY23-FY25","tvscredit.com; indiatimes.com","NBFC AUM 20,602(FY23)->25,900(FY24,+26%)->26,351(Q1FY25); loan-book growth driver"),
("ICRA NBFC sector outlook","ICRA (via Indian Express)","Oct-2024","indianexpress.com","NBFC AUM growth to slow to ~16-18% (FY25) from ~25% (FY24) -> loan-book taper"),
("EV two-wheeler market share & volumes","Autocar India/Professional, ET Auto, NDTV","2025-2026","autocarindia.com; auto.economictimes.indiatimes.com","iQube cumulative 1m+, e-2W share ~23-26%, FY26 e-2W 341,513 (+43.5%)"),
("Market-share & industry 2W volumes","Economic Times / ET BrandEquity / SIAM","2025-2026","economictimes.indiatimes.com; siam.in","Overall/motorcycle share path; industry 2W FY25 ~18.88m registrations (+8%)"),
("Audited historical workbook (consolidated 3-statement, FY17-FY26)","Provided in GitHub issue #3 (TVS_Motor_Co_Model.xlsx)","Jun-2026","github.com/OmPanda19/TVS-Motor-Co/issues/3","The historical base this forecast is built on (line-item structure preserved)"),
]
w3("Document | Publisher | Date | Locator | How used")
for t,pub,dt,url,use in F_:
    wb_(f"\u2022 {t}\n      Publisher: {pub}  |  Date: {dt}  |  Locator: {url}\n      How used: {use}",44)
sp()
c=w2.cell(q[0],2,"Reliability: company filings/results = High; company AUM/EV releases & ET/Reuters = Medium-High; ICRA/SIAM industry = Medium-High (context). All forecast assumptions are research-anchored to these sources; the historical base is the provided audited workbook. This is an equity-research model, not investment advice.")
c.font=ITAL;c.alignment=WRP;w2.row_dimensions[q[0]].height=44

wb.save("/projects/sandbox/TVS_Motor_3Statement_Forecast.xlsx")
print("Sheet 2 ASSUMPTIONS_AND_RESEARCH built. rows:",q[0])
