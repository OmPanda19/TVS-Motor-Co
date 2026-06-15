# -*- coding: utf-8 -*-
"""TVS Motor — supporting documentation (2 sheets) for the EXISTING valuation model.
Sheet 1: Detailed Assumptions & Research Support. Sheet 2: Investment Thesis.
No model numbers changed; this only documents/justifies the existing model."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb=openpyxl.Workbook()
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";YEL="FFF2CC";GRN="E2EFDA"
Ft=PatternFill("solid",fgColor=NAVY);Fs=PatternFill("solid",fgColor=BLUE);Fss=PatternFill("solid",fgColor=LTB);Fy=PatternFill("solid",fgColor=YEL)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
wrp=Alignment(horizontal="left",vertical="top",wrap_text=True);ctr=Alignment("center",vertical="center",wrap_text=True)

ws=wb.active; ws.title="Detailed Assumptions & Research"; ws.sheet_view.showGridLines=False
widths={'A':22,'B':12,'C':22,'D':40,'E':30,'F':30,'G':34,'H':10,'I':22}
for c,w in widths.items(): ws.column_dimensions[c].width=w
r=[1]
def title(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=14,bold=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;ws.row_dimensions[r[0]].height=24;r[0]+=1
def subt(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=8,italic=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;r[0]+=1
def section(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=10,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=wrp;r[0]+=1
def hdr():
    for j,h in enumerate(["Assumption","Model value","Historical trend","Research & industry evidence","Management commentary","Govt policy / competitive benchmark","Why reasonable & valuation impact","Conf.","Source - Date"]):
        c=ws.cell(r[0],1+j,h);c.font=Font(name="Calibri",size=8,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=ctr;c.border=bd
    r[0]+=1
def A(name,mv,ht,res,mgmt,pol,why,conf,src):
    vals=[name,mv,ht,res,mgmt,pol,why,conf,src]
    for j,v in enumerate(vals):
        c=ws.cell(r[0],1+j,v);c.font=Font(name="Calibri",size=8.5,bold=(j==0));c.alignment=wrp;c.border=bd
    ws.row_dimensions[r[0]].height=70;r[0]+=1

title("TVS MOTOR COMPANY - DETAILED ASSUMPTIONS & RESEARCH SUPPORT")
subt("Documentation of the EXISTING model (numbers unchanged). Currency INR Crore unless stated; FY ends 31 Mar; market data ~Jun-2026. Model basis: CONSOLIDATED (incl. TVS Credit NBFC). Recommendation per model: REDUCE / Fully Valued, blended TP ~Rs 2,934 (-11% vs ~Rs 3,312).")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx")
print("sheet1 setup done, row",r[0])


section("A. VOLUME & MARKET-SHARE DRIVERS"); hdr()
A("Total volume growth","FY27E +10% tapering to +6% by FY32E","2.85m (FY17) -> 4.74m (FY25) -> 5.89m (FY26A, +24%); FY17-26 CAGR ~8%","India 2W industry still below FY19 peak (~18.9m FY25 registrations, +8%); structural under-penetration leaves headroom","Mgmt: 12 consecutive quarters of growth to FY25; record FY26 (+24% volume, +30% revenue)","SIAM/FADA industry trend; TVS gaining share vs Hero/Bajaj","High-single-digit off a record base is defensible (NOT extrapolating +24%); revenue is the top of the driver tree -> highest valuation sensitivity","Medium","TVS FY26 PR; SIAM via ET - Apr/May 2026")
A("Domestic volume growth","FY27E +8% tapering to +5%","Domestic ~75% of volume; share ~15% (FY19) -> ~20% (FY26)","Premiumisation + new launches broaden funnel; financing penetration ~70%+","Mgmt highlights market-share gains across commuter & premium","Hero (commuter leader) & Bajaj losing share since 2022","Modest, share-gain-led; reasonable given proven momentum","Medium","ET BrandEquity (share 15.15%->19.64%) - Feb 2026")
A("Export volume growth / mix","~25% of 2W volume; export mix rising to ~30%","Exports ~25% of volume; strong post-FY23 destock recovery","Africa/LatAm/ASEAN/SAARC demand; India a 2W export hub","Mgmt flagged Middle-East tension as a near-term export risk","Bajaj is the export benchmark; TVS scaling","Structural growth lever, FX-exposed; kept below aspirational mix","Medium","TVS monthly PRs; Reuters - May 2026")
A("Motorcycle growth & share","Embedded in total; motorcycle share ~19.6%","Apache/Raider/Ronin driving premium-commuter share gains","Premium (>125cc) out-growing mass commuter","Mgmt: Apache & premium franchise key to mix","Hero ~ commuter, Royal Enfield mid-size; TVS straddles","Share gains + premiumisation support ASP and margin","Medium","ET BrandEquity - Feb 2026")
A("Scooter growth & mix","Scooters ~38% of 2W (incl. EV)","Scooters ~1.81m FY25; scooterisation + EV tailwind","Jupiter/Ntorq strength; most EVs are scooters","Mgmt: scooter portfolio a growth engine","Honda scooter leader; TVS #2","Mix tailwind to realisation; supports the ASP assumption","Medium-High","NDTV/industry - May 2025")
A("EV (iQube) penetration & growth","EV penetration of TVS domestic 2W rises ~7.5% -> ~19%; FY27E +44% tapering","e-2W share 1% (2020) -> ~23-26% (2025/26); FY26 e-2W 341,513 (+43.5%)","e-2W ~6-9% of industry 2W and rising; iQube cumulative >1m","Mgmt: #1 e-2W OEM ambition; new TVS X/Orbiter","Ola/Ather/Bajaj/Hero compete; PM E-DRIVE subsidy","High base tapers; key swing factor (subsidy roll-off risk)","Medium-Low","ET Auto (FY26 e-2W); Autocar - Apr 2026")
A("Overall 2W domestic market share","~20% rising toward ~23%","~15% (FY19) -> ~18% (FY24) -> ~20% (FY26)","Consistent share gains as Hero/Bajaj cede ground","Mgmt: distribution + product cadence driving share","Hero ~ losing share; #3/#4 player TVS gaining","Gradual gains; consistent with FY19-26 trajectory","Medium","ET Auto - Feb/Mar 2026")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("vol rows done, row",r[0])


section("B. ASP, REVENUE, MARGINS & COSTS"); hdr()
A("Blended realisation growth","FY27E +5.5% tapering to +4.0%","Realisation ~Rs62k (FY22) -> ~Rs90-95k (FY26); ~8-9% CAGR","Price hikes ~3% + premiumisation (Apache/310/EV) + financial-services scale in consolidated revenue","Mgmt: premiumisation a stated priority","Premium 2W mix rising industry-wide","Set BELOW the ~8-9% historical CAGR as NBFC growth normalises - conservative; drives revenue with volume","Medium","TVS realisation history; mgmt commentary - 2026")
A("Revenue (consolidated)","FY26A Rs56,070cr -> FY32E Rs116,397cr","Rs12,463cr (FY17) -> 44,089 (FY25) -> 56,070 (FY26A)","= Volume x realisation; not an independent growth input","Mgmt: record FY26 revenue +30%","Hero/Bajaj/Eicher comparison on scale","Pure driver output; reconciles to volume & ASP assumptions","Medium","TVS FY26 PR - May 2026")
A("Raw material cost % of revenue","59.0% easing to 58.0%","~59-60% of revenue (consolidated)","Premiumisation + operating leverage + localisation; commodity-exposed (steel/aluminium/precious metals)","Mgmt: cost programmes + mix aiding margin","Sector RM ratios broadly similar","Modest improvement only (commodity risk); each 100bps materially moves EBITDA","Medium-High","TVS standalone P&L FY22-26 (filings)")
A("Employee cost % of revenue","7.8% easing to 7.4%","~7.8-8.1% historically","Operating leverage on a growing revenue base","Mgmt: scale leverage","In line with auto-OEM norms","Defensible operating-leverage assumption","High","TVS standalone P&L - filings")
A("A&P / other expenses % of revenue","Other opex 15.0% easing to 14.5%","~15-16% (incl A&P, selling, distribution, financial-services opex)","Scale leverage; partly variable","Mgmt: brand investment continues (Apache, EV, Norton ramp)","Peers run similar opex ratios","Modest leverage; A&P not separately disclosed so grouped","Medium","TVS standalone P&L - filings")
A("EBITDA margin","Consolidated builds to ~16-18% (forecast); auto-only ~13%","Standalone EBITDA margin 10.7% (FY22) -> 12.9% (FY26, +60bps)","Operating leverage + premiumisation; consolidated inflated by TVS Credit interest income","Mgmt (Q4FY26): EBITDA margin 12.9%/13.1%, +60bps; operating leverage 'working'","Eicher ~25% (premium); Bajaj ~20%; Hero ~14%","Auto-only ~13% is the right operating read; consolidated EBITDA NOT a clean auto metric (flagged)","Medium-High","TVS FY26 results; Reuters/quartr - May 2026")
A("Depreciation","~13-14% of prior-year fixed assets","Rs317cr (FY17) -> 1,046 (FY25) -> 1,273 (FY26A)","Tied to fixed-asset roll-forward & capex cycle","Mgmt: capacity + EV + new-product investment","Capital intensity ~ sector norm","Mechanically linked to capex; low subjectivity","High","TVS filings; Screener")
A("Tax rate (effective)","32%","Consolidated effective ~31-34% (FY25 32.3%, FY26 33.6%)","Blended auto + NBFC rate","Per filings","India corporate tax regime","Consistent with reported effective rate","High","TVS filings - FY25/FY26")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("margin rows done, row",r[0])


section("C. WORKING CAPITAL, CAPEX & BALANCE SHEET"); hdr()
A("Inventory days","16 days","~16-35 days historically (33 FY25)","Lean, build-to-demand; supplier-financed model","Mgmt: efficient working-capital management","Auto-OEM norm ~25-40 days","Near recent levels; small drag on OCF","Medium-High","TVS filings; Screener ratios")
A("Receivable days","17 days","~14-28 days (14 FY25)","Mostly cash/financed retail; low channel receivables","Per filings","Sector ~15-30 days","Conservative, near recent","High","Screener ratios - FY25")
A("Payable days","64 days easing to 61","~80-120 days historically (103 FY25)","Strong supplier financing -> negative cash-conversion cycle","Per filings","TVS payables among the longest in sector","Modest normalisation; structurally negative NWC retained","Medium","Screener ratios - FY25")
A("Capex (% of sales)","5.5% easing to 4.5%","~Rs590cr (FY17) -> 2,478 (FY25) -> 3,235 (FY26A); ~5-6% of sales","Capacity (Hosur/Mysuru/Nalagarh), EV, products, digital","Mgmt: capacity & EV investment ongoing","Sector capex ~5-7% in growth phases","Elevated near-term, easing as cycle matures","Medium","TVS cash-flow statements - FY26")
A("NBFC loan book growth (TVS Credit)","FY27E +16% tapering to +12%","TVS Credit AUM Rs20,602cr (FY23) -> 25,900 (FY24,+26%) -> ~26,351 (Q1FY25)","NBFC AUM growth; ICRA expects sector AUM growth to slow to ~16-18%","Mgmt: TVS Credit a growth & cross-sell engine","Captive + retail NBFC; ~80.69% owned","Drives consolidated borrowings & finance cost; tapering vs prior +26%","Medium","TVS Credit PRs; ICRA - 2024-25")
A("Borrowings growth / debt","FY27E +14% tapering to +10%","Consolidated borrowings ~Rs31,624cr (FY26); mostly NBFC funding","Debt funds the NBFC lending book (matched asset), NOT auto leverage","Mgmt: NBFC funding model","NBFC capital-structure norm","Grown slightly below the loan book as equity accretes; auto is near-debt-free","Medium","TVS balance sheet - FY26")
A("Cash","Balance-sheet residual; cross-checked by cash-flow","Cash & FDs ~Rs4,501cr (FY26A)","Standard 3-statement closure (cash = plug, validated by CF)","n/a","n/a","Not an arbitrary plug: accounting identity + independent CF tie (=0)","High","Model reconciliation (PR #4)")
A("Cost of debt (pre-tax)","8.0%","Consolidated finance cost / avg borrowings ~7-8%","Current INR corporate funding cost","Per filings","System NBFC cost of funds ~7.5-8%","Reasonable vs funding market; after-tax 5.4%","Medium-High","TVS filings; market - 2026")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("WC rows done, row",r[0])


section("D. DCF / WACC & TERMINAL VALUE"); hdr()
A("Risk-free rate","6.90%","India 10Y G-sec ~6.91% (early-Jun-2026); ~6.84% Mar-2026","On-the-run 10Y G-sec; matches an INR DCF","RBI rate cycle context","Sovereign benchmark","Current, market-based; sensitivity 6.5-7.0%","High","ET bond market; FRED/Macrotrends - Jun 2026")
A("Beta","0.95","Indian 2W/auto sector betas ~0.9-1.0 (Eicher 1Y 0.95)","Cyclical consumer-discretionary with captive NBFC","n/a","Hero/Bajaj NSE betas ~0.8-1.0","Sector-consistent; sensitivity 0.85-1.05","Medium","TradingView/exchange betas; Damodaran - 2026")
A("Equity risk premium","7.50%","India ERP (Damodaran): mature ERP ~4.3% + India CRP ~3.2%","Forward-looking, country-adjusted; multi-method India ERP 6-11%","n/a","Standard for India valuations","Defensible mid-range; sensitivity in WACC table","Medium-High","Damodaran 2025/26; Raju India ERP study")
A("WACC","13.6%","= 0.95x14.0% Ke + 0.05x5.4% after-tax Kd; auto (ex-NBFC) capital structure 95/5","NBFC borrowings excluded (matched by loan book) to avoid distorting WACC","n/a","India auto DCFs ~12-14%","Auto-appropriate; high INR Rf structurally lifts it; sensitivity 12.0-14.5%","High","Calculated (DCF sheet)")
A("Terminal growth","6.0%","~2% real + ~4% inflation","Below India nominal GDP (~10-11%) for a mature 2W franchise; implied exit FCFF mult ~14x","n/a","Standard mature-franchise terminal","Conservative vs nominal GDP & explicit-period growth; sensitivity 5.0-7.0%","High","RBI/GDP; industry maturity")
A("Net debt treatment (DCF)","Auto net cash ~Rs3,164cr","Consolidated gross debt Rs31,624cr less cash less NBFC loan book (matched)","NBFC funding netted against its loan book; finance cost treated as captive-finance opex","n/a","Standard for auto + captive-finance groups","Avoids the NBFC distortion that would otherwise crush equity value","Medium-High","TVS balance sheet; model treatment")
A("DCF target price","~Rs1,539 (intrinsic, conservative)","FCFF on FY27E-FY32E + terminal","Reverse-DCF: current price implies WACC ~10.5-11% / longer high-growth runway","n/a","Reflects high INR risk-free discipline","Flags TVS as expensive on pure intrinsic basis","Medium","DCF sheet (model)")
section("E. RELATIVE VALUATION"); hdr()
A("Peer set","Hero, Bajaj, Eicher (TVS subject)","TTM P/E: Hero 16.8x, Bajaj 26.7x, Eicher 35.2x, TVS 52x","Closest Indian listed 2W/auto comps; Ola/Ather excluded (loss-making, negative EBITDA)","n/a","Direct domestic competitors","Clean, comparable Indian peer set; no global peers (different geography/structure)","High","NSE/BSE; Dhan/StockAnalysis - Jun 2026")
A("Target P/E multiple","38x FY27E EPS -> ~Rs3,458","Peer median ~27x; TVS trades ~49-52x TTM","Premium to peers for best-in-class growth (FY26 +24%), #1 EV (~25% share), ~31% ROE","n/a","Eicher 35x; Bajaj 27x; Hero 17x","Premium to peer median, discount to TVS's own ~49x (partial mean-reversion); EV/EBITDA de-emphasised (NBFC-distorted)","Medium","Peer multiples - Jun 2026")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("DCF/rel rows done, row",r[0])


section("F. SOTP COMPONENTS"); hdr()
A("Auto core (mobility)","EV/EBITDA ~20x on ~Rs6,949cr auto EBITDA -> ~Rs1.39 lakh cr EV","Auto standalone EBITDA margin ~13-14.7% (FY26); rev Rs47,270cr","Premium to mass-2W peers for growth/ROE; below Eicher (~22x) and TVS' own blended","Mgmt: premiumisation + EV leadership","Eicher ~20-22x; Bajaj ~17x EV/EBITDA","Core value driver; ~85-90% of TVS SOTP","Medium","Model SOTP; peer EV/EBITDA - 2026")
A("TVS Credit (NBFC)","P/B 2.5x x ~Rs5,500cr book x 80.69% stake","AUM ~Rs26,000cr; PAT growing ~20-29%; ROE high","NBFCs valued on book; TVS owns 80.69% (raised from 80.53% in Jun-2024)","Mgmt: TVS Credit a profitable, fast-growing arm","Quality NBFCs trade ~2-4x P/B","P/B is the correct NBFC method (not FCFF); stake-adjusted","Medium-High","CNBC-TV18 (80.69%); TVS Credit PRs - 2024-25")
A("Norton Motorcycles","Base ~GBP130m ~ Rs1,495cr (~Rs31/share, ~1% of TVS)","Acquired 2020 GBP16m; >GBP200m invested; FY24 turnover GBP3.9m; loss-making","Strategic/optionality asset; new range (Manx/Atlas) launches 2026; 8,000-unit Solihull capacity","Mgmt: 'Resurgence' strategy; India entry 2026","Triumph/Ducati premium comps; KTM distress a caution","Valued below invested capital (J-curve) but above zero (brand+facility+funded range); small SOTP line","Medium-Low","Companies House; TVS PRs; EICMA 2025")
A("Other subs / investments","~Rs5,000cr (intl, e-bicycle/SEMG, associates)","International (PT TVS Indonesia, etc.), e-mobility stakes","Carried near book/strategic value","Mgmt: international + EV-ecosystem build-out","n/a","Small SOTP line; conservatively held near book","Low-Medium","TVS annual report - FY25")
A("Net cash / debt (SOTP bridge)","Auto net cash ~Rs3,164cr added","Matched-NBFC debt excluded; auto near-debt-free","Consistent with DCF net-debt treatment","n/a","Standard SOTP bridge","Avoids double-counting NBFC funding","Medium-High","Model treatment")
A("Blended target & recommendation","Rs ~2,934 (DCF 25% / Relative 40% / SOTP 35%); -11% -> REDUCE","Current ~Rs3,312 (range ~Rs3,300-3,700)","DCF ~Rs1,539; Relative ~Rs3,458; SOTP ~Rs3,331; Street ~Rs3,950-4,267 (bull)","Mgmt execution strong; debate is price not quality","Street Buy/Accumulate (CLSA/Goldman/MOFSL/Nomura)","Evidence-led 'fully valued'; below Street on disciplined intrinsic view","Medium","Model summary; Street TPs - 2026")
# render note row
ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
c=ws.cell(r[0],1,"All values document the EXISTING model (unchanged). Sources corroborated across company filings, exchange/aggregator data, SIAM/industry and primary macro sources. Confidence reflects disclosure quality & forecast horizon. Update live price/yields before use. Not investment advice.")
c.font=Font(name="Calibri",size=8,italic=True,color="808080");c.alignment=wrp;ws.row_dimensions[r[0]].height=26
ws.freeze_panes="A4"
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("SHEET 1 DONE, rows",r[0])


# ============================================================ SHEET 2: INVESTMENT THESIS
it=wb.create_sheet("Investment Thesis"); it.sheet_view.showGridLines=False
it.column_dimensions['A'].width=3; it.column_dimensions['B'].width=160
t=[1]
def TT(x):
    it.cell(t[0],1).fill=Ft;c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=15,bold=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;it.row_dimensions[t[0]].height=26;t[0]+=1
def TH(x):
    it.cell(t[0],1).fill=Fs;c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=11,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=wrp;it.row_dimensions[t[0]].height=18;t[0]+=1
def T3(x):c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=10,bold=True,color="1F3864");c.alignment=wrp;t[0]+=1
def TB(x):c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=10);c.alignment=wrp;it.row_dimensions[t[0]].height=14.5*max(1,int(len(x)/118)+1);t[0]+=1
def TS():t[0]+=1
def KV(k,v):
    c=it.cell(t[0],2,k+":  "+v);c.font=Font(name="Calibri",size=10,bold=True);c.alignment=wrp;t[0]+=1

TT("TVS MOTOR COMPANY - INVESTMENT THESIS")
TH("HEADLINE (reflects existing model outputs)")
KV("Recommendation","REDUCE / Fully Valued")
KV("Blended Target Price","Rs ~2,934 (DCF 25% / Relative 40% / SOTP 35%)")
KV("Current Price (~Jun-2026)","Rs ~3,312")
KV("Implied Return","~ -11% (downside)")
KV("Scenario range","Bear ~Rs1,540 (DCF) | Base ~Rs2,934 | Bull ~Rs3,950-4,267 (Street)")
KV("Ticker / Sector","NSE: TVSMOTOR | BSE: 532343 | Two-Wheelers & 3W")
TS()
TH("1. EXECUTIVE SUMMARY")
TB("TVS Motor is among the highest-quality franchises in Indian autos: record FY26 (volume +24% to 5.89m units, revenue +30% to Rs47,270cr, operating EBITDA margin 12.9%), consistent two-wheeler market-share gains (~15% FY19 to ~20% FY26), category-leading electric-2W position (iQube, ~25% share), a growing captive NBFC (TVS Credit, ~80.7% owned) and option value in premium (Norton) and exports. The debate is not quality - it is price. On the existing model, a disciplined FCFF DCF (WACC 13.6%, terminal 6%) yields ~Rs1,539, while relative (38x FY27E EPS) and SOTP cluster ~Rs3,330-3,460, i.e. near today's price. The blended target of ~Rs2,934 implies ~11% downside, so we rate the stock REDUCE / Fully Valued. We sit deliberately below sell-side consensus (~Rs3,950-4,267) on a more conservative growth path and a higher intrinsic discount rate. We would turn constructive on a pullback or evidence of faster, margin-accretive scaling.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("thesis part1, row",t[0])


TH("2. THREE CORE INVESTMENT PILLARS")
T3("Pillar 1 - A structural share-gainer with a widening moat (supports the premium, not the price)")
TB("TVS has gained ~500bps of overall 2W share since FY19 (to ~20%) and lifted motorcycle share from 15.15% to 19.64% (Dec-21 to Feb-26), while Hero and Bajaj ceded ground. A broad portfolio (Apache premium, Raider/Ronin, Jupiter/Ntorq scooters, XL100 moped, iQube EV, King 3W) plus a ~4,000+ touchpoint network and the BMW-derived 310cc platform underpin durable share. This quality is real and justifies a premium multiple - but in the model it is already capitalised in the 38x target P/E and the ~20x auto EV/EBITDA.")
T3("Pillar 2 - EV leadership + premiumisation + exports drive a credible mix-led margin path")
TB("iQube made TVS the #1/#2 e-2W OEM (~25% share; FY26 e-2W 341,513, +43.5%); premiumisation (Apache, 310cc, EV) and a ~25%-of-volume export engine support the model's blended-realisation growth (~4-5.5%) and the gradual EBITDA-margin build (auto ~13%, +60bps in FY26). These are the operating levers behind the forecast - and the upside if execution outruns our conservative assumptions.")
T3("Pillar 3 - Optionality from TVS Credit and Norton, captured in SOTP")
TB("TVS Credit (~80.7% owned, AUM ~Rs26,000cr, ~20-29% PAT growth) is valued on P/B (~2.5x) - the correct NBFC method, since it does not fit FCFF. Norton (100% owned, >GBP200m invested, new range launching 2026) is a small strategic/optionality line (~Rs1,495cr base, ~1% of value). SOTP makes these explicit; together they are why SOTP (~Rs3,331) sits above the pure auto DCF.")
TS()
TH("3. FIVE KEY CATALYSTS")
TB("1) Volume/share prints - sustained monthly out-performance vs Hero/Bajaj that beats the model's tapering growth.")
TB("2) EBITDA-margin expansion - auto-only margin pushing above ~13% on premiumisation + operating leverage (each +100bps is a material EBITDA swing).")
TB("3) EV inflection - iQube/TVS X/Orbiter scaling profitably as PM E-DRIVE support tapers (e-2W incentives only to Jul-2026).")
TB("4) Export recovery - international volumes re-accelerating (Africa/LatAm/ASEAN) beyond the ~25% mix, easing the Middle-East-tension drag flagged by management.")
TB("5) Capital-allocation clarity - TVS Credit value crystallisation and evidence the Norton/SEMG J-curve is turning, addressing the sell-side's capital-allocation concern.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("thesis part2, row",t[0])


TH("4. THREE KEY RISKS (to our REDUCE view, i.e. upside risks, and downside risks)")
TB("A) Valuation re-rating risk (to our call): if the market continues to award premium multiples to a best-in-class compounder, the stock can stay rich or rise toward Street TPs (~Rs4,100) - our REDUCE underperforms. The reverse-DCF shows the market is discounting ~10.5-11% WACC / a longer high-growth runway than we assume.")
TB("B) Demand & competition risk (downside): 2W cyclicality (rural income, monsoon, financing, fuel) and intensifying competition (Hero/Bajaj/Honda in ICE; Ola/Ather/Bajaj/Hero in EV) could compress volume and margin together.")
TB("C) EV-subsidy & capital-allocation risk: PM E-DRIVE e-2W incentives run only to Jul-2026; roll-off plus EV-margin dilution and continued Norton/SEMG losses are flagged by analysts as a drag.")
TS()
TH("5. DETAILED INVESTMENT THESIS")
TB("TVS Motor is a structurally advantaged franchise trading at a full price. Over FY19-FY26 it transformed from the #4 domestic player into a consistent share-gainer (~20% overall 2W share), built India's leading electric-scooter position (iQube, ~25% e-2W share; FY26 e-2W 341,513 units, +43.5%), and delivered a record FY26 (5.89m units, +24%; revenue Rs47,270cr, +30%; operating EBITDA margin 12.9%, +60bps). The investment question is therefore narrow: how much of this excellence is already in the price?")
TB("The existing model answers that with three lenses. First, an intrinsic FCFF DCF: with India's 10Y G-sec at ~6.9%, an equity risk premium of ~7.5% and beta ~0.95, the cost of equity is ~14% and WACC ~13.6%; at a 6% terminal growth (below India's ~10-11% nominal GDP), the explicit FY27E-FY32E free cash flows discount to ~Rs1,539/share. Critically, the model treats the company as a sum of parts: TVS Credit (the NBFC) is valued on P/B (~2.5x) rather than forced through FCFF, and its funding debt is netted against its loan book so it does not distort WACC or net debt - a discipline many naive DCFs miss.")
TB("Second, relative valuation against the only clean Indian peers - Hero (~17x), Bajaj (~27x), Eicher (~35x). TVS trades ~49-52x trailing. Applying a 38x multiple to FY27E EPS - a premium to the ~27x peer median for TVS's superior growth, EV leadership and ~31% ROE, but a discount to its own current multiple - yields ~Rs3,458. (EV/EBITDA is de-emphasised because consolidated EBITDA is inflated by TVS Credit's interest income.)")
TB("Third, SOTP: the auto/mobility core at ~20x EV/EBITDA, TVS Credit at P/B x 80.7% stake, Norton at ~Rs1,495cr (~1% of value; below the >GBP200m invested, reflecting its loss-making J-curve but above zero for brand, the 8,000-unit Solihull facility and the funded 2026 range), plus other subsidiaries and auto net cash - totalling ~Rs3,331/share.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("thesis part3, row",t[0])


TB("Triangulating (DCF 25% / Relative 40% / SOTP 35%) gives a blended target of ~Rs2,934 - roughly 11% below the current ~Rs3,312 - hence REDUCE / Fully Valued. The dispersion is itself the message: intrinsic value (DCF) sits well below the market, while market-based methods (relative, SOTP) sit near it. The stock is priced as a long-duration compounder; our reverse-DCF shows that to justify the current price at 6% terminal growth, the market must be assuming a WACC of only ~10.5-11% - materially below a CAPM build off a ~6.9% Indian risk-free rate - or a far longer high-growth runway than our (deliberately conservative) forecast embeds.")
TB("Why might the market be 'mispricing' the company? In our framework the mispricing is to the UPSIDE: the market extrapolates TVS's exceptional execution (24% FY26 volume growth, relentless share gains, EV leadership) further and at a lower discount rate than a disciplined intrinsic valuation supports. That can persist - quality compounders in India routinely trade above DCF fair value - which is precisely why we frame this as 'fully valued' rather than a high-conviction short. Our valuation is reasonable because every input is evidence-based and conservative: growth tapers off a record base; realisation growth (4-5.5%) sits below the ~8-9% historical CAGR; the WACC reflects today's high Indian risk-free rate; and the NBFC is valued correctly on book. We have not penalised the business - we have simply declined to pay a multiple the cash flows do not yet justify.")
TB("Expected return profile: base case ~-11% (to ~Rs2,934); bull case (premium multiples persist + execution beats, ~Street) ~+19-29% (to ~Rs3,950-4,267); bear case (de-rating toward intrinsic) ~-54% (to ~Rs1,540). The skew is unattractive at the current price: limited base-case upside against a deep intrinsic-value floor risk if growth or multiples disappoint.")
TS()
TH("6. INSTITUTIONAL INVESTMENT CONCLUSION")
TB("We rate TVS Motor REDUCE with a blended target of ~Rs2,934 (~11% downside). This is a valuation call, not a quality call: TVS is a best-in-class, share-gaining, EV-leading franchise with genuine optionality in TVS Credit and Norton - and the model fully credits that quality via premium multiples and an SOTP. But at ~49-52x trailing earnings the stock already discounts sustained, margin-accretive hyper-growth and an implied discount rate well below a disciplined CAPM build. With intrinsic DCF (~Rs1,539) far below market and relative/SOTP only at/near the current price, the risk/reward is unattractive. We would upgrade on (i) a meaningful pullback, (ii) auto-only EBITDA margin durably above ~13%, or (iii) clear evidence the EV and Norton investments are turning cash-accretive. Until then, the bar embedded in the price is simply too high.")
TS()
c=it.cell(t[0],2,"Prepared as supporting documentation for the existing model (numbers unchanged). Reflects the model's own outputs. Evidence/sources on 'Detailed Assumptions & Research'. Not investment advice; update live price/yields before use.")
c.font=Font(name="Calibri",size=9,italic=True,color="595959");c.alignment=wrp;it.row_dimensions[t[0]].height=30
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx")
print("SHEET 2 DONE. Sheets:",wb.sheetnames)
