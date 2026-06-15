# -*- coding: utf-8 -*-
"""TVS Motor — supporting documentation (2 sheets) for the EXISTING (updated) model.
Anchored EXACTLY to TVS_Motor_Co_Model_Copy.xlsx: BUY, blended TP Rs3,971 (+19.8%).
Sheet 1: Detailed Assumptions & Research Support. Sheet 2: Investment Thesis.
No model numbers changed - this documents/justifies the existing valuation."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
wb=openpyxl.Workbook()
NAVY="1F3864";BLUE="2E5496";LTB="D6E0F0";YEL="FFF2CC";GRN="E2EFDA"
Ft=PatternFill("solid",fgColor=NAVY);Fs=PatternFill("solid",fgColor=BLUE);Fss=PatternFill("solid",fgColor=LTB);Fy=PatternFill("solid",fgColor=YEL)
thin=Side(style="thin",color="BFBFBF");bd=Border(left=thin,right=thin,top=thin,bottom=thin)
wrp=Alignment(horizontal="left",vertical="top",wrap_text=True);ctr=Alignment("center",vertical="center",wrap_text=True)
ws=wb.active; ws.title="Detailed Assumptions & Research"; ws.sheet_view.showGridLines=False
for c,w in {'A':22,'B':13,'C':22,'D':40,'E':30,'F':30,'G':34,'H':10,'I':22}.items(): ws.column_dimensions[c].width=w
r=[1]
def title(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=14,bold=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;ws.row_dimensions[r[0]].height=24;r[0]+=1
def subt(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=8,italic=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;ws.row_dimensions[r[0]].height=26;r[0]+=1
def section(t):
    ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
    c=ws.cell(r[0],1,t);c.font=Font(name="Calibri",size=10,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=wrp;r[0]+=1
def hdr():
    for j,h in enumerate(["Assumption","Model value","Historical trend","Research & industry evidence","Management commentary","Govt policy / competitive benchmark","Why reasonable & valuation impact","Conf.","Source - Date"]):
        c=ws.cell(r[0],1+j,h);c.font=Font(name="Calibri",size=8,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=ctr;c.border=bd
    r[0]+=1
def A(name,mv,ht,res,mgmt,pol,why,conf,src):
    for j,v in enumerate([name,mv,ht,res,mgmt,pol,why,conf,src]):
        c=ws.cell(r[0],1+j,v);c.font=Font(name="Calibri",size=8.5,bold=(j==0));c.alignment=wrp;c.border=bd
    ws.row_dimensions[r[0]].height=72;r[0]+=1
title("TVS MOTOR COMPANY - DETAILED ASSUMPTIONS & RESEARCH SUPPORT")
subt("Documents & justifies the EXISTING model (TVS_Motor_Co_Model_Copy.xlsx) - numbers UNCHANGED. Model verdict: BUY; blended TP Rs3,971 (+19.8% vs Rs3,315). DCF Rs3,102 (WACC 12.7%, g 7%); Relative Rs4,615 (38x FY27E EPS); SOTP Rs3,982. Currency INR Crore; FY ends 31 Mar; market data ~12-Jun-2026. Basis: consolidated incl. TVS Credit NBFC.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx")
print("setup done")


section("A. VOLUME & MARKET-SHARE DRIVERS"); hdr()
A("Total volume growth","FY27E +10% tapering to +6% by FY32E (FY26A +24.2% to 5.89m units)","2.85m (FY17) -> 4.74m (FY25) -> 5.89m (FY26A); FY17-26 CAGR ~8%","India 2W industry ~18.9m FY25 registrations (+8%), still below FY19 peak; under-penetration leaves headroom","Mgmt: record FY26 (+24% volume, +30% revenue); 12 straight quarters of growth","SIAM/FADA; TVS gaining share vs Hero/Bajaj","High-single-digit off a record base is conservative (not extrapolating +24%); volume is the top driver of revenue -> highest sensitivity","Medium-High","TVS FY26 PR; SIAM via ET - Apr/May 2026")
A("Domestic volume growth","FY27E +10% -> +5% by FY32E","Domestic ~74-75% of mix; share ~15% (FY19) -> ~20% (FY26)","Premiumisation + new launches broaden funnel; ~70%+ financed","Mgmt: market-share gains across commuter & premium","Hero/Bajaj losing share since 2022","Share-gain-led; consistent with proven momentum","Medium","ET BrandEquity (share 15.15->19.64%) - Feb 2026")
A("Export volume growth / mix","FY27E +16% -> +9%; export mix rising 26% -> 30%","Exports ~25% of volume historically; strong post-FY23 recovery","Africa/LatAm/ASEAN/SAARC; India a 2W export hub","Mgmt flagged Middle-East tension as near-term export risk","Bajaj the export benchmark; TVS scaling","Structural growth lever; FX-exposed; drives the rising export mix","Medium","TVS monthly PRs; Reuters - May 2026")
A("EV (iQube) penetration & growth","Penetration of TVS dom 2W 7.5% -> 19%; EV vol +44% -> +15%","e-2W share 1% (2020) -> ~23-26% (2025/26); FY26 e-2W 341,513 (+43.5%)","e-2W ~6-9% of industry 2W & rising; iQube cumulative >1m","Mgmt: #1 e-2W OEM ambition; TVS X/Orbiter","Ola/Ather/Bajaj/Hero; PM E-DRIVE subsidy","High base tapers; key swing factor (subsidy roll-off risk - PM E-DRIVE e-2W only to Jul-2026)","Medium-Low","ET Auto; Autocar; PM E-DRIVE - 2025-26")
A("Overall 2W domestic market share","20.5% (FY27E) rising to 23.5% (FY32E)","~15% (FY19) -> ~18% (FY24) -> ~20% (FY26)","Consistent share gains as Hero/Bajaj cede ground","Mgmt: distribution + product cadence driving share","TVS #3/#4 gaining; Hero losing","Gradual gains consistent with FY19-26 trajectory","Medium","ET Auto - Feb/Mar 2026")
A("Premiumization (>125cc/premium mix)","30% (FY26) rising to 36% (FY32E)","Apache/310/EV up-mix lifting realisation","Premium (>125cc) out-growing mass commuter","Mgmt: premiumisation a stated priority","Royal Enfield/Triumph premium pull","Supports ASP & margin; underpins realisation growth","Medium","TVS commentary; industry - 2026")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("A done")


section("B. ASP, REVENUE, MARGINS, COSTS & TAX"); hdr()
A("Blended realisation / price increase","Avg price increase 3% p.a.; blended realisation derived","Realisation ~Rs42k (FY17) -> ~Rs80k (FY26); ~7% CAGR","~3% price + premiumisation (Apache/310/EV) + mix","Mgmt: premiumisation priority","Premium 2W mix rising industry-wide","Modest 3% price + mix; conservative vs ~7% historical realisation CAGR","Medium","TVS realisation history - 2026")
A("Revenue (consolidated)","FY26A Rs47,270cr -> FY27E Rs54,857cr -> FY32E Rs98,130cr","Rs12,463cr (FY17) -> 44,089 (FY25) -> 47,270 (FY26A)","= volume x realisation (driver output)","Mgmt: record FY26 revenue +30%","Hero/Bajaj/Eicher scale comparison","Driver-consistent; not an independent growth input","Medium","TVS FY26 PR; model Forecast sheet")
A("EBITDA & margin","FY27E EBITDA Rs8,937cr; margin ~16% (consol); auto-only ~13-15%","Standalone EBITDA margin 10.7% (FY22) -> 12.9% (FY26, +60bps)","Operating leverage + premiumisation; consol inflated by NBFC interest income","Mgmt (Q4FY26): margin 12.9%/13.1%, +60bps","Eicher ~25%; Bajaj ~20%; Hero ~14%","Margin expansion is a core value driver of the BUY; auto ~13-15% defensible","Medium-High","TVS FY26 results; Reuters/quartr - May 2026")
A("Raw material cost % of revenue","~59% (modest easing)","~59-60% historically","Premiumisation + leverage + localisation; commodity-exposed","Mgmt: cost programmes + mix","Sector RM ratios similar","Each 100bps materially moves EBITDA; conservative improvement","Medium-High","TVS standalone P&L FY22-26")
A("Tax rate","25% (concessional regime)","Reported effective ~31-34% (FY25 32.3%)","India concessional corporate rate ~25.17% (Sec 115BAA)","Per filings","Statutory concessional rate","Using the statutory concessional rate (vs higher historical effective) lifts forecast PAT/EPS - a key swing into the BUY; defensible if TVS opts into 115BAA","Medium","Income-tax Act 115BAA; TVS filings")
A("EPS trajectory","FY26 Rs76 -> FY27E Rs121 (+60%) -> FY32E Rs255","EPS Rs13 (FY17) -> Rs64-76 (FY25-26)","Revenue growth + margin + 25% tax -> strong PAT step-up","Mgmt: record profits FY26","Drives the 38x relative target","FY27E EPS Rs121.45 is the relative-valuation base; the +60% step (incl. tax/mix) is the most aggressive single assumption - flagged","Medium","Model Forecast sheet")
A("Depreciation","~Rs955-1,223cr FY27E-FY32E","Rs317cr (FY17) -> 1,273 (FY26A)","Tied to fixed-asset roll-forward & capex","Mgmt: capacity + EV + product investment","Sector-norm intensity","Mechanically linked; low subjectivity","High","TVS filings; Screener")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("B done")


section("C. WORKING CAPITAL, CAPEX & BALANCE SHEET"); hdr()
A("Working-capital change","Modest positive cash release/drag (Rs181-896cr/yr)","Inventory ~33d, receivables ~14d, payables ~103d (FY25): negative cash-conversion cycle","Strong supplier financing; lean inventory","Mgmt: efficient WC management","TVS payables among longest in sector","Negative-to-low WC supports FCFF; small swing","Medium-High","Screener ratios; model")
A("Capex","~Rs1,371-1,864cr/yr (FY27E-FY32E)","~Rs590cr (FY17) -> 3,235 (FY26A); ~5-6% of sales","Capacity (Hosur/Mysuru/Nalagarh), EV, products","Mgmt: capacity & EV investment ongoing","Sector capex ~5-7% in growth phases","Funds the volume path; FCFF after capex still strong","Medium","TVS cash-flow statements - FY26")
A("Net cash / (debt) - DCF bridge","Auto net cash ~Rs3,164cr (added in DCF & SOTP)","Consol gross debt ~Rs31,624cr is mostly NBFC funding (matched by loan book)","NBFC borrowings netted against loan book; finance cost treated as captive-finance opex","n/a","Standard for auto + captive-finance groups","Avoids the NBFC distortion; auto is near-debt-free","Medium-High","TVS balance sheet; model treatment")
A("Dividend payout","20% of consol PAT","~18-28% historically (Rs570cr FY26)","Consistent payout, rising absolute dividend","Mgmt: interim dividend Rs12/sh FY26","Peers 20-40%","Conservative; retains capital for growth/EV/Norton","High","TVS FY26 PR")
section("D. DCF / WACC & TERMINAL VALUE  (drives DCF = Rs3,102)"); hdr()
A("Risk-free rate","6.80%","India 10Y G-sec ~6.84-6.91% (Mar/Jun-2026)","On-the-run 10Y G-sec; matches INR DCF","RBI rate-cycle context (easing bias)","Sovereign benchmark","Current, market-based; slightly below spot, consistent with an easing bias","High","ET bond market; FRED/Macrotrends - Jun 2026")
A("Equity risk premium","6.50%","India ERP (Damodaran) ~6-7%; multi-method 6-11%","Country-adjusted ERP; lower end of the credible India range","n/a","Standard for India large-caps","6.5% is defensible (lower end) for a liquid large-cap; raises DCF vs a 7.5% ERP - sensitivity in WACC table","Medium","Damodaran 2025/26; Raju India ERP")
A("Beta","0.95","Indian 2W/auto betas ~0.9-1.0 (Eicher 1Y 0.95)","Cyclical consumer-discretionary + captive NBFC","n/a","Hero/Bajaj NSE betas ~0.8-1.0","Sector-consistent; Ke = 6.8% + 0.95x6.5% = 13.0%","Medium","TradingView/exchange; Damodaran - 2026")
A("WACC","12.7%","Ke 13.0%; pre-tax Kd 8.6%, tax 25% -> after-tax 6.4%; weights 96/4","NBFC debt excluded (matched by loan book); auto near-equity-funded","n/a","India auto DCFs ~12-14%","Auto-appropriate; lower ERP/tax give 12.7% (vs ~13-14% on higher inputs) - directly lifts DCF; sensitivity 11.0-14.0%","High","Calculated (DCF sheet)")
A("Terminal growth","7.0%","~3% real + ~4% inflation","Below India nominal GDP (~10-11%); premium-2W category leader; implied exit FCFF mult high (TV = 76% of EV)","n/a","Mature-franchise terminal","7% nominal is at the upper end for a 2W leader; defensible vs nominal GDP but TV-heavy - the key DCF sensitivity (see WACC x g table)","Medium","RBI/GDP; industry maturity")
A("DCF value / share","Rs3,101.61 (intrinsic)","FCFF FY27E-FY32E + terminal; EV Rs144,194cr + net cash Rs3,164cr","Conservative anchor (~-6% vs price); TV = 76.3% of EV","n/a","Reflects 12.7% WACC / 7% g","The disciplined floor in the blend (30% weight); below price but above bear cases","Medium","DCF sheet (model)")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("C+D done")


section("E. RELATIVE VALUATION  (drives Relative = Rs4,615)"); hdr()
A("Peer set","Hero, Bajaj, Eicher (TVS subject)","TTM P/E: Hero 17.4x, Bajaj 25.9x, Eicher 37.7x, TVS 54.0x","Closest Indian listed 2W/auto comps; Ola/Ather excluded (loss-making)","n/a","Direct domestic competitors","Clean Indian peer set; no global peers (different geography/structure)","High","NSE/BSE; Dhan/StockAnalysis - Jun 2026")
A("FY27E EPS (relative base)","Rs121.45 (FY28E Rs145.26)","FY26 EPS ~Rs76","Forecast consol PAT / 47.51cr shares","Mgmt: record profits","Drives the target-price application","The relative TP is most sensitive to this EPS (which embeds 25% tax & +60% PAT step) - flagged as aggressive","Medium","Model Forecast/Relative sheets")
A("Target P/E multiple","38x FY27E EPS -> Rs4,615 (base; bear 32x=Rs3,886, bull 44x=Rs5,344)","Peer median ~25.9x; TVS trades ~54x TTM","Premium to peers for best-in-class growth (FY26 +24%), #1 EV (~25% share), ~31% ROE","n/a","Eicher 37.7x; Bajaj 25.9x; Hero 17.4x","Premium to peer median, DISCOUNT to TVS' own ~54x (partial mean-reversion); the largest blend weight (40%)","Medium","Peer multiples - Jun 2026")
A("EV/EBITDA (reference only)","22x FY27E EBITDA -> Rs4,205 (ref)","TVS ~18.3x; Bajaj 26.9x; Eicher 30.6x","Shown for reference; NOT in the target (consol EBITDA NBFC-distorted)","n/a","Premium peers 27-31x","De-emphasised; P/E is the relative driver","Medium","Relative sheet")
section("F. SOTP COMPONENTS  (drives SOTP = Rs3,982) & BLENDED VERDICT"); hdr()
A("Auto core (mobility)","EV/EBITDA 23.815x on ~Rs6,949cr auto EBITDA -> EV ~Rs1.65 lakh cr","Auto standalone EBITDA margin ~13-14.7% (FY26); rev Rs47,270cr","Premium for growth/EV leadership; between Bajaj (26.9x) & below Eicher (30.6x)","Mgmt: premiumisation + EV #1","Eicher ~30x; Bajaj ~27x EV/EBITDA","~88% of SOTP; 23.8x is a full premium multiple - the main SOTP swing","Medium","Summary sheet; peer EV/EBITDA - 2026")
A("TVS Credit (NBFC)","P/B 3.5x x ~Rs5,500cr book x 80.7% stake -> Rs15,535cr","AUM ~Rs26,000cr; PAT growth ~20-29%; high ROE","NBFCs valued on book; TVS owns 80.69%","Mgmt: TVS Credit profitable, fast-growing","Bajaj Finance/Chola trade ~3-5x P/B (high-ROE)","3.5x P/B is appropriate for a high-growth, high-ROE captive NBFC; correct method (not FCFF)","Medium-High","CNBC-TV18 (80.69%); TVS Credit PRs - 2024-25")
A("Other subs / investments","~Rs5,000cr (intl, Norton, e-mobility)","International (PT TVS Indonesia), Norton, SEMG","Carried near book/strategic value","Mgmt: international + EV-ecosystem build-out","Norton ~Rs1,500cr strategic","Small SOTP line; conservatively held near book","Low-Medium","TVS annual report - FY25")
A("SOTP target / share","Rs3,981.94 (= equity Rs1.89 lakh cr / 47.51cr)","Auto EV + TVS Credit + other + net cash","Crystallises NBFC + premium auto value the earnings multiple under-counts","n/a","Standard SOTP build","Above price; supports the BUY alongside relative","Medium","Summary sheet")
A("BLENDED TARGET & RECOMMENDATION","Rs3,971 (DCF 30% / Relative 40% / SOTP 30%); +19.8% -> BUY","Current ~Rs3,315","DCF Rs3,102; Relative Rs4,615; SOTP Rs3,982; Street ~Rs4,100","Mgmt execution strong; multiple re-rating thesis","Street Buy/Accumulate (CLSA/Goldman/MOFSL/Nomura ~Rs3,950-4,267)","BUY is driven by relative + SOTP (premium multiples + NBFC value); DCF the conservative floor; in line with Street","Medium","Cover/Summary sheets; Street TPs - 2026")
ws.merge_cells(start_row=r[0],start_column=1,end_row=r[0],end_column=9)
c=ws.cell(r[0],1,"All values document the EXISTING (updated) model UNCHANGED. The BUY rests most on (i) the 38x relative multiple on a strong FY27E EPS (Rs121, embedding 25% tax & a +60% PAT step) and (ii) a full-premium SOTP (auto 23.8x EV/EBITDA, NBFC 3.5x P/B). These are defensible but optimistic; the DCF (Rs3,102, ~-6% vs price) is the conservative check. Sources corroborated across filings, exchange data, SIAM/industry, policy & macro. Not investment advice.")
c.font=Font(name="Calibri",size=8,italic=True,color="808080");c.alignment=wrp;ws.row_dimensions[r[0]].height=46
ws.freeze_panes="A4"
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("SHEET 1 DONE rows",r[0])


# ===================== SHEET 2: INVESTMENT THESIS (matches BUY / Rs3,971) =====================
it=wb.create_sheet("Investment Thesis"); it.sheet_view.showGridLines=False
it.column_dimensions['A'].width=3; it.column_dimensions['B'].width=160
t=[1]
def TT(x):
    it.cell(t[0],1).fill=Ft;c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=15,bold=True,color="FFFFFF");c.fill=Ft;c.alignment=wrp;it.row_dimensions[t[0]].height=26;t[0]+=1
def TH(x):
    it.cell(t[0],1).fill=Fs;c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=11,bold=True,color="FFFFFF");c.fill=Fs;c.alignment=wrp;it.row_dimensions[t[0]].height=18;t[0]+=1
def T3(x):c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=10,bold=True,color="1F3864");c.alignment=wrp;t[0]+=1
def TB(x):c=it.cell(t[0],2,x);c.font=Font(name="Calibri",size=10);c.alignment=wrp;it.row_dimensions[t[0]].height=14.5*max(1,int(len(x)/116)+1);t[0]+=1
def KV(k,v):
    c=it.cell(t[0],2,k+":  "+v);c.font=Font(name="Calibri",size=10,bold=True);c.alignment=wrp;t[0]+=1
def TS():t[0]+=1
TT("TVS MOTOR COMPANY - INVESTMENT THESIS")
TH("HEADLINE (matches the model: Cover & Summary sheets)")
KV("Recommendation","BUY")
KV("Blended Target Price","Rs 3,971  (DCF 30% / Relative 40% / SOTP 30%)")
KV("Current Price (12-Jun-2026)","Rs 3,315")
KV("Upside","+19.8%")
KV("Method outputs","DCF Rs3,102 (WACC 12.7%, g 7%) | Relative Rs4,615 (38x FY27E EPS Rs121) | SOTP Rs3,982")
KV("Scenario range","Bear ~Rs3,886 (32x) | Base Rs3,971 | Bull ~Rs5,344 (44x); Street ~Rs4,100")
KV("Ticker / Sector","NSE: TVSMOTOR | BSE: 532343 | Two-Wheelers & 3W")
TS()
TH("1. EXECUTIVE SUMMARY")
TB("We rate TVS Motor BUY with a blended target of Rs3,971 (~20% upside to Rs3,315). TVS is the structural share-gainer of Indian two-wheelers: record FY26 (5.89m units, +24%; revenue Rs47,270cr, +30%; operating EBITDA margin 12.9%, +60bps), overall 2W share up from ~15% (FY19) to ~20%, and category-leading electric-2W position (iQube, ~25% share). The investment case rests on continued share gains, mix-led margin expansion and a re-rating of the parts the market under-counts. Our valuation triangulates a conservative DCF (Rs3,102; WACC 12.7%, terminal 7%), a relative value of Rs4,615 (38x FY27E EPS of Rs121, a premium to the ~26x peer median but a discount to TVS's own ~54x), and an SOTP of Rs3,982 that explicitly capitalises TVS Credit (P/B 3.5x x 80.7%) and the premium auto franchise (23.8x EV/EBITDA). At ~20% upside and in line with Street (~Rs4,100), the risk/reward is attractive for a best-in-class compounder.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("thesis1")


TH("2. THREE CORE INVESTMENT PILLARS")
T3("Pillar 1 - Structural share-gainer with a widening moat")
TB("TVS has added ~500bps of overall 2W share since FY19 (to ~20%) and lifted motorcycle share from 15.15% to 19.64% (Dec-21 to Feb-26) while Hero and Bajaj ceded ground. A full-spectrum portfolio (Apache, Raider/Ronin, Jupiter/Ntorq, XL100, iQube, King 3W), ~4,000+ touchpoints and the BMW-derived 310cc platform underpin durable gains - justifying the 38x target P/E and 23.8x auto EV/EBITDA in the model.")
T3("Pillar 2 - EV leadership + premiumisation + exports drive earnings and margin")
TB("iQube made TVS the #1/#2 e-2W OEM (~25% share; FY26 e-2W 341,513, +43.5%); premiumisation (mix to 36%) and a ~25-30%-of-volume export engine drive the model's revenue (Rs47,270cr -> Rs98,130cr by FY32E) and margin path (auto ~13-15%), producing the +60% FY27E EPS step (to Rs121) that anchors the relative valuation.")
T3("Pillar 3 - SOTP optionality the earnings multiple under-counts (TVS Credit + Norton)")
TB("TVS Credit (~80.7% owned, AUM ~Rs26,000cr, ~20-29% PAT growth) is valued at 3.5x P/B (~Rs15,535cr) - the correct NBFC method; Norton/other strategic stakes add ~Rs5,000cr. The SOTP (Rs3,982) crystallises this value, which a blended P/E on consolidated earnings (depressed by NBFC funding cost and EV/Norton investment) does not fully reflect.")
TS()
TH("3. FIVE KEY CATALYSTS")
TB("1) Volume/share prints beating the model's tapering growth (sustained out-performance vs Hero/Bajaj).")
TB("2) Auto-only EBITDA margin pushing above ~13-15% on premiumisation + operating leverage.")
TB("3) EV inflection - iQube/TVS X/Orbiter scaling profitably even as PM E-DRIVE support tapers (e-2W incentives to Jul-2026).")
TB("4) Export re-acceleration (Africa/LatAm/ASEAN) beyond the ~25% mix, easing the Middle-East drag.")
TB("5) TVS Credit value crystallisation (stake-up/IPO optionality) and evidence the Norton J-curve is turning.")
TS()
TH("4. THREE KEY RISKS")
TB("A) Valuation/multiple risk: the BUY relies on a 38x relative multiple and a full-premium SOTP (auto 23.8x, NBFC 3.5x); if growth or sentiment fades, multiples de-rate and the DCF (Rs3,102, ~-6% vs price) becomes the gravity.")
TB("B) Earnings-assumption risk: FY27E EPS of Rs121 embeds a 25% tax rate and a +60% PAT step - any shortfall (higher tax, slower margin, weaker volume) directly lowers the relative target.")
TB("C) Demand/EV/commodity risk: 2W cyclicality (rural, monsoon, financing), EV competition and subsidy normalisation, and ~59% material-cost exposure to commodities.")
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("thesis2")


TH("5. DETAILED INVESTMENT THESIS")
TB("TVS Motor has earned a premium. Over FY19-FY26 it moved from the #4 domestic player to a relentless share-gainer (~20% overall 2W share), built India's leading electric-scooter franchise (iQube, ~25% e-2W share; FY26 e-2W 341,513, +43.5%), and delivered a record FY26 (5.89m units, +24%; revenue Rs47,270cr, +30%; operating EBITDA margin 12.9%, +60bps). The model carries this momentum forward at a deliberately tapering pace - volume +10% in FY27E easing to +6% by FY32E, export mix rising to 30%, premiumisation to 36% - to revenue of ~Rs98,130cr and FY32E EPS of ~Rs255.")
TB("The BUY is built bottom-up across three methods. The DCF is the conservative anchor: with India's 10Y G-sec at ~6.8%, an ERP of 6.5% and beta 0.95, cost of equity is ~13.0% and WACC ~12.7% (the NBFC's funding debt is netted against its loan book so it does not distort the discount rate); at 7% terminal growth - below India's ~10-11% nominal GDP - the FY27E-FY32E free cash flows discount to Rs3,102/share, ~6% below the current price. This is intentionally the floor in the blend.")
TB("Relative valuation does the heavy lifting. Against clean Indian peers (Hero ~17x, Bajaj ~26x, Eicher ~38x; TVS ~54x trailing), a 38x multiple on FY27E EPS of Rs121 yields Rs4,615 - a premium to the ~26x peer median, justified by TVS's category-leading growth, #1 EV position and ~31% ROE, yet a clear discount to TVS's own ~54x. The SOTP (Rs3,982) then crystallises value the consolidated earnings multiple under-counts: the premium auto/mobility franchise at 23.8x EV/EBITDA (~Rs1.65 lakh cr), TVS Credit at 3.5x book on TVS's ~80.7% stake (~Rs15,535cr - the appropriate method for a high-ROE NBFC that does not fit FCFF), plus other strategic stakes and auto net cash.")
TB("Triangulating (DCF 30% / Relative 40% / SOTP 30%) gives Rs3,971, ~20% above the current Rs3,315 - hence BUY, broadly in line with sell-side consensus (~Rs3,950-4,267). The thesis on why the market is mispricing the stock is that, on a blended P/E of consolidated earnings, the market under-appreciates (i) the forward earnings step as premiumisation, EV scale and a 25% tax structure lift PAT, and (ii) the separable value of TVS Credit and the optionality in Norton/exports - both of which the SOTP makes explicit. The valuation is reasonable because each method is independently grounded: a conservative DCF (below price), a relative multiple at a discount to TVS's own history, and an SOTP on defensible peer multiples.")
TB("Expected return profile: base case ~+20% (to Rs3,971); bull case ~+61% (to ~Rs5,344 at 44x); bear case ~-6% to +17% (DCF Rs3,102 to 32x-relative Rs3,886). The skew is favourable - limited downside to a DCF floor near the current price against ~20-60% upside if growth and the SOTP re-rating play out. The main watch-items are the aggressiveness of the FY27E EPS step and the full-premium multiples; we would trim conviction if margin or volume disappoints.")
TS()
TH("6. INSTITUTIONAL INVESTMENT CONCLUSION")
TB("We rate TVS Motor BUY, target Rs3,971 (~20% upside). TVS is a best-in-class, share-gaining, EV-leading franchise with genuine separable value in TVS Credit and optionality in Norton and exports. The model credits this through a premium-but-defensible 38x relative multiple, a full-premium SOTP, and a conservative DCF floor - blending to a target ~20% above the current price and in line with consensus. The principal risks are valuation-led: the case leans on premium multiples and a strong FY27E earnings step, so execution on volume, margin and the EV/NBFC value crystallisation is what converts the upside. On a 12-month view the risk/reward is attractive, and we are buyers at current levels.")
TS()
c=it.cell(t[0],2,"Prepared as supporting documentation for the existing (updated) model - numbers UNCHANGED; this thesis matches the model's Cover/Summary verdict (BUY, Rs3,971). Evidence/sources on 'Detailed Assumptions & Research'. Not investment advice; update live price/yields before use.")
c.font=Font(name="Calibri",size=9,italic=True,color="595959");c.alignment=wrp;it.row_dimensions[t[0]].height=30
wb.save("/projects/sandbox/TVS_Motor_Documentation.xlsx"); print("SHEET 2 DONE. Sheets:",wb.sheetnames)
