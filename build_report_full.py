# -*- coding: utf-8 -*-
"""TVS Motor - 30-45pp institutional initiation report (.docx). Model numbers UNCHANGED.
BUY | TP Rs3,971 (+19.8%) | CMP Rs3,315. Excel = single source of truth."""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.table import WD_TABLE_ALIGNMENT as TAL
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
NAVY="1F3864";BLUE="2E5496";LTB="DDEBF7";STEEL="D6E0F0";GOLD="BF9000";CREAM="FFF7E6";GREEN="2E7D32";RED="C00000";GREY="595959";LGREY="F2F2F2";PALE="FBE9D6"
cN=RGBColor(0x1F,0x38,0x64);cW=RGBColor(0xFF,0xFF,0xFF);cG=RGBColor(0x59,0x59,0x59);cGo=RGBColor(0xBF,0x90,0x00);cGr=RGBColor(0x2E,0x7D,0x32);cR=RGBColor(0xC0,0,0)
P="/projects/sandbox/"
doc=Document()
s=doc.styles["Normal"];s.font.name="Calibri";s.font.size=Pt(9.5)
for sec in doc.sections:
    sec.top_margin=Inches(0.5);sec.bottom_margin=Inches(0.5);sec.left_margin=Inches(0.6);sec.right_margin=Inches(0.6)
def shade(el,hexc):
    e=OxmlElement('w:shd');e.set(qn('w:val'),'clear');e.set(qn('w:fill'),hexc);el.append(e)
def ns(p):p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0)
def setw(t,tot=7.3):
    t.autofit=False
    for row in t.rows:
        n=len(row.cells)
        for c in row.cells: c.width=Inches(tot/n)
def H1(text,sub=None):
    t=doc.add_table(rows=1,cols=1);t.alignment=TAL.CENTER;c=t.cell(0,0);shade(c._tc.get_or_add_tcPr(),NAVY)
    p=c.paragraphs[0];ns(p);r=p.add_run(text);r.bold=True;r.font.size=Pt(12.5);r.font.color.rgb=cW
    if sub:
        p2=c.add_paragraph();ns(p2);r2=p2.add_run(sub);r2.italic=True;r2.font.size=Pt(8);r2.font.color.rgb=cW
    setw(t);doc.add_paragraph().paragraph_format.space_after=Pt(2);return t
def H2(text):
    p=doc.add_paragraph();p.paragraph_format.space_before=Pt(6);p.paragraph_format.space_after=Pt(2)
    r=p.add_run(text);r.bold=True;r.font.size=Pt(10.5);r.font.color.rgb=cN
    pr=p._p.get_or_add_pPr();pb=OxmlElement('w:pBdr');bt=OxmlElement('w:bottom')
    bt.set(qn('w:val'),'single');bt.set(qn('w:sz'),'6');bt.set(qn('w:color'),GOLD);bt.set(qn('w:space'),'2');pb.append(bt);pr.append(pb)
def body(text,size=9.3,after=4,bold=False,color=None,align=None):
    p=doc.add_paragraph();p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(after)
    if align:p.alignment=align
    r=p.add_run(text);r.font.size=Pt(size);r.bold=bold
    if color:r.font.color.rgb=color
    return p
def bullet(text,size=9):
    p=doc.add_paragraph(style="List Bullet");p.paragraph_format.space_after=Pt(1);p.paragraph_format.space_before=Pt(0)
    r=p.add_run(text);r.font.size=Pt(size);return p
def callout(title,bodytext,fill=LTB,tc=cN):
    t=doc.add_table(rows=1,cols=1);c=t.cell(0,0);shade(c._tc.get_or_add_tcPr(),fill)
    p=c.paragraphs[0];ns(p);r=p.add_run(title);r.bold=True;r.font.size=Pt(9.3);r.font.color.rgb=tc
    if bodytext:
        p2=c.add_paragraph();ns(p2);r2=p2.add_run(bodytext);r2.font.size=Pt(8.6)
    setw(t);doc.add_paragraph().paragraph_format.space_after=Pt(2);return t
def dtable(headers,rows,fill=NAVY,fz=8.2,widths=None,bold_last=False,tot=7.3):
    t=doc.add_table(rows=1,cols=len(headers));t.style="Table Grid";t.alignment=TAL.CENTER
    for j,h in enumerate(headers):
        c=t.cell(0,j);shade(c._tc.get_or_add_tcPr(),fill);p=c.paragraphs[0];ns(p)
        r=p.add_run(h);r.bold=True;r.font.size=Pt(fz);r.font.color.rgb=cW
        p.alignment=AL.CENTER if j>0 else AL.LEFT
    for ri,row in enumerate(rows):
        cells=t.add_row().cells;last=bold_last and ri==len(rows)-1
        for j,v in enumerate(row):
            p=cells[j].paragraphs[0];ns(p);r=p.add_run(str(v));r.font.size=Pt(fz);r.bold=last
            if j>0:p.alignment=AL.RIGHT
            if last:shade(cells[j]._tc.get_or_add_tcPr(),LGREY)
    if widths:
        for row in t.rows:
            for j,w in enumerate(widths):row.cells[j].width=Inches(w)
    else: setw(t,tot)
    doc.add_paragraph().paragraph_format.space_after=Pt(2);return t
def pic(fn,w=6.9):
    p=doc.add_paragraph();p.alignment=AL.CENTER;p.paragraph_format.space_after=Pt(2)
    p.add_run().add_picture(P+fn,width=Inches(w))
def src(text):
    p=doc.add_paragraph();p.paragraph_format.space_after=Pt(6)
    r=p.add_run("Source: "+text);r.italic=True;r.font.size=Pt(7);r.font.color.rgb=cG
def pb(): doc.add_page_break()
print("helpers ready")


# ===================== COVER PAGE =====================
t=doc.add_table(rows=1,cols=1);c=t.cell(0,0);shade(c._tc.get_or_add_tcPr(),NAVY)
p=c.paragraphs[0];ns(p);r=p.add_run("GLOBAL INVESTMENT RESEARCH");r.bold=True;r.font.size=Pt(10);r.font.color.rgb=cW
p2=c.add_paragraph();ns(p2);r2=p2.add_run("India  |  Automobiles  |  Two-Wheelers & Three-Wheelers");r2.font.size=Pt(8.5);r2.font.color.rgb=cW
setw(t)
for _ in range(3): doc.add_paragraph()
body("INITIATION OF COVERAGE",16,2,True,cGo,AL.CENTER)
body("TVS MOTOR COMPANY LTD",30,2,True,cN,AL.CENTER)
body("NSE: TVSMOTOR   |   BSE: 532343   |   Bloomberg: TVSL IN",10,10,False,cG,AL.CENTER)
# reco band
t=doc.add_table(rows=1,cols=3);t.alignment=TAL.CENTER
data=[("RECOMMENDATION","BUY",cGr),("TARGET PRICE","Rs 3,971",cN),("UPSIDE","+19.8%",cGr)]
for j,(k,v,col) in enumerate(data):
    cc=t.cell(0,j);shade(cc._tc.get_or_add_tcPr(),STEEL);p=cc.paragraphs[0];ns(p);p.alignment=AL.CENTER
    r=p.add_run(k);r.font.size=Pt(8.5);r.font.color.rgb=cG;r.bold=True
    p2=cc.add_paragraph();ns(p2);p2.alignment=AL.CENTER;r2=p2.add_run(v);r2.bold=True;r2.font.size=Pt(18);r2.font.color.rgb=col
setw(t,7.0)
for _ in range(1): doc.add_paragraph()
body("Current Price (12-Jun-2026): Rs 3,315      |      Market Cap: ~Rs 1.57 lakh cr (~US$18.7bn)      |      12-month horizon",9.5,2,False,cN,AL.CENTER)
body("Best-in-class two-wheeler compounder; relative & SOTP re-rating drive ~20% upside",10,10,True,cGo,AL.CENTER)
for _ in range(4): doc.add_paragraph()
body("Equity Research  |  15 June 2026",10,2,True,cN,AL.CENTER)
body("Prepared by: Om Prakash Panda  |  Coverage initiated at BUY",8.5,2,False,cG,AL.CENTER)
body("This report is based on a completed proprietary financial model (single source of truth). Valuation, forecasts and assumptions are unchanged. For institutional discussion only; not investment advice. Prices/market data as of ~12-Jun-2026.",7.5,0,False,cG,AL.CENTER)
pb()
print("cover done")


# ===================== SECTION 1: EXECUTIVE DASHBOARD =====================
H1("1.  EXECUTIVE SUMMARY & INVESTMENT DASHBOARD",
   "BUY | Target Rs3,971 | CMP Rs3,315 | +19.8% | 12-month")
body("We initiate coverage of TVS Motor Company (TVSM) with a BUY rating and a 12-month blended target price of Rs 3,971, implying ~19.8% upside. TVSM is the structural share-gainer of the Indian two-wheeler (2W) industry, the domestic electric-2W leader, and the owner of two under-appreciated assets - TVS Credit (NBFC) and Norton Motorcycles. FY26 was a record year: standalone revenue Rs 47,270 cr (+30% YoY), 5.89m units (+24%), and operating EBITDA margin of 12.9% (+60bps). Our target is the weighted blend of an intrinsic DCF (Rs 3,102), a relative valuation (Rs 4,615) and a sum-of-the-parts (Rs 3,982); it sits broadly in line with sell-side consensus (~Rs 4,100).",9.3,4)
H2("Key metrics at a glance")
dtable(["Metric","FY24","FY25","FY26A","FY27E","FY32E"],[
 ["Total volume (m units)","4.20","4.74","5.89","6.48","9.26"],
 ["Revenue (Rs cr, standalone)","31,776","36,251","47,270","54,857","98,130"],
 ["EBITDA (Rs cr)","3,699","4,672","6,008","8,937","17,852"],
 ["EBITDA margin (%)","11.6","12.9","12.9","16.3","18.2"],
 ["EPS (Rs)","43.8","57.0","76.1","121.4","254.6"],
 ["ROE (%) / ROCE (%)","-","-","30.7 / 22.6","-","-"],
],fz=8.0,widths=[2.4,1.0,1.0,1.0,1.0,0.9])
src("Proprietary model (Historicals & Forecast sheets); TVS Motor results. Note: historicals/forecast on standalone basis; FY27E+ EBITDA reflects model build.")
H2("Valuation snapshot")
pic("ch_football.png",6.7)
src("Proprietary model - DCF, Relative & SOTP sheets.")
body("Three core pillars underpin the BUY:",9.3,2,True,cN)
callout("1. Durable, structural share gainer","Domestic 2W share rose from ~15% (FY19) to ~20% (FY26); motorcycle share from 15.15% (Dec-21) to 19.64% (Feb-26). FY26 volumes (+24%) far outpaced the ~8% industry, i.e. share-led growth.",STEEL)
callout("2. EV + premiumisation + exports compound earnings","#1/#2 e-2W OEM (iQube, ~25% share; FY26 e-2W 341,513, +43.5%). Model EPS rises from Rs76 (FY26) to Rs255 (FY32E) on volume, premiumisation (mix to 36%) and operating leverage.",CREAM,cGo)
callout("3. Hidden value: TVS Credit & Norton","TVS Credit (~80.7% owned, AUM ~Rs26,000cr) valued at 3.5x P/B (~Rs15,535cr) in SOTP; Norton (>GBP200m invested, new range 2026) adds optionality the consolidated P/E under-counts.",STEEL)
pb()
print("sec1 done")


# ===================== SECTION 2: COMPANY OVERVIEW =====================
H1("2.  COMPANY OVERVIEW, BUSINESS MODEL & FRANCHISE")
H2("What TVS does")
body("TVS Motor Company, the flagship of the ~US$10bn TVS group (promoter: Sundaram-Clayton/TVS Holdings), is India's third-largest two-wheeler manufacturer and among the fastest-growing globally. It designs, manufactures and sells motorcycles, scooters, mopeds and three-wheelers, with a presence in 80+ countries. The standalone entity is the 2W/3W OEM (FY26 revenue Rs 47,270 cr); the consolidated group additionally houses TVS Credit (captive + retail NBFC), international subsidiaries (incl. PT TVS Indonesia), Norton Motorcycles (UK), and EV-ecosystem investments.",9.3,4)
H2("Revenue model & streams")
bullet("Vehicle sales (motorcycles, scooters, mopeds, 3W, EVs) - the core; revenue = volume x realisation. Blended realisation rose from ~Rs42k (FY17) to ~Rs80k (FY26).")
bullet("Spares, accessories & services (aftermarket) - higher-margin, annuity-like; not separately disclosed but embedded in 'other operating revenue'.")
bullet("Exports (~25% of 2W volume) across Africa, LatAm, ASEAN and SAARC - FX-geared.")
bullet("Financial services - TVS Credit (consolidated) provides captive financing and a high-ROE earnings stream (AUM ~Rs26,000cr).")
H2("Manufacturing footprint & distribution")
body("Domestic plants at Hosur (Tamil Nadu), Mysuru (Karnataka) and Nalagarh (Himachal Pradesh), plus PT TVS Indonesia for SE Asia. The Hosur plant also builds the BMW G310 platform for BMW Motorrad globally. Distribution spans ~4,000+ domestic touchpoints; an expanding EV touchpoint network supports iQube. A deep vendor ecosystem and ~70%+ financed retail (a large share via TVS Credit) complete the value chain.",9.3,4)
pic("c_histrev.png",5.2)
src("Proprietary model - Historicals; TVS annual reports; SIAM.")
H2("Corporate history - selected milestones")
dtable(["Year","Milestone"],[
 ["1980s-90s","TVS-Suzuki JV; independent operations from 2001 as TVS Motor."],
 ["2016","Begins manufacturing BMW G310 R/GS at Hosur (BMW Motorrad partnership)."],
 ["2020","Launches iQube electric scooter; acquires Norton Motorcycles (UK) for GBP16m."],
 ["2022-24","TVS Credit scales (AUM > Rs20,000cr); EV share leadership; record volumes."],
 ["FY26","Record 5.89m units (+24%), revenue Rs47,270cr (+30%), EBITDA margin 12.9%."],
],fz=8.2,widths=[1.0,6.3])
src("TVS Motor annual reports, press releases; Reuters; Companies House (Norton).")
pb()
print("sec2 done")


# ===================== SECTION 3: SEGMENTS & PRODUCT PORTFOLIO =====================
H1("3.  SEGMENT DEEP-DIVE & PRODUCT PORTFOLIO")
body("TVSM is one of the few Indian OEMs present across the full 2W/3W spectrum - commuter to premium motorcycles, scooters (ICE + EV), the only surviving moped (XL100), and three-wheelers - which diversifies demand cyclicality and supports mix-led realisation gains.",9.3,4)
t=doc.add_table(rows=1,cols=2);t.alignment=TAL.CENTER
cc=t.cell(0,0);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_volmix.png",width=Inches(3.4))
cc=t.cell(0,1);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_ev.png",width=Inches(3.4))
setw(t)
src("Proprietary model - Operating Drivers; SIAM; ET Auto/Autocar (EV share). Volume mix illustrative of FY26 segment split.")
H2("Motorcycles - premiumisation engine")
body("Spans commuter (Radeon, Sport, Star City+) to premium (Apache series; BMW-derived RR 310 / RTR 310). Apache premiumisation and the Raider/Ronin 125-160cc range have driven motorcycle share from 15.15% (Dec-21) to 19.64% (Feb-26). Premiumisation lifts both ASP and gross margin.",9.3,3)
H2("Scooters - scooterisation + EV")
body("Jupiter and Ntorq are core franchises; scooters are ~38% of the 2W mix and structurally gaining as India urbanises. Critically, most EVs are scooters, so EV growth compounds the scooter mix. The model assumes premium/>125cc mix rising from 30% (FY26) to 36% (FY32E).",9.3,3)
H2("Electric two-wheelers - category leadership")
body("The iQube (launched 2020), extended by TVS X and Orbiter, makes TVSM the #1/#2 e-2W OEM with ~25% share; FY26 e-2W volumes were 341,513 (+43.5%) and cumulative iQube sales crossed 1m. The model lifts EV penetration of TVS's own domestic 2W from 7.5% (FY27E) to 19% (FY32E). PM E-DRIVE support (e-2W incentives to Jul-2026) is a tailwind but a roll-off risk.",9.3,3)
H2("Mopeds, three-wheelers & exports")
body("XL100 (the only moped in India) is a niche, rural-utility, declining segment. Three-wheelers (TVS King, incl. EV) are a small but growing contributor. Exports (~25% of 2W volume, rising to ~30% by FY32E in the model) span 80+ countries; recovery in Africa/LatAm/ASEAN is a structural lever, with near-term Middle-East FX/tension a watch-item.",9.3,3)
callout("Read-through","The portfolio breadth + EV leadership + premiumisation is the engine behind the model's revenue path (Rs47,270cr -> Rs98,130cr by FY32E) and EPS step (Rs76 -> Rs255).",STEEL)
pb()
print("sec3 done")


# ===================== SECTION 4: STRATEGIC ASSETS =====================
H1("4.  STRATEGIC ASSETS: TVS CREDIT, NORTON, BMW & EV ECOSYSTEM")
H2("TVS Credit Services (NBFC) - the hidden compounder")
body("TVS Credit (~80.69% owned; raised from 80.53% in Jun-2024) is a captive + retail NBFC with AUM of ~Rs 26,000 cr, growing ~16% with PAT growth of ~20-29%. It both finances TVS vehicle sales (deepening the funnel) and runs a diversified retail-lending book. Because NBFCs are valued on book, the SOTP carries TVS Credit at 3.5x P/B on the stake (~Rs 15,535 cr) - value that a single consolidated P/E dilutes, since the NBFC's funding cost depresses consolidated EBITDA.",9.3,3)
callout("Why it matters for valuation","TVS Credit contributes ~Rs 327/share to the SOTP (Rs 3,982). A future stake-up or value-crystallisation event is a catalyst the market may not fully price.",CREAM,cGo)
H2("Norton Motorcycles - premium-brand optionality")
body("Acquired in Apr-2020 for GBP 16m (from administration; 100% owned), Norton is a 122-year British marque into which TVS has committed >GBP 200m, including a ~8,000-unit Solihull facility. It remains loss-making (FY24 turnover ~GBP 3.9m), but an all-new range (Manx/Manx R V4, Atlas twins) launches in 2026, with India entry planned. In the SOTP, Norton sits within 'other subsidiaries/investments' (~Rs 5,000 cr aggregate) - small today, with long-dated optionality and brand value.",9.3,3)
H2("BMW Motorrad partnership")
body("Since 2016, TVSM manufactures the BMW G310 R / G310 GS at Hosur for BMW Motorrad globally, and co-developed the platform underpinning the Apache RR 310 / RTR 310. The partnership provides premium engineering credibility, export volume and a foothold in the >300cc segment without the full cost of independent development.",9.3,3)
H2("EV strategy & technology roadmap")
bullet("iQube / TVS X / Orbiter cover mass-to-premium e-scooters; in-house EV platform and battery/electronics capability; connected-vehicle stack (SmartXonnect).")
bullet("EV-ecosystem investments and international subsidiaries support a multi-market EV push; Norton/e-bicycle and premium initiatives extend the technology envelope.")
bullet("Capex of ~Rs 1,371-1,864 cr/yr (model, FY27E-FY32E) funds capacity, EV and product development; comfortably internally funded given strong FCF.")
H2("International operations")
body("PT TVS Indonesia anchors SE Asia manufacturing; distribution across 80+ countries. Exports (~25-30% of volume) are a structural growth lever and a source of FX exposure (a weaker INR aids export realisation but raises imported-input costs).",9.3,3)
pb()
print("sec4 done")


# ===================== SECTION 5: INDUSTRY ANALYSIS =====================
H1("5.  INDUSTRY ANALYSIS: INDIAN 2W/3W, PREMIUM, EV & EXPORTS")
body("India is the world's largest two-wheeler market. Domestic 2W demand peaked at ~21.2m units (FY19), troughed during COVID/BS-VI, and recovered to ~18.9m in FY25 (+8% YoY, SIAM) - still below the FY19 peak, implying recovery headroom. Two-wheelers remain India's mass-mobility backbone (low penetration vs developed Asia, ~70%+ financed), with structural drivers in rising incomes, urbanisation, premiumisation and electrification.",9.3,3)
t=doc.add_table(rows=1,cols=2);t.alignment=TAL.CENTER
cc=t.cell(0,0);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_industry.png",width=Inches(3.4))
cc=t.cell(0,1);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_porter.png",width=Inches(3.2))
setw(t)
src("SIAM/FADA; industry reports; analyst framework.")
H2("Structural sub-segments")
bullet("Premium motorcycles: a global premium-motorcycle market of ~US$18.6bn (2025) growing ~7% CAGR; in India, premiumisation (>125cc) out-grows mass commuter - favourable for Apache/310cc.")
bullet("Electric 2W: ~6-9% of industry 2W and rising; policy-supported (FAME-II -> PM E-DRIVE). TVS is #1/#2. EV is a mix-shift opportunity and a competitive battleground (Ola, Ather, Bajaj, Hero).")
bullet("Three-wheelers: recovering passenger + last-mile cargo, rapidly electrifying; Bajaj/Piaggio/Mahindra lead, TVS a small grower.")
bullet("Exports: India is a 2W export hub; demand tied to frontier-market liquidity, financing and FX.")
H2("Porter's Five Forces (TVS lens)")
bullet("Rivalry - HIGH: Hero, Honda, Bajaj, plus EV entrants; intense on price and product cadence.")
bullet("New entrants - MED-HIGH: EV lowered entry barriers (Ola/Ather), though scale, distribution and financing remain moats.")
bullet("Substitutes - MED: public transport, used vehicles, cars at the margin.")
bullet("Buyer power - MED: fragmented retail buyers, but financing and brand reduce price-only switching.")
bullet("Supplier power - MED: concentrated for chips/batteries; broad vendor base for the rest.")
callout("Industry conclusion","A growing, under-penetrated, policy-supported market with intense rivalry. TVS's full-spectrum portfolio, EV leadership and financing arm position it to keep taking share - the core of the bull case.",STEEL)
pb()
print("sec5 done")


# ===================== SECTION 6: MACRO & GOVERNMENT POLICY =====================
H1("6.  MACRO ENVIRONMENT & GOVERNMENT POLICY")
H2("Macro drivers")
dtable(["Macro factor","Channel to TVS","Current read / direction"],[
 ["GDP & disposable income","2W demand, premiumisation","India real GDP ~6-6.5%; rising incomes - supportive"],
 ["Interest rates","Retail financing (~70% financed) + NBFC cost of funds","India 10Y ~6.8-6.9%; easing bias - tailwind to demand & spreads"],
 ["Fuel prices","EV/efficiency economics","Elevated petrol - strengthens EV case (iQube)"],
 ["Commodities (steel/aluminium/precious)","~59% material cost ratio","Key EBITDA swing; benign = margin tailwind"],
 ["FX (INR)","Exports ~25-30%; imported inputs","Weaker INR aids export realisation, raises input cost"],
 ["Rural demand / monsoon","Commuter 2W volumes","Swing factor for entry-segment demand"],
],fz=8.0,widths=[1.9,2.7,2.7])
src("RBI; ET bond market; SIAM; analyst framework.")
H2("Government & regulatory policy")
body("Policy is a material swing factor for the 2W/EV value chain. Key items:",9.3,2)
bullet("PM E-DRIVE (Sep-2024): Rs 10,900 cr outlay (2 years), of which ~Rs 3,679 cr for e-2W/3W; replaced FAME-II (Rs 6,559 cr disbursed, ended Mar-2024). e-2W incentives currently extended to 31-Jul-2026 - a near-term subsidy-cliff risk for EV economics.")
bullet("PLI (Auto & ACC battery): production-linked incentives for advanced auto/EV and cell manufacturing - supports localisation and EV cost-down.")
bullet("Emission & safety: BS-VI (and OBD-II) raised ICE cost/price; ongoing safety/ABS norms add content.")
bullet("Taxation: concessional corporate rate (~25.17%, Sec 115BAA) - the model uses 25%; GST on 2W (28% + cess historically) a perennial rate-cut hope.")
bullet("State EV policies & scrappage: state-level EV incentives and vehicle-scrappage schemes shape demand/replacement.")
pic("c_timeline.png",6.9)
src("Ministry of Heavy Industries (PM E-DRIVE/FAME); PIB; press reports.")
callout("Policy conclusion","Net policy backdrop is supportive (EV incentives, PLI, easing rates), but the PM E-DRIVE e-2W subsidy review (Jul-2026) is the single most-watched policy catalyst/risk for TVS's EV economics.",CREAM,cGo)
pb()
print("sec6 done")


# ===================== SECTION 7: COMPETITIVE LANDSCAPE =====================
H1("7.  COMPETITIVE LANDSCAPE & PEER BENCHMARKING")
body("TVSM competes across the full 2W spectrum and in EVs. In ICE it faces Hero (commuter leader), Honda (scooter leader), Bajaj (motorcycles/exports/EV) and Royal Enfield/Eicher (mid-size premium); in EVs, Ola Electric, Ather, Bajaj and Hero/Vida. TVS has been the consistent share gainer since 2022, while Hero and Bajaj ceded ground.",9.3,3)
t=doc.add_table(rows=1,cols=2);t.alignment=TAL.CENTER
cc=t.cell(0,0);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_position.png",width=Inches(3.5))
cc=t.cell(0,1);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_returns.png",width=Inches(3.3))
setw(t)
src("Proprietary model - Relative sheet; company filings; SIAM.")
H2("Listed-peer comparison (Indian 2W/auto)")
dtable(["Company","Mkt cap (Rs cr)","P/E (x)","EV/EBITDA (x)","ROE (%)","ROCE (%)","Positioning"],[
 ["TVS Motor","157,387","54.0","18.3","30.7","22.6","Full-spectrum; #1 EV; share gainer"],
 ["Hero MotoCorp","99,297","17.4","14.9","24.0","28.7","Commuter scale leader; value"],
 ["Bajaj Auto","281,259","25.9","26.9","27.0","24.9","Motorcycles/exports/EV (Chetak)"],
 ["Eicher Motors","193,940","37.7","30.6","24.4","31.0","Royal Enfield mid-size premium"],
 ["Peer median (ex-TVS)","-","25.9","26.9","-","-","-"],
],fz=7.9,widths=[1.45,1.25,0.8,1.1,0.85,0.85,2.0],bold_last=True)
src("Proprietary model - Relative sheet (NSE/BSE prices ~12-Jun-2026). TVS multiples on reported consolidated metrics.")
H2("Qualitative read")
bullet("TVS trades at the highest P/E (~54x) but the lowest EV/EBITDA among premium peers - reflecting the NBFC-inflated EBITDA base; on growth (FY26 +24%) and ROE (30.7%) it screens best-in-class.")
bullet("EV: TVS and Bajaj lead among legacy OEMs; Ola/Ather are high-growth but loss-making (excluded from the multiple-based peer set).")
bullet("Hero is the cheapest (value) but lowest-growth; Eicher commands the richest EV/EBITDA on ~25% margins; Bajaj sits mid-range with strong exports.")
callout("Competitive conclusion","TVS is the share-and-EV-momentum leader of the group; the BUY assumes this momentum persists and that the market re-rates the parts (NBFC, EV) the blended multiple under-counts.",STEEL)
pb()
print("sec7 done")


# ===================== SECTION 8: FINANCIAL ANALYSIS =====================
H1("8.  FINANCIAL ANALYSIS & FORECAST (per the model)")
body("TVSM has compounded standalone revenue from Rs 12,135 cr (FY17) to Rs 47,270 cr (FY26) - a ~16% CAGR - with EBITDA margin expanding from ~5.8% to 12.9% and PAT from Rs 558 cr to Rs 3,615 cr (EPS Rs 11.8 to Rs 76.1). The model carries this forward to Rs 98,130 cr revenue and Rs 255 EPS by FY32E.",9.3,3)
t=doc.add_table(rows=1,cols=2);t.alignment=TAL.CENTER
cc=t.cell(0,0);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"ch_trajectory.png",width=Inches(3.5))
cc=t.cell(0,1);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_margin.png",width=Inches(3.3))
setw(t)
src("Proprietary model - Historicals & Forecast sheets.")
H2("Income statement summary (Rs cr)")
dtable(["Line item","FY22","FY24","FY26A","FY27E","FY30E","FY32E"],[
 ["Total operating revenue","20,791","31,776","47,270","54,857","79,609","98,130"],
 ["EBITDA","1,855","3,699","6,008","8,937","14,005","17,852"],
 ["EBITDA margin (%)","8.9","11.6","12.9","16.3","17.6","18.2"],
 ["PBT","1,213","2,781","4,903","7,693","12,488","16,127"],
 ["PAT (for the period)","894","2,083","3,615","5,770","9,366","12,095"],
 ["EPS (Rs)","18.8","43.8","76.1","121.4","197.1","254.6"],
],fz=7.9,widths=[2.2,1.0,1.0,1.0,1.0,1.0,0.9])
src("Proprietary model. FY27E+ reflects model build; EBITDA includes consolidated items.")
H2("Balance sheet, returns & cash flow")
bullet("Returns: FY26 ROE ~30.7%, ROCE ~22.6% - top-tier; reflects asset-light, high-asset-turn model.")
bullet("Working capital: structurally negative-to-low (FY26 payables Rs 8,265 cr vs inventory Rs 1,580 cr and receivables Rs 2,087 cr) - long payables fund growth.")
bullet("Cash flow: FY26 CFO Rs 5,730 cr; FCF Rs 3,805 cr; CFO/EBITDA ~1.1x - high cash conversion.")
bullet("Capital structure: standalone near-net-cash (cash Rs 975 cr + investments Rs 11,416 cr NC vs borrowings Rs 3,134 cr); consolidated debt is largely TVS Credit funding (matched by its loan book).")
bullet("Capex: ~Rs 2,013 cr FY26; model ~Rs 1,371-1,864 cr/yr - internally funded.")
callout("Financial read-through","A high-return, cash-generative, low-leverage franchise with a long margin-expansion runway - the qualities that justify a premium multiple, and the backbone of the DCF and SOTP.",STEEL)
pb()
print("sec8 done")


# ===================== SECTION 9: VALUATION =====================
H1("9.  VALUATION: DCF, RELATIVE, SOTP & SENSITIVITY",
   "Blended target Rs3,971 (DCF 30% / Relative 40% / SOTP 30%)")
body("Our 12-month target of Rs 3,971 (+19.8%) is the weighted blend of three independent methods drawn from the model. Each is internally consistent and cross-checked against the Street (~Rs 4,100).",9.3,3)
dtable(["Method","Output (Rs/sh)","Weight","Basis / key inputs"],[
 ["DCF (FCFF, intrinsic)","3,102","30%","WACC 12.7%; terminal g 7%; PV explicit Rs34,130cr + PV terminal Rs1,10,063cr + net cash Rs3,164cr"],
 ["Relative (P/E)","4,615","40%","38x FY27E EPS Rs121.45 (premium to ~26x peer median, discount to TVS' ~54x)"],
 ["Sum-of-the-Parts","3,982","30%","Auto 23.8x EV/EBITDA + TVS Credit 3.5x P/B x 80.7% + other + net cash"],
 ["Blended target price","3,971","100%","+19.8% vs CMP Rs3,315; Street Rs3,950-4,267"],
],fz=8.0,widths=[1.7,1.0,0.7,3.9],bold_last=True)
src("Proprietary model - DCF, Relative, Summary & Cover sheets.")
H2("DCF")
body("FCFF over FY27E-FY32E discounted at a 12.7% WACC (Rf 6.8% + beta 0.95 x ERP 6.5% = Ke 13.0%; after-tax Kd 6.4% at 25% tax; 96/4 equity/debt weights). Terminal growth of 7% (below India's ~10-11% nominal GDP) yields enterprise value of Rs 1,44,194 cr; adding auto net cash of Rs 3,164 cr gives equity of Rs 1,47,358 cr, or Rs 3,102/share. Terminal value is ~76% of EV - the key sensitivity.",9.3,3)
pic("c_dcfbridge.png",5.4)
src("Proprietary model - DCF sheet.")
H2("Relative valuation")
body("Against Indian peers (Hero 17.4x, Bajaj 25.9x, Eicher 37.7x; peer median ~25.9x), a 38x multiple on FY27E EPS of Rs 121.45 gives Rs 4,615 - a premium for TVS's category-leading growth, #1 EV position and ~31% ROE, but a discount to TVS's own ~54x trailing. Bear 32x = Rs 3,886; bull 44x = Rs 5,344. EV/EBITDA is shown for reference only (consolidated EBITDA is NBFC-distorted).",9.3,3)
H2("Sum-of-the-parts")
pic("ch_sotp.png",6.0)
body("Auto/mobility at 23.8x EV/EBITDA on ~Rs 6,949 cr EBITDA (EV ~Rs 1.65 lakh cr) + TVS Credit at 3.5x P/B on the ~80.7% stake (~Rs 15,535 cr) + other subs/Norton (~Rs 5,000 cr) + net cash (Rs 3,164 cr) = equity of Rs 1.89 lakh cr, or Rs 3,982/share. The SOTP crystallises NBFC + premium-auto value the blended P/E under-counts.",9.3,3)
src("Proprietary model - Summary (SOTP) sheet.")
pb()
# sensitivity + bands page
H2("Sensitivity analysis (DCF value/share: WACC x terminal growth)")
pic("c_heat.png",5.6)
src("Proprietary model - DCF Sensitivity table.")
H2("Peer multiple context")
pic("c_peers.png",6.7)
src("Proprietary model - Relative sheet; NSE/BSE ~12-Jun-2026.")
H2("Valuation cross-checks & what the market may be missing")
bullet("Cross-check: blended Rs 3,971 is within the 52-week range (Rs 2,655-3,970) and in line with Street (Rs 3,950-4,267) - not an outlier.")
bullet("EV optionality: a category-leading EV franchise (~25% share) is buried inside a blended consolidated multiple.")
bullet("TVS Credit: ~Rs 327/share of NBFC value (3.5x P/B) diluted within group earnings; crystallisation is upside.")
bullet("Norton & premium: >GBP200m invested, new range 2026 - long-dated optionality not in near-term earnings.")
bullet("Margin runway: continued operating leverage could push margins above the model's path - upside to EPS and the relative target.")
callout("Most sensitive assumptions","Terminal growth & WACC (TV = 76% of DCF EV); the FY27E EPS step to Rs121 (embeds 25% tax & +60% PAT); and SOTP multiples (auto 23.8x, NBFC 3.5x). The DCF (Rs3,102, ~-6% vs CMP) is the conservative floor.",CREAM,cGo)
pb()
print("sec9 done")


# ===================== SECTION 10: EARNINGS DRIVERS =====================
H1("10.  WHAT DRIVES EARNINGS OVER FY27E-FY32E")
body("The model builds bottom-up: volume x realisation -> revenue -> mix/operating leverage -> margin -> EPS. Revenue ~2.1x and EPS ~3.4x over FY26A-FY32E.",9.3,3)
dtable(["Driver","FY27E","FY30E","FY32E","Valuation linkage"],[
 ["Total volume growth","+10%","+7%","+6%","Tapers off record FY26 (+24%); revenue engine"],
 ["Domestic / export vol growth","+10% / +16%","+6% / +11%","+5% / +9%","Share gains + export recovery"],
 ["Export mix","27%","29%","30%","FX-geared realisation"],
 ["EV penetration (own 2W)","7.5%","15%","19%","Mix + optionality (subsidy risk)"],
 [">125cc / premium mix","31%","34%","36%","Lifts ASP & gross margin"],
 ["EBITDA margin (%)","16.3","17.6","18.2","Operating leverage -> EPS"],
 ["EPS (Rs)","121","197","255","Anchors 38x relative target"],
],fz=8.0,widths=[2.3,0.9,0.9,0.9,2.3])
src("Proprietary model - Operating Drivers & Forecast sheets.")
body("Margin-expansion drivers: operating leverage on a growing fixed base, premiumisation/mix, manufacturing efficiency and localisation. The single most aggressive assumption is the FY27E EPS step to Rs 121 (+60% YoY), which embeds a 25% tax rate and strong PAT growth - the key item to monitor.",9.3,3)
callout("Catalysts (12-18m)","(1) monthly volume/share prints beating the model; (2) auto EBITDA margin durably >13%; (3) profitable EV scaling as PM E-DRIVE tapers; (4) export re-acceleration; (5) TVS Credit value crystallisation.",STEEL)
pb()
# ===================== SECTION 11: RISKS & SCENARIOS =====================
H1("11.  RISK ANALYSIS, SCENARIOS & MONITORING")
t=doc.add_table(rows=1,cols=2);t.alignment=TAL.CENTER
cc=t.cell(0,0);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_riskmx.png",width=Inches(3.5))
cc=t.cell(0,1);p=cc.paragraphs[0];p.alignment=AL.CENTER;p.add_run().add_picture(P+"c_scenario.png",width=Inches(3.2))
setw(t)
src("Analyst framework; proprietary model (scenario TPs).")
H2("Key risks")
bullet("Valuation/multiple risk: the BUY leans on a 38x relative multiple and full-premium SOTP (auto 23.8x, NBFC 3.5x); de-rating pulls the price toward the DCF floor (Rs 3,102).")
bullet("Earnings-assumption risk: FY27E EPS of Rs 121 embeds 25% tax and a +60% PAT step; any shortfall lowers the relative target.")
bullet("Competition / EV: Ola/Ather/Bajaj/Hero EV push; price wars could turn EV structurally low-margin.")
bullet("Policy: PM E-DRIVE e-2W subsidy review (Jul-2026); GST/emission changes.")
bullet("Macro/commodity: 2W cyclicality (rural, monsoon, financing); ~59% material-cost exposure to steel/aluminium/precious metals; FX/Middle-East export risk.")
bullet("Governance/tail: related-party complexity (group structure, TVS Credit, Norton losses); NBFC asset-quality tail.")
H2("Scenario analysis")
dtable(["Scenario","Target (Rs/sh)","vs CMP","Drivers"],[
 ["Bull","~5,344","+61%","44x FY27E EPS; EV/export upside; SOTP re-rates"],
 ["Base (our TP)","3,971","+19.8%","38x relative + full SOTP + conservative DCF"],
 ["Bear","~3,102","-6.4%","Falls to intrinsic DCF; multiples de-rate"],
],fz=8.1,widths=[1.5,1.3,1.0,3.5],bold_last=False)
src("Proprietary model - DCF, Relative & Summary sheets.")
callout("Monitoring framework / thesis-invalidation triggers","Track monthly SIAM/FADA share, quarterly auto EBITDA margin (watch <12%), EV unit economics & subsidy news, TVS Credit AUM/asset quality, and commodity/FX. Thesis breaks on sustained share loss, margin <12%, an EV price war turning the segment loss-making, or an NBFC asset-quality shock.",PALE,cR)
pb()
print("sec10-11 done")


# ===================== SECTION 12: GOVERNANCE, ESG, CAPITAL ALLOCATION =====================
H1("12.  MANAGEMENT, GOVERNANCE, SHAREHOLDING & ESG")
H2("Management & governance")
body("TVSM is part of the TVS group, with the promoter holding through TVS Holdings/Sundaram-Clayton. The franchise has a long record of disciplined operations, steady premiumisation and consistent dividends. Governance considerations centre on the multi-layered group structure and related-party linkages (TVS Credit, international subsidiaries, Norton) - investors should track capital allocation to loss-making units (Norton/EV) against returns.",9.3,3)
H2("Capital allocation history")
bullet("Reinvestment into capacity, EV and product development (capex ~Rs 2,013 cr FY26); strategic M&A (Norton 2020, EV-ecosystem stakes).")
bullet("Consistent dividends (Rs 570 cr FY26; ~20% payout in the model) alongside growth investment - a balanced policy given ~30% ROE.")
bullet("Scaling TVS Credit (captive financing) deepens the funnel and adds a high-ROE earnings stream.")
H2("Shareholding & dividend")
body("Promoter-led control with significant institutional ownership; free float supports liquidity (market cap ~Rs 1.57 lakh cr; 47.51 cr shares). Dividend policy is steady and rising in absolute terms, consistent with strong cash generation (FY26 FCF Rs 3,805 cr).",9.3,3)
H2("ESG")
bullet("Environmental: EV leadership (iQube) directly supports decarbonisation of mobility; manufacturing energy/water initiatives.")
bullet("Social: large employment and dealer/vendor ecosystem; financial inclusion via TVS Credit.")
bullet("Governance: independent board oversight; key-monitorables are related-party transactions and subsidiary capital allocation.")
pb()
# ===================== SECTION 13: SWOT =====================
H1("13.  SWOT SYNTHESIS")
pic("c_swot.png",6.9)
src("Analyst synthesis; proprietary model; company filings.")
body("Net-net, TVSM's strengths (share gains, EV leadership, returns, optionality) and opportunities (premiumisation, exports, margin, NBFC) outweigh its weaknesses (rich multiple, EV subsidy linkage, Norton losses) and threats (competition, cyclicality, subsidy roll-off) on a 12-month view - supporting the BUY.",9.3,4)
callout("Bottom line","TVS is a best-in-class compounder where the debate is valuation, not quality. At ~20% upside to our blended Rs 3,971 - anchored by a conservative DCF floor, a defensible relative multiple and an SOTP that surfaces hidden NBFC/EV value - the risk/reward is attractive. We initiate at BUY.",CREAM,cGo)
pb()
print("sec12-13 done")



# ===================== SECTION 14: APPENDIX - FINANCIAL SUMMARY =====================
H1("14.  APPENDIX - FINANCIAL SUMMARY, ASSUMPTIONS & SOURCES",
   "All figures from the proprietary model (single source of truth) - unchanged")
H2("A.  Income statement - historical (standalone, Rs cr)")
dtable(["Rs cr","FY20","FY21","FY22","FY23","FY24","FY25","FY26A"],[
 ["Total operating revenue","16,423","16,751","20,791","26,378","31,776","36,251","47,270"],
 ["Cost of materials","11,855","12,507","15,547","19,610","23,244","25,542","32,787"],
 ["Employee cost","938","949","1,136","1,345","1,596","1,970","2,452"],
 ["Other expenses","2,003","1,650","1,884","2,366","3,237","4,066","5,072"],
 ["Depreciation","489","494","611","631","700","745","901"],
 ["Finance costs","102","142","126","141","182","139","204"],
 ["PBT (reported)","754","826","1,213","2,003","2,781","3,629","4,904"],
 ["Tax","162","214","320","512","698","918","1,288"],
 ["PAT (period)","592","612","894","1,491","2,083","2,711","3,615"],
 ["EPS (Rs)","12.5","12.9","18.8","31.4","43.8","57.0","76.1"],
],fz=7.6)
src("Proprietary model, Historicals sheet (TVS Motor standalone reported financials, FY20-FY26).")

H2("B.  Income statement - forecast (standalone, Rs cr)")
dtable(["Rs cr","FY27E","FY28E","FY29E","FY30E","FY31E","FY32E"],[
 ["Total operating revenue","54,857","62,784","71,197","79,609","89,015","98,130"],
 ["EBITDA","8,937","10,542","12,240","14,005","15,927","17,852"],
 ["EBITDA margin (%)","16.3","16.8","17.2","17.6","17.9","18.2"],
 ["Depreciation","955","1,013","1,035","1,107","1,139","1,223"],
 ["Finance costs","288","327","368","410","455","503"],
 ["PBT","7,693","9,202","10,837","12,488","14,332","16,127"],
 ["Tax (25%)","1,923","2,301","2,709","3,122","3,583","4,032"],
 ["PAT (period)","5,770","6,901","8,128","9,366","10,749","12,095"],
 ["Consolidated PAT","7,011","8,241","9,575","10,928","12,437","13,918"],
 ["EPS (Rs)","121.4","145.3","171.1","197.1","226.2","254.6"],
],fz=7.6)
src("Proprietary model, Forecast sheet (3-statement build, FY27E-FY32E). EPS on consolidated PAT / 47.51 cr shares.")

H2("C.  Balance sheet - summary (standalone, Rs cr)")
dtable(["Rs cr","FY24","FY25","FY26A","FY27E","FY29E","FY32E"],[
 ["Shareholders' funds","7,731","9,937","11,234","15,850","27,792","53,010"],
 ["Minority interest","728","939","1,149","1,241","1,447","1,823"],
 ["Total borrowings (LT+ST)","1,513","1,735","3,134","3,573","4,522","6,129"],
 ["Fixed assets","4,702","5,585","6,820","7,236","8,199","10,047"],
 ["Non-current investments","6,828","9,038","11,416","11,416","11,416","11,416"],
 ["Cash & equivalents","531","558","975","5,693","18,855","45,574"],
 ["Total assets","16,062","19,963","25,916","32,794","49,366","81,967"],
],fz=7.6)
src("Proprietary model, Historicals & Forecast sheets. Forecast cash build reflects retained FCF (no buyback/special dividend modelled).")

H2("D.  Cash flow - summary (Rs cr)")
dtable(["Rs cr","FY24","FY25","FY26A","FY27E","FY29E","FY32E"],[
 ["CFO","3,617","4,266","5,730","6,906","9,987","13,917"],
 ["Capex","-1,089","-1,798","-2,013","-1,371","-1,566","-1,865"],
 ["Free cash flow","2,562","2,486","3,805","5,534","8,421","12,052"],
 ["Dividends paid","-380","-475","-570","-1,154","-1,707","-2,661"],
],fz=7.6)
src("Proprietary model, Historicals & Forecast cash-flow sections. FY26 dividend Rs570cr (paid); forecast payout ~20% of consol PAT.")

H2("E.  Key valuation assumptions")
dtable(["Driver","Assumption","Basis / justification"],[
 ["Risk-free rate","6.8%","10Y India G-Sec (RBI), normalised."],
 ["Equity risk premium","6.5%","India ERP (Damodaran country-risk approach)."],
 ["Beta","0.95","2W sector beta vs Nifty; below 1.0 on staple-like demand."],
 ["Cost of equity","13.0%","CAPM: 6.8% + 0.95 x 6.5%."],
 ["Pre-tax cost of debt","8.6%","Blended borrowing cost; after-tax 6.4% at 25% tax."],
 ["WACC","12.7%","Equity/debt weights ~96/4."],
 ["Terminal growth","7.0%","Long-run nominal-GDP-linked 2W demand + premiumisation."],
 ["Terminal value","76% of EV","PV explicit Rs34,130cr; PV terminal Rs1,10,063cr."],
 ["Relative multiple","38x FY27E EPS","Premium to peer median (25.9x) for growth/returns; bear 32x / bull 44x."],
 ["SOTP - auto","23.815x EV/EBITDA","Auto EBITDA Rs6,948.69cr; EV Rs1,65,483cr."],
 ["SOTP - TVS Credit","3.5x P/B","NW Rs5,500cr x 80.7% stake = Rs15,535cr."],
 ["Blend weights","DCF30/Rel40/SOTP30","Balanced intrinsic, market & parts view."],
],fz=7.7,widths=[1.9,1.5,3.9])
src("Proprietary model, DCF / Relative / Summary & Assumptions sheets; Damodaran (ERP); RBI (G-Sec).")

H2("F.  Valuation bridge to target")
dtable(["Method","Value/sh (Rs)","Weight","Contribution (Rs)"],[
 ["DCF (intrinsic)","3,102","30%","931"],
 ["Relative (38x FY27E EPS)","4,615","40%","1,846"],
 ["SOTP","3,982","30%","1,195"],
 ["Blended target price","3,971","100%","3,971"],
 ["Current price (CMP)","3,315","-","upside +19.8%"],
],fz=7.8,widths=[2.6,1.5,1.2,2.0],bold_last=False)
src("Proprietary model, Summary sheet. Blended TP Rs3,971 vs CMP Rs3,315 = +19.8%. Street ~Rs4,100.")

H2("G.  Sources & bibliography")
bullet("Company primary: TVS Motor Company Annual Reports, investor presentations, quarterly results & earnings-call transcripts; BSE/NSE exchange filings.",8.4)
bullet("Subsidiaries/associates: TVS Credit Services disclosures; Norton Motorcycles (UK) - Companies House filings; BMW Motorrad partnership announcements.",8.4)
bullet("Industry bodies: SIAM (Society of Indian Automobile Manufacturers), FADA (Federation of Automobile Dealers Associations).",8.4)
bullet("Government & policy: Ministry of Heavy Industries (PM E-DRIVE, FAME, PLI-Auto), Ministry of Road Transport & Highways, GST Council, state EV policies.",8.4)
bullet("Macro & rates: RBI (policy rates, G-Sec, credit growth), MOSPI/CSO (GDP), commodity benchmarks (steel, aluminium, copper, lithium, rubber, crude).",8.4)
bullet("Valuation framework: A. Damodaran (NYU Stern) for ERP/country risk; peer exchange filings (Hero MotoCorp, Bajaj Auto, Eicher Motors, Ola Electric, Ather).",8.4)
bullet("Proprietary: TVS Motor financial model (Historicals, Operating Drivers, Forecast, DCF, Relative, Summary, Assumptions) - the single source of truth for all numbers herein.",8.4)

callout("IMPORTANT DISCLOSURES & DISCLAIMER",
 "This report is prepared for institutional discussion and educational purposes only and does not constitute investment advice, an offer, or a solicitation to buy or sell any security. All forecasts, valuation outputs and assumptions are taken unchanged from a proprietary financial model supplied by the author and treated as the single source of truth; where external research conflicts, the model prevails. Figures are estimates and subject to revision; past performance is not indicative of future results. Prices and market data are as of ~12-Jun-2026. The author may have no position; no warranty is given as to accuracy or completeness. Recipients should conduct their own due diligence and consult a registered adviser. (c) 2026 - prepared by Om Prakash Panda.",
 LGREY,cG)
print("sec14 done")


# ===================== SAVE =====================
out="/projects/sandbox/TVS_Motor_Initiation_Report.docx"
doc.save(out)
print("SAVED:",out)
print("paragraphs:",len(doc.paragraphs),"| tables:",len(doc.tables))
