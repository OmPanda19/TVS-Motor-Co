# -*- coding: utf-8 -*-
"""TVS Motor - Tier-1 equity research initiation note (.docx). Model numbers UNCHANGED.
Verdict: BUY, TP Rs3,971 (+19.8%)."""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
NAVY="1F3864"; BLUE="2E5496"; LTB="D6E0F0"; GOLD="BF9000"; GREEN="2E7D32"; RED="C00000"; GREY="595959"; LGREY="F2F2F2"; CREAM="FFF7E6"
cNAVY=RGBColor(0x1F,0x38,0x64); cWHITE=RGBColor(0xFF,0xFF,0xFF); cGREY=RGBColor(0x59,0x59,0x59); cGOLD=RGBColor(0xBF,0x90,0x00); cGREEN=RGBColor(0x2E,0x7D,0x32); cRED=RGBColor(0xC0,0,0)
doc=Document()
st=doc.styles["Normal"]; st.font.name="Calibri"; st.font.size=Pt(9.5)
for s in doc.sections:
    s.top_margin=Inches(0.5); s.bottom_margin=Inches(0.5); s.left_margin=Inches(0.6); s.right_margin=Inches(0.6)
def shade(el,hexc):
    sh=OxmlElement('w:shd'); sh.set(qn('w:val'),'clear'); sh.set(qn('w:fill'),hexc); el.append(sh)
def nospace(p): p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0)
def band(text,fill=NAVY,color=cWHITE,size=12,sub=None):
    t=doc.add_table(rows=1,cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    c=t.cell(0,0); shade(c._tc.get_or_add_tcPr(),fill)
    p=c.paragraphs[0]; nospace(p); r=p.add_run(text); r.bold=True; r.font.size=Pt(size); r.font.color.rgb=color
    if sub:
        p2=c.add_paragraph(); nospace(p2); r2=p2.add_run(sub); r2.italic=True; r2.font.size=Pt(8); r2.font.color.rgb=color
    set_w(t,7.3); return t
def set_w(t,inch):
    t.autofit=False
    for row in t.rows:
        for cell in row.cells: cell.width=Inches(inch/len(row.cells))
def callout(title,body,fill=LTB,tcolor=cNAVY,w=7.3):
    t=doc.add_table(rows=1,cols=1); c=t.cell(0,0); shade(c._tc.get_or_add_tcPr(),fill)
    p=c.paragraphs[0]; nospace(p); r=p.add_run(title); r.bold=True; r.font.size=Pt(9.5); r.font.color.rgb=tcolor
    if body:
        p2=c.add_paragraph(); nospace(p2); r2=p2.add_run(body); r2.font.size=Pt(8.8)
    set_w(t,w); return t
def para(text,size=9.5,bold=False,color=None,after=4,align=None):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(after)
    if align: p.alignment=align
    r=p.add_run(text); r.font.size=Pt(size); r.bold=bold
    if color: r.font.color.rgb=color
    return p
def bullet(text,size=9):
    p=doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(text); r.font.size=Pt(size); return p
print("helpers ready")
import sys; sys.setrecursionlimit(10000)


def dtable(headers,rows,fill=NAVY,fontsz=8.3,widths=None,boldrows=()):
    t=doc.add_table(rows=1,cols=len(headers)); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for j,h in enumerate(headers):
        c=t.cell(0,j); shade(c._tc.get_or_add_tcPr(),fill)
        p=c.paragraphs[0]; nospace(p); r=p.add_run(h); r.bold=True; r.font.size=Pt(fontsz); r.font.color.rgb=cWHITE
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER if j>0 else WD_ALIGN_PARAGRAPH.LEFT
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for j,v in enumerate(row):
            p=cells[j].paragraphs[0]; nospace(p); r=p.add_run(str(v)); r.font.size=Pt(fontsz); r.bold=(ri in boldrows)
            if j>0: p.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        if ri in boldrows:
            for j in range(len(row)): shade(cells[j]._tc.get_or_add_tcPr(),LGREY)
    if widths:
        for row in t.rows:
            for j,w in enumerate(widths): row.cells[j].width=Inches(w)
    return t

# ============================== PAGE 1 - INVESTMENT SUMMARY ==============================
band("TVS MOTOR COMPANY LTD  -  Initiating Coverage",NAVY,cWHITE,14,
     "Automobiles | Two-Wheelers & Three-Wheelers | NSE: TVSMOTOR | BSE: 532343 | 15 June 2026")
para("")
band("RECOMMENDATION:  BUY        TARGET PRICE:  Rs 3,971        UPSIDE:  +19.8%        HORIZON:  12 months",BLUE,cWHITE,11.5)
para("")
# snapshot two side-by-side tables
para("INVESTMENT SNAPSHOT",10,True,cNAVY,2)
dtable(["Metric","Value","Metric","Value"],[
 ["Current price (12-Jun-26)","Rs 3,315","FY26A revenue","Rs 47,270 cr"],
 ["Target price (blended)","Rs 3,971","FY26A EBITDA margin","12.9%"],
 ["Expected upside","+19.8%","FY26A volume","5.89m (+24%)"],
 ["Recommendation","BUY","FY27E EPS","Rs 121"],
 ["Market cap","~Rs 1.57 lakh cr","Implied P/E on TP (FY27E)","~33x"],
 ["Shares outstanding","47.51 cr","ROE / ROCE (FY26)","30.7% / 22.6%"],
 ["52-wk range","Rs 2,655 - 3,970","Street TP range","Rs 3,950 - 4,267"],
],fontsz=8.3,widths=[1.9,1.75,1.9,1.75])
para("")
print("page1a done")


para("EXECUTIVE SUMMARY",10,True,cNAVY,2)
para("We initiate coverage of TVS Motor with a BUY and a 12-month blended target of Rs 3,971 (+19.8%). TVS is the structural share-gainer of Indian two-wheelers: FY26 was a record year - 5.89m units (+24%), revenue Rs 47,270 cr (+30%) and operating EBITDA margin of 12.9% (+60bps) - while overall 2W share rose from ~15% (FY19) to ~20% and the company built India's leading electric-scooter franchise (iQube, ~25% e-2W share). Our target triangulates a conservative DCF (Rs 3,102; WACC 12.7%, terminal 7%), a relative value of Rs 4,615 (38x FY27E EPS of Rs 121, a premium to the ~26x peer median but a discount to TVS's own ~54x), and a sum-of-the-parts of Rs 3,982 that explicitly capitalises TVS Credit (3.5x P/B on the ~80.7% stake) and the premium auto franchise (23.8x EV/EBITDA). At ~20% upside and in line with the Street (~Rs 4,100), the risk/reward on a best-in-class compounder is attractive.",8.8,after=4)
para("THREE CORE INVESTMENT PILLARS",10,True,cNAVY,2)
callout("1.  Durable share gainer with a widening moat","Overall 2W share ~15% (FY19) -> ~20% (FY26); motorcycle share 15.15% -> 19.64% (Dec-21 to Feb-26) as Hero/Bajaj cede ground. A full-spectrum portfolio (Apache, Raider/Ronin, Jupiter/Ntorq, iQube, King 3W), ~4,000+ touchpoints and the BMW-derived 310cc platform underpin the premium.",LTB)
callout("2.  EV + premiumisation + exports compound earnings","#1/#2 e-2W OEM (iQube; FY26 e-2W 341,513, +43.5%); premiumisation (mix to ~36%) and a ~25-30%-of-volume export engine drive revenue to ~Rs 98,130 cr by FY32E and EPS from Rs 76 (FY26) to Rs 255 (FY32E).",CREAM,cGOLD)
callout("3.  Hidden value in TVS Credit & Norton the P/E under-counts","TVS Credit (~80.7% owned, AUM ~Rs 26,000 cr, ~20-29% PAT growth) valued at 3.5x P/B; Norton/other strategic stakes add optionality. SOTP (Rs 3,982) crystallises value a blended P/E on NBFC-burdened earnings misses.",LTB)
para("")
doc.add_picture("/projects/sandbox/ch_football.png",width=Inches(7.0))
doc.add_page_break()
print("page1 done")


# ============================== PAGE 2 - WHY TVS MOTOR? ==============================
band("WHY TVS MOTOR?  -  Why buy, why now, and what the market is underestimating",NAVY,cWHITE,12.5)
para("")
callout("WHY NOW?  TVS is compounding through a rare combination of share gains, record margins and EV leadership - while the market values the consolidated entity on a blended P/E that buries the separable value of TVS Credit and the optionality in EVs, Norton and exports. We see ~20% upside as these parts re-rate.",None,CREAM,cGOLD)
para("")
para("Market-share gains - structural, not cyclical.",9.5,True,cNAVY,2)
bullet("Overall domestic 2W share rose from ~15% (FY19) to ~20% (FY26); motorcycle share climbed from 15.15% (Dec-21) to 19.64% (Feb-26). TVS has been the consistent share donor's counterparty as Hero and Bajaj lost ground (Source: SIAM/FADA; ET BrandEquity, Feb-2026).")
bullet("FY26 volumes of 5.89m units (+24%) materially outpaced an industry growing ~8% (FY25 18.88m registrations) - i.e., share-led, not just market-led growth.")
para("Competitive position & brand portfolio.",9.5,True,cNAVY,2)
bullet("Full-spectrum line-up: Apache (premium), Raider/Ronin (125cc), Radeon/Sport (commuter), Jupiter/Ntorq (scooters), XL100 (only moped), iQube/TVS X/Orbiter (EV), King (3W). The BMW G310 platform (made at Hosur for BMW Motorrad globally) anchors premium credibility.")
bullet("#1/#2 electric-2W OEM with ~25% share; iQube cumulative sales crossed 1m. EV is a share-and-mix tailwind, not just a compliance cost.")
para("Premiumisation & realisation.",9.5,True,cNAVY,2)
bullet("Blended realisation rose from ~Rs 42k (FY17) to ~Rs 80k (FY26) - a ~7% CAGR on price + mix. The model carries a conservative ~3% price plus premiumisation (>125cc/premium mix to ~36% by FY32E).")
para("Distribution, exports & technology.",9.5,True,cNAVY,2)
bullet("~4,000+ domestic touchpoints; exports ~25% of volume across Africa/LatAm/ASEAN/SAARC - a structural lever as frontier demand recovers (near-term Middle-East FX/tension a watch-item).")
bullet("Technology: in-house EV platform, connected vehicles, BMW co-development, and the Norton premium-brand build-out (>£200m invested, new range from 2026).")
para("Operational excellence, capital allocation & returns.",9.5,True,cNAVY,2)
bullet("Operating EBITDA margin expanded to 12.9% in FY26 (+60bps; Q3/Q4 13.1%) on operating leverage and mix - among the best margin trajectories in mass 2W.")
bullet("ROE ~30.7% and ROCE ~22.6% (FY26); negative-to-low working capital (long payables, lean inventory) funds growth internally. TVS Credit (~80.7% owned) deepens the customer funnel and adds a high-ROE earnings stream.")
doc.add_page_break()
print("page2 done")


# ============================== PAGE 3 - EARNINGS DRIVERS ==============================
band("WHAT DRIVES EARNINGS OVER THE NEXT 5 YEARS?",NAVY,cWHITE,12.5)
para("")
para("The model builds bottom-up: volume x realisation -> revenue -> mix/operating leverage -> margin -> EPS. Revenue ~2.1x and EPS ~3.4x over FY26A-FY32E.",8.8,after=3)
doc.add_picture("/projects/sandbox/ch_trajectory.png",width=Inches(6.9))
para("")
para("KEY FORECAST DRIVERS (model, FY27E-FY32E)",9.5,True,cNAVY,2)
dtable(["Driver","FY27E","FY30E","FY32E","Why it matters"],[
 ["Total volume growth","+10%","+7%","+6%","Tapers off a record FY26 (+24%) base; share-led"],
 ["Domestic vol growth","+10%","+6%","+5%","Premiumisation + funnel expansion"],
 ["Export vol growth / mix","+16% / 27%","+11% / 29%","+9% / 30%","Africa/LatAm/ASEAN recovery; FX-geared"],
 ["EV penetration (own 2W)","7.5%","15%","19%","iQube/TVS X scale; PM E-DRIVE to Jul-26"],
 [">125cc / premium mix","31%","34%","36%","Lifts ASP & gross margin"],
 ["Revenue (Rs cr)","54,857","79,609","98,130","~2.1x over the horizon"],
 ["EPS (Rs)","121","197","255","~3.4x; anchors relative value"],
],fontsz=8.0,widths=[1.85,0.85,0.85,0.85,2.9])
para("")
para("Segment drivers.  ",9.5,True,cNAVY,2)
bullet("Motorcycles: Apache premiumisation + Raider/Ronin volume; share gains the swing factor.")
bullet("Scooters: scooterisation + Jupiter/Ntorq; most EVs are scooters, so EV growth lifts scooter mix.")
bullet("EVs: iQube/TVS X/Orbiter; FY26 e-2W 341,513 (+43.5%); penetration of own 2W rising 7.5%->19% - the highest-growth, highest-optionality line (subsidy-roll-off the key risk).")
bullet("Exports & Norton: ~25-30% of volume; Norton (premium, new range 2026) is small near-term but adds long-dated optionality.")
bullet("TVS Credit: AUM ~Rs 26,000 cr growing ~16% with ~20-29% PAT growth - a compounding, high-ROE earnings stream consolidated into the group.")
para("Margin-expansion drivers.  ",9.5,True,cNAVY,2)
bullet("Operating leverage on a growing fixed base + premiumisation/mix + manufacturing efficiency lifted FY26 EBITDA margin to 12.9% (+60bps); the model assumes a measured further build (auto-only ~13-15%).")
callout("CATALYSTS (12-18m):  (1) monthly share prints beating the model;  (2) auto EBITDA margin durably >13%;  (3) profitable EV scaling as PM E-DRIVE tapers;  (4) export re-acceleration;  (5) TVS Credit value crystallisation.",None,LTB,cNAVY)
doc.add_page_break()
print("page3 done")


# ============================== PAGE 4 - VALUATION & MISPRICING ==============================
band("VALUATION & MARKET MISPRICING",NAVY,cWHITE,12.5)
para("")
para("Our Rs 3,971 target is the weighted blend of three independent methods (DCF 30% / Relative 40% / SOTP 30%), each grounded in research and cross-checked against the Street (~Rs 4,100).",8.8,after=3)
dtable(["Method","Output (Rs/sh)","Weight","Key inputs / basis"],[
 ["DCF (FCFF, intrinsic)","3,102","30%","WACC 12.7% (Rf 6.8%, ERP 6.5%, beta 0.95); terminal g 7%; net cash Rs3,164 cr"],
 ["Relative (P/E)","4,615","40%","38x FY27E EPS Rs121; premium to ~26x peer median, discount to TVS' ~54x"],
 ["Sum-of-the-Parts","3,982","30%","Auto 23.8x EV/EBITDA + TVS Credit 3.5x P/B x 80.7% + other + net cash"],
 ["Blended target","3,971","100%","+19.8% vs CMP Rs3,315; Street Rs3,950-4,267"],
],fontsz=8.0,widths=[1.7,1.0,0.7,3.9],boldrows=(3,))
para("")
para("Peer comparison (Indian listed 2W/auto).",9.5,True,cNAVY,2)
dtable(["Company","P/E (x)","EV/EBITDA (x)","ROE","ROCE"],[
 ["TVS Motor (subject)","54.0","18.3","30.7%","22.6%"],
 ["Hero MotoCorp","17.4","14.9","24.0%","28.7%"],
 ["Bajaj Auto","25.9","26.9","27.0%","24.9%"],
 ["Eicher Motors","37.7","30.6","24.4%","31.0%"],
 ["Peer median (ex-TVS)","25.9","26.9","-","-"],
],fontsz=8.0,widths=[2.2,1.1,1.4,1.3,1.3])
para("")
doc.add_picture("/projects/sandbox/ch_sotp.png",width=Inches(6.8))
para("What the market may not be fully pricing in.",9.5,True,cNAVY,3)
bullet("EV optionality: TVS is the #1/#2 e-2W OEM (~25% share) - a blended consolidated P/E does not isolate the value of a category-leading EV franchise scaling toward profitability.")
bullet("TVS Credit: a high-ROE NBFC (~80.7% owned, AUM ~Rs 26,000 cr) is worth ~Rs 327/share at 3.5x P/B in the SOTP - value diluted when buried inside a single earnings multiple (its funding cost depresses consolidated EBITDA).")
bullet("Norton & premium: >£200m invested in a 122-year British brand with a new range from 2026 - small today, real long-dated optionality.")
bullet("Long-term margin: continued operating leverage + premiumisation could push auto margins above the model's measured path.")
callout("MOST SENSITIVE ASSUMPTIONS:  terminal growth (TV = 76% of DCF EV) and WACC; the FY27E EPS step to Rs121 (embeds 25% tax); and the SOTP multiples (auto 23.8x, NBFC 3.5x). The DCF (Rs3,102, ~-6% vs CMP) is the conservative floor that limits downside.",None,CREAM,cGOLD)
doc.add_page_break()
print("page4 done")


# ============================== PAGE 5 - RISKS, SCENARIOS, CONCLUSION ==============================
band("RISKS, COUNTERARGUMENTS & CONCLUSION",NAVY,cWHITE,12.5)
para("")
para("SCENARIO ANALYSIS",10,True,cNAVY,2)
dtable(["Scenario","Target (Rs/sh)","vs CMP","Key drivers"],[
 ["Bull","~5,344","+61%","44x FY27E EPS; EV/export upside; SOTP re-rates (~Street high)"],
 ["Base (our TP)","3,971","+19.8%","38x relative + full SOTP + conservative DCF blended"],
 ["Bear","~3,102","-6.4%","Falls to intrinsic DCF; multiples de-rate toward peers"],
],fontsz=8.2,widths=[1.5,1.3,1.0,3.5],boldrows=(1,))
para("")
para("KEY RISKS & COUNTERARGUMENTS",10,True,cNAVY,2)
callout("Valuation / multiple risk","The case leans on a 38x relative multiple and full-premium SOTP (auto 23.8x, NBFC 3.5x). If growth or sentiment fades, multiples de-rate; the DCF (Rs3,102) becomes gravity. Mitigant: DCF floor sits only ~6% below CMP, capping downside.",LGREY,cRED)
callout("Earnings-assumption risk","FY27E EPS of Rs121 embeds a 25% tax rate and a strong PAT step-up; higher tax, slower margin or weaker volume directly lowers the relative target. Mitigant: FY26 already delivered +24% volume and +60bps margin.",LGREY,cRED)
callout("Demand / EV / commodity risk","2W cyclicality (rural income, monsoon, ~70% financed); EV competition (Ola/Ather/Bajaj/Hero) and PM E-DRIVE subsidy taper (e-2W to Jul-2026); ~59% material-cost exposure to steel/aluminium/precious metals.",LGREY,cRED)
para("")
para("WHY THE THESIS HOLDS / WHAT WOULD INVALIDATE IT.",9.5,True,cNAVY,2)
bullet("Holds while TVS keeps gaining share, expanding auto margin and scaling EV/TVS Credit - all evident in FY26 actuals.")
bullet("Invalidated by: sustained share loss, EBITDA margin slipping below ~12%, an EV price war that turns the segment structurally loss-making, or an NBFC asset-quality shock.")
para("")
callout("INVESTMENT CONCLUSION  -  BUY, Target Rs 3,971 (+19.8%, 12-month)","TVS Motor is a best-in-class, share-gaining, EV-leading franchise with separable value in TVS Credit and optionality in Norton and exports. Our blended target (DCF 30% / Relative 40% / SOTP 30%) sits ~20% above the current price and in line with consensus, anchored by a conservative DCF floor and a defensible relative multiple at a discount to TVS's own history. The principal risks are valuation-led, so execution on volume, margin and value-crystallisation is the catalyst path. On a 12-month view, risk/reward is attractive: we are buyers at current levels.",CREAM,cGOLD)
para("")
para("Prepared 15-Jun-2026 from the completed model (numbers unchanged) and independent research (TVS filings/PRs/earnings calls, SIAM/FADA, PM E-DRIVE policy, peer filings, Norton/Companies House, Damodaran, Street estimates). For institutional discussion; not investment advice. Update live price/yields before circulation.",7.5,color=cGREY,after=0)
doc.save("/projects/sandbox/TVS_Motor_Investment_Thesis.docx")
print("REPORT SAVED")
