# -*- coding: utf-8 -*-
"""Charts for the TVS Motor equity research note (model numbers unchanged)."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
NAVY="#1F3864"; BLUE="#2E5496"; GOLD="#BF9000"; GREEN="#2E7D32"; GREY="#8C8C8C"; RED="#C00000"
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":9})

# ---- Chart 1: Football field (valuation range by method) ----
fig,ax=plt.subplots(figsize=(6.6,2.5))
methods=["DCF\n(WACC 12.7%, g 7%)","Relative\n(32x-44x FY27E EPS)","SOTP\n(auto+TVS Credit)","Street\nconsensus"]
lows=[3102,3886,3700,3950]; highs=[3102,5344,4205,4267]; bases=[3102,4615,3982,4100]
y=range(len(methods))
for i in y:
    ax.plot([lows[i],highs[i]],[i,i],color=BLUE,lw=9,solid_capstyle="round",alpha=0.55)
    ax.plot(bases[i],i,"o",color=NAVY,ms=8)
    ax.annotate(f"{bases[i]:,}",(bases[i],i),textcoords="offset points",xytext=(0,8),ha="center",fontsize=8,color=NAVY,weight="bold")
ax.axvline(3315,color=GREY,ls="--",lw=1.3); ax.annotate("CMP 3,315",(3315,3.6),color=GREY,fontsize=8,ha="center")
ax.axvline(3971,color=GOLD,ls="-",lw=1.6); ax.annotate("Target 3,971",(3971,-0.8),color=GOLD,fontsize=8,ha="center",weight="bold")
ax.set_yticks(list(y)); ax.set_yticklabels(methods,fontsize=8); ax.set_ylim(-1.1,3.9)
ax.set_xlim(2800,5500); ax.set_xlabel("INR / share",fontsize=8)
ax.set_title("Valuation football field - blended target Rs 3,971 (+19.8%)",fontsize=10,color=NAVY,weight="bold",loc="left")
for s in ["top","right","left"]: ax.spines[s].set_visible(False)
ax.xaxis.set_major_formatter(FuncFormatter(lambda x,_:f"{int(x):,}"))
plt.tight_layout(); plt.savefig("/projects/sandbox/ch_football.png",dpi=170); plt.close()
print("chart1 done")


# ---- Chart 2: Revenue & EPS trajectory ----
fig,ax1=plt.subplots(figsize=(6.6,2.6))
yrs=["FY26A","FY27E","FY28E","FY29E","FY30E","FY31E","FY32E"]
rev=[47270,54857,62784,71197,79609,89015,98130]; eps=[76,121,145,171,197,226,255]
x=range(len(yrs))
ax1.bar(x,rev,color=BLUE,alpha=0.85,width=0.6,label="Revenue (Rs cr)")
ax1.set_ylabel("Revenue (Rs cr)",color=BLUE,fontsize=8); ax1.tick_params(axis="y",labelcolor=BLUE)
ax1.set_xticks(list(x)); ax1.set_xticklabels(yrs,fontsize=8)
ax1.yaxis.set_major_formatter(FuncFormatter(lambda v,_:f"{int(v/1000)}k"))
ax2=ax1.twinx(); ax2.plot(x,eps,color=GOLD,marker="o",lw=2,label="EPS (Rs)")
ax2.set_ylabel("EPS (Rs)",color=GOLD,fontsize=8); ax2.tick_params(axis="y",labelcolor=GOLD)
for i in x: ax2.annotate(f"{eps[i]}",(i,eps[i]),textcoords="offset points",xytext=(0,6),ha="center",fontsize=7,color=GOLD)
ax1.set_title("Revenue ~2.1x and EPS ~3.4x over FY26A-FY32E (model)",fontsize=10,color=NAVY,weight="bold",loc="left")
for s in ["top"]: ax1.spines[s].set_visible(False); ax2.spines[s].set_visible(False)
plt.tight_layout(); plt.savefig("/projects/sandbox/ch_trajectory.png",dpi=170); plt.close()
print("chart2 done")

# ---- Chart 3: SOTP value bridge (per share) ----
fig,ax=plt.subplots(figsize=(6.6,2.5))
sh=47.51
comp=["Auto core\n(23.8x EBITDA)","TVS Credit\n(3.5x P/B x 80.7%)","Other subs\n+ Norton","Net cash","SOTP\nequity"]
vals=[165483/sh,15535/sh,5000/sh,3164/sh]; vals=[round(v) for v in vals]
cum=0; colors=[BLUE,GOLD,GREY,GREEN]
for i,v in enumerate(vals):
    ax.bar(i,v,bottom=cum,color=colors[i],width=0.6); ax.annotate(f"{v:,}",(i,cum+v/2),ha="center",va="center",fontsize=8,color="white",weight="bold"); cum+=v
ax.bar(4,cum,color=NAVY,width=0.6); ax.annotate(f"{int(cum):,}",(4,cum/2),ha="center",va="center",fontsize=8,color="white",weight="bold")
ax.set_xticks(range(5)); ax.set_xticklabels(comp,fontsize=7.5); ax.set_ylabel("INR / share",fontsize=8)
ax.set_title("SOTP build-up to Rs 3,982 / share",fontsize=10,color=NAVY,weight="bold",loc="left")
for s in ["top","right"]: ax.spines[s].set_visible(False)
plt.tight_layout(); plt.savefig("/projects/sandbox/ch_sotp.png",dpi=170); plt.close()
print("chart3 done")
