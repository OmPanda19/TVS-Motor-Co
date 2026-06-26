# -*- coding: utf-8 -*-
"""Additional charts for the TVS Motor initiation report (model numbers unchanged)."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import numpy as np
NAVY="#1F3864"; BLUE="#2E5496"; GOLD="#BF9000"; GREEN="#2E7D32"; GREY="#8C8C8C"; RED="#C00000"; LBLUE="#9DC3E6"
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":9})
def save(fn): plt.tight_layout(); plt.savefig("/projects/sandbox/"+fn,dpi=170); plt.close()

# 4. Market share trend
fig,ax=plt.subplots(figsize=(4.6,2.5))
yr=["FY19","FY22","FY23","FY24","FY26"]; ov=[15.0,15.8,16.5,17.8,20.0]; mc=[None,15.15,None,None,19.64]
ax.plot(yr,ov,marker="o",color=NAVY,lw=2,label="Overall 2W share %")
ax.plot(["FY22","FY26"],[15.15,19.64],marker="s",color=GOLD,lw=2,label="Motorcycle share %")
for i,v in enumerate(ov): ax.annotate(f"{v:.0f}%",(yr[i],v),xytext=(0,6),textcoords="offset points",ha="center",fontsize=7,color=NAVY)
ax.set_title("TVS domestic 2W market share gains",color=NAVY,weight="bold",fontsize=9.5,loc="left")
ax.legend(fontsize=7,frameon=False); ax.set_ylim(13,22)
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_share.png")

# 5. Volume mix FY26 (illustrative segment split, sums to 5.89m)
fig,ax=plt.subplots(figsize=(4.6,2.6))
seg=["Motorcycles","Scooters","Mopeds","3-Wheelers","Exports*"]
val=[40,38,8,4,10]  # % illustrative of domestic+; exports shown separately
c=[NAVY,BLUE,LBLUE,GREY,GOLD]
w=ax.pie(val,labels=seg,autopct="%1.0f%%",colors=c,textprops={"fontsize":7.5},startangle=90,wedgeprops={"width":0.45})
ax.set_title("FY26 volume mix (~5.89m units)",color=NAVY,weight="bold",fontsize=9.5)
save("c_volmix.png")

# 6. EV penetration & e-2W share
fig,ax=plt.subplots(figsize=(4.6,2.5))
y=["2020","2022","2023","FY25","FY26","FY32E"]; shr=[1,8,20.5,21,23,None]; pen=[None,None,None,5,6.5,19]
ax.bar(y,[s if s else 0 for s in shr],color=BLUE,alpha=0.8,label="TVS e-2W mkt share %")
ax.plot(["FY25","FY26","FY32E"],[5,7.5,19],marker="o",color=GOLD,lw=2,label="EV % of TVS dom 2W")
ax.set_title("EV leadership & rising penetration",color=NAVY,weight="bold",fontsize=9.5,loc="left")
ax.legend(fontsize=7,frameon=False)
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_ev.png")

# 7. EBITDA margin trajectory
fig,ax=plt.subplots(figsize=(4.6,2.5))
yrs=["FY17","FY19","FY21","FY22","FY24","FY26","FY28E","FY30E","FY32E"]
mg=[5.8,5.3,4.9,8.9,11.6,12.9,16.8,17.6,18.2]
ax.plot(yrs,mg,marker="o",color=NAVY,lw=2)
ax.fill_between(range(len(yrs)),mg,color=LBLUE,alpha=0.3)
for i,v in enumerate(mg): ax.annotate(f"{v:.0f}",(i,v),xytext=(0,6),textcoords="offset points",ha="center",fontsize=6.5,color=NAVY)
ax.set_title("EBITDA margin: standalone FY17-26, consol forecast FY28E+",color=NAVY,weight="bold",fontsize=9,loc="left")
ax.set_xticks(range(len(yrs))); ax.set_xticklabels(yrs,fontsize=7,rotation=30)
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_margin.png")
print("charts 4-7 done")


# 8. Peer P/E & EV/EBITDA
fig,(a1,a2)=plt.subplots(1,2,figsize=(6.8,2.5))
pe_n=["TVS","Eicher","Bajaj","Hero"]; pe=[54.0,37.7,25.9,17.4]
a1.barh(pe_n[::-1],pe[::-1],color=[BLUE,LBLUE,LBLUE,LBLUE]); a1.set_title("Trailing P/E (x)",color=NAVY,weight="bold",fontsize=9)
for i,v in enumerate(pe[::-1]): a1.annotate(f"{v:.0f}x",(v,i),xytext=(3,0),textcoords="offset points",va="center",fontsize=7)
ev_n=["Eicher","Bajaj","TVS","Hero"]; ev=[30.6,26.9,18.3,14.9]
a2.barh(ev_n[::-1],ev[::-1],color=GOLD); a2.set_title("EV/EBITDA (x)",color=NAVY,weight="bold",fontsize=9)
for i,v in enumerate(ev[::-1]): a2.annotate(f"{v:.0f}x",(v,i),xytext=(3,0),textcoords="offset points",va="center",fontsize=7)
for a in (a1,a2):
    for s in ["top","right"]: a.spines[s].set_visible(False)
    a.tick_params(labelsize=7.5)
save("c_peers.png")

# 9. ROE/ROCE peer
fig,ax=plt.subplots(figsize=(4.8,2.5))
nm=["TVS","Hero","Bajaj","Eicher"]; roe=[30.7,24.0,27.0,24.4]; roce=[22.6,28.7,24.9,31.0]
x=np.arange(len(nm)); w=0.38
ax.bar(x-w/2,roe,w,color=NAVY,label="ROE %"); ax.bar(x+w/2,roce,w,color=GOLD,label="ROCE %")
ax.set_xticks(x); ax.set_xticklabels(nm,fontsize=8); ax.legend(fontsize=7,frameon=False)
ax.set_title("Returns: ROE & ROCE (FY26)",color=NAVY,weight="bold",fontsize=9.5,loc="left")
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_returns.png")

# 10. Historical revenue & PAT
fig,ax1=plt.subplots(figsize=(5.0,2.5))
yh=["FY17","FY19","FY21","FY22","FY23","FY24","FY25","FY26"]
rv=[12135,18210,16751,20791,26378,31776,36251,47270]; pt=[558,670,612,894,1491,2083,2711,3615]
ax1.bar(yh,rv,color=BLUE,alpha=0.8); ax1.set_ylabel("Revenue (Rs cr)",fontsize=7.5,color=BLUE)
ax1.yaxis.set_major_formatter(FuncFormatter(lambda v,_:f"{int(v/1000)}k")); ax1.tick_params(labelsize=7)
a2=ax1.twinx(); a2.plot(yh,pt,marker="o",color=GOLD,lw=2); a2.set_ylabel("PAT (Rs cr)",fontsize=7.5,color=GOLD); a2.tick_params(labelsize=7)
ax1.set_title("Standalone revenue & PAT (FY17-FY26A)",color=NAVY,weight="bold",fontsize=9,loc="left")
for s in ["top"]: ax1.spines[s].set_visible(False); a2.spines[s].set_visible(False)
save("c_histrev.png")

# 11. DCF bridge
fig,ax=plt.subplots(figsize=(5.0,2.5))
labels=["PV explicit\nFCFF","PV terminal\nvalue","Net cash","Equity\nvalue"]
pv=[34130,110063,3164]; cum=0
for i,v in enumerate(pv):
    ax.bar(i,v,bottom=cum,color=[BLUE,GOLD,GREEN][i],width=0.6); ax.annotate(f"{v/1000:.0f}k",(i,cum+v/2),ha="center",va="center",color="white",fontsize=8,weight="bold"); cum+=v
ax.bar(3,cum,color=NAVY,width=0.6); ax.annotate(f"{cum/1000:.0f}k",(3,cum/2),ha="center",va="center",color="white",fontsize=8,weight="bold")
ax.set_xticks(range(4)); ax.set_xticklabels(labels,fontsize=7.5); ax.set_ylabel("Rs cr",fontsize=7.5)
ax.set_title("DCF bridge -> equity Rs1.47 lakh cr (Rs3,102/sh)",color=NAVY,weight="bold",fontsize=9,loc="left")
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_dcfbridge.png")
print("charts 8-11 done")


# 12. Sensitivity heatmap (WACC x g) - DCF per share
fig,ax=plt.subplots(figsize=(5.2,2.6))
g=[5.0,5.5,6.0,6.5,7.0]; wacc=[11.0,11.5,12.0,12.5,13.0,13.5,14.0]
M=[[3199,3427,3701,4036,4454],[2946,3135,3358,3626,3953],[2729,2888,3072,3290,3552],
   [2542,2676,2831,3011,3224],[2378,2492,2624,2775,2951],[2233,2332,2444,2573,2721],[2105,2191,2288,2398,2523]]
im=ax.imshow(M,cmap="RdYlGn",aspect="auto")
ax.set_xticks(range(len(g))); ax.set_xticklabels([f"{x:.1f}%" for x in g],fontsize=7)
ax.set_yticks(range(len(wacc))); ax.set_yticklabels([f"{x:.1f}%" for x in wacc],fontsize=7)
ax.set_xlabel("Terminal growth",fontsize=7.5); ax.set_ylabel("WACC",fontsize=7.5)
for i in range(len(wacc)):
    for j in range(len(g)): ax.text(j,i,f"{M[i][j]:,}",ha="center",va="center",fontsize=6)
ax.set_title("DCF value/share: WACC x terminal g (base Rs3,102)",color=NAVY,weight="bold",fontsize=9,loc="left")
save("c_heat.png")

# 13. SWOT quadrant
fig,ax=plt.subplots(figsize=(6.6,3.0)); ax.axis("off")
boxes=[(0.02,0.52,"#E2EFDA","STRENGTHS","- ~20% 2W share, gaining\n- #1/#2 e-2W (iQube ~25%)\n- ROE 30.7%, margin 12.9%\n- TVS Credit + BMW + Norton"),
 (0.52,0.52,"#FCE4D6","WEAKNESSES","- Trades ~54x P/E (rich)\n- EV still subsidy-linked\n- Norton loss-making\n- Commodity-heavy cost (~59%)"),
 (0.02,0.02,"#DDEBF7","OPPORTUNITIES","- Premiumisation & mix\n- Export recovery (~25-30%)\n- EV scale + TVS Credit AUM\n- Margin to mid-teens"),
 (0.52,0.02,"#F2DCDB","THREATS","- Ola/Ather/Bajaj EV push\n- Demand cyclicality\n- Subsidy roll-off (Jul-26)\n- FX / Middle-East exports")]
for x,y,col,t,b in boxes:
    ax.add_patch(plt.Rectangle((x,y),0.46,0.46,facecolor=col,edgecolor="#1F3864",transform=ax.transAxes))
    ax.text(x+0.02,y+0.42,t,fontsize=9,weight="bold",color="#1F3864",transform=ax.transAxes,va="top")
    ax.text(x+0.02,y+0.34,b,fontsize=7.3,transform=ax.transAxes,va="top")
ax.set_title("SWOT",color=NAVY,weight="bold",fontsize=10,loc="left")
save("c_swot.png")

# 14. Risk matrix (likelihood x impact)
fig,ax=plt.subplots(figsize=(5.2,3.0))
risks={"Demand cyclicality":(3,3.5),"EV competition":(3.5,3),"Subsidy roll-off":(3,2.6),"Commodity inflation":(2.6,3),
 "FX/export":(2.4,2.3),"Multiple de-rating":(2.8,3.6),"Norton drag":(2.2,1.6),"Governance":(1.3,2.2)}
for k,(x,y) in risks.items():
    ax.scatter(x,y,s=160,color=NAVY,alpha=0.7); ax.annotate(k,(x,y),fontsize=6.5,xytext=(4,4),textcoords="offset points")
ax.axhspan(2.8,4,xmin=0.5,facecolor="#F2DCDB",alpha=0.4)
ax.set_xlim(1,4); ax.set_ylim(1,4); ax.set_xlabel("Likelihood ->",fontsize=8); ax.set_ylabel("Impact ->",fontsize=8)
ax.set_xticks([1.5,2.5,3.5]); ax.set_xticklabels(["Low","Med","High"],fontsize=7); ax.set_yticks([1.5,2.5,3.5]); ax.set_yticklabels(["Low","Med","High"],fontsize=7)
ax.set_title("Risk matrix",color=NAVY,weight="bold",fontsize=9.5,loc="left")
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_riskmx.png")

# 15. Competitive positioning (growth vs margin)
fig,ax=plt.subplots(figsize=(5.2,2.8))
comp={"TVS":(24,12.9,300),"Hero":(5,14,260),"Bajaj":(10,20,300),"Eicher":(11,25,240),"Ola":(40,-15,140),"Ather":(35,-10,120)}
for k,(g,m,s) in comp.items():
    col=GOLD if k=="TVS" else BLUE
    ax.scatter(g,m,s=s,color=col,alpha=0.7,edgecolor="white"); ax.annotate(k,(g,m),fontsize=7.5,ha="center",va="center",color="white",weight="bold")
ax.axhline(0,color=GREY,lw=0.8); ax.set_xlabel("Volume growth % (FY26)",fontsize=8); ax.set_ylabel("EBITDA margin %",fontsize=8)
ax.set_title("Competitive positioning: growth vs margin",color=NAVY,weight="bold",fontsize=9.5,loc="left")
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_position.png")
print("charts 12-15 done")


# 16. Porter's Five Forces (radar)
fig=plt.figure(figsize=(4.6,3.0)); ax=fig.add_subplot(111,polar=True)
cats=["Rivalry\n(High)","New entrants\n(Med-High)","Substitutes\n(Med)","Buyer power\n(Med)","Supplier power\n(Med)"]
vals=[4.3,3.6,2.8,3.0,2.9]; vals+=vals[:1]
ang=np.linspace(0,2*np.pi,len(cats),endpoint=False).tolist(); ang+=ang[:1]
ax.plot(ang,vals,color=NAVY,lw=2); ax.fill(ang,vals,color=BLUE,alpha=0.25)
ax.set_xticks(ang[:-1]); ax.set_xticklabels(cats,fontsize=7); ax.set_yticks([1,2,3,4,5]); ax.set_yticklabels(["1","2","3","4","5"],fontsize=6); ax.set_ylim(0,5)
ax.set_title("Porter's Five Forces (1=low,5=high)",color=NAVY,weight="bold",fontsize=9,pad=14)
save("c_porter.png")

# 17. Industry size / 2W volumes
fig,ax=plt.subplots(figsize=(4.8,2.4))
y=["FY19","FY22","FY24","FY25"]; ind=[21.2,13.6,17.5,18.9]
ax.bar(y,ind,color=BLUE,alpha=0.85)
for i,v in enumerate(ind): ax.annotate(f"{v:.1f}m",(i,v),xytext=(0,5),textcoords="offset points",ha="center",fontsize=7,color=NAVY)
ax.set_title("India domestic 2W industry (m units, SIAM)",color=NAVY,weight="bold",fontsize=9,loc="left")
ax.set_ylabel("m units",fontsize=7.5)
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_industry.png")

# 18. Catalyst / policy timeline
fig,ax=plt.subplots(figsize=(7.0,1.8)); ax.axis("off")
ax.axhline(0.5,color=NAVY,lw=2,xmin=0.02,xmax=0.98)
events=[(0.08,"Sep-24\nPM E-DRIVE\nRs10,900cr"),(0.28,"FY26\nRecord:5.89m\n+24%, EPS76"),(0.5,"Jul-26\ne-2W subsidy\nreview"),
 (0.7,"FY27E\nEPS Rs121\n(+60%)"),(0.9,"FY27-32\nEV scale +\nNorton ramp")]
for x,t in events:
    ax.scatter(x,0.5,s=90,color=GOLD,zorder=3,transform=ax.transAxes)
    ax.annotate(t,(x,0.5),xytext=(0,14 if events.index((x,t))%2==0 else -34),textcoords="offset points",ha="center",fontsize=7,transform=ax.transAxes)
ax.set_title("Policy & catalyst timeline",color=NAVY,weight="bold",fontsize=9.5,loc="left")
save("c_timeline.png")

# 19. Scenario bars
fig,ax=plt.subplots(figsize=(4.6,2.4))
sc=["Bear","Base","Bull"]; tp=[3102,3971,5344]; col=[RED,NAVY,GREEN]
b=ax.bar(sc,tp,color=col,alpha=0.85,width=0.55)
ax.axhline(3315,color=GREY,ls="--",lw=1.2); ax.annotate("CMP 3,315",(2.3,3315),fontsize=7,color=GREY)
for i,v in enumerate(tp):
    up=(v/3315-1)*100; ax.annotate(f"{v:,}\n({up:+.0f}%)",(i,v),xytext=(0,4),textcoords="offset points",ha="center",fontsize=7.5,weight="bold")
ax.set_title("Scenario target prices (INR/sh)",color=NAVY,weight="bold",fontsize=9.5,loc="left"); ax.set_ylim(0,6000)
for s in ["top","right"]: ax.spines[s].set_visible(False)
save("c_scenario.png")
print("charts 16-19 done")
