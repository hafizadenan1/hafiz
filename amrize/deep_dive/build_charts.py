"""Static charts for the Amrize deep dive. Data: company filings and USGS (see document sources)."""
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
plt.rcParams.update({"font.family":["Times New Roman","Liberation Serif"],"font.size":11,"axes.spines.top":False,
  "axes.spines.right":False,"axes.spines.left":False,"axes.edgecolor":"#bbbbbb","text.color":"#191919","axes.labelcolor":"#666666",
  "xtick.color":"#444444","ytick.color":"#444444"})
B,O,G="#257de0","#f47230","#b9bec6"
def save(f,n): f.savefig(f"charts/{n}.png",dpi=200,bbox_inches="tight",facecolor="white"); plt.close(f)
def hbar(n,labels,vals,cols,fmt,h=2.6,xmax=None):
    f,a=plt.subplots(figsize=(6.5,h)); y=range(len(vals))[::-1]
    a.barh(list(y),vals,color=cols,height=.58); a.set_yticks(list(y),labels); a.set_xticks([]); a.spines["bottom"].set_visible(False)
    a.tick_params(length=0); a.set_xlim(0,xmax or max(vals)*1.18)
    for i,v in zip(y,vals): a.text(v+max(vals)*.012,i,fmt(v),va="center")
    save(f,n)
hbar("fig1_revenue",["Cement","Building Envelope (roofing, walls)","Ready-mix, asphalt, paving, freight","Aggregates (tons x price)"],
     [4389,3301,2993,1672],[B,O,B,B],lambda v:f"${v/1000:.1f}B")
hbar("fig4_margins",["Owens Corning: Roofing","Vulcan: whole company","Amrize: Building Materials","Carlisle: commercial roofing (CCM)","Amrize: Building Envelope"],
     [31.8,29.3,29.2,29.2,22.2],[G,G,B,G,O],lambda v:f"{v:.0f}%",3.0)
yrs=["2021","2022","2023","2024","2025e"]; prod=[91,91.2,89.7,85,84]; imp=[19.9,25,25,23.7,23]
f,a=plt.subplots(figsize=(6.5,3)); a.bar(yrs,prod,color=B,width=.55,label="US production",edgecolor="white",linewidth=1.5)
a.bar(yrs,imp,bottom=prod,color=O,width=.55,label="Imports",edgecolor="white",linewidth=1.5)
for i,(p,m) in enumerate(zip(prod,imp)):
    a.text(i,p/2,f"{p:.0f}",ha="center",va="center",color="white"); a.text(i,p+m/2,f"{m:.0f}",ha="center",va="center",color="#191919")
a.set_yticks([]); a.tick_params(length=0); a.legend(frameon=False,ncol=2,loc="lower center",bbox_to_anchor=(.5,1.0)); save(f,"fig2_supply")
x=["2024","2025","First 9 months\nof 2026"]; c=[6.1,-.1,.3]; g=[9.8,5.3,5.1]
f,a=plt.subplots(figsize=(6.5,3)); w=.34
for k,(v,col,l) in enumerate(((c,B,"Cement"),(g,O,"Aggregates"))):
    xs=[i+(k-.5)*(w+.03) for i in range(3)]; a.bar(xs,v,w,color=col,label=l)
    for X,V in zip(xs,v): a.text(X,max(V,0)+.2,f"{V:+.1f}%",ha="center")
a.axhline(0,color="#888",lw=.8); a.set_xticks(range(3),x); a.set_yticks([]); a.spines["bottom"].set_visible(False); a.tick_params(length=0)
a.legend(frameon=False,ncol=2,loc="lower center",bbox_to_anchor=(.5,1.0)); save(f,"fig3_price")
