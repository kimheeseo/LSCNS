"""Ver4.1 focus: B48 shared vs independent corridors; synthetic coordinates."""
from pathlib import Path
from itertools import combinations
import csv
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.lines import Line2D

OUT=Path("results"); OUT.mkdir(exist_ok=True)
SPINES=(1,2); LEAVES=(1,2,3,4); LINK_GBPS=400
LINKS={(s,l) for s in SPINES for l in LEAVES}
PAIRS=list(combinations(LEAVES,2))
GROUPS={"H1":{(1,l) for l in LEAVES},"H2":{(2,l) for l in LEAVES}}
ROUTES={"A":[(5,0),(30,0),(55,0)],"B":[(5,16),(5,21),(55,21),(55,16)]}
PLACEMENTS={"shared":{"H1":"A","H2":"A"},"independent":{"H1":"A","H2":"B"}}
RACKS={"S1":(0,4),"S2":(0,8),**{f"L{i}":(60,2+4*(i-1)) for i in LEAVES}}
C0=len(LINKS)*LINK_GBPS
def dist(points): return sum(abs(x-u)+abs(y-v) for (x,y),(u,v) in zip(points,points[1:]))
def link_name(links): return "|".join(f"S{s}L{l}" for s,l in sorted(links))
def metrics(failed):
    alive=LINKS-failed
    pairs=[(a,b) for a,b in PAIRS if any((s,a) in alive and (s,b) in alive for s in SPINES)]
    return dict(failed_count=len(failed),surviving_links=len(alive),remaining_Gbps=len(alive)*LINK_GBPS,
                capacity_pct=100*len(alive)/len(LINKS),reachable_pairs=len(pairs),reachability_pct=100*len(pairs)/len(PAIRS),
                connected_pairs="|".join(f"L{a}-L{b}" for a,b in pairs))
def resources(case):
    mapping=PLACEMENTS[case]
    res={"normal":set(),"cable:H1":GROUPS["H1"],"cable:H2":GROUPS["H2"]}
    for rail in sorted(set(mapping.values())):
        affected=set().union(*(GROUPS[t] for t,r in mapping.items() if r==rail))
        res["corridor:"+rail]=affected
        res["panel:S"+rail]=affected;res["panel:L"+rail]=affected
        for i in range(1,len(ROUTES[rail])):
            res[f"tray:{rail}-T{i}"]=affected
    for l in LEAVES: res[f"shared_rack_entry:L{l}"]={(s,l) for s in SPINES}
    for s in SPINES: res[f"shared_rack_entry:S{s}"]={(s,l) for l in LEAVES}
    return res
def write(name,rows):
    with (OUT/name).open("w",encoding="utf-8",newline="") as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)

rows=[];trunks=[]
for case,mapping in PLACEMENTS.items():
    for trunk,rail in mapping.items():
        trunks.append(dict(case=case,trunk=trunk,route=rail,fibers=48,active_fibers=32,spare_fibers=16,
                           links=link_name(GROUPS[trunk]),path_m=dist(ROUTES[rail]),order_m=dist(ROUTES[rail])+2,
                           spine_panel="PP-S"+rail,leaf_panel="PP-L"+rail))
    for event,failed in resources(case).items():
        rows.append(dict(case=case,event=event,failed_links=link_name(failed),**metrics(failed)))
write("trunks.csv",trunks);write("failure_results.csv",rows)
assert C0==3200
assert metrics(resources("shared")["corridor:A"])["remaining_Gbps"]==0
assert metrics(resources("independent")["corridor:A"])["remaining_Gbps"]==1600
assert metrics(resources("independent")["corridor:A"])["reachable_pairs"]==6
assert metrics(resources("independent")["shared_rack_entry:L1"])["reachable_pairs"]==3
print(f"Normal: {C0/1000:.1f} Tbps, {len(PAIRS)}/{len(PAIRS)} leaf pairs")
for case in PLACEMENTS:
    print(case, "trunk order length =",sum(t["order_m"] for t in trunks if t["case"]==case),"m")
    for event in ("normal","cable:H1","corridor:A","shared_rack_entry:L1"):
        m=metrics(resources(case)[event]); print(event,m["remaining_Gbps"],"Gbps",m["reachable_pairs"],"/ 6 pairs")

# Same physical plan as Ver4.1: route A 50 m, route B 60 m.
# Shared-tray lines are visually offset only for readability (not separate paths).
colors={"H1":"#1474b8","H2":"#d36a1b"}
fig,axs=plt.subplots(2,2,figsize=(13,6.6),layout="constrained")
def plot(ax,case,cut=False):
    mapping=PLACEMENTS[case]; failed=resources(case)["corridor:A"] if cut else set()
    for rail,points in ROUTES.items():
        ax.plot(*zip(*points),color="#b0bac5",ls="--",lw=1.6,zorder=1)
    for t,rail in mapping.items():
        col=colors[t]; pts=ROUTES[rail]; dead=GROUPS[t]<=failed
        off=.4 if case=="shared" and t=="H2" else -.4 if case=="shared" else 0
        ax.plot([x for x,y in pts],[y+off for x,y in pts],color="#b8bec5" if dead else col,lw=4,ls="--" if dead else "-",zorder=3)
        for s,l in sorted(GROUPS[t]):
            for dev,panel in [(f"S{s}",pts[0]),(f"L{l}",pts[-1])]:
                x,y=RACKS[dev]; px,py=panel
                drop_x=x+(-1 if t=="H1" else 1) if case=="independent" else x
                ax.plot([px,drop_x,drop_x,x],[py+off,py+off,y,y],color="#b8bec5" if dead else col,lw=.9,alpha=.75,zorder=2,ls="--" if dead else "-")
    for r in sorted(set(mapping.values())):
        for side,p in zip("SL",(ROUTES[r][0],ROUTES[r][-1])):
            ax.scatter(*p,marker="D",s=54,color="#475569",zorder=5)
            ax.text(p[0],p[1]+(-1.8 if r=="A" else 1.4),f"PP-{side}{r}",ha="center",fontsize=8)
    for name,(x,y) in RACKS.items():
        ax.scatter(x,y,marker="s",s=130,color="#164e63",zorder=7)
        ax.text(x+1.4 if x==0 else x-1.4,y,name,ha="left" if x==0 else "right",va="center",fontsize=9,color="#164e63",fontweight="bold")
    if cut:
        ax.scatter(30,0,marker="X",s=240,c="#c92a35",zorder=10)
        ax.text(30,2,"Corridor A cut",ha="center",color="#c92a35",fontweight="bold")
    else:
        ax.text(30,2,"A: 50 m"+(" (2 trunks)" if case=="shared" else " (H1)"),ha="center",fontsize=10)
    ax.text(30,22.4,"B: 60 m"+(" (unused)" if case=="shared" else " (H2)"),ha="center",fontsize=10,color="#64748b" if case=="shared" else colors["H2"])
    m=metrics(failed)
    order=sum(t["order_m"] for t in trunks if t["case"]==case)
    ax.set_title(f"{case.capitalize()} | {'A cut' if cut else 'Normal'}\n{m['remaining_Gbps']/1000:.1f} Tbps · {m['reachable_pairs']}/6 pairs · {order} m ordered",fontsize=12,fontweight="bold")
    ax.set(xlim=(-4,64),ylim=(-3,24),aspect="equal",xlabel="x (m)",ylabel="y (m)")
    ax.grid(alpha=.18)
for ax,c,cut in zip(axs.flat,["shared","independent","shared","independent"],[False,False,True,True]): plot(ax,c,cut)
fig.suptitle("48F × 2: separation of physical routing and shared-risk failures",fontsize=17,fontweight="bold")
fig.legend(handles=[Line2D([0],[0],color=colors["H1"],lw=3,label="H1 / Spine-1"),Line2D([0],[0],color=colors["H2"],lw=3,label="H2 / Spine-2"),Line2D([0],[0],color="#b8bec5",ls="--",lw=2,label="Unused or failed"),Line2D([0],[0],marker="X",color="#c92a35",lw=0,label="Cut")],loc="outside lower center",ncol=4,fontsize=9)
fig.savefig(OUT/"route_separation.png",dpi=150,bbox_inches="tight")
plt.show()

fig,ax=plt.subplots(figsize=(9,4.7),layout="constrained")
cases=["shared","independent"]; labels=["Shared","Independent"]; x=[0,1]
for i,key in enumerate(["capacity_pct","reachability_pct"]):
    vs=[metrics(resources(c)["corridor:A"])[key] for c in cases]
    bars=ax.bar([v+(i-.5)*.34 for v in x],vs,.30,label=["Remaining capacity","Leaf-pair connectivity"][i],color=["#1474b8","#15956b"][i])
    ax.bar_label(bars,fmt="%.0f%%",padding=4)
ax.set(xticks=x,xticklabels=labels,ylim=(0,116),ylabel="Percent (%)",title="Single corridor A cut: capacity vs connectivity")
ax.legend();ax.grid(axis="y",alpha=.2);fig.savefig(OUT/"failure_comparison.png",dpi=150,bbox_inches="tight");plt.show()
