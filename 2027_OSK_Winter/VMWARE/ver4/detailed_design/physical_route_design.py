"""Ver4.1: synthetic high-fiber physical route and termination design.
Run from this directory; inputs snapshot is Ver4.0. No hardware measurement.
"""
from pathlib import Path
from collections import defaultdict
from itertools import combinations
import csv
import matplotlib.pyplot as plt

INPUT, OUT = Path("inputs"), Path("results")
OUT.mkdir(exist_ok=True)
def read(name):
    with (INPUT/name).open(encoding="utf-8",newline="") as f:
        return list(csv.DictReader(f))
def write(name, rows):
    assert rows
    with (OUT/name).open("w",encoding="utf-8",newline="") as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0])); w.writeheader();w.writerows(rows)
def fmt(s): return "|".join(sorted(s))
def manhattan(a,b): return abs(a[0]-b[0])+abs(a[1]-b[1])
def length(points): return sum(manhattan(a,b) for a,b in zip(points,points[1:]))
def coords(points): return "|".join(f"{x}:{y}" for x,y in points)
def pct(n,d): return round(100*n/d,6)
links={r["logical_link_id"]:r for r in read("vmware_uplinks.csv")}
assert set(links)=={f"S{s}L{l}" for s in (1,2) for l in range(1,5)}
rack={"S1":(0,4),"S2":(0,8),"L1":(60,2),"L2":(60,6),"L3":(60,10),"L4":(60,14)}
# Fixed hypothetical 60 m x 21 m floor plan, not the GNS3 canvas.
corridors={
 "A": {"points":[(5,0),(30,0),(55,0)],"panels":("PP-SA","PP-LA")},
 "B": {"points":[(5,16),(5,21),(55,21),(55,16)],"panels":("PP-SB","PP-LB")},
}
TRUNK_SLACK_M=2.0 # 1 m at each end, outside tray route length
FURCATION_LEG_M=0.84 # reference geometry only, not selected part
JUMPER_SLACK_M=1.0
GROUPS=defaultdict(list)
for r in read("trunk_mapping.csv"):
    if r["case"] in ("B24","A48","B48","X96"):
        GROUPS[r["case"]].append((r["cable_id"],int(r["fiber_count"]),r["logical_links"].split("|")))
# 24F control uses equivalent bank termination architecture (not Ver4.0 panel BOM).
variants={
 "B24_shared":("B24",["A","A","A","A"]),
 "B24_split":("B24",["A","B","A","B"]),
 "A48_shared":("A48",["A","A"]),
 "A48_split":("A48",["A","B"]),
 "B48_shared":("B48",["A","A"]),
 "B48_split":("B48",["A","B"]),
 "X96_single":("X96",["A"]),
}
def reachable(failed):
    alive=set(links)-set(failed)
    return sum(any(f"S{s}L{i}" in alive and f"S{s}L{j}" in alive for s in (1,2))
               for i,j in combinations(range(1,5),2))
trunks=[]; routes=[]; ports=[]; pins=[]; bom=[]; events=[]; summary=[]; checks=[]; routeuse=[]
for case,(group,assign) in variants.items():
    resources=defaultdict(set); used_panels=defaultdict(int); used_trays=defaultdict(set)
    case_trunks=[]; case_ports=[]; case_routes=[]
    def add(res, affected): resources[res].update(affected)
    assert len(GROUPS[group])==len(assign)
    for (cid,f,ls),rail in zip(GROUPS[group],assign):
        assert f==12*len(ls)
        route=corridors[rail]; ps=route["points"]; pa,pb=route["panels"]
        path_m=length(ps); jacket_m=path_m+TRUNK_SLACK_M
        segnames=[f"{rail}-T{i}" for i in range(1,len(ps))]
        tr=dict(case=case,cable_id=cid,fibers=f,active_fibers=8*len(ls),spare_fibers=4*len(ls),
                corridor=rail,spine_panel=pa,leaf_panel=pb,logical_links=fmt(ls),
                path_m=path_m,jacket_order_m=jacket_m,furcation_leg_each_m=FURCATION_LEG_M,
                legs_each_end=len(ls),total_integral_leg_m=2*len(ls)*FURCATION_LEG_M,
                segments=fmt(segnames),construction="OS2 12F banks; composite jacket; MPO12/APC terminations")
        case_trunks.append(tr)
        add("CABLE:"+cid,ls);add("CORRIDOR:"+rail,ls)
        for side,panel in (("A",pa),("B",pb)):
            add("FURCATION:"+cid+"-"+side,ls);add("PANEL:"+panel,ls)
        for i,(a,b) in enumerate(zip(ps,ps[1:]),1):
            seg=f"{rail}-T{i}"; tray="TR-"+seg
            add("SEGMENT:"+seg,ls);add("TRAY:"+tray,ls);used_trays[tray].add(cid)
            case_routes.append(dict(case=case,assembly=cid,route_role="trunk",corridor=rail,segment=seg,
                tray=tray,geometry=coords([a,b]),route_m=manhattan(a,b),logical_links=fmt(ls)))
        for bank,li in enumerate(ls,1):
            s,l=li[:2],li[2:]; vm=links[li]
            # Panel ports are independent adapter positions; jumper side selected to mate with optic and trunk.
            rows=[]
            for end,dev,panel,point in (("S",s,pa,ps[0]),("L",l,pb,ps[-1])):
                used_panels[panel]+=1; slot=used_panels[panel]
                # Independent rack drops on separate corridor trays; common physical rack entry modeled only as stress.
                p=rack[dev]; path=[point,(p[0],point[1]),p]
                drop=f"{rail}-{dev}-DROP"; tray="TR-"+drop; jumper=f"{cid}-B{bank}-{end}-J"
                dist=length(path)
                for res in ("SEGMENT:"+drop,"TRAY:"+tray,"JUMPER:"+jumper,
                            f"ADAPTER:{panel}:P{slot:02}",f"OPTIC:{dev}:{li}"):
                    add(res,[li])
                used_trays[tray].add(jumper)
                add("COMMON_RACK_ENTRY:"+dev,[li])
                case_routes.append(dict(case=case,assembly=jumper,route_role="jumper",corridor=rail,segment=drop,
                     tray=tray,geometry=coords(path),route_m=dist,logical_links=li))
                rows.append((panel,slot,jumper,dist+JUMPER_SLACK_M))
            a,b=rows
            port=dict(case=case,**vm,cable_id=cid,bank=bank,corridor=rail,
                      spine_panel=a[0],spine_adapter=a[1],spine_jumper=a[2],spine_jumper_m=a[3],
                      leaf_panel=b[0],leaf_adapter=b[1],leaf_jumper=b[2],leaf_jumper_m=b[3],
                      trunk_jacket_order_m=jacket_m,integral_leg_total_m=2*FURCATION_LEG_M,
                      channel_fiber_m=round(jacket_m+2*FURCATION_LEG_M+a[3]+b[3],3),
                      connector_mated_pairs=4,splices_assumed=0,
                      polarity="S jumper straight; trunk straight; L jumper reverse; effective p->13-p")
            case_ports.append(port)
            for p in range(1,13):
                q=13-p; active=p<=4 or p>=9
                pins.append(dict(case=case,logical_link_id=li,cable_id=cid,bank=bank,
                    fiber_id=f"{cid}-F{(bank-1)*12+p:03}",spine_optic_pin=p,spine_panel_pin=p,
                    trunk_a_bank_pin=p,trunk_b_bank_pin=p,leaf_panel_pin=p,leaf_optic_pin=q,
                    direction="S->L" if p<=4 else "L->S" if p>=9 else "spare",
                    lane=p if p<=4 else q if p>=9 else "",active=int(active)))
    assert len(case_ports)==8 and {p["logical_link_id"] for p in case_ports}==set(links)
    assert sum(used_panels.values())==16
    assert all(n<=8 for n in used_panels.values()) # explicit 8-port logical panel capacity assumption
    fp=[p for p in pins if p["case"]==case]
    assert len(fp)==96 and sum(p["active"] for p in fp)==64
    assert len({p["fiber_id"] for p in fp})==96
    assert all(p["spine_optic_pin"]+p["leaf_optic_pin"]==13 for p in fp)
    assert reachable(set())==6
    for rr in case_routes:
        points=[tuple(map(float,p.split(":"))) for p in rr["geometry"].split("|")]
        assert length(points)==rr["route_m"]
        assert all(a[0]==b[0] or a[1]==b[1] for a,b in zip(points,points[1:]))
    assert all(len({r["route_m"] for r in case_routes if r["tray"]==t})==1 for t in used_trays)
    # Validate each link exactly once in every required physical dependency class.
    for li in links:
        for typ,n in {"CABLE":1,"CORRIDOR":1,"FURCATION":2,"PANEL":2,"JUMPER":2,"ADAPTER":2,
                      "OPTIC":2,"COMMON_RACK_ENTRY":2}.items():
            assert sum(li in ls for key,ls in resources.items() if key.split(":")[0]==typ)==n
    es=[]
    for res,ls in sorted(resources.items()):
        typ=res.split(":")[0]; alive=8-len(ls); r=reachable(ls)
        e=dict(case=case,resource=res,resource_type=typ,scope="stress_shared_rack_entry" if typ=="COMMON_RACK_ENTRY" else "base_separate_drops",
               failed_links=fmt(ls),failed_count=len(ls),remaining_uplink_Gbps=400*alive,
               remaining_capacity_pct=pct(alive,8),reachable_pairs=r,pair_reachability_pct=pct(r,6))
        es.append(e)
    base=[e for e in es if e["scope"]=="base_separate_drops"]
    cab=[e for e in base if e["resource_type"]=="CABLE"]
    stress=[e for e in es if e["scope"]=="stress_shared_rack_entry"]
    # Cross-check cable fault outcomes against actual Ver3 test 3/4/5/6 group.
    target={"B24":("T3",{"S1L1","S1L2"},6),"A48":("T4",{"S1L1","S2L1","S1L2","S2L2"},1),
            "B48":("T5",{f"S1L{i}" for i in range(1,5)},6),"X96":("T6",set(links),0)}[group]
    c=[e for e in cab if set(e["failed_links"].split("|"))==target[1]]
    assert len(c)==1 and c[0]["reachable_pairs"]==target[2]
    checks.append(dict(case=case,test=target[0],failed_links=c[0]["failed_links"],predicted_pairs=c[0]["reachable_pairs"],gns3_observed_pairs=target[2]))
    r=dict(case=case,trunks=len(case_trunks),installed_fibers=96,active_fibers=64,spare_fibers=32,
           corridor_count=len(set(assign)),trunk_route_m=sum(t["path_m"] for t in case_trunks),
           trunk_order_m=sum(t["jacket_order_m"] for t in case_trunks),
           integral_furcation_leg_m=round(sum(t["total_integral_leg_m"] for t in case_trunks),3),
           jumper_order_m=sum(p["spine_jumper_m"]+p["leaf_jumper_m"] for p in case_ports),
           max_channel_fiber_m=max(p["channel_fiber_m"] for p in case_ports),panels=len(used_panels),
           adapters=sum(used_panels.values()),base_events=len(base),unique_base_failed_sets=len({e["failed_links"] for e in base}),
           worst_cable_pct=min(e["pair_reachability_pct"] for e in cab),
           worst_base_pct=min(e["pair_reachability_pct"] for e in base),
           worst_with_rack_entry_pct=min(e["pair_reachability_pct"] for e in es),
           worst_base_resources=fmt(e["resource"] for e in base if e["reachable_pairs"]==min(x["reachable_pairs"] for x in base)))
    summary.append(r);trunks+=case_trunks;ports+=case_ports;routes+=case_routes;events+=es
    for tray,assemblies in sorted(used_trays.items()):
        routeuse.append(dict(case=case,tray=tray,route_m=next(x["route_m"] for x in case_routes if x["tray"]==tray),assemblies=fmt(assemblies),assembly_count=len(assemblies),
                             occupancy_pct="TBD Ver5",basis="separate physical trays assumed; jacket diameters pending"))
    items=[("high-fiber trunk assemblies",len(case_trunks),"ea"),("trunk jacket order length",r["trunk_order_m"],"m"),
           ("integral furcation assemblies",2*len(case_trunks),"ends"),("integral MPO12/APC branch legs",16,"legs"),
           ("integral trunk MPO12/APC connectors",16,"connectors"),("MPO12/APC jumpers",16,"ea"),
           ("jumper length",r["jumper_order_m"],"m"),("jumper connectors",32,"connectors"),
           ("MPO12 panel adapters",16,"ea"),("8-slot logical patch panels",r["panels"],"ea"),
           ("DR4 uplink optics",16,"ea"),("tray sections modeled",len(used_trays),"sections")]
    bom.extend(dict(case=case,item=i,quantity=q,unit=u,basis="concept design; product compatibility to confirm") for i,q,u in items)
assert len(ports)==56 and len(pins)==672 and len(checks)==7
expect={"B24_shared":(100,0,0),"B24_split":(100,100,50),"A48_shared":(round(100/6,6),0,0),
        "A48_split":(round(100/6,6),round(100/6,6),round(100/6,6)),"B48_shared":(100,0,0),
        "B48_split":(100,100,50),"X96_single":(0,0,0)}
for r in summary:
    assert tuple(r[k] for k in ("worst_cable_pct","worst_base_pct","worst_with_rack_entry_pct"))==expect[r["case"]]
for name,data in [("trunks.csv",trunks),("route_segments.csv",routes),("link_channels.csv",ports),("fiber_pin_map.csv",pins),
                  ("bom.csv",bom),("resource_failures.csv",events),("summary.csv",summary),("gns3_crosscheck.csv",checks),("tray_inventory.csv",routeuse)]:
    write(name,data)
print(f"PASS: {len(summary)} variants; {len(ports)} channels; {len(pins)} fibers; {len(events)} resource cuts; {len(checks)} GNS3 case comparisons")
for r in summary:
    print(r["case"],"trunk m",r["trunk_order_m"],"jumpers m",r["jumper_order_m"],"worst %",r["worst_cable_pct"],r["worst_base_pct"],r["worst_with_rack_entry_pct"])
plt.rcParams["svg.fonttype"]="none"
plt.rcParams["svg.hashsalt"]="ver4.1"
colors={"A":"#0072B2","B":"#D55E00"}
fig,axs=plt.subplots(2,2,figsize=(12,7),layout="constrained")
for ax,case in zip(axs.flat,["A48_split","B48_shared","B48_split","X96_single"]):
    for rail,rd in corridors.items():
        ps=rd["points"];ax.plot(*zip(*ps),color=colors[rail],lw=1.3,ls="--",alpha=.4)
    for rail in corridors:
        count=sum(x["corridor"]==rail for x in trunks if x["case"]==case)
        if not count: continue
        ps=corridors[rail]["points"]
        ax.plot(*zip(*ps),color=colors[rail],lw=4,alpha=.55)
        ax.text(27,ps[1][1]+1.1,f"{count} trunk(s)",ha="center",fontsize=9)
    for r in [x for x in routes if x["case"]==case and x["route_role"]=="jumper"]:
        ps=[tuple(map(float,p.split(":"))) for p in r["geometry"].split("|")]
        ax.plot(*zip(*ps),color=colors[r["corridor"]],lw=1.3,alpha=.5)
    for n,(x,y) in rack.items():
        ax.scatter(x,y,c="#344054",marker="s",s=60,zorder=5);ax.text(x+(1 if x==0 else -1),y,n,ha="left" if x==0 else "right",va="center",fontsize=9)
    for rail,rd in corridors.items():
        for p,panel in zip((rd["points"][0],rd["points"][-1]),rd["panels"]):
            ax.scatter(*p,c=colors[rail],marker="D",s=37,zorder=5);ax.text(p[0],p[1]-1.5,panel,ha="center",fontsize=8)
    ax.set(title=case.replace("_"," "),xlim=(-3,63),ylim=(-3,24),aspect="equal",xlabel="x (m)",ylabel="y (m)")
    ax.grid(alpha=.15)
fig.suptitle("Synthetic floor plan: separate corridors and panel banks (not as-built)")
fig.savefig(OUT/"route_layout.svg",metadata={"Date":None});plt.show()
fig,ax=plt.subplots(figsize=(11,4.7),layout="constrained");x=list(range(len(summary)))
for j,(key,label,color) in enumerate([("worst_cable_pct","Cable only","#0072B2"),("worst_base_pct","All base resources","#009E73"),("worst_with_rack_entry_pct","Including shared rack entry","#D55E00")]):
    ax.bar([i+(j-1)*.25 for i in x],[r[key] for r in summary],width=.23,label=label,color=color)
ax.set(xticks=x,xticklabels=[r["case"].replace("_","\n") for r in summary],ylim=(0,107),ylabel="Worst reachability (%)",title="Single resource cuts: physical separation matters")
ax.legend(loc="upper right");ax.grid(axis="y",alpha=.2);fig.savefig(OUT/"failure_comparison.svg",metadata={"Date":None});plt.show()
