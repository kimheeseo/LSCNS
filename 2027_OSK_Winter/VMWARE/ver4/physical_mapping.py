"""Ver4.0: map MPO fiber allocation and physical resources to VMware logical links."""
from pathlib import Path
from collections import defaultdict, Counter
from itertools import combinations
from ipaddress import ip_interface
import csv
import matplotlib.pyplot as plt

INPUT = Path("inputs")
OUT = Path("results")
OUT.mkdir(exist_ok=True)
def read(name):
    with (INPUT/name).open(encoding="utf-8",newline="") as f:
        return list(csv.DictReader(f))
def write(name,rows):
    with (OUT/name).open("w",encoding="utf-8",newline="") as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)
def split(s):
    return s.split("|") if s else []
def reach(failed):
    active=set(links)-set(failed)
    pairs=[(i,j) for i,j in combinations(range(1,5),2)
           if any(f"S{s}L{i}" in active and f"S{s}L{j}" in active for s in (1,2))]
    return len(pairs)

# Stable physical link ID joins by endpoint and interface, NOT by historical IP.
ip={(r["device"],r["interface"]):r["ipv4_cidr"] for r in read("vmware_ip_address.csv")}
links={}
for r in read("vmware_link_mapping.csv"):
    if r["link_type"]!="spine_leaf": continue
    s=int(r["source_node"][-1]); l=int(r["destination_node"][-1])
    ident=f"S{s}L{l}"
    a=ip[(r["source_node"],r["source_port"])]
    b=ip[(r["destination_node"],r["destination_port"])]
    assert ip_interface(a).network==ip_interface(b).network
    assert ident not in links and r["source_port"]==f"eth{l-1}" and r["destination_port"]==f"eth{s-1}"
    links[ident]=dict(logical_link_id=ident,spine_vmware=r["source_node"],spine_interface=r["source_port"],
                      leaf_vmware=r["destination_node"],leaf_interface=r["destination_port"],
                      spine_ipv4=a,leaf_ipv4=b,vmware_subnet=str(ip_interface(a).network),nominal_Gbps=400)
assert len(links)==8
old_ports=read("port_mapping.csv")
old_trunks=read("trunks.csv")
old_fibers=read("fiber_mapping.csv")
old_srlg=read("srlg_mapping.csv")
segments={r["segment_id"]:r for r in read("route_segments.csv")}
case_order=["C12","A24","B24","A48","B48","X96"]
source_cases={"C12":"C","A24":"A","B24":"B"}
high_cases={
 "A48":[["S1L1","S2L1","S1L2","S2L2"],["S1L3","S2L3","S1L4","S2L4"]],
 "B48":[[f"S1L{l}" for l in range(1,5)],[f"S2L{l}" for l in range(1,5)]],
 "X96":[list(links)]
}
trunks=[]; ports=[]; fibers=[]; resources=defaultdict(set)
for case,old in source_cases.items():
    for t in old_trunks:
        if t["case"]!=old: continue
        assert sum(float(segments[s]["length_m_assumed"]) for s in split(t["segments"]))==float(t["length_m"])
        trunks.append(dict(case=case,cable_id=t["id"],logical_links=t["links"],fiber_count=int(t["fiber_count"]),
                           active_fibers=int(t["active_fibers"]),spare_fibers=int(t["inactive_fibers"]),
                           length_m_assumed=float(t["length_m"]),segments=t["segments"],trays=t["trays"],panels=t["panels"],
                           branch_leg_m_assumed=float(t["fan_out_leg_m"]),connector_design=t["connector"],
                           evidence="inherited_research_design_unverified_hardware"))
    for p in old_ports:
        if p["case"]!=old: continue
        li=p["logical_link_id"]; vm=links[li]
        assert int(p["spine"][-1])==int(vm["spine_vmware"][-1])
        assert p["leaf"]==vm["leaf_vmware"] and p["spine_interface"]==vm["spine_interface"] and p["leaf_interface"]==vm["leaf_interface"]
        ports.append(dict(case=case,**vm,cable_id=p["cable_id"],bank=int(p["bank"]),
                          spine_optic=p["spine_port_id"],leaf_optic=p["leaf_port_id"],
                          prior_research_subnet=p["ipv4_subnet"],fanout_a=p["fan_out_a"],fanout_b=p["fan_out_b"],
                          segments=p["route"],trays=p["tray_ids"],panels="|".join(x for x in (p["spine_panel"],p["leaf_panel"]) if x),
                          resource_scope="cable_panel_tray_segment"))
        for res in split(p["srlg_ids"]): resources[(case,res)].add(li)
    # Check all independently stored physical SRLG memberships against port-derived ones.
    expected={r["srlg_id"]:set(split(r["logical_links"])) for r in old_srlg if r["case"]==old}
    assert expected=={r:v for (c,r),v in resources.items() if c==case}
    for f in old_fibers:
        if f["case"]!=old: continue
        fibers.append(dict(case=case,**{k:v for k,v in f.items() if k!="case"},evidence="inherited_logical_pin_map"))
# For high-count trunks, build logical 12F-bank allocation only, not a verified MPO-48/96 connector.
for case,groups in high_cases.items():
    for j,group in enumerate(groups,1):
        cable=f"H{j}"
        trunks.append(dict(case=case,cable_id=cable,logical_links="|".join(group),fiber_count=12*len(group),
                           active_fibers=8*len(group),spare_fibers=4*len(group),length_m_assumed="",
                           segments="",trays="",panels="",branch_leg_m_assumed="",connector_design="multi-MPO-12 bank concept; termination TBD",
                           evidence="concept_only_route_and_connector_TBD"))
        resources[(case,"CABLE:"+cable)].update(group)
        for bank,li in enumerate(group,1):
            vm=links[li]; s=int(li[1]); l=int(li[3])
            sp=f"Spine-{s}:P{l}"; le=f"Leaf-{l}:P{s}"
            ports.append(dict(case=case,**vm,cable_id=cable,bank=bank,spine_optic=sp,leaf_optic=le,
                             prior_research_subnet="",fanout_a="",fanout_b="",segments="",trays="",panels="",
                             resource_scope="cable_only_route_TBD"))
            for p in range(1,13):
                q=13-p; active=p<=4 or p>=9
                direction="Spine→Leaf" if p<=4 else ("Leaf→Spine" if p>=9 else "")
                lane=p if p<=4 else (q if p>=9 else "")
                fibers.append(dict(case=case,fiber_id=f"{cable}-F{12*(bank-1)+p:02}",cable_id=cable,logical_link_id=li,
                                  active=str(active),trunk_a_position=f"B{bank}P{p}",trunk_b_position=f"B{bank}P{p}",
                                  spine_txvr=sp,spine_mpo_position=p,leaf_txvr=le,leaf_mpo_position=q,
                                  direction=direction,lane=lane,evidence="conceptual_bank_not_connector_pinout"))

# Validate both end pins, no double booking, directions and lanes, 8 active/4 spare per 12F bank.
for c in case_order:
    ps=[p for p in ports if p["case"]==c]; ts=[t for t in trunks if t["case"]==c]; fs=[f for f in fibers if f["case"]==c]
    assert len(ps)==8 and {p["logical_link_id"] for p in ps}==set(links)
    assert len({(p["cable_id"],p["bank"]) for p in ps})==8
    assert len(fs)==96 and len({f["fiber_id"] for f in fs})==96
    for t in ts:
        ff=[f for f in fs if f["cable_id"]==t["cable_id"]]
        assert len(ff)==t["fiber_count"] and sum(f["active"]=="True" for f in ff)==t["active_fibers"]
        assert len({f["trunk_a_position"] for f in ff})==len(ff)==len({f["trunk_b_position"] for f in ff})
    for p in ps:
        ff=[f for f in fs if f["logical_link_id"]==p["logical_link_id"]]
        assert len(ff)==12 and {int(f["spine_mpo_position"]) for f in ff}==set(range(1,13))
        for f in ff:
            a=int(f["spine_mpo_position"]); b=int(f["leaf_mpo_position"])
            assert a+b==13 and f["cable_id"]==p["cable_id"]
            assert f["spine_txvr"]==p["spine_optic"] and f["leaf_txvr"]==p["leaf_optic"]
            assert (f["active"]=="True")== (a<=4 or a>=9)
            assert f["direction"]==("Spine→Leaf" if a<=4 else ("Leaf→Spine" if a>=9 else ""))
            if a<=4: assert int(f["lane"])==a
            elif a>=9: assert int(f["lane"])==b
            else: assert not f["lane"]

# Resources are individual counterfactual cuts; identical link sets are aliases, not independent probabilities.
events=[]
for (c,res),failed in sorted(resources.items()):
    n=reach(failed); k=len(failed)
    events.append(dict(case=c,resource=res,resource_type=res.split(":")[0],failed_links="|".join(sorted(failed)),
                       failed_count=k,remaining_uplink_Gbps=400*(8-k),remaining_capacity_pct=100*(8-k)/8,
                       reachable_pairs=n,pair_reachability_pct=100*n/6))
summary=[]
for c in case_order:
    ts=[t for t in trunks if t["case"]==c]
    es=[e for e in events if e["case"]==c]; ce=[e for e in es if e["resource_type"]=="CABLE"]
    known=c in source_cases
    summary.append(dict(case=c,trunk_count=len(ts),fibers_installed=sum(t["fiber_count"] for t in ts),
                        active_fibers=sum(t["active_fibers"] for t in ts),spares=sum(t["spare_fibers"] for t in ts),
                        dr4_optics=16,vmware_hosts=8,access_optical_bom_included=False,
                        trunk_length_m_assumed=sum(t["length_m_assumed"] for t in ts) if known else "",
                        branch_leg_length_m_assumed=sum(2*len(split(t["logical_links"]))*t["branch_leg_m_assumed"] for t in ts) if known else "",
                        single_cable_min_pct=min(e["pair_reachability_pct"] for e in ce),
                        single_cable_mean_pct=sum(e["pair_reachability_pct"] for e in ce)/len(ce),
                        all_modeled_resource_min_pct=min(e["pair_reachability_pct"] for e in es),
                        resource_events=len(es),unique_failed_sets=len({e["failed_links"] for e in es}),
                        resource_scope="cable/panel/tray/segment" if known else "cable only; other resources TBD"))
# Check actual GNS3 scenarios using mapped physical cable, not a hard-coded reachability result.
targets=[("T1","C12",{"S1L1"},6),("T2","A24",{"S1L1","S2L1"},3),
         ("T3","B24",{"S1L1","S1L2"},6),("T4","A48",{"S1L1","S2L1","S1L2","S2L2"},1),
         ("T5","B48",{f"S1L{i}" for i in range(1,5)},6),("T6","X96",set(links),0)]
checks=[]
for test,c,failed,measured in targets:
    matched=[e for e in events if e["case"]==c and e["resource_type"]=="CABLE" and set(split(e["failed_links"]))==failed]
    assert len(matched)==1 and matched[0]["reachable_pairs"]==measured
    checks.append(dict(test=test,case=c,resource=matched[0]["resource"],failed_links=matched[0]["failed_links"],
                       modeled_pairs=matched[0]["reachable_pairs"],gns3_pairs=measured,error_pairs=0))
# Explicit BOM: do not reuse the prior four-host count or invent high-density hardware quantities.
bom=[]
for r in summary:
    c=r["case"]; known=c in source_cases
    old=[x for x in read("bom.csv") if x["case"]==source_cases.get(c)]
    old_qty={x["item"]:x["quantity"] for x in old}
    items=[("Spine switches",2,"units","logical topology"),("Leaf switches",4,"units","logical topology"),
           ("VPCS endpoints",8,"units","VMware topology; access optics excluded"),
           ("400G DR4 uplink optics",16,"modules","two per link; proposed hardware"),
           ("trunk assemblies",r["trunk_count"],"assemblies","bank allocation"),
           ("trunk jacket length",r["trunk_length_m_assumed"],"m","inherited assumed length" if known else "TBD"),
           ("branch leg length",r["branch_leg_length_m_assumed"],"m","inherited assumed length" if known else "TBD"),
           ("fan-out assemblies",old_qty.get("MPO-24 to 2x MPO-12 fan-out",""),"assemblies","inherited design" if known else "TBD"),
           ("MPO-24 panel adapters",old_qty.get("MPO-24 panel adapters",""),"adapters","inherited design" if known else "TBD"),
           ("patch panels",old_qty.get("Patch panels",""),"panels","inherited design" if known else "TBD"),
           ("tray sections",old_qty.get("Cable tray sections",""),"sections","inherited design" if known else "TBD")]
    bom.extend(dict(case=c,item=i,quantity=q,unit=u,basis=b) for i,q,u,b in items)
assert len(ports)==48 and len(fibers)==576 and len(trunks)==21 and len(events)==63
for name,rows in [("vmware_uplinks.csv",list(links.values())),("trunk_mapping.csv",trunks),("port_mapping.csv",ports),
                  ("fiber_mapping.csv",fibers),("resource_failures.csv",events),("configuration_summary.csv",summary),("gns3_crosscheck.csv",checks),("bom_comparison.csv",bom)]:
    write(name,rows)
print("PASS: 8 VMware uplinks; 6 configurations; 48 port rows; 576 fiber rows; 21 cables; 63 resource cuts; 6/6 GNS3 checks.")
for r in summary:
    print(r["case"],"cables",r["trunk_count"],"single-cut worst",round(r["single_cable_min_pct"],2),
          "resource-cut worst",round(r["all_modeled_resource_min_pct"],2),"scope:",r["resource_scope"])
plt.rcParams["svg.fonttype"]="none"
fig,ax=plt.subplots(figsize=(9,4),layout="constrained")
x=list(range(len(summary)))
ax.bar([i-.18 for i in x],[r["single_cable_min_pct"] for r in summary],width=.36,label="Single cable minimum",color="#24799a")
ax.bar([i+.18 for i in x[:3]],[r["all_modeled_resource_min_pct"] for r in summary[:3]],width=.36,label="All mapped resource minimum",color="#da8542")
ax.set(xticks=x,xticklabels=case_order,ylim=(0,105),ylabel="Common-Spine pair reachability (%)",title="Physical mapping: worst single resource cut")
ax.grid(axis="y",alpha=.2);ax.legend()
ax.text(.99,.96,"48F/96F: cable-only; route and panel TBD",transform=ax.transAxes,ha="right",va="top",fontsize=9)
fig.savefig(OUT/"physical_cut_comparison.svg");plt.show()
