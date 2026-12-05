"""Rebuild Ver4 inventories, generate bank models, and enforce the pre-route gate."""
from collections import defaultdict
from ipaddress import ip_interface
from pathlib import Path

from baseline import LINKS, REF, RATES, reachable_map, require, rows, verify, write

ORIGINAL_TO_CASE = dict(C="C12", A="A24", B="B24")
HIGH = {
    "A48": (("S1L1","S2L1","S1L2","S2L2"), ("S1L3","S2L3","S1L4","S2L4")),
    "B48": (LINKS[:4], LINKS[4:]),
    "X96": (LINKS,),
}
SOURCE = REF/"ver4_inputs"
EXPECTED = REF/"ver4_expected"

def split(v):
    return v.split("|") if v else []

def assignments():
    """Return inherited static link groups, in bank order, regardless of new route choice."""
    result = {}
    inherited=rows(SOURCE/"trunks.csv")
    for old,case in ORIGINAL_TO_CASE.items():
        result[case]=[
            dict(cable_id=t["id"], logical_links=split(t["links"]),
                 fiber_count=int(t["fiber_count"]),banks=len(split(t["links"])))
            for t in inherited if t["case"]==old]
    for case, groups in HIGH.items():
        result[case]=[dict(cable_id=f"H{i}",logical_links=list(g),fiber_count=12*len(g),banks=len(g))
                      for i,g in enumerate(groups,1)]
    return result

def _historical_maps():
    ip={(r["device"],r["interface"]):r["ipv4_cidr"] for r in rows(SOURCE/"vmware_ip_address.csv")}
    links={}
    for link in rows(SOURCE/"vmware_link_mapping.csv"):
        if link["link_type"]!="spine_leaf":
            continue
        spine,sp,leaf,lp = (link[s] for s in ("source_node","source_port","destination_node","destination_port"))
        s=int(spine[-1]); l=int(leaf[-1])
        lid=f"S{s}L{l}"
        a,b=ip[spine,sp],ip[leaf,lp]
        require(lid not in links and sp==f"eth{l-1}" and lp==f"eth{s-1}" and
                ip_interface(a).network==ip_interface(b).network, f"endpoint/interface mismatch: {lid}")
        links[lid]=dict(logical_link_id=lid,spine_vmware=spine,spine_interface=sp,
               leaf_vmware=leaf,leaf_interface=lp,spine_ipv4=a,leaf_ipv4=b,
               vmware_subnet=str(ip_interface(a).network),nominal_Gbps=RATES)
    require(set(links)==set(LINKS),"unexpected reference logical link inventory")
    old_ports = {(ORIGINAL_TO_CASE[p["case"]],p["logical_link_id"]):p for p in rows(SOURCE/"port_mapping.csv")}
    old_trunks = {(ORIGINAL_TO_CASE[t["case"]],t["id"]):t for t in rows(SOURCE/"trunks.csv")}
    segments={r["segment_id"]:float(r["length_m_assumed"]) for r in rows(SOURCE/"route_segments.csv")}
    trunks=[]; ports=[]; fibers=[]; risks=defaultdict(set); bank_records=[]; optical_records=[]
    for case, config in assignments().items():
        for t in config:
            cid, lds, F = (t[k] for k in ("cable_id","logical_links","fiber_count"))
            legacy=old_trunks.get((case,cid))
            kind="historical_logical_mapping" if legacy else "assumed_bank_concept_not_a_connector_datasheet"
            if legacy:
                require(sum(segments[k] for k in split(legacy["segments"]))==float(legacy["length_m"]),
                        f"{case}/{cid}: legacy segment lengths disagree")
                require(F==12*len(lds) and int(legacy["active_fibers"])==8*len(lds)
                        and int(legacy["inactive_fibers"])==4*len(lds), f"{case}/{cid}: legacy fiber counts")
            trunks.append(dict(case=case,cable_id=cid,logical_links="|".join(lds),fiber_count=F,
                   active_fibers=8*len(lds),spare_fibers=4*len(lds),length_m_assumed=float(legacy["length_m"]) if legacy else "",
                   segments=legacy["segments"] if legacy else "",trays=legacy["trays"] if legacy else "",
                   panels=legacy["panels"] if legacy else "",branch_leg_m_assumed=float(legacy["fan_out_leg_m"]) if legacy else "",
                   connector_design=legacy["connector"] if legacy else "multi-MPO-12 bank concept; termination TBD",
                   evidence="inherited_research_design_unverified_hardware" if legacy else "concept_only_route_and_connector_TBD"))
            optical_records.append(dict(case=case,cable_id=cid,banks=len(lds),fibers=F,
                active_fibers=8*len(lds),spare_fibers=4*len(lds),end_a="A: Spine distribution",end_b="B: Leaf distribution",
                trunk_detail_evidence=kind,supplier_model="TBD",trunk_length_source="new route model",
                source="Ver4 topology and design bank allocation; not physically verified"))
            for bank,lid in enumerate(lds,1):
                vm=links[lid]; s,l=map(int,(lid[1],lid[3]))
                op=old_ports.get((case,lid))
                sa=f"Spine-{s}:P{l}"; lb=f"Leaf-{l}:P{s}"
                if op:
                    require((op["cable_id"],int(op["bank"]),op["spine_interface"],op["leaf_interface"],
                         op["spine_port_id"],op["leaf_port_id"])==(cid,bank,vm["spine_interface"],vm["leaf_interface"],sa,lb),
                         f"historical port or bank mismatch {case} {lid}")
                pa,pb=(op["spine_panel"],op["leaf_panel"]) if op else ("","")
                fo_a,fo_b=(op["fan_out_a"],op["fan_out_b"]) if op else ("","")
                segments_a, trays = (op["route"],op["tray_ids"]) if op else ("","")
                tags=[f"CABLE:{cid}"]+[f"SEGMENT:{x}" for x in split(segments_a)]
                tags += [f"TRAY:{x}" for x in split(trays)]
                tags += [f"PANEL:{x}" for x in (pa,pb) if x]
                if op:
                    require(set(tags)==set(split(op["srlg_ids"])),f"{case}/{lid}: historical physical tags disagree")
                for tag in tags:
                    risks[case,tag].add(lid)
                ports.append(dict(case=case,**vm,cable_id=cid,bank=bank,spine_optic=sa,leaf_optic=lb,
                   prior_research_subnet=op["ipv4_subnet"] if op else "",fanout_a=fo_a,fanout_b=fo_b,
                   segments=segments_a,trays=trays,panels="|".join(x for x in (pa,pb) if x),
                   resource_scope="cable_panel_tray_segment" if op else "cable_only_route_TBD"))
                bank_records.append(dict(case=case,cable_id=cid,bank=bank,logical_link_id=lid,
                   a_mpo12_port=sa,b_mpo12_port=lb,both_end_tx_positions="1|2|3|4",
                   both_end_rx_positions="9|10|11|12",both_end_spare_positions="5|6|7|8",
                   end_to_end_mapping="p -> 13-p",
                   a_fanout=(fo_a or f"{cid}-A:breakout") if F>12 else "direct",
                   b_fanout=(fo_b or f"{cid}-B:breakout") if F>12 else "direct",
                   branch_location="A and B distribution ends" if F>12 else "none",
                   legacy_a_patch_panel=pa,legacy_b_patch_panel=pb,
                   new_panel_cassette_slots="refer to graph route-specific assignment",
                   bank_to_optic_evidence=kind,source="Ver4 logical pinout; field polarity/keying TBD"))
                for p in range(1,13):
                    q=13-p
                    active=p<=4 or p>=9
                    prefix="B" if not op else ("R" if F==24 else "")
                    pos=f"{prefix}{bank}P{p}" if prefix else str(p)
                    fibers.append(dict(case=case,fiber_id=f"{cid}-F{12*(bank-1)+p:02}",cable_id=cid,
                        logical_link_id=lid,active=active,trunk_a_position=pos,trunk_b_position=(str(q) if F==12 else pos),
                        spine_txvr=sa,spine_mpo_position=p,leaf_txvr=lb,leaf_mpo_position=q,
                        direction="Spine→Leaf" if p<=4 else ("Leaf→Spine" if p>=9 else ""),
                        lane=min(p,q) if active else "",
                        evidence="inherited_logical_pin_map" if op else "conceptual_bank_not_connector_pinout"))
    expected_srlg={(ORIGINAL_TO_CASE[r["case"]],r["srlg_id"]):set(split(r["logical_links"]))
                   for r in rows(SOURCE/"srlg_mapping.csv")}
    require(expected_srlg=={k:v for k,v in risks.items() if k[0] in ORIGINAL_TO_CASE.values()},
        "Historical physical-resource risk sets disagree with the independently stored SRLG input.")
    return trunks,ports,fibers,risks,bank_records,optical_records

def validate_maps(trunks, ports, fibers):
    both=lambda r:(r["case"],r["cable_id"])
    for key in ("trunk_a_position","trunk_b_position","fiber_id"):
        require(len({both(r)+(r[key],) for r in fibers})==len(fibers), f"collision at {key}")
    endpoint_seen=set()
    cases=defaultdict(set)
    by_link=defaultdict(list)
    by_cable=defaultdict(list)
    for f in fibers:
        by_link[f["case"],f["logical_link_id"]].append(f)
        by_cable[both(f)].append(f)
    for t in trunks:
        expected=t["fiber_count"]
        fs=by_cable[both(t)]
        require(len(fs)==expected and sum(f["active"] for f in fs)==t["active_fibers"]
                and sum(not f["active"] for f in fs)==t["spare_fibers"],
                f"{both(t)}: bank fiber occupancy")
    for p in ports:
        lid=p["logical_link_id"]; case=p["case"]
        require(lid not in cases[case],f"duplicate bank assignment {case}/{lid}")
        cases[case].add(lid)
        for key in ("spine_optic","leaf_optic"):
            ep=(case,p[key])
            require(ep not in endpoint_seen,f"optic endpoint reused {ep}")
            endpoint_seen.add(ep)
        bank=by_link[case,lid]
        require(len(bank)==12 and {r["spine_mpo_position"] for r in bank}==set(range(1,13)),
                f"{case}/{lid}: 12F bank incomplete")
        for f in bank:
            a,b=f["spine_mpo_position"],f["leaf_mpo_position"]
            role=lambda pos:"Tx" if pos<=4 else "Rx" if pos>=9 else "Spare"
            require(a+b==13 and f["cable_id"]==p["cable_id"] and f["spine_txvr"]==p["spine_optic"]
                 and f["leaf_txvr"]==p["leaf_optic"],f"bad bank polarity/terminal: {f}")
            require((role(a),role(b)) in {("Tx","Rx"),("Rx","Tx"),("Spare","Spare")}
                    and (min(a,b)==f["lane"] if f["active"] else f["lane"]==""),
                    f"bad lane map: {f}")
    require(all(ls==set(LINKS) for ls in cases.values()) and len(cases)==6,"incomplete case assignments")
    require(len({both(r)+(r["bank"],) for r in ports})==len(ports),"duplicate physical bank")

def regression_ver4():
    trunks,ports,fibers,risks,banks,optical = _historical_maps()
    validate_maps(trunks,ports,fibers)
    events=[]
    for (case,label), affected in sorted(risks.items()):
        n=sum(reachable_map(affected).values())
        k=len(affected)
        events.append(dict(case=case,resource=label,resource_type=label.split(":",1)[0],
            failed_links="|".join(sorted(affected)),failed_count=k,remaining_uplink_Gbps=400*(8-k),
            remaining_capacity_pct=100*(8-k)/8,reachable_pairs=n,pair_reachability_pct=100*n/6))
    checks = [
      ("trunk_mapping.csv",trunks,("case","cable_id"),21),
      ("port_mapping.csv",ports,("case","logical_link_id"),48),
      ("fiber_mapping.csv",fibers,("case","fiber_id"),576),
      ("resource_failures.csv",events,("case","resource"),63),
    ]
    for name,result,key,count in checks:
        require(verify(result,EXPECTED/name,key)==count,f"{name} regression row count not {count}")
    return banks,optical,fibers,events

def run(out):
    out=Path(out)
    banks,optical,fibers,events=regression_ver4()
    write(out/"physical_banks.csv",banks)
    write(out/"physical_trunks.csv",optical)
    write(out/"physical_fibers.csv",fibers)
    write(out/"regression_ver4_63.csv",events)
    print("[2] Ver4 포트 48행, 심선 576행, 트렁크 21본, 장애 63건 기준 CSV 전체 열 일치.\n"
          "[2] 6개 구성 모두 포트·핀 유일성과 Tx/Rx/예비 극성 검증. 상용부품 및 시공 사양은 미검증.")
    return optical

if __name__=="__main__":
    run(Path(__file__).parent/"results")
