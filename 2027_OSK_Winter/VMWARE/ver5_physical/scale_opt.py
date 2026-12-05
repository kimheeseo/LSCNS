"""Stages 5–6: repeat a synthetic tray graph and test simple rules before search."""
import csv
import itertools as it
import math
import random
import statistics as st
from collections import Counter, defaultdict
from functools import lru_cache
from pathlib import Path

INPUT = Path(__file__).resolve().parent / "inputs"
SCOPES = ("cable_only", "all_single_resources")
RULES = ("leaf", "spine", "random")
SIZES = ((2,4),(4,16),(8,32),(8,64))
BANKS = (1,2,4,8)
EDGE_FIELDS = ("edge_id","node_a","node_b","kind","horizontal_m","vertical_m","usable_area_mm2",
               "inside_width_mm","min_bend_mm","srlgs","basis")


def parameters(filename):
    with (INPUT/filename).open(encoding="utf-8") as f:
        return {r["parameter"]:float(r["value"]) for r in csv.DictReader(f)}


def write_csv(path, rows, fields=None):
    rows = list(rows)
    with path.open("w", newline="", encoding="utf-8") as f:
        wf = csv.DictWriter(f, fields or tuple(rows[0]))
        wf.writeheader()
        wf.writerows(rows)


def group_links(s_count, l_count, capacities, rule, seed, affinity=None):
    links = [(s,l) for s in range(s_count) for l in range(l_count)]
    if rule == "leaf":
        links.sort(key=lambda x:(x[1],x[0]))
    elif rule == "route":
        links.sort(key=lambda x:(affinity[x],x[1],x[0]))
    elif rule == "random":
        random.Random(seed).shuffle(links)
    return tuple(tuple(links[a:a+b]) for a,b in zip(it.accumulate((0,*capacities)), capacities))


@lru_cache(maxsize=80000)
def metric(s_count,l_count,failed):
    """Return surviving common-Spine pairs, isolated leaves, surviving uplinks."""
    complete = (1 << s_count)-1
    by_leaf = [complete ^ ((failed >> (l*s_count)) & complete) for l in range(l_count)]
    counts = Counter(by_leaf)
    pairs = sum(n*(n-1)//2 for k,n in counts.items() if k)
    pairs += sum(n*m for (k,n),(q,m) in it.combinations(counts.items(),2) if k & q)
    return pairs, counts.get(0,0), s_count*l_count-failed.bit_count()


def bit(link,s_count):
    s,l=link
    return 1<<(l*s_count+s)


def corridors(n):
    if not 1 <= n <= 4:
        raise ValueError("This geometry defines one to four physical corridor candidates")
    return ("W","E","N","S")[:n]


def generate_layout(s_count,l_count,layout,p,n_corridors=2):
    """Parallel backbone candidates and repeated zone-specific fan-out paths."""
    rows, lookup = [], {}
    def add(a,b,kind,h,v,risks):
        eid=f"E{len(rows)+1:04}"
        row=dict(zip(EDGE_FIELDS,(eid,a,b,kind,h,v,p["usable_area"],p["width"],p["bend"],
                     ";".join((f"SEGMENT:{eid}",*risks)),"synthetic geometry / capacity assumptions")))
        rows.append(row)
        lookup[(a,b)]=lookup[(b,a)]=row
    for c in corridors(n_corridors):
        add(f"S-HUB:{c}",f"SLEEVE-IN:{c}","tray_backbone",
            p["backbone_"+c.lower()+"_horizontal"]/2,0,(f"TRAY:BACKBONE-{c}",))
        add(f"SLEEVE-IN:{c}",f"SLEEVE-OUT:{c}","sleeve",0,p["backbone_vertical"],(f"SLEEVE:BACKBONE-{c}",))
        add(f"SLEEVE-OUT:{c}",f"L-HUB:{c}","tray_backbone",
            p["backbone_"+c.lower()+"_horizontal"]/2,0,(f"TRAY:BACKBONE-{c}",))
        for side,count,zsize in (("S",s_count,int(p["spines_per_zone"])),("L",l_count,int(p["leaves_per_zone"]))):
            for z in range(math.ceil(count/zsize)):
                hub=f"{side}-HUB:{c}"
                zpanel=f"{side}-PANEL:{z}:{c}"
                zjunction=f"{side}-BRANCH:{z}:{c}"
                add(hub,zpanel,"tray_zone",p["zone_horizontal"]+p["zone_step"]*z,0,(f"TRAY:ZONE-{side}{z}-{c}",))
                group=f"{side}{z}-COMMON" if layout=="shared_zone" else f"{side}{z}-{c}"
                add(zpanel,zjunction,"zone_sleeve",0,p["rack_drop_vertical"],(f"PANEL:{side}{z}-{c}",f"SLEEVE:{group}"))
                for k in range(z*zsize,min((z+1)*zsize,count)):
                    add(zjunction,f"{side}-RACK:{k}","rack_drop",p["rack_drop_horizontal"]+corridors(n_corridors).index(c)*p["rack_drop_e_increment"],
                        0,(f"DROP:{side}{k}-{c}",))
    return rows, lookup


def path(lookup,nodes):
    return tuple(lookup[(a,b)] for a,b in zip(nodes,nodes[1:]))


def prepare_paths(s_count,l_count,lookup,p,n_corridors=2):
    paths={}
    for c in corridors(n_corridors):
        paths[(c,"backbone")] = path(lookup,[f"S-HUB:{c}",f"SLEEVE-IN:{c}",f"SLEEVE-OUT:{c}",f"L-HUB:{c}"])
        for side,count,zsize in (("S",s_count,int(p["spines_per_zone"])),("L",l_count,int(p["leaves_per_zone"]))):
            for k in range(count):
                z=k//zsize
                paths[(c,side,k)] = path(lookup,[f"{side}-HUB:{c}",f"{side}-PANEL:{z}:{c}",f"{side}-BRANCH:{z}:{c}",f"{side}-RACK:{k}"])
    return paths


def route_and_evaluate(groups,s_count,l_count,paths,p,policy):
    """Calculate from connected paths, using corridor and zone-specific risk IDs."""
    cable_masks, risks=[],defaultdict(int)
    loads=defaultdict(float)
    counts=defaultdict(int)
    jacket, branches =0.,0.
    options=tuple(k[0] for k in paths if k[1]=="backbone")
    current_banks=Counter()
    whole_spine_bits=(1<<s_count)-1
    path_shapes={}
    if policy=="joint_risk_aware":
        def shape(c,s,l):
            edges=paths[(c,"backbone")]+paths[(c,"S",s)]+paths[(c,"L",l)]
            # Exclude mechanically redundant segment aliases from the placement heuristic; all are still tested.
            return frozenset(r for e in edges for r in e["srlgs"].split(";") if not r.startswith("SEGMENT:"))
        path_shapes={(c,s,l):shape(c,s,l) for c in options for s in range(s_count) for l in range(l_count)}
    def route_score(c,g):
        # Immediate capacity-then-shared-risk rule; future trunks are not known.
        pending=Counter()
        branch_area=math.pi*p["diameter_12"]**2/4
        trunk_area=math.pi*p[f"diameter_{12*len(g)}"]**2/4
        for e in paths[(c,"backbone")]:
            pending[e["edge_id"]]+=trunk_area
        radd=defaultdict(int)
        for s,l in g:
            for e in paths[(c,"S",s)]+paths[(c,"L",l)]:
                pending[e["edge_id"]]+=branch_area
            for r in path_shapes[c,s,l]:
                radd[r]|=bit((s,l),s_count)
        overflow=sum(max(0,loads[e]+a-p["usable_area"]) for e,a in pending.items())
        projected={ (risks.get(r,0),m) for r,m in radd.items() }
        overlap=0
        same_leaf_spines={l for _,l in g}
        for old,added in projected:
            for l in same_leaf_spines:
                shift=l*s_count
                prior=((old>>shift)&whole_spine_bits).bit_count()
                now=(((old|added)>>shift)&whole_spine_bits).bit_count()
                overlap+=(now*(now-1)-prior*(prior-1))//2
        scalar_length=sum(e["horizontal_m"]+e["vertical_m"] for e in paths[(c,"backbone")])
        scalar_length+=sum(e["horizontal_m"]+e["vertical_m"] for s,l in g for e in paths[(c,"S",s)]+paths[(c,"L",l)])
        return overflow,overlap,current_banks[c],scalar_length,options.index(c)
    def traverse(edges, mask, dia):
        nonlocal loads,counts
        length=0.
        for e in edges:
            length += e["horizontal_m"]+e["vertical_m"]
            loads[e["edge_id"]]+=math.pi*dia*dia/4
            counts[e["edge_id"]]+=1
            for rid in e["srlgs"].split(";"):
                risks[rid] |= mask
        return length
    for idx,g in enumerate(groups):
        mask=sum(bit(link,s_count) for link in g)
        cable_masks.append(mask)
        risks[f"CABLE:T{idx+1}"]=mask
        if policy in ("spine_parity","spine_modulo"):
            votes=Counter(s%len(options) for s,_ in g)
            corridor=min(options,key=lambda c:(-votes[options.index(c)],current_banks[c],options.index(c)))
        elif policy=="joint_risk_aware":
            corridor=min(options,key=lambda c:route_score(c,g))
        elif policy=="balanced":
            corridor=min(options,key=lambda c:(current_banks[c],options.index(c)))
        else:
            raise ValueError(policy)
        current_banks[corridor]+=len(g)
        L=traverse(paths[(corridor,"backbone")],mask,p[f"diameter_{12*len(g)}"])
        jacket += L*(1+p["slack_fraction"])+p["fixed_slack"]
        for s,l in g:
            drop=(traverse(paths[(corridor,"S",s)],bit((s,l),s_count),p["diameter_12"])+
                  traverse(paths[(corridor,"L",l)],bit((s,l),s_count),p["diameter_12"]))
            branches += drop*(1+p["slack_fraction"])+2*p["fixed_slack"]
    geometry=dict(jacket_m_calc=round(jacket,4),branch_m_calc=round(branches,4),
        max_fill_pct_calc=round(100*max(loads.values())/p["usable_area"],6),
        max_cables_on_edge_calc=max(counts.values()), used_corridors_calc=len(current_banks), feasible_area=int(max(loads.values())<=p["usable_area"]))
    return (cable_masks,risks,geometry,loads,counts)


def scale_run(out):
    p=parameters("scale_layout_assumptions.csv")
    rows=[]; edge_rows=[]; occupancy_rows=[]
    for s,l in SIZES:
        denominator=l*(l-1)//2
        assert metric(s,l,0)==(denominator,0,s*l)
        assert metric(s,l,(1<<(s*l))-1)==(0,l,0)
        for layout in ("separate_zone","shared_zone"):
            graph, lookup=generate_layout(s,l,layout,p)
            edge_rows.extend(dict(spines=s,leaves=l,layout=layout,**e) for e in graph)
            paths=prepare_paths(s,l,lookup,p)
            for b in BANKS:
                caps=(b,)*(s*l//b)
                for rule in RULES:
                    for seed in range(int(p["random_seed_base"]),int(p["random_seed_base"])+(10 if rule=="random" else 1)):
                        gs=group_links(s,l,caps,rule,seed)
                        assert len(set(it.chain.from_iterable(gs)))==l*s and all(len(g)==b for g in gs)
                        for policy in ("balanced","spine_parity"):
                            cables,risks,geo,loads,counts=route_and_evaluate(gs,s,l,paths,p,policy)
                            for scope in SCOPES:
                                masks=set(cables if scope=="cable_only" else risks.values())
                                ms=[metric(s,l,m) for m in masks]
                                rows.append(dict(spines=s,leaves=l,fibers=12*b,rule=rule,seed=seed,layout=layout,route_policy=policy,
                                    scope=scope,unique_failed_link_sets=len(masks),
                                    worst_pair_pct_calc=100*min(x[0] for x in ms)/denominator,
                                    mean_unique_failure_pair_pct_calc=100*st.mean(x[0] for x in ms)/denominator,
                                    max_isolated_leaves_calc=max(x[1] for x in ms),
                                    min_uplink_Gbps_calc=min(x[2] for x in ms)*p["link_rate"],**geo,
                                    evidence="computed synthetic topology; equal weight by distinct link set is not probability"))
                            if s==8 and l==64 and b==4 and rule=="spine" and policy=="spine_parity":
                                occupancy_rows.extend(dict(spines=s,leaves=l,layout=layout,rule=rule,fibers=b*12,
                                    edge_id=e["edge_id"],quantity_calc=counts[e["edge_id"]],
                                    jacket_area_mm2_calc=round(loads[e["edge_id"]],5),
                                    usable_area_mm2_assumed=e["usable_area_mm2"],fill_pct_calc=round(100*loads[e["edge_id"]]/e["usable_area_mm2"],5))
                                    for e in graph if e["edge_id"] in loads)
    write_csv(out/"scale_results.csv",rows)
    write_csv(out/"scale_layout_edges.csv",edge_rows)
    write_csv(out/"scale_representative_edge_occupancy.csv",occupancy_rows)
    return rows


def sensitivity_run(out):
    """Sweep the number of physical candidates and actual zone SRLG memberships."""
    base=parameters("scale_layout_assumptions.csv")
    rows=[]; geometries=[]
    with (INPUT/"scale_sensitivity_scenarios.csv").open(encoding="utf-8") as f:
        scenarios=list(csv.DictReader(f))
    for setting in scenarios:
        s,l=map(int,(setting["spines"],setting["leaves"]))
        p=base.copy()
        for k in ("spines_per_zone","leaves_per_zone"):
            p[k]=int(setting[k])
        for n in map(int,setting["path_candidate_counts"].split(";")):
            for layout in setting["layout_modes"].split(";"):
                graph,lookup=generate_layout(s,l,layout,p,n)
                paths=prepare_paths(s,l,lookup,p,n)
                assert sum(k[1]=="backbone" for k in paths)==n
                path_edges=[{e["edge_id"] for e in paths[(c,"backbone")]} for c in corridors(n)]
                assert all(not x&y for x,y in it.combinations(path_edges,2))
                meta=dict(spines=s,leaves=l,zone_scenario=setting["zone_scenario"],spines_per_zone=p["spines_per_zone"],
                    leaves_per_zone=p["leaves_per_zone"],spine_zones=math.ceil(s/p["spines_per_zone"]),
                    leaf_zones=math.ceil(l/p["leaves_per_zone"]),path_candidates=n,layout=layout)
                geometries.extend(dict(**meta,**e) for e in graph)
                den=l*(l-1)//2
                for fibers in map(int,setting["fibers"].split(";")):
                    b=fibers//12
                    caps=(b,)*(s*l//b)
                    for rule in ("leaf","spine"):
                        gs=group_links(s,l,caps,rule,711)
                        for policy in ("balanced","spine_modulo","joint_risk_aware"):
                            _,rs,geometry,_,_=route_and_evaluate(gs,s,l,paths,p,policy)
                            masks=set(rs.values()); metrics=[metric(s,l,m) for m in masks]
                            rows.append(dict(**meta,fibers=fibers,group_rule=rule,route_policy=policy,
                                scope="all_single_resources",worst_pairs_calc=min(m[0] for m in metrics),
                                worst_pair_pct_calc=100*min(m[0] for m in metrics)/den,
                                min_surviving_uplinks_calc=min(m[2] for m in metrics),
                                max_isolated_leaves_calc=max(m[1] for m in metrics),unique_failed_link_sets=len(masks),
                                **geometry,evidence="computed on synthetic graph; active corridor use shown separately"))
    write_csv(out/"scale_zone_path_sensitivity.csv",rows)
    write_csv(out/"scale_zone_path_edges.csv",geometries)
    # Select across the six tested grouping × route combinations, not all possible assignments.
    families=defaultdict(list)
    keys=("spines","leaves","zone_scenario","path_candidates","layout","fibers")
    for row in rows:
        families[tuple(row[k] for k in keys)].append(row)
    selected=[]
    for rs in families.values():
        feasible=[r for r in rs if r["feasible_area"]]
        if feasible:
            chosen=min(feasible,key=lambda r:(-r["worst_pairs_calc"],-r["min_surviving_uplinks_calc"],
                r["jacket_m_calc"]+r["branch_m_calc"],r["group_rule"],r["route_policy"]))
            selected.append(dict(**chosen,comparisons=len(rs),selection_scope="best tested of six transparent candidates"))
        else:
            selected.append(dict(**{key:rs[0][key] for key in rs[0]},comparisons=len(rs),selection_scope="no feasible tested candidate; metrics are diagnostic"))
    write_csv(out/"scale_joint_rule_selection.csv",selected)
    return rows


def figure_scale(out, rows):
    import matplotlib.pyplot as plt
    plt.rcParams["svg.hashsalt"]="mpo-ver5/stage5"
    fig, axes=plt.subplots(2,3,figsize=(14,7.5),layout="constrained")
    panel_specs=(
        ("cable_only","separate_zone","balanced","Cable-only / all scales"),
        ("all_single_resources","separate_zone","balanced","Separate zone sleeves / balanced"),
        ("all_single_resources","separate_zone","spine_parity","Separate zone sleeves / spine-parity"),
        ("cable_only","separate_zone","balanced","2×4 cable-only / absolute rates"),
        ("all_single_resources","shared_zone","balanced","Shared zone sleeves / balanced"),
        ("all_single_resources","shared_zone","spine_parity","Shared zone sleeves / spine-parity"),
    )
    Cs=("#555555","#6c559c","#158174","#b95135")
    def select(s,l,b,r,scope,layout,policy):
        vals=[z["worst_pair_pct_calc"] for z in rows if
            (z["spines"],z["leaves"],z["rule"],z["scope"],z["layout"],z["route_policy"],z["fibers"])==(s,l,r,scope,layout,policy,12*b)]
        return st.median(vals)
    for i,((scope,layout,policy,title),ax) in enumerate(zip(panel_specs,axes.flat)):
        if i==3:
            for rule,offset,color in (("leaf",-.25,"#a94d3e"),("spine",0,"#245785"),("random",.25,"#4e7850")):
                ax.bar([j+offset for j in range(4)],[select(2,4,b,rule,scope,layout,policy) for b in BANKS],
                       width=.24,label=f"{rule}"+(" (median)" if rule=="random" else ""),color=color)
            ax.set(ylim=(0,109),ylabel="Worst connected Leaf pairs (%)",
                   xticks=range(4),xticklabels=("12F","24F","48F","96F"))
            ax.legend(fontsize=8,loc="lower left")
        else:
            for b,colour,style in zip(BANKS,Cs,("-",":","--","-.")):
                ds=[select(s,l,b,"spine",scope,layout,policy)-select(s,l,b,"leaf",scope,layout,policy) for s,l in SIZES]
                ax.plot(range(4),ds,label=f"{12*b}F",color=colour,linestyle=style,marker="o",markersize=4)
            ax.axhline(0,color="#8c8c8c",linewidth=.7,alpha=.6)
            ax.set(ylim=(-102,102),ylabel="Spine - Leaf (percentage points)",
                   xticks=range(4),xticklabels=[f"{s}×{l}" for s,l in SIZES])
            if i==0: ax.legend(fontsize=8,ncol=2,loc="lower left")
        ax.set_title(title)
        ax.grid(alpha=.19,axis="y")
    fig.suptitle("Route policy can reverse the grouping comparison (synthetic layout)")
    fig.savefig(out/"figure2_scale.svg",metadata={"Date":None})
    plt.close(fig)


def exact_groups(links, capacities):
    """Enumerate unordered partitions, keeping unequal groups distinguished by size."""
    def recurse(rest, index, prior):
        if index==len(capacities):
            yield ()
            return
        size=capacities[index]
        for g in it.combinations(rest,size):
            if index and capacities[index-1]==size and g<=prior:
                continue
            nxt=tuple(x for x in rest if x not in g)
            for tail in recurse(nxt,index+1,g):
                yield (g,*tail)
    return recurse(tuple(links),0,())


STRESS_LINKS=tuple(it.product(range(2),range(4)))
STRESS_CAPS=(4,2,2)


def encode(groups, corridors):
    return tuple(STRESS_LINKS.index(x) for g in groups for x in g),tuple(corridors)


def decode(chromosome):
    order, corridors = chromosome
    ordered=tuple(STRESS_LINKS[i] for i in order)
    vals=[(tuple(sorted(ordered[k:k+n])),c) for k,n,c in zip((0,4,6),STRESS_CAPS,corridors)]
    vals[1:]=sorted(vals[1:])
    return tuple(vals)


def stress_model(p, enforce_cost=False):
    @lru_cache(maxsize=None)
    def evaluate(layout):
        meters,cost=0.,0.
        area=Counter()
        risks=defaultdict(int)
        for i,(g,c) in enumerate(layout):
            side=("west","east")[c]
            n=len(g)*12
            area[side]+=p[f"area_{n}"]
            m=p[f"{side}_backbone"]
            branch=0.
            mask=sum(bit(x,2) for x in g)
            risks[f"CABLE:{i}"]=mask
            risks[f"TRAY:{side}"] |= mask
            # Bank branches at Leaf panel rows can share a physical opening across corridors.
            for s,l in g:
                branch+=p[f"{side}_spine_{s}"]+p[f"{side}_leaf_{l}"]
                risks[f"PANEL:{side}-leaf-row-{l//int(p['shared_panel_row_group'])}"] |= bit((s,l),2)
            meters+=m+branch
            cost+=m*p[f"{side}_cost_per_m"]+branch*p["branch_cost_per_m"]
        excess=sum(max(0,area[r]/p[f"{r}_area_cap"]-1) for r in ("west","east"))+max(0,meters/p["length_cap"]-1)
        if enforce_cost:
            excess+=max(0,cost/p["cost_cap"]-1)
        masks=set(risks.values())
        ms=[metric(2,4,m) for m in masks]
        # Keep two-hit scope explicit. Disallow artificial weights for uncertain event probabilities.
        # A panel row and a backbone may fail together; include all such pairs only.
        planned_doubles=[metric(2,4,a|b) for ar,a in risks.items() for br,b in risks.items() if ar.startswith("TRAY:") and br.startswith("PANEL:")]
        arbitrary_doubles=[metric(2,4,a|b) for a,b in it.combinations(risks.values(),2)]
        result=(-min(x[0] for x in ms),-min(x[2] for x in ms),round(cost,6))
        return (round(excess,12),result,dict(worst_pairs_calc=-result[0],min_surviving_links_calc=-result[1],
            cost_proxy_calc=result[2],length_m_calc=meters,west_area_mm2_calc=area["west"],
            east_area_mm2_calc=area["east"],targeted_double_worst_pairs_calc=min(x[0] for x in planned_doubles),
            unrestricted_double_worst_pairs_calc=min(x[0] for x in arbitrary_doubles),violations_calc=round(excess,12)))
    def score(chromosome):
        return evaluate(decode(chromosome))
    return score


def best_single(records):
    return min(records,key=lambda v:(v[0],*v[1]))


def dominates(a,b):
    if a[0]!=b[0]: return a[0]<b[0]
    return all(x<=y for x,y in zip(a[1],b[1])) and any(x<y for x,y in zip(a[1],b[1]))


def nondominated_fast(records):
    rank=[0]*len(records); remaining=set(range(len(records))); fronts=[]
    while remaining:
        front=[i for i in sorted(remaining) if not any(dominates(records[j],records[i]) for j in remaining if j!=i)]
        assert front
        for i in front: rank[i]=len(fronts)
        remaining.difference_update(front)
        fronts.append(front)
    crowd=[0.]*len(records)
    for front in fronts:
        if len(front)<=2:
            for i in front: crowd[i]=float("inf")
            continue
        for ob in range(3):
            order=sorted(front,key=lambda i:records[i][1][ob])
            lo,hi=records[order[0]][1][ob],records[order[-1]][1][ob]
            if lo==hi: continue
            crowd[order[0]]=crowd[order[-1]]=float("inf")
            for j,i in enumerate(order[1:-1],1):
                crowd[i]+=(records[order[j+1]][1][ob]-records[order[j-1]][1][ob])/(hi-lo)
    return rank,crowd


def random_chrom(rng):
    return tuple(rng.sample(range(8),8)),tuple(rng.randrange(2) for _ in range(3))


def crossover_mutate(a,b,rng):
    lo,hi=sorted(rng.sample(range(9),2))
    part=a[0][lo:hi]
    fill=iter(x for x in b[0] if x not in part)
    order=list(tuple(next(fill) for _ in range(lo))+part+tuple(fill))
    c=[x if rng.random()<.5 else y for x,y in zip(a[1],b[1])]
    if rng.random()<.6:
        i,j=rng.sample(range(8),2)
        order[i],order[j]=order[j],order[i]
    if rng.random()<.35:
        i=rng.randrange(3)
        c[i]=1-c[i]
    return (tuple(order),tuple(c))


def search(method,seed,budget,popsize,score):
    rng=random.Random(seed)
    seen=[]
    def evaluate(x):
        val=score(x)
        seen.append(val)
        return val
    if method=="random":
        for _ in range(budget): evaluate(random_chrom(rng))
        return seen
    pop=[random_chrom(rng) for _ in range(min(budget,popsize))]
    vals=[evaluate(c) for c in pop]
    while len(seen)<budget:
        n=len(pop)
        if method=="NSGA-II-local":
            rank,crowd=nondominated_fast(vals)
            key=lambda i:(rank[i],-crowd[i])
        else:
            key=lambda i:(vals[i][0],*vals[i][1])
        def tournament():
            return pop[min(rng.sample(range(n),3),key=key)]
        children=[crossover_mutate(tournament(),tournament(),rng) for _ in range(min(popsize,budget-len(seen)))]
        pop+=children; vals+=list(map(evaluate,children))
        if method=="NSGA-II-local":
            rank,crowd=nondominated_fast(vals)
            key_select=lambda i:(rank[i],-crowd[i])
        else:
            key_select=lambda i:(vals[i][0],*vals[i][1])
        keep=sorted(range(len(pop)),key=key_select)[:popsize]
        pop=[pop[i] for i in keep]
        vals=[vals[i] for i in keep]
    assert len(seen)==budget
    return seen


def optimization_run(out):
    prm=parameters("optimization_stress.csv")
    score_open=stress_model(prm)
    score=stress_model(prm,enforce_cost=True)
    # Routine task: 2 x 48F, only one cable down. Solved exactly, no stochastic search needed.
    routine=[]
    for gs in exact_groups(STRESS_LINKS,(4,4)):
        v=min(metric(2,4,sum(bit(x,2) for x in g))[0] for g in gs)
        routine.append(dict(partition=";".join("|".join(f"S{s+1}L{l+1}" for s,l in g) for g in gs),worst_pairs_calc=v))
    assert len(routine)==35 and sum(r["worst_pairs_calc"]==6 for r in routine)==1
    write_csv(out/"optimization_routine_exact.csv",routine)
    all_assignments=[encode(g,c) for g in exact_groups(STRESS_LINKS,STRESS_CAPS) for c in it.product(range(2),repeat=3)
                     if decode(encode(g,c))==tuple(zip(g,c))]
    assert len(all_assignments)==1680
    open_records=[score_open(x) for x in all_assignments]
    open_feasible=[x for x in open_records if x[0]==0]
    records=[score(x) for x in all_assignments]
    feasible=[x for x in records if x[0]==0]
    if not feasible:
        raise ValueError("Stress parameters admit no candidate; inspect area and length limits")
    exact=best_single(feasible)
    route_affinity={}
    for s,l in STRESS_LINKS:
        route_affinity[s,l]=min(range(2),key=lambda c:prm[f"{('west','east')[c]}_spine_{s}"]+prm[f"{('west','east')[c]}_leaf_{l}"])
    controls={}
    open_controls={}
    for rule in ("spine","route","leaf"):
        gs=group_links(2,4,STRESS_CAPS,rule,0,route_affinity)
        vals=[score(encode(gs,c)) for c in it.product(range(2),repeat=3)]
        controls[rule]=best_single(vals)
        open_controls[rule]=best_single([score_open(encode(gs,c)) for c in it.product(range(2),repeat=3)])
    # Compare three objectives: worst connected pairs, worst nominal surviving link count, procurement proxy.
    improves_rule=all((exact[0],*exact[1]) < (v[0],*v[1]) for v in controls.values())
    obj_unique={(x[0],x[1]):x for x in feasible}
    frontier=[r for r in obj_unique.values() if not any(dominates(s,r) for s in obj_unique.values())]
    open_exact=best_single(open_feasible)
    open_unique={(x[0],x[1]):x for x in open_feasible}
    open_front=[r for r in open_unique.values() if not any(dominates(q,r) for q in open_unique.values())]
    sheet=[]
    def record(method,seed,eval_count,val,portfolio=0):
        return dict(method=method,seed=seed,candidate_attempts=eval_count,frontier_objectives=portfolio,
            feasible=int(val[0]==0),**val[2])
    for rule,v in controls.items(): sheet.append(record(f"{rule}-rule", "",8,v))
    sheet.append(record("exact","",len(records),exact,len(frontier)))
    if improves_rule:
        for i in range(int(prm["seeds"])):
            seed=711+i
            for method in ("random","GA-local","NSGA-II-local"):
                vals=search(method,seed,int(prm["evaluations"]),int(prm["population"]),score)
                ok_unique={(v[0],v[1]):v for v in vals if v[0]==0}
                front=sum(not any(dominates(s,r) for s in ok_unique.values()) for r in ok_unique.values())
                sheet.append(record(method,seed,len(vals),best_single(vals),front))
    write_csv(out/"optimization_stress_results.csv",sheet)
    write_csv(out/"optimization_stress_exact_front.csv",[x[2] for x in sorted(frontier,key=lambda x:x[1])])
    write_csv(out/"optimization_stress_open_exact_front.csv",[x[2] for x in sorted(open_front,key=lambda x:x[1])])
    feasible_design_rows=[]
    for cand,(chrom,val) in enumerate(zip(all_assignments,records),1):
        if val[0]==0:
            for ix,(group,corridor) in enumerate(decode(chrom),1):
                feasible_design_rows.append(dict(candidate=cand,trunk=ix,fibers=12*len(group),
                    links=";".join(f"S{s+1}L{l+1}" for s,l in group),corridor=("WEST","EAST")[corridor],
                    exact_objective_match=int(val[1]==exact[1]),**val[2]))
    write_csv(out/"optimization_stress_feasible_designs.csv",feasible_design_rows)
    write_csv(out/"optimization_stress_open_controls.csv",[record(f"{k}-rule","",8,v) for k,v in open_controls.items()]+[record("open-exact","",len(open_records),open_exact,len(open_front))])
    labels=[dict(n_total=len(records),n_feasible=len(feasible),beats_all_fixed_rules_calc=int(improves_rule),
                 exact_alternatives=len(frontier),n_feasible_no_cost_cap=len(open_feasible),cost_cap_assumed=prm["cost_cap"],targeted_double_scope="one backbone tray plus one panel row; supplementary",
                 unrestricted_double_scope="all distinct resource ID pairs; supplementary",
                 evidence="synthetic sensitivity case, not field probabilities")]
    write_csv(out/"optimization_stress_scope.csv",labels)
    return sheet,frontier,labels[0]


def figure_optimization(out, sheet, frontier):
    import matplotlib.pyplot as plt
    plt.rcParams["svg.hashsalt"]="mpo-ver5/stage6"
    fig, (ax0,ax1)=plt.subplots(1,2,figsize=(11,4.5),layout="constrained")
    methods=list(dict.fromkeys(r["method"] for r in sheet))
    for j,m in enumerate(methods):
        rs=[r for r in sheet if r["method"]==m]
        feasible=[r for r in rs if r["feasible"]]
        if not feasible:
            ax0.scatter(j,-.3,marker="x",color="#ad322e")
            ax0.text(j,.01,"infeasible",rotation=90,ha="center",va="bottom",fontsize=7,color="#ad322e")
            continue
        ax0.scatter([j+.16*(k/(len(feasible)-1)-.5) if len(feasible)>1 else j for k in range(len(feasible))],
                    [r["worst_pairs_calc"] for r in feasible],alpha=.65,label=m)
        ax1.scatter([r["cost_proxy_calc"] for r in feasible],[r["worst_pairs_calc"] for r in feasible],alpha=.7,label=m)
    ax0.set(xticks=range(len(methods)),xticklabels=methods,ylim=(-.65,6.35),ylabel="Worst connected Leaf pairs (of 6)",
            title="Appendix: feasible results per method / seed")
    ax0.tick_params(axis="x",labelrotation=35)
    ax1.scatter([r[2]["cost_proxy_calc"] for r in frontier],[r[2]["worst_pairs_calc"] for r in frontier],
                color="black",facecolors="none",s=90,label="Exact non-dominated points")
    ax1.set(xlabel="Normalized cost proxy (assumed rates)",ylabel="Worst connected Leaf pairs (of 6)",title="Synthetic constrained case; no superiority claim")
    ax1.legend(loc="best",fontsize=7)
    for ax in (ax0,ax1): ax.grid(alpha=.2)
    fig.savefig(out/"figure5_optimization.svg",metadata={"Date":None})
    plt.close(fig)


def run(out):
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    scale=scale_run(out)
    figure_scale(out,scale)
    sensitivity=sensitivity_run(out)
    print(f"5. scale: {len(scale)} baseline rows + {len(sensitivity)} sensitivity rows; corridor-policy-specific results on synthetic graph.")
    sheet,frontier,info=optimization_run(out)
    figure_optimization(out,sheet,frontier)
    print(f"6. exact/capacity-and-risk-aware rules; stochastic appendix: 35 routine partitions, 1 full-survival optimum; constrained {info['n_feasible']}/{info['n_total']} feasible; {len(sheet)} comparisons. Offline local GA/NSGA-II; synthetic costs.")
    return scale,sheet,info


if __name__=="__main__":
    run(Path(__file__).resolve().parent/"results")
