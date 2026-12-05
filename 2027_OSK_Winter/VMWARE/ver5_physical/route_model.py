"""Graph routing and resource consequences; no physical claim is implied by example input."""
from collections import Counter, defaultdict
from csv import DictReader, DictWriter
from itertools import combinations, product
from pathlib import Path
from math import prod
from constraints import load_specs, link_loss, tray_check, bend_ok

INPUT=Path(__file__).parent/'inputs'
POLICIES=('shortest','risk_separated','disjoint')
CASE_ORDER=('C12','A24','B24','A48','B48','X96')
LINKS=tuple(f'S{s}L{l}' for s in (1,2) for l in range(1,5))
PAIRS=tuple(combinations(range(1,5),2))

def read(name, inputs=INPUT):
    with (inputs/name).open(newline='',encoding='utf-8') as f: return list(DictReader(f))

def write(out,name,rows):
    rows=list(rows)
    if not rows: raise ValueError(f'no rows: {name}')
    with (out/name).open('w',newline='',encoding='utf-8') as f:
        w=DictWriter(f,list(rows[0])); w.writeheader(); w.writerows(rows)

def tags(s):
    return frozenset(filter(None,s.split(';')))

def link_metrics(down):
    active=set(LINKS)-set(down)
    bw=[400*sum(f'S{s}L{i}' in active and f'S{s}L{j}' in active for s in (1,2)) for i,j in PAIRS]
    isolated=sum(not any(f'S{s}L{i}' in active for s in (1,2)) for i in range(1,5))
    return dict(reachable_pairs=sum(v>0 for v in bw), reach_pct=100*sum(v>0 for v in bw)/len(PAIRS),
       capacity_Gbps=400*len(active), worst_pair_Gbps=min(bw), mean_pair_Gbps=sum(bw)/len(bw),
       isolated_leaves=isolated, **{f'L{i}_L{j}_upper_Gbps':v for (i,j),v in zip(PAIRS,bw)})

def graph_routes(edges, panels):
    adj=defaultdict(list)
    for e in edges.values():
        a,b=e['node_a'],e['node_b']; adj[a].append((b,e)); adj[b].append((a,e))
    def dfs(at,seen,steps):
        if at=='LEAF_Z':
            pp=tuple(n for n in seen if n in panels)
            if len(pp)!=2: return
            physical=[e for e in steps if e['kind']!='virtual_access']
            horizontal=sum(float(e['horizontal_m']) for e in physical); vertical=sum(float(e['vertical_m']) for e in physical)
            ids=tuple(e['edge_id'] for e in physical)
            srlgs=frozenset().union(*(tags(e['srlgs'])|{f'SEGMENT:{e["edge_id"]}'} for e in physical))|{f'PANEL:{p}' for p in pp}
            yield dict(id='|'.join(ids),edges=ids,panels=pp,srlgs=srlgs,horizontal=horizontal,vertical=vertical)
            return
        for nxt,e in sorted(adj[at],key=lambda x:(x[0],x[1]['edge_id'])):
            if nxt not in seen: yield from dfs(nxt,seen+(nxt,),steps+(e,))
    return sorted(dfs('SPINE_Z',('SPINE_Z',),()),key=lambda r:(r['horizontal']+r['vertical'],r['id']))

def paths_for(t, routes, edges, drops, spec, cfg):
    out=[]
    for r in routes:
        if not all(bend_ok(float(edges[e]['min_bend_mm']),spec.outside_diameter_mm,spec.min_bend_multiplier) for e in r['edges']): continue
        length=r['horizontal']+r['vertical']+2*cfg['trunk_slack_per_end']
        linkdata={}
        for l in t['logical_links']:
            sr,lr='R_S'+l[1],'R_L'+l[3]
            a,b=(drops.get((rack,p)) for rack,p in zip((sr,lr),r['panels']))
            if a is None or b is None: break
            d=tuple(sum(float(x[k]) for k in ('horizontal_m','vertical_m','slack_m')) for x in (a,b))
            loss=link_loss(spec,length+sum(d),2+len(r['panels']),0)
            if not loss['feasible']: break
            linkdata[l]=dict(drops=(a,b), drop_lengths=d, length=length+sum(d), loss=loss)
        else:
            out.append(dict(**r,length=length,linkdata=linkdata))
    return out

def allocate(ts, choice, edges, panels, specs, cfg):
    occ=defaultdict(list); ports=Counter(); resources=defaultdict(set); link_risks=defaultdict(set); lengths={}
    for t,r in zip(ts,choice):
        tid,n=t['cable_id'],t['fiber_count']; ls=t['logical_links']; cable='CABLE:'+tid
        lengths[cable]=r['length']
        for x in r['edges']:
            lengths['SEGMENT:'+x]=sum(float(edges[x][k]) for k in ('horizontal_m','vertical_m'))
            occ[x].append(specs[n].outside_diameter_mm)
        for p in r['panels']: ports[p]+=len(ls)
        for l,d in r['linkdata'].items():
            risk=set(r['srlgs'])|{cable}|set().union(*(tags(x['srlgs']) for x in d['drops']))
            for x in risk: resources[x].add(l)
            link_risks[l].update(risk)
    if any(ports[p]>int(panels[p]['bank_ports']) for p in ports): return
    occupancy={}
    for x,od in occ.items():
        e=edges[x]
        occupancy[x]=tray_check(od,float(e['usable_area_mm2']),cfg['tray_max_fill'],float(e['inside_width_mm']))
        if not occupancy[x]['feasible']: return
    trunklen=sum(r['length'] for r in choice)
    jumplen=sum(sum(x['drop_lengths']) for r in choice for x in r['linkdata'].values())
    cassettes=sum((k+int(panels[p]['ports_per_cassette'])-1)//int(panels[p]['ports_per_cassette']) for p,k in ports.items())
    fanouts=2*sum(t['fiber_count']>12 for t in ts)
    cost=sum(r['length']*(cfg['trunk_cost_base_12f']+(t['fiber_count']//12-1)*cfg['trunk_cost_per_extra_bank']) for t,r in zip(ts,choice))
    cost+=jumplen*cfg['jumper_cost']+len(ports)*cfg['panel_cost']+cassettes*cfg['cassette_cost']+sum(ports.values())*cfg['adapter_cost']+fanouts*cfg['branch_cost']
    sep=[len(link_risks[f'S1L{i}'] & link_risks[f'S2L{i}']) for i in range(1,5)]
    edge_by_link={l:set(r['edges']) for r in choice for l in r['linkdata']}
    edge_sep=[len(edge_by_link[f'S1L{i}']&edge_by_link[f'S2L{i}']) for i in range(1,5)]
    worst=min(link_metrics(v)['reachable_pairs'] for v in resources.values())
    return dict(choice=choice,resources=resources,link_risks=link_risks,lengths=lengths,occupancy=occupancy,
       ports=ports,cassettes=cassettes,fanouts=fanouts,trunk_m=trunklen,jumper_m=jumplen,cost=cost,
       worst=worst,overlap=sum(sep),disjoint_leaves=sum(a==0 and b==0 for a,b in zip(sep,edge_sep)),
       globally_trunk_disjoint=all(not(set(a['edges'])&set(b['edges']) or a['srlgs']&b['srlgs']) for a,b in combinations(choice,2)))

def event_rows(case,policy,cr):
    for order in (1,2):
        for names in combinations(sorted(cr['resources']),order):
            fail=set().union(*(cr['resources'][x] for x in names))
            yield dict(case=case,policy=policy,order=order,resources='|'.join(names),failed_links='|'.join(sorted(fail)),
                       **link_metrics(fail),basis='computed on assumed graph; common-Spine two-hop bandwidth upper bound')

def marginal(cr,p,cfg,overrides=None):
    if not 0<=p<=1: raise ValueError("p scale must be in [0,1]")
    overrides=overrides or {}
    if any(not 0<=x<=1 for x in overrides.values()): raise ValueError("resource override must be in [0,1]")
    def probability(r):
        if r in overrides: return overrides[r]
        k=r.split(':')[0]
        if k=='CABLE': mult=cfg['resource_trunk_per_km']*cr['lengths'][r]/1000
        elif k=='SEGMENT': mult=cfg['resource_segment_factor']*cr['lengths'][r]/25
        else: mult=cfg['resource_'+k.lower()]
        return min(1,p*mult)
    prob={r:probability(r) for r in cr['resources']}
    def up(r): return prod(1-prob[k] for k in sorted(r))
    cap=400*sum(up(r) for r in cr['link_risks'].values())
    iso=[]
    for i in range(1,5):
        a,b=(cr['link_risks'][f'S{s}L{i}'] for s in (1,2))
        iso.append(max(0,min(1,1-up(a)-up(b)+up(a|b))))
    return cap,iso

def run(out, inputs=INPUT):
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    from physical import assignments
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    nodes={n['node_id']:n for n in read('layout_nodes.csv',inputs)}
    edges={e['edge_id']:e for e in read('layout_edges.csv',inputs)}
    panels={x['panel_id']:x for x in read('panels.csv',inputs)}
    drops={(x['rack'],x['panel']):x for x in read('rack_drops.csv',inputs)}
    cfg={x['parameter']:float(x['value']) for x in read('route_assumptions.csv',inputs)}
    p_grid=read('probability_grid.csv',inputs)
    overrides={r['resource']:float(r['p_per_study_interval']) for r in read('resource_probability_overrides.csv',inputs)}
    specs=load_specs(inputs/'optical_specs.csv')
    if any(e['node_a'] not in nodes or e['node_b'] not in nodes for e in edges.values()): raise ValueError('layout edge has undeclared node')
    if any(r not in nodes or p not in panels for r,p in drops): raise ValueError('invalid rack drop endpoint')
    routes=graph_routes(edges,panels)
    if not routes: raise ValueError('no end-to-end cable path')
    sr,ev,pr,occ,bom,pm,losses,prob,front,portsrows,alt=[],[],[],[],[],[],[],[],[],[],[]
    sets=assignments()
    for case in CASE_ORDER:
        ts=sets[case]
        candidates=[paths_for(t,routes,edges,drops,specs[t['fiber_count']],cfg) for t in ts]
        if not all(candidates): raise ValueError(f'no candidate satisfying optical and bend constraints: {case}')
        for t,rr in zip(ts,candidates):
            shortest=rr[0]
            for r in rr:
                alt.append(dict(case=case,trunk=t['cable_id'],route=r['id'],horizontal_m=r['horizontal'],vertical_m=r['vertical'],
                    slack_m=2*cfg['trunk_slack_per_end'],trunk_m=r['length'],shared_with_shortest='|'.join(sorted(r['srlgs']&shortest['srlgs'])),
                    disjoint_from_shortest=not(set(r['edges'])&set(shortest['edges']) or r['srlgs']&shortest['srlgs']),basis='calculated from assumed geometry'))
        solutions=[a for ch in product(*candidates) if (a:=allocate(ts,ch,edges,panels,specs,cfg))]
        if not solutions: raise ValueError(f'no feasible assignments (occupancy/port capacity): {case}')
        shortest=min(solutions,key=lambda a:(a['trunk_m'],a['cost']))
        risk=min(solutions,key=lambda a:(-a['worst'],a['overlap'],a['cost'],a['trunk_m']))
        ds=[a for a in solutions if a['disjoint_leaves']==4]
        disjoint=min(ds,key=lambda a:(a['cost'],a['trunk_m'])) if ds else None
        policies=dict(shortest=shortest,risk_separated=risk,disjoint=disjoint)
        if case in ('A48','B48'):
            sh=[a for a in solutions if len({r['id'] for r in a['choice']})==1]
            dp=[a for a in solutions if len({r['id'] for r in a['choice']})==2]
            policies.update(control_shared=min(sh,key=lambda a:a['cost']) if sh else None,
                            control_two_corridors=min(dp,key=lambda a:a['cost']) if dp else None)
        for a in solutions:
            if any(b['worst']>=a['worst'] and b['cost']<=a['cost'] and b['trunk_m']<=a['trunk_m'] and
                (b['worst']>a['worst'] or b['cost']<a['cost'] or b['trunk_m']<a['trunk_m']) for b in solutions): continue
            front.append(dict(case=case,paths=';'.join(r['id'] for r in a['choice']),worst_reachable_pairs=a['worst'],
                 worst_reach_pct=100*a['worst']/6,trunk_m=a['trunk_m'],jumpers_m=a['jumper_m'],relative_cost=a['cost'],
                 delta_trunk_m=a['trunk_m']-shortest['trunk_m'],delta_relative_cost=a['cost']-shortest['cost'],basis='enumerated illustrative geometry; Pareto within each cable mapping'))
        for policy,a in policies.items():
            if a is None:
                sr.append(dict(case=case,policy=policy,feasible=False,trunk_m='',jumper_m='',relative_cost='',panels='',cassette_units='',
                    single_cable_worst_pct='',single_all_worst_pct='',double_all_worst_pct='',redundant_disjoint_leaves='',all_trunks_pairwise_disjoint='',
                    single_worst_pair_Gbps='',single_worst_mean_pair_Gbps='',basis='no solution for all opposing paths under the assumed graph and constraints'))
                continue
            er=list(event_rows(case,policy,a)); ev.extend(er)
            one=[x for x in er if x['order']==1]
            double=[x for x in er if x['order']==2]
            sr.append(dict(case=case,policy=policy,feasible=True,trunk_m=a['trunk_m'],jumper_m=a['jumper_m'],relative_cost=a['cost'],
                panels=len(a['ports']),cassette_units=a['cassettes'],single_cable_worst_pct=min(x['reach_pct'] for x in one if x['resources'].startswith('CABLE:')),
                single_all_worst_pct=min(x['reach_pct'] for x in one),double_all_worst_pct=min(x['reach_pct'] for x in double),redundant_disjoint_leaves=a['disjoint_leaves'],
                all_trunks_pairwise_disjoint=a['globally_trunk_disjoint'],single_worst_pair_Gbps=min(x['worst_pair_Gbps'] for x in one),
                single_worst_mean_pair_Gbps=min(x['mean_pair_Gbps'] for x in one),basis='computed on the same assumed layout across cases; not physical validation'))
            pn=Counter()
            for t,r in zip(ts,a['choice']):
                tid=t['cable_id']; spec=specs[t['fiber_count']]
                pr.append(dict(case=case,policy=policy,trunk=tid,fiber_count=t['fiber_count'],order='|'.join(t['logical_links']),
                    edge_path=r['id'],panels='|'.join(r['panels']),srlgs='|'.join(sorted(r['srlgs'])),horizontal_input_sum_m=r['horizontal'],
                    vertical_input_sum_m=r['vertical'],assumed_slack_m=2*cfg['trunk_slack_per_end'],calculated_jacket_m=r['length'],
                    basis='calculated from assumed route edges; multi-bank concept'))
                for i,(l,d) in enumerate(r['linkdata'].items(),1):
                    pport=[]
                    for p in r['panels']:
                        pn[p]+=1; n=pn[p]; k=int(panels[p]['ports_per_cassette']); cassette=(n-1)//k+1; port=(n-1)%k+1
                        pport.append(f'{p}/C{cassette}/P{port}')
                        portsrows.append(dict(case=case,policy=policy,panel=p,cassette=cassette,port=port,bank=i,trunk=tid,link=l,
                            capacity_assumed=panels[p]['bank_ports'],basis='illustrative pass-through MPO-12 mapping'))
                    pm.append(dict(case=case,policy=policy,logical_link=l,trunk=tid,bank=i,source_rack=d['drops'][0]['rack'],
                        source_panel_port=pport[0],source_drop_m=d['drop_lengths'][0],target_panel_port=pport[1],
                        target_rack=d['drops'][1]['rack'],target_drop_m=d['drop_lengths'][1],breakout_source=(r['panels'][0] if t['fiber_count']>12 else ''),
                        breakout_target=(r['panels'][1] if t['fiber_count']>12 else ''),trunk_m=r['length'],
                        total_optical_path_m=d['length'],link_srlg='|'.join(sorted(a['link_risks'][l])),basis='engineering concept; no product pinout inferred'))
                    losses.append(dict(case=case,policy=policy,logical_link=l,trunk=tid,nm=spec.wavelength_nm,length_m=d['length'],
                        connector_pairs=2+len(r['panels']),splices=0,**d['loss'],spec_evidence=spec.evidence))
            for eid,o in sorted(a['occupancy'].items()):
                occ.append(dict(case=case,policy=policy,edge=eid,assumed_usable_mm2=edges[eid]['usable_area_mm2'],
                    assumed_max_fill_pct=cfg['tray_max_fill'],assumed_width_mm=edges[eid]['inside_width_mm'],**o,basis='circular jacket approximation'))
            quantities=Counter(t['fiber_count'] for t in ts)
            bom_items=[(f'{f}F trunk assembly',n,sum(r['length'] for t,r in zip(ts,a['choice']) if t['fiber_count']==f),
                         'assumed multi-MPO-12 packaging; actual SKU TBD') for f,n in sorted(quantities.items())]
            bom_items.extend([('Integrated multi-bank fanout end',a['fanouts'],'TBD integrated in trunk allowance','branch geometry and SKU TBD; not added to jacket length'),
                ('Patch panel',len(a['ports']),'','assumed ports from panels.csv'),('MPO-12 pass-through cassette',a['cassettes'],'','assumed ports from panels.csv'),
                ('MPO-12 adapter',sum(a['ports'].values()),'','one per used bank port, includes panel pair'),
                ('MPO-12 rack jumper',2*len(LINKS),a['jumper_m'],'rack_drops.csv; one jumper per end per link'),
                ('400G DR4 transceiver',2*len(LINKS),'','architecture assumption; product and specification TBD')])
            for item,n,length,source in bom_items:
                bom.append(dict(case=case,policy=policy,item=item,quantity=n,length_m=length,basis='assumed architecture / computed quantities',source=source))
            for p_row in p_grid:
                p=float(p_row['p_assumed']); cap,iso=marginal(a,p,cfg,overrides)
                prob.append(dict(case=case,policy=policy,p_scale_assumed=p,expected_capacity_Gbps=cap,
                    expected_loss_Gbps=400*len(LINKS)-cap,mean_leaf_isolation_prob=sum(iso)/4,worst_leaf_isolation_prob=max(iso),
                    **{f'L{i+1}_isolation_prob':z for i,z in enumerate(iso)},p_source=p_row['source'], override_resources='|'.join(sorted(set(overrides)&set(a['resources']))),
                    basis='exact conditional on independent resource hazards and common-cause link effects'))
    for name,rows in [('route_summary.csv',sr),('route_failures_single_double.csv',ev),('trunk_paths.csv',pr),('trunk_path_candidates.csv',alt),
                      ('tray_occupancy.csv',occ),('physical_route_bom.csv',bom),('link_path_mapping.csv',pm),('optical_budget.csv',losses),
                      ('panel_ports.csv',portsrows),('pareto_routes.csv',front),('failure_probability.csv',prob)]:
        write(out,name,rows)
    if not overrides:
        assert all(x['expected_capacity_Gbps']==3200 and x['worst_leaf_isolation_prob']==0 for x in prob if x['p_scale_assumed']==0)
    assert all(o['feasible'] for o in occ)
    testset={(r['case'],r['policy']):r for r in sr}
    for case in CASE_ORDER:
        for policy in ('shortest','risk_separated'):
            row=testset[case,policy]; assert row['single_all_worst_pct']<=row['single_cable_worst_pct']
    plt.rcParams['svg.hashsalt']='mpo-ver5'
    def save(fig,name):
        fig.tight_layout();fig.savefig(out/name,metadata={'Date':None});plt.close(fig)
    fig,ax=plt.subplots(figsize=(12,4.5)); ax.axis('off')
    coords={'SPINE_Z':(0,0),'LEAF_Z':(10,0),'PW_S':(2,1),'W_J':(4,1),'W_SL':(6,1),'PW_L':(8,1),
        'PE_S':(2,-1),'E_J':(4,-1),'E_SL':(6,-1),'PE_L':(8,-1)}
    for e in edges.values():
        if e['node_a'] not in coords or e['node_b'] not in coords: continue
        x,y=zip(coords[e['node_a']],coords[e['node_b']]); c='#2563aa' if e['edge_id'].startswith('W') else '#ce5528'
        ax.plot(x,y,color=c,ls='--' if e['kind']=='virtual_access' else '-',lw=2.5)
        if e['kind']!='virtual_access':
            lab=e['srlgs'].split(';')[0]+'\n'+str(float(e['horizontal_m'])+float(e['vertical_m']))+' m'
            ax.text(sum(x)/2,sum(y)/2+(.3 if y[0]>0 else -.38),lab,ha='center',va='center',fontsize=9,color=c)
    for n,(x,y) in coords.items():
        ax.scatter(x,y,s=180,c='#f2f5f8',edgecolor='#203146',zorder=3)
        ax.annotate(n.replace('_',' '),(x,y),xytext=(0,-23 if y>0 else 13),textcoords='offset points',ha='center')
    for x,label,ha in [(0,'Spine racks\nMPO-12 rack jumpers','left'),(10,'Leaf racks\nMPO-12 rack jumpers','right')]:
        ax.annotate(label,(x,0),xytext=(0,-35),textcoords='offset points',ha=ha,fontsize=9)
    ax.text(5,0,'B48 example: 2 x 48F, four 12F banks per trunk\nFanout at PW/PE panels; 2 m slack per trunk end',ha='center',va='center',fontsize=10)
    ax.set_title('Fig. 1 | Example two-corridor routing and shared-risk groups (assumed)')
    ax.set_xlim(-.4,10.4);ax.set_ylim(-1.75,1.75);save(fig,'fig1_layout.svg')
    fig,ax=plt.subplots(figsize=(8.6,4.7))
    for c,col in [('B24','#208977'),('B48','#3156a7'),('X96','#bf512a')]:
        for pol,ls in [('shortest','--'),('risk_separated','-')]:
            arr=[z for z in prob if z['p_scale_assumed']>0 and z['case']==c and z['policy']==pol]
            ax.loglog([z['p_scale_assumed'] for z in arr],[z['worst_leaf_isolation_prob'] for z in arr],label=f'{c} {pol}',color=col,ls=ls)
    ax.set(xlabel='Assumed risk scale p',ylabel='Worst marginal Leaf isolation probability',title='Fig. 3 | Hypothetical independent-resource sensitivity')
    ax.grid(alpha=.2);ax.legend(fontsize=8,ncol=2);save(fig,'fig3_isolation.svg')
    fig,(a,b)=plt.subplots(1,2,figsize=(12,4.6))
    for j,c in enumerate(CASE_ORDER):
        sh=testset[c,'shortest']; ds=testset[c,'risk_separated']; pos=[j-.25,j,j+.25]
        a.bar(pos,[sh['single_cable_worst_pct'],sh['single_all_worst_pct'],ds['single_all_worst_pct']],width=.22,color=['#b2c2d9','#be633c','#248480'])
        ff=[x for x in front if x['case']==c]; b.scatter([x['relative_cost'] for x in ff],[x['worst_reach_pct'] for x in ff],label=c,s=36)
        for x in ff: b.annotate(f"{x['trunk_m']:g} m",(x['relative_cost'],x['worst_reach_pct']),xytext=(3,5+(j%2)*9),textcoords='offset points',fontsize=7)
    a.set(xticks=range(6),xticklabels=CASE_ORDER,ylabel='Worst reachable Leaf pairs (%)',title='Single resource cut')
    a.legend(handles=[Line2D([0],[0],color=c,lw=5,label=l) for c,l in zip(['#b2c2d9','#be633c','#248480'],['Cable only','Shared shortest route','Risk-separated routing'])],fontsize=8)
    b.set(xlabel='Relative cost (assumed, not vendor quote)',ylabel='Worst reachable Leaf pairs (%)',title='Within-case Pareto points (labels: trunk length)')
    b.legend(fontsize=8,ncol=2);save(fig,'fig4_route_pareto.svg')
    print('Stage 3 | Six physical configurations,',len(ev),'single/double asset cases;',len(front),'Pareto rows. Layout inputs assumed.')
    print('Stage 4 | 6 Leaf pairs; ECMP bandwidth upper bounds and exact independent-hazard marginals (no field rates).')
    return sr
