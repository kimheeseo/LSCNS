"""Conditional ranking under log-hazard assumptions, not a field reliability estimate."""
from collections import defaultdict
import csv
from itertools import product
from math import exp, expm1, isclose, isfinite, prod
from pathlib import Path

INPUT = Path(__file__).parent / 'inputs'
CASE = 'B48'
POLICIES = ('control_shared', 'control_two_corridors')
REFERENCES = (1e-4, 1e-3, 1e-2)  # hypothetical one-panel log hazard per evaluation interval
RATIOS = (0., .01, .03, .1, .3, 1., 2., 3., 5., 10., 20., 30., 50., 75., 100.,
          125., 150., 200., 300., 500., 1_000.)
BASIS = 'conditional exact independent resource events; assumed coefficients and geometry'
LINK_RATE = 400

def read(path):
    with Path(path).open(newline='',encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))

def write(path, records):
    with Path(path).open('w',newline='',encoding='utf-8') as f:
        w=csv.DictWriter(f,fieldnames=list(records[0]))
        w.writeheader(); w.writerows(records)

def scenario_weights(file):
    results={}
    for r in read(file):
        if {'TRAY_LENGTH':'per_km','PANEL':'per_unit'}.get(r['resource_type'])!=r['unit']:
            raise ValueError(f'unknown risk type or inconsistent risk unit: {r}')
        num=float(r['relative_weight'])
        if not isfinite(num) or num<0: raise ValueError(f'invalid risk weight: {r}')
        key=r['resource_type'],r['resource_id']
        d=results.setdefault(r['scenario'],{})
        if key in d: raise ValueError(f'duplicate risk parameter: {r}')
        d[key]=num
    return results

def read_configurations(out, inputs):
    all_edges={r['edge_id']:r for r in read(inputs/'layout_edges.csv')}
    trays={k:(float(r['horizontal_m'])+float(r['vertical_m']))/1000
           for k,r in all_edges.items() if r['kind']=='tray'}
    links=defaultdict(dict)
    for row in read(out/'link_path_mapping.csv'):
        policy=row['policy']
        if row['case']!=CASE or policy not in POLICIES: continue
        lid=row['logical_link']
        if lid in links[policy]: raise ValueError(f'duplicate logical link {policy}/{lid}')
        risks={}
        for entry in row['link_srlg'].split('|'):
            kind, sep, identifier=entry.partition(':')
            if kind=='SEGMENT' and identifier in trays:
                risks['TRAY_LENGTH',identifier]=trays[identifier]
            if kind=='PANEL':
                risks[kind,identifier]=1.
        if not any(k=='TRAY_LENGTH' for k,_ in risks) or not any(k=='PANEL' for k,_ in risks):
            raise ValueError(f'missing modeled tray/panel exposure {policy}/{lid}')
        links[policy][lid]=risks
    if not all(p in links for p in POLICIES): return None
    expected={f'S{s}L{l}' for s in (1,2) for l in (1,2,3,4)}
    for policy, paths in links.items():
        if set(paths)!=expected: raise ValueError(f'B48 requires 2 x 4 logical link set: {policy}')
        for s in (1,2):
            observed=[paths[f'S{s}L{l}'] for l in (1,2,3,4)]
            if any(x!=observed[0] for x in observed):
                raise ValueError(f'links within each B48 Spine group must share tray/panel exposure: {policy}')
    return links

def weights(resources, factors):
    return {res:exp * factors.get(res, factors.get((res[0],'*'),1.))
            for res,exp in resources.items()}

def compute(paths, factors, panel_loghazard, ratio):
    """Exact expected nominal loss and individual Leaf isolation.

    Resource counts from link paths; housing/common hazard is represented by
    the same resource appearing in both paths, not an extra coincident event.
    """
    def loghaz(paths_for_one):
        return {r:panel_loghazard * value * (ratio if r[0]=='TRAY_LENGTH' else 1.)
                for r,value in weights(paths_for_one,factors).items()}
    link_lh={lid:loghaz(rr) for lid,rr in paths.items()}
    # expm1 avoids subtracting nearly equal expected capacities for small hazard.
    lost=-LINK_RATE * sum(expm1(-sum(vals.values())) for vals in link_lh.values())
    isolated={}
    for leaf in (1,2,3,4):
        a,b=link_lh[f'S1L{leaf}'],link_lh[f'S2L{leaf}']
        common=a.keys() & b.keys()
        if any(not isclose(a[k],b[k]) for k in common):
            raise ValueError(f'per-resource hazard depends on which link used it: {common}')
        both=sum(a[k] for k in common)
        only_a=sum(a[k] for k in a.keys()-common)
        only_b=sum(b[k] for k in b.keys()-common)
        isolated[leaf]=-expm1(-both)+exp(-both)*expm1(-only_a)*expm1(-only_b)
    return lost,isolated

def event_enumeration_check(paths, factors, panel=0.002, ratio=300.0):
    """Independent full state sum where the two-corridor validation stays small."""
    marginals={r:-expm1(-panel*v*(ratio if r[0]=='TRAY_LENGTH' else 1.))
               for rr in paths.values() for r,v in weights(rr,factors).items()}
    if len(marginals)>16:
        return 'not_run_more_than_16_resources'
    lost=0.0
    isolated={i:0.0 for i in (1,2,3,4)}
    for state in product((False,True),repeat=len(marginals)):
        prob=prod(p if token else 1-p for p,token in zip(marginals.values(),state))
        affected={r for r,token in zip(marginals,state) if token}
        failed={l for l,rr in paths.items() if rr.keys() & affected}
        lost+=len(failed)*LINK_RATE*prob
        for i in isolated:
            if {f'S1L{i}',f'S2L{i}'}<=failed: isolated[i]+=prob
    expected, leaf=compute(paths,factors,panel,ratio)
    if not isclose(lost,expected,rel_tol=1e-12,abs_tol=1e-12) or not all(
            isclose(isolated[i],leaf[i],rel_tol=1e-12,abs_tol=1e-12) for i in isolated):
        raise RuntimeError('relative-risk formula disagrees with independent enumeration')
    return 'pass_factorized_vs_full_resource_state_enumeration'


def first_crossing(paths, factors):
    """For west/west vs west/east, cancellation yields exact signed hazard crossing.

    Do not generalize this analytic relation to nonmatching physical route pairs.
    """
    a,b=(paths[k] for k in POLICIES)
    west=a['S1L1']
    other=[v for v in (b['S1L1'], b['S2L1']) if v!=west]
    if a['S2L1']!=west or len(other)!=1:
        return None, 'analytic formula unavailable: layouts not west/west vs west/east'
    east=other[0]
    def totals(route):
        w=weights(route,factors)
        return tuple(sum(v for (k,_),v in w.items() if k==kind) for kind in ('TRAY_LENGTH','PANEL'))
    tw,pw=totals(west); te,pe=totals(east)
    d,e=te-tw,pe-pw
    if abs(d)<1e-14:
        return None, ('all ratios tie for mean loss' if abs(e)<1e-14 else 'no positive crossover: equal tray exposure')
    candidate=-e/d
    note=f'weighted East−West Δ={d:.8g} km and {e:.8g} panel units'
    return (candidate, note) if candidate>0 else (None, 'no positive crossover; '+note)

def run(out, inputs=INPUT):
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt

    out,inputs=Path(out),Path(inputs)
    configs=read_configurations(out,inputs)
    if configs is None:
        note='B48 shared / two-corridor controls unavailable in this layout'
        fields=[dict(status='unavailable',basis=note)]
        write(out/'relative_risk_grid.csv',fields); write(out/'relative_risk_thresholds.csv',fields)
        fig, ax=plt.subplots(figsize=(8,2)); ax.text(.5,.5,note,ha='center'); ax.axis('off')
        fig.savefig(out/'fig_relative_risk.svg',metadata={'Date':None});plt.close(fig)
        print('[Relative risk] '+note)
        return []
    scenarios=scenario_weights(inputs/'relative_risk.csv')
    data=[]; summaries=[]
    plt.rcParams['svg.hashsalt']='mpo-relative-risk'
    fig, axs=plt.subplots(len(scenarios),2,squeeze=False,figsize=(11,4*len(scenarios)))
    for (scenario,factors), (ax, bx) in zip(scenarios.items(),axs):
        cross,note=first_crossing(configs,factors)
        enumeration='|'.join(event_enumeration_check(configs[p],factors) for p in POLICIES)
        grid=sorted(set(RATIOS)|({cross} if cross is not None else set()))
        stats=defaultdict(list)
        for panel in REFERENCES:
            for ratio in grid:
                stats_pair=[compute(configs[p],factors,panel,ratio) for p in POLICIES]
                diff=stats_pair[1][0]-stats_pair[0][0]
                iso_diff=max(stats_pair[1][1].values())-max(stats_pair[0][1].values())
                data.append(dict(case=CASE,scenario=scenario,panel_reference_log_hazard_per_unit=panel,
                    tray_log_hazard_per_km=panel*ratio,tray_to_panel_ratio_per_km=ratio,
                    shared_expected_lost_Gbps=stats_pair[0][0],split_expected_lost_Gbps=stats_pair[1][0],
                    difference_split_minus_shared_Gbps=diff,
                    shared_expected_remaining_Gbps=8*LINK_RATE-stats_pair[0][0],
                    split_expected_remaining_Gbps=8*LINK_RATE-stats_pair[1][0],
                    shared_leaf_isolation_mean=sum(stats_pair[0][1].values())/4,
                    split_leaf_isolation_mean=sum(stats_pair[1][1].values())/4,
                    shared_worst_leaf_isolation=max(stats_pair[0][1].values()),
                    split_worst_leaf_isolation=max(stats_pair[1][1].values()),
                    difference_split_minus_shared_worst_leaf_iso=iso_diff,
                    loss_preference='tie' if abs(diff)<1e-9 else ('shared' if diff>0 else 'split'),
                    isolation_preference='tie' if abs(iso_diff)<1e-12 else ('shared' if iso_diff>0 else 'split'),
                    **{f'{name}_L{i}_isolation':val for name,calc in zip(('shared','split'),stats_pair)
                       for i,val in calc[1].items()},basis=BASIS))
                if panel==REFERENCES[1]:
                    stats['ratio'].append(ratio); stats['loss_diff'].append(diff)
                    for name,calc in zip(('shared','split'),stats_pair):
                        stats[name].append(100*max(calc[1].values()))
        if cross is not None:
            delta=lambda r:compute(configs[POLICIES[1]],factors,REFERENCES[1],r)[0]-compute(configs[POLICIES[0]],factors,REFERENCES[1],r)[0]
            assert abs(delta(cross))<1e-8 and delta(cross*.95)*delta(cross*1.05)<0, (cross, note)
        no_risk=[compute(configs[p],factors,0,1) for p in POLICIES]
        assert all(loss==0 and not any(iso.values()) for loss,iso in no_risk)
        summaries.append(dict(scenario=scenario,exact_expected_loss_crossover_ratio_per_km=cross if cross is not None else 'none',
            reference_panel_log_hazards='|'.join(map(str,REFERENCES)),risk_scope='tray edges and patch panels only',
            derivation=note,state_enumeration_crosscheck=enumeration,basis=BASIS))
        ax.plot(stats['ratio'],stats['loss_diff'],'o-',markersize=3,color='#805923')
        ax.axhline(0,linewidth=.8,color='#374151')
        bx.plot(stats['ratio'],stats['shared'],color='#c35636',label='shared (WEST + WEST)')
        bx.plot(stats['ratio'],stats['split'],color='#285981',label='split (WEST + EAST)')
        if cross is not None:
            ax.axvline(cross,ls='--',lw=.9,color='#242d6b',label=f'exact crossover {cross:.2f}')
            ax.legend(fontsize=8)
        ax.set(title=f'{scenario}: expected lost nominal capacity',ylabel='Split minus shared (Gb/s)')
        bx.set(title=f'{scenario}: worst individual Leaf isolation',ylabel='Probability (%)')
        bx.legend(fontsize=8)
        for q in (ax,bx):
            q.set(xscale='symlog',xlabel='Tray log hazard per km / panel log hazard per unit')
            q.grid(alpha=.2)
    fig.suptitle(f'Hypothetical B48 risk reweighting (panel log hazard {REFERENCES[1]:g} / unit per interval)')
    fig.tight_layout(); fig.savefig(out/'fig_relative_risk.svg',metadata={'Date':None}); plt.close(fig)
    write(out/'relative_risk_grid.csv',data)
    write(out/'relative_risk_thresholds.csv',summaries)
    print('[Relative risk] '+ '; '.join(f"{r['scenario']}: {r['exact_expected_loss_crossover_ratio_per_km']}"
           for r in summaries)+' (conditional tray/km-to-panel/unit expected loss crossover).')
    return summaries

if __name__=='__main__':
    run(Path(__file__).parent/'results')
