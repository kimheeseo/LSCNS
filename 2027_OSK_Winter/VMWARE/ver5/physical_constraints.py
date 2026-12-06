"""Ver5 deterministic screening; not an installation approval."""
import csv, math, json, shutil
from pathlib import Path
from collections import defaultdict
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent
INP, OUT = ROOT/'inputs', ROOT/'results'
OUT.mkdir(exist_ok=True)
# Reference values and explicitly assumed design criteria
ALPHA = 0.4       # dB/km, OS2 at 1310 nm (Corning PGS098)
BUDGET = 3.0      # dB, Cisco QSFP-400G-DR4 (500 m)
RESERVE = 0.5     # engineering allowance, assumption
OD = {24:7.2, 48:8.5, 96:10.0} # mm, Corning PGS098
JUMPER_OD = 2.0   # mm, proxy based on PGS098 rev8
INSTALL_FACTOR = 15 # assumed loaded bend-radius multiplier; confirm SKU
TRUNK_OPER_FACTOR = 5 # Corning generic spec
JUMPER_OPER_FACTOR = 5 # assumed proxy
TRAY_W, TRAY_H, FILL_LIMIT = 100, 50, 40 # mm, mm, %, study assumptions
CORNER_RADIUS = 150 # mm, proposed cable centerline, not surveyed

def read(name): 
    with (INP/(name+'.csv')).open(newline='',encoding='utf-8') as f: return list(csv.DictReader(f))
def write(name, rows):
    with (OUT/(name+'.csv')).open('w',newline='',encoding='utf-8') as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)
def rnd(x): return round(x,6)
links,trunks,segments,trays,prior = map(read,['link_channels','trunks','route_segments','tray_inventory','summary'])
cases=[r['case'] for r in prior]
assert len(cases)==7 and len(links)==56
diam={(r['case'],r['cable_id']):OD[int(r['fibers'])] for r in trunks}
roles={(r['case'],r['assembly']):r['route_role'] for r in segments}
def diameter(c,a): return diam[(c,a)] if roles[(c,a)]=='trunk' else JUMPER_OD

# Worst-lane per-link envelope. Four interfaces is a conservative physical
# accounting assumption, not a statement about vendor reference planes.
opt=[]
for r in links:
    c,l=r['case'],r['logical_link_id']
    length=float(r['channel_fiber_m']); n=int(r['connector_mated_pairs']); s=int(r['splices_assumed'])
    loss_f=ALPHA*length/1000; loss_s=s*0.1
    for pair in [0.35,0.50,0.60,0.75]:
        loss=loss_f+n*pair+loss_s
        opt.append(dict(case=c,link=l,channel_m=length,mated_pairs=n,splices=s,pair_loss_dB=pair,
            fiber_loss_dB=rnd(loss_f),channel_loss_dB=rnd(loss),reserve_dB=RESERVE,
            margin_after_reserve_dB=rnd(BUDGET-loss-RESERVE),
            max_pair_loss_dB=rnd((BUDGET-RESERVE-loss_f-loss_s)/n),
            pass_screen=length<=500 and loss+RESERVE<=BUDGET))
write('optical_channels',opt)
fill=[]
for r in trays:
    c,t=r['case'],r['tray']; assemblies=r['assemblies'].split('|')
    assert len(assemblies)==int(r['assembly_count'])
    area=sum(math.pi*diameter(c,a)**2/4 for a in assemblies)
    for w,h,bg in [(100,50,0),(100,50,30),(100,50,38),(25,10,0)]:
        project=100*area/(w*h)
        fill.append(dict(case=c,tray=t,assembly_count=len(assemblies),width_mm=w,height_mm=h,
            project_area_mm2=rnd(area),project_fill_pct=rnd(project),background_pct=bg,
            total_fill_pct=rnd(project+bg),limit_pct=FILL_LIMIT,pass_screen=project+bg<=FILL_LIMIT,
            max_background_pct=rnd(FILL_LIMIT-project)))
write('tray_fill',fill)

# Reconstruct continuous assembly polyline from ordered segments.
groups=defaultdict(list)
for r in segments: groups[(r['case'],r['assembly'])].append(r)
bend=[]
for (c,a),rows in groups.items():
    pts=[]
    for r in rows:
        p=[tuple(map(float,q.split(':'))) for q in r['geometry'].split('|')]
        if pts: 
            assert pts[-1]==p[0], (c,a,pts,p)
            pts.extend(p[1:])
        else: pts=p
    lengths=[math.dist(x,y)*1000 for x,y in zip(pts,pts[1:])]
    turns=[]
    for j in range(1,len(pts)-1):
        v=[pts[j][i]-pts[j-1][i] for i in range(2)]
        u=[pts[j+1][i]-pts[j][i] for i in range(2)]
        dot=sum(x*y for x,y in zip(v,u))
        assert abs(dot)<1e-8 or dot>0
        turns.append(1 if abs(dot)<1e-8 else 0)
    corners=[0]+turns+[0]
    limits=[lengths[j]/(corners[j]+corners[j+1]) for j in range(len(lengths)) if corners[j]+corners[j+1]]
    max_r=min(limits) if limits else None
    d=diameter(c,a)
    oper=d*(TRUNK_OPER_FACTOR if roles[(c,a)]=='trunk' else JUMPER_OPER_FACTOR)
    loaded=d*INSTALL_FACTOR
    for radius in [50,100,150,200]:
        fit=max_r is None or radius<=max_r
        bend.append(dict(case=c,assembly=a,role=roles[(c,a)],diameter_mm=d,turns=sum(turns),
            assumed_bend_mm=radius,operation_min_mm=oper,installation_min_mm=loaded,
            geometric_upper_bound_mm='' if max_r is None else rnd(max_r),
            polyline_fit=fit,operation_screen=not sum(turns) or (fit and radius>=oper),
            installation_screen=not sum(turns) or (fit and radius>=loaded),
            site_status='unverified; rack/slack/furcation/obstacles not assessed'))
write('bend_radius',bend)
summary=[]
for r in prior:
    c=r['case']; o=[x for x in opt if x['case']==c]; f=[x for x in fill if x['case']==c and x['width_mm']==100 and x['background_pct']==0]; b=[x for x in bend if x['case']==c and x['assumed_bend_mm']==CORNER_RADIUS]
    base=[x for x in o if x['pair_loss_dB']==0.5]; high=[x for x in o if x['pair_loss_dB']==0.75]
    summary.append(dict(case=c,trunks=r['trunks'],trunk_order_m=r['trunk_order_m'],
        max_channel_m=r['max_channel_fiber_m'],max_loss_050_dB=max(x['channel_loss_dB'] for x in base),
        max_loss_075_dB=max(x['channel_loss_dB'] for x in high),min_pair_limit_dB=min(x['max_pair_loss_dB'] for x in o),
        optical_pass_050=sum(x['pass_screen'] for x in base),optical_pass_075=sum(x['pass_screen'] for x in high),
        max_tray_fill_pct=max(x['project_fill_pct'] for x in f),max_required_install_radius_mm=max(x['installation_min_mm'] for x in b),
        radius_150_all_pass=all(x['installation_screen'] for x in b),
        worst_base_reach_pct=r['worst_base_pct'],worst_rack_entry_reach_pct=r['worst_with_rack_entry_pct'],
        site_validated=False))
write('summary',summary)
assert len(opt)==224 and all(x['optical_pass_050']==8 and x['optical_pass_075']==0 for x in summary)
assert all(x['radius_150_all_pass'] for x in summary)
s={x['case']:x for x in summary}
assert s['B48_split']['max_tray_fill_pct']*2==s['B48_shared']['max_tray_fill_pct'] or abs(s['B48_split']['max_tray_fill_pct']*2-s['B48_shared']['max_tray_fill_pct'])<1e-5
# Figure: loss sensitivity, tray fill, installed bend-radius envelope
fig,ax=plt.subplots(1,3,figsize=(13,4.7),layout='constrained')
p=[0.35,0.5,0.6,0.75]
for c,color in [('B48_shared','#d97706'),('B48_split','#007f87')]:
    oo=[x for x in opt if x['case']==c]
    ax[0].plot(p,[max(x['channel_loss_dB'] for x in oo if x['pair_loss_dB']==q)+RESERVE for q in p],marker='o',label=c,color=color)
ax[0].axhline(BUDGET,color='#b91c1c',ls='--',label='3 dB budget')
ax[0].set(xlabel='Assumed loss / mated pair (dB)',ylabel='Worst channel + reserve (dB)',title='Optical screening');ax[0].legend(fontsize=8)
labels=[x['case'].replace('_','\n') for x in summary]; colors=['#007f87' if x['case']=='B48_split' else '#94a3b8' for x in summary]
ax[1].bar(labels,[x['max_tray_fill_pct'] for x in summary],color=colors);ax[1].set(title='Max added tray fill',ylabel='% (100 × 50 mm)');ax[1].tick_params(axis='x',labelsize=7)
ax[2].bar(['24F','48F','96F'],[OD[k]*INSTALL_FACTOR for k in [24,48,96]],color=['#94a3b8','#007f87','#94a3b8']);ax[2].axhline(CORNER_RADIUS,color='#b91c1c',ls='--',label='Proposed 150 mm')
ax[2].set(title='Installation radius proxy',ylabel='mm (assumed 15 × OD)');ax[2].legend(fontsize=8)
fig.suptitle('Ver5 | Physical feasibility screening — synthetic site, not measured',fontweight='bold')
fig.savefig(OUT/'physical_screening.png',dpi=125);plt.close(fig)
print(json.dumps(summary,indent=2,ensure_ascii=False))
