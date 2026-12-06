import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from pathlib import Path
from IPython.display import display, Image
out=Path("ver5_48f_outputs")
out.mkdir(exist_ok=True)
CASES=['A48_shared','A48_split','B48_shared','B48_split']
NAMES=['A48 concentrated / shared','A48 concentrated / split','B48 distributed / shared','B48 distributed / split']
ALPHA=0.4  # dB/km, OS2 1310 nm
PAIR_IL=0.5 # dB per mated pair (assumption)
SPLICE_IL=0.1 # dB (zero splices in baseline)
RESERVE=0.5 # dB (engineering assumption)
BUDGET=3.0 # dB (DR4 reference)
# Ver4.1 virtual floor plan, coordinates in meters
racks={'S1':(0,4),'S2':(0,8),'L1':(60,2),'L2':(60,6),'L3':(60,10),'L4':(60,14)}
routes={'A':[(5,0),(30,0),(55,0)],'B':[(5,16),(5,21),(55,21),(55,16)]}
TRUNK_SLACK=2.0
JUMPER_SLACK=1.0
LEG=0.84
df=pd.DataFrame([{'case': 'A48_shared', 'link': 'S1L1', 'trunk': 'H1', 'route': 'A', 'bank': 1, 'spine_m': 10.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 71.68}, {'case': 'A48_shared', 'link': 'S2L1', 'trunk': 'H1', 'route': 'A', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'A48_shared', 'link': 'S1L2', 'trunk': 'H1', 'route': 'A', 'bank': 3, 'spine_m': 10.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'A48_shared', 'link': 'S2L2', 'trunk': 'H1', 'route': 'A', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'A48_shared', 'link': 'S1L3', 'trunk': 'H2', 'route': 'A', 'bank': 1, 'spine_m': 10.0, 'leaf_m': 16.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'A48_shared', 'link': 'S2L3', 'trunk': 'H2', 'route': 'A', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 16.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 83.68}, {'case': 'A48_shared', 'link': 'S1L4', 'trunk': 'H2', 'route': 'A', 'bank': 3, 'spine_m': 10.0, 'leaf_m': 20.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 83.68}, {'case': 'A48_shared', 'link': 'S2L4', 'trunk': 'H2', 'route': 'A', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 20.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 87.68}, {'case': 'A48_split', 'link': 'S1L1', 'trunk': 'H1', 'route': 'A', 'bank': 1, 'spine_m': 10.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 71.68}, {'case': 'A48_split', 'link': 'S2L1', 'trunk': 'H1', 'route': 'A', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'A48_split', 'link': 'S1L2', 'trunk': 'H1', 'route': 'A', 'bank': 3, 'spine_m': 10.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'A48_split', 'link': 'S2L2', 'trunk': 'H1', 'route': 'A', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'A48_split', 'link': 'S1L3', 'trunk': 'H2', 'route': 'B', 'bank': 1, 'spine_m': 18.0, 'leaf_m': 12.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 93.68}, {'case': 'A48_split', 'link': 'S2L3', 'trunk': 'H2', 'route': 'B', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 12.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 89.68}, {'case': 'A48_split', 'link': 'S1L4', 'trunk': 'H2', 'route': 'B', 'bank': 3, 'spine_m': 18.0, 'leaf_m': 8.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 89.68}, {'case': 'A48_split', 'link': 'S2L4', 'trunk': 'H2', 'route': 'B', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 8.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 85.68}, {'case': 'B48_shared', 'link': 'S1L1', 'trunk': 'H1', 'route': 'A', 'bank': 1, 'spine_m': 10.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 71.68}, {'case': 'B48_shared', 'link': 'S1L2', 'trunk': 'H1', 'route': 'A', 'bank': 2, 'spine_m': 10.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'B48_shared', 'link': 'S1L3', 'trunk': 'H1', 'route': 'A', 'bank': 3, 'spine_m': 10.0, 'leaf_m': 16.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'B48_shared', 'link': 'S1L4', 'trunk': 'H1', 'route': 'A', 'bank': 4, 'spine_m': 10.0, 'leaf_m': 20.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 83.68}, {'case': 'B48_shared', 'link': 'S2L1', 'trunk': 'H2', 'route': 'A', 'bank': 1, 'spine_m': 14.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'B48_shared', 'link': 'S2L2', 'trunk': 'H2', 'route': 'A', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'B48_shared', 'link': 'S2L3', 'trunk': 'H2', 'route': 'A', 'bank': 3, 'spine_m': 14.0, 'leaf_m': 16.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 83.68}, {'case': 'B48_shared', 'link': 'S2L4', 'trunk': 'H2', 'route': 'A', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 20.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 87.68}, {'case': 'B48_split', 'link': 'S1L1', 'trunk': 'H1', 'route': 'A', 'bank': 1, 'spine_m': 10.0, 'leaf_m': 8.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 71.68}, {'case': 'B48_split', 'link': 'S1L2', 'trunk': 'H1', 'route': 'A', 'bank': 2, 'spine_m': 10.0, 'leaf_m': 12.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 75.68}, {'case': 'B48_split', 'link': 'S1L3', 'trunk': 'H1', 'route': 'A', 'bank': 3, 'spine_m': 10.0, 'leaf_m': 16.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 79.68}, {'case': 'B48_split', 'link': 'S1L4', 'trunk': 'H1', 'route': 'A', 'bank': 4, 'spine_m': 10.0, 'leaf_m': 20.0, 'jacket_m': 52.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 83.68}, {'case': 'B48_split', 'link': 'S2L1', 'trunk': 'H2', 'route': 'B', 'bank': 1, 'spine_m': 14.0, 'leaf_m': 20.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 97.68}, {'case': 'B48_split', 'link': 'S2L2', 'trunk': 'H2', 'route': 'B', 'bank': 2, 'spine_m': 14.0, 'leaf_m': 16.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 93.68}, {'case': 'B48_split', 'link': 'S2L3', 'trunk': 'H2', 'route': 'B', 'bank': 3, 'spine_m': 14.0, 'leaf_m': 12.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 89.68}, {'case': 'B48_split', 'link': 'S2L4', 'trunk': 'H2', 'route': 'B', 'bank': 4, 'spine_m': 14.0, 'leaf_m': 8.0, 'jacket_m': 62.0, 'legs_m': 1.68, 'pairs': 4, 'splices': 0, 'reference_m': 85.68}])

# Derive length from coordinates, then independently compare with Ver5.
def mdist(a,b): return sum(abs(x-y) for x,y in zip(a,b))
def pathlen(p): return sum(mdist(a,b) for a,b in zip(p,p[1:]))
def derive(r):
    route=routes[r.route]
    s,l=r.link[:2],r.link[2:]
    sj=mdist(racks[s],route[0])+JUMPER_SLACK
    lj=mdist(racks[l],route[-1])+JUMPER_SLACK
    jacket=pathlen(route)+TRUNK_SLACK
    return pd.Series([sj,lj,jacket,2*LEG,sj+lj+jacket+2*LEG])
df[['calc_spine_m','calc_leaf_m','calc_jacket_m','calc_legs_m','total_m']]=df.apply(derive,axis=1)
for a,b in [('calc_spine_m','spine_m'),('calc_leaf_m','leaf_m'),('calc_jacket_m','jacket_m'),('calc_legs_m','legs_m'),('total_m','reference_m')]:
    assert np.allclose(df[a],df[b]),(a,b)
df['fiber_dB']=ALPHA*df.total_m/1000
df['connector_dB']=df.pairs*PAIR_IL
df['splice_dB']=df.splices*SPLICE_IL
df['IL_dB']=df.fiber_dB+df.connector_dB+df.splice_dB
df['IL_plus_reserve_dB']=df.IL_dB+RESERVE
df['margin_dB']=BUDGET-df.IL_plus_reserve_dB
df['pass_screen']=(df.IL_plus_reserve_dB<=BUDGET)&(df.total_m<=500)
# For non-default positive attenuation, maximum length and maximum loss correspond.
worst=df.loc[df.groupby('case',sort=False).IL_dB.idxmax()].set_index('case').loc[CASES].reset_index()
if (ALPHA,PAIR_IL,SPLICE_IL)==(0.4,0.5,0.1):
    assert np.allclose(worst.IL_dB,[2.035072,2.037472,2.035072,2.039072])
cols=['case','link','trunk','route','calc_spine_m','calc_jacket_m','calc_legs_m','calc_leaf_m','total_m','fiber_dB','connector_dB','IL_dB','IL_plus_reserve_dB','margin_dB','pass_screen']
display(worst[cols].round(6))
display(df[cols].round(6))
df.to_csv(out/'all_32_channels.csv',index=False)
worst[cols].to_csv(out/'worst_4_channels.csv',index=False)

# GNS3-style logical link grouping and physical floor plan.
colors={'H1':'#00876c','H2':'#366db4'}
fig,axes=plt.subplots(2,2,figsize=(13,8),layout='constrained')
for ax,c,name in zip(axes.flat,CASES,NAMES):
    sub=df[df.case==c]
    xs={'S1':1,'S2':3,'L1':0,'L2':1.33,'L3':2.67,'L4':4}
    for r in sub.itertuples():
        s,l=r.link[:2],r.link[2:]
        ax.plot([xs[s],xs[l]],[2.5,1.2],color=colors[r.trunk],lw=2.4,alpha=.85,zorder=1)
    for node,x in xs.items():
        y=2.5 if node[0]=='S' else 1.2
        ax.add_patch(FancyBboxPatch((x-.38,y-.15),.76,.3,boxstyle='round,pad=.05',fc='#146e82',ec='white',zorder=2))
        ax.text(x,y,('Spine-' if node[0]=='S' else 'Leaf-')+node[1:],ha='center',va='center',color='white',fontsize=10,zorder=3)
    if c.endswith('shared'):
        ax.add_patch(FancyBboxPatch((-.42,.12),4.84,.52,boxstyle='round,pad=.03',fc='#eef2f6',ec='#8795a1'))
        for y,h in [(.49,'H1'),(.27,'H2')]:
            ax.plot([-.25,1.12],[y,y],lw=7,color=colors[h],solid_capstyle='round')
        ax.text(2.75,.38,'Shared tray A | 50 m each',ha='center',va='center',fontsize=10)
    else:
        for x,h,route in [(-.42,'H1','A'),(2.05,'H2','B')]:
            ax.add_patch(FancyBboxPatch((x,.12),2.36,.52,boxstyle='round,pad=.03',fc='#eef2f6',ec=colors[h]))
            ax.plot([x+.12,x+2.24],[.46,.46],lw=6,color=colors[h],solid_capstyle='round')
            ax.text(x+1.18,.25,f'Tray {route} | {50 if route=="A" else 60} m',ha='center',fontsize=10)
    w=worst[worst.case==c].iloc[0]
    ax.set_title(name+f' | max {w.IL_dB:.6f} dB',fontweight='bold')
    ax.set(xlim=(-.55,4.55),ylim=(0,2.85));ax.axis('off')
fig.suptitle('Logical uplinks (color = same 48F jacket) and tray assignments',fontsize=16,fontweight='bold')
fig.savefig(out/'48f_topology.png',dpi=160);plt.show()

# Each floor plan highlights the exact longest channel, not all jumper routes.
fig,axes=plt.subplots(2,2,figsize=(14,8),layout='constrained')
for ax,c,name in zip(axes.flat,CASES,NAMES):
    w=worst[worst.case==c].iloc[0]
    sub=df[df.case==c]
    for r in sub[['trunk','route']].drop_duplicates().itertuples():
        p=np.array(routes[r.route],float)
        # Tiny visual offset only if co-routed; does not change lengths.
        offset=.27 if c.endswith('shared') and r.trunk=='H2' else 0
        ax.plot(p[:,0],p[:,1]+offset,c=colors[r.trunk],lw=3.5,label=f'{r.trunk} / {r.route}: {pathlen(p):.0f} m')
    for node,(x,y) in racks.items():
        ax.scatter(x,y,marker='s',s=140,c='#146e82',zorder=4)
        ax.text(x+(-1 if x==0 else 1),y,node,ha='right' if x==0 else 'left',va='center',fontsize=10)
    for route in sub.route.unique():
        for lab,pt in [('PP-S'+route,routes[route][0]),('PP-L'+route,routes[route][-1])]:
            ax.scatter(*pt,marker='D',s=38,c='#475569',zorder=4)
            ax.annotate(lab,pt,xytext=(0,-12),textcoords='offset points',ha='center',fontsize=8)
    s,l=w.link[:2],w.link[2:]; a,b=routes[w.route][0],routes[w.route][-1]
    for node,pt,label in [(s,a,f'{w.calc_spine_m:g} m incl. slack'),(l,b,f'{w.calc_leaf_m:g} m incl. slack')]:
        x,y=racks[node]
        ax.plot([x,x,pt[0]],[y,pt[1],pt[1]],'--',c='#d97706',lw=2,zorder=3)
        ax.annotate(label,(x,(y+pt[1])/2),xytext=(5 if x==0 else -5,0),textcoords='offset points',ha='left' if x==0 else 'right',fontsize=8,color='#92400e')
    ax.set_title(f'{name} | longest {w.link} = {w.total_m:.2f} m',fontweight='bold')
    ax.set(xlim=(-5,65),ylim=(-4,24),xlabel='x (m)',ylabel='y (m)',aspect='equal')
    ax.grid(alpha=.15);ax.legend(loc='upper center',fontsize=8)
fig.suptitle('Ver4.1 virtual floor plan | orange = longest-channel jumpers',fontsize=15,fontweight='bold')
fig.savefig(out/'48f_physical_routes.png',dpi=160);plt.show()

fig,ax=plt.subplots(figsize=(12,3.1),layout='constrained')
ax.axis('off')
labels=['Spine\nDR4','Spine\njumper','MPO panel\n+ 0.84 m leg','48F trunk\n(one 12F bank)','0.84 m leg\n+ MPO panel','Leaf\njumper','Leaf\nDR4']
x=np.arange(7)
for i,(xx,label) in enumerate(zip(x,labels)):
    ax.add_patch(FancyBboxPatch((xx-.42,.6),.84,.52,boxstyle='round,pad=.04',fc='#146e82' if i in [0,6] else '#e2e8f0',ec='#64748b'))
    ax.text(xx,.86,label,ha='center',va='center',fontsize=9,color='white' if i in [0,6] else '#172b3a')
    if i<6: ax.plot([xx+.43,xx+.57],[.86,.86],c='#64748b')
for k,xx in enumerate([.5,1.5,4.5,5.5],1):
    ax.scatter(xx,.86,c='#d97706',s=35,zorder=3)
    ax.text(xx,.49,f'C{k}',ha='center',color='#92400e',fontweight='bold')
ax.text(3,.15,'Four mated-pair loss terms (assumed reference planes) + fiber attenuation along one channel',ha='center',fontsize=11)
ax.set(xlim=(-.55,6.55),ylim=(0,1.4))
fig.savefig(out/'48f_channel.png',dpi=160);plt.show()

import shutil
zip_path=shutil.make_archive('48f_loss_outputs','zip',out)
try:
    from google.colab import files
    files.download(zip_path)
except ImportError:
    print(zip_path)
