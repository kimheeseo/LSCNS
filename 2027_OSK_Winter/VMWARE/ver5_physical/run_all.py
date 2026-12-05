"""Offline, ordered Ver5 run. The Ver3/4 gates are fatal on any mismatch."""
import os
import sys
from pathlib import Path
from tempfile import gettempdir
import argparse
import shutil

os.environ.setdefault('MPLBACKEND','Agg')
os.environ.setdefault('MPLCONFIGDIR',str(Path(gettempdir())/'mpo_matplotlib'))
os.environ.setdefault('XDG_CACHE_HOME',str(Path(gettempdir())/'mpo_graph_cache'))

def main(out):
    from baseline import run as base
    from physical import run as phys
    from route_model import run as graph
    from scale_opt import run as scaleopt
    from constraints import run as constraints
    from constraints_sweep import run as engineering_sweep
    from relative_risk import run as risk_sweep
    out=Path(out).resolve()
    out.mkdir(parents=True,exist_ok=True)
    base(out)
    phys(out)
    graph(out)
    scaleopt(out)
    constraints(out)
    engineering_sweep(out)
    risk_sweep(out)
    print('[8] 독립 매핑·블라인드 GNS3·반복 3회·BFD 시험 계획: validation_plan.md. 이번에는 GNS3 미실행.')
    print('Results:',out)

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out',type=Path,default=Path(__file__).resolve().parent/'results')
    args=parser.parse_args()
    main(args.out)
