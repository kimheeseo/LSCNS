"""Build the offline Colab notebook from tracked code and input snapshots."""
import base64
import io
import json
from pathlib import Path
import textwrap
import zipfile
ROOT=Path(__file__).resolve().parent
SCRIPTS=('baseline.py','physical.py','route_model.py','scale_opt.py','constraints.py','constraints_sweep.py','relative_risk.py','run_all.py','test_research.py')
DOCS=('README_KO.md','stages1_2.md','stages5_6.md','validation_plan.md','constraints_sweep.md','relative_risk.md')
def payload():
    buffer=io.BytesIO()
    with zipfile.ZipFile(buffer,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=9) as z:
        files=[ROOT/name for name in SCRIPTS+DOCS]+sorted((ROOT/'inputs').rglob('*.csv'))
        for f in files:
            i=zipfile.ZipInfo(f.relative_to(ROOT).as_posix()); i.compress_type=zipfile.ZIP_DEFLATED
            z.writestr(i,f.read_bytes(),compresslevel=9)
    return base64.b64encode(buffer.getvalue()).decode('ascii')
def md(s): return dict(cell_type='markdown',metadata={},source=s.splitlines(keepends=True))
def code(s): return dict(cell_type='code',execution_count=None,metadata={},outputs=[],source=s.splitlines(keepends=True))
def build():
    block='\n'.join(textwrap.wrap(payload(),120))
    cells=[
      md('# MPO Ver5 Physical | 오프라인 재현\n\n런타임 → 모두 실행. 코드·입력은 아래에 내장되어 있습니다. 외부 다운로드·설치 없음. 기본 Matplotlib가 필요합니다. 가정/계산 결과이며 실측 결과가 아닙니다.'),
      code("import base64, io, zipfile, sys, os\nfrom pathlib import Path\nworkspace = Path.cwd() / 'ver5_physical_offline'\nworkspace.mkdir(exist_ok=True)\nembedded = \'\'\'\n"+block+"\n\'\'\'\nwith zipfile.ZipFile(io.BytesIO(base64.b64decode(embedded))) as archive:\n    archive.extractall(workspace)\nprint('Embedded source & inputs extracted:', workspace)\n"),
      md('## 1–8단계 실행\n\n107건·63건의 회귀 검증 실패 시 실행을 중단합니다. GNS3는 실행하지 않습니다.'),
      code("import subprocess\nos.environ.setdefault('PYTHONDONTWRITEBYTECODE','1')\nsubprocess.run([sys.executable, 'run_all.py'], cwd=workspace, check=True)\nsubprocess.run([sys.executable, '-m', 'unittest', '-v', 'test_research'], cwd=workspace, check=True)\n"),
      md('## 주요 그림·민감도 그림과 결과 ZIP\n\nColab 파일 탐색기에서 ver5_physical_results.zip을 다운로드할 수 있습니다.'),
      code("import shutil\nresults_zip = shutil.make_archive(str(workspace.parent/'ver5_physical_results'), 'zip', workspace, 'results')\nprint('Results ZIP:', results_zip)\ntry:\n    from IPython.display import SVG, display\nexcept ImportError:\n    pass\nelse:\n    for pattern in ('fig1*','figure2*','fig3*','fig4*','figure5*','*zone*path*','tray_sweep_sensitivity','fig_relative_risk'):\n        for figure in sorted((workspace/'results').glob(pattern+'.svg')):\n            display(SVG(filename=str(figure)))\n")
    ]
    notebook=dict(cells=cells,metadata=dict(kernelspec=dict(display_name='Python 3',language='python',name='python3'),language_info=dict(name='python'),colab=dict(provenance=[])),nbformat=4,nbformat_minor=2)
    (ROOT/'Ver5_Physical.ipynb').write_text(json.dumps(notebook,ensure_ascii=False,indent=1)+'\n',encoding='utf-8')
if __name__=='__main__': build()
