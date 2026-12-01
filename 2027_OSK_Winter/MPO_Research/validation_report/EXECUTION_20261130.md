# Colab·알고리즘·GNS3 실행 검증

2026-11-30 KST · v0.8.1 · 실행 소스 e94bcf19e178cb41f5db01afab425b4813828212

## 이번에 실제 실행한 범위

| 실행 | 결과 | 증거 |
|---|---|---|
| Google 호스팅 Colab 독립 편집 노트북 | 기본 셀 실행, 출력 프레임·Python 콜백 확인 | 아래 서비스 관찰 기록 |
| Colab 같은 케이블 전체 단선 | 10장비·12연결에서 활성 링크 10개, 서버 3/6쌍 | 화면과 다음 Python 셀 출력 일치 |
| 비교·편집 노트북 기본 코드 셀 | 로컬 IPython에서 8셀·5셀, 예외 0개 | 출력 포함 노트북 2개 |
| 오픈소스 최적화 비교 | 80실행 모두 feasible | 새 CSV·버전·실행 로그 |
| 실제 GNS3/QEMU/FRR 장애 실험 | 18/18 예측 일치, 18/18 복구 후 6/6쌍 | 새 CSV·원본 JSONL 압축 |
| Python 회귀 검증 | 33개 통과 | python_tests.log |

[실행 결과](../results/execution_20261130/) · [출력 포함 로컬 노트북](../results/execution_20261130/notebooks/) · [논문 검토 코멘트](../research_report/PAPER_REVIEW_COMMENTS_20261130.md)

## Google 호스팅 Colab 관찰 기록

[독립 편집 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb)을 Google CPU Python 3 런타임에서 실행했습니다. 초기 모델의 10장비·12링크·4서버·6/6쌍과 Python 동기화 완료 문구를 확인했습니다. S1L1을 선택해 같은 케이블 전체 단선을 누른 뒤 다음 요약 셀을 다시 실행했습니다.

관찰한 Python 출력:

```python
{'result_type': 'graph_model', 'nodes': 10, 'links': 12,
 'servers': 4, 'connected_pairs': 3, 'total_pairs': 6,
 'enabled_links': 10}
```

화면도 “10개 장비 · 12개 연결 · 서버 연결 3/6쌍 · 공통 Spine 모델”로 표시했습니다. 이는 호스팅 Colab에서 JavaScript 편집 상태가 Python 모델 파일에 반영됐다는 서비스 관찰 증거입니다. 브라우저 세션이 종료되어 해당 Google 실행 노트북의 다운로드와 호스팅 화면에서의 복구 재확인은 완료하지 못했습니다. 원격 실행 아카이브로 오인하지 않도록 출력 노트북 파일명에 local을 붙였습니다. 복구는 아래 실제 GNS3 실험과 기존 로컬 편집기 검사에서 확인했습니다.

호스팅 Colab 안에 GNS3·라우터 OS를 설치·기동한 것은 아닙니다. 비교 노트북 전체의 Google 호스팅 실행도 별도 미검증입니다.

## 로컬 출력 노트북과 새 계산의 구분

로컬 커널의 TCP 시작은 환경의 소켓 제한으로 실패했습니다. 대안으로 IPython in-process 실행과 출력 캡처를 사용해 원본 노트북의 기본 코드 셀을 실행했습니다. 이미지·HTML·텍스트 출력과 실행 출처 메타데이터를 저장하고 nbformat으로 검사했습니다. 이는 Google 호스팅 실행 파일이나 표준 원격 Jupyter 커널 실행 기록이 아닙니다.

기본 셀의 RECOMPUTE와 RUN_GNS3는 False이므로 기본 표·그림에는 종전 저장 결과가 표시됩니다. **이번 새 80회 비교와 실제 18조건 장애는 CLI로 별도 실행**했으며, 새 결과를 아래 경로에 보존했습니다. 기존 결과를 덮어쓰지 않았습니다.

- [알고리즘 원본 80행](../results/execution_20261130/benchmark/opensource_benchmark.csv)
- [새 요약](../results/execution_20261130/benchmark/opensource_summary.csv) · [패키지 버전](../results/execution_20261130/benchmark/opensource_versions.json)
- [실구동 요약](../results/execution_20261130/gns3/summary.csv) · [그래프 비교](../results/execution_20261130/gns3/graph_vs_gns3.csv)
- [18개 원본 events.jsonl 압축](../results/execution_20261130/gns3/raw_events.zip)

재실행 명령은 준비된 Linux GNS3 호스트에서 실행합니다. 새 출력 경로와 실제 이미지·QEMU 경로를 지정해야 합니다.

```bash
# 프로젝트의 2027_OSK_Winter/MPO_Research 경로
python -m pip install -r analysis/step7/requirements.txt
PYTHONPATH=analysis/step7 python - <<'PY'
from pathlib import Path
import benchmark
benchmark.OUT = Path('/tmp/mpo-new-benchmark')
benchmark.main()
PY
python colab/compare.py live --server http://127.0.0.1:13080 \
  --images /absolute/path/to/guest --qemu /absolute/path/to/qemu-system-x86_64 \
  --output /tmp/mpo-new-gns3
PYTHONPATH=. python -m unittest discover -s tests -v
```

이번 환경은 Linux x86-64, Python 3.12.14, GNS3 2.2.55, QEMU TCG, 기존 Linux/FRR 게스트입니다. 벤치마크는 2규모 × 2길이 조건 × 5시드 × 4방법, DEAP 1.4 계열·pymoo 0.6.2입니다. DEAP 패키지 고정 설치 규격은 1.4.4이며 라이브러리 __version__은 1.4를 반환합니다. 알고리즘과 GNS3 실행의 일부 시간이 겹치므로 벽시계 시간은 통제된 성능 비교가 아닙니다.

## GNS3 결과

| 배치 | 케이블 단선 중 | 공통 백본 단선 중 | 패널 단선 중 | 모든 조건 복구 후 |
|---|---:|---:|---:|---:|
| Leaf 집적 | 3/6 | 0/6 | 0/6 | 6/6 |
| Spine 집적 | 6/6 | 0/6 | 0/6 | 6/6 |
| SRLG 분리 | 6/6 | 6/6 | 6/6 | 6/6 |
| SOCA-swap | 6/6 | 6/6 | 6/6 | 6/6 |
| DEAP GA | 6/6 | 6/6 | 6/6 | 6/6 |
| pymoo NSGA-II | 6/6 | 6/6 | 6/6 | 6/6 |

조건별 반복은 1회이며 장애 유지 시간은 9초입니다. 실제 실험은 소형 S01에서 인터페이스 carrier를 내리는 방식입니다. 표는 안정 상태의 ping 연결성을 검증합니다. 정확한 패킷 손실 시간이나 400Gb/s 처리량 측정으로 해석하지 않습니다.

![새 GNS3 장애 결과](../results/execution_20261130/figures/gns3-fault-comparison.png)

## 논문 해석과 남은 범위

새 S07 비대칭 예제에서 SOCA-swap·DEAP·pymoo의 목적값과 길이는 같았습니다. 고정 홀짝 배치 대비 개선은 확인됐지만 신규 알고리즘의 보편적 우위를 입증하지 않습니다. [코멘트 보고서](../research_report/PAPER_REVIEW_COMMENTS_20261130.md)에 비교 예산·탐색 공간·위험 지표·실측 보강점을 정리했습니다.

실물 MPO 팬아웃 극성과 삽입손실, 실제 400Gb/s 광 처리량, 임의 편집 구성의 IP/BGP 자동 생성, Docker/VPCS 프로필의 기동, 대형 S07 패킷 실구동은 여전히 미검증 또는 미구현입니다. 기존 Step 7 Monte Carlo 전체는 이번 재실행 범위에 포함하지 않았습니다.
