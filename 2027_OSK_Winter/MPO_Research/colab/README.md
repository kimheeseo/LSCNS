# Colab + GNS3 알고리즘 비교

[Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison.ipynb) · [노트북](MPO_GNS3_Algorithm_Comparison.ipynb) · [검증 보고서](../validation_report/COLAB.md)

[네트워크 직접 편집 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb)에서 장비 추가·이동·포트 연결과 도식 저장을 사용할 수 있습니다. [편집기 안내](editor/README.md)

## 연구원 제공 실행본 보존 (2026-12-06 KST)

- [출력이 포함된 원본 노트북](MPO_GNS3_Algorithm_Comparison_executed.ipynb) · [Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison_executed.ipynb).
- 루트의 실행본을 이 폴더로 이동했다. Colab 배지의 경로만 수정하고 코드와 출력을 유지했다. 기존 최신 재현용 노트북은 유지한다(코드 셀 구성 7개 vs 9개로 상이).
- 출력 기록상 2026-11-29 14:24 UTC 세션에서 기본 조회 셀이 실행되었고, RECOMPUTE=False, RUN_GNS3=False, RUN_PHYSICAL=False로 신규 알고리즘 재계산·GNS3 실구동·물리 최적화는 확인되지 않았다. 물리 비교 셀은 미실행 상태다.
- 알고리즘 비교 전용 ZIP은 이번 첨부에 포함되지 않았다. 함께 받은 ZIP은 독립 VMWARE 연구의 [Ver3 전수 분석](../../VMWARE/ver3/exhaustive/mpo_107_results.zip)과 [Ver4 물리 매핑](../../VMWARE/ver4/mpo_ver4_results.zip)으로 각각 보존한다.

## 실행 순서

1. Colab에서 노트북을 열고 기본 셀을 실행합니다. S07 대칭/비대칭 예제의 기존 SRLG·SOCA-swap·DEAP GA·pymoo NSGA-II 표와 그림, 저장된 GNS3 장애 비교를 표시합니다.
2. Python 알고리즘을 다시 실행하려면 Python 3.12 런타임에서 RECOMPUTE=True로 설정합니다. 고정 의존성은 별도 가상 환경에 설치하며, 6개 방식의 목적값·길이·연결성·시간과 배치 JSON을 출력합니다.
3. 실제 장애 실험은 준비된 Linux GNS3 호스트에 Colab 로컬 런타임을 연결합니다. RUN_GNS3=True, SERVER, IMAGES, QEMU를 지정하면 6방식 × 3장애를 같은 S01 랩에서 실행합니다.
4. REPEATS는 조건별 반복 수입니다. 기본 1회이며, 늘리면 실행시간과 기록량이 증가합니다. 결과 ZIP에 원본 JSONL, 배치와 비교 CSV가 포함됩니다. 가상 환경은 ZIP에서 제외합니다.

[Colab 공식 로컬 런타임 연결](https://research.google.com/colaboratory/local-runtimes.html) · [GNS3·게스트 준비](../gns3/step2/README.md)

기본 그래프 조회는 IPython과 matplotlib를 사용합니다. Colab 기본 런타임에 제공되며, 별도 로컬 Jupyter 환경은 먼저 설치합니다.

## GNS3 실행 환경

검증 환경은 Linux x86-64, Python 3.12, GNS3 2.2.55, QEMU TCG, uBridge, Linux/FRR 게스트 10개입니다. GNS3 서버와 노트북의 실행 커널은 같은 호스트에 둡니다. 실행기는 HTTP API와 게스트 직렬 콘솔 TCP 포트 모두에 접근해야 합니다.

호스팅 Colab 단독으로 GNS3를 설치·기동하는 구성은 미검증입니다. GNS3 서버만 원격 API로 연결하는 구성도 콘솔 포워딩과 서버 측 이미지 경로를 추가로 맞춰야 합니다. 기본 제공 방식은 Colab 웹 UI와 준비된 로컬 런타임의 조합입니다.

GNS3 API 인증이 설정되어 있으면 실행 환경의 GNS3_USER/GNS3_PASSWORD를 사용합니다. 노트북 셀에 자격 증명을 저장하지 않고 기존 환경변수를 읽습니다.

## 무엇을 비교하는가

| 비교 | 대상 |
|---|---|
| S01 GNS3 | Leaf/Spine 집적, SRLG, SOCA-swap, DEAP GA, pymoo NSGA-II의 케이블·백본·패널 장애 |
| S07 Python | 동일한 경로 변수·초기 배치에서 목적값, 길이와 관측 계산시간 |
| 대칭/비대칭 | Spine 위치에 따른 30m 우회가 있는 합성 예제와 기본 길이 예제 |
| 결과 유형 | 저장 결과, 새 분석 계산, 새 GNS3 에뮬레이션을 구분 |

S01의 기본 SRLG와 SOCA는 같은 해입니다. 작은 랩만으로 알고리즘 우위를 판정할 수 없습니다. S07에서는 제한된 경로 공간의 정확 기준과 오픈소스 비교 결과를 함께 제공합니다. 실제 400Gb/s 처리량과 실물 광손실은 미측정입니다.

## CLI 재현

저장소의 2027_OSK_Winter/MPO_Research 경로에서 실행합니다.

```bash
python -m pip install -r analysis/step7/requirements.txt
python colab/compare.py export --spines 8 --leaves 64 --asymmetric --output /tmp/mpo-analytical-run01
python colab/compare.py live --server http://127.0.0.1:13080 \
  --images /absolute/path/to/guest --qemu /usr/bin/qemu-system-x86_64 \
  --output /tmp/mpo-live-run01
```

매 실행마다 새 출력 경로를 사용합니다. 노트북은 자동으로 시각을 포함한 경로를 생성합니다. 제한된 실험만 실행하려면 --algorithms leaf srlg soca-swap 또는 --faults cable backbone을 사용합니다.

2026-11-30 추가 검증: 독립 편집 노트북의 Google 호스팅 출력·단선 상태 Python 콜백을 확인했습니다. 비교 노트북 전체의 Google 호스팅 실행과 호스팅 GNS3 설치는 별도 미검증입니다. Linux에서 새 알고리즘 80실행·GNS3 18조건을 완료했습니다. [새 실행 기록](../validation_report/EXECUTION_20261130.md).
