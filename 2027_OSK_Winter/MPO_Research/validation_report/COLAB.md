# Colab + GNS3 비교 검증

2026-11-29 · v0.7.1

Colab 노트북에 기존 알고리즘과 SOCA-swap의 비교 표·그래프, Python 재계산, 실제 GNS3 장애 실행 경로를 추가했습니다.

## 검증 범위

| 항목 | 상태 |
|---|---|
| 노트북 JSON 형식과 Python 셀 구문 | nbformat 형식 검증·기본 셀 실행 통과 |
| 기본 노트북 셀 실행 | 기존 프로젝트를 지정한 Linux Python 3.12에서 검증 |
| S07 비대칭 재계산 CLI | 6개 방식 실행 |
| 별도 가상 환경 | 상속 Python 경로를 제거한 새 venv에서 의존성 설치·S01 재계산 확인 |
| GNS3 실행기 | 6방식 × 3장애, 총 18조건의 실제 QEMU/FRR 실행 |
| 호스팅 Colab 웹서비스에서 전체 실행 | NOT RUN |
| 호스팅 Colab 내 GNS3 자동 설치·기동 | NOT RUN |
| 400Gb/s 물리 전송·팬아웃 극성·광손실 | UNVERIFIED |

실제 GNS3 검증은 Colab 노트북에서 호출하는 것과 같은 compare.py live 실행기를 Linux 호스트에서 수행했습니다. Colab 프런트엔드 연결 자체의 실구동 검증은 남아 있습니다.

추가 회귀 검증을 포함한 Python 테스트 27개가 통과했습니다.

## 소형 GNS3 결과

| 방식 | 케이블 단선 | 백본 단선 | 패널 장애 | 해제 후 |
|---|---:|---:|---:|---:|
| Leaf 집적 | 3/6 | 0/6 | 0/6 | 6/6 |
| Spine 집적 | 6/6 | 0/6 | 0/6 | 6/6 |
| 기본 SRLG 분산 | 6/6 | 6/6 | 6/6 | 6/6 |
| SOCA-swap | 6/6 | 6/6 | 6/6 | 6/6 |
| DEAP GA | 6/6 | 6/6 | 6/6 | 6/6 |
| pymoo NSGA-II | 6/6 | 6/6 | 6/6 | 6/6 |

각 방식의 첫 번째 케이블과 회랑 0의 백본·패널이 운반하는 링크 집합을 실제 GNS3에서 중단했습니다. 동일한 물리 자원 종류를 비교하며 중단 링크 수는 설계에 따라 달라집니다. 복구 후 6쌍 모두 연결되는지 확인했습니다. 기본 반복은 조건당 1회이므로 통계적 우열 검증에는 추가 반복이 필요합니다.

[GNS3 비교 그래프](../figures/colab/gns3-comparison.png) · [PDF](../figures/colab/gns3-comparison.pdf)

[실구동 비교 CSV](../results/colab/graph_vs_gns3.csv) · [실구동 원본](../results/colab/) · [S07 분석 CSV](../results/colab/analytical_comparison.csv)

S01에서는 기본 SRLG와 SOCA 및 오픈소스가 같은 해를 얻습니다. S07 비대칭 예제의 길이·목적값 개선과 관측 시간은 STEP 7 자료에서 비교합니다. GNS3의 소형 연결성 결과만으로 새로운 알고리즘의 보편적 우위를 주장할 수 없습니다.

## 실행 방식과 근거

Colab은 공식적으로 로컬 런타임 연결을 제공합니다. GNS3 서버는 QEMU와 uBridge 등 외부 실행 구성요소를 사용합니다. 기존 검증 실행기는 HTTP API 외에 게스트 직렬 콘솔에도 연결하므로, 노트북 커널과 GNS3가 같은 Linux 호스트에서 동작하는 구성을 제공했습니다.

[Google 공식 문서](https://research.google.com/colaboratory/local-runtimes.html) · [GNS3 공식 서버 의존성](https://github.com/GNS3/gns3-server) · [GNS3 KVM 비활성 설정](https://docs.gns3.com/docs/troubleshooting-faq/troubleshoot-gns3)

노트북은 기본값에서 신규 에뮬레이션을 실행하지 않으며 저장된 결과를 표시합니다. RECOMPUTE와 RUN_GNS3가 선택 실행을 제어합니다. Python 3.12의 별도 가상 환경에 STEP 7 고정 의존성을 설치하고, 소스 커밋·런타임 정보를 기록합니다. 이미지와 QEMU 경로가 준비되지 않으면 구체적인 누락 파일을 알려줍니다.

[Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison.ipynb) · [실행 안내](../colab/README.md)

2026-11-30 추가 검증: 독립 편집 노트북의 Google 호스팅 출력·단선 상태 Python 콜백을 확인했습니다. 비교 노트북 전체의 Google 호스팅 실행과 호스팅 GNS3 설치는 별도 미검증입니다. Linux에서 새 알고리즘 80실행·GNS3 18조건을 완료했습니다. [새 실행 기록](EXECUTION_20261130.md).
