# 2027 OSK Winter | MPO 광케이블 배치 및 복원력 연구

정리일: 2026-12-02 · 기존 연구 v0.8.3 기준

이 문서는 VMWARE 폴더의 실습 자료를 제외하고 기존 Python/Colab/GNS3 연구를 한 곳에서 탐색하기 위한 독립 연구 인덱스다. 기존 소스·결과는 MPO_Research에 함께 이동했으며 실행 URL도 새 경로를 사용한다.

## 1. 연구 개요

**가제:** 공유위험 그룹을 고려한 Leaf–Spine 데이터센터의 MPO 트렁크 집적도와 물리 경로 배치 평가

동일한 논리 연결성을 갖는 데이터센터라도 MPO 트렁크·패널·트레이를 공유하면 하나의 물리 장애가 복수 링크를 끊을 수 있다. 광케이블의 설치 수량·길이·심수·트레이 점유율·광손실과 장애 복원력의 절충 관계를 평가한다.

기본 S01은 2 Spine, 4 Leaf, 4 서버, 8개 정격 400Gb/s 업링크(합계 3.2Tb/s)이다. 서버 접속 링크 4개는 업링크 BOM과 용량 합계에서 제외한다. S07 분석은 8 Spine × 64 Leaf(512 업링크)까지 확장한다. 속도는 분석 입력이며 실제 광 처리량이 아니다.

**[연구 목표 및 Leaf–Spine 그림 해석 (2026-12-03)](../research_report/RESEARCH_OBJECTIVE_KO.md)** — 기존 SRLG 개념과 차별화 후보, 단일/복수 트렁크 장애의 이론 비교, 향후 검증 과제.

## 2. 실행 및 데이터 바로가기

| 구분 | 자료 |
|---|---|
| 웹 시각화 | [기본 토폴로지](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/) · [연구 앱](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/research/) |
| Colab 알고리즘 비교 | [실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison.ipynb) · [매뉴얼](../colab/README.md) |
| Colab 네트워크 편집 | [실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb) · [매뉴얼](../colab/editor/README.md) |
| Colab 물리 제약 최적화 | [실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Physical_Optimization.ipynb) · [STEP 8 실행 기록](../analysis/step8/COLAB_EXECUTION.md) · [출력 포함 노트북](../results/step8/latest/MPO_Physical_Optimization.executed.ipynb) |
| 기존 GNS3 | [프로젝트](../gns3/MPO-400G-SRLG-Lab.gns3) · [한국어 실행 매뉴얼](../README_KO.md) |
| 논문 | [결과 정리](../research_report/RESULTS_KO.md) · [검토 코멘트](../research_report/PAPER_REVIEW_COMMENTS_20261130.md) |

## 3. 단계별 자료 및 검증 범위

| 단계 | 주요 연구 | 근거 |
|---|---|---|
| STEP 1 | MPO 매핑·극성·DR4 손실·BOM 설계 | [검증](../validation_report/STEP1.md) · [광 설계](../optical_cabling/DESIGN_KO.md) · [후속 검증](../validation_report/STEP1_FOLLOWUP.md) |
| STEP 2 | 소형 GNS3/FRR eBGP 및 ECMP 실구동 | [검증](../validation_report/STEP2.md) · [실행](../gns3/step2/README.md) |
| STEP 3 | 장애 주입·복구·중첩 SRLG | [검증](../validation_report/STEP3.md) · [실행](../gns3/step3/README.md) |
| STEP 4 | 반복 장애 계측 및 이론 분석 | [검증](../validation_report/STEP4.md) · [데이터](../results/step4/) · [그림](../figures/step4/) · [분석](../analysis/step4/README.md) |
| STEP 5 | S01 교차검증 및 S07까지 규모 확장 | [검증](../validation_report/STEP5.md) · [분석](../analysis/step5/README.md) · [결과](../results/step5/) |
| STEP 6 | 배치 알고리즘과 제한된 정확 기준·소형 Case D 실구동 | [검증](../validation_report/STEP6.md) · [분석](../analysis/step6/README.md) · [결과](../results/step6/) · [그림](../figures/step6/) |
| STEP 7 | 오픈소스 비교·가용도·비용·웹 앱 | [검증](../validation_report/STEP7.md) · [분석](../analysis/step7/README.md) · [결과](../results/step7/) · [그림](../figures/step7/) |
| STEP 8 | 심수·트레이·손실·굽힘·단선 영향 공동 평가, Python 노트북 실행 결과 저장됨 | [모델](../analysis/step8/README.md) · [실행 기록](../analysis/step8/COLAB_EXECUTION.md) · [출처](../results/step8/latest/provenance.json) · [데이터](../results/step8/latest/) |

## 4. 배치 및 알고리즘 비교

| 방식 | 정의 | 특징 |
|---|---|---|
| Case A / Leaf | Leaf 중심 트렁크 집적 | 관리 편의, 공통 물리 자원 장애 집중 가능 |
| Case B / Spine | Spine 중심 집적 | 관리 편의, 공통 경로 장애 가능 |
| Case C | 개별 케이블 | 트렁크 단선 범위 감소, 수량 증가 |
| Case D / SRLG | 이중 회랑으로 위험 분산 | 공통 장애 완화, 추가 물리 자원 필요 |
| Near-greedy | 가까운 회랑 우선 균형 배정 | 단순 비교 기준 |
| SOCA-swap | 균형을 유지하며 Spine 쌍 교환 | 지역 탐색, 일반적 전역 최적 보장 없음 |
| DEAP GA | DEAP 라이브러리 기반 유전 알고리즘 | 단일 목적 비교 |
| pymoo NSGA-II | pymoo 라이브러리 기반 다목적 진화 알고리즘 | 상충 목적 비교 |
| Exact-balanced | 균형 이진 회랑 배정 전수 탐색 | 제한된 공간의 정확 기준 |

Case A–D는 물리 배치 유형이고 나머지는 경로 배정 방식이다. STEP 8의 8개 비교 방식은 Leaf, Spine, SRLG, Near-greedy, SOCA-swap, DEAP GA, pymoo NSGA-II, Exact-balanced이며 Case C는 독립 비교 행이 아니다.

## 5. 핵심 결과

### STEP 7 / 2026-11-30 재실행

S07 합성 비대칭 예제의 고정 홀짝 SRLG 대비 SOCA-swap 목적값은 0.122141 → 0.109691(약 10.19% 감소), 길이는 16,936 → 13,096m(약 22.67% 감소). DEAP·pymoo와 해의 품질은 동일하다. 계산 예산이 달라 시간 우위를 일반화할 수 없다. 18개 소형 GNS3 장애 조건이 그래프 예측과 일치했고 모두 복구 후 6/6 서버 쌍 통신을 확인했다. 조건별 1회이며 실제 광 처리량이나 실물 MPO 검증은 아니다.

[재실행 증빙](../validation_report/EXECUTION_20261130.md) · [원본 데이터](../results/execution_20261130/)

### STEP 8 / 물리 제약 분석

400G DR4 기준 8활성심 / 12슬롯을 사용하고 12·24·48·96·144F 후보를 탐색한다. 트레이 점유율은 케이블 단면적 합 / 가용 단면적, 채널 손실은 광섬유 감쇠 + 접속 손실 + 융착 손실로 평가하고 설계 여유를 별도 반영한다. 기본 외경·굽힘·40% 점유 한도 등은 합성 가정이다. 단일 트렁크 단선 영향 링크 수도 출력한다.

아래는 저장된 2026-11-30 UTC GitHub Actions nbclient 분석 결과의 일부(고정 SRLG 및 SOCA-swap, seed 2027)다.

| 조건 | 방식 | 목적값 J | 총길이(m) | 트렁크 수 | 최대 채널 손실(dB) |
|---|---|---:|---:|---:|---:|
| S01 | SRLG / SOCA-swap | 0.079108 | 73 | 2 | 1.4156 |
| S03 | SRLG | 0.074175 | 218 | 4 | 1.4288 |
| S03 | SOCA-swap | 0.069038 | 158 | 4 | 1.4168 |
| S03-constrained | SRLG | 0.098603 | 424 | 8 | 2.1288 |
| S03-constrained | SOCA-swap | 0.091028 | 304 | 8 | 2.1168 |

Near-greedy, DEAP GA, pymoo NSGA-II, Exact-balanced도 SOCA-swap과 동일 목적값을 얻었다. Leaf/Spine 공용 회랑 방식은 해당 조건에서 서비스·SRLG 용량 제약 위반으로 infeasible이다. 이를 알고리즘 우위나 실제 광케이블 실측 결과로 해석하지 않는다.

3개 시나리오 × 5심수 × (결정적 6방식 + 확률적 2방식 × 3시드) = 180 후보 결과. GitHub Actions nbclient 실행과 Google 호스팅 Colab 자체 실행은 구분한다.

[요약 CSV](../results/step8/latest/summary.csv) · [방식별 선택 해](../results/step8/latest/best_by_method.csv) · [전체 후보](../results/step8/latest/all_candidates.csv)

![S03 목적값 비교](../results/step8/latest/S03-objective.png)

![S03 제약 조건의 최대 광손실](../results/step8/latest/S03-constrained-max_loss_db.png)

## 6. 논문 작성 및 검증 과제

- 기여의 중심: MPO 집적도·물리 경로 공유·설치 제약·복원력의 공동 평가. 기존 SRLG 이론 또는 교환 탐색 자체가 새롭다는 주장은 피한다.
- 동일 자원·동일 탐색 예산에서 비교하고 실제 또는 무작위 복수 도면과 확률적 방법의 추가 시드로 검증한다.
- STEP 7 Monte Carlo 72개 출력 행 중 중복 8개를 제외한 고유 구성은 64개다. 가정 고장률 및 신뢰구간을 명시한다.
- 실제 MPO 극성, 1310nm 삽입손실, 정격 처리량, 대형 GNS3 실구동, 실제 외경·견적·트레이·고장률은 추가 검증 대상이다.
- 혼합 심수 및 링크별 자유 회랑 최적화는 아직 미구현이다.

[선행연구 STEP 1](../references/STEP1.md) · [STEP 6](../references/STEP6.md) · [STEP 7](../references/STEP7.md) · [논문 검토](../research_report/PAPER_REVIEW_COMMENTS_20261130.md)

## 7. 원본 폴더 인덱스

| 위치 | 용도 |
|---|---|
| [analysis/](../analysis/) | 단계별 계산·최적화·그래프 코드 |
| [colab/](../colab/) | 실행 노트북 및 네트워크 편집기 |
| [gns3/](../gns3/) · [configs/](../configs/) | 기존 에뮬레이션 및 장비 설정 |
| [optical_cabling/](../optical_cabling/) | 심선·포트·트렁크·BOM 설계 |
| [failure_models/](../failure_models/) · [data/](../data/) | 장애 정의 및 입력 |
| [results/](../results/) · [figures/](../figures/) | 원시 결과 및 논문 그림 |
| [validation_report/](../validation_report/) · [tests/](../tests/) | 검증 보고서 및 테스트 |
| [research/](../research/) · [visualization/](../visualization/) | 웹 도구 |
| [research_report/](../research_report/) · [references/](../references/) | 논문 검토 및 문헌 |
| [lab.py](../lab.py) · [topology.py](../topology.py) · [requirements.txt](../requirements.txt) | 기본 실행 진입점 및 의존성 |

[상위 README](../README.md) · [진행 현황](../PROGRESS_KO.md) · [변경 이력](../CHANGELOG.md)

이번 정리는 문서 및 링크 인덱스 작업이며 새 분석 또는 시뮬레이션을 실행하지 않았다.
