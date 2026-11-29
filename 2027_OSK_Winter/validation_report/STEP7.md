# STEP 7 검증 보고서

2026-11-29 · v0.7.0

비용·물리 설계·다중 장애 분석과 독립 연구용 웹 앱을 통합했습니다. SOCA의 경로 교환을 개선한 SOCA-swap을 실제 오픈소스 DEAP GA·pymoo NSGA-II와 비교했습니다.

## 분석과 결과

| 항목 | 수행 범위 |
|---|---|
| 통합 비교 | S01/S04/S07 × A–D, 총 12개 |
| Monte Carlo | 주 분석 36조건 + 장애율·수리시간 민감도 36조건, 각 10,000회, 출력 행 기준 720,000 스냅샷(8행 구성·시드 중복; 고유 구성 64개) |
| 다중 케이블 장애 | 두 케이블 조합 전수 또는 중복 없는 10,000쌍 표본 |
| 오픈소스 비교 | 2규모 × 대칭/비대칭 × 5시드 × 4방법, 80실행 |
| 정확 기준 | 제한된 이진 경로 공간에서 S01 4개, S07 256개 전수 평가 |
| 비용 | 광섬유·제조·커넥터·광모듈·패널·트레이·포설·유지보수·복구·서비스 손실 |
| 물리 모델 | 심수·외경·단면적·집적도·길이·질량·굽힘·트레이·예비심 |
| 웹 앱 | 13개 탭, 입력 변경·케이블 선택·장애·경로 교환·CSV/JSON·그래프 |
| 그림 | PNG·PDF 각각 9개 |

[통합 CSV](../results/step7/integrated_comparison.csv) · [연구 데이터베이스](../results/step7/database.json) · [원시 표본](../results/step7/raw/) · [재현 절차](../analysis/step7/README.md)

S07 스트레스 조건의 전체 쌍 연결 확률 추정은 A/B 97.55%, C 97.20%, D 99.89%입니다. D의 95% Wilson 구간은 99.803–99.939%입니다. 공통 인입 사건을 추가하면 D는 99.27%로 내려갑니다. 모든 수치는 가정 정상상태에 한정합니다. 기본 조건의 10,000회에서 손실이 0인 경우에도 연결 확률의 95% 하한은 약 99.9616%입니다. 이때 서비스 손실 비용의 점추정은 0일 수 있고 비용 상한은 0보다 큽니다.

자원별 기본 사건을 먼저 추출하고 공유 링크의 합집합으로 전파했습니다. 같은 링크가 케이블·트레이·패널에 중복 속해도 한 번만 차감합니다. 추가 공통 인입 사건은 모든 링크를 동시에 중단합니다. 고정 시드와 원시 자원 사건 행렬을 보존했습니다.

## 신규 알고리즘과 기존 방식의 비교

SOCA-swap은 경로가 다른 두 Spine의 회랑을 전체 구획에서 교환하고, 제약을 유지하며 목적값이 개선될 때 수용합니다. STEP 6의 구획 반전에서 탐색 이웃을 확장했습니다.

| S07 조건·방법 | 평균 목적값 | 길이 m | 5시드 시간 중앙값 |
|---|---:|---:|---:|
| 대칭 · 기본 SRLG | 0.109691 | 13,096 | 0.062 s |
| 대칭 · SOCA-swap | 0.109691 | 13,096 | 1.103 s |
| 대칭 · DEAP GA | 0.109691 | 13,096 | 5.408 s |
| 대칭 · pymoo NSGA-II | 0.109691 | 13,096 | 7.593 s |
| 비대칭 · 기본 SRLG | 0.122141 | 16,936 | 0.069 s |
| 비대칭 · SOCA-swap | 0.109691 | 13,096 | 2.170 s |
| 비대칭 · DEAP GA | 0.109691 | 13,096 | 4.864 s |
| 비대칭 · pymoo NSGA-II | 0.109691 | 13,096 | 6.412 s |

비대칭 예제에서 SOCA-swap은 기본 방식 대비 목적값 약 10.19%, 길이 약 22.67%를 줄였습니다. DEAP·pymoo와 해의 품질은 같았고 관측 중앙 시간은 각각 약 2.24배·2.95배 짧았습니다. 기본 SRLG 단일 평가보다 SOCA 탐색 시간이 더 필요합니다.

모든 방법은 동일한 링크·24심·Spine별 이진 경로 변수와 초기 홀짝 해를 사용했습니다. 비대칭은 첫 절반과 후반 Spine에 가까운 회랑이 다르고 먼 회랑에 30m가 더해지는 합성 도면입니다. DEAP/pymoo는 개체 20개·10세대이며 SOCA는 개선이 멈추면 종료합니다. 종료 조건과 실제 평가 수가 달라 고정 예산 우열이나 보편적 속도 우위는 미검증입니다. 5시드 결과의 목적값은 모두 같았습니다.

같은 제한 공간의 정확 기준은 S07 총 256개 중 feasible 70개, 최적 목적값 0.109691입니다. 이 결과는 트렁크 분할·심수·회랑 수까지 자유로운 전역 최적성에 확장할 수 없습니다. [원시 비교](../results/step7/opensource_benchmark.csv) · [요약](../results/step7/opensource_summary.csv) · [정확 기준](../results/step7/exact_corridors.json)

## 그림과 웹 앱

[통합 연구 도구](../research/index.html)는 Dashboard, Network Topology, Optical Cable Design, MPO Fiber Mapping, Physical Cable Routing, Failure Simulation, Network Performance, Reliability Analysis, Optimization Algorithm, Cost Analysis, Research Results, Validation Report, References의 13개 탭을 제공합니다.

브라우저 정격 모델과 저장 Python 시뮬레이션을 화면에서 표시합니다. Python 최적화와 GNS3 기동은 별도 실행 환경을 사용합니다. CSV/JSON 내보내기와 기존 LS Data Center BOM 링크를 제공합니다. 외부 BOM 자동 import는 미구현입니다.

[그림 01 비용–연결성](../figures/step7/01-cost-reliability.png) · [02 Monte Carlo](../figures/step7/02-monte-carlo.png) · [03 수렴](../figures/step7/03-convergence.png) · [04 수리시간](../figures/step7/04-repair-sensitivity.png) · [05 오픈소스 목적값](../figures/step7/05-opensource-objective.png) · [06 시간](../figures/step7/06-opensource-time.png) · [07 개선율](../figures/step7/07-objective-improvement.png) · [08 두 단선 CDF](../figures/step7/08-two-trunk-cdf.png) · [09 배치](../figures/step7/09-routing-comparison.png)

## 신뢰성·재현성 확인

24개 Python 회귀 테스트에 공유 백본 사건, 희귀 사건의 구간 추정, 독립 경로 판정과 벡터 계산 비교를 포함했습니다. 원시 배열·시드·조건 JSON·패키지 버전·코드와 실패·수정 기록은 verification.json에 남깁니다.

실제 장비를 사용한 물리 전송·팬아웃 극성·삽입손실, 현장 경로·견적·고장률은 미검증입니다. 24심 물리 수치는 가정이며 제조사 144심 예시 데이터와 구별합니다. 희귀 사건의 손실 비용은 신뢰구간을 고려해야 합니다. 신규 알고리즘의 학술적 독창성도 미확정입니다. [출처와 라이선스](../references/STEP7.md) · [논문 작성용 결과](../research_report/RESULTS_KO.md)

[2026-11-30 새 실행](EXECUTION_20261130.md)과 [논문 적합성 코멘트](../research_report/PAPER_REVIEW_COMMENTS_20261130.md)에서 새 계측과 기존 결과의 적용 범위를 구분합니다.
