# STEP 6 · 논문 주제와 독창성 검토

2026-11-29

## 권장 주제

**공유위험 그룹을 고려한 400GbE Leaf–Spine 데이터센터의 MPO 트렁크 집적도 및 이중 경로 배치 평가**

영문 가제는 **Evaluation of MPO Trunk Density and Dual-Route Cabling under Shared-Risk Failures in 400GbE Leaf–Spine Data Centers**입니다.

연구 질문은 트렁크 심수·수량을 줄이는 집적이 케이블 단선과 트레이·패널 장애의 영향을 어떻게 바꾸는지, 그리고 물리 경로를 분리하는 추가 비용과 길이가 어느 수준의 연결성 개선을 만드는지입니다. STEP 4의 반복 실구동과 STEP 5/6의 규모 확장, 소형 정확해가 근거 자료가 됩니다. 400GbE는 정격 설계 입력이며 실제 400Gb/s 처리량을 계측했다는 주장은 할 수 없습니다.

후속 주제로 800G/1.6T의 같은 목표 용량에서 업링크 감소와 경로 다양성 손실을 비교할 수 있습니다. 대규모 트래픽과 실장 사양 확인을 추가하면 별도 논문으로 발전시킬 수 있습니다.

## 선행연구와 차별점

| 근거 | 기존 범위 | 이번 연구의 초점 |
|---|---|---|
| RFC 3386, Network Hierarchy and Multilayer Survivability, 2002 | 공통 도관·케이블·전원 등의 SRLG와 다계층 복원 개념 | MPO 트렁크의 구체적인 광심·커넥터 요구를 Leaf–Spine 링크와 연결 |
| Truong Dieu Linh, Cao Van Khang, Physical Topology Design for Survivable Optical Networks with Shared Risk Group Consideration, 2014 | 공통 도관에 묶인 케이블의 생존성, 비용 최적화와 소형 정확해 대비 휴리스틱 | 고정된 Leaf–Spine에서 트렁크 집적과 두 회랑·패널 선택을 수량·길이·광손실 제약과 함께 평가 |
| Reliability and importance measure analysis of networks with shared risk link groups, 2021 | SRLG가 있는 네트워크의 신뢰성과 중요도 분석 | 실제 GNS3 소형 연결성 계측과 규모별 케이블 BOM의 교차 검증 |

[공식 RFC](https://www.rfc-editor.org/info/rfc3386/) · [2014 원문 PDF](https://users.soict.hust.edu.vn/linhtd/papers/KHCN2014.pdf) · [2021 출판사 페이지](https://www.sciencedirect.com/science/article/pii/S0951832021001290)

2021 논문은 검색 결과의 공개 초록을 확인했으며 출판사 전체 본문 접근은 403으로 제한됐습니다. 위 비교는 전체 문헌을 포괄하는 신규성 증명이 아닙니다. SRLG-aware 설계 자체는 기존 개념이며 SOCA는 현재 기본 SRLG 분산과 같은 해를 얻었습니다. 신규 알고리즘 우위 대신 MPO 제약을 포함한 적용·비교 연구로 정의합니다.

## 투고 전 보강

- STEP 7에서 다중 장애 Monte Carlo, 수요·장애율·가중치 민감도와 통계 반복을 통합합니다.
- 실제 BOM 단가, 경로 실측 길이와 독립성, 팬아웃 극성·광손실 데이터를 확보하면 광케이블 설계의 실증 기여가 강화됩니다.
- GA·NSGA-II의 다중 시드 반복과 시간 분포, 보다 큰 소형 정확해, 추가 경로 후보 및 다중 상품 흐름 최적화가 알고리즘 비교를 강화합니다.
- 국내 학술대회용 원고는 현재 데이터로 구성할 수 있습니다. 독창적 알고리즘 논문으로 제출하려면 기존 SRLG 휴리스틱 대비 개선과 문헌 검토를 더 확보해야 합니다.
