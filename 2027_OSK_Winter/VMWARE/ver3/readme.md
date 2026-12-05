# Ver3 · MPO 트렁크 장애 복원력 검증 (TEST 1–6)

**보고서 버전:** v0.3.0-test6 · **실험일:** 2026-12-02~06 (KST) · **상태:** 6개 계획 시험 대표 전 쌍 검증 및 107개 장애 조합 전수 계산 완료 (반복·재현 보강 필요)

[상위 README](../readme.md) · [최신 GNS3 프로젝트 (TEST 6)](v0.3.0-test6.gns3project) · [TEST 3 보존본](v0.3.0-test3.gns3project) · [실험 환경](environment.json) · [장애 복구 이력](troubleshooting.md)

## 1. 연구 요약 (TEST 1–6)

**연구 질문:** 같은 심수의 MPO 트렁크가 단선되어 동일한 수의 업링크를 잃더라도, 트렁크 내부의 링크 할당 방식에 따라 Leaf 간 연결 유지율이 달라지는가?

- 환경: GNS3 2.2.61 / VMware / FRRouting 10.3, Spine 2대·Leaf 4대·VPCS 8대.
- 업링크 8개, 각 400 Gb/s 명목 속도 및 12F 할당 가정(총 3.2 Tb/s). 케이블 하나의 단선을 해당 링크들의 Suspend로 모사.
- 대표 Leaf 쌍 6개(PC1/3/5/7)의 Echo Reply 유무로 연결성을 판단하며, 실제 광케이블/400GbE 처리량을 측정한 실험은 아니다.

![정상 복구 후 GNS3 구성](images/test5_restored.webp)

### 실험 결과 요약

| 실험 | MPO 심수·배치 | 차단 링크 | 잔존 명목용량 | 연결 유지율 | 상태 |
|---|---|---:|---:|---:|---|
| TEST 1 | 12F 단일 | 1/8 | 87.5% (2.8 Tb/s) | 100% (6/6 실측) | 완료 |
| TEST 2 | 24F 집중형 | 2/8 | 75% (2.4 Tb/s) | 50% (3/6) | 완료 |
| TEST 3 | 24F 분산형 | 2/8 | 75% (2.4 Tb/s) | 100% (6/6) | 완료 |
| TEST 4 | 48F 집중형 | 4/8 | 50% (1.6 Tb/s) | 16.67% (1/6) | 완료 |
| TEST 5 | 48F 분산형 | 4/8 | 50% (1.6 Tb/s) | 100% (6/6) | 완료 |
| TEST 6 | 96F 전체 | 8/8 | 0% (0 Tb/s) | 0% (0/6) | 완료 |

### 동일 심수에서 집중형 vs 분산형

| 비교 지표 | 24F 집중형 → 분산형 | 48F 집중형 → 분산형 |
|---|---:|---:|
| 잔존 명목용량 | 75% → 75% | 50% → 50% |
| 연결 유지율 | 50% → 100% | 16.67% → 100% |
| 개선 폭 | +50%p (2배) | +83.33%p (6배) |
| 고립 Leaf 수 | 1 → 0 | 2 → 0 |

| 48F 집중형 (TEST 4) | 48F 분산형 (TEST 5) |
|---|---|
| ![집중형](images/test4_concentrated.webp) | ![분산형](images/test5_distributed.webp) |
| Leaf-1/2 양쪽 업링크 단절 | Spine-1 방향 네 업링크 단절 |
| Leaf-3↔Leaf-4만 유지 | 공통 Spin-2를 통해 모든 Leaf 쌍 유지 |

### 핵심 결과와 해석

- TEST 3: 장애 상태에서 VPCS 복구 후 전체 대표 쌍 재시험 30/30 성공.
- TEST 4: 최초 Ping 3/30, 생존 쌍 재시험 5/5, Leaf-1/2 BGP 및 ECMP 복원.
- TEST 5: 최초 Ping 26/30(86.67%), 두 쌍 선택 재시험 10/10. 전체 BGP 8→4→8, Leaf-1 ECMP 복원.
- TEST 6: 전체 업링크 Suspend 후 Leaf 간 0/30, 동일 Leaf 내부 20/20. Resume 후 전 Leaf BGP/ECMP 및 대표 6쌍 30/30 복구 (평균 RTT 1.5286 ms). [상세 보고서](test6_report.md).
- **결론:** 지정된 두 집중형/분산형 사례에서 동일한 명목 잔존용량에도 연결성이 크게 달라졌다. 100% 연결 유지율은 패킷 무손실이나 실제 전송용량 보장을 뜻하지 않는다. 모든 분산 배치가 우수하다고 일반화할 수 없으며, 신규 알고리즘 우위는 별도 입증해야 한다.

### 수식

업링크 수 $N=8$, 링크당 명목용량 $c=400$ Gb/s, 트렁크 할당 심수 $F$, 링크당 할당 심수 $f_0=12$일 때, 트렁크 심수가 전부 12F 할당 단위로 나뉘고 한 트렁크가 $k$개 링크를 수용한다는 모형에서:

$$k=F/f_0,\qquad C_0=Nc,\qquad C_{remain}=(N-k)c$$

$$R_C=100\frac{C_{remain}}{C_0}$$

Leaf 수 $L=4$, $S_i$를 Leaf $i$의 잔존 Spine 집합이라 하면 전체 비순서 쌍은 $P_0=\binom{L}{2}=6$개이며, 직접 공통 Spine 경로 기준 연결 유지율은:

$$R_p=\frac{100}{\binom{L}{2}}\sum_{i<j}\mathbf{1}[S_i\cap S_j\ne\varnothing]$$

TEST 4는 $S_1=S_2=\varnothing$, 나머지 둘만 공통 Spine 보유: $R_p=100/6$. TEST 5는 모든 Leaf에 Spin-2가 남아 $R_p=100$. 두 시험 모두 $R_C=50$%. 실제 MPO의 사용 심수, 예비 심수, 분기 구성에 따라 $k$는 실제 링크 매핑으로 산출한다.

## 1.1. 107개 장애 조합 전수 분석 (Colab)

[Colab에서 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver3/exhaustive/MPO_exhaustive_107.ipynb) · [코드 및 분석 보고서](exhaustive/README.md)

| 트렁크 심수 모델 | 조합 수 | 잔존 명목용량 | 연결 유지율 최소 / 평균 / 최대 | 전 쌍 도달 조합 |
|---|---:|---:|---:|---:|
| 12F | 8 | 87.5% | 100 / 100 / 100% | 8/8 |
| 24F | 28 | 75% | 50 / 85.71 / 100% | 12/28 |
| 48F | 70 | 50% | 16.67 / 41.43 / 100% | 2/70 |
| 96F | 1 | 0% | 0 / 0 / 0% | 0/1 |

![107개 전수 분석 결과](exhaustive/results/reachability_107.svg)

모든 조합 동일 가중치의 산술 평균이며 실제 현장 장애 확률이 아니다. 공통 Spine 모델 기준 6개 지정 사례의 GNS3 대표 쌍 연결성 일치. 107개 모두 GNS3에서 시험한 것은 아니다.

**연구원 Colab 실행 확인:** [실행 출력 포함 노트북](exhaustive/MPO_exhaustive_107_executed.ipynb) · [결과 ZIP](exhaustive/mpo_107_results.zip). 4개 CSV 원본과 일치 확인. [Ver4 물리 매핑](../ver4/readme.md) 초기 모델 연동 완료.

## 2. Ver3 보강 및 후속 연구 로드맵

| 단계 | 해야 할 작업 | 검증·산출물 | 상태 |
|---|---|---|---|
| Ver3 마감 | TEST 6: 양 Spine의 uplink 8개 Suspend; Leaf–PC 링크 유지 | 8개 BGP 세션 단절, 원격 경로 제거, 6쌍 모두 불통 및 같은 Leaf 내부 통신 확인; Resume 후 BGP/ECMP/Ping 복구 | 완료 (TEST 6 portable project 보존) |
| Ver3 보강 | 동일 조건 반복 시험 및 전수 이론 검증 | TEST 1 대표 6쌍 검증, 107개 조합 전수 계산 및 6개 GNS3 시나리오 일치 확인; 초기 timeout·수렴시간 계측 및 반복 시험은 보강 예정 | 전수 분석 완료 |
| Ver4 · v0.4.0 | 물리 MPO 트렁크 배치·수량 모델 연동 | 12/24/48/96F(고심수 복합 트렁크 포함), 포트/레인/심수, 분기·패널·포설경로·케이블 수량/길이/BOM, 실제 SRLG→GNS3 링크 매핑 | 초기 모델 완료; 고심수 물리 부품 TBD |
| Ver5 · v0.5.0 | 광학·기계·공간 제약 반영 | 1310 nm 등 광종별 손실 예산, 커넥터·융착·섬유 손실, 외경/트레이 점유율·굽힘반경 제약, 데이터시트·실물 시험 근거와 가정 분리 | 예정 |
| Ver6 · v0.6.0 | 배치 최적화 비교 | 기존 집중형·분산형·랜덤과 SOCA-swap / DEAP-GA / pymoo NSGA-II 등 비교; 동일 제약·예산, 복원력/케이블 길이/비용/트레이/손실/실행시간; 작은 문제의 정확해와 반복 시드 비교 | 예정 |
| Ver7 · v0.7.0 | 대형 데이터센터 확장 및 논문화 | 토폴로지 크기별 성능, 다중 SRLG·상관 장애·민감도, Pareto 결과·재현 데이터; 기존 연구 대비 차별성 및 실물 검증 | 예정 |

**다음 착수 우선순위:** Ver3 반복·수렴 시간 계측 및 재가져오기 확인과 병행하여 기존 물리 모델과 Windows GNS3의 매핑 연동(Ver4). 기존 [MPO_Research](../../MPO_Research/README_KO.md)의 물리 포트/심수·트레이·SRLG·BOM 데이터와 [STEP 1–7 분석 및 구현 이력](../../MPO_Research/PROGRESS_KO.md)을 재사용·검증한다. 위 Ver4–7은 VMware 실험 계열의 연동·확장 계획으로, 별도 Python/Colab 연구가 이미 수행한 작업을 처음부터 다시 만드는 계획이 아니다. 기존 최적화 우위는 확인되지 않았으므로 공정하게 재검증한다.

**연구 논문화:** 소형 지정 장애 시나리오의 이론-실측 일치 → 실제 물리 제약을 가진 SRLG 할당 문제의 정식화 → 동일 조건에서 기존 배치 대비 성능·비용 절충 검증이 핵심이다. 단순 GNS3 단선 실험만으로 신규성이나 학술지 수용 수준을 주장하지 않는다.

### 버전별 논문 투고 목표 (연구자 판단용 가이드)

| 연구 단계 | 논문에 사용할 수 있는 핵심 결과 | 권장 목표 | 추가 충족 조건 |
|---|---|---|---|
| Ver1–2 | 토폴로지·BGP/ECMP 정상 동작 | 연구 준비 | 독립적인 논문 기여가 아직 부족 |
| Ver3 | MPO 심수·그룹화별 장애 후 연결성의 이론-실험 비교 | 국내 학술대회 포스터 (한국광학회, 한국통신학회) | 반복시험, 기존 연구 비교, 한계 명시 |
| Ver4 | 물리 광섬유 매핑·트렁크 배치·BOM 산출 | 국내 학술대회·국내 학술지 검토 | 실제 제품/분기·극성·경로 사양과 매핑 검증 |
| Ver5 | 광손실, 트레이, 굽힘 및 비용 제약 모델 | 국내 학술지, Applied Optics (AO) 기반 | 광공학적 신규성과 제약 모델 검증 |
| Ver6 | SRLG 내성 배치 최적화 및 정확해/기존 알고리즘 비교 | AO / JOCN 검토, PTL은 광기술 기여가 있을 경우 | 동일 예산·제약, 반복 시드, 민감도, 알고리즘 기여 입증 |
| Ver7 | 대규모 평가 및 물리-논리 통합 설계 시스템 | JOCN 우선 검토, AO / PTL은 기여 성격에 따라 | 재현 가능성, 선행 연구 대비 차별성, 검증 범위 및 물리 타당성 |

이는 공식 채택 기준 또는 게재 보장이 아니다. [Applied Optics의 범위](https://opg.optica.org/content/journal/about/item/ao/about.cfm), [IEEE PTL의 범위](https://ieeephotonics.org/publications/photonics-technology-letters/), [IEEE/Optica JOCN의 범위](https://ieeephotonics.org/publications/journal-of-optical-communications-and-networking/)를 고려하면, 데이터센터 광네트워크 생존성 및 설계 최적화가 주 기여인 본 연구에는 JOCN이 특히 직접적으로 맞는다. PTL/AO는 광케이블 구조·광학 성능 등 명확한 광기술 기여가 필요하다.

### Ver7 최종 산출물 개념도

![Ver7 최종 통합 연구 시스템 설계 개념도](images/ver7_target_concept.svg)

*위 그림은 개발 목표이며 실행 화면이나 실측 결과가 아니다. 최대 확장 예시의 8 Spine × 64 Leaf는 512개 업링크(완전 이중 계층 연결 가정), 204.8 Tb/s 정격 합계(400 Gb/s × 512), 2,016개 비순서 Leaf 쌍이다. GNS3 소형 실험 검증과 대규모 Python 계산을 구분한다.*

| 논문 Figure / Table | 완성 시 필요한 데이터 |
|---|---|
| Fig. 1: 논리 토폴로지 및 실제 광케이블 배치 | 집중형/분산형/최적화형의 포트·심수·트레이·SRLG 매핑 |
| Fig. 2: 장애 후 잔존 명목용량 및 연결성 | 12/24/48/96F, 링크 조합 전수 결과 및 GNS3 대표 교차검증 |
| Fig. 3: 알고리즘 기준 성능 및 Pareto 곡선 | 동일 조건에서 비용/연결 유지율/광손실/트레이 점유율, 여러 시드 |
| Fig. 4: 규모 및 장애 조건별 민감도 | Spine/Leaf 규모, 단일·다중 SRLG, 장애확률 가정 변화 |
| Table 1: 광부품·케이블·경로 BOM | 포트/레인 수, 케이블 수량·길이, 제품 사양, 손실/비용 근거 |
| Table 2: 실험·수치 검증 및 재현성 | GNS3 로그, 원시 CSV, 실행 코드, 인자/시드·버전, 실물 계측 범위 |

### 다음 작업 상세 체크리스트 (미수행 계획)

- [x] **TEST 6 실험:** 정상 BGP/ECMP → 전체 8개 uplink Suspend → 장애 BGP/경로 및 대표 6쌍·동일 Leaf Ping → Resume → 전 Leaf BGP/ECMP 및 대표 6쌍 Ping 복구.
- [x] **프로젝트 보존:** TEST 6 portable project 내보내기 및 원본 업로드, ZIP CRC 및 설정 확인.
- [ ] **재현 시험:** TEST 6 프로젝트 재가져오기 및 기동·BGP/ECMP/Ping 검증.
- [x] **Ver3 보강:** TEST 1 대표 6쌍 검증 및 107개 단일 트렁크 후보 링크 조합 전수 계산; 6개 지정 장애 시나리오 GNS3 교차검증 일치.
- [ ] **추가 실험 품질:** 장애 시작/복구 시간 기록 및 동일 시험 반복(초기 최소 3회 권장), 패킷 전달률/수렴시간 분리.
- [ ] **Ver4 연동:** 기존 MPO_Research 포트·심수·패널·트레이 CSV를 VMware의 8개 uplink에 대응시키고 실제 링크 매핑에 따라 SRLG를 생성. 12/24/48/96F별 수량·총 길이·명목용량·예비 심수·분기 및 극성 검증.
- [ ] **Ver5 제약:** 광종/트랜시버별 링크 손실 예산(섬유, 커넥터, 융착, 마진), 케이블 외경 및 트레이 단면점유율, 포설 길이 및 굽힘반경, 비용을 모델에 반영. 사양·가정·실측 구분.
- [ ] **Ver6 비교:** 집중형/분산형/Random, SOCA-swap, DEAP-GA, pymoo NSGA-II를 동일한 입력/물리 제약/비용 및 평가 예산으로 비교. 작은 문제 정확해와 검증, 다중 시드·실행시간·분산성, 최악/평균 연결성 및 비용의 Pareto 분석. 기존 알고리즘 대비 우위가 없으면 그 결과도 기록.
- [ ] **Ver7 통합:** 2×4, 4×16, 8×32, 8×64 Spine–Leaf 모델 비교. 단일/다중 SRLG, 경로 공유 및 장애 확률 민감도 분석. 대표 소형 규모 GNS3 교차검증과 대규모 계산을 분리 보고. 최종 포트 매핑 및 BOM, 검증 보고서, 논문용 Figure 및 재현 코드 정리.
- [ ] **Ver7 이후 후속 검증(별도 제안):** 실제 MPO 트렁크/팬아웃 시제품의 핀·극성·삽입손실 측정, 가능하면 광모듈 실물 BER/처리량 및 장애 복구 계측, 실제 포설 경로와 데이터센터 조건 검토. 선행 논문·특허 차별점 검토 및 최종 논문화/특허화 판단.

제목(안): **400GbE Leaf-Spine 데이터센터에서 광학적·물리적 제약을 고려한 장애 내성 MPO 광케이블 배치 최적화**  
*Failure-Resilient MPO Fiber Cabling Optimization Under Optical and Physical Constraints in 400GbE Leaf-Spine Data Center Networks*

## 3. 실험 자료 및 상세 기록

[장애 시나리오](failure_scenarios.csv) · [Ping 원시 데이터](ping_results.csv) · [BGP 검증](bgp_validation.csv) · [연결 행렬](connectivity_matrix.csv) · [TEST 1 보강](test1_retest_report.md) · [TEST 4 상세](test4_report.md) · [TEST 5 상세](test5_report.md) · [TEST 6 상세](test6_report.md) · [복구 이력](troubleshooting.md)

<details>
<summary>TEST 1–6 상세 실험 기록 및 재현 절차 펼치기</summary>

## 1. 목적 및 환경

Ver2의 2-Spine / 4-Leaf / 8-VPCS IPv4 eBGP/ECMP 토폴로지를 유지하고, MPO 트렁크 하나의 공통 장애(SRLG)를 여러 논리 링크의 Suspend로 모사한다. **24F 및 48F 심수별 동일 차단 링크 수에서 물리적 링크 그룹화에 따라 연결성이 달라지는지** 검증한다. GNS3 2.2.61, FRR 10.3, Windows/VMware 환경. 두 번째 Spine의 원본 이름은 `Spin-2`이다.

![정상 복구 후 GNS3 구성](images/restored_topology.webp)

그림 1. 정상 복구 후 실제 GNS3 화면. 링크 16개 모두 Suspend 해제 상태인 내보내기 파일 확인. 노드 실행 상태는 프로젝트 재가져오기 후 별도 검증해야 한다.

## 2. 시험 설계 및 결과

한 논리 uplink에 12심 할당 및 400 Gb/s 명목 용량을 가정한다(예: DR4 사용 8심, 나머지 4심 미사용). 실제 광섬유 수량·물리 분기·광전송 속도를 측정한 것이 아니다. Leaf 간 연결성은 서로 다른 Leaf의 대표 VPCS 1대씩(PC1/3/5/7)을 선정, 총 6개 비순서 쌍에서 Ping 응답이 1회 이상 존재하는 쌍의 비율이다. 양방향 Echo 왕복은 확인되나 모든 역방향 독립 시험이나 전체 28개 PC 쌍을 검사한 것은 아니다.

| 구분 | 차단 uplink | 잔존 | 명목 잔존 용량 | Leaf 쌍 연결성 | 증거 |
|---|---|---:|---:|---:|---|
| TEST 1 (12F) | Spine-1–Leaf-1 | 7/8 | 87.5% | 100% (6/6 실측) | 보강 시험 6쌍 30/30, 우회 경로 1개 |
| TEST 2 (24F Leaf 집중형) | Spine-1–Leaf-1, Spin-2–Leaf-1 | 6/8 | 75% | 50% (3/6 실측) | Leaf-1 고립, 내부 PC1→PC2 5/5 |
| TEST 3 (24F Leaf 분산형) | Spine-1–Leaf-1, Spine-1–Leaf-2 | 6/8 | 75% | 100% (6/6 실측) | 최종 재시험 30/30 |
| TEST 4 (48F Leaf 집중형) | 양 Spine–Leaf-1/2 | 4/8 | 50% | 16.67% (1/6 실측) | 잔존 쌍 재시험 5/5 |
| TEST 5 (48F 분산형) | Spine-1–전체 Leaf | 4/8 | 50% | 100% (6/6 실측) | 최초 26/30, 선택 재시험 10/10 |
| TEST 6 (96F 전체) | 전체 uplink | 0/8 | 0% | 0% (0/6) | 완료 |

### TEST 1 — 12F 단일 링크 장애
PC1→PC7 단선 전 5/5, 평균 RTT 1.5146 ms. 연속 Ping 출력 중 seq 1–71 응답을 관측했으나 정확한 차단 시각은 미기록. 수렴 후 PC1→PC7 5/5, 평균 RTT 1.8614 ms, Leaf-1 next hop 10.0.2.1 하나. Resume 후 BGP 두 세션 복구. 최초 시험 당시 전 Leaf 쌍 및 장애 수렴 시간 실측은 미수행. 2026-12-06 보강 시험에서 전 대표 6쌍 30/30, 평균 RTT 1.7408 ms 및 Leaf-1 BGP/ECMP 복구를 확인했다. [TEST 1 보강 상세](test1_retest_report.md).

### TEST 2 — 24F 집중형

![TEST 2 집중형 — 사용자 첨부 원본](images/test2_concentrated.webp)

그림 2. **사용자가 첨부한 원본 그림**: Spine-1과 Spin-2에서 Leaf-1로 연결된 두 uplink가 노란색 Suspend. Leaf-1의 BGP 두 이웃 Active/0 prefixes 및 `10.1.4.0/30` 경로 제거(Network not in table)를 확인. Hold Timer 180 s, Keepalive 60 s, Spine-1 Hold Timer Expired 관측.

PC1→PC2 5/5 성공, 다른 세 Leaf 대표 PC로 0/5. 나머지 세 Leaf 쌍 5/5, 3/5, 5/5. PC3→PC7 재시험 5/5. 초기 Leaf 간 패킷 전달률 13/30=43.3%, 도달 가능성 3/6=50%. 초기 손실 원인은 미확인.

### TEST 3 — 24F 분산형 (동일 Spine에서 서로 다른 Leaf로 분산)

![TEST 3 분산형 — 실제 단선 화면](images/test3_distributed.webp)

그림 3. Spine-1–Leaf-1 및 Spine-1–Leaf-2만 Suspend. 모든 Leaf에 Spin-2 방향 연결이 남는다. Leaf-1/2 각각 Spine-1 BGP 연결 해제(Hold Timer Expired), Spin-2 Established, 목적지 `10.1.4.0/30` next hop 각각 10.0.2.1/10.0.2.5 확인.

최초 6개 Leaf 쌍의 도달 가능성은 6/6, 전달률 24/30=80%. 이후 VPCS 추가 통신 장애 발생 및 복구(별도 기록). **두 시험 링크가 Suspend인 상태에서 최종 재시험** 실시:

| 출발→목적지 | 응답 | 손실률 | 성공 패킷 평균 RTT (ms) |
|---|---:|---:|---:|
| PC1→PC3 | 5/5 | 0% | 1.4796 |
| PC1→PC5 | 5/5 | 0% | 1.4232 |
| PC1→PC7 | 5/5 | 0% | 1.2054 |
| PC3→PC5 | 5/5 | 0% | 1.3824 |
| PC3→PC7 | 5/5 | 0% | 1.1854 |
| PC5→PC7 | 5/5 | 0% | 1.2770 |
| **전체** | **30/30** | **0%** | **1.3255** |

전체 평균 RTT는 30개 원시 응답으로 재계산했다(기존 대화의 1.259 ms 표기는 산술 오류). 최초 시험과 복구 후 재시험은 서로 다른 단계로 구분한다.

### TEST 4 — 48F 집중형

![TEST 4 집중형 — 사용자 첨부 GNS3 원본](images/test4_concentrated.webp)

그림 4. Leaf-1 및 Leaf-2에 연결된 양 Spine의 4개 uplink Suspend. 잔존 4/8 링크, 명목 1.6/3.2 Tbps = 50%. 두 Leaf의 BGP 세션 모두 Active, BGP RIB entries 15→3, 원격 BGP route 6→0. 나머지 Leaf-3/4만 서로 도달 가능하다.

| 출발→목적지 | 최초 응답 | 재시험 |
|---|---:|---:|
| PC1→PC3 | 0/5 | — |
| PC1→PC5 | 0/5 | — |
| PC1→PC7 | 0/5 | — |
| PC3→PC5 | 0/5 | — |
| PC3→PC7 | 0/5 | — |
| PC5→PC7 | 3/5 | 5/5 |

최초 패킷 전달률 3/30=10%, 연결 유지율 1/6=16.67% (이론 일치). 잔존 쌍 재시험 평균 RTT 1.4424 ms, 초기 timeout 원인은 미확인. Resume 후 Leaf-1/2 BGP 2/2 Established 및 각 6 prefixes, 6개 원격 prefix에서 ECMP 2개를 복구했다. 정확한 장애·복구 시간은 미측정. [상세 결과 및 수식](test4_report.md).

### TEST 5 — 48F 분산형 (Spine-1 방향에 집중, Leaf 간 분산)

![TEST 5 장애 주입 실제 화면](images/test5_distributed.webp)

그림 5. Spine-1에서 4개 Leaf로 향하는 uplink만 Suspend. 모든 Leaf에 공통 Spin-2 경로가 남는다. 모든 Leaf에서 Spine-1 BGP Active/0, Spin-2 Established/6, RIB entries 15 및 6개 원격 prefix의 단일 eth1 next hop을 관측했다.

| 대표 PC 쌍 | 최초 응답 | 선택 재시험 | 도달 가능 |
|---|---:|---:|---|
| PC1→PC3 | 5/5 | — | 예 |
| PC1→PC5 | 3/5 | 5/5 | 예 |
| PC1→PC7 | 3/5 | 5/5 | 예 |
| PC3→PC5 | 5/5 | — | 예 |
| PC3→PC7 | 5/5 | — | 예 |
| PC5→PC7 | 5/5 | — | 예 |

최초 26/30 응답(86.67%), 성공 RTT 평균 1.398846 ms. 두 쌍에서 초기 2회 timeout 후 3회 응답, 해당 두 쌍 재시험 10/10. 전체 6쌍 도달 가능(100%)이며 재시험은 전 쌍을 새로 평가한 것이 아니다.

![TEST 5 Resume 이후 실제 화면](images/test5_restored.webp)

그림 6. 모든 링크 Resume 직후에도 Spine-1 BGP Active인 중간 로그가 존재한다. 이후 전체 Leaf BGP 8/8 Established(각 6 prefixes) 및 Leaf-1의 6개 원격 prefix ECMP 복원 확인. 다른 Leaf의 복구 후 경로별 ECMP/전체 Ping은 별도 미확인. 정확한 장애 감지·복구 시간은 미측정. [TEST 5 상세 보고서](test5_report.md).

### TEST 6 — 96F 전체 단선

![전체 uplink Suspend 실제 화면](images/test6_all_uplinks.webp)

전체 8개 uplink 차단: BGP 8→0, Leaf당 원격 prefix 6→0, 6쌍 Ping 0/30. 동일 Leaf 내부 20/20. Resume 후 BGP 8/8 Established, 모든 Leaf의 ECMP 2개 및 6쌍 Ping 30/30 복구 (평균 RTT 1.5286 ms). [TEST 6 상세 보고서](test6_report.md).

## 3. 핵심 비교

![집중형과 분산형 연결성 비교 (측정값)](images/reachability_comparison.svg)

| 대표 Leaf 쌍 | 집중형 TEST 2 | 분산형 TEST 3 최종 |
|---|---:|---:|
| L1–L2 | 0/5 | 5/5 |
| L1–L3 | 0/5 | 5/5 |
| L1–L4 | 0/5 | 5/5 |
| L2–L3 | 5/5 | 5/5 |
| L2–L4 | 3/5 (재시험 5/5) | 5/5 |
| L3–L4 | 5/5 | 5/5 |

같은 24F 트렁크 장애 가정 및 잔존 uplink 75% 조건에서, 이번 그룹화 시나리오에 한해 Leaf 간 도달 가능성이 50%→100% (+50%p), 고립 Leaf 수 1→0으로 달라졌다. 이것은 그룹화에 따른 효과의 기초 검증이며 모든 트렁크 조합이나 최적화 알고리즘의 우위 또는 신규성을 입증하지는 않는다.

48F 비교: TEST 4와 TEST 5의 잔존 명목용량은 동일(50%)이나 연결 유지율은 16.67%→100%(6배, +83.33%p), 고립 Leaf 수 2→0이었다. 지정된 두 그룹화 시나리오의 비교이며 모든 SRLG 조합의 우위를 뜻하지 않는다.

## 4. 재현 및 저장 상태

1. GNS3 `File → Import portable project`에서 원본 프로젝트 선택. 환경/FRR 이미지 준비 후 실행.
2. 모든 링크 정상 및 게이트웨이 통신, BGP 수신 경로/ECMP 검증.
3. 위 장애 시나리오에 명시된 링크를 Suspend. 수동 차단 시각 차이를 기록. Hold Timer(관측 180초) 만료 후 라우팅 및 Ping 확인.
4. Resume 후 영향을 받은 모든 Leaf의 BGP 2/2 Established, 각 6 prefixes, 대표 경로 ECMP 2개 확인. `write memory`, VPCS `save`.
5. 모든 노드 Stop 후 portable project 내보내기.

TEST 3 원본 ZIP CRC 검사 성공, 14 노드·16 링크·Suspend 0개 및 현재 노드 ID에 해당하는 FRR 설정 6개/VPCS 설정 8개 확인. 과거 노드 디렉터리도 포함되어 있으며 삭제/수정하지 않았다. 프로젝트 재가져오기 및 재실행은 이번 정리 작업에서 수행하지 않았다.

TEST 6 복구 상태의 [최신 portable project](v0.3.0-test6.gns3project)를 추가 보존하였다. [정적 검증 기록](test6_project_validation.md) 참조. 기존 TEST 3 보존본은 변경하지 않았다.

## 5. 데이터 및 후속 과제

- [장애 시나리오](failure_scenarios.csv) · [Ping 원시 RTT 및 요약](ping_results.csv) · [BGP 상태](bgp_validation.csv) · [Leaf 쌍 연결성](connectivity_matrix.csv) · [장애 복구 이력](troubleshooting.md)
- TEST 4: 48F 집중형 및 복구 검증 완료. [상세 보고서](test4_report.md). TEST 5: 48F 분산형 및 BGP 복구 완료([상세 보고서](test5_report.md)). TEST 6: 96F 전체 단선 및 복구 검증 완료 ([상세 보고서](test6_report.md)).
- TEST 4/5 전용 portable project는 제공되지 않았으며 TEST 3 및 TEST 6의 원본 프로젝트를 별도로 유지한다.
- GNS3는 논리 네트워크 시험이므로 실제 400GbE 광전송 처리량, 광학 손실 및 케이블 물리 경로를 측정하지 않는다. 정확한 장애 감지·복구 시간도 미측정. 추가 VPCS 장애 및 Thread Starvation 원인은 미확인. 반복 시험 및 전체 트렁크 장애 조합 검증이 필요하다.

</details>
