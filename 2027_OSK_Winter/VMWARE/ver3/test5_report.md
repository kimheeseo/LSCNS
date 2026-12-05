# TEST 5 결과 보고서 — 48F Leaf 분산형 MPO 트렁크 장애

**실험일:** 2026-12-05 (KST) | **단계:** Ver3 (v0.3.0-test5) | **판정:** 대표 Leaf 쌍 연결성 검증 및 전체 Leaf BGP 복구 완료

[통합 보고서](readme.md) · [TEST 4](test4_report.md) · [Ping 원시값](ping_results.csv) · [BGP 기록](bgp_validation.csv) · [연결성 행렬](connectivity_matrix.csv)

## 1. 방법

2 Spine × 4 Leaf, 8 VPCS, 8 uplink, FRRouting 10.3, GNS3/VMware. 각 uplink에 12F 할당, 400 Gb/s 명목용량을 가정하고 48F 트렁크 장애를 4개 논리 링크 Suspend로 모사했다. TEST 4는 두 Leaf에 양 Spine 연결을 집중, TEST 5는 Spine-1 방향 네 Leaf 연결을 분산 할당한다. 두 번째 Spine의 프로젝트 명칭은 Spin-2이다.

![TEST 5 장애 주입 실제 GNS3 화면](images/test5_distributed.webp)

그림 1. 사용자 첨부 원본. Spine-1–Leaf-1/2/3/4 링크만 Suspend, Spin-2 방향 4개 및 VPCS 링크 유지.

## 2. 수학적 예측

트렁크 심수 F=48, 링크당 할당 심수 f₀=12, 차단 링크 수 k=F/f₀=4. 동일한 명목 속도 가정:

$$C_0=8\times400=3200\ \mathrm{Gb/s}$$

$$C_{remain}=(8-k)\times400=1600\ \mathrm{Gb/s}$$

$$R_C=100\frac{C_{remain}}{C_0}=50\%$$

전체 비순서 Leaf 쌍 P₀=4×3/2=6. Sᵢ를 Leaf i의 잔존 Spine 집합이라 할 때, 공통 Spine 경로 기반 연결성:

$$R_p=\frac{\sum_{i<j}\mathbf{1}[S_i\cap S_j\ne\varnothing]}{\binom{4}{2}}\times100$$

TEST 5에서는 모든 Sᵢ={Spin-2}. 모든 6쌍에서 교집합이 비어 있지 않으므로 Rₚ=6/6×100=100%. 실제 처리량 측정값이 아닌 링크 수 기반 명목용량이며, 도달 가능성은 지정한 토폴로지와 정상 전달을 전제로 한다.

## 3. 장애 전·중·복구 제어 평면

| Leaf | AS | Spine-1 neighbor | Spine-2 neighbor | Established 전/중/복구 | RIB entries 전/중/복구 | 장애 중 원격 prefix next hop |
|---|---:|---|---|---|---|---|
| Leaf-1 | 65101 | 10.0.1.1 | 10.0.2.1 | 2/1/2 | 15/15/15 | eth1 (10.0.2.1) |
| Leaf-2 | 65102 | 10.0.1.5 | 10.0.2.5 | 2/1/2 | 15/15/15 | eth1 (10.0.2.5) |
| Leaf-3 | 65103 | 10.0.1.9 | 10.0.2.9 | 2/1/2 | 15/15/15 | eth1 (10.0.2.9) |
| Leaf-4 | 65104 | 10.0.1.13 | 10.0.2.13 | 2/1/2 | 15/15/15 | eth1 (10.0.2.13) |

장애 전 각 Leaf의 6개 원격 prefix 모두 ECMP 2 next hops, 장애 중 모든 Leaf에서 Spine-1 Active(0 prefix), Spine-2 Established(6 prefixes), 6개 원격 prefix가 단일 eth1 경로로 유지됨. 전체 BGP 세션 8→4→8.

## 4. 데이터 평면

| Leaf 쌍 | VPCS 쌍 | 최초 응답 | 최초 손실률 | 성공 RTT 평균(ms) | 선택 재시험 | 도달 가능 |
|---|---|---:|---:|---:|---:|---|
| L1–L2 | PC1→PC3 | 5/5 | 0% | 1.2224 | — | 예 |
| L1–L3 | PC1→PC5 | 3/5 | 40% | 1.5197 | 5/5 | 예 |
| L1–L4 | PC1→PC7 | 3/5 | 40% | 1.1640 | 5/5 | 예 |
| L2–L3 | PC3→PC5 | 5/5 | 0% | 1.7656 | — | 예 |
| L2–L4 | PC3→PC7 | 5/5 | 0% | 1.4350 | — | 예 |
| L3–L4 | PC5→PC7 | 5/5 | 0% | 1.2408 | — | 예 |
| **전체** | 6쌍 | **26/30** | **13.33%** | **1.3988** | **10/10 (2쌍)** | **6/6** |

최초 PC1→PC5, PC1→PC7의 seq 1–2 timeout, seq 3–5 응답. 초기 손실 원인 미확인. 재시험은 동일 장애 상태에서 두 쌍만 수행했다(각 평균 RTT 1.8482, 1.3184 ms). 최초 성공 RTT 26개 평균 1.398846 ms. 재시험을 신규 전체 30개 재시험으로 간주하지 않는다. 연결 유지율 100%는 대표 쌍별 1회 이상 Echo Reply 판정이며 최초 패킷 응답률 86.67%와 다르다.

## 5. Resume 및 복구

![TEST 5 Resume 실제 GNS3 화면](images/test5_restored.webp)

그림 2. 사용자 첨부 원본. 모든 링크가 녹색으로 Resume된 상태. 같은 상태에서 제공된 중간 BGP 로그에도 Spine-1 Active, Spin-2 Established가 관찰되었다. 이후 Leaf-1 라우팅 테이블에서 모든 6개 원격 prefix의 ECMP(eth0/eth1)를 확인했고, 전체 Leaf BGP summary에서 다음을 확인했다.

| Leaf | Spine-1 State/PfxRcd | Spine-2 State/PfxRcd | RIB | Spine-1 uptime | Spine-2 uptime |
|---|---|---|---:|---|---|
| Leaf-1 | Established/6 | Established/6 | 15 | 00:13:15 | 00:40:23 |
| Leaf-2 | Established/6 | Established/6 | 15 | 00:13:30 | 00:40:36 |
| Leaf-3 | Established/6 | Established/6 | 15 | 00:13:21 | 00:55:29 |
| Leaf-4 | Established/6 | Established/6 | 15 | 00:13:40 | 00:55:47 |

Up/Down은 BGP 세션 경과시간으로 Resume 후 복구 소요시간이 아니다. 정확한 장애/Resume 시각을 기록하지 않아 수렴시간 미측정. Leaf-2~4의 최종 route table 및 전체 복구 후 Ping 재시험은 별도 미제공이다.

## 6. TEST 4 vs TEST 5

| 지표 | TEST 4 집중형 | TEST 5 분산형 |
|---|---:|---:|
| 차단 uplink | 4 | 4 |
| 잔존 명목용량 | 1.6 Tbps (50%) | 1.6 Tbps (50%) |
| 고립 Leaf | 2 | 0 |
| 연결 유지율 이론 | 1/6 (16.67%) | 6/6 (100%) |
| 연결 유지율 실측 | 1/6 (16.67%) | 6/6 (100%) |
| 최초 패킷 응답률 | 3/30 (10%) | 26/30 (86.67%) |

동일 심수/명목용량에서 연결 유지율 6배(+83.33%p) 차이를 두 시나리오에서 확인했다. 이를 모든 SRLG 조합이나 최적화 알고리즘의 우위로 일반화할 수는 없다.

## 7. 남은 과제

TEST 6(96F 전체 uplink 장애), 반복·통제 실험, 정확한 수렴시간, 실제 광손실·400GbE 처리량 검증, 더 큰 토폴로지 및 모든 SRLG 조합 평가. 새로운 portable project가 제공되지 않아 기존 TEST 3 파일은 유지한다. GNS3에서 직접 실행한 값이 아닌 연구자가 제공한 콘솔 출력과 사진을 기록·분석한 보고서다.
