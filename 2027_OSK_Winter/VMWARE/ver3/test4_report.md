# TEST 4 결과 보고서 — 48F Leaf 집중형 MPO 트렁크 장애

**실험일:** 2026-12-05 (KST) | **소속 연구 단계:** Ver3 (v0.3.0-test4 중간 보고서) | **판정:** 연결성 검증 및 Leaf-1/2 BGP/ECMP 복구 완료

[Ver3 통합 보고서](readme.md) · [장애 시나리오](failure_scenarios.csv) · [Ping 원시 RTT](ping_results.csv) · [BGP 상태 기록](bgp_validation.csv) · [연결성 행렬](connectivity_matrix.csv)

## 1. 목적 및 시험 환경

2 Spine × 4 Leaf, 8 VPCS, 8 uplink의 GNS3/VMware FRRouting 10.3 토폴로지에서 48F 집중형 트렁크 1개 단선을 모사한다. 한 uplink에 12F(할당 심수)와 400 Gb/s 명목용량을 가정한다. 48F 트렁크 장애는 4개 논리 링크의 수동 Suspend로 매핑한다. 실제 48심 광케이블의 광전송이나 물리적 단선 시험은 아니다.

![TEST 4 장애 주입 실제 GNS3 화면](images/test4_concentrated.webp)

**그림 1. 사용자 첨부 원본 GNS3 캡처:** 양 Spine에서 Leaf-1, Leaf-2로 향하는 링크 4개가 노란색 Suspend 상태이며 Leaf-3/4의 uplink 4개와 VPCS 접속 링크는 유지된다. 프로젝트의 두 번째 Spine 명칭은 Spin-2이다.

| 링크 | 장애 주입 |
|---|---|
| Spine-1–Leaf-1 | Suspend |
| Spin-2–Leaf-1 | Suspend |
| Spine-1–Leaf-2 | Suspend |
| Spin-2–Leaf-2 | Suspend |
| Leaf-3/4 uplink 4개 | 유지 |

## 2. 수식 및 예측

총 uplink 수 8, 트렁크 할당 심수 F=48, uplink당 할당 심수 f₀=12 → k=F/f₀=4개 장애 링크.

$$C_0=8\times400=3200\ \mathrm{Gb/s}$$

$$C_{remain}=(8-k)\times400=1600\ \mathrm{Gb/s}$$

$$R_C=\frac{C_{remain}}{C_0}\times100=50\%$$

각 Leaf i의 잔존 Spine 집합을 Sᵢ라 하면, 단일 공통 Spine 경로 기반 연결 유지율은 다음과 같다.

$$P_0=\binom{4}{2}=6$$

$$R_p=\frac{\sum_{i<j}\mathbf{1}[S_i\cap S_j\ne\varnothing]}{P_0}\times100$$

TEST 4에서는 S₁=S₂=∅, S₃=S₄={Spine-1, Spin-2}. 따라서 L3–L4만 공통 Spine 경로가 존재한다.

$$R_p=\frac{1}{6}\times100=16.6667\%$$

## 3. BGP 및 ECMP 제어 평면 검증

| 장비 | 항목 | 장애 전 | 장애 후 | Resume 후 |
|---|---|---:|---:|---:|
| Leaf-1 | Established sessions | 2 | 0 | 2 |
| Leaf-1 | BGP RIB entries | 15 | 3 | 15 |
| Leaf-1 | 원격 BGP prefix / prefix당 next hop | 6 / 2 | 0 / 0 | 6 / 2 |
| Leaf-2 | Established sessions | 2 | 0 | 2 |
| Leaf-2 | BGP RIB entries | 15 | 3 | 15 |
| Leaf-2 | 원격 BGP prefix / prefix당 next hop | 6 / 2 | 0 / 0 | 6 / 2 |

Leaf-1: AS 65101, Spine neighbors 10.0.1.1 / 10.0.2.1. Leaf-2: AS 65102, Spine neighbors 10.0.1.5 / 10.0.2.5. 장애 후 두 장비의 양 이웃 모두 Active이며 수신 Prefix 0, 라우팅 테이블에서 원격 BGP 경로가 소멸했다. 직접 연결(C/L) 경로는 유지되었다. 복구 후 각 이웃으로부터 6 prefixes, 각 원격 prefix의 eth0/eth1 ECMP 확인. 스냅샷의 Up/Down 값은 세션 경과 시간으로 실제 복구 소요 시간이 아니다.

## 4. 데이터 평면 Ping 결과

정상 상태 PC1→PC3/5/7은 각각 5/5, 총 15/15 응답(평균 1.6487 ms). 나머지 세 Leaf 쌍의 이번 시험 사전 로그는 제공되지 않았다.

| Leaf 쌍 | VPCS 쌍 | 목적지 IP | 최초 Echo Reply | 초기 손실 | 재시험 Echo Reply | 연결 판정 |
|---|---|---|---:|---:|---:|---|
| L1–L2 | PC1→PC3 | 10.1.2.2 | 0/5 | 100% | — | 단절 |
| L1–L3 | PC1→PC5 | 10.1.3.2 | 0/5 | 100% | — | 단절 |
| L1–L4 | PC1→PC7 | 10.1.4.2 | 0/5 | 100% | — | 단절 |
| L2–L3 | PC3→PC5 | 10.1.3.2 | 0/5 | 100% | — | 단절 |
| L2–L4 | PC3→PC7 | 10.1.4.2 | 0/5 | 100% | — | 단절 |
| L3–L4 | PC5→PC7 | 10.1.4.2 | 3/5 | 40% | 5/5 | 유지 |

실패 25건은 ICMP type 3/code 0 (network unreachable) 또는 timeout으로 분류되며 Echo Reply가 아니다. 최초 전체 Ping 응답률은 3/30=10%, 대표 Leaf-pair reachability는 1/6=16.67%이다. 재시험은 잔존 쌍만 시행했으므로 전 쌍의 별도 30개 재시험으로 간주하지 않는다.

| PC5→PC7 시도 | seq1 | seq2 | seq3 | seq4 | seq5 | 성공 RTT 평균 (ms) |
|---|---:|---:|---:|---:|---:|---:|
| 최초 | timeout | timeout | 1.259 | 1.284 | 1.494 | 1.3457 |
| 재시험 | 1.824 | 1.183 | 1.362 | 1.423 | 1.420 | 1.4424 |

재시험 TTL=61, RTT 최소 1.183 / 최대 1.824 ms, 5/5 응답. 초기 timeout의 원인은 미확인이다. 연결 유지율은 각 대표 Leaf 쌍에서 Echo Reply 1회 이상 존재하는지를 기준으로 계산하며 패킷 전달률과 다르다.

## 5. 결과 및 다음 실험

| 시험 | 잔존 명목용량 | 연결 유지율 (이론) | 연결 유지율 (실험) |
|---|---:|---:|---:|
| TEST 4 (48F 집중형) | 50% | 16.67% | 16.67% (1/6) |
| TEST 5 (48F 분산형) | 50% (계획) | 100% | 미수행 |
| TEST 6 (96F 전체 단선) | 0% (계획) | 0% | 미수행 |

TEST 4에서 이론과 관측 연결성 일치. Leaf-1/2의 BGP 및 ECMP 복구를 확인했다. TEST 5에서는 모든 Leaf의 Spine-1 방향 4개 링크만 Suspend하여 동일한 50% 잔존 명목용량 조건에서 공통 Spin-2 경로를 검증할 예정이다. 6배 연결 유지율 차이는 아직 TEST 5 실험 전의 이론적 비교이다.

## 6. 한계 및 재현성

- 실제 400GbE 처리량·광학 손실·정확한 장애 감지/복구 시간은 측정하지 않았다. RTT는 가상 환경 관측값이다.
- 대표 Leaf 쌍 6개에 대한 시험이며 모든 28개 VPCS 조합 및 역방향 별도 시험을 포함하지 않는다.
- TEST 4 복구 후 전체 Ping 재시험이나 새 portable project는 제공되지 않았다. 기존 TEST 3 프로젝트 원본은 변경하지 않았다.
- 테스트 시나리오 간 비교는 지정된 링크 그룹에 한정되며, 전체 SRLG 조합 또는 최적화 알고리즘의 우위는 후속 검증 대상이다.

> 후속 검증 (2026-12-05): TEST 5가 실제 6/6 연결 유지(100%), 동일 50% 잔존 명목용량 및 BGP 복구로 완료되었다. 위 §5는 TEST 4 당시 계획 기록이다. [TEST 5 상세 보고서](test5_report.md).
