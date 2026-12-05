# Ver3 · MPO 트렁크 장애 복원력 검증 (TEST 1–5)

**보고서 버전:** v0.3.0-test5 · **실험일:** 2026-12-02~05 (KST) · **상태:** 6개 계획 시험 중 5개 수행 (TEST 6 미수행)

[상위 README](../readme.md) · [GNS3 프로젝트 원본 (TEST 3 보존본)](v0.3.0-test3.gns3project) · [실험 환경](environment.json) · [장애 복구 이력](troubleshooting.md)

## 1. 목적 및 환경

Ver2의 2-Spine / 4-Leaf / 8-VPCS IPv4 eBGP/ECMP 토폴로지를 유지하고, MPO 트렁크 하나의 공통 장애(SRLG)를 여러 논리 링크의 Suspend로 모사한다. **24F 및 48F 심수별 동일 차단 링크 수에서 물리적 링크 그룹화에 따라 연결성이 달라지는지** 검증한다. GNS3 2.2.61, FRR 10.3, Windows/VMware 환경. 두 번째 Spine의 원본 이름은 `Spin-2`이다.

![정상 복구 후 GNS3 구성](images/restored_topology.webp)

그림 1. 정상 복구 후 실제 GNS3 화면. 링크 16개 모두 Suspend 해제 상태인 내보내기 파일 확인. 노드 실행 상태는 프로젝트 재가져오기 후 별도 검증해야 한다.

## 2. 시험 설계 및 결과

한 논리 uplink에 12심 할당 및 400 Gb/s 명목 용량을 가정한다(예: DR4 사용 8심, 나머지 4심 미사용). 실제 광섬유 수량·물리 분기·광전송 속도를 측정한 것이 아니다. Leaf 간 연결성은 서로 다른 Leaf의 대표 VPCS 1대씩(PC1/3/5/7)을 선정, 총 6개 비순서 쌍에서 Ping 응답이 1회 이상 존재하는 쌍의 비율이다. 양방향 Echo 왕복은 확인되나 모든 역방향 독립 시험이나 전체 28개 PC 쌍을 검사한 것은 아니다.

| 구분 | 차단 uplink | 잔존 | 명목 잔존 용량 | Leaf 쌍 연결성 | 증거 |
|---|---|---:|---:|---:|---|
| TEST 1 (12F) | Spine-1–Leaf-1 | 7/8 | 87.5% | 100% (이론) | PC1→PC7 대표 구간 5/5, 우회 경로 1개 |
| TEST 2 (24F Leaf 집중형) | Spine-1–Leaf-1, Spin-2–Leaf-1 | 6/8 | 75% | 50% (3/6 실측) | Leaf-1 고립, 내부 PC1→PC2 5/5 |
| TEST 3 (24F Leaf 분산형) | Spine-1–Leaf-1, Spine-1–Leaf-2 | 6/8 | 75% | 100% (6/6 실측) | 최종 재시험 30/30 |
| TEST 4 (48F Leaf 집중형) | 양 Spine–Leaf-1/2 | 4/8 | 50% | 16.67% (1/6 실측) | 잔존 쌍 재시험 5/5 |
| TEST 5 (48F 분산형) | Spine-1–전체 Leaf | 4/8 | 50% | 100% (6/6 실측) | 최초 26/30, 선택 재시험 10/10 |
| TEST 6 (96F 전체) | 전체 uplink (계획) | 0/8 | 0% (이론) | 0% (이론) | 미수행 |

### TEST 1 — 12F 단일 링크 장애
PC1→PC7 단선 전 5/5, 평균 RTT 1.5146 ms. 연속 Ping 출력 중 seq 1–71 응답을 관측했으나 정확한 차단 시각은 미기록. 수렴 후 PC1→PC7 5/5, 평균 RTT 1.8614 ms, Leaf-1 next hop 10.0.2.1 하나. Resume 후 BGP 두 세션 복구. 전 Leaf 쌍 및 장애 수렴 시간 실측은 미수행.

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

## 5. 데이터 및 후속 과제

- [장애 시나리오](failure_scenarios.csv) · [Ping 원시 RTT 및 요약](ping_results.csv) · [BGP 상태](bgp_validation.csv) · [Leaf 쌍 연결성](connectivity_matrix.csv) · [장애 복구 이력](troubleshooting.md)
- TEST 4: 48F 집중형 및 복구 검증 완료. [상세 보고서](test4_report.md). TEST 5: 48F 분산형 및 BGP 복구 완료([상세 보고서](test5_report.md)). TEST 6: 96F 전체 단선 — **미수행**.
- TEST 4/5 신규 portable project는 제공되지 않아 기존 TEST 3 보존본을 유지했다.
- GNS3는 논리 네트워크 시험이므로 실제 400GbE 광전송 처리량, 광학 손실 및 케이블 물리 경로를 측정하지 않는다. 정확한 장애 감지·복구 시간도 미측정. 추가 VPCS 장애 및 Thread Starvation 원인은 미확인. 반복 시험 및 전체 트렁크 장애 조합 검증이 필요하다.
