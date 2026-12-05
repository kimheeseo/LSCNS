# TEST 6 · 96F 전체 단선 및 복구 검증

**실험 기록:** 2026-12-05~06 (KST) · **환경:** GNS3 2.2.61 / VMware / FRRouting 10.3  
**상태:** 지정 장애 시나리오 및 복구 검증 완료 (1회 관측, 반복/정확 수렴시간 미측정).

## 1. 시험 조건 및 장애 사진

Spine 2대, Leaf 4대에 연결된 업링크 8개 모두 Suspend. Leaf–VPCS 접속 8개는 유지했다. 96F는 링크당 12F 할당 가정에 따른 모델이며 실제 케이블 절단이 아니다.

![TEST 6 전체 uplink Suspend — 사용자 첨부 원본](images/test6_all_uplinks.webp)

그림 1. 사용자 첨부 GNS3 장애 화면(원본 파일명 image(20261205-160714).webp). 모든 Spine–Leaf 업링크 노란색, Leaf–VPCS 링크 녹색. 복구는 아래 콘솔 로그와 ICMP로 검증했다.

## 2. BGP 및 라우팅 검증

| Leaf | BGP 테이블 버전 (전→장애→복구) | Established 세션 | RIB entries | 원격 BGP prefix | prefix별 next hop |
|---|---|---|---|---|---|
| Leaf-1 | 38→50→62 | 2→0→2 | 15→3→15 | 6→0→6 | 2→0→2 |
| Leaf-2 | 32→44→56 | 2→0→2 | 15→3→15 | 6→0→6 | 2→0→2 |
| Leaf-3 | 30→42→54 | 2→0→2 | 15→3→15 | 6→0→6 | 2→0→2 |
| Leaf-4 | 30→42→54 | 2→0→2 | 15→3→15 | 6→0→6 | 2→0→2 |

장애 상태에서는 8개 이웃 모두 Active, 수신 prefix 0, C/L 경로만 남았다. 복구 후 모두 Established, 각 이웃 PfxRcd=6/PfxSnt=8, InQ/OutQ=0. 전 Leaf의 6개 원격 prefix마다 eth0/eth1 동일 가중치 next hop 2개가 복원됨. RIB entries 값은 FRR BGP summary의 표시값이다.

| Leaf | Spine-1 next hop | Spine-2 next hop | 복구 후 세션 경과 시간 (Spine-1 / Spine-2) |
|---|---|---|---|
| Leaf-1 | 10.0.1.1 | 10.0.2.1 | 00:06:27 / 00:06:34 |
| Leaf-2 | 10.0.1.5 | 10.0.2.5 | 00:06:46 / 00:06:53 |
| Leaf-3 | 10.0.1.9 | 10.0.2.9 | 00:06:42 / 00:06:51 |
| Leaf-4 | 10.0.1.13 | 10.0.2.13 | 00:06:59 / 00:07:05 |

세션 경과 시간은 Resume 이후 수렴 시간 측정값이 아니다.

## 3. 장애 중 및 복구 후 대표 Leaf 쌍 통신

| 구간 | 장애 Echo Reply | network unreachable | timeout | 복구 Echo Reply | 복구 평균 RTT (ms) |
|---|---:|---:|---:|---:|---:|
| PC1→PC3 | 0/5 | 3 | 2 | 5/5 | 1.2454 |
| PC1→PC5 | 0/5 | 3 | 2 | 5/5 | 1.5552 |
| PC1→PC7 | 0/5 | 3 | 2 | 5/5 | 1.5838 |
| PC3→PC5 | 0/5 | 4 | 1 | 5/5 | 1.7300 |
| PC3→PC7 | 0/5 | 4 | 1 | 5/5 | 1.5642 |
| PC5→PC7 | 0/5 | 4 | 1 | 5/5 | 1.4930 |
| 전체 | 0/30 | 21 | 9 | 30/30 | 1.5286 |

복구 RTT 범위 1.133–2.254 ms, TTL 61. 장애 상태에서는 Echo Reply가 없으므로 RTT 평균을 산출하지 않는다. ICMP type 3 code 0은 network unreachable이며 성공 응답과 구분한다.

### 장애 중 동일 Leaf 내부 대조군

| 구간 | Echo Reply | 평균 RTT (ms) |
|---|---:|---:|
| PC1→PC2 | 5/5 | 2.1772 |
| PC3→PC4 | 5/5 | 2.6666 |
| PC5→PC6 | 5/5 | 1.6212 |
| PC7→PC8 | 5/5 | 2.9868 |
| 전체 | 20/20 | 2.3630 |

동일 Leaf 내부 RTT TTL 63. 이 결과는 서로 다른 Leaf 간 연결 단절과 로컬 접속 유지가 동시에 관측되었음을 보여준다.

## 4. 이론과 실측 비교

- 명목 잔존용량: k=96/12=8, C_remain=(8−8)×400=0 Gb/s, R_C=0%.
- 모든 Leaf의 공통 Spine 집합이 공집합: S₁=S₂=S₃=S₄=∅. 6개 비순서 Leaf 쌍 중 공통 Spine을 갖는 쌍 0개 → R_p=0%.
- 장애 후 실측 ping 도달성 0/6(0%)으로 모델과 일치. 복구 후 대표 쌍 6/6(100%). 동일 Leaf 내부 대조군은 R_p 분모에 포함하지 않는다.

## 5. 제한 및 데이터

[Ping 원시 RTT](ping_results.csv) · [BGP 상태](bgp_validation.csv) · [장애 시나리오](failure_scenarios.csv) · [연결 행렬](connectivity_matrix.csv)

본 시험은 가상 논리 네트워크의 수렴 후 관측이며 400GbE 처리량, 실제 광케이블 단선/광학 특성 및 장애 수렴시간을 측정하지 않았다. 장애 전 6쌍 Ping은 이 TEST에서 별도 기록되지 않았고 BGP/ECMP 정상 상태를 기준으로 사용했다. 복구 상태의 [TEST 6 portable project](v0.3.0-test6.gns3project) 원본 보존 및 [정적 검증](test6_project_validation.md) 완료. TEST 3 보존본도 유지하며 실제 프로젝트 재가져오기 및 반복 재현은 별도 수행 대상이다.
