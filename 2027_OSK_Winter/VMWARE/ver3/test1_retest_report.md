# TEST 1 보강 · 12F 단일 장애 전 Leaf 쌍 검증

**일자:** 2026-12-06 (KST) · 기존 GNS3 Ver3 환경에서 추가 수행.

![Spine-1–Leaf-1 단일 링크 Suspend 실제 화면](images/test1_retest.webp)

Spine-1–Leaf-1만 Suspend, 나머지 7개 업링크 유지. 12F/400 Gb/s 할당 가정에 따른 잔존 명목용량 87.5% (2.8 Tb/s).

| Leaf-1 BGP/라우팅 | 장애 전 | 수렴 후 | Resume 후 |
|---|---:|---:|---:|
| BGP 테이블 버전 | 8 | 14 | 20 |
| Spine-1 세션 / 수신 Prefix | Established / 6 | Active / 0 | Established / 6 |
| Spine-2 세션 / 수신 Prefix | Established / 6 | Established / 6 | Established / 6 |
| RIB entries (BGP summary) | 15 | 15 | 15 |
| 원격 prefix 수 | 6 | 6 | 6 |
| 원격 prefix별 next hop | 2 | 1 (10.0.2.1) | 2 |

Resume 후 eth0(10.0.1.1), eth1(10.0.2.1) 동일 가중치 ECMP 복원. Spine-1 세션 경과 시간 00:00:22, Spine-2 00:07:06; 정확한 장애/복구 시작 타임스탬프 미기록이므로 수렴 시간으로 해석하지 않는다.

| 대표 구간 | 장애 상태 Echo Reply | 평균 RTT (ms) |
|---|---:|---:|
| PC1→PC3 | 5/5 | 1.7020 |
| PC1→PC5 | 5/5 | 2.0186 |
| PC1→PC7 | 5/5 | 1.7284 |
| PC3→PC5 | 5/5 | 1.6852 |
| PC3→PC7 | 5/5 | 1.5154 |
| PC5→PC7 | 5/5 | 1.7954 |
| 전체 | 30/30 | 1.7408 |

장애 상태 6/6 대표 Leaf 쌍 도달(100%) 및 30/30 응답. RTT 범위 1.200–3.109 ms, TTL 61. 이론과 일치. Resume 후 Leaf-1 BGP/ECMP 확인; 별도 복구 후 전 쌍 Ping 및 타 Leaf 콘솔은 제공되지 않았다. 프로젝트를 새로 기동한 것으로 보이는 초기 BGP 로그가 있으나 실제 portable project Import 작업은 별도 증빙이 없어 확정하지 않는다.

[Ping 원시값](ping_results.csv) · [BGP 검증](bgp_validation.csv) · [107개 전수 분석](exhaustive/README.md).
