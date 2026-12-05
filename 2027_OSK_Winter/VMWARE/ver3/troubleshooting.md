# TEST 1–6 실험 환경 장애 및 복구 이력

## 관측된 문제
- TEST 1 복구 시 일반 콘솔 응답 지연 및 빈 화면. Auxiliary console에서 `vtysh`로 FRR 접근 성공. 이전 `watchfrr Thread Starvation` 경고 및 관리 요청 timeout 관측.
- TEST 3 최초 시험: PC1에서 4개 목적지 모두 초반 2회 timeout 후 응답. 원인은 확정하지 않았다.
- 장시간 단선 상태 유지 중 PC1, PC2, PC3의 게이트웨이 통신 실패. Leaf-1 eth2는 UP/LOWER_UP 및 10.1.1.1/30, PC1 IP/GW 정상. PC1 ARP 비어 있음, Leaf-1 `ip neigh` eth2/eth3 FAILED. Leaf-1→PC1 0/34, PC2 0/5, Spin-2 5/5(평균 0.207 ms).
- Windows→GNS3 VM ICMP 4/4, HTTP `/v2/version` 정상(2.2.61). 이는 관리 경로 정상의 증거이며 UDP 데이터 경로 정상의 증거는 아니다.

## 복구
- VPCS 설정 `save`, 해당 VPCS Stop→Start. PC1/PC2 재시작 후 게이트웨이 및 내부 통신 복구; 이후 PC3/PC5/PC7 게이트웨이 정상 확인. 모든 VPCS에 대한 재시작 여부를 독립적으로 확인한 것은 아님.
- 실험 대상 uplink 두 개는 Suspend 유지, FRR 설정은 변경하지 않았다. Leaf-1에는 Spin-2 경로가 계속 관측됨. 최종 6개 대표 PC 쌍 30/30 성공.
- 이후 두 uplink Resume, Leaf-1/2 BGP Established 2/2 및 각 6 prefixes 수신. 대표 ECMP 2개 관측; 두 Leaf에서 `write memory` [OK].
- Leaf-2 정상화 중 watchfrr `Thread Starvation` (timer r=-6.740, scheduled to pop greater than 4s ago) 추가 관측. CPU/스케줄링/가상 네트워크 원인은 가설이며 확정하지 않음.

## 해석 및 후속 검증
VPCS 관련 장애와 트렁크 장애를 분리 기록한다. 초기 시험, 장애 발생, 복구 후 최종 시험을 합산하지 않는다. 장애 감지/복구 시간은 정확한 차단·복구 타임스탬프가 없어 측정하지 않았다. 다음 실험에서는 동일 부하 조건, 사전 게이트웨이 검사, ARP 상태, CPU/메모리, 캡처와 타임스탬프, 반복 시험을 포함한다. 정확한 근본 원인과 재현성은 추가 확인 대상이다.

## TEST 4 추가 기록 (2026-12-05)

- 장애 상태 PC5→PC7 최초 2 timeout 후 3/5 응답. 동일 장애 상태 재시험 5/5, 평균 1.4424 ms. 원인은 확정하지 않음.
- 복구 과정 중 Leaf-1/2가 모두 Active 상태인 중간 로그를 관찰했으나 후속 로그에서 두 세션 모두 정상 수립되고 6개 원격 prefix와 ECMP가 복원됨. 정확한 Resume 시각은 제공되지 않아 수렴시간 추정하지 않음.
- 장애 후 직접 연결 C/L 경로는 남았으나 BGP 원격 경로는 모두 제거됨. 신규 portable project, 복구 후 전 쌍 Ping은 미제공.

## TEST 5 추가 기록 (2026-12-05)

- 장애 상태 PC1→PC5 및 PC1→PC7 초기 2 timeout, 이후 3/5; 각각 재시험 5/5. 원인 미확인.
- 링크 Resume 화면(모두 녹색)에도 BGP Spine-1 Active 상태가 일시적으로 관찰됨. 후속 전체 Leaf BGP 8/8 Established 및 Leaf-1 ECMP 복원 확인. Up/Down은 세션 경과 시간이며 정확한 Resume/수렴 시간 미측정.
- 복구 후 전체 쌍 Ping과 Leaf-2~4 경로별 ECMP는 별도 미확인.

## TEST 6 추가 기록 (2026-12-05~06 KST)

- 전체 8개 uplink Suspend, Leaf–VPCS 8개 유지. 4개 Leaf 각각 BGP 2→0→2, 6개 원격 prefix 제거 및 복원, C/L 경로 유지. 장애 상태 6개 대표 Leaf 쌍 0/30 응답(21 network unreachable, 9 timeout), 동일 Leaf 내부 20/20 응답.
- Resume 후 전 Leaf ECMP 2 next hops 복원 및 대표 6쌍 30/30 응답. RTT 평균 1.5286 ms. 장애/Resume 정확 시각 미기록; Up/Down 값은 세션 경과 시간이며 수렴시간 아님.
- TEST 6 portable project 원본 추가 보존 및 ZIP/설정 정적 검증 완료. 실제 재가져오기/재실행 미검증. 기존 TEST 3 보존본 유지. 상세 [TEST 6 보고서](test6_report.md).
