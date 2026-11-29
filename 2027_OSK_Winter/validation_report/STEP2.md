# STEP 2 검증 보고서 · v0.2.0

2026-11-29 KST · 400GbE Leaf–Spine 광케이블 배치 및 장애 복원력 연구

## 실행 환경과 설정

GNS3 2.2.55의 실제 API로 10개 노드와 12개 연결을 만들고 기동했습니다. 라우터 6대와 서버 호스트 4대는 Debian QEMU 게스트입니다. QEMU 10.0.13 TCG, uBridge 0.9.19, Debian Linux 6.12.117, FRRouting 10.3, iperf3 3.18, Python 3.12.14를 사용했습니다. 검증 실행은 2026-11-29 16:09:59–16:10:54 KST입니다. [실구동 원본 요약](../results/step2/summary.json) · [설정 파일](../configs/step2/) · [재현 매뉴얼](../gns3/step2/README.md)

| 대상 | 적용 설정 |
|---|---|
| Spine 1·2 | AS 65000, loopback 10.255.0.1·10.255.0.2/32 |
| Leaf 1–4 | AS 65101–65104, loopback 10.255.1.1–10.255.1.4/32 |
| 업링크 주소 | Spine s–Leaf l의 서브넷 10.s.l.0/30, Spine .1, Leaf .2 |
| 서버 주소 | Leaf l에서 192.168.l.0/24를 BGP로 광고, 게이트웨이 .1, 서버 .10 |
| eBGP | IPv4 unicast, keepalive 1초, hold 3초 |
| ECMP | FRR `maximum-paths 2`, Linux IPv4 L4 기반 해시 `fib_multipath_hash_policy=1` |
| BFD | 비활성. 정상 상태 검증에서는 BGP 타이머를 사용했으며 장애 수렴 시간은 별도 평가 대상 |

참고 자료는 [RFC 7938](https://www.rfc-editor.org/info/rfc7938) 및 [FRR 10.3 BGP 명령](https://docs.frrouting.org/en/stable-10.3/bgp.html)입니다. 게스트에서 FRR 10.3의 인터페이스 설정을 적용하려고 mgmtd를 zebra와 bgpd에 앞서 기동합니다.

## 정상 상태 검증

| 항목 | 결과 | 관측 및 통과 기준 |
|---|---|---|
| GNS3·FRRouting 기동 | PASS | QEMU 노드 10대, 12링크, 라우터 콘솔 6대 확인 |
| eBGP | PASS | 8/8 세션이 Established. 양단의 장비별 조회 결과 16/16개 |
| FRR BGP RIB·라우팅 테이블 | PASS | Spine별 서버 서브넷 4개, Leaf별 원격 서버 서브넷 3개, loopback 6개 확인 |
| Linux FIB ECMP | PASS | 원격 서버 서브넷 12/12개에 Spine 1·2 next hop이 각각 설치됨 |
| 서버 Ping | PASS | 6쌍 양방향 36/36회 응답, 방향별 평균 RTT 범위 3.082–15.707 ms |
| 서버 Traceroute | PASS | 12/12 방향에서 목적지까지 4홉 확인 |
| PCAP 다중 흐름 분산 | PASS | Host 1→3의 UDP 흐름 12개가 S1L1 6개, S2L1 6개로 분산. 각 캡처에 해당 5-tuple UDP 프레임 54개씩 확인 |
| 6가지 트래픽 패턴 | PASS | 완료 흐름 34/34개, iperf3 UDP 데이터그램 손실 0/7,417 |
| 자동 테스트 | PASS | 기존 7개, Step 1 후속 및 Step 2 테스트 4개. 총 11/11개 통과 |

[피어 상태](../results/step2/routing/peer_status.csv) · [FIB next hop](../results/step2/routing/ecmp_fib.csv) · [Leaf 1 라우팅 원본](../results/step2/routing/Leaf-1.json) · [Ping과 Traceroute](../results/step2/connectivity/transcripts.txt) · [S1L1 PCAP](../results/step2/ecmp/S1L1.pcap) · [S2L1 PCAP](../results/step2/ecmp/S2L1.pcap) · [PCAP의 UDP 포트별 집계](../results/step2/ecmp/path_flow_counts.csv)

ECMP 캡처는 Host 1→3의 동일 서버 IP·서버 포트(5201)에 대해 송신 포트가 다른 UDP 스트림 12개를 2초간 동시에 발생시켰습니다. PCAP 두 파일에서 같은 송신 포트가 중복 관측되지 않았고 iperf3의 송신 포트 집합과 일치했습니다. 관측된 6:6은 이 한 실행에서의 분포입니다. 포트와 Linux 해시 시드가 바뀌면 분포도 달라질 수 있습니다.

## 정상 상태 UDP 계측

| 패턴 | 흐름 수 | 목표 전송률/흐름 | 수신율 범위/흐름 | 손실/전송 |
|---|---:|---:|---:|---:|
| One-to-One | 1 | 1 Mb/s | 0.997 Mb/s | 0/209 |
| One-to-Many | 3 | 1 Mb/s | 0.985–0.998 Mb/s | 0/626 |
| All-to-All | 12 | 1 Mb/s | 0.983–0.995 Mb/s | 0/2,508 |
| Many-to-One | 3 | 1 Mb/s | 0.996–0.998 Mb/s | 0/627 |
| Incast | 3 | 3 Mb/s | 2.951–2.972 Mb/s | 0/939 |
| AI 동기 링 | 12 | 1 Mb/s | 0.993–0.999 Mb/s | 0/2,508 |

각 조건 1회, AI 동기 링은 4개의 송신으로 구성된 2초 라운드 3회입니다. 각 라운드에서 호스트의 실험 명령을 장벽으로 함께 풀고, 해당 라운드의 수신 완료 후 다음 라운드를 시작합니다. Incast는 세 송신 노드에서 한 수신 노드로 1초 동안 동시에 보내는 버스트입니다. 인가한 부하 안에서 연결성과 정상 상태 전달을 검증했으며, 물리 400GbE 포화 처리량, 혼잡 한계, RDMA, 실제 GPU collective 성능은 검증 범위 밖입니다. [요약 CSV](../results/step2/traffic/summary.csv) · [iperf3 원본 JSON](../results/step2/traffic/raw_iperf3.json) · [트래픽 생성 코드](../gns3/step2/traffic.py)

## 이전 호환성, 오류 기록, 남은 검증

Step 1의 논리 링크, 장비명, 인터페이스 번호, BGP AS/IP 설계와 웹 시각화를 유지했습니다. QEMU용 실행 프로필 및 Linux 트래픽 호스트를 추가했고, 장비별 Step 2 설정에는 실제 /32 loopback을 포함했습니다. 최초 QEMU에서 PXE ROM을 찾지 못하는 문제는 직접 커널 부팅으로 해결했습니다. FRR의 주소가 적용되지 않아 eBGP가 Active 상태에 머물던 문제는 mgmtd 기동으로 해결했습니다. iproute2의 `nexthops` JSON 키를 파서에 지원했습니다. 초기 iperf3 중단의 원인은 `pthread_cancel`이 런타임에 불러오는 `libgcc_s.so.1`이 initramfs에 빠져 있었던 것이며, 이를 추가한 후 실험을 완료했습니다.

팬아웃 조립 극성과 삽입손실은 설계 차원에서 검증했습니다. 실물 조립 시험과 광손실 측정은 시료·장비가 필요한 미완료 검증입니다. Step 1 Docker/VPCS 프로필의 실구동은 NOT RUN입니다. Step 2 정상 상태에는 광 정격 용량을 대조할 실측값이 없습니다. 정상 상태 세션·ECMP·연결 수는 각각 이론 설계 8·12·12와 차이가 0입니다. [STEP 1 후속 검증](STEP1_FOLLOWUP.md)

다음 단계는 승인 후 GNS3의 물리 자원 단위 장애 주입과 복구, 광손실 조건에 따른 링크 상태 모델을 구현하고 실제 BGP·서비스 회복 시간을 측정하는 것입니다.
