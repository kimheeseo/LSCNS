# GNS3 / VMware 기반 Leaf-Spine 데이터센터 연구

**버전:** v0.2.0 · **업데이트:** 2026-12-02 (KST)  
**현재 단계:** IPv4 / eBGP / ECMP 및 PC1 기준 정상 통신 검증, portable project 저장 완료

## 1. 연구 목적

데이터센터 Leaf-Spine 네트워크에서 MPO 광케이블의 심수, 종류, 물리 경로와 트렁크 집적도가 네트워크 신뢰성, 케이블 수량·길이, 트레이 수용량 및 광학적 성능에 미치는 영향을 분석한다. 기존 집중형, SRLG 분산형, SOCA-swap 및 비교 최적화 알고리즘의 결과를 GNS3의 논리 링크 장애와 연계하여 검증하는 것을 목표로 한다.

## 2. 실제 GNS3 구축 화면

![GNS3 Leaf-Spine 데이터센터 구축 화면](topology.webp)

*2026-12-02 사용자 PC에서 실행한 GNS3 화면. 녹색 링크는 장비 실행/링크 상태를 나타내며, IP 통신 및 BGP 수렴을 입증하는 결과는 아니다.*

## 3. 실험 환경

| 항목 | 확인값 |
|---|---|
| 호스트 OS | Windows 64-bit |
| 가상화 | VMware Workstation |
| GNS3 GUI / Server | 2.2.61 / 2.2.61 |
| GNS3 VM | 0.21.0 |
| QEMU | 10.2.1 |
| KVM 지원 | True |
| FRRouting | 10.3 (장비 콘솔에서 확인) |
| Docker 이미지 | `gns3/frr:latest` (원본 프로젝트 값; 추후 digest 고정 필요) |
| 장비 실행 서버 | GNS3 VM을 원격 서버로 등록하여 사용 |
| 엔드포인트 | VPCS |

## 4. 토폴로지 및 포트 구성

| 항목 | 수량 |
|---|---:|
| Spine (FRR) | 2 |
| Leaf (FRR) | 4 |
| Server 대체 장비 (VPCS) | 8 |
| 전체 장비 | 14 |
| Spine–Leaf 링크 | 8 |
| Leaf–VPCS 링크 | 8 |
| 전체 논리 링크 | 16 |
| FRR 장비당 어댑터 | 8 |
| Leaf당 사용 포트 | 4 (Uplink 2, Downlink 2) |
| Spine당 사용 포트 | 4 |

모든 Leaf는 두 Spine에 각각 연결되어 있다. Spine 간 직접 링크와 Leaf 간 직접 링크는 없다. VPCS는 Leaf당 2대이며 단일 접속 구조이다.

| 연결 장비 | 포트 매핑 |
|---|---|
| Spine-1 → Leaf-1~4 | eth0~eth3 → 각 Leaf eth0 |
| Spine-2 → Leaf-1~4 | eth0~eth3 → 각 Leaf eth1 |
| Leaf-1 → PC1, PC2 | eth2, eth3 → Ethernet0 |
| Leaf-2 → PC3, PC4 | eth2, eth3 → Ethernet0 |
| Leaf-3 → PC5, PC6 | eth2, eth3 → Ethernet0 |
| Leaf-4 → PC7, PC8 | eth2, eth3 → Ethernet0 |

원본 프로젝트의 두 번째 Spine 이름은 `Spin-2`이다. 위 표에서는 가독성을 위해 Spine-2로 표기했으나, 원본 파일 및 CSV의 이름은 변경하지 않았다. 상세 연결 정보는 [link_mapping.csv](link_mapping.csv)를 참조한다.

## 5. 저장 파일 및 재현 방법

| 파일 | 설명 |
|---|---|
| [DCI_Leaf_Spine_MPO_v0.1.0.gns3project](../ver1/DCI_Leaf_Spine_MPO_v0.1.0.gns3project) | 사용자가 내보낸 GNS3 portable project 원본 |
| [DCI_Leaf_Spine_MPO_v0.2.0.gns3project](DCI_Leaf_Spine_MPO_v0.2.0.gns3project) | IPv4/BGP/ECMP 및 VPCS 설정이 보존된 기준 모델 |
| [topology.webp](topology.webp) | 사용자 PC의 실제 구축 화면 원본 |
| [link_mapping.csv](link_mapping.csv) | 원본 project.gns3에서 확인한 16개 연결의 포트 매핑 |
| [environment.json](environment.json) | 실행 환경 및 검증 상태 |

1. GNS3 2.2.61과 동일 버전의 GNS3 VM을 설치한다.
2. VMware에서 GNS3 VM을 실행하고 GNS3 GUI와 연결한다. 기존 환경에서는 vmrun 인식 문제를 피하기 위해 원격 서버 등록 방식을 사용했다.
3. GNS3에서 `File → Import portable project`로 위 프로젝트를 가져온다. Docker/VPCS를 실행할 수 있는 Linux 기반 GNS3 서버를 사용한다. 필요하면 프로젝트 가져오기 과정에서 실행 서버를 지정한다.
4. FRR Docker 이미지가 준비되지 않았다면 `gns3/frr:latest` 이미지를 설치한다. 이 태그는 가변적이므로 재현 실험 전 실제 버전과 digest를 확인한다.
5. 전체 장비를 실행하고 FRR 콘솔에서 `show version`, `show interface brief`를 확인한다.
6. v0.2.0 프로젝트에서 `show ip bgp summary`, Leaf-1의 `show ip route 10.1.4.0/30`, PC1의 `ping 10.1.4.2`를 실행해 재현 여부를 확인한다. FRR 시작 오류가 발생하면 해당 장비 Linux 콘솔에서 `/usr/lib/frr/frrinit.sh start` 후 `vtysh`로 진입한다. 재시작 후 실제 설정 유지 및 통신은 별도로 검증해야 한다.

원본 아카이브에는 `project.gns3`, FRR 설정 디렉터리 및 VPCS startup 파일이 포함되어 있다. 별도 베이스 이미지 파일은 포함되지 않는다. ZIP 무결성 검사와 저장된 장비/링크 구조 검사는 완료했으나 다른 PC에서 실제 import/start 재시험은 아직 수행하지 않았다.

v0.2.0 원본 프로젝트 SHA-256: `14d24fcabd7e8cc333f5ab7d85697aae8e954aaccf34ac983491bc9f7b23c3a9` (75,754 bytes; ZIP 검사 정상)

v0.1.0 원본 프로젝트 SHA-256: `395bc4d471c807de28c223083661dcf2c356f06a7e70b6d08f6b60d0f017556d`

## 6. 현재 연구 진행 상황

- [x] Windows GNS3 및 VMware 설치
- [x] GNS3 VM 부팅 및 원격 서버 연동
- [x] FRRouting 10.3 실행 및 eth0~eth7 확인
- [x] Spine 2대, Leaf 4대, VPCS 8대 배치
- [x] 16개 논리 링크 연결 및 화면 확인
- [x] Portable project 내보내기 및 아카이브 구조 검증
- [x] IPv4 및 eBGP 설정
- [x] Leaf-1의 대표 목적지 ECMP 2개 및 PC1 기준 전체 상대 서버 Ping 검증
- [ ] 전체 28개 서버 쌍 및 재시작 후 통신 재검증
- [ ] 개별 링크 / 트레이 / 패치패널 장애 시나리오 검증
- [ ] MPO 심수, 케이블 종류, 외경, 손실 및 트레이 수용량 연동
- [ ] SOCA-swap, DEAP GA, pymoo NSGA-II 연동 및 비교
- [ ] 4~8 Spine 이상 확장 및 반복 실험

v0.1.0은 기본 토폴로지 보존본이다. v0.2.0 원본에서 FRR 설정 6개 및 VPCS startup 설정 8개, IPv4 주소, BGP AS/neighbor, maximum-paths 2를 확인했다. 사용자 콘솔 증빙에서 BGP 8/8, Leaf-1 ECMP 2개, PC1의 40/40 ICMP 응답을 확인했다. 실제 처리량과 장애 복구 시간은 미검증이다.

## 7. 다음 연구 단계

| 단계 | 계획 | 검증 항목 |
|---|---|---|
| v0.2.0 (완료) | IPv4 / eBGP / ECMP 설정 | BGP 8/8, 대표 ECMP 2개, PC1 Ping 40/40 |
| v0.3.0 | 링크 및 공통 장애 시험 | 연결성, 패킷 손실, 복구 시간 |
| v0.4.0 | MPO 물리 모델 | 12F/24F/48F/96F, SMF/MMF/HCF 호환성, 길이·외경·수량 |
| v0.5.0 | 광학 및 트레이 제약 | 삽입손실, 링크 마진, 굽힘반경, 점유율 |
| v0.6.0 | 최적화 알고리즘 비교 | 기존 / SRLG / SOCA-swap / GA / NSGA-II |
| v0.7.0 | 대규모 확장 | 4~8 Spine 이상 및 반복 시험 |

이 폴더는 [상위 MPO 연구](../../)의 Windows/VMware 기반 실제 GNS3 실습 기록이다. 기존 연구의 Colab 분석 결과와 현재 로컬 실습 검증 상태를 구분한다.

## 8. 연구 한계

GNS3의 Ethernet 링크는 논리적 연결이다. 실제 400GbE/800GbE 광신호, MPO 삽입손실, 광섬유 감쇠 및 트레이 수용량은 직접 측정되지 않는다. 물리 특성은 별도 모델로 계산하고, 물리적 장애 그룹(SRLG)을 해당 논리 링크의 동시 장애로 변환하여 평가할 예정이다. 링크 용량 가정과 실제 측정 결과는 별도로 기록한다.

## 9. v0.2.0 정상 상태 검증 결과 (2026-12-02 KST)

- BGP: 두 Spine에서 각각 4개 세션 Established, 각 Leaf의 광고 경로 2개 수신. Leaf-4는 Spine별 6개 경로 수신. 서로 다른 캡처 시점에서 확인한 결과이다.
- ECMP: Leaf-1 → 10.1.4.0/30, next hop 10.0.1.1 (eth0), 10.0.2.1 (eth1), 각각 weight 1. 대표 목적지에 대한 라우팅 테이블 검증으로 실제 부하 분산 측정은 아니다.
- Ping: PC1에서 Gateway 및 다른 서버 7대로 각 5개 ICMP 요청, 총 40/40 응답 (표본 손실 0%). 서버 간 시험만 계산하면 35/35. 장애 없는 상태의 소규모 시험이며 모든 서버 쌍의 검증은 아니다.

| 목적지 | IPv4 | 평균 RTT (ms) | TTL | 응답 |
|---|---|---:|---:|---:|
| Gateway | 10.1.1.1 | 0.183 | 64 | 5/5 |
| PC2 | 10.1.1.6 | 0.445 | 63 | 5/5 |
| PC3 | 10.1.2.2 | 0.628 | 61 | 5/5 |
| PC4 | 10.1.2.6 | 0.556 | 61 | 5/5 |
| PC5 | 10.1.3.2 | 0.605 | 61 | 5/5 |
| PC6 | 10.1.3.6 | 0.676 | 61 | 5/5 |
| PC7 | 10.1.4.2 | 0.697 | 61 | 5/5 |
| PC8 | 10.1.4.6 | 0.573 | 61 | 5/5 |

RTT는 화면의 개별 응답시간 5개를 산술 평균한 값이다. 가상 네트워크 RTT로서 물리 광전송 지연, 실제 400GbE 용량 또는 광손실을 의미하지 않는다.

### 검증 화면 및 데이터

![Spine-1 BGP](images/v0.2.0/bgp_spine1.png)

![Spine-2 BGP](images/v0.2.0/bgp_spine2.png)

![Leaf-1 ECMP](images/v0.2.0/ecmp_leaf1.png)

![PC1 Ping 1](images/v0.2.0/ping_pc1_part1.png)

![PC1 Ping 2](images/v0.2.0/ping_pc1_part2.png)

추가 증빙: [Leaf-4 BGP](images/v0.2.0/bgp_leaf4.png). CSV: [BGP](bgp_validation.csv), [ECMP](ecmp_validation.csv), [Ping 원시값 및 요약](ping_results.csv), [IP 주소표](ip_address.csv). [변경 이력](../CHANGELOG.md).

### 다음 실험: v0.3.0

현재 기준 프로젝트를 보존하고 복제본에서 링크 하나를 차단한 후 연속 Ping 및 BGP/ECMP 경로의 변화를 기록한다. 복구 후 두 경로 복원까지 확인한다. GNS3 Suspend는 패킷 차단이며 물리 LOS와 동일하지 않을 수 있다. 시험 시점, 장애 감지 방식, 반복 횟수, 측정 간격을 기록한다. FRR 기동 실패 및 watchfrr 경고가 관찰되었으므로 재시작 검증도 선행한다.


[VMWARE 버전 비교 및 통합 현황](../readme.md) · [이전 버전 ver1](../ver1/readme.md)
