# GNS3 / VMware 기반 Leaf-Spine 데이터센터 연구

**버전:** v0.1.0 · **업데이트:** 2026-12-02 (KST)  
**현재 단계:** Baseline topology 구축 및 프로젝트 내보내기 완료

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
| [DCI_Leaf_Spine_MPO_v0.1.0.gns3project](DCI_Leaf_Spine_MPO_v0.1.0.gns3project) | 사용자가 내보낸 GNS3 portable project 원본 |
| [topology.webp](topology.webp) | 사용자 PC의 실제 구축 화면 원본 |
| [link_mapping.csv](link_mapping.csv) | 원본 project.gns3에서 확인한 16개 연결의 포트 매핑 |
| [environment.json](environment.json) | 실행 환경 및 검증 상태 |

1. GNS3 2.2.61과 동일 버전의 GNS3 VM을 설치한다.
2. VMware에서 GNS3 VM을 실행하고 GNS3 GUI와 연결한다. 기존 환경에서는 vmrun 인식 문제를 피하기 위해 원격 서버 등록 방식을 사용했다.
3. GNS3에서 `File → Import portable project`로 위 프로젝트를 가져온다. Docker/VPCS를 실행할 수 있는 Linux 기반 GNS3 서버를 사용한다. 필요하면 프로젝트 가져오기 과정에서 실행 서버를 지정한다.
4. FRR Docker 이미지가 준비되지 않았다면 `gns3/frr:latest` 이미지를 설치한다. 이 태그는 가변적이므로 재현 실험 전 실제 버전과 digest를 확인한다.
5. 전체 장비를 실행하고 FRR 콘솔에서 `show version`, `show interface brief`를 확인한다.
6. 다음 단계에서는 IPv4, eBGP 및 ECMP를 설정하고 서버 간 Ping을 검증한다.

원본 아카이브에는 `project.gns3`, FRR 설정 디렉터리 및 VPCS startup 파일이 포함되어 있다. 별도 베이스 이미지 파일은 포함되지 않는다. ZIP 무결성 검사와 저장된 장비/링크 구조 검사는 완료했으나 다른 PC에서 실제 import/start 재시험은 아직 수행하지 않았다.

원본 프로젝트 SHA-256: `395bc4d471c807de28c223083661dcf2c356f06a7e70b6d08f6b60d0f017556d`

## 6. 현재 연구 진행 상황

- [x] Windows GNS3 및 VMware 설치
- [x] GNS3 VM 부팅 및 원격 서버 연동
- [x] FRRouting 10.3 실행 및 eth0~eth7 확인
- [x] Spine 2대, Leaf 4대, VPCS 8대 배치
- [x] 16개 논리 링크 연결 및 화면 확인
- [x] Portable project 내보내기 및 아카이브 구조 검증
- [ ] IPv4 및 eBGP 설정
- [ ] ECMP 동작 및 서버 간 Ping 검증
- [ ] 개별 링크 / 트레이 / 패치패널 장애 시나리오 검증
- [ ] MPO 심수, 케이블 종류, 외경, 손실 및 트레이 수용량 연동
- [ ] SOCA-swap, DEAP GA, pymoo NSGA-II 연동 및 비교
- [ ] 4~8 Spine 이상 확장 및 반복 실험

현재 원본 FRR의 frr.conf는 기본 로그 설정 상태이고, VPCS startup 파일에는 PC 이름만 설정되어 있다. 저장된 IPv4/BGP/ECMP 설정은 확인되지 않았다. 실측 처리량, 패킷 손실률 및 복구 시간은 미검증이다.

## 7. 다음 연구 단계

| 단계 | 계획 | 검증 항목 |
|---|---|---|
| v0.2.0 | IPv4 / eBGP / ECMP 설정 | BGP Established, 경로 2개, PC 간 Ping |
| v0.3.0 | 링크 및 공통 장애 시험 | 연결성, 패킷 손실, 복구 시간 |
| v0.4.0 | MPO 물리 모델 | 12F/24F/48F/96F, SMF/MMF/HCF 호환성, 길이·외경·수량 |
| v0.5.0 | 광학 및 트레이 제약 | 삽입손실, 링크 마진, 굽힘반경, 점유율 |
| v0.6.0 | 최적화 알고리즘 비교 | 기존 / SRLG / SOCA-swap / GA / NSGA-II |
| v0.7.0 | 대규모 확장 | 4~8 Spine 이상 및 반복 시험 |

이 폴더는 [상위 MPO 연구](../../)의 Windows/VMware 기반 실제 GNS3 실습 기록이다. 기존 연구의 Colab 분석 결과와 현재 로컬 실습 검증 상태를 구분한다.

## 8. 연구 한계

GNS3의 Ethernet 링크는 논리적 연결이다. 실제 400GbE/800GbE 광신호, MPO 삽입손실, 광섬유 감쇠 및 트레이 수용량은 직접 측정되지 않는다. 물리 특성은 별도 모델로 계산하고, 물리적 장애 그룹(SRLG)을 해당 논리 링크의 동시 장애로 변환하여 평가할 예정이다. 링크 용량 가정과 실제 측정 결과는 별도로 기록한다.


[VMWARE 버전 비교 및 통합 현황](../readme.md) · [다음 버전 ver2](../ver2/readme.md)
