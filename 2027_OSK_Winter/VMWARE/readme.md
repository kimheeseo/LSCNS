# GNS3 / VMware 기반 Leaf-Spine 데이터센터 연구

**최신 연구 버전:** v0.4.1 (Ver4 상세 포설 모델) · **정리일:** 2026-12-06 (KST)  
**현재 상태:** Ver1/2 정상 상태 검증 및 Ver3 TEST 1–6 장애 시나리오 수행 및 TEST 6 전체 BGP/ECMP/Ping 복구 완료. TEST 1 전 쌍 및 107개 장애 조합 전수 계산 완료; 연구원 Colab 결과 확인 및 Ver4 초기 물리 매핑 및 연구원 제공 Colab 결과 ZIP 검증 완료; Ver4.1의 가상 상세 포설 7개 구성, 609개 자원 단선 분석 및 Colab 코드 셀 재현 검증 완료; 반복·실물 검증은 보강 예정.

## 1. 연구 목적

MPO 광케이블의 심수·종류·집적도·물리 경로가 데이터센터의 케이블 수량/길이, 트레이 점유율, 광손실 및 네트워크 신뢰성에 미치는 영향을 분석한다. GNS3의 논리 링크와 별도 Python 물리 모델을 연결하여 집중형, SRLG 분산형, SOCA-swap, GA, NSGA-II를 비교하는 것이 목표이다. 이 디렉터리는 [상위 MPO 연구](../)의 로컬 Windows/VMware 실습 기록이며 기존 Colab 분석과 구별한다.

## 2. 버전별 자료

| 버전 | 연구 단계 | 상세 자료 | 프로젝트 원본 |
|---|---|---|---|
| **ver1 (v0.1.0)** | GNS3 환경 및 기본 토폴로지 구축 | [ver1 README](ver1/readme.md) | [프로젝트](ver1/DCI_Leaf_Spine_MPO_v0.1.0.gns3project) |
| **ver2 (v0.2.0)** | IPv4, eBGP, ECMP 및 정상 통신 검증 | [ver2 README](ver2/readme.md) | [프로젝트](ver2/DCI_Leaf_Spine_MPO_v0.2.0.gns3project) |
| **ver3 (v0.3.0-test6)** | 12F 단일 / 24F·48F 집중형·분산형 / 96F 전체 단선 및 복구 검증 | [ver3 README](ver3/readme.md) | [TEST 6 프로젝트](ver3/v0.3.0-test6.gns3project) · [TEST 3 보존본](ver3/v0.3.0-test3.gns3project) |
| **ver4 (v0.4.0 / v0.4.1)** | MPO 물리–논리 매핑, BOM, 상세 포설 및 단일 SRLG 분석 | [ver4 README](ver4/readme.md) | [초기 Colab](ver4/MPO_Physical_Mapping_Ver4.ipynb) · [상세 포설](ver4/detailed_design/README.md) |

[전체 변경 이력](CHANGELOG.md)

### 연구원 Colab 노트북 및 결과 ZIP

| 구분 | 노트북 | 결과 ZIP |
|---|---|---|
| Ver3 · 전수 107개 조합 | [실행본](ver3/exhaustive/MPO_exhaustive_107_executed.ipynb) · [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver3/exhaustive/MPO_exhaustive_107_executed.ipynb) | [mpo_107_results.zip](ver3/exhaustive/mpo_107_results.zip) |
| Ver4 · 물리 매핑 | [노트북](ver4/MPO_Physical_Mapping_Ver4.ipynb) · [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/MPO_Physical_Mapping_Ver4.ipynb) | [mpo_ver4_results.zip](ver4/mpo_ver4_results.zip) |
| Ver4.1 · 상세 포설 | [노트북](ver4/detailed_design/MPO_Physical_Route_Ver4_1.ipynb) · [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/detailed_design/MPO_Physical_Route_Ver4_1.ipynb) | [결과 ZIP](ver4/detailed_design/mpo_ver4_1_results.zip) |
| 기존 STEP 7/8 알고리즘 연구 (VMWARE Ver6 참고) | [연구원 실행본](../MPO_Research/colab/MPO_GNS3_Algorithm_Comparison_executed.ipynb) · [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison_executed.ipynb) | 별도 알고리즘 결과 ZIP 미첨부 |

기존 STEP 7/8과 VMWARE 버전은 서로 별도 실험으로 관리한다.

## 3. 공통 실험 환경 및 토폴로지

![실제 GNS3 Leaf-Spine 구성](ver1/topology.webp)

| 항목 | 값 |
|---|---|
| 호스트 / 가상화 | Windows 64-bit / VMware Workstation |
| GNS3 GUI / Server | 2.2.61 / 2.2.61 |
| GNS3 VM / QEMU | 0.21.0 / 10.2.1 |
| FRRouting | 10.3 (콘솔 관측) |
| Docker 이미지 | gns3/frr:latest (digest 미고정) |
| Spine / Leaf / VPCS | 2 / 4 / 8 |
| 전체 장비 / 논리 링크 | 14 / 16 |
| Spine–Leaf / Leaf–VPCS 링크 | 8 / 8 |

모든 Leaf가 두 Spine과 연결되며 VPCS는 Leaf마다 2대씩 단일 접속한다. 프로젝트 내 두 번째 Spine의 원본 명칭 Spin-2는 유지한다. [포트 연결표](ver2/link_mapping.csv), [실험 환경](ver2/environment.json).

## 4. ver1 → ver2 비교

| 검증 항목 | ver1 | ver2 |
|---|---|---|
| 기본 토폴로지 | 완료 | 유지 |
| IPv4 / AS / BGP 설정 | 미설정 | 저장 확인 |
| BGP 세션 | 미검증 | 8/8 Established 관측 |
| ECMP | 미검증 | Leaf-1 대표 목적지 next hop 2개 |
| FRR / VPCS 설정 파일 | 기본 상태 | 6 / 8개 보존 |
| PC1 기준 Ping | 미검증 | Gateway 포함 40/40 응답 |
| 패킷 손실률 | 미검증 | 관측 0% |
| 프로젝트 크기 | 45,097 bytes | 75,754 bytes |
| 장애 / 재시작 검증 | 미수행 | 미수행 |
| MPO 광학·물리 모델 연동 | 미수행 | 미수행 |

### ver2 주요 검증 결과

| 목적지 | IPv4 | 평균 RTT (ms) | 응답 |
|---|---|---:|---:|
| Gateway | 10.1.1.1 | 0.183 | 5/5 |
| PC2 | 10.1.1.6 | 0.445 | 5/5 |
| PC3 | 10.1.2.2 | 0.628 | 5/5 |
| PC4 | 10.1.2.6 | 0.556 | 5/5 |
| PC5 | 10.1.3.2 | 0.605 | 5/5 |
| PC6 | 10.1.3.6 | 0.676 | 5/5 |
| PC7 | 10.1.4.2 | 0.697 | 5/5 |
| PC8 | 10.1.4.6 | 0.573 | 5/5 |

서버 간 시험만 계산하면 35/35 응답이다. BGP 캡처는 서로 다른 시점이며 ECMP는 라우팅 테이블의 대표 목적지(10.1.4.0/30)에 대한 확인이다.

![Leaf-1 ECMP 검증 화면](ver2/images/v0.2.0/ecmp_leaf1.png)

상세 자료: [IP 주소](ver2/ip_address.csv) · [BGP](ver2/bgp_validation.csv) · [ECMP](ver2/ecmp_validation.csv) · [Ping 원시값](ver2/ping_results.csv) · [시험 화면](ver2/images/v0.2.0/).

## 5. Ver3 주요 결과 (TEST 1–6)

| 시험 | 차단 uplink | 잔존 uplink | 잔존 명목용량 | 대표 Leaf 쌍 도달 가능성 |
|---|---:|---:|---:|---:|
| 12F 단일 | 1 | 7/8 | 87.5% | 100% (6/6 실측) |
| 24F Leaf 집중형 | 2 | 6/8 | 75% | 50% (3/6 실측) |
| 24F Leaf 분산형 | 2 | 6/8 | 75% | 100% (6/6 실측) |
| 48F Leaf 집중형 (TEST 4) | 4 | 4/8 | 50% | 16.67% (1/6 실측) |
| 48F 분산형 (TEST 5) | 4 | 4/8 | 50% | 100% (6/6 실측) |
| 96F 전체 (TEST 6) | 8 | 0/8 | 0% | 0% (0/6 실측) |

![24F 집중형 실제 장애 화면](ver3/images/test2_concentrated.webp)

![24F 분산형 실제 장애 화면](ver3/images/test3_distributed.webp)

![Leaf 쌍 연결성 비교](ver3/images/reachability_comparison.svg)

![48F 집중형 실제 장애 화면](ver3/images/test4_concentrated.webp)

TEST 4: Leaf-1/2의 양쪽 Spine 업링크 4개 Suspend. 5개 Leaf 쌍 불통, L3–L4만 3/5 응답 및 재시험 5/5 (평균 RTT 1.4424 ms). Leaf-1/2 BGP/ECMP 복구 확인. [TEST 4 상세 결과 보고서](ver3/test4_report.md).

![48F 분산형 실제 장애 화면](ver3/images/test5_distributed.webp)

TEST 5: 동일 50% 잔존 명목용량에서 6/6 연결 유지(100%), 최초 26/30 Ping 응답, 두 쌍 재시험 10/10, 전체 BGP 8/8 복구 및 Leaf-1 ECMP 확인. TEST 4 대비 연결 유지율 6배(+83.33%p). [TEST 5 상세 결과 보고서](ver3/test5_report.md).

![96F 전체 장애 실제 화면](ver3/images/test6_all_uplinks.webp)

TEST 6: 8개 업링크 전체 Suspend, BGP 8→0→8, 전체 Leaf ECMP 복원. 장애 중 Leaf 쌍 0/30 및 동일 Leaf 내부 20/20, 복구 후 6쌍 30/30 (평균 RTT 1.5286 ms). [TEST 6 상세 결과 보고서](ver3/test6_report.md).

TEST 1 보강: 장애 상태 6쌍 30/30, 평균 RTT 1.7408 ms, Leaf-1 ECMP 복구. [상세](ver3/test1_retest_report.md). 107개 시나리오의 [Colab 전수 분석](ver3/exhaustive/README.md) 완료.

TEST 3 최종 재시험 30/30, 평균 RTT 1.3255 ms. 중간에 VPCS 통신 장애 및 watchfrr 경고가 관측되었고 VPCS 복구 후 재시험하였다. 명목 용량은 링크 수 기반 가정이며 실제 400GbE 처리량이나 광학 성능을 측정하지 않았다. 정확한 장애 수렴 시간도 미측정이다.

상세 자료: [ver3 README](ver3/readme.md) · [실험 결과](ver3/ping_results.csv) · [장애 시나리오](ver3/failure_scenarios.csv) · [장애 복구](ver3/troubleshooting.md).

## 6. 폴더 구성 및 재현

```text
VMWARE/
├── readme.md
├── CHANGELOG.md
├── ver1/
│   ├── readme.md
│   ├── DCI_Leaf_Spine_MPO_v0.1.0.gns3project
│   ├── environment.json
│   ├── link_mapping.csv
│   └── topology.webp
├── ver2/
    ├── readme.md
    ├── DCI_Leaf_Spine_MPO_v0.2.0.gns3project
    ├── environment.json
    ├── topology.webp
    ├── link_mapping.csv
    ├── ip_address.csv
    ├── bgp_validation.csv
    ├── ecmp_validation.csv
    ├── ping_results.csv
    └── images/v0.2.0/
└── ver3/
    ├── readme.md
    ├── v0.3.0-test3.gns3project
    ├── v0.3.0-test6.gns3project
    ├── environment.json
    ├── failure_scenarios.csv
    ├── ping_results.csv
    ├── bgp_validation.csv
    ├── connectivity_matrix.csv
    ├── troubleshooting.md
    ├── test4_report.md
    ├── test5_report.md
    ├── test6_report.md
    └── images/
```

GNS3에서 File → Import portable project로 원하는 버전을 불러온다. 동일한 GNS3 VM 및 FRR 이미지가 필요하며, 실행 절차와 기동 오류 복구 방법은 각 버전 README에 기록한다. ver1은 초기 보존본, ver2는 이후 장애 시험의 기준 모델로 사용한다. Ver1·Ver2는 기존 상태 그대로 유지하며 Ver3는 TEST 3 및 TEST 6 첨부 프로젝트 원본 바이너리를 각각 보존한다. TEST 6의 ZIP/설정 정적 검증 완료; 실제 재가져오기 및 재실행은 후속 과제이다.

## 7. 다음 연구 단계

| 버전 | 계획 | 상태 |
|---|---|---|
| v0.1.0 | 토폴로지 구축 | 완료 |
| v0.2.0 | IPv4/BGP/ECMP/PC1 통신 | 완료 (범위 제한) |
| v0.3.0 | 재시작 재현, 단일 링크 및 공통 장애 | TEST 1–6 대표 전 쌍 및 전수 계산 완료, 반복·재현 검증 예정 |
| v0.4.0 | MPO 심수 및 종류, 케이블 수량/길이 | 초기 모델 및 Colab 결과 CSV 재현 확인 |
| v0.4.1 | 상세 물리 설계 및 포설 경로 | 가상 모델 7개·609 자원 장애 계산 완료; 제품/현장 검증 예정 ([보고서](ver4/detailed_design/README.md)) |
| v0.5.0 | 광손실, 트레이 수용량, 굽힘반경 | 예정 |
| v0.6.0 | SOCA-swap / GA / NSGA-II 비교 | 예정 |
| v0.7.0 | 대규모 데이터센터 및 반복 실험 | 예정 |

## 8. 연구 한계

GNS3는 논리 네트워크 에뮬레이션이다. RTT는 가상 환경 관측값으로 실제 400GbE 광전송 지연이나 처리량을 나타내지 않는다. 전체 28개 서버 쌍, 프로젝트 재가져오기 및 반복 재현, 정확한 장애 복구 시간, 실제 광학 특성은 아직 검증하지 않았다. Ver3는 지정된 SRLG 시나리오를 수동 Suspend로 매핑한 기초 시험이다. VPCS 추가 장애와 watchfrr 경고의 근본 원인은 미확인이다.
