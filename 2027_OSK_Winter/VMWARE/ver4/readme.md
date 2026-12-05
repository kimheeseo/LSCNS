# Ver4 · MPO 물리 매핑 및 단일 SRLG 장애 검증 (v0.4.0-initial)

**2026-12-06 (KST) — 설계 및 Python 초기 검증 완료.**  
[Ver3 GNS3 실험](../ver3/readme.md) · [Colab 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/MPO_Physical_Mapping_Ver4.ipynb) · [기존 MPO 물리 연구](../../MPO_Research/README_KO.md)

## Ver4.1 후속 연구

[상세 물리 설계 및 포설 경로 모델링](detailed_design/README.md) — 가상 60×21 m 평면, 7개 구성 및 609개 단일 자원 장애 분석 완료. [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/detailed_design/MPO_Physical_Route_Ver4_1.ipynb) · [결과 ZIP](detailed_design/mpo_ver4_1_results.zip). 아래는 Ver4.0 초기 모델의 역사적 기록이며 결과와 가정은 그대로 보존한다.

## 1. 목적 및 범위

Ver3의 8개 논리 업링크를 실제 광모듈·광섬유·트렁크·공유 경로 설계 데이터에 매핑한다. 기존 MPO_Research A/B/C 설계를 재사용하며 기존 연구 파일을 변경하지 않는다. VMware 실험의 2 Spine, 4 Leaf, 8 VPCS에 맞추고 8개 업링크(400 Gb/s 명목)만 광케이블 BOM에 포함한다. 액세스 링크 8개는 광 BOM에 포함하지 않는다.

- A/B/C의 기존 광섬유 핀·경로·SRLG·BOM은 이전 연구의 **설계 가정**이며 실물 검증값이 아니다.
- 48F/96F 케이블은 복수 12F 뱅크를 하나의 케이블 외피에 수용하는 **개념 설계**이다. 고심수 단일 커넥터를 가정하지 않는다. 길이, 외경, 분기, 패널, 트레이, 제조사 제품 사양은 미정(TBD).
- 동일 위험 집합(SRLG) 단선은 포함된 업링크 전체의 실패를 가정하고 공통 Spine을 공유하는 Leaf 쌍을 도달 가능으로 정의한다. 실제 전송량·광손실·수렴시간은 이번 단계에서 측정하지 않는다.

## 2. 광섬유 매핑

| 설계 | 물리 트렁크 구성 | 논리 링크 그룹 |
|---|---|---|
| C12 | 8×12F 개별 | 각 S1L1…S2L4 |
| A24 | 4×24F 집중 | 각 Leaf의 S1, S2 링크를 동일 트렁크에 |
| B24 | 4×24F 분산 | 동일 Spine의 두 Leaf 링크를 동일 트렁크에 |
| A48 | 2×48F 집중 | H1: L1/L2 양 Spine; H2: L3/L4 양 Spine |
| B48 | 2×48F 분산 | H1: S1의 모든 Leaf; H2: S2의 모든 Leaf |
| X96 | 1×96F 전체 | 8개 업링크 모두 동일 트렁크 |

각 링크 12F 할당 중 Tx 4, Rx 4, 예비 4. 8×12=96F, 활성 64F, 예비 32F. DR4 양단 16개 광모듈. MPO-12 논리 위치 P1–P4 Tx, P9–P12 Rx, P5–P8 예비이며 양단 p→13−p 대응으로 지정. A/B/C는 기존 핀 배열을 검증하고, 고심수의 B1P1 등은 추상적 뱅크 번호이지 제품 핀 배열이 아니다.

VMware의 Spine-2 원명 Spin-2를 보존한다. 이전 MPO_Research의 10.1.i.0/30·10.2.i.0/30 업링크 IP와 VMware의 10.0.s.x/30은 서로 다르므로 **스위치 번호+인터페이스로 조인**하고 두 주소를 별도 열에 기록했다.

## 3. 결과

| 케이블 모델 | 수량 | 트렁크 길이 가정 | 단일 케이블 단선 최악 연결률 | 전체 매핑 자원 단선 최악 연결률 |
|---|---:|---:|---:|---:|
| C12 | 8 | 460 m | 100% | 16.67% |
| A24 | 4 | 230 m | 50% | 16.67% |
| B24 | 4 | 230 m | 100% | 16.67% |
| A48 | 2 | TBD | 16.67% | 미평가 (케이블만) |
| B48 | 2 | TBD | 100% | 미평가 (케이블만) |
| X96 | 1 | TBD | 0% | 미평가 (케이블만) |

A24/B24의 트렁크 길이 230 m 외 별도 분기선 총 48 leg-m. C12는 직결이라 별도 분기선 없음. 두 길이는 기존 가상의 동일 포설 환경에 대한 입력값이며 실측값이 아니다.

![단일 자원 장애 비교](results/physical_cut_comparison.svg)

**중요한 연구 결과:** B24는 개별 24F 케이블 단선에서 연결성 100%를 유지하지만 공유 WEST / TRAY-W / PP-SW / PP-LW 장애는 S1L1·S1L2·S2L1·S2L2 네 링크를 함께 단절하여 16.67%로 감소한다. C12 역시 TRAY-W 공유 때문에 같은 최악값이 발생한다. 따라서 케이블 내부 할당만 아니라 **케이블이 공유하는 물리 경로까지 분리**해야 한다. 동일 링크집합을 가진 자원은 별개 반사실적 시나리오로만 계산했으며 실제 독립 확률 사건으로 합산하지 않는다.

## 4. 검증

- 실제 VMware 포트/IP 8개, 6개 구성별 8 링크 모두 일치.
- 트렁크 21본(서로 다른 6개 설계 합계), 포트 매핑 48행, 광섬유 매핑 576행.
- 각 구성당 96F/64활성/32예비; 케이블 양단 위치 유일성, Tx/Rx 레인, 12F 뱅크별 할당 및 기존 SRLG 독립 목록 비교 통과.
- 63개 단일 물리 자원 장애 평가 (C12 18, A24/B24 각 20, A48/B48 각 2, X96 1); Ver3 T1–T6 관측 연결성이 각 케이블 장애 예측과 6/6 일치. 이 외 사건은 모델 계산값이지 신규 GNS3 시험값이 아니다.
- Python 및 Colab 노트북 코드 셀을 로컬 실행 검증했다. 연구원이 제공한 Colab 결과 ZIP의 무결성 검사 및 CSV 8개 바이트 단위 대조를 완료했다. SVG는 원본 ZIP에 함께 보존하며, 별도 실물/GNS3 신규 검증은 아니다.

## 5. 파일 및 실행

### 연구원 Colab 실행 결과 (2026-12-06 KST)

- [원본 결과 ZIP](mpo_ver4_results.zip) — 9개 파일(CSV 8개, SVG 1개), CRC 통과, 기존 저장 CSV 8개 모두 바이트 단위 일치.
- SHA-256: `3f9806a9bd8d209e87dca7a6e9c889ec31eef44738299c6f638d9590c6c886bd`.
- [Colab 실행 링크](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/MPO_Physical_Mapping_Ver4.ipynb).

[Colab 노트북](MPO_Physical_Mapping_Ver4.ipynb) — 런타임 → 모두 실행. 입력 CSV 스냅샷을 내장하고 결과가 results/에 저장되며 마지막 셀에서 ZIP 다운로드. 로컬에서는 matplotlib 설치 후 이 폴더에서 `python physical_mapping.py` 실행.

| 파일 | 내용 |
|---|---|
| [코드](physical_mapping.py) | 물리 매핑, SRLG 검사, 장애 분석, 그래프 |
| [입력 스냅샷](inputs/) | 원본 CSV 8개(아래 출처) |
| [VMware 링크](results/vmware_uplinks.csv) | 포트/IP 대응 8개 |
| [트렁크](results/trunk_mapping.csv) | 21본 구성별 할당 |
| [포트](results/port_mapping.csv) · [심선](results/fiber_mapping.csv) | 물리-논리 링크 및 광섬유 위치 |
| [BOM](results/bom_comparison.csv) | 6개 구성 × 11 항목, 미정값 분리 |
| [SRLG 장애](results/resource_failures.csv) · [요약](results/configuration_summary.csv) | 실패 자원별 잔존 명목용량, 연결률 |
| [GNS3 교차검증](results/gns3_crosscheck.csv) | T1–T6 예측·실측 일치 |

입력 출처: 저장소 커밋 a9e15bb8b168aafc9dec30a895533fed8f725e20의 [MPO_Research/optical_cabling](../../MPO_Research/optical_cabling/) (port_mapping, trunks, fiber_mapping, route_segments, srlg_mapping, bom), [VMWARE/ver2](../ver2/) (link_mapping, ip_address). 원본 데이터는 변경하지 않았다.

## 6. 다음 작업

- 고심수 복합 트렁크 개념 분기·극성·거리, 경로 및 패널 배정은 [Ver4.1](detailed_design/README.md)에서 모델링 완료. 실제 부품 호환성 및 현장 설치 검증은 남아 있다.
- 트레이 단면 점유율, 최소 굽힘반경, 커넥터/융착/섬유 삽입손실과 광손실 예산(Ver5).
- 동일 물리 제약 하에서 케이블 그룹과 경로를 공동 최적화하는 알고리즘 및 기존 방식 비교(Ver6).
- RIB/ECMP와 대표 Leaf 쌍 연결성 검증은 GNS3 기록에 근거. 실제 광손실 계측·물리 프로토타입, 제약 기반 최적화, 반복 및 수렴시간 측정은 남아 있다.
