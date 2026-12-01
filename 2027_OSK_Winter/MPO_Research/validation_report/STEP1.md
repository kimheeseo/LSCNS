# STEP 1 검증 보고서 · v0.1.1

2026-11-29 KST · 400GbE Leaf–Spine 광케이블 배치 및 장애 복원력 연구

## 1. 구현 범위

Spine 2대, Leaf 4대, 호스트 4대, GNS3 총 12링크(광 업링크 8개와 액세스 4개). 연구 모델의 업링크는 8 × 400 Gb/s로 정격 합계 3.2 Tb/s입니다. FRRouting 설정에는 eBGP와 ECMP 최대 2경로가 포함됩니다. A/B는 24심 트렁크 4본, C는 12심 직결 케이블 8본으로 구현했습니다. 논리·물리 뷰, 케이블별 색상, 포트와 광섬유 위치, 공유 트레이·패널 단절 및 공통 Spine을 통한 정상·대체 경로를 표시합니다.

## 2. 결과물

- [GNS3 프로젝트](../gns3/MPO-400G-SRLG-Lab.gns3), [API 자동 생성](../lab.py), [설정 10개](../configs/).
- [포트](../optical_cabling/port_mapping.csv), [심선](../optical_cabling/fiber_mapping.csv), [트렁크](../optical_cabling/trunks.csv), [구간](../optical_cabling/route_segments.csv), [SRLG](../optical_cabling/srlg_mapping.csv), [BOM](../optical_cabling/bom.csv), [조립·극성 설계](../optical_cabling/DESIGN_KO.md).
- [브라우저 시각화](../index.html), [설치 및 실행](../README_KO.md), [선행연구](../references/STEP1.md), [CHANGELOG](../CHANGELOG.md).

## 3. 실행 및 검증

| 검증 | 결과 | 통과 기준과 관측 |
|---|---|---|
| 논리 토폴로지 및 포트 | PASS | 10노드·12링크, 포트 중복 0, 광 8링크 × 400 Gb/s |
| A/B/C 포트 및 극성 데이터 | PASS | Case별 링크 누락·중복 0, Tx→Rx 양방향 4레인, A/B 트렁크별 활성 16심·미사용 8심 |
| 공유 물리 자원 | PASS | 서쪽 트레이와 공통 구간의 링크 집합이 일치하고, A/B의 PP-SW/PP-LW도 동일 링크 4개에 영향을 줌 |
| 단위·HTTP 통합 테스트 | PASS | 7/7. HTTP 모의 GNS3에서 프로젝트·노드·링크 생성 및 중단 시 상태 보존 검증 |
| 시각화 로직 | PASS | Node.js 모의 DOM에서 정상·A/B 트렁크·공통 트레이·C 개별 케이블 선택 및 경로·심선 개수 확인 |
| 공식 GNS3 스키마 | PASS | GNS3 v2.2.55 토폴로지·노드·링크·Docker·VPCS JSON 스키마 검증 |
| 기존 A/B 이론 회귀 | PASS | 제공된 v0.1.0 이론 결과 38/38행 전체 수치 일치, 장비 설정 10/10개 바이트 일치 |
| 실제 GNS3 프로젝트 열기·노드 기동 | NOT RUN | 검증 환경에 GNS3 서버·Docker·VPCS가 없음. 실제 서버에서 프로젝트 열기, 10개 노드 기동, 12링크 확인 필요 |
| BGP, ECMP, Ping 및 패킷 계측 | NOT RUN | Step 2에서 8개 eBGP 세션, ECMP FIB next hop, 서버 간 6개 조합 및 실제 트래픽 검증 |
| 광부품 조립·채널 손실·물리 400GbE 시험 | UNVERIFIED | 사용 부품·팬아웃 조립 극성, 실제 경로 및 광 링크 버짓 검증 필요 |

실행 환경은 Debian 13.7 x86_64, Python 3.12.14입니다. 스키마 교차검증에 jsonschema 4.26.0을 사용했습니다. GNS3 목표 버전은 2.2.55이며 FRR 이미지의 실제 버전과 digest는 실행 환경에서 기록합니다. 계산은 결정론적이며 난수 입력은 없습니다.

```bash
python3 lab.py theory
python3 lab.py project
python3 -m unittest discover -s tests -v
node --check visualization/view.js
```

## 4. 이론값 대비 오차

| 단일 트렁크 장애 | 기대 A | 계산 A | 기대 B | 계산 B |
|---|---:|---:|---:|---:|
| 잔여 업링크 합계 | 2.4 Tb/s | 2.4 Tb/s | 2.4 Tb/s | 2.4 Tb/s |
| 가장 작은 Leaf 잔여 업링크 | 0 Gb/s | 0 Gb/s | 400 Gb/s | 400 Gb/s |
| 고립 Leaf 수 | 1 | 1 | 0 | 0 |
| 공통 Spine이 있는 서버 쌍 | 3/6 | 3/6 | 6/6 | 6/6 |
| 서버 쌍 연결 유지율 | 50% | 50% | 100% | 100% |

A/B 총 8건의 단일 트렁크 장애에서 기대값과 절대 오차 0입니다. C의 단일 케이블 단선에서는 7개 업링크(정격 2.8 Tb/s)가 남고 6쌍이 연결됩니다. 공유 서쪽 구간 장애에서는 A/B/C 모두 4개 업링크(정격 1.6 Tb/s)와 1쌍이 남습니다. 이 결과는 [배선 모델](../optical_cabling/model.json)과 [이론 CSV](../data/theoretical/step1_checks.csv)를 사용한 Analytical Result입니다. 정격 합계는 각 링크 용량의 단순 합입니다. 종단 간 실측 처리량은 트래픽 행렬, ECMP, 혼잡 및 에뮬레이션 자원에 따라 달라집니다.

## 5. 기존 코드와 호환성

원본 `MPO_400G_GNS3_Lab_v0.1.0.zip` SHA-256은 `cdfa544c5fe0fb04e5ffb5e31df1d6f61f05fee26a2515c9ce34f6aab7c177ec`입니다. 장비명, AS·IP, 포트 번호, A/B 배치, 장비 설정, 생성 API 호출 방식 및 `build`·`computes` 사용법을 유지했습니다. `theory`의 CSV 경로는 `data/theoretical/step1_checks.csv`이며 A/B 수치와 시나리오 키를 유지합니다. 이전 ZIP의 `fault`·`restore` 명령과 같은 실시간 장애 주입은 Step 3 검증 범위입니다. 신규 상태에는 프로젝트 생성 진행 상태와 버전 메타데이터가 들어갑니다.

## 6. 미구현 및 후속 단계

Case D의 최적화는 Step 6, GNS3 장애 주입·복구와 광 링크 버짓은 Step 3, 측정·통계 분석은 Step 4입니다. Step 1 장애 선택은 브라우저에서 물리 자원에 속한 링크를 제거하는 이론 미리보기입니다.

## 7. 가정과 분석 한계

포설 모델은 가상의 트레이·패널 배치입니다. 외경, 패널-장비 분기 길이, 공유 구간은 후속 현장 입력으로 검증할 대상입니다. 그래프 연결 가능성과 공통 Spine 2홉 경로를 CSV에 각각 기록합니다. 다중 장애에서 두 값은 달라질 수 있습니다. A/B 비교는 같은 수량과 모델 경로를 적용하고 C는 케이블과 길이 구성이 다르므로 별도로 해석합니다.

## 8. GitHub 대상

[LSCNS main / 2027_OSK_Winter/MPO_Research](https://github.com/kimheeseo/LSCNS/tree/main/2027_OSK_Winter/MPO_Research) · [공개 시각화 주소](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/). 업로드 커밋 및 GitHub Pages 확인 결과는 단계별 채팅 보고에 기록합니다.

## 9. Step 2 계획

승인 후 실제 GNS3 서버를 준비하고 장비 구동, BGP 세션, 라우팅 테이블과 FIB, 다중 흐름 ECMP, 서버 Ping·Traceroute 및 PCAP을 측정합니다. VPCS의 진단 기능과 별도로 iperf3 등 트래픽 발생기에는 Linux 호스트를 사용해 실제 제공 기능과 워크로드 추상화를 기록합니다.
