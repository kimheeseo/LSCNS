# 400GbE Leaf–Spine 광케이블 연구 · 설치 및 실행

Spine 2대, Leaf 4대, 서버 역할 VPCS 4대를 연결합니다. Leaf–Spine 8개 링크의 정격 합계는 3.2 Tb/s입니다. 서버 접속 링크 4개는 GNS3 토폴로지에 포함하며, 이 업링크 합계와 DR4 광케이블 BOM에서는 제외합니다. A/B/C가 하나의 논리 프로젝트를 공유하며 물리 자원 배치는 CSV와 시각화 페이지에서 선택합니다.

## 1. 로컬 준비

- Python 3.10 이상. Step 1 실행에는 표준 라이브러리만 사용합니다.
- GNS3 2.2.55 GUI·서버, Docker 사용 가능 Compute, VPCS. Windows/macOS에서는 Docker와 VPCS가 설치된 GNS3 VM을 사용합니다.
- 기존 연구실과 같은 FRR 이미지 기본값은 `gns3/frr:latest`입니다. 엔진이 동작하는 Compute에서 Docker 이미지 태그 또는 digest를 확인해 기록합니다. `vtysh`, zebra, bgpd가 제공되는 태그를 사용합니다. 이미지 메타데이터나 FRR 실구동 버전은 이번 환경에서 확인하지 못했습니다.

```bash
cd 2027_OSK_Winter/MPO_Research
python3 lab.py theory
python3 -m unittest discover -s tests -v
```

## 2. GNS3 프로젝트 만들기

**기존 프로젝트 파일로 열기.** Compute가 `local`이면 GNS3에서 [MPO-400G-SRLG-Lab.gns3](gns3/MPO-400G-SRLG-Lab.gns3)를 엽니다. GNS3 VM을 사용할 경우 프로젝트를 다시 만들어 엽니다.

```bash
python3 lab.py project --compute vm --name MPO-400G-SRLG-Lab-VM --output gns3/MPO-400G-SRLG-Lab-VM.gns3
```

**GNS3 API로 생성.** GNS3 서버를 시작한 후 아래 명령으로 Compute ID를 찾고 선택합니다. 인증이 활성화되어 있으면 실행 셸에서 `GNS3_USER`, `GNS3_PASSWORD`를 설정합니다. API 방식은 새 서버 프로젝트와 ID 매핑 파일을 생성합니다.

```bash
python3 lab.py --server http://127.0.0.1:3080 computes
python3 lab.py --server http://127.0.0.1:3080 --state lab_state_step1.json build --compute local
```

`--compute local`은 첫 명령에서 확인된 ID로 바꿀 수 있습니다. `--image gns3/frr:latest` 대신 Compute에서 확인한 고정 태그 또는 digest를 지정할 수 있습니다. 생성 중 오류가 나면 상태 파일의 `status`, `project_id`, `nodes`, `links`에서 서버에 남은 프로젝트와 생성 범위를 확인합니다. 기존 상태 파일을 덮어쓰지 않습니다. 새 프로젝트가 필요하면 기존 프로젝트와 구별되는 이름과 상태 파일 경로를 사용합니다.

## 3. 장비 설정 불러오기

1. GNS3 GUI에서 프로젝트를 열고 각 노드를 시작합니다. Spine/Leaf에서는 Docker 콘솔을 열고 셸에서 `vtysh`로 들어갑니다.
2. 장비명에 맞는 [설정 파일](configs/)을 콘솔에 붙여넣습니다. 설정 파일에는 `configure terminal`, 인터페이스 IP, eBGP peer, 1/3초 타이머, IPv4 unicast ECMP 2경로, `write memory`가 포함됩니다. 시작 이미지에서 IPv4 포워딩은 `sysctl net.ipv4.ip_forward`로 확인합니다.
3. VPCS는 프로젝트에 포함된 시작 스크립트로 IP와 게이트웨이를 설정합니다. 누락 시 대응하는 `configs/Host-N.txt`를 입력합니다.
4. 토폴로지에서 Docker 6개, VPCS 4개, 링크 12개를 확인합니다. 현장에서 실행한 뒤 GNS3와 FRR 버전 및 이미지 digest를 기록합니다. 모든 BGP 세션, 설치된 ECMP next hop 및 서버 간 실제 통신 확인은 Step 2의 실행 검증 항목입니다.

## 4. 광케이블 데이터와 시각화

[GitHub Pages](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/) 에서 확인합니다. 로컬에서는 프로젝트 폴더에서 `python3 -m http.server 8000 --bind 127.0.0.1`을 실행한 뒤 브라우저에서 `http://127.0.0.1:8000/`을 엽니다. 배치, 장애 자원, Leaf 쌍을 선택하면 논리 링크와 포설 경로가 업데이트됩니다. 화면의 장애 선택은 이론 미리보기입니다.

| 파일 | 내용 |
|---|---|
| [포트 매핑](optical_cabling/port_mapping.csv) | 각 링크의 양단 스위치·인터페이스·포트, IP 서브넷, 팬아웃, 패널, 트레이, SRLG |
| [트렁크 구성](optical_cabling/trunks.csv) | 케이블별 심수·길이·외경 가정·극성·공유 경로 |
| [광섬유 매핑](optical_cabling/fiber_mapping.csv) | 288개 행, Case별 96심의 위치·방향·레인 |
| [포설 구간](optical_cabling/route_segments.csv) | 구간 길이와 트레이 ID |
| [SRLG 연결](optical_cabling/srlg_mapping.csv) | 케이블·패널·트레이·공유 구간별 영향 링크 |
| [BOM](optical_cabling/bom.csv) | 스위치·호스트·트랜시버·케이블·팬아웃·패널·트레이 수량 |
| [이론 검증값](data/theoretical/step1_checks.csv) | 기존 A/B 38개 행과 C 정상·단일 케이블 단선 9개 행 |

[상세 광 설계](optical_cabling/DESIGN_KO.md)와 [검증 보고서](validation_report/STEP1.md)에서 광부품 가정과 실행 상태를 확인할 수 있습니다.
