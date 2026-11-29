# STEP 1 선행연구 및 설계 근거

## 연구 문헌

| 문헌 · 저자 · 발행처 | 방법과 주요 결과 | 범위와 본 연구 적용 |
|---|---|---|
| [A Study of Non-Blocking Switching Networks](https://doi.org/10.1002/j.1538-7305.1953.tb01433.x). Charles Clos, 1953, *Bell System Technical Journal*. DOI 10.1002/j.1538-7305.1953.tb01433.x | 다단 교환기의 구성과 비폐색 조건을 해석했습니다. | 회선 교환 연구입니다. 여기서는 다단 토폴로지 개념을 참조하며 Ethernet BGP와 물리 케이블의 동시 단절은 별도로 평가합니다. |
| [A Scalable, Commodity Data Center Network Architecture](https://doi.org/10.1145/1402958.1402967). Mohammad Al-Fares, Alexander Loukissas, Amin Vahdat, 2008, *ACM SIGCOMM*. DOI 10.1145/1402958.1402967 | 범용 스위치 기반 fat-tree와 다중 경로로 데이터센터 대역폭을 확장하는 방식을 제시했습니다. | MPO 케이블 집적 및 트레이 의존성을 분석하는 연구는 아닙니다. 논리적 경로 다양성과 실제 포설 다양성을 따로 측정합니다. |
| [Use of BGP for Routing in Large-Scale Data Centers](https://www.rfc-editor.org/info/rfc7938). Petr Lapukhov, Ariff Premji, Jon Mitchell, 2016, IETF RFC 7938. DOI 10.17487/RFC7938 | Clos형 데이터센터에서 eBGP, ECMP, AS 배정의 운영 방식을 정리한 정보 문서입니다. | 연구실의 eBGP 구성 근거로 사용합니다. 장비 구현의 ECMP 설치와 수렴은 Step 2–4에서 검증 대상으로 둡니다. |
| [Routing Extensions in Support of Generalized Multi-Protocol Label Switching](https://www.rfc-editor.org/info/rfc4202). Kireeti Kompella, Yakov Rekhter 편집, 2005, IETF RFC 4202. DOI 10.17487/RFC4202 | 하나의 자원을 공유해 동시에 실패할 수 있는 링크 집합인 SRLG를 정의합니다. | GMPLS 라우팅 확장을 위한 문서입니다. 본 연구에서는 케이블, 패널, 트레이와 포설 구간별 의존 관계를 표현합니다. |
| [Diverse Routing in Networks With Probabilistic Failures](https://doi.org/10.1109/TNET.2010.2050490). Hyang-Won Lee, Eytan Modiano, Kayi Lee, 2010, *IEEE/ACM Transactions on Networking*. DOI 10.1109/TNET.2010.2050490 | 확률적 그룹 장애에서 두 경로의 공동 장애 확률을 낮추는 문제와 해법을 제시했습니다. | 경로 쌍 선택을 다룹니다. 연구실은 논리 링크를 고정하고 물리 케이블 배정을 변수로 두며, 확률 입력은 후속 단계에서 가정·현장 자료를 구분합니다. |
| [Shared Risk Link Group Disjointness and Geodiverse Routing](https://doi.org/10.1002/net.21931). Rita Girão-Silva, Boro Nedic, Matthias Gunkel, Teresa Gomes, 2020, *Networks*. DOI 10.1002/net.21931 | 실제망 사례를 통해 지리적 분산과 SRLG 분리의 운영상 비용·효과를 비교했습니다. | 광 전송망에서의 경로 선택을 다룹니다. 본 연구의 물리 경로는 건물 내부의 트레이와 패널 단위로 표현합니다. |
| [Jupiter Evolving](https://doi.org/10.1145/3544216.3544265). Leon Poutievski 외, 2022, *ACM SIGCOMM*. DOI 10.1145/3544216.3544265 | Google 운영망의 광회선 스위치와 SDN 기반 토폴로지 진화를 기술했습니다. | 재구성 가능한 대규모 운영망 연구입니다. 수동 MPO 포설을 사용하는 정적 Leaf–Spine 비교의 기술 배경으로 사용합니다. |
| [RDMA over Ethernet for Distributed AI Training at Meta Scale](https://doi.org/10.1145/3651890.3672233). Adithya Gangidi, Rui Miao, Shengbao Zheng 외, 2024, *ACM SIGCOMM*. DOI 10.1145/3651890.3672233 | GPU용 백엔드 RoCE 패브릭, 트래픽 특성과 운영 경험을 보고했습니다. | 본 GNS3 랩에서 RDMA/GPU 집단통신 성능은 검증 범위 밖입니다. 후속 트래픽 실험에서 워크로드 가정을 정하는 배경 문헌으로 사용합니다. |
| [A Fast and Elitist Multiobjective Genetic Algorithm: NSGA-II](https://doi.org/10.1109/4235.996017). Kalyanmoy Deb, Amrit Pratap, Sameer Agarwal, T. Meyarivan, 2002, *IEEE Transactions on Evolutionary Computation*. DOI 10.1109/4235.996017 | 비지배 정렬·엘리트 보존·다양성 유지로 다목적 최적화를 수행합니다. | 범용 알고리즘입니다. Step 6에서 케이블 심수·경로·SRLG 제약을 적용해 비교 기준으로 사용할 예정입니다. |

## 표준 및 기술 자료

| 발행처 · 자료 | 확인 내용 | 적용 한계 |
|---|---|---|
| IEEE, 2017, [IEEE 802.3bs-2017](https://standards.ieee.org/ieee/802.3bs/6748/) | 200·400 Gb/s Ethernet 물리 계층 표준의 출처입니다. | 실제 사용할 모듈의 거리와 커넥터는 제조사 제품 사양도 함께 확인합니다. |
| Cisco, [400G QSFP Transceiver Modules](https://www.cisco.com/c/en/us/products/collateral/interfaces-modules/400g-qsfp-transceiver-modules-ds.html) | DR4의 MPO-12 APC, 4쌍 SMF, 500 m 제품 사례를 제시합니다. | 구성품 조합의 총 삽입손실과 24심 조립 극성은 별도 검증합니다. |
| Corning/Cisco, [400G Cabling Reference Guide](https://www.cisco.com/c/dam/en/us/products/collateral/interfaces-modules/transceiver-modules/cabling-guide-400g-qsfp.pdf) | 400G DR4 장비에 연결하는 SMF 병렬 광배선과 MPO-8/12 연결 방법을 제시합니다. | 본 연구의 맞춤형 24심 팬아웃 조합은 별도 설계입니다. |
| US Conec, [Two-Row Singlemode Ferrule](https://www.usconec.com/products/two-row-singlemode-ferrule-y-offset-and-20n-spring-force) | 24심, 2×12 단일모드 페룰 형태가 실제 제품에 존재함을 확인했습니다. | 체결 조건과 적용 가능한 어댑터는 공급업체 선정 후 확인합니다. |
| Opterna, [Data Center Catalogue](https://www.opterna.com/resources/Data_Center_Catalogue__International_CATDCOINT2009201FR_LR.pdf) | OS2 MPO-24 한 개와 MPO-12 두 개 사이를 변환하는 팬아웃 케이블 사례가 있습니다. | 연구 모델에서 지정한 A/B 극성·핀 조합이 검증된 카탈로그 BOM을 뜻하지 않습니다. |
| GNS3, [v2.2.55 프로젝트/스키마](https://github.com/GNS3/gns3-server/tree/v2.2.55/gns3server/schemas), [GNS3 API](https://gns3-server.readthedocs.io/en/stable/api/v2/controller.html) | 프로젝트, Docker/VPCS 노드, 링크 및 포트 구조를 확인했습니다. | JSON 스키마 검증과 실제 GNS3 실행은 별도 상태입니다. |

공개 자료에서 특정 패브릭의 MPO 접속·트레이 위치·동시 장애 이력을 함께 제공하는 현장 데이터는 이번 조사에서 확보하지 못했습니다. 그래서 먼저 동일 A/B 케이블 재고와 공유 구간에서 링크 배정만 바꾸는 통제된 비교를 설계했습니다. 비교 방식의 학술적 신규성은 Step 6에서 문헌 범위를 확대해 검증할 예정입니다.
