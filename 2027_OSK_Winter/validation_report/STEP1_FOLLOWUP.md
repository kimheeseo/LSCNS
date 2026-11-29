# STEP 1 후속 검증 · v0.2.0

2026-11-29 KST

## 팬아웃 극성과 DR4 채널 삽입손실

물리 모델의 288심 위치를 조립 단계별로 추적하고, 활성 192심이 모두 대응 Tx→Rx로 연결되는 것을 확인했습니다. 링크당 4개 레인을 각 방향으로 점검했습니다. A/B의 24심 트렁크는 한 커넥터에 12심 행이 2개 있으며, 양끝에서 각 행을 별도의 MPO-12로 분기합니다. Opterna 카탈로그의 OS2 변환 조립품 사례와 US Conec의 단일모드 2×12 페룰을 사용 가능성의 근거로 확인했습니다. 두 부품을 조합해 시험한 결과는 없습니다. [Opterna 데이터센터 카탈로그](https://www.opterna.com/resources/Data_Center_Catalogue__International_CATDCOINT2009201FR_LR.pdf) · [US Conec 2×12 페룰](https://www.usconec.com/products/two-row-singlemode-ferrule-y-offset-and-20n-spring-force)

| 규모 | 심선당 경로 | 경로 길이 | 설계 손실 | 최악 여유 | 0.75 dB/접속쌍 가정 |
|---|---|---:|---:|---:|---|
| A/B · 트렁크 양단 분기 | MPO 접속쌍 4개 | 56–71 m | 2.0224–2.0284 dB | 0.9716 dB | 3.0224–3.0284 dB, 한도 초과 |
| C · MPO-12 직결 | MPO 접속쌍 2개 | 50–65 m | 1.0200–1.0260 dB | 1.9740 dB | 1.5200–1.5260 dB, 한도 이내 |

IEEE 802.3bs Clause 124의 DR4 채널 삽입손실 한도 3.0 dB를 사용했습니다. 채널 손실은 `접속쌍 수 × 접속쌍 삽입손실 + 길이(km) × 0.40 dB/km`로 계산했습니다. 설계 조건 0.50 dB/접속쌍은 발주 시 확인할 가정입니다. 패널 어댑터는 대응 커넥터 접속쌍에 포함하고, A/B 분기 레그는 링크의 양단에 3 m씩 포함합니다. 추가 융착점은 모델에 없습니다. 삽입손실 평가는 레인별이고, 네 레인의 손실을 더하지 않습니다. DR4의 전체 채널 적합성에는 반사와 다중 경로 간섭 등 별도 규격도 적용됩니다. [IEEE 공식 표준 안내](https://standards.ieee.org/ieee/802.3bs/6748/) · [Clause 124 채널 특성](https://picture.iczhiku.com/resource/eetop/WHkthWptdRFoiBVM.pdf) · [Cisco DR4 제품 자료](https://www.cisco.com/c/en/us/products/collateral/interfaces-modules/400g-qsfp-transceiver-modules-ds.html)

## 실물 조립품 인수 검증 상태

| 항목 | 상태 | 증빙 |
|---|---|---|
| 모델 핀·행·레인 연속성 | PASS | [활성 심선 매핑](../data/theoretical/mpo_active_polarity.csv) |
| DR4 광모듈 양단 채널의 설계 삽입손실 | PASS · 가정 조건 | [설계·민감도 결과](../data/theoretical/dr4_channel_budget.csv) |
| 조립 실물의 핀·키 방향 및 연속성 | UNVERIFIED | 공급사 A/B harness 배선도, 24심 연속성 기록 및 DR4 양단 모듈의 핀 배치 필요 |
| 조립 실물 1310 nm 삽입손실 | NOT RUN | 실물 시료와 MPO 지원 광원·파워미터 필요 |

실물 시험은 양단 접속 기준면과 측정 기준법을 기록한 후 시행합니다. 패치 패널과 팬아웃을 포함한 채널 전체에서 MPO 핀/키 조합을 확인하고, 각 분기 12심의 매핑을 검사하며, 1310 nm에서 활성 심선마다 양방향 손실을 기록합니다. 수동 채널 한도는 각 방향·레인에서 3.0 dB입니다. 0.50 dB/접속쌍을 조달 조건으로 쓰는 경우 개별 조립품의 성적서에서도 확인해야 합니다.

## 실행 상태

Step 1과 동일한 2-Spine × 4-Leaf 논리 구조, 8개 업링크 및 4개 액세스 링크를 GNS3 2.2.55에서 실제 기동했습니다. 실행 호스트의 Docker 제약 때문에 Debian QEMU 게스트에서 FRRouting을 구동했고, 서버 역할도 QEMU Linux 게스트에서 실행했습니다. Step 1의 Docker/VPCS 프로젝트 프로필은 그대로 제공하며 이 프로필의 실구동은 NOT RUN입니다. [STEP 2 실구동 결과](STEP2.md)
