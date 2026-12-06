# Ver5 — 광학·기계 물리 제약 검증 (2026-12-06 KST)

Ver4.1 가상 평면과 7개 MPO 구성을 그대로 사용한 결정론적 사전 검토. 실제 시공 승인, 제조사 SKU 호환성 검증, 광손실/BER 실측은 아님.

- [이전 상세 설계](../ver4/detailed_design/README.md)
- [Google Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver5/MPO_Physical_Constraints_Ver5.ipynb)
- [Python](physical_constraints.py) · [전체 ZIP](mpo_ver5_results.zip) · [요약 CSV](results/summary.csv)

## 1. 입력 및 가정
Ver4.1의 CSV 스냅샷 5종(56개 채널, 7개 설계)을 inputs/에 보관한다.
8 × 400 Gb/s = 3.2 Tb/s 명목 업링크 합계이며 실제 처리량은 아니다.
OS2 1310 nm, 0.4 dB/km, 4 결합 접점, 0 융착, 0.5 dB 설계 여유(가정), 500 m 및 3 dB 광학 한계.
접점당 0.35/0.50/0.60/0.75 dB를 독립 민감도 조건으로 계산한다. 0.75 dB는 Corning 일반 규격의 OS2 MTP 결합 최대값 참조이며 나머지는 시나리오 가정이다. 개별 채널의 실제 광학 기준면(광모듈 접점 포함 여부), 모든 8 활성 심선의 삽입손실 및 반사손실은 제품 선정 시 재검증한다. 4접점 모델은 보수적 스크리닝이다.
트렁크 외경 24F 7.2 mm, 48F 8.5 mm, 96F 10 mm (Corning PGS098); 점퍼 2 mm는 참고 제품군 기반 대리값(실제 SKU 미선정).
트레이 유효단면 100×50 mm, 연구상 면적 점유 한계 40%, 기존 점유율 0/30/38%, 좁은 사례 25×10 mm(가상). 실제 규정/허용 하중을 대체하지 않음.
트렁크 최소 운용 반경 5×OD(일반 규격), 점퍼 5×OD 대리값, 설치 중 15×OD 가정. 설계 곡률반경 50/100/150/200 mm. 실제 제조사 인장 조건, 굽힘반경과 시공 도면 확인 필요.

## 2. 수식
- 광손실: IL = α L(km) + n_c IL_c + n_s IL_s. IL+0.5 ≤ 3 dB 및 길이 ≤ 500m이면 통과.
- 접점당 허용 최대: (3−0.5−αL−n_s IL_s)/n_c.
- 트레이 점유율: 100 × Σ(πd²/4)/(W×H); 기존 점유율을 합산하여 40%와 비교한다. 같은 구간에 포설되는 외피 한 개를 한 번 계상한다. 포장효율, 적층, 중량, 분기부, 인입부, 작업 공간은 미포함.
- 굽힘: 직각 폴리라인의 각 모서리에 반경 R인 1/4원 필렛을 둔다. 각 선분 길이 l에 대해 인접 직각 모서리 수 k∈{0,1,2}일 때 kR ≤ l. 해당 기하 상한과 최소 반경을 함께 검토한다. 직선 조립체는 모델에 모서리가 없다는 뜻이며 종단/여장 굽힘은 미검증이다. 길이 계산은 Ver4.1 주문 길이를 유지하여 보수적으로 평가한다.

## 3. 결과
| 구성 | 최대 채널 m | 최대 IL(0.50) dB | 최대 IL(0.75) dB | 최대 추가 트레이 점유 | 기본 자원 단일 장애 최악 연결률 |
|---|---:|---:|---:|---:|---:|
| B24_shared | 87.68 | 2.035 | 3.035 | 3.257% | 0% |
| B24_split | 97.68 | 2.039 | 3.039 | 1.629% | 100% |
| A48_shared | 87.68 | 2.035 | 3.035 | 2.270% | 0% |
| A48_split | 93.68 | 2.037 | 3.037 | 1.135% | 16.67% |
| B48_shared | 87.68 | 2.035 | 3.035 | 2.270% | 0% |
| B48_split | 97.68 | 2.039 | 3.039 | 1.135% | 100% |
| X96_single | 87.68 | 2.035 | 3.035 | 1.571% | 0% |

![실행 결과](results/physical_screening.png)

- 0.50 dB 접점 조건에서 56/56 채널 통과; 0.75 dB 조건 0/56. B48_split 최악 채널의 접점 허용 한계 0.615232 dB, 설계 여유 차감 후 잔여 예산 0.460928 dB(0.50 조건).
- B48_split은 동일 단면에서 최대 추가 점유율을 공유형 대비 약 50% 감소시킨다. 기존 38% 점유 가정에서 B48_shared 40.269801%(실패), B48_split 39.134900%(통과). 이는 가정된 면적 한계이며 시공 판정은 아니다.
- 48F 설치 중 반경 대리값 127.5 mm, 150 mm 제안값으로 모델 내 모서리는 통과. 96F는 150 mm와 동일하므로 여유 없음. 실제 인입부, 분기 구조, 슬랙, 인장력 및 3D 간섭 확인 필요.
- B48_split은 B24_split 대비 외피 주문 길이 228→114m, 기본 단일 자원 장애 연결률 100%로 동일. 공통 랙 진입 장애 포함 최악 50%로 남는다. B48_split은 조건부 우선 후보이지 전역 최적해 또는 실측 입증 결과가 아니다.

## 4. 재현
Colab 링크에서 런타임 → 모두 실행. 입력 내장, 모델 실행, 그림 출력 및 ZIP 다운로드. 로컬에서는 이 폴더에서 `pip install matplotlib` 후 `python physical_constraints.py`. 입력 CSV 변경 시 고정 사례 회귀 검증도 검토.
결과: optical_channels.csv(224행), tray_fill.csv, bend_radius.csv, summary.csv, physical_screening.png, run_summary.json. 각 계산행은 실측이 아닌 모델 결과. 색상과 그래프는 모델 결과를 나타낸다.

## 5. 출처
- Cisco 400G QSFP Transceiver Modules Data Sheet, QSFP-400G-DR4, Table 5: https://www.cisco.com/c/en/us/products/collateral/interfaces-modules/400g-qsfp-transceiver-modules-ds.html
- Corning PGS098 Rev11, 2021, Tables 1, 2, 7: https://www.corning.com/catalog/coc/documents/generic-specifications/PGS098_EN.pdf
- Corning PGS098 Rev8, §11 jumper OD 참고: https://www.corning.com/catalog/coc/documents/generic-specifications/PGS098.pdf

## 6. 다음 단계 (Ver6)
실제 SKU별 견적, 실제 부품 광학/기계 사양 및 트레이 실측값을 입력하고, 총 설치비·광손실·점유율·잔존 용량·연결률의 Pareto 분석을 수행한다. Ver5 조건을 제약으로 사용하되 40%/15×OD/0.5dB 등 가정은 설계 변수로 구분한다. 실제 광섬유 측정 및 시공 검증은 별도 필수 작업.
