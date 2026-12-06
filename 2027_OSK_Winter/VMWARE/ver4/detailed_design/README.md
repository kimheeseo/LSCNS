# Ver4.1 — 상세 물리 설계 및 포설 경로 모델링

2026-12-06 (KST) · 가상 설계 및 Python 검증 완료 / 실물 설계 승인 전

[Ver4.0 초기 물리 모델](../readme.md) · [Ver3 GNS3 실험](../../ver3/readme.md) · [Colab 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/detailed_design/MPO_Physical_Route_Ver4_1.ipynb) · [결과 ZIP](mpo_ver4_1_results.zip)

## 1. 범위 및 물리 구조

2 Spine × 4 Leaf, 8개 400 Gb/s 명목 업링크(3.2 Tb/s 합계). Ver4.0 링크/트렁크 표의 B24/A48/B48/X96 그룹을 그대로 가져오며, 24F 분산형을 대조군으로 포함한다. Ver4.0의 실제 측정값이 아닌 기존 가정(예: WEST 구역)과 이번 가상 평면은 별개의 모델이다. 12F 및 24F 집중형은 Ver4.0 결과를 유지한다.

- OS2, DR4, 링크당 12F 뱅크(활성 8F, 예비 4F). 모든 설계에서 설치 96F, 활성 64F, 예비 32F.
- 24/48/96F 단일 외피 아래 각각 2/4/8개 12F 뱅크. 양단 일체형 분기 및 MPO12/APC 종단을 가정한다. 주문 제품 SKU 확정 전.
- 링크당 DR4 → MPO12 점퍼 → 패널 어댑터 → 일체형 분기 → 트렁크 → 일체형 분기 → 패널 어댑터 → MPO12 점퍼 → DR4.
- 링크당 4개 결합 접점, 융착 0개 가정. 한쪽 점퍼만 역배열로 전체 p → 13−p를 모델링한다. 이 논리 핀 대응은 실제 제품의 key, guide pins, gender, APC 방향 및 제조사 극성 조합 검증을 대체하지 않는다.
- 각 구성 16 DR4, 16 점퍼, 16 어댑터, 트렁크 양단 총 16 분기 leg, 16 트렁크 종단 커넥터/32 점퍼 종단 커넥터. 8슬롯 논리 패널 2개(공유) 또는 4개(분리).

## 2. 가상 포설 평면

60 m × 21 m 좌표 범위, Spine 랙 좌측 및 Leaf 랙 우측. 실제 데이터센터 평면도가 아닌 가정이며 좌표 단위는 m이다.

| 구분 | 경로 | 패널 | 경로 길이 | 트렁크 외피 주문 길이 가정 |
|---|---|---|---:|---:|
| A | (5,0) → (30,0) → (55,0) | PP-SA / PP-LA | 50 m | 52 m |
| B | (5,16) → (5,21) → (55,21) → (55,16) | PP-SB / PP-LB | 60 m | 62 m |

트렁크 양단 여유 합계 2 m; 점퍼 길이 = 직각 경로 길이 + 1 m; 분기 leg당 0.84 m를 별도 계상(채널당 1.68 m). 총 분기 길이 13.44 leg-m. 분기 길이는 외피 주문 길이에 중복 합산하지 않는다. 모든 점퍼는 랙과 각 경로의 패널을 직각 경로로 연결한다.

![가상 포설 평면](results/route_layout.svg)

실선은 사용한 경로, 연한 점선은 후보 경로이다. A/B별 물리 트레이와 랙 드롭 분리를 기본으로 가정한다. 평면에서 겹치는 투영은 3차원 간섭 검증이 아니며 동일 랙 진입부 공유 가능성은 별도 스트레스 시험으로 계산했다.

## 3. 계산 결과

| 모델 | 트렁크 수 | 외피 주문 길이 | 점퍼 총 길이 | 케이블 단선 최악 연결률 | 기본 물리 자원 단선 최악 | 공유 랙 진입부 포함 최악 |
|---|---:|---:|---:|---:|---:|---:|
| B24 공유 | 4 | 208 m | 208 m | 100% | 0% | 0% |
| B24 분리 | 4 | 228 m | 208 m | 100% | 100% | 50% |
| A48 공유 | 2 | 104 m | 208 m | 16.67% | 0% | 0% |
| A48 분리 | 2 | 114 m | 192 m | 16.67% | 16.67% | 16.67% |
| B48 공유 | 2 | 104 m | 208 m | 100% | 0% | 0% |
| B48 분리 | 2 | 114 m | 208 m | 100% | 100% | 50% |
| X96 단일 | 1 | 52 m | 208 m | 0% | 0% | 0% |

![자원 장애 비교](results/failure_comparison.svg)

B48 분리 모델의 H1은 Spine-1의 네 업링크를 A 경로, H2는 Spine-2의 네 업링크를 B 경로로 포설한다. 한 경로 장애로 4개 링크(1.6 Tb/s 명목)가 남아도 공통 Spine을 통해 6/6 Leaf 쌍 도달이 가능하다. 반면 공유 경로 또는 패널 하나가 모든 8개 링크를 절단할 수 있다. A48 분리는 케이블 그룹 자체가 두 Leaf의 양쪽 업링크를 포함하므로 경로를 분리해도 1/6만 유지된다. B48 분리는 B24 분리 대비 트렁크 수와 외피 주문 길이를 모두 50% 줄인다. 이는 가정된 동일 평면과 부품 구조 내 비교이며 점퍼/패널 비용 및 광학 성능을 포함한 총비용 우위는 아직 입증되지 않았다.

## 4. SRLG 모델 및 검증

자원 r을 공유하는 링크 집합을 F(r), k=|F(r)|로 정의한다. 링크당 400 Gb/s 가정에서:

- C_remain(r) = 400(8−k) Gb/s, 잔존 명목용량 비율 = (8−k)/8.
- 각 Leaf i의 살아 있는 Spine 집합을 S_i(r)로 두면 R_p(r) = (1/6) Σ_{i<j} 1[S_i(r) ∩ S_j(r) ≠ ∅]. 전체 Leaf 쌍은 4C2=6.
- 각 자원 유형(케이블, 분기, 패널, 어댑터, 점퍼, 광모듈, 구간, 트레이, 경로)에 대해 하나만 장애가 발생하는 결정론적 SRLG 모델. 공유 랙 진입부 6개/설계는 추가 스트레스 시험. 기본 모델과 스트레스 시험 모두 스위치 전체 장애나 복수 상관 장애 확률 분석은 아니다.

검증: 7개 구성/56개 채널/672개 심선 매핑, 567개 기본 자원 장애 및 42개 랙 진입부 장애(총 609개). 동일 실패 집합의 구간·트레이 등은 별개의 자원 라벨이며 독립 확률 사건으로 합산하지 않는다. GNS3 기존 T3/T4/T5/T6의 케이블 장애 7개 모델 대응이 7/7 일치(6, 1, 6, 0쌍). 신규 GNS3 시험 7건을 의미하지 않는다.

## 5. 재현과 결과 파일

Colab에서 런타임 → 모두 실행. 입력 스냅샷 내장, CSV/SVG 출력 및 마지막 셀에서 ZIP 다운로드. 고정 사례 회귀 검증 포함; 구조 변경 시 기대값도 검토해야 한다. 로컬: 이 폴더에서 `pip install matplotlib` 후 `python physical_route_design.py`.

| 파일 | 내용 |
|---|---|
| [Python](physical_route_design.py) | 모델 및 검증/그래프 |
| [입력](inputs/) | Ver4.0 결과 2개 스냅샷 (main 4496c7fa866651605fdf40ad1819890798d196a8과 바이트 일치) |
| [트렁크](results/trunks.csv) | 케이블 그룹, 패널, 주문 길이 |
| [경로 구간](results/route_segments.csv) | 좌표, 길이, 트레이와 공유 링크 |
| [채널](results/link_channels.csv) / [핀 맵](results/fiber_pin_map.csv) | 포트·뱅크·패널·점퍼 및 심선 |
| [BOM](results/bom.csv) / [트레이](results/tray_inventory.csv) | 수량 및 트레이별 포설 조립체 |
| [장애 전체](results/resource_failures.csv) / [요약](results/summary.csv) | 자원별 명목용량, 연결률 |
| [GNS3 교차검증](results/gns3_crosscheck.csv) | 기존 장애 실험과 비교 |

## 6. 제조사 참고 및 Ver5 인계

실제 고심수 복합 트렁크가 복수 12F 분기 종단을 갖는다는 현실성 참고 자료이다. 부품의 상호 호환성 또는 본 설치의 적합성을 증명하지 않는다.

- [Corning PGS098 — MTP trunk generic specification](https://www.corning.com/catalog/coc/documents/generic-specifications/PGS098_EN.pdf): 48/96F 구성과 분기 길이 참고.
- [CommScope Propel ordering guide](https://www.commscope.com/globalassets/digizuite/1004268-propel-ordering-guide-co-115982-engb-a4.pdf): MPO12/APC 고심수 주문 구조 참고.
- [CommScope 96F assembly example](https://www.commscope.com/network-type/central-officeheadend/fiber-cable-assemblies/mpo-assemblies/ajgmxmpal/): 12F 하위 단위 및 극성 옵션 참고.

**다음 Ver5:** 실제 트렁크/점퍼 제품군과 DR4 호환성 확정, 외경·최소 굽힘반경(인장 중/설치 후)·트레이 유효 단면·제조사 삽입손실을 입력하여 점유율/광손실 예산/설치 가능성 산출. 랙 진입부/트레이 지지체 공통 장애와 3D 간섭 확인. 현 모델에서는 모두 미측정이며 B48 분리는 조건부 후보이다.

로컬 노트북 코드 셀 재실행: CSV 9개 바이트 일치, ZIP 11개 항목 CRC 통과. 결과 ZIP SHA-256: `9b9662c090f6956d174307fd1fc7bf50e6cbc9928a99aae8b43838041c71a358`. 연구원 Colab 직접 실행은 후속 재현 대상으로 남긴다.

## 7. 포설 경로 분리 집중 분석 (B48)

[Python 상세 예제 및 결과](route_separation/README.md) · [Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/detailed_design/route_separation/MPO_Route_Separation.ipynb) · [결과 ZIP](route_separation/mpo_route_separation_results.zip). 동일 48F 2본의 공유/분리 경로를 시각화하고 3.2 Tb/s 명목 합산 용량, 단선 후 0/1.6 Tb/s 및 0/100% 연결률을 재현한다. 기존 Ver4.1 케이블/경로 장애 7건과 교차검증 일치, 노트북 코드 셀 로컬 재실행 CSV 2개 바이트 일치 및 ZIP CRC 통과. 실측 및 3D 간섭 검증은 아님.
