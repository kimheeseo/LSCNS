# Ver5 48F 상세 계산
기존 [Ver5](../readme.md)의 48F 네 가지 구성만 상세 도식화/재현한다. 원본 Ver4.1 좌표 및 Ver5 32개 채널 데이터 기반이며 실측값이 아니다.
[Colab 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver5/48F_loss_detail/MPO_48F_Loss_Derivation.ipynb)

![논리 연결](ver5_48f_outputs/48f_topology.png)
![물리 포설](ver5_48f_outputs/48f_physical_routes.png)
![광손실 접점](ver5_48f_outputs/48f_channel.png)

## 유도
A: 50m, B: 5+50+5=60m. 외피 주문 길이 각 +2m. 점퍼 길이 = 랙-패널 맨해튼 거리+1m; 분기 leg 0.84m×2.
L = Spine jumper + trunk jacket + 2 legs + Leaf jumper.
IL = 0.4 L/1000 + 4×0.5 + 0×0.1 dB.
| 구성 | 최장 링크 | 구성 길이 (m) | 전체 길이 (m) | IL(dB) |
|---|---|---|---:|---:|
| A48_shared | S2L4 | 14+52+1.68+20 | 87.68 | 2.035072 |
| A48_split | S1L3 | 18+62+1.68+12 | 93.68 | 2.037472 |
| B48_shared | S2L4 | 14+52+1.68+20 | 87.68 | 2.035072 |
| B48_split | S2L1 | 14+62+1.68+20 | 97.68 | 2.039072 |

A48=Leaf 집중형: H1은 L1,L2 양쪽 spine 연결, H2는 L3,L4 양쪽 spine 연결. B48=Spine 그룹 기반 분산형: H1은 S1의 4 uplinks, H2는 S2의 4 uplinks. 모두 2×48F, 8×400G. 공유형 두 트렁크 A, 분리형 H1 A/H2 B. 4 결합 접점은 보수적 모델. 0.5dB/접점 및 0.5dB 여유 가정; 실제 제품 기준면 및 손실 검증 필요. 
[32개 전체 채널](ver5_48f_outputs/all_32_channels.csv), [최장 4개](ver5_48f_outputs/worst_4_channels.csv). 
