# Ver4.1 — 48F 포설 경로 분리 (Python 집중 분석)

기존 [Ver4.1 상세 설계](../README.md)의 B48 공유/분리 구성만 독립 실행 가능한 예제로 정리. 2 Spine, 4 Leaf, 링크당 400 Gb/s 가정(실제 GNS3 처리량 아님). H1은 S1의 네 링크, H2는 S2의 네 링크를 수용. 각 48F 트렁크는 12F×4 그룹으로 구성, DR4 8개 활성 심선/링크.

## 명목 합산 용량

C0 = 2 × 4 × 400 = 3200 Gb/s = 3.2 Tb/s (단방향 명목 합산; 양방향 합산 또는 측정 처리량 아님).
장애 후 C = (8 − k) × 400 Gb/s. 공통 Spine을 공유하는 Leaf 쌍 수 / 6이 연결 유지율이다.

## 물리 모델 및 결과

가상 Ver4.1 좌표 (m): A=(5,0)→(30,0)→(55,0), 50m; B=(5,16)→(5,21)→(55,21)→(55,16), 60m. 트렁크 양단 여유 총 2m/본. 공유형은 H1/H2 모두 A, 분리형은 H1=A, H2=B. 각 경로의 패널 및 랙 드롭 트레이 분리 가정. 그림의 공유 트렁크와 독립 드롭 선의 미세 오프셋은 개념 표시일 뿐이며 실측 거리나 실제 3D 분리 보증이 아니다.

| 장애 | 공유형 용량 / 연결률 | 분리형 용량 / 연결률 |
|---|---|---|
| 없음 | 3.2 Tb/s / 100% | 3.2 Tb/s / 100% |
| H1 케이블 단선 | 1.6 Tb/s / 100% | 1.6 Tb/s / 100% |
| A 경로 전체 단선 | 0 Tb/s / 0% | 1.6 Tb/s / 100% |
| 공통 L1 랙 진입부 | 2.4 Tb/s / 50% | 2.4 Tb/s / 50% |

공유형 104m→분리형 114m: 트렁크 주문 길이 10m(+9.615%) 증가; 점퍼 길이 및 비용은 본 예제에 미포함. 단선은 결정론적 가정이며 확률이나 실제 포설 검증이 아님. 랙 진입부 공유가 있다면 완전 독립이 아니다.

![포설 경로 분리](results/route_separation.png)
![경로 장애 비교](results/failure_comparison.png)

## 실행
[Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver4/detailed_design/route_separation/MPO_Route_Separation.ipynb)에서 런타임 → 모두 실행. 로컬에서는 matplotlib 설치 후 `python route_separation.py`. 결과 ZIP은 [여기](mpo_route_separation_results.zip).
