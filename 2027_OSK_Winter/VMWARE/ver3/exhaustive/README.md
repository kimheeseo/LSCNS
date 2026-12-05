# Ver3 · 107개 장애 링크 조합 전수 분석

**실행일:** 2026-12-06 (KST). Python 스크립트 및 노트북의 코드 셀을 각각 로컬 Python에서 실행하여 107개 결과와 단언 검증 통과. 연구원 제공 Google Colab 실행본과 결과 ZIP을 추가 검증하였다. 원본 노트북과 코드 동일, 4개 CSV 파일은 기존 계산값과 바이트 단위 일치, ZIP CRC 통과. 2026-12-06 추가 제공본 `mpo_107_results(1).zip`은 기존 원본 ZIP과 바이트 단위 동일하여 중복 저장하지 않았다.

[Google Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver3/exhaustive/MPO_exhaustive_107.ipynb) → 런타임 → 모두 실행. 다운로드 셀에서 results 폴더 ZIP을 저장할 수 있다. 외부 데이터 다운로드 불필요. 일반 Python은 matplotlib 설치 후 `python exhaustive_analysis.py`.

## 조건

2 Spine × 4 Leaf = 8 업링크(각 400 Gb/s 명목), 12F/링크 할당 가정. 1/2/4/8개 실패 조합: C(8,1)+C(8,2)+C(8,4)+C(8,8)=107. 각 Leaf 쌍은 공통 잔존 Spine이 있으면 도달 가능으로 정의. Leaf를 transit으로 쓰는 우회 경로와 패킷 전달률·BGP 수렴·트래픽 성능은 모델링하지 않는다.

## 결과

| 모델 | 조합 | 잔존 용량 | 최소 | 평균 | 최대 | 100% 연결 조합 |
|---|---:|---:|---:|---:|---:|---:|
| 12F | 8 | 87.5% | 100% | 100% | 100% | 8/8 |
| 24F | 28 | 75% | 50% | 85.71% | 100% | 12/28 |
| 48F | 70 | 50% | 16.67% | 41.43% | 100% | 2/70 |
| 96F | 1 | 0% | 0% | 0% | 0% | 0/1 |

![전수 분석 결과](results/reachability_107.svg)

24F: 연결 3/6, 5/6, 6/6인 조합 각각 4, 12, 12개. 48F: 1/6, 2/6, 3/6, 6/6 각각 6, 30, 32, 2개. 48F에서 완전 연결 유지 두 조합은 어느 한 Spine의 네 업링크 전부 차단하는 경우. 최악 6개 조합은 두 Leaf의 양 업링크를 모두 차단하는 경우. 따라서 동일 링크 수/용량에서도 그룹화가 중요하다. 모든 조합이 물리적으로 동일한 비용·실현 가능성을 갖는다는 뜻은 아니다.

## 평균 연결 유지율 교차 검증

특정 Leaf 쌍이 Spine-1에서 연결되려면 그 Spine의 해당 링크 2개가 살아 있어야 한다. k개 실패 조합 중 그 조건을 만족하는 경우 C(6,k), Spine-2도 C(6,k), 두 조건의 교집합 C(4,k). 포함배제 및 평균의 선형성:

$$
\overline{R_p}(k)=100\frac{2\binom{6}{k}-\binom{4}{k}}{\binom{8}{k}}.
$$

k>n인 C(n,k)는 0. 4개 조건 모두 Python 전수 평균과 정확히 일치 (Fraction으로 비교). 이는 조합을 동일 가중치로 계산하는 모형 평균으로 실제 단선 확률이나 가용성 예측이 아니다.

## GNS3 교차검증

T1–T6 대표 6쌍의 도달성(도달 여부 기준) 예측과 관측이 각각 6,3,6,1,6,0으로 일치한다. 107개 조합 전체가 GNS3 실측된 것은 아니며 단선의 일시적 패킷 손실은 별도 평가해야 한다.

## 연구원 Colab 실행 기록 (2026-12-06 KST)

- [실행 출력 포함 노트북](MPO_exhaustive_107_executed.ipynb) — 기존 루트의 실행본을 이 폴더로 이동했다. Colab 배지의 경로만 수정하고 코드와 출력을 유지했다. [실행본 Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/VMWARE/ver3/exhaustive/MPO_exhaustive_107_executed.ipynb).
- [결과 ZIP 원본](mpo_107_results.zip) — CRC 통과, SHA-256 `e12ac85433c3862a6a1e93dc08fdc110336b499d1036b45862e6ca7352958f61`.
- [Ver4 물리 모델](../../ver4/readme.md)로 연동.

## 파일

- [Colab 노트북](MPO_exhaustive_107.ipynb), [Python 코드](exhaustive_analysis.py)
- [107개 개별 조합](results/cases_107.csv), [집계](results/summary.csv), [분포](results/distribution.csv), [GNS3 비교](results/gns3_crosscheck.csv)
- 다음 단계: 기존 MPO_Research 물리 모델의 트렁크·패널·극성·트레이·길이 매핑과 실제 SRLG를 결합하고 반복 및 수렴시간 측정.
