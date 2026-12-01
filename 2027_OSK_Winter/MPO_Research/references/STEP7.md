# STEP 7 출처와 라이선스

2026-11-29

| 항목 | 확인 내용 | 적용 |
|---|---|---|
| DEAP | 오픈소스 진화연산 프레임워크, LGPL-3.0 | 외부 설치 라이브러리의 eaSimple 호출. 프레임워크 소스는 이 저장소에 복제하지 않음 |
| pymoo | NSGA-II의 비지배 정렬·crowding 기반 구현, Apache-2.0 | 외부 설치 NSGA2 호출 |
| CommScope P-144-MP-8W-F12 | 144심 SMF, 외경 14.12mm, 질량 163kg/km, loaded/unloaded 굽힘반경 197/131mm | 제조사 예시 카탈로그. STEP 7 기본 24F 수치에는 전용하지 않음 |
| RFC 3386 | 공통 도관·케이블 등의 공유위험 | 자원→영향 링크 집합 모델 |

[DEAP 소스](https://github.com/DEAP/deap) · [DEAP 알고리즘](https://deap.readthedocs.io/en/master/api/algo.html) · [pymoo 소스](https://github.com/anyoptimization/pymoo) · [pymoo NSGA-II](https://pymoo.org/algorithms/moo/nsga2.html) · [pymoo 라이선스](https://github.com/anyoptimization/pymoo/blob/main/LICENSE) · [CommScope 제품](https://www.commscope.com/product-type/cables/fiber-cables/indoor-cables/itemp-144-mp-8w-f12/) · [RFC 3386](https://www.rfc-editor.org/info/rfc3386/)

오픈소스 도구 비교는 범용 GA·NSGA-II와 이 문제의 구조를 이용하는 지역 탐색의 비교입니다. 기존 연구의 MPO 전용 알고리즘을 재현했다는 주장은 하지 않습니다. 24F 외경·질량·단가·장애율은 가정 또는 RFQ 항목입니다.

SOCA-swap은 두 Spine의 경로 교환을 수행하는 적용 휴리스틱입니다. 교환 기반 지역 탐색과 SRLG 분산 자체는 널리 쓰이는 접근이므로, 현재 자료만으로 알고리즘 독창성은 확정하지 않습니다. 합성 비대칭 경로에서 기본 홀짝 분산보다 개선되는 범위를 제시하고, 오픈소스가 같은 품질의 해를 찾는 결과도 함께 공개합니다.
