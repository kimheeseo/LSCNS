# STEP 1–3 재개: 도핑 재료 입력 경로 (2026-12-04)

현행 v0.8.10 / 설계 schema_version=1.0.0 위에 추가한 선택 기능이다. 기존 25개 프리셋 수치와 pure_silica/air/constant 계산, scalar v0.7.1, Maxwell 조립식, PML 및 Colab 경로는 유지한다. 전체 STEP 1–3 완료 또는 제품 물성 인증을 뜻하지 않는다.

## 지원 입력

- F 문헌 시료: `model: f_doped_sellmeier`, `dataset: fleming1983_F_1percent` 또는 `fleming1983_F_2percent`.
- Ge/F 조성별 사용자 계수: `model: ge_doped_sellmeier | f_doped_sellmeier`, 아래 `sellmeier`를 명시한다. 검증 상태는 `user_supplied_unverified`로 고정한다.
- 계수 없는 Ge/F는 계속 TODO 오류다. 순수 GeO₂ endpoint를 Ge 도핑 실리카로 치환하거나 농도별 계수를 추정하지 않는다.
- F 원문 표의 시료명 `1% F`, `2% F`는 그대로 보존한다. 접근 가능한 원문의 농도 기준을 독립 확인하지 못했으므로 mol%/wt% 변환이나 임의 농도 보간을 제공하지 않는다. 사용자 계수는 원자료에 맞는 단위를 직접 지정한다.

```json
{"model":"f_doped_sellmeier","dataset":"fleming1983_F_2percent","kappa":0.000001}
```

사용자 계수의 형식은 다음과 같다. `B`와 `resonance_um`에는 실제 조성에 대한 출처 있는 3개 값을 넣어야 한다. 아래는 형식 설명이며 실행용 가상 물성값을 제공하지 않는다.

| sellmeier 필드 | 요구사항 |
| --- | --- |
| B | 무차원 계수 3개 |
| resonance_um | 양의 공진 파장 3개, µm (제곱한 C 계수와 혼동 금지) |
| wavelength_range_nm | [최소, 최대], nm; 범위 밖 외삽 거절 |
| source_url | 해당 계수/조성을 확인할 수 있는 HTTP(S) 출처 |
| composition | {dopant: GeO2 또는 F, value: 0보다 크고 100보다 작은 값, unit: mol% 또는 wt%} |
| verification_status | user_supplied_unverified |

계산식: `n² = 1 + Σ Bᵢ λ_um²/(λ_um² − resonance_umᵢ²)`. 기존 수동 매질 규약 `n+iκ`, `exp(iβz−iωt)`를 유지한다. 실제 FEM에서는 그 파장에서 평가한 복소 n을 사용한다. 계수/조성/파장 범위/출처/검증 상태가 결과의 `materials_provenance`에 포함된다. 출처 URL을 적는 것만으로 물성이 인증되는 것은 아니다.

## 관측된 문헌 표 재현 문제

Fleming–Wood 1983 [Table II](https://doi.org/10.1364/AO.22.003102)의 공개 계수를 그대로 사용했다. 같은 논문 Table I의 선택 측정점과 비교했을 때 다음 차이를 관측했다.

| 시료 | 파장 nm | Table I n | Table II 계수 계산 n | 절대 차이 |
| --- | --- | --- | --- | --- |
| 1% F | 1529.52 | 1.43973 | 1.439636902261 | 9.30977e-5 |
| 2% F | 1693.2 | 1.43344 | 1.433478569180 | 3.85692e-5 |

선언한 절대 n 검사 기준 **2e-5에서 FAIL**이다. 기준을 완화하거나 계수를 보정하지 않았다. `PUBLISHED_COEFFICIENTS_FIT_CHECK_FAILED`와 원시 비교값을 보존한다. 원문 전면/저자 자료/측정치로 차이를 해소하기 전까지 이 데이터는 **미검증 연구용 fit**이다. 400–1700 nm 제한은 보수적인 소프트웨어 사용 범위이며 논문이 보증한 전체 범위라는 뜻이 아니다.

순수 SiO₂ 계수의 출처는 [Malitson 1965](https://doi.org/10.1364/JOSA.55.001205)다. [Fleming 1984 Table II](https://doi.org/10.1364/AO.23.004486)의 순수 GeO₂ endpoint만으로 임의 농도의 Ge–SiO₂ 계수를 확정하지 않는다.

## 실행과 화면

```bash
cd COMSOL/universal_silica_v01/fiber_research_v1
python -m pip install -r requirements.txt
python cli.py validate benchmarks/materials_20261204/f_doped_input.json
OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=1 python cli.py solve benchmarks/materials_20261204/f_doped_input.json --modes 2 --target-neff 1.4685 --out out_f_material
```

웹의 **광섬유 연구 → F 도핑 재료 예시 · 미검증**을 누르면 해당 입력을 적용하고 이전 결과를 무효화한다. 웹은 벡터 고유계를 계산하지 않는다. 새 입력과 일치하는 Python 결과만 가져올 수 있다.

[실제 선택 시료 6성분 FEM 결과](benchmarks/materials_20261204/mode_result.json) · [수치·시간·메모리 원자료](../../validation_report/continuation_20261204/material_validation.json) · [재개 점검표](../../validation_report/STEP1_3_CONTINUATION_20261204.md).

## 브라우저 실행 정책

기본 UI에서는 기존 세 실험용 JS 벡터 실행 버튼과 호출부를 차단한다. Scalar/radial 즉시 계산과 Python 결과 가져오기는 유지한다. 기존 JS 솔버 파일은 재현용으로 보존하며, 개발자가 모듈 로드 전에 `window.LSWaveFeatures.legacyBrowserVector=true`를 설정한 별도 실험 환경에서만 과거 UI 실행을 허용한다. 기본 지원 범위나 물리 검증 수준을 높이는 플래그가 아니다.
