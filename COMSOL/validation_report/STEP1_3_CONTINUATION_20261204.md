# STEP 1–3 재개 점검 및 도핑 재료 보완 — 2026-12-04

## 기준과 이번 변경

재개 시점 소스는 `ea53d94727222f3882364bfb4b1690d66429896d`였다. 현재 저장소에는 v0.8.10까지의 후속 구현이 이미 반영되어 있다. 이 보고서는 해당 구현을 보존하고 STEP 1–3 요청 중 재료 입력 경로를 보완한 결과다. 과거 작업본의 재현 수치를 최신 재측정값으로 옮기지 않았다.

승인된 [STEP 0 감사 원본](LS_Wave_Optics_STEP0_Audit_20261118.md)과 [승인 기록](STEP0_APPROVAL_STEP1_3_ACCEPTANCE_20261118.md)은 별도 파일로 유지한다.

## 요청별 현행 상태

| 범위 | 현재 구현 | 남은 한계 |
| --- | --- | --- |
| A–H 설계/JSON | 8계열 25개 버전형 프리셋, 저장/불러오기, 수치·간섭 검사 | 명칭만으로 모든 특수 단면의 정확한 CAD를 뜻하지 않음 |
| PCF | hex/square, LMA/HNL, 타원 공기공, ESM 참고 영역 | ESM 도표는 문헌 근사; 유한 링 단일모드 인증 아님 |
| PBGF | 7/19-cell, surround, 별도 벡터 Bloch PWE 및 finite FEM 연결 | 표본 gap을 complete gap으로 인증하지 않음 |
| Kagome / 일부 ARF | 기존 명명 프리셋 및 근사 CAD 보존 | 정확한 hypocycloid·conjoined·negative-curvature 일부 CAD는 TODO |
| Bragg / MCF / PM | 다층·N코어·트렌치·PM 단면, 후속 응력광학 모듈 | PM 물성은 출처 있는 별도 입력 필요; 제품 수치 미인증 |
| 메시 | Gmsh 도메인/경계/PML 라벨, 벽 법선 검사, 품질·수렴 도구 | 기본 bulk 정책은 엄격 λ/n 기준을 보장하지 않음; wavelength 정책 선택 필요 |
| C6v | 설정 자리와 거절 안내 | 벡터 sector 경계는 현행 TODO, full domain 사용 |
| 벡터 코어 | Nédélec/H1 1·2차, 복소 β² shift-invert, companion 비교, PML/SBC, 6성분·잔차·유한성 | SBC는 국소 근사; 일반 PCF/HCF 초저손실은 별도 수렴/외부 검증 필요 |
| 도핑 재료 (이번 보완) | F 문헌 시료 또는 Ge/F 조성별 사용자 Sellmeier 계수; 출처·범위·단위·미검증 상태 보존 | F 문헌 fit의 선택 측정점 재현 FAIL. Ge 농도별 계수 자동 추정 없음 |
| 웹 실행 범위 | 기존 scalar/radial 즉시 계산, Python vector 결과 가져오기·6성분 보기 | 기존 JS 벡터 실행은 기본 비활성·호출부 차단; 비교 소스는 보존 |

이 표는 **STEP 1–3 전체 완료 선언이 아니다**. 미완료/미검증 항목을 이름이나 CI 성공으로 가리지 않는다. 상세 과거 검증: [STEP 1·2](STEP1_2_V084_VERIFICATION_20261119.md), [STEP 3](STEP3_V085_VERIFICATION_20261119.md). 그 표의 V1/V4/V5 PASS_SCOPED는 명시된 합성 원형 시험에만 적용된다.

## 실제 추가/변경

- `materials.py`: 선택형 도핑 입력 경로; 기존 pure_silica/air/constant 수치는 유지.
- `sellmeier_sources.json`: 원문 F 계수와 표 재현 실패, 농도 기준 TODO를 함께 기록.
- Python validator·JSON Schema·웹 validator: 동일 설계 계약. 출처/농도 단위/파장 범위 누락·잘못된 dataset·외삽 거절.
- 웹 **F 도핑 재료 예시 · 미검증**: 실제 Python 실행 입력 적용, 이전 필드 무효화. 새 입력과 불일치하는 결과는 기존 보호 규칙으로 거절.
- 기존 세 브라우저 벡터 UI의 실행부를 기본 차단하고 Python 안내를 연결했다. scalar 실행은 유지하며 재현용 선행 feature flag만 별도로 보존한다.
- [실행 방법·공식·자료 출처](../universal_silica_v01/fiber_research_v1/MATERIALS_FOLLOWUP_20261204.md).

## 이번 환경에서 수행한 검증

| 검사 | 결과 | 해석 |
| --- | --- | --- |
| Python 전체 unittest | **169개 통과** | 기존 회귀 + 도핑 계약/실 FEM 경로 검사 |
| JS 단위 검사 | **9개 통과** | STEP3 결과 계약, 설계·메시 비교, 도핑 입력 계약 |
| 기존 scalar M1 | **28/28 통과** | scalar 기준값/프리셋 경로 유지 |
| F fit vs 원문 Table I | **FAIL (절대 n 기준 2e-5)** | 1% F 최대 9.30977e-5, 2% F 최대 3.85692e-5; 허용오차 완화 없음 |
| F fit 경로 vs 같은 n의 constant FEM | 아래 두 모드 모두 차이 0 | 재료 n이 기존 FEM에 동일하게 연결됨을 확인; 물성 정확도 인증 아님 |
| 로컬 실제 Chromium | 실행 불가 | 환경에 Chromium 실행 바이너리가 없음. 로컬 화면 통과를 주장하지 않으며 CI 브라우저 검사로 별도 확인 |

### 실제 FEM 연결 비교

| 모드 | F 입력 Re(neff) | 같은 n constant Re(neff) | 절대 차이 | QEP 잔차 |
| --- | --- | --- | --- | --- |
| 1 | 1.467512706441 | 1.467512706441 | 0.00e+00 | 9.329e-15 |
| 2 | 1.467512579396 | 1.467512579396 | 0.00e+00 | 9.117e-15 |

입력은 합성 원형 가이드의 cladding만 문헌 F fit으로 바꾼 연구용 시험이다. 메시 생성과 두 번의 solve를 포함한 실측 시간은 **9.869 s**, 전체 프로세스 peak RSS는 **226.887 MiB**다. Python 3.12.16 / Linux-6.18.64-x86_64-with-glibc2.41, OPENBLAS/OMP 각각 1 thread. Worker 전용 메모리가 아니며 사용자의 PC/Colab 성능 보장이 아니다.

[수치·환경·출처 원자료](continuation_20261204/material_validation.json) · [Python 로그](continuation_20261204/python_tests.txt) · [JS 로그](continuation_20261204/js_tests.txt) · [scalar 회귀](continuation_20261204/scalar_regression.txt).

## 남아 있는 작업

1. 정확한 특수 CAD와 C6v 벡터 경계는 별도 구현/검증이 필요하다.
2. Ge 실리카 조성별 계수 및 PM 물성은 근거 있는 데이터가 필요하다. 현재 사용자 데이터 경로는 이 입력을 지원하되 인증하지 않는다.
3. F 원문 표 I/II 차이를 권위 있는 원문/측정으로 해소해야 한다. 문헌 계수 선택은 실험용이며 기본 25개 프리셋에 적용하지 않는다.
4. PCF/HCF 초저 누설손실, 실제 PM/MCF 정량 성능과 COMSOL 비교의 미완료 판정은 기존 검증 정책을 유지한다.

## GitHub 실제 실행 증거

- 재료/기본 Python 실행 정책: 구현 `bb615c1db4c87a6aade4174631f1e8128a57ad6d`, 기본 UI 차단 `337904590d47cd203dbfb999680d0c0669fdedb4`.
- [STEP3 실제 브라우저 검사 47291029683](https://github.com/kimheeseo/LSCNS/actions/runs/47291029683): **success**. 세 기존 JS 벡터 실행 버튼 기본 비활성, 실제 6성분 결과 선택, 도핑 입력 적용·stale 결과 제거, 불일치 결과 거절, 390 px 검사 포함.
- [과거 Yee 재현 검사 47291139277](https://github.com/kimheeseo/LSCNS/actions/runs/47291139277): **success**. 테스트 소스 `c8635463de1e5a84acf9541da178d43ee78a6130`에서만 선행 opt-in을 명시했다. 기본 사용자 화면에서 JS 벡터 실행을 다시 허용한 것이 아니다.
- [전체 물리 근거 게이트 47290464978](https://github.com/kimheeseo/LSCNS/actions/runs/47290464978): **failure**. 관측 판정은 V1/V4/V5/V8/V9 PASS, V2/V3/V6 NEEDS_EVIDENCE, V7 FAIL이다. 근거 무결성 검사는 성공했고, 엄격한 물리 수용 job은 의도한 대로 비영 종료했다. 이를 CI 오류로 숨기거나 PASS로 변경하지 않았다.
- Python 169개 통과는 위 로컬 로그의 실제 실행 결과다. 종합 연구 CI에는 더 긴 독립 기준 시험이 포함되므로 단위검사 성공과 구분한다.
- 새 [벡터 FEM Colab 실행 노트북](../universal_silica_v01/fiber_research_v1/Fiber_Vector_FEM_Colab.ipynb)은 JSON/일반 Python 셀 구문을 검사했다. Google Colab 서비스의 설치·실행 완료까지 주장하지 않는다. 동일 Python 코어는 이번 환경에서 실제 실행했다.
