> **2026-12-04 · STEP 1–3 재개:** [현재 지원·미완료 점검표](../validation_report/STEP1_3_CONTINUATION_20261204.md) · [선택형 도핑 재료 입력/출처](fiber_research_v1/MATERIALS_FOLLOWUP_20261204.md). 기본 scalar v0.7.1과 기존 25개 프리셋은 유지합니다. F 문헌 fit은 재현 검사 FAIL이며 제품 물성으로 인증하지 않습니다.

> **v0.8.10 · STEP8 (2026-11-20):** [안정 API/실행·공식·한계](./fiber_research_v1/STEP8_V0810.md) · `lswave/` 계층을 추가하고 기존 파일/CLI를 유지했습니다. 실제 FEM 결과에 입력/실행 옵션 hash·솔버 버전·UTC 시각·계산 근거·물질 지도를 담습니다. 웹 STEP8에서 가져오기/무효화/변조 검사를 제공합니다. STEP7의 V2·V3·V6 근거 필요와 V7 FAIL은 유지합니다.

> **2026-11-20 · v0.8.9 STEP7:** [검증 탭](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#research-validation-v089) · [검증표](../validation_report/STEP7_V089_VERIFICATION_20261120.md) · [실행·CSV](fiber_research_v1/STEP7_V089.md). V1–V9 상태/허용오차, 실제 FSM/ARF 스캔, COMSOL CSV 자동 오차표를 추가했습니다. 전체 검증은 미완료이며 근거 없는 PASS를 만들지 않습니다. STEP8 구조 변경은 보류합니다.

> **2026-11-20 · v0.8.8 STEP6:** [툴](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#research-step6-v088) · [실행법/출처](./fiber_research_v1/STEP6_V088.md) · [검증표](../validation_report/STEP6_V088_VERIFICATION_20261120.md). 굽힘·PM·MCF 실 FEM, 접속 근사, grid/Pareto와 별도 DGD 경로를 추가했습니다. 정량 물리 인증/PCF V2·V6는 미완료 항목을 구분합니다.

> **2026-11-19 · STEP4 v0.8.6 / STEP5 v0.8.7:** [툴](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#research-step5-v083) · [STEP4 검증](../validation_report/STEP4_V086_VERIFICATION_20261119.md) · [STEP5 검증](../validation_report/STEP5_V087_VERIFICATION_20261119.md) · [실행법](./fiber_research_v1/). 실제 Gauss 물리량/장·퇴화 부분공간 추적과 벡터 Maxwell Bloch PWE, cutoff/k 수렴 및 finite FEM handoff를 추가했습니다. HCF 극소 손실과 complete bandgap은 미인증이며 모르는 재료값은 TODO입니다. 기존 scalar/Yee/Colab 자산과 scalar Bloch 경로를 유지합니다.

> **2026-11-19 · STEP 3 v0.8.5 적용:** [웹 벡터 FEM 패널](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#research-step3-v085) · [혼합 Maxwell 솔버·실행법](./fiber_research_v1/) · [독립 기준 검증표](../validation_report/STEP3_V085_VERIFICATION_20261119.md) · [알고리즘·출처](../validation_report/STEP3_V085_ALGORITHM_20261119.md) · [한계](../validation_report/STEP3_V085_LIMITATIONS_20261119.md). STEP 1·2 바로가기/메시 뷰어를 연결하고 Nédélec/H1 1·2차, 복소 β² shift-invert, PML/SBC, 독립 편광·장 추적을 보완했습니다. V1/V4/V5는 **명시한 합성 원형 기준 시험에서 PASS_SCOPED**이며 일반 PCF/HCF 극소 손실 인증은 아닙니다. 기존 scalar v0.7.1·Yee·Colab 자산은 보존합니다. 아래 항목은 각 기존 모듈의 이력입니다.

> **2026-11-19 · STEP 1·2 v0.8.4:** [설계·메시 보완](./fiber_research_v1/) · [실행 검증표](../validation_report/STEP1_2_V084_VERIFICATION_20261119.md) · [한계 보고서](../validation_report/STEP1_2_V084_LIMITATIONS_20261119.md). 기존 웹 scalar v0.7.1과 벡터 솔버는 유지하며, 25개 기본 메시의 벌크 파장 기준 미달을 명시하고 엄격 메시 옵션을 추가했습니다.

> **2026-11-18 · STEP 0 감사 승인 / STEP 1–3 연구용 광섬유 확장:** [검증·승인 보고서](../validation_report/STEP1_3_IMPLEMENTATION_STATUS_20261118.md) · [A–H / 25개 JSON 프리셋과 Python Gmsh/Nédélec FEM](./fiber_research_v1/) · [기존 웹에서 JSON 편집 및 Python 결과 보기](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#research-fiber-v1). CI 기본 스모크 통과와 FEM 물리 검증(HE11/PML 누설손실/밴드갭·PM)은 별개이며 미검증 범위를 명시합니다.

## HCF Complex Scalar FEM + PML (2026-11-04)

[기존 웹의 HCF FEM 결과 뷰어](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#hcf-fem) · [Colab 복소 FEM 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/COMSOL/universal_silica_v01/hcf_complex_fem/HCF_Complex_FEM_Research.ipynb) · [소스·검증 결과](hcf_complex_fem/) · [수렴 검증 보고서](hcf_complex_fem/VALIDATION_REPORT.md). 중첩 튜브 HCF의 실제 2D **Scalar FEM + complex PML** 고유값 및 파장별 국소 공진/반공진 후보 계산. **Full-vector Maxwell FEM 미구현, PML/메시 수렴 실패, 손실 dB/km 미검증**. 웹은 Colab 결과 Import/시각화만 수행하며 입력 변경 때 FEM 자동 재계산하지 않음.

## 2026-11-04 · 3D WebGL 애니메이션 추가

[기존 웹에서 3D 전파 애니메이션 실행](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#fiber-3d) · [3D 인터랙티브 렌더러](web/fiber_3d_webgl.mjs) · [설명·검증](web/fiber_3d_webgl/README.md). xy/z BPM 시뮬레이션의 **실제 계산된 강도 결과**를 WebGL2 3D 점군으로 표시합니다. 마우스 회전·확대·자동 회전 및 애니메이션, 2D 화면 전환이 가능합니다. 구조는 입체이지만 수치해석은 **2+1D Scalar BPM**으로, 3D Maxwell/FEM/HCF 전파손실 계산은 아닙니다.

## 3D 광섬유 구조 및 실제 Beam Propagation — 2026-11-04

[▶ 기존 웹의 3D Fiber / Propagation](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/#fiber-3d) · [Colab 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/COMSOL/universal_silica_v01/propagation_3d/Universal_Silica_Fiber_3D_Propagation.ipynb) · [소스/검증](propagation_3d/README.md). 축방향 전파는 **2+1D Scalar FFT BPM**, 3D 구조는 단면 압출 표시. Solid silica 4종 전파, HCF 튜브 3D 도식 지원. **3D Full-vector Maxwell FEM 및 HCF 누설손실 계산 아님.**

## Full-vector 2D Eigenmode — 유효굴절률/MFD/Aeff 업그레이드 (2026-11-04)

[Colab 실제 Full-vector FDFD 실행](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/COMSOL/universal_silica_v01/full_vector/LS_Full_Vector_Fiber_v0_1.ipynb) · [소스·결과](full_vector/) · [웹 Full-vector 결과 보기](web/#full-vector-tool) · [정밀도/제약 보고서](full_vector/VALIDATION_REPORT.md). 독립 2D 결합 벡터 H 모드로 neff를 계산하며 Ex/Ey/Ez를 복원한 뒤 MFD 및 Aeff를 2D 수치 적분합니다. 기존 원형 Scalar FEM은 유지합니다. **Full-vector FDFD ≠ Full-vector FEM, HCF 누설손실/PMD 인증 미구현.**

## 2026-11-03 추가 — Velamuri 논문 기반 2D 스칼라 FEM/PML 굽힘모드 연구

- [**Python/SciPy 2D FEM + 복소 PML Colab 노트북**](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/COMSOL/universal_silica_v01/bending_fem/Velamuri_Bend_2D_PML.ipynb)
- [**해석 소스 및 README**](bending_fem/) · [검증 보고서](bending_fem/VALIDATION_REPORT.md) · [시험 실행 데이터](bending_fem/example_validation.json)
- **참고:** 2D 굽힘손실 해석 코드는 연구자료로 보존하며, 웹 도구의 감쇠·굽힘손실 기능은 요청에 따라 제거했습니다.

**구분:** 기존 웹의 1D LP01 모드 솔버와 독립적으로, Python에서 2D 삼각형 P1 FEM으로 실제 복소 모드 고유값을 계산합니다. 웹 툴은 해당 굽힘손실 JSON 화면을 더 이상 제공하지 않습니다. 과거 계산 JSON과 보고서는 GitHub에 보존됩니다. **논문의 Full-vector EWFD·GEBT는 아직 구현되지 않았고**, 2D 시험 사례의 메시·PML 2% 조건도 실패했습니다(각각 4.729%, 3.507%). **실제 광섬유 굽힘손실 검증값으로 사용 금지**입니다.

## 웹 UI v0.2 — Python 없이 GitHub Pages에서 실제 FEM 실행

[**▶ Universal Silica Fiber Workbench 실행**](https://kimheeseo.github.io/LSCNS/COMSOL/universal_silica_v01/web/) · [미리보기](web/ui_preview_baseline.png) · [사용 안내](web/README.md) · [검증 결과](web/VALIDATION_REPORT.md) · [기본 시뮬레이션 CSV](web/results/baseline_summary.csv)

브라우저 JavaScript로 원형 축대칭 **Scalar LP01 Radial FEM**을 계산하며 Step-index·Graded-index·Trench-assisted·Multilayer 입력, 파장 스윕, 메시 수렴, PNG·CSV·JSON 저장을 제공합니다. 브라우저에서 입력을 바꾸어 계산한 결과는 **자동으로 GitHub에 커밋되지 않고** 파일 다운로드로 저장합니다. 실제 상용제품 인증 및 Full-vector FEM/MCF/HCF는 지원하지 않습니다.

# Universal Silica Fiber FEM Lab — v0.1 (Google Colab)

[![Open in Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/COMSOL/universal_silica_v01/Universal_Silica_Fiber_v0_1.ipynb)

**실리카 광섬유 단면 설계 → FEM 모드 해석 → 광특성·분산·메시 수렴성 보고서**의 첫 번째 버전입니다.

## 사용 방법
1. 위 **Open in Colab** 링크를 엽니다.
2. `런타임 → 모두 실행`으로 저장된 기본 예시를 재계산합니다.
3. `2. 입력 모델`에서 `profile`을 `step`, `graded`, `trench`, `multilayer` 중 선택하고 재료 파라미터를 수정합니다.
4. 결과표·모드 단면·파장별 D·FEM 메시 수렴을 검토합니다.
5. 출력 폴더의 `Universal_Silica_Fiber_Output.zip`에서 CSV·JSON·PNG를 내려받을 수 있습니다.

독립 실행 소스: [`universal_radial.py`](universal_radial.py). 기본 실행 결과: [`Universal_Silica_Fiber_Output.zip`](Universal_Silica_Fiber_Output.zip). 수치 검증 및 한계: [`VALIDATION_REPORT.md`](VALIDATION_REPORT.md).

## 지원 범위
| 구분 | v0.1 상태 |
|---|---|
| Silica Step-index 원형 단일코어 | **실제 radial P1 FEM** + 독립 LP01 Bessel oracle |
| Graded-index | **실제 radial P1 FEM**, α 파라미터 직접 입력 |
| Trench-assisted | **실제 radial P1 FEM**, 트렌치 위치·Δn 입력 |
| 다층 원형 실리카 | **실제 radial P1 FEM**, 반경·층 Δn 배열 입력 |
| 광학 출력 | neff, LP01 모드, Petermann-II 및 2차모멘트 MFD, Aeff, gamma(가정 n2), D(5-point finite difference) |
| 실제 비원형 2D 형상·MCF | **미지원**, 기존 별도 M8 2코어 솔버 존재 |
| NANF/ARF HCF · PCF | **미지원**, full-vector FEM + PML 필요 |
| 편광/복굴절·굽힘·누설손실 | **미지원** |

`n_clad(λ)`는 순수 실리카 Sellmeier, 모든 지역 Δn은 **파장 독립 상수**라는 가정입니다. 도핑 Ge/F별 고유 Sellmeier, 열·응력 의존성, 실제 제품 측정 굴절률 분포는 구현되지 않았으므로 제조사 G.652/G.654/G.657 적합성 검증에 사용하면 안 됩니다.

## 정확도 정책
- 계산영역 외벽은 가상 Dirichlet 경계이며 **실제 125 µm 외경/클래딩 경계가 아님**.
- `Step-index`이고 V<2.405이면 독립 Bessel LP01 해석해와 비교합니다.
- 나머지 단면 구조는 메시·영역·파장 미분 간격 테스트만 수행하며 독립 논문/COMSOL 데이터 기반 정확도 검증은 **별도 과제**입니다.
- 저장된 그래프는 수치해석 결과이며, 축대칭 2D 모드 그림은 계산된 **radial FEM 필드를 회전시킨 시각화**입니다. 2D full-vector FEM은 아닙니다.

## 다음 단계 계획
- v0.2: 실제 굴절률 측정 CSV 업로드, 분산 물성 데이터, LP0m/LP1m 고차 모드, 설계 파라미터 스윕.
- v0.3: Gmsh 기반 2D interface-conforming FEM, 2D 형상 도구, 2-core MCF.
- v0.4: Full-vector Maxwell + complex neff + PML + leakage / bending models.
- v0.5: NANF/ARF HCF, PCF, PMF, 제조사 독립 기준과 비교하는 벤치마크.

**최종 목표가 모든 실리카 기반 구조를 다루는 것이지, v0.1에서 이미 모두 지원한다는 의미는 아닙니다.**

