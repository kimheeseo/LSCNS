# 400GbE Leaf–Spine Optical Cable Resilience

STEP 8 analytical extension · v0.8.3 · research index updated 2026-12-02

## 연구 자료 바로가기 (VMWARE 제외)

- **[연구 종합 정리 / STEP 1–8 / 논문 결과](research_summary/README.md)** — 기존 연구의 독립 인덱스. 연구 자료 전체를 MPO_Research 폴더로 이동했습니다.
- [STEP 8 물리 제약 Colab 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Physical_Optimization.ipynb) · [실행 결과](results/step8/latest/) · [실행 출처](results/step8/latest/provenance.json)
- [VMWARE 실습 자료 (별도)](../VMWARE/) · [Ver3 결과 ZIP](../VMWARE/ver3/exhaustive/mpo_107_results.zip) · [Ver4 결과 ZIP](../VMWARE/ver4/mpo_ver4_results.zip)
- [연구원 제공 알고리즘 비교 실행본](colab/MPO_GNS3_Algorithm_Comparison_executed.ipynb) · [실행본 Colab](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison_executed.ipynb) (기본 저장 결과 조회, 신규 재계산 아님)

STEP 8은 GitHub Actions nbclient 분석 결과가 저장되어 있습니다. Google 호스팅 Colab 자체 실행, 신규 GNS3 실구동 및 실물 광계측과는 구분합니다.


## 연구 목표 및 연결 방식의 의미 (2026-12-03)

**[연구 목표 · 첨부 그림 해석 · 선행 개념 · 논문화 방향](research_report/RESEARCH_OBJECTIVE_KO.md)**

![Leaf–Spine 집중형 및 분산형 비교](figures/leaf_spine_cabling_original.webp)

[재작성 SVG](figures/leaf_spine_cabling_concept.svg)

동일 4×24F 구성에서 트렁크 절단 후 잔여 업링크는 두 방식 모두 6개이나, Leaf 고립 수는 집중형 1개, 분산형 0개다(단일 24F-1 단선 이론값). 기존 SRLG 기반 연결 분산은 비교 기준으로 활용하며, 논문의 목표는 MPO 심수·설치 경로·복원력·광학 제약의 공동 평가 및 최적화다. 그림의 Case B 케이블 번호와 기존 CSV의 T2/T3 차이 및 다중 장애 결과는 상세 문서에 명시했다.

## Existing research documentation

This lab models a two-spine, four-leaf fabric with four server endpoints and eight 400 Gb/s uplinks. Cases A and B use the same four 24-fiber OS2 trunks. Case C uses eight 12-fiber OS2 cables. The static visualizer displays cable, tray, and panel dependencies and surviving two-hop paths.

- [2026-11-30 실행 검증](validation_report/EXECUTION_20261130.md) · [논문 검토 코멘트](research_report/PAPER_REVIEW_COMMENTS_20261130.md)
- [STEP 8 MPO 물리 제약 공동 비교 (모델 설명)](analysis/step8/README.md)
- [연구 진행 현황과 남은 과제](PROGRESS_KO.md)
- [한국어 설치·실행 매뉴얼](README_KO.md)
- [STEP 1 검증 보고서](validation_report/STEP1.md)
- [STEP 1 후속 검증 · MPO 극성과 DR4 손실](validation_report/STEP1_FOLLOWUP.md)
- [STEP 2 검증 보고서 · 실제 GNS3/FRR 및 ECMP](validation_report/STEP2.md)
- [STEP 2 실행 매뉴얼](gns3/step2/README.md)
- [STEP 3 장애 검증 보고서](validation_report/STEP3.md)
- [STEP 3 실행 매뉴얼](gns3/step3/README.md)
- [STEP 4 반복 계측 검증 보고서](validation_report/STEP4.md)
- [STEP 4 계측 데이터](results/step4/)와 [논문용 그래프](figures/step4/)
- [STEP 4 실행](gns3/step4/README.md) 및 [분석 방법](analysis/step4/README.md)
- [STEP 5 규모 확장 검증 보고서](validation_report/STEP5.md)
- [STEP 5 토폴로지 생성·재현](analysis/step5/README.md) 및 [BOM·장애 결과](results/step5/)
- [STEP 6 배치 최적화 보고서](validation_report/STEP6.md) 및 [구현·재현](analysis/step6/README.md)
- [STEP 6 논문 주제·선행연구](references/STEP6.md) · [비교 결과](results/step6/) · [그래프](figures/step6/)
- [STEP 7 통합 검증 보고서](validation_report/STEP7.md) · [연구 웹 앱](research/)
- [STEP 7 재현 코드](analysis/step7/README.md) · [논문 결과 정리](research_report/RESULTS_KO.md) · [오픈소스 비교](results/step7/opensource_summary.csv)
- [Colab + GNS3 비교 노트북](colab/README.md) · [Colab에서 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_GNS3_Algorithm_Comparison.ipynb) · [Colab 검증](validation_report/COLAB.md)
- [Colab 드래그·포트 연결 편집기](colab/editor/README.md) · [독립 Colab 편집 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb) · [편집기 검증](validation_report/COLAB_EDITOR.md)
- [광케이블 설계 및 극성](optical_cabling/DESIGN_KO.md)
- [선행연구 및 기술 근거](references/STEP1.md)
- [GNS3 native project](gns3/MPO-400G-SRLG-Lab.gns3)
- [GitHub Pages visualizer](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/)

The GNS3 lab is designed for FRRouting Docker and VPCS. The 400 Gb/s rate is a nominal input to the analytical model. Step 2 verifies the same logical topology on live GNS3 with FRRouting QEMU guests. The physical cable assemblies and optical insertion loss await hardware measurements.

Step 3 includes live GNS3 fault injection and recovery, a shared-risk resource library, and optical channel screening. The browser visualizer uses the analytical plans and links to the live experiment records.

Step 4 adds repeated fault telemetry, deterministic failure enumeration, weighted demand allocation, and reproducible paper figures.

Step 5 cross-validates the live S01 lab against NetworkX and compares speed, optical interface, trunk density, and shared route failures up to S07 (eight spines and 64 leaves).

Step 6 adds explicit dual-corridor SRLG assignments, feasibility checks, restricted S01 exact optimization, algorithm comparisons, and live Case D fault verification.
