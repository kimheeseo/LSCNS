# 400GbE Leaf–Spine MPO 복원력 연구 진행 현황

| 단계 | 상태 | 결과와 다음 확인 항목 |
|---|---|---|
| STEP 1 · 토폴로지와 물리 계층 | 설계 완료 | 2 Spine × 4 Leaf, A/B/C MPO 배치, 포트·핀 매핑·BOM. 실물 팬아웃의 핀·키 극성과 1310 nm 삽입손실은 시료·계측기 확보 후 검증해야 함. |
| STEP 2 · BGP/ECMP | 실구동 검증 완료 | GNS3 QEMU/FRR에서 eBGP 8/8, 원격 프리픽스 이중 next hop 12/12, 두 Spine의 UDP 흐름을 PCAP에서 확인. Docker/VPCS 프로필 기동은 미실행. |
| STEP 3 · 장애 주입 | 구현 및 실구동 검증 | F01–F10, 중첩 SRLG, GNS3 장애 주입과 복구, 광손실 한도 기반 링크 판정. |
| STEP 4 · 정량 분석 | 분석 완료 | A/B/C 대표 장애의 반복 GNS3 계측, 전수 이론 분석, 용량·가용도 민감도, MATLAB 데이터와 논문용 그래프. Case D 결과는 STEP 6 이후 반영. |
| STEP 5 · 대규모 확장 | 분석 및 소형 교차검증 완료 | S01 실구동 교차검증 4/4, S07(8 Spine × 64 Leaf)까지 속도·BOM·트렁크·트레이 장애 비교. 대형 트래픽과 광 하드웨어 측정은 미실행. |
| STEP 6 · 배치 최적화 | 구현 및 소형 실구동 검증 | 9개 비교 알고리즘, 제한된 S01 정확 기준, Case D 자원 5건 실구동, S07·민감도·논문용 그림. 신규 알고리즘 우위는 미확인. |
| STEP 7 · 통합 결과 | 대기 | 케이블 비용·길이·신뢰성 비교, 목표 10,000회 Monte Carlo 및 민감도 및 최종 학술 보고서, 기존 도구 연동. |

[STEP 1 보고서](validation_report/STEP1.md) · [STEP 1 후속 광설계 검증](validation_report/STEP1_FOLLOWUP.md) · [STEP 2 실구동 보고서](validation_report/STEP2.md) · [STEP 3 장애 검증 보고서](validation_report/STEP3.md)

[STEP 4 검증 보고서](validation_report/STEP4.md) · [계측·이론 데이터](results/step4/) · [논문용 그래프](figures/step4/)

[STEP 5 검증 보고서](validation_report/STEP5.md) · [규모별 데이터](results/step5/) · [생성 도구](analysis/step5/README.md)

[STEP 6 보고서](validation_report/STEP6.md) · [논문 주제](references/STEP6.md) · [Case D 연결표](results/step6/case_d_s07_connections.csv)
