# Changelog

## v0.4.1 — 2026-12-06 (KST)

- Ver4.0 스냅샷 유지, `ver4/detailed_design/`에 고심수 상세 포설 모델 추가. 7개 가상 구성, 56채널, 672심, 609개 단일 자원 장애(42개 랙 진입부 스트레스 포함).
- B48 분리형 기본 장애 최악 연결률 100%, 공유 경로 0%, 공유 랙 진입부 포함 50%. B24 분리 대비 트렁크 수/외피 주문 길이 50% 감소(가정 평면).
- Python/Colab 코드 셀 재실행, CSV 9개 바이트 일치, 결과 ZIP 11개 CRC 통과. 실제 제품 및 실물 검증은 미수행; 기존 GNS3 T3–6 교차검증 7개 대응 일치.

## Colab 루트 파일 이동 — 2026-12-06 (KST)

- 루트에 있던 두 실행본을 각각 Ver3 exhaustive 및 MPO_Research colab에 이동 정리. 실행 코드와 출력 보존, Colab 배지 링크 수정, 기존 재현용 노트북 및 ZIP 유지.

## Colab 결과 추가 보존 — 2026-12-06 (KST)

- Ver3 재첨부 ZIP은 기존 보존본과 완전히 동일하여 중복 저장하지 않음.
- Ver4 연구원 결과 ZIP 보존: CRC 통과, 8개 CSV 기존 결과와 바이트 단위 일치, SVG 포함.
- 독립 MPO_Research Colab 알고리즘 비교 실행본 보존 및 양쪽 연구 인덱스 연결. 신규 재계산 및 GNS3 실구동으로 간주하지 않음.

## v0.4.0-initial — 2026-12-06 (KST)

- 연구원 직접 실행한 Ver3 Colab 원본 및 ZIP 보존; 4개 CSV가 기존 결과와 바이트 단위 일치.
- Ver4 물리 모델 초기본: 6개 구성, 48개 포트 매핑, 576개 광섬유 매핑, 21개 케이블 조립체, 63개 단일 물리 장애 사례, BOM 및 GNS3 TEST 1–6 교차검증.
- Python/Colab 노트북 및 입력 스냅샷·CSV·SVG 추가. 48F/96F 상세 물리 경로·핀 배열·광손실 검증은 후속 과제; 현 단계는 가정 기반 분석.

## Ver3 보강 및 전수 분석 — 2026-12-06 (KST)

- TEST 1: 6쌍/30패킷 전수 성공, 평균 RTT 1.7408 ms, Leaf-1 BGP 및 ECMP 복원. 원시값과 장애 사진 보강.
- 107개 장애 링크 조합 전수 Python 계산 및 포함배제식 평균 검증; 지정 GNS3 6건 연결성 일치. Colab 노트북, Python 코드, 결과 CSV/SVG 추가.
- 실제 장애 확률, 정확한 수렴 시간, 반복시험 및 물리 MPO 제약 검증은 별도 과제.

## v0.3.0-test6 — 2026-12-06 (KST)

- TEST 6 완료: 96F 전체 8개 uplink Suspend, 명목 잔존용량 0%, 대표 Leaf 쌍 연결 유지율 0% (0/6).
- 장애 중 cross-leaf 0/30 Echo Reply (21 unreachable, 9 timeout), 동일 Leaf 내부 20/20. Resume 후 대표 6쌍 30/30, 평균 RTT 1.5286 ms.
- 전 Leaf BGP 8→0→8, RIB entries 15→3→15, 각 6개 원격 prefix의 2 next hops 복원. 상세 보고서, 장애 사진, CSV와 로드맵 수정.
- TEST 6 portable project 추가 보존: CRC 검사 통과, 14 노드·16 링크·Suspend 0, FRR 6개/VPCS startup 8개 확인. TEST 3 프로젝트 원본 유지.
- TEST 1 전 쌍/반복 검증, 수렴시간 계측, 프로젝트 재가져오기 및 재실행 미수행.

## v0.3.0-test5 — 2026-12-05 (KST)

- TEST 5 완료: Spine-1 방향 4개 uplink Suspend, 4/8 잔존(명목 50%), 대표 Leaf 쌍 6/6 도달(100%). TEST 4와 동일 명목용량에서 연결 유지율 6배.
- 최초 26/30 Ping 응답, 두 쌍 재시험 10/10; 초기 timeout 원인 미확인.
- 전체 Leaf BGP 8→4→8 Established, Leaf-1 ECMP 복구 관측. 장애/Resume 사진, 보고서와 CSV 갱신.
- TEST 6 미수행; 신규 portable project 미제공으로 기존 TEST 3 보존본 유지.

## v0.3.0-test4 — 2026-12-05 (KST)

- TEST 4 (48F Leaf 집중형) 완료: 4/8 uplink 잔존(명목 50%), 1/6 대표 Leaf 쌍 연결 유지(16.67% 이론 일치).
- 최초 3/30 Ping 응답; 잔존 L3–L4 재시험 5/5, 평균 RTT 1.4424 ms. 초기 timeout 원인은 미확인.
- Leaf-1/2 BGP 2→0→2, 원격 경로 6→0→6, ECMP 복구 확인. 사용자 첨부 GNS3 장애 사진과 상세 보고서, CSV 기록 추가.
- TEST 5–6 미수행, 신규 GNS3 portable project 미제공; 기존 TEST 3 프로젝트 원본 유지.

## v0.3.0-test3 — 2026-12-03 (KST)

- TEST 1–3 중간 실험 결과, GNS3 원본 프로젝트, 실제 집중형/분산형/복구 화면과 연결성 그래프 추가.
- TEST 2: 24F 집중형 3/6쌍(50%); TEST 3: 24F 분산형 6/6쌍(100%), 최종 재시험 30/30(평균 RTT 1.3255 ms).
- CSV 원시 RTT, BGP/ECMP, 연결성, 장애 시나리오 및 VPCS 재시작/Thread Starvation 기록 추가. 실제 400G 처리량·수렴 시간은 미측정.
- 원본 파일 ZIP CRC와 현재 노드 설정 확인. TEST 4–6 및 재가져오기/반복 시험은 미수행. Ver1/2 파일은 유지.

## v0.2.0 — 2026-12-02 KST

- Preserve exported project with IPv4/BGP/ECMP and all six FRR/eight VPCS startup configurations.
- Verify saved topology 14 nodes / 16 links; ZIP integrity pass.
- Document observed BGP 8/8 sessions, representative Leaf-1 ECMP 2 next hops, PC1 ICMP 40/40 (35/35 server-only).
- Add six console screenshots and IP, BGP, ECMP, ping CSV files.
- Import/restart, all-pairs and failure testing remain pending; no physical 400GbE performance claim.

## v0.1.0 — 2026-12-02 KST

- Initial Leaf-Spine topology, original project, topology image and link mapping preserved.
