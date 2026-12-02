# Changelog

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
