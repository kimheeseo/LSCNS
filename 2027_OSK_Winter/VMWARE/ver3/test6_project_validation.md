# TEST 6 portable project 정적 검증

- 검증일: 2026-12-06 (KST)
- 업로드 원본 파일명: v0.3.0-test6.gns3project_261206.gns3project
- 저장 파일명: [v0.3.0-test6.gns3project](v0.3.0-test6.gns3project) (파일명만 표준화, 바이트 무변경)
- 크기: 223,869 bytes
- SHA-256: `8a1aad03483a15a5f0279ee80c22c0af1ff1157a45e67da335473f86c3698196`
- Git blob SHA: `6277b83788ae5e3f990639cec19040e70cc848f9`
- 프로젝트 내부 이름: DCI_Leaf_Spine_MPO_v0 (원본 유지), GNS3 2.2.61

| 검증 항목 | 결과 |
|---|---|
| ZIP CRC 검사 | 통과 |
| 노드 수 | 14: Spine 2, Leaf 4, VPCS 8 |
| 링크 수 | 16: Spine–Leaf 8, Leaf–VPCS 8 |
| Suspend 상태 링크 | 0 (모두 해제) |
| 링크 filters | 16개 모두 비어 있음 |
| 현재 노드 FRR 설정 | 6/6, Spine AS 65000, Leaf AS 65101–65104 |
| BGP neighbor 설정 | Spine 각 4, Leaf 각 2 |
| maximum-paths | 각 FRR 2 |
| VPCS startup.vpc | 8/8, IP 및 gateway 저장 |
| 실제 GNS3 재가져오기/기동 | 미수행 |

원본에 현재 노드 외 과거 Docker 노드 디렉터리 12개가 포함되어 있으나 수정하거나 삭제하지 않았다. 이 검증은 저장 상태에 대한 정적 검사이며 실행 성공, 수렴 시간 및 광학 처리량을 보장하지 않는다. [TEST 6 실험 보고서](test6_report.md)의 실제 콘솔 관측과 구분한다.

## 다음 작업

1. 최신 프로젝트를 별도 사본으로 Import portable project 후 GNS3에서 기동하여 BGP 8/8, ECMP 및 대표 6쌍 Ping 재현.
2. TEST 1의 단일 Spine-1–Leaf-1 uplink Suspend 조건에서 대표 6쌍 Ping(30개) 전수 확인. Resume 및 BGP/ECMP 복구.
3. 1/2/4/8개 링크 장애 조합 107개를 Python으로 전수 계산하고 동일 잔존 명목용량에서 연결 유지율의 범위, 최악/최선 조합을 비교. 대표/최악 조건의 GNS3 추가 교차 검증 및 반복 시험은 별도 수행.
4. Ver4에서 기존 물리 MPO 모델과 SRLG–논리 링크 매핑 연동.
