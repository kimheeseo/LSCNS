# STEP 3 장애 주입 검증 보고서 · v0.3.0

2026-11-29 KST · 400GbE Leaf–Spine 광케이블 배치 및 장애 복원력 연구

## 수행 범위

GNS3 2.2.55, QEMU 10.0.13 TCG, uBridge 0.9.19와 FRRouting 10.3으로 구동한 2 Spine × 4 Leaf 실험망을 사용했습니다. 라우터 6대, Linux 호스트 4대, 업링크 8개, 액세스 링크 4개입니다. 검증 시점은 16:22:31–16:27:29 KST입니다. 9초를 목표로 장애를 유지했고, 기준 시각은 마지막 주입 API 응답입니다. 캐리어 복제 검증은 두 프로젝트에서 이어서 수행하고, 패킷 차단 대조군은 별도 프로젝트에서 기동했습니다. 시작 지연 0.25초, BGP keepalive/hold 1초/3초, BFD 비활성을 적용했습니다.

- [장애 주입·복구 코드](../gns3/step3/run_faults.py)와 [재현 매뉴얼](../gns3/step3/README.md)
- [F01–F10 시나리오](../failure_models/scenarios.json)와 [A/B/C SRLG 데이터베이스](../failure_models/srlg.json)
- [채널 손실·전력 스크리닝 코드](../failure_models/optical.py)와 [브라우저 시각화](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/)
- [이벤트 원본](../results/step3/)과 [결과 CSV](../results/step3/summary.csv)

## 실제 장애·복구 결과

| 실행 | 대상 | 장애 업링크 | 장애 중 서버 쌍 | 복구 후 |
|---|---|---:|---:|---:|
| [B-F01](../results/step3/carrier-links/B-F01/events.jsonl) | S1L1 | 1 | 6/6 | 6/6 |
| [B-F02](../results/step3/carrier-links/B-F02/events.jsonl) | T1 | 2 | 6/6 | 6/6 |
| [A-F02](../results/step3/carrier-links/A-F02/events.jsonl) | T1 | 2 | 3/6 | 6/6 |
| [B-F03](../results/step3/carrier-links/B-F03/events.jsonl) | T1, T4 | 4 | 2/6 | 6/6 |
| [B-F04](../results/step3/carrier-links/B-F04/events.jsonl) | TRAY-W | 4 | 1/6 | 6/6 |
| [B-F05](../results/step3/carrier-links/B-F05/events.jsonl) | PP-SW | 4 | 1/6 | 6/6 |
| [B-F06](../results/step3/carrier-switches/B-F06/events.jsonl) | Spine-1 | 4 | 6/6 | 6/6 |
| [B-F07](../results/step3/carrier-switches/B-F07/events.jsonl) | Leaf-1 | 2 | 3/6 | 6/6 |
| [B-F08](../results/step3/carrier-switches/B-F08/events.jsonl) | Leaf-1:eth0 | 1 | 6/6 | 6/6 |
| [B-F09](../results/step3/carrier-switches/B-F09/events.jsonl) | S1L1, S1L4, S2L2 | 3 | 4/6 | 6/6 |
| [B-F10](../results/step3/carrier-switches/B-F10/events.jsonl) | S1L1 | 1 | 6/6 | 6/6 |
| [B-F10-control](../results/step3/carrier-switches/B-F10-control/events.jsonl) | S1L1 | 0 | 6/6 | 6/6 |
| [B-F01 · 캐리어 유지](../results/step3/packet/B-F01/events.jsonl) | S1L1 | 1 | 6/6 | 6/6 |

장애 유지 중 표의 서버 쌍 수는 eBGP 피어 상태가 해당 장애의 기대 상태가 된 뒤 방향을 고정한 6쌍의 ICMP Ping 스윕으로 확인한 수치입니다. 복구 시나리오마다 정상 eBGP 8개와 6쌍의 연결을 다시 확인했습니다. 시험한 각 조건은 1회이며, 연결이 유지된 배치에서도 장애 직후 패킷 손실과 강건성을 측정하려면 STEP 4의 연속 트래픽 검증이 필요합니다.

### 중첩 SRLG

TRAY-W, WEST 및 PP-SW는 검증 모델에서 같은 링크 4개를 공유합니다. T1과 T2가 별개 MPO 케이블이어도 이 공통 위험을 공유합니다. 이 자원들을 복합 지정하면 같은 링크를 중복 주입하지 않고 집합으로 결합합니다. F07 Leaf 중단의 경우 액세스 링크도 영향 목록에 포함하며 API로 해당 스위치 노드를 실제 중단했습니다. F08은 개별 광트랜시버 포트의 신호 상실을 단일 링크 장애로 대리했습니다.

### GNS3 Suspend의 두 가지 동작

| QEMU 프로필 | S1L1 양단 Linux 플래그 | 마지막 주입 응답부터 피어 변경 관측 | 복구 시작부터 6쌍 Ping 회복 관측 |
|---|---|---:|---:|
| 캐리어 복제 | `UP` 유지, `LOWER_UP` 해제 | 1.31초 | 3.12초 |
| 패킷만 차단 | `UP` 및 `LOWER_UP` 유지 | 3.04초 | 2.50초 |

캐리어 복제 방식에서 QEMU의 `LOWER_UP` 플래그가 내려갔고, 포트의 관리 상태 `UP`은 유지됐습니다. 복제를 끈 경우 `LOWER_UP`이 유지된 채 BGP 피어가 내려갔습니다. 피어 변경 시점은 3초 hold 타이머에 부합했습니다. 인터페이스와 피어 상태는 같은 스냅샷에서 관측했으며, 표의 초 단위 값은 샘플링과 API 지연이 포함된 단일 실행의 관측값입니다. [GNS3 Link Control](https://docs.gns3.com/docs/using-gns3/beginners/link-control) · [GNS3 v2.2.55 QEMU 구현](https://github.com/GNS3/gns3-server/blob/v2.2.55/gns3server/compute/qemu/qemu_vm.py)

## 광손실 이벤트

레인 모델은 광섬유 감쇠·커넥터 접속쌍·융착·굽힘·추가 손실을 합산합니다. 채널 3.0 dB 한도와 수신 평균 전력 하한·과입력, 수신 OMA와 SECQ 기반 감도를 각각 비교합니다. 평균 수신 하한은 Cisco 표의 참고 기준이며, OMA 외삽에는 송신 OMA 0.5 dBm과 SECQ 1.4 dB를 연구 입력으로 가정했습니다. FS의 DR4 감도 모델 `max(−3.9, SECQ−5.3)`을 사용합니다. [Cisco DR4 데이터시트](https://www.cisco.com/c/en/us/products/collateral/interfaces-modules/400g-qsfp-transceiver-modules-ds.html) · [FS DR4 레인 감도식](https://resource.fs.com/mall/resource/qdd-dr4-400g-data-sheet.pdf)

| Case B S1L1 조건 | 모델 손실 | 채널 여유 | GNS3 적용 |
|---|---:|---:|---|
| 기준 채널 +0.90 dB | 2.9224 dB | +0.0776 dB | 링크 유지, Suspend 요청 0건 |
| 기준 채널 +1.10 dB | 3.1224 dB | −0.1224 dB | S1L1 Suspend 후 자동 복구 |

모델의 판정만 GNS3 이벤트에 전달했습니다. 광전파, BER, 실제 트랜시버 경보와 팬아웃 조립품의 1310 nm 삽입손실은 현장 시험 범위입니다.

## 검증·호환성·남은 작업

- **PASS** Python 자동 테스트 17/17, 브라우저 시각화 스크립트와 모델 상호작용 검증, GNS3 기본 행렬 13/13. 13조건 모두 정상 복구를 확인했으며, 설계상 기대한 장애 중 서버 연결 쌍 수 대비 관측 오차는 0쌍입니다.
- **실패 이력** 최초 GNS3 Suspend 직후의 단일 표본에서는 QEMU 캐리어가 아직 올라와 있었습니다. 상태 전이를 반복 관측하도록 수정했습니다. 재실행 시 기존 프로젝트 이름과 충돌해 프로젝트 식별자 접미사를 추가했습니다. 스위치 중단 응답에서 이전 상태가 보인 경우 컨트롤러 상태를 다시 조회하도록 수정했습니다. 복구 중 eBGP가 먼저 Established가 되고 핑 전체가 아직 응답하지 않은 사례가 있어 두 지표를 분리해 첫 일치 스윕을 기록했습니다.
- **호환성** STEP 2의 토폴로지와 주소, 기본 QEMU 캐리어 복제 동작을 유지했습니다. STEP 1의 A/B/C 케이블·트레이 직접 선택도 공개 페이지에 남아 있습니다.
- **NOT RUN** Case C의 기본 F 시나리오 및 임의 복합 SRLG의 실구동 표본은 이번 행렬에 포함되지 않았습니다. Case C 모델과 복합 SRLG 합집합을 자동 테스트했습니다. Docker/VPCS 프로필 기동과 실제 DR4 광계측도 남아 있습니다.
- STEP 4에서 연속 트래픽과 목표 시나리오당 30회 반복으로 처리량·손실·RTT·지터의 시계열, BGP 변경과 서비스 회복 시간 분포, 용량·연결성 지표를 비교합니다. 대규모 확장, Case D 최적화 및 비용·신뢰성 통합은 [진행 현황](../PROGRESS_KO.md)에 정리했습니다.
