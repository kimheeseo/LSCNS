# STEP 3 · GNS3 장애 주입 재현

[STEP 2 실행 환경](../step2/README.md)으로 GNS3 2.2.55 서버와 Linux/FRR QEMU 게스트를 준비합니다. 실행기는 매번 별도 프로젝트를 생성합니다. 실행마다 새 출력 경로를 지정합니다.

```bash
python3 failure_models/plans.py
python3 gns3/step3/run_faults.py --server http://127.0.0.1:13080 \
  --images gns3-work/guest --qemu /usr/bin/qemu-system-x86_64 \
  --output gns3-work/step3-suite --start-delay 0.25 --hold 9
```

기본 검증 행렬에는 Case B의 F01–F10, A의 T1 단선, 광손실 한도 이내 대조군, 캐리어 변화 없는 단일 링크 Suspend가 포함됩니다. 예를 들어 Case A의 T2 케이블을 10초간 단선하려면 위 명령에 `--case A --scenario F02 --target T2 --hold 10`을 붙입니다. Case C에는 공용 MPO 트렁크와 패치 패널이 없으므로 F02·F03·F05가 적용 대상에서 빠집니다.

- `--resource TRAY:TRAY-W --resource PANEL:PP-SW`처럼 서로 겹치는 자원을 동시에 지정할 수 있습니다. 같은 링크는 한 번만 조작합니다.
- `--target`으로 스위치명, 링크 ID, 트렁크 ID, 트레이 ID, 패널 ID 또는 `Leaf-1:eth0` 같은 트랜시버 포트를 선택합니다. F03은 서로 다른 두 트렁크 ID를 지정합니다.
- `--seed`와 `--count`는 F09의 링크 표본을 재현합니다. F10의 경우 `--extra-db`, `--connector-db`, `--splices`, `--bend-db`로 추가 감쇠와 기초 손실을 변경합니다.
- `--carrier replicate`에서 QEMU 링크 Suspend에 따른 게스트 캐리어 변화를 관측합니다. `--carrier packet-only`는 스위치 중단 시나리오를 제외한 Suspend 이벤트에서 캐리어 업 상태를 유지합니다. BFD는 비활성이며 eBGP keepalive/hold는 1초/3초입니다.
- 여러 링크를 변경할 때 컨트롤러 PUT을 순차 발행합니다. 자원별 요청·응답을 남기며 그룹 장애의 기준 시각은 마지막 주입 응답입니다. 목표 유지 시간은 그 응답부터 복구 요청까지입니다. 관측 시간이 길면 유지 시간이 목표를 넘을 수 있습니다.
- 종료 또는 관측 오류 시 요청한 링크의 Suspend를 해제하고 중단시킨 스위치를 다시 기동하도록 복구를 시도합니다. 복구 요청과 실패는 JSONL에 기록됩니다. 실행기는 마지막에 자신이 만든 프로젝트의 노드를 정지합니다.

`summary.csv`의 시간은 피어 상태와 서버 쌍이 기대값에 도달한 첫 관측 시점을 나타냅니다. 같은 호스트의 monotonic 시계를 사용하며 로그에는 UTC도 포함합니다. 순차 Ping 스윕과 API 지연이 반영되어 있습니다. [실구동 파일](../../results/step3/) · [시나리오 라이브러리](../../failure_models/scenarios.json) · [SRLG 데이터](../../failure_models/srlg.json)
