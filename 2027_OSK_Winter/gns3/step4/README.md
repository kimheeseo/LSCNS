# STEP 4 · GNS3 반복 계측 재현

[STEP 2 실행 환경](../step2/README.md)을 사용합니다. Debian x86-64에서 실험 전용 UDP/TCP 프로브를 정적 빌드하고 새 initramfs로 패키징합니다. GNS3는 루프백에 바인딩한 개발용 서버를 사용합니다.

```bash
mkdir -p gns3-work
gcc -O2 -Wall -Wextra -Werror -static gns3/step4/probe.c -o gns3-work/mpo-probe
python3 gns3/step2/prepare_guest.py \
  --kernel /boot/vmlinuz-6.12.117+deb13-amd64 --output gns3-work/step4-guest \
  --probe gns3-work/mpo-probe
python3 gns3/step4/measure.py --server http://127.0.0.1:13080 \
  --images gns3-work/step4-guest --qemu /usr/bin/qemu-system-x86_64 \
  --output gns3-work/step4-main --repeats 30 --path-control
```

기본 실행은 A의 T1, B의 T1과 공용 서쪽 트레이, C의 S1L1 직결 케이블을 비교합니다. 두 실험망을 병렬 생성하고 조건의 실행 순서는 시드 20261129로 섞습니다. 실험망을 하나씩 사용하려면 `--workers 1`을 지정합니다. 캐리어 상태 복제를 사용하고 BGP keepalive/hold는 1초/3초, BFD는 비활성입니다. 기본 장애 유지 목표 3.75초는 마지막 주입 API 응답을 기준으로 합니다. 각 실험에 실제 API 응답과 eBGP 스냅샷을 기록합니다.

각 무방향 서버 쌍에서 10 Hz, 1,024바이트 UDP 에코를 시도합니다. Host 1→3에는 별도의 저부하 TCP 스트림을 올려 Linux `TCP_INFO`의 누적 재전송 및 데이터 세그먼트를 샘플링합니다. UDP 손실 지표는 250 ms 이내의 왕복 에코 미응답이며, 단방향 패킷 손실률에는 해당하지 않습니다. `--path-control`은 B의 T1을 끊어 둔 상태에서 살아남은 S2L1의 12개 iperf3 흐름을 PCAP으로 확인합니다.

복구 관측창을 늘려 A의 T1 및 B의 트레이만 별도로 반복하는 예입니다. 이 실행은 기본 실험과 관측창이 다르므로 별도의 통계로 보고합니다.

```bash
python3 gns3/step4/measure.py --server http://127.0.0.1:13080 \
  --images gns3-work/step4-guest --qemu /usr/bin/qemu-system-x86_64 \
  --output gns3-work/step4-extended --conditions A_F02 B_F04 \
  --repeats 8 --probe-seconds 15 --start-number 101
```

원본 폴더의 `experiment.json`, `capture_counts.json`, 프로젝트 ID, `actions.jsonl`과 `*.jsonl.gz`에는 재현에 필요한 설정과 계측 내용을 담았습니다. 두 프로젝트에서 검증된 조건 수, 실패 상세 및 수치를 [STEP 4 검증 보고서](../../validation_report/STEP4.md)에서 확인할 수 있습니다.
