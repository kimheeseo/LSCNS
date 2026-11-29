# STEP 2 · GNS3 / FRR 재현 방법

검증 프로필은 GNS3 2.2.55의 로컬 QEMU Compute, QEMU TCG, uBridge의 localhost UDP 링크를 사용합니다. 라우터 6대와 서버 4대가 모두 실제 Linux 게스트입니다. 게스트는 격리된 실험 토폴로지만 사용합니다. Step 1의 Docker/VPCS 프로필도 별도로 제공됩니다.

## 준비

Debian 13 x86-64 기준입니다. Python 3.10–3.12, QEMU system-x86, uBridge 0.9.19, Debian 커널과 헤드리스 게스트용 패키지가 필요합니다. uBridge는 [GNS3의 공식 소스](https://github.com/GNS3/ubridge/tree/v0.9.19)에서 `libpcap-dev`를 사용해 빌드합니다. 실제 검증 환경의 버전과 날짜는 [실구동 기록](../../results/step2/summary.json)에 적었습니다.

```bash
sudo apt-get install qemu-system-x86 qemu-utils linux-image-amd64 \
  busybox-static iproute2 frr iperf3 libpam-modules ipxe-qemu libpcap-dev
python3 -m venv .venv
.venv/bin/pip install gns3-server==2.2.55
cp gns3/step2/gns3.ini.example gns3-step2.ini
```

커널 경로는 사용 중인 Debian 커널 파일을 선택합니다. 이미지 생성기는 같은 커널 버전의 e1000 모듈과 호스트의 Debian 실행 파일을 묶습니다. 패키지 압축을 별도 경로에 해제해 실행할 경우 `--staging`에 그 경로를 지정할 수 있습니다. 빌드한 QEMU 게스트에는 이 프로젝트의 [FRR 설정](../../configs/step2/)이 포함됩니다.

```bash
python3 gns3/step2/prepare_guest.py \
  --kernel /boot/vmlinuz-6.12.117+deb13-amd64 --output gns3-work/guest
.venv/bin/gns3server --local --config "$PWD/gns3-step2.ini"
```

GNS3 서버가 실행 중인 동일 호스트의 별도 셸에서 아래를 실행합니다. `--local`을 사용하는 GNS3는 예제와 같이 루프백에 바인딩합니다. 출력 디렉터리는 실행마다 새로 지정합니다.

```bash
python3 gns3/step2/measure.py --server http://127.0.0.1:13080 \
  --images gns3-work/guest --qemu /usr/bin/qemu-system-x86_64 \
  --output gns3-work/step2-run01
```

실행 중 GNS3 API에서 만든 프로젝트는 서버에 남습니다. 종료 시 실험 노드를 정지합니다. `routing/`은 FRR과 Linux의 JSON 출력, `connectivity/`는 Ping·Traceroute, `ecmp/`는 두 업링크 PCAP 및 흐름별 집계, `traffic/`은 iperf3 원본 JSON과 요약 CSV입니다.

ECMP 전용 검증은 Host 1 → Host 3의 UDP 스트림 12개를 발생시켜 수신 서버 포트가 같고 송신 포트가 다른 흐름을 두 PCAP에서 확인합니다. 이 실행에서는 Linux IPv4 FIB의 L4 해시를 적용했습니다. 다중 경로 사용 여부가 기준이며, 50:50 배분은 요구 조건이 아닙니다. 
