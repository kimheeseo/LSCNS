# STEP 5 · 규모 확장 도구

[검증 보고서](../../validation_report/STEP5.md) · [생성 결과](../../results/step5/)

저장소의 `2027_OSK_Winter/MPO_Research/`에서 Python 3.10+ 가상 환경을 사용합니다.

```bash
python -m pip install -r analysis/step5/requirements.txt
python analysis/step5/generate.py tables
python analysis/step5/generate.py topology --size S07 --optic 400-DR4 \
  --fibers 24 --layout B --output /tmp/s07_400dr4_24f_b.json
```

`tables --output PATH`는 6개 비교 CSV를 지정 경로에 생성합니다. `topology`는 스위치·링크 ID와 링크 속도, 트레이 및 트렁크에 속한 링크를 JSON으로 내보냅니다. `--mode fixed_target`은 동일 목표 용량 설계를 출력합니다. `--super-spines 2`는 각 Spine에 연결된 상위 스위치 2개를 추가합니다. 상위 계층은 토폴로지 내보내기에 포함되며, 현재 BOM·트렁크·장애 집계는 Leaf–Spine 계층에 적용합니다.

기존 [GNS3/FRRouting 실행 환경](../../gns3/step2/README.md)에서 작은 모델을 재계측합니다. 새 출력 경로를 지정합니다.

```bash
python analysis/step5/run_small.py --server http://127.0.0.1:13080 \
  --images gns3-work/guest --qemu /usr/bin/qemu-system-x86_64 \
  --output gns3-work/step5-live
python analysis/step5/generate.py tables --live gns3-work/step5-live/summary.csv \
  --output gns3-work/step5-tables
```

`tables`는 새 GNS3 계측 4건, 제한된 경로의 NetworkX 연결 판정, STEP 4의 조건별 반복 계측 30건이 모두 일치할 때 교차검증 표를 생성합니다. 자세한 로그는 계측 경로의 `carrier/<조건>/events.jsonl`에 남습니다.
