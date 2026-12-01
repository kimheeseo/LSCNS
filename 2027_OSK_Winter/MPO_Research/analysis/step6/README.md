# STEP 6 SRLG-aware cable assignment

Python 3.10+ 환경에서 저장소의 `2027_OSK_Winter/MPO_Research/` 경로를 기준으로 실행합니다.

```bash
python -m pip install -r analysis/step6/requirements.txt
python analysis/step6/optimize.py
python analysis/step6/plots.py
python analysis/step6/run_live.py --images gns3-work/guest \
  --qemu /usr/bin/qemu-system-x86_64 --output gns3-work/step6-live
```

마지막 명령은 [STEP 2 GNS3 서버와 FRR 이미지](../../gns3/step2/README.md)를 사용합니다. 실행마다 새로운 출력 경로를 지정합니다. Case D JSON에 기록된 케이블·백본·패널의 링크를 기존 GNS3 실험 실행기에 전달합니다.

`optimize.py --output PATH`는 비교 CSV와 S01/S07 배치를 생성합니다. `Problem`의 인자로 Spine/Leaf 수, 광인터페이스, 심수, 예비심 목표, 공통 인입 구간 유무, 목적 가중치를 선택합니다. `solve`의 seed 기본값은 2027입니다. 벤치마크 시간은 한 번의 단일 프로세스 실행이며 후보 캐시는 알고리즘마다 초기화됩니다. Python·NetworkX·OR-Tools 버전과 호스트 부하에 따라 시간은 달라집니다.

[수학적 정의와 알고리즘](MODEL.md) · [검증 보고서](../../validation_report/STEP6.md) · [논문 주제와 선행연구](../../references/STEP6.md)
