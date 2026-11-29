# STEP 4 · 계측 및 이론 분석

```bash
python3 -m pip install -r analysis/step4/requirements.txt
python3 analysis/step4/analyze.py --raw results/step4/raw --extended results/step4/raw-extended --output results/step4
python3 analysis/step4/plots.py --results results/step4 --figures figures/step4 \
  --ecmp results/step4/ecmp/paths.json
```

분석 전에 원본 폴더에 대해 `python3 analysis/step4/quality.py results/step4/raw`로 품질 원장을 재생성할 수 있습니다. 분석에서는 이 원장에 기록된 배제 표본을 건너뜁니다. 같은 실험 세트에서 `cohort-*` 폴더를 보존하면 원본 GZIP JSONL을 분할해도 분석할 수 있습니다. `trials.csv`의 빈 시간은 해당 종료 시점까지 사건이 관측되지 않았음을 나타냅니다. `statistics.csv`의 평균·표준편차·95% t 구간·P95·P99는 관측된 반복 단위 통계입니다. 소표본과 우측 검열이 있는 P95/P99는 전체 모집단의 꼬리 확률을 보장하지 않습니다. 서비스 복구 CDF에서는 검열을 Kaplan–Meier 방식으로 처리합니다.

- **계측 용량과 정격 용량** — UDP echo goodput은 정해진 저부하 프로브의 실제 수신 앱 페이로드입니다. 이론 잔여 용량은 정상인 각 업링크의 400 Gb/s 정격을 한 번씩 합한 수치입니다.
- **연결성** — 한 개 이상 공통 Spine이 있는 서버 쌍을 계산합니다. 운영 모델은 Leaf를 transit으로 사용하지 않습니다. 고립 Leaf는 활성 업링크가 없는 Leaf입니다. 고립 서버는 다른 서버로 갈 수 있는 경로가 하나도 없는 호스트입니다.
- **수요 모델** — 방향이 있는 12개 수요를 각 240 Gb/s로 두고 1↔3쌍의 방향별 중요도를 2로 설정합니다. 각 방향의 링크 제약은 400 Gb/s입니다. 공통 Spine 경로로 수요를 나눌 수 있도록 하고 가중 충족률을 최대화한 뒤 같은 최적값에서 최대 링크 이용률을 최소화합니다.
- **가용도와 기대 피해** — 임의의 시점에 장애가 발생할 가정 확률을 0.01%부터 10%로 바꿉니다. 하나의 케이블·트레이·패널 자원이 조건부로 동일한 확률을 갖는 배타적 단일 사건 모델입니다. 동일 트레이 구간의 별칭은 중복 집계하지 않습니다. 이 모델의 확률은 스위치의 현장 고장률 추정치가 아닙니다.
- **MATLAB** — `load('step4_measurements.mat')`으로 표의 열을 필드로 하는 struct를 읽습니다. 문자열은 cell array이며 미관측 숫자는 NaN입니다.

[이론 모듈](theory.py) · [통계 모듈](analyze.py) · [그래프 코드](plots.py)
