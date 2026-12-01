# MPO Python / Colab 실제 실행
[Colab 열기](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Physical_Optimization.ipynb)

실행 노트북은 실제 DEAP 1.4.3 / pymoo 0.6.1.3을 사용한다. 기존 STEP 7 고정 환경과 분리된 requirements-colab.txt를 사용한다. Python 3.12 GitHub Actions nbclient에서 전체 실행 및 테스트가 성공한 경우에만 results/step8/latest에 실행 결과를 저장한다. Colab 호스팅 서비스 자체 실행과 구분한다. 결과가 없는 경우 아직 성공이 확인되지 않은 상태다.

S01 및 S03, S03-constrained 3조건, 5심수, 8방식(확률적 두 방식은 3개 시드), 총 180 후보 결과. 결과 CSV, 그래프, 실행 노트북, 상세 JSON, 실행 환경 기록을 포함한다. 실제 광전송/GNS3 검증은 수행하지 않는다.
