# Colab 네트워크 구성·도식화

[Colab 편집 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb) · [브라우저 미리보기](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/colab/editor/index.html?v=0.8.0) · [검증 보고서](../../validation_report/COLAB_EDITOR.md)

## 편집

- 왼쪽 장비 버튼으로 라우터·스위치·서버·Spine·Leaf·NAT 역할을 추가합니다.
- 장비를 드래그해 이동합니다. 확대 슬라이더나 화면 맞춤으로 포트를 확인할 수 있습니다.
- 두 장비의 빈 포트를 차례로 누르면 연결합니다. 하나의 물리 포트에는 한 케이블을 연결합니다.
- 장비나 선을 누르면 오른쪽 속성에서 이름·포트 수·정격·케이블 ID·SRLG를 설정합니다.
- 선택 단선·중지, 같은 케이블 전체 단선, 전체 복구와 되돌리기를 제공합니다.
- 출발·도착을 선택하면 계산 경로를 녹색으로, 단절을 빨간 점선으로 표시합니다. 기본 배선은 케이블 ID별 색상을 사용합니다.

장비 1–100개, 장비당 1–16포트, 링크 최대 800개를 지원합니다. 삭제는 되돌리기로 복원할 수 있으며 최근 50개 변경을 유지합니다. 사용 중인 포트를 줄이려면 해당 연결을 먼저 정리합니다.

## Colab 실행

독립 편집 노트북에서 준비 셀과 편집기 표시 셀을 실행합니다. 비교 노트북에도 같은 편집기를 추가했습니다. Colab 출력 프레임의 JavaScript와 Python register_callback/invokeFunction을 사용합니다. Python 동기화 완료 메시지 후 다음 셀에서 모델을 읽습니다.

[Google 공식 고급 출력 예제](https://colab.research.google.com/notebooks/snippets/advanced_outputs.ipynb)

브라우저 미리보기는 같은 HTML·JavaScript를 사용합니다. Python 콜백이 없는 환경에서는 JSON 저장 후 노트북의 JSON 불러오기 셀을 이용합니다. 노트북 셀을 다시 실행하면 Python에 저장된 최신 모델로 화면을 표시합니다.

## 도식과 데이터

JSON은 장비·포트·배선·정격·케이블·SRLG·상태·위치를 저장합니다. SVG는 독립된 벡터 도식, CSV는 포트 연결표입니다. 내보낸 파일을 논문 도식과 후속 분석에 사용할 수 있습니다.

JSON 형식은 network-editor-1이며 Python network_editor.validate_model로 확인합니다. UI와 Python은 중복 포트·알 수 없는 장비·잘못된 정격·좌표·과도한 입력을 검사합니다. 화면의 이름은 HTML로 해석하지 않습니다.

## 경로 의미

공통 Spine 모드는 출발·도착 서버의 Leaf와 공통 Spine을 통한 연결을 계산합니다. 다른 Leaf를 중계하는 경로를 사용하지 않습니다. 일반 그래프 모드는 활성 연결에서 탐색하며 서버를 중계 노드로 사용하지 않습니다. NAT·Router 표시는 설계 역할이며 IP 주소·BGP·NAT 프로토콜은 GNS3 등의 실행 환경에서 설정하고 확인합니다.

## GNS3 연계

연구 프리셋의 canonical ID·역할·포트 수·배선이 유지되고 모두 복구된 경우, export_research_gns3는 기존 S01 Docker/VPCS 프로필의 프로젝트 파일을 생성합니다. 장비 위치는 그림에서 반영합니다. 실제 기동에는 해당 이미지·Compute 준비가 필요합니다.

자유 편집 구성은 JSON·SVG·CSV로 내보냅니다. 임의 토폴로지의 IP·BGP 설정 자동 생성은 미구현입니다. 기존 알고리즘 비교 노트북의 실제 QEMU/FRR 실행 조건은 별도로 정의되어 있습니다.

## 로컬 재현

```python
import sys
sys.path.insert(0, "colab")
import network_editor
network_editor.write_preview()
model = network_editor.research_model()
print(network_editor.connectivity(model))
network_editor.export_research_gns3(model, "/tmp/MPO-Colab-Editor.gns3")
```

일반 Jupyter에서도 HTML 출력은 표시할 수 있습니다. 2026-11-30 Google 호스팅 Colab에서 편집기 출력과 단선 상태의 Python 콜백 동기화(6/6→3/6쌍)를 확인했습니다. 서비스 실행 파일 다운로드와 호스팅 화면의 복구 재확인은 완료하지 못했습니다. [실행 범위·증거](../../validation_report/EXECUTION_20261130.md)를 참고하십시오. JSON 저장·불러오기도 제공합니다.
