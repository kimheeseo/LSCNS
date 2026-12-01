# Colab 네트워크 편집기 검증

2026-11-30 · v0.8.1

Colab 셀 안에서 장비 배치와 포트 배선을 편집하고 도식을 저장하는 HTML/JavaScript 편집기를 추가했습니다. Colab의 기본 노트북 화면에 사용자 편집기를 구현하는 방식입니다.

## 기능과 검증

| 기능 | 구현·검증 |
|---|---|
| 장비 추가·이동·삭제·되돌리기 | DOM 자동 검증 |
| 포트 연결 | 두 빈 포트 연결과 중복 포트 거부 확인 |
| 단선·복구 | 단일 업링크 장애 6/6, Leaf의 두 업링크 단선 3/6쌍 |
| 일반/공통 Spine 경로 | Python·JavaScript 공통 규칙, Leaf 중계 제한 검증 |
| 속성 | 이름·포트 수·정격·케이블·SRLG·사용 상태 |
| 프리셋 | 2 Spine × 4 Leaf, Switch + 3 Router |
| 파일 | JSON·SVG·CSV 내보내기, JSON 입력 검증 |
| Python 동기화 | 실제 호스팅 Colab에서 단선 상태가 Python 요약에 반영됨을 확인 |
| 노트북 | 독립 편집·기존 비교 노트북 형식 및 기본 셀 로컬 실행 |
| GNS3 파일 | 기존 S01 구성 생성, 위치 반영·잘못된 배선 거부 확인 |

33개 Python 테스트에 그래프 경로, 중복 포트, 안전한 이름 처리, GNS3 내보내기, 콜백 파일 검증을 포함했습니다. JavaScript DOM 검증에서는 드래그·장비 추가·포트 연결·단선·복구·되돌리기와 파일 내보내기를 실행했습니다.

두 업링크 중 하나만 단선하면 나머지 Spine으로 6/6쌍이 연결됩니다. 동일 Leaf의 양쪽 업링크를 모두 단선하면 그 서버가 고립돼 3/6쌍이 연결됩니다. 서로 다른 Leaf가 서로 다른 Spine만 보유하면 공통 Spine 모드에서 5/6쌍이며, 일반 그래프 모드에서는 다른 Leaf를 통한 중계가 허용되어 6/6쌍이 됩니다.

## Colab 구현 근거

Google의 공식 고급 출력 예제는 출력 프레임의 JavaScript에서 register_callback으로 등록한 Python 함수를 invokeFunction으로 호출하는 방식을 제공합니다. 해당 방식을 사용해 현재 편집 모델을 검증한 뒤 파일에 저장합니다. 변경 순서대로 동기화하고 가장 최신 응답만 완료 상태로 표시합니다.

[공식 예제](https://colab.research.google.com/notebooks/snippets/advanced_outputs.ipynb)

2026-11-30 실제 호스팅 Colab 출력 프레임과 Python 콜백을 실행했습니다. 기본 6/6쌍에서 같은 케이블의 두 업링크를 단선한 뒤 화면과 Python 요약이 모두 3/6쌍·활성 링크 10개를 반환했습니다. 서비스 실행 파일 다운로드와 호스팅 화면의 복구 재확인은 세션 종료로 완료하지 못했습니다. [이번 실행 기록과 출력 포함 로컬 노트북](EXECUTION_20261130.md)을 참고하십시오. Python 동기화가 없는 환경은 JSON 저장·불러오기를 사용합니다.

## 범위

장비 아이콘은 설계 역할을 나타내며 연결성은 그래프 모델입니다. 실제 라우터 OS, BGP, NAT, 패킷 전송은 별도 GNS3 환경에서 실행합니다. 자유 편집 모델의 IP·BGP 자동 생성은 미구현입니다. 연구 프리셋의 기존 Docker/VPCS 프로젝트는 파일 생성까지 확인했고, 이 프로필의 실제 기동은 미검증입니다. 기존 QEMU/FRR 비교 실구동은 Colab 비교 보고서에 기록했습니다.

[독립 Colab 편집 노트북](https://colab.research.google.com/github/kimheeseo/LSCNS/blob/main/2027_OSK_Winter/MPO_Research/colab/MPO_Network_Editor.ipynb) · [브라우저 미리보기](https://kimheeseo.github.io/LSCNS/2027_OSK_Winter/MPO_Research/colab/editor/index.html?v=0.8.0) · [사용 안내](../colab/editor/README.md) · [기존 실구동](COLAB.md)
