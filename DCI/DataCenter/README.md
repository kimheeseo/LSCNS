## 2026-12-04 · 핫·콜드 아일 천장 관찰
- 서버홀의 핫/콜드 아일 항목을 선택하면 천장에서 랙 3열과 두 통로 전체를 내려다보는 개념 배치 화면으로 전환.
- 파랑: 전면↔전면 / 냉기 공급. 빨강: 후면↔후면 / 배기 회수.
- 이 관찰 화면에서는 주변 건물·배관·인물을 숨겨 아일 구성에 집중. 랙 단독 관찰 기능은 유지.
- 관련 검사 135개 통과. 실제 브라우저 그래픽/FPS는 미검증.

## 2026-12-04 · 단계 6/8 랙 단독 관찰·조작 수정
- 단계 6/8의 랙 클릭 시 해당 랙 하나만 보는 내부 관찰로 진입하고 자동 투어 일시정지.
- 단계 8 MMR/Carrier/고객 랙 단독 보기와 같은 구역으로 돌아가기 지원.
- 방문자 모드가 실제 랙 조작 패널의 클릭을 차단하던 ID 불일치 수정. 문·스위치/모듈·카세트 인출/복귀 및 사이드바 조작 연결.
- 관련 검사 130개 통과. 실제 브라우저 WebGL/FPS는 미검증.

## 2026-12-04 · 방문자 이동·Network 이름표·진입 게이트 수정
- Network/MMR 랙 정면 이름표 중복 제거, 설비별 명칭 적용 및 뒷면 반전 표기 방지.
- 냉각 플랜트·칠러와 Network/MMR 체크리스트는 자유 관찰 시점으로 시작. 우클릭/가운데 드래그, 방향키/WASD로 좌우 이동, 휠로 확대·축소.
- 단계 5 White Zone 진입 게이트 관찰 중 서버홀 등 캠퍼스 건물 유지.
- 관련 검사 121개 통과. 실제 브라우저 그래픽/FPS는 미검증.

## 2026-12-04 · Campus 그래픽 및 랙 일관성 보완
- Campus 8개 기존 설비에 Blender 정적 모델 7종과 앞뒤 제품명 표시 적용. 근거리·중거리에서 출입·검색·방문객 접수·주차 설비 식별성 개선.
- 랙 앞뒤 도어를 약 82% 개구율의 투시 메쉬로 복원. 내부 선택과 도어 개폐 유지.
- 이전 랙 테스트 불일치 4건 해결: 문서상 Spine 1개+확장 1개, 스토리지 7단×8개(56개) 기준 검증.
- 운영 배치·수량·계산·방문 동선 유지. 실제 WebGL2 외관/FPS는 미검증.

## 2026-11-02 · 서버랙 정문·후문 닫힘 상태 내부 가시성 개선

- 이전 모델: 후면 랙 도어가 완전 불투명한 판이고, 일부 전면 도어도 판과 불투명한 장식 스트립으로 내부가 가려졌습니다.
- 수정: 정문과 후문을 프레임·손잡이·상하단 플레이트 + **약 82% 개구율의 실제 투시 가능한 타공 메쉬 재질(교육용 시각 표현)**로 교체했습니다.
- 문을 닫아도 GPU, 광 패치패널, 스위치, NIC 후면/PDU 및 케이블이 메쉬 구멍 사이로 보입니다. 메쉬 클릭은 내부 부품 선택을 가로채지 않으며, 전·후면 문 개폐·시점 조작은 유지합니다.
- 메쉬는 현장 랙의 정확한 통풍률·구멍 치수·EMI 차폐 사양을 재현한 모델은 아닙니다.
- 수정 코드: `ls3d-three/rack-components.mjs`; 캐시 갱신: `scene-adapter.mjs`, `bootstrap.mjs`, `LS_Datacenter_3D.html`; 회귀 검사용 `rack-fill.test.mjs`.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261102-rack-mesh-door-v1

## 2026-11-02 · 광 네트워크 일반 구조 / 디지털 트윈 설계 버전 분리

- 3D 데이터센터 상단 **◎ 광** 전체화면에서 두 개의 탭 제공: **일반 구조 · 아키텍처** / **디지털 트윈 · 설계 버전**.
- 일반 구조는 Internet → Firewall → Router → Core → Spine → Leaf → Server의 개념도를 유지합니다. 방화벽, 엣지 라우터, Leaf C/D는 실제 3D 설치 수량에 포함되지 않는 예시임을 명시합니다.
- 디지털 트윈 설계 버전은 `T.exportConfig().optical.topology`의 노드/링크/매체/설계 거리/단선 상태를 읽어 SVG 연결도와 링크 목록을 동적으로 표시합니다. 링크 클릭 시 기존 광 예산 계산·포트 목록 연계 기능을 사용합니다.
- 내보낸 광 설계 데이터는 교육용 대표 토폴로지입니다. 물리적 장비 위치·전 포트·실측 케이블 길이를 3D로부터 자동 산출한 배선도는 아니라는 안내를 함께 제공합니다.
- 소스: `ls3d-optical-fullscreen.js`, `ls3d-optical-fullscreen.css`, `LS_Datacenter_3D.html`.
- 접속: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261102-network-dual-view-v1

## 2026-11-02 · 랙 부품 이름과 역할 표시

- 랙 단독 보기 오른쪽 조작창에 광 패치패널, 네트워크 스위치, MPO/MTP 카세트, GPU 모듈 선택 버튼을 마련했습니다. 해당 랙에서 선택하면 설명창에 부품 이름과 한 줄 역할을 분리해서 보여 줍니다. 스위치와 GPU는 3D 부품 선택과 일치하고, 패치패널·카세트는 기존 단독 관찰 동작을 사용합니다.
- GPU 버튼은 GPU 랙에서만 표시합니다. 각 구성은 교육용 모델이므로 제조사 제품 번호를 의미하지 않습니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261102-rack-part-name-role-v1

## 2026-11-02 · 광 패치패널 내부 구성품 설명

- 패치패널 커버를 연 상태에서 하우징, 힌지 커버, 융착접속 트레이·홀더, 보호슬리브, 광섬유 여장 가이드, 고정 클립·타이, 후면 인입부, LC duplex 12포트를 각각 클릭하거나 오른쪽 부품 목록에서 선택할 수 있습니다. 선택한 부품은 3D에서 강조되고 오른쪽 설명창에 역할과 광섬유 연결 관계가 표시됩니다. 패치패널을 선택하면 화면을 가리는 랙 조작창은 접힌 상태를 유지합니다.
- 제조사 및 상용 제품 번호는 이 교육용 형상만으로 판별할 수 없어 표시하지 않습니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261102-patch-component-guide-v2

## 2026-11-02 · 랙 단독 보기 화면 아래 공간

- 랙 단독 보기에서 3D 화면 아래에 약 80–120px의 페이지 여백을 추가하고, 그 공간까지 스크롤할 수 있게 했습니다. 두 번째 참고 이미지에서 표시한 하단 영역에 해당하며 랙 부품 모델과 확대 카메라는 변경하지 않았습니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261102-rack-below-viewport-v1

## 2026-11-01 · 랙 단독 보기 하단 여백

- 랙 전체 보기의 시선 중심을 조금 아래로 조정해 랙 하단과 화면 경계 사이에 추가 공간을 확보했습니다. PC에서는 패널 간격과 아래쪽 패딩도 줄여 뷰포트 높이를 늘렸습니다. 카메라 거리와 광부품별 확대 시점, PC·모바일 조작은 유지합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261101-rack-bottom-space-v2

## 2026-11-01 · LC 어댑터 패널과 ODF 소형 광단자함 디자인

- Network Rack의 기존 1U LC 어댑터 패널을 독립 수동 접속부로 다시 모델링했습니다. 전면 LC duplex 12포트(각 2소켓), 후면 커넥터와 24가닥 피그테일, 포트 번호 스트립·케이블 가이드를 표시합니다. 패널 선택 시 단독 보기, 후면 보기, 포트별 광경로 강조를 제공합니다.
- Network/MMR 구역의 ODF 랙에 사진을 참고한 검은 소형 6포트 광단자함을 배치했습니다. 왼쪽 힌지의 불투명 커버를 열면 6색 피그테일 여장 루프, 접속 홀더·보호슬리브, 케이블 고정 클립·타이, 오른쪽 측면의 파란 LC 어댑터가 드러납니다. 부품 선택·커버 열기/닫기·포트별 내부 경로를 PC와 모바일에서 조작할 수 있습니다.
- 사진은 형상 참고이며 실제 LEVITON 제조 치수, 굽힘 반경 및 접속 손실을 재현한 CAD가 아닙니다. 기존 광 패치패널과 MPO/MTP 카세트 모델은 유지합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261101-lc-odf-design-v4

## 2026-11-01 · MPO/MTP 카세트 단독 확인 및 WebGL2 검증

- 통합 QA·릴리스·계약 테스트의 2D Campus 파일 고정 해시를 이번 작업 시작 시점의 실제 파일 SHA로 맞췄습니다. 2D Campus 파일 자체는 이번 단계에서 수정하지 않았습니다.
- 계약 테스트의 3D 캐시 버전 확인은 HTML과 bootstrap의 버전 일치를 검사하도록 고쳤습니다. 매 디자인 수정마다 바뀌는 과거 버전 문자열에 묶이지 않습니다.
- 통합 브라우저 검사는 현재 랙 단독 보기 버튼 흐름(PC 상세 버튼, 모바일 검사창)과 현재 스테이징룸 배치에 맞춰 조작합니다. 이전 테스트가 랙 선택만으로 조작창이 열리기를 기다리던 타임아웃을 제거했습니다.
- 네트워크 랙 스위치 라벨 검사는 실제 장착된 Spine 1/확장 1, 총 2개를 확인하도록 수정했습니다. 3번째 미설치 모듈을 찾는 예전 단언을 제거했습니다.
- WebGL2 PC 캡처를 다시 확인해 선택 표시 원호가 카세트 단독 화면을 가리고, 랙 조작창이 오른쪽 카세트 하나를 덮는 문제를 수정했습니다. 카세트 선택 시 조작창을 접고 선택 원호를 숨깁니다. 후면 MPO 입력 선택은 해당 모듈에 가까이 맞춥니다.
- 후면 렌더에서 스트레인 부트가 키드 MPO 입력 면을 가리던 배치를 바로잡고, 후면 카메라 목표 높이를 커넥터 중심에 맞췄습니다.
- 최종 캡처에서 모바일 FOV 눈금자가 네 번째 모듈을 가려, 광부품 단독 검사 중에는 눈금자를 접고 선택 해제 시 원래 표시로 돌립니다. 후면 MPO 입력은 선택 모듈 가까이 볼 수 있게 했습니다.
- 후면 입력 선택의 강조는 키가 있는 MPO 소켓 면에만 적용해 플랜지·부트가 밝게 덮여 형상이 사라지지 않게 합니다.
- 모바일 브라우저 검증은 실제 좁은 화면의 `설비 검사·상세 펼치기` 경로를 통해 랙 단독 보기에 진입합니다. 이 테스트는 PC 전면·후면·LC 경로 및 모바일 화면의 실물 렌더 결과를 저장합니다.
- Network Rack에서 `2 · MPO/MTP 카세트` 선택 시 2U 4슬롯 광 카세트 하우징만 남기고 내부 fan-out이 보이는 높은 시점으로 전환합니다. 후면 MPO 입력부 선택은 후면 시점, LC 포트 선택은 해당 전면 포트와 연결 광섬유 강조로 이어집니다. 부품 선택 해제 시 랙 전체가 복원되며 이후 자유 카메라 조작은 자동으로 초기화되지 않습니다.
- 단독 선택, 인출/복귀, 상판 후방 슬라이드, 4개 12F MPO 입력과 24개 LC duplex 포트/48심 fan-out, 다른 GPU 랙의 기존 동작을 모델 테스트로 검증합니다. 별도 Chromium WebGL2 브라우저 검사에서 PC·모바일 3D 캡처와 전면·후면·포트 상태를 검증하도록 추가했습니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261101-rack-optical-design-step2-v7

## 2026-11-01 · Network Rack 광부품 디자인 2/4: MPO/MTP 카세트

- 패치패널 후속 요청: `광 패치패널 선택` 시 랙 프레임·스위치·카세트를 숨기고 19인치 패치패널 단독 상면 시점으로 전환합니다. 힌지 커버를 열어 검은 하우징, 완만한 다색 광섬유 루프, 고정 클립/케이블 타이, 융착 트레이·보호슬리브, LC duplex 12포트를 확인합니다. 내부 구성품이나 포트를 클릭하면 오른쪽 설명창에 해당 역할이 표시되고, 선택 해제 시 원래 랙이 복원됩니다. 커버/케이블은 같은 랙 프레임 루프를 사용하며 사용자의 이후 자유 카메라 이동을 되돌리지 않습니다.
- 첨부 LEVITON 사진은 내부 구조와 개방 시점의 참고입니다. 소형 6포트 광단자함 외형을 19인치 패치패널에 복제하지 않았습니다.
- 기존 2U 광패널의 4개 12F MPO/MTP → LC duplex 6포트 카세트에 모듈 손잡이, 잠금 탭, 개별 가이드레일·케이스 리브, 후면 키 구조와 케이블 부트 형상을 더했습니다. 기존 패치패널과 외형·위치를 분리해 유지합니다.
- 기존 `광 카세트 인출/복귀` 버튼으로 서랍을 움직이면 각 카세트의 상판이 후방으로 슬라이드해 내부 12색 fan-out 경로가 드러납니다. 전면 LC 24포트, 후면 MPO/MTP 4입력, 개별 포트 선택·광경로 강조 및 전/후면 보기 조작을 유지합니다.
- Network Rack의 카세트만 시각 변경하며 GPU·Storage 랙, 패치패널, LC 어댑터 패널, ODF 및 그 밖의 조작은 그대로입니다. 이는 교육용 형상이며 MPO/MTP 극성 A/B/C, 핀/성별, 실제 연결 손실·제품 호환성은 선정 제품 사양으로 확인해야 합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261101-rack-optical-design-step2-v2

## 2026-11-01 · Network Rack 광부품 디자인 1/4: 패치패널

- Network Rack의 기존 1U 광 패치패널 형상만 실제 랙마운트 구성에 가깝게 교체했습니다. 12개 파란 LC duplex 어댑터, 두 소켓/포트, 브래킷·고정 나사, 상단 커버, 내부 피그테일 루프·융착접속 보호슬리브·케이블 클립을 표시합니다.
- 기존 `광 패치패널 선택`을 누르면 상단 커버가 옆으로 열려 내부가 보이고, 다른 부품을 선택하면 닫힙니다. 이 회전은 같은 U의 위쪽 ToR를 뚫지 않습니다. 기존 케이블 연결/분리는 전과 같은 포트 4·5 위치에 작동하며 버튼·카메라 조작·다른 랙 형상은 변경하지 않았습니다.
- 치수와 광섬유 곡률은 구조 이해용 개념 표현입니다. 다음 MPO/MTP 카세트·LC 어댑터 패널·소형 광단자함 디자인 수정은 별도 단계로 진행합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261101-rack-optical-design-step1-v1

# LS Datacenter 3D Digital Twin — 사용 설명서

## 2026-10-31 · 랙 자유 시점과 LC 광케이블 패치 애니메이션 (v5)

- **랙 단독 보기 카메라:** 최초 진입 시에만 정면에 맞추고, 이후 마우스 회전·우클릭 이동·휠 확대/축소·WASD/방향키 평면 이동·Q/E 상하 이동이 자유롭게 유지되도록 자동 재정렬을 제거했습니다. 전면·후면 카메라 버튼은 언제든 시점을 다시 맞추는 단발성 기능입니다.
- **패치패널 선택:** 랙 전용 조작 및 오른쪽 검사창에 '광 패치패널 선택' 버튼 추가. 3D 랙 도어를 열고 선택된 수동 광 패치패널을 강조하며 설명에 표시합니다. 기존 부품 선택 목록에서도 선택 가능합니다.
- **케이블 연결 버튼:** 같은 영역에 '케이블 연결 · 패치패널에 꽂기' / '케이블 분리 · 패치패널에서 빼기' 버튼을 추가했습니다. 누르면 LC 광점퍼 **2가닥**과 커넥터가 패치패널 전면의 두 포트로 순차 접근·삽입되는 동작을 교육용 Three.js 3D 애니메이션으로 보여줍니다. 재클릭 시 반대로 빠집니다.
- 케이블은 `rack-patch-cord.mjs`가 기존 3D 렌더 루프에서 상태를 업데이트하고, 랙 제거/변경 시 관련 메쉬와 GPU 리소스를 해제합니다. 추가 `requestAnimationFrame`이나 상시 타이머는 사용하지 않습니다.
- 광케이블 포트 수량, 커넥터 형상, 라우팅은 구조 이해용 개념 모델입니다. 실제 MPO/MTP 배선과 LC의 극성·IL/RL·체결 신뢰성 시험을 대신하지 않습니다.
- 기존 GPU·스토리지 드라이브 인출/복귀, 광카세트 인출/복귀 및 전체화면 광 토폴로지 기능을 유지합니다.
- 검증: JS 문법 검사와 LC 케이블 연결 → 체결 → 분리 → 자원 해제의 상태 시뮬레이션 완료. 실제 브라우저 WebGL 출력은 별도 확인이 필요합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-rack-cable-connect-v5

## 2026-10-31 · 랙 부품 열기/넣기 기능 접근성 복구 (v4)

- 이전 UI 정리 과정에서 랙 조작창이 `랙 단독 보기`일 때만 표시되고, 좁은 화면에서는 접힌 상태로 시작해 인출/복귀 버튼이 보이지 않던 문제를 해결했습니다.
- **랙 단독 보기 진입 시** 3D 화면 위의 랙 조작창을 자동으로 펼칩니다. 같은 세션에서 사용자가 직접 접은 상태는 존중하며, 다른 랙이나 새 단독 보기로 진입하면 다시 펼칩니다.
- 오른쪽 **3D 설비 검사 / 설명창**에 `랙 내부 부품 열기 · 넣기` 버튼 영역을 추가했습니다. 전면/후면 카메라, 전면/후면 문, 이전/다음 부품, 서버/쉘프 인출/복귀, 광카세트 인출/복귀, GPU 인출/장착, 스토리지 드라이브 인출/장착을 표시합니다.
- GPU 전용 및 Storage 전용 인출 버튼은 선택한 랙 타입에서만 나타납니다. 오른쪽 버튼과 3D 조작창 버튼은 **동일한 Three.js 기계 조작 상태/애니메이션**을 사용합니다.
- 일반 설비 화면에서는 기존 요청대로 `설비 확대 / 정면 보기 / 후면 보기`를 다시 추가하지 않았습니다. `주변 시설 보기`도 복구하지 않았습니다.
- 프로그램 소스 검증 후 반영했으며 실제 브라우저 렌더링 최종 확인은 필요합니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-rack-drawer-restore-v4

## 2026-10-31 · Network Rack 글씨 방향과 랙 단독 보기 조작 정리

- **Network Rack 전면 표지와 랙 내부 모듈 라벨:** Three.js PlaneGeometry의 전면이 카메라(-Z)를 향하도록 Y축 180° 회전해 거울처럼 뒤집혀 보이는 문자를 수정했습니다. 양측 측면 표지 방향은 유지했습니다.
- **일반 설비 정보:** `설비 확대`, `정면 보기`, `후면 보기` 버튼을 삭제하고, 기존 `랙 단독 보기/내부 보기` 및 `설비 정지`를 유지했습니다.
- **랙 전용 조작:** `랙 단독 보기`에 들어왔을 때만 3D 랙 조작 패널(전면 카메라, 후면 카메라, 전·후면 도어, 카세트·쉘프·드라이브 인출 등)이 나타납니다. 단독 보기를 종료하면 자동으로 숨깁니다.
- **랙 조작 내부의 `주변 시설 보기` 버튼을 삭제**했습니다. 랙 단독 보기 종료는 기존 상단 종료 버튼이나 `Esc`로 수행합니다.
- 기존 Network Rack 광부품 4종 선택, Storage Rack 내부 인출/복귀, 광 예산 계산 기능을 유지했습니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-rack-controls-label-v3

## 2026-10-31 · Network Rack 광배선 부품 / Storage Rack 내부 조작 v1

**Network Rack의 광배선 장치 (3D)**

- Top-of-Rack switch 타입 Network Rack 내부에 ① 광 패치패널(46U), ② MPO/MTP→LC duplex 카세트 4슬롯(44–45U), ③ LC duplex 어댑터 패널(42U), ④ 스위치 모듈의 광 트랜시버를 독립 구조로 표시합니다.
- 4개 MPO/MTP 카세트의 예시 합계는 48심/24 LC duplex 포트입니다. 제조사 확정 사양이나 BOM으로 취급하지 않습니다.
- 랙 선택 후 '◎ 네트워크 랙 광배선 장치' 버튼 4개로 해당 부품을 선택·강조합니다. 전면 도어를 열고 카메라가 해당 유닛을 향하며, 카세트 선택 시 서랍을 열어 구조를 확인할 수 있습니다.
- LC 패널과 광 패치패널은 서로 구분되며 트랜시버에는 광 리셉터클·래치 외형을 추가했습니다.

**Storage Rack 구조 (3D)**

- 42U 랙에 7개 디스크 쉘프, 쉘프당 8개 핫스왑 베이(총 56개 교육용 예시)를 설치했습니다. 각 베이에는 캐리어·릴리스 핸들·상태 LED가 있습니다.
- 컨트롤러(31–32U) 및 PSU/팬(30U)을 별도 표시해 서버 랙과 다른 스토리지의 기능이 보이게 했습니다.
- '▣ 스토리지 랙 내부 확인'에서 쉘프 선택·쉘프 꺼내기/넣기·컨트롤러 확인·PSU/팬 확인·개별 드라이브 인출/장착·후면 확인을 수행할 수 있습니다.
- 전/후면 랙 도어와 기존 Rack Inspector, 선택 부품 정보, 서버 드로어 움직임은 유지합니다.
- 광모듈·스토리지 실장 개수와 용량, RAID/EC 및 케이블은 교육용 구조 표현이며 실제 장비 스펙·BOM·측정값이 아닙니다.

**실행:** https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-rack-optics-storage-v2

## 2026-10-31 · 추이 그래프 / 이벤트 로그 UI 제거

- 하단 고정 패널 **「추이 그래프 · 이벤트 로그」** 및 펼치기 버튼, 전력·온도·PUE·가용성·UPS·용량 추이 차트, 이벤트 로그 표 및 CSV 버튼을 화면에서 제거했습니다.
- 시뮬레이션 엔진의 상태 기록·장애 시나리오 연산은 유지합니다. 운영 지표(KPI), 설비 반응, 단계별 시나리오 결과는 계속 사용할 수 있습니다.
- **N / N+1 / 2N 비교** 결과가 패널과 함께 사라지지 않도록, 기존 이중화 구성의 **「비교 실행」** 버튼 바로 아래로 이동했습니다.
- 방문자 사용 가이드에서도 제거한 이벤트 로그 설명을 단계별 결과 안내로 변경했습니다.
- 확인: `LS_Datacenter_3D.html`의 텔레메트리 UI 삭제와 인라인 JavaScript 문법 검사 완료. 실제 브라우저 렌더링 검증은 별도입니다.
- 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-no-telemetry-v1

## 2026-10-31 · 광 네트워크 전체화면 / 계층도 / 링크 마진 v1

- Network Rack 내 Spine 모듈 중 중복으로 보이는 1개를 제거하고 한 랙에는 Spine 스위치 개념 모듈 한 개와 확장 패널을 표시합니다. 논리적 Spine A/B 이중화 노드 및 회선은 유지합니다.
- 상단 **◎ 광** 버튼을 눌렀을 때 광 토폴로지 팝업이 브라우저 화면 전체(100vw × 100dvh)를 사용하도록 변경했습니다.
- 첨부 참고 도식에 맞춰 **Internet → Firewall A/B → Edge Router A/B → Core → Spine A/B → Leaf/ToR → GPU·Storage·Compute·Server Rack**의 계층도를 SVG로 추가했습니다. ODF/MMR는 별도의 수동 광배선 계층입니다.
- Firewall·Edge Router 및 Leaf C/D는 **개념상 확장 예시**이며 실제 3D 모델 자산 수량으로 표기하지 않습니다. Spine/Leaf 실 장비에 대한 근거 없는 사양 추정은 피합니다.
- 선택한 링크(원본 포트맵과 동기화), 포트 속도(400G/800G/1.6T), 모듈 예시, 매체, 거리, Tx 최소 출력, Rx 감도, 섬유 dB/km, 커넥터·융착·기타 손실 및 설계 예비 마진을 변경할 수 있습니다.
- 광 손실(dB) = 거리(km) × 감쇠(dB/km) + 커넥터 수 × 커넥터 손실 + 융착 수 × 융착 손실 + 기타 손실.
- 수신 최소 파워(dBm) = Tx 최소 출력(dBm) − 총 광손실(dB). **설계 Link Margin(dB)** = 수신 최소 파워 − Rx 감도 − 예비 마진.
- 광모듈 프로파일의 Tx/Rx는 제조사 사양이 아닌 **교육용 가정값**입니다. DAC/AEC·AOC에는 수동 광 예산식을 그대로 적용하지 않으며, 실제 인증은 모듈 데이터시트의 OMA/TDECQ/FEC·최대 거리·호환성 등을 별도로 검증해야 합니다.
- 기존 광 포트맵·단선/복구·CSV 기능은 전체화면 패널 하단에 유지했습니다.
- 소스: `ls3d-optical-fullscreen.js`, `ls3d-optical-fullscreen.css`, `ls3d-three/rack-components.mjs`.
- 바로 실행: https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-optical-hierarchy-v1

## 2026-10-31 · LS CABLE LOADING BAY 작업 애니메이션

- 4단계 Gray Zone의 LS CABLE LOADING BAY에서 지게차 **차체·마스트·바퀴·포크를 50% 비율**로 축소했습니다 (`scale=0.5`).
- 작업자 **1명**이 박스를 포크에 싣고, 운전석에 탑승해 전진·정지·후진한 다음 하차하는 약 **12초 반복 동작**을 추가했습니다.
- 적재 중에는 지게차가 정지하고, 직원이 탑승한 후 운행하도록 애니메이션 순서를 구성했습니다.
- Three.js 기존 프레임 루프에서만 동작해 별도의 애니메이션 타이머를 추가하지 않습니다. 원래 트럭·박스·카트는 유지했습니다.
- Legacy 대체 렌더링에서도 중복된 지게차를 한 대로 정리하고 크기·직원·이동 동작을 맞췄습니다.
- Three.js 장면과 2D 대체 화면의 JS 구문·애니메이션 상태 테스트를 수행했습니다. 실제 GPU 렌더링 확인은 별도입니다.

**업데이트 실행:** https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-loading-crew-v1

**표시 버전: v4.8.1 (2026-10-15)** · 기존 계산/운영 코어: v4.7.0 · Three.js r186.1 / WebGL2 / PBR

**상태:** v4.8.1은 첫 방문 가이드 투어/추천 시나리오 자동 재생, 가정값·계산식 출처 공개, 광 네트워크 상세 진입을 개선했습니다. 모든 값은 교육용 가정이며 현장 설계 검증을 대체하지 않습니다.


## 2026-10-31 · 한글 가독성 개선

- **2차 개선:** 데이터홀 랙 라벨 글자 크기(PC 8→10px, 모바일 7→9.5px)와 안내창·작은 UI 문구를 확대하고, 한글용 폰트 우선순위를 통일했습니다.
- **3D 표지판 품질:** Canvas 표지판의 논리 폭을 512→768px로 높이고, mipmap 및 이방성 필터링을 적용했습니다. 표지판 자체의 형상/명칭/좌표와 계산 코어는 유지합니다.
- CSS 및 Three.js 모듈 경로를 `20261031-korean-font-v2`로 갱신하여 GitHub Pages 캐시 교체를 유도합니다. WebGL 렌더링 실기기 검증은 별도입니다.
- Pretendard Variable 웹폰트를 적용하고, 불러오지 못하면 맑은 고딕/Apple SD Gothic Neo로 표시합니다.
- 작은 설명 글자의 크기와 줄 간격을 조정했습니다.
- 3D 한글 표지판은 글꼴을 불러온 후 생성하며, 표지판 비율에 맞춰 글자를 그려 가로로 늘어나는 현상을 줄였습니다.

## 2026-10-31 · 카메라 조작 개선

- MEP 작업 체크리스트와 FPS/기기 검증 메뉴를 제거했습니다.
- 상단 **드래그** 선택에서 회전, 이동, 확대/축소를 선택합니다. 확대/축소 모드는 위로 드래그하면 확대, 아래로 드래그하면 축소합니다.
- 일반 3D 화면에서도 방향키/WASD로 이동하며 Shift를 함께 누르면 빠르게 이동합니다. 검색창·입력 필드에서는 카메라가 움직이지 않습니다.

## 2026-10-16 · Step 19 반복 실패 복구 검증

- **통합 Chromium/WebGL QA: [#57 — 9/9 PASS](https://github.com/kimheeseo/LSCNS/actions/runs/38820787435)** (`7e3b5b9`)
- **별도 Three.js QA: [#11 — 5/5 PASS](https://github.com/kimheeseo/LSCNS/actions/runs/38819653752)** (`172d3fc`; 서로 다른 커밋에서 검증)
- **GitHub Pages: [#937 — 배포 성공](https://github.com/kimheeseo/LSCNS/actions/runs/38820786560)** (`7e3b5b9`)
- 첫 방문 안내창의 클릭 차단, 짧은 화면 랙 패널 간섭, 모바일 터치 스크롤/좌표, 서버실 3D 표시 상태 판정, QA 웹 서버 경로 및 아티팩트 저장 경로를 보완했습니다.
- **[반복 실패 원인·수정 코드·커밋·검증 이력 상세 보고서](./architecture/STEP19_QA_FAILURE_RECOVERY_20261016.md)**

> 범위: GitHub-hosted Linux Chromium/SwiftShader QA입니다. 실제 스마트폰·GPU 성능 실측, 과거 다른 Phase 검증 전체의 통과를 뜻하지 않습니다.

## v4.8.1 업데이트

- 첫 방문 시 자동 표시되는 시작 화면에서 8구역 가이드 투어, 전원→냉각→광케이블 단선 시나리오, 광 네트워크 3D 화면을 바로 실행할 수 있습니다.
- 상단 **가정·수식** 패널에서 랙 전력, 냉각, UPS, PUE 관련 입력과 중간 계산값을 확인·수정합니다. PUE는 ISO/IEC 30134-2:2026 기준 링크를 제공합니다.
- **광 네트워크 3D 보기**로 Network/MMR 구역, Spine–Leaf 경로 및 광 예산 화면에 바로 이동합니다. 광 단선 시 우회 지연/대역폭은 교육용 가정으로 표시됩니다.
- 기존 2D Gold Pixel Tour, BOM 화면 및 Three.js 모듈 소스는 변경하지 않았습니다.

## 1. 실행 링크

**데이터센터 3D 툴 바로 실행:** [Three.js 3D 화면 열기](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-korean-font-v2)

`engine=three`로 Three.js 엔진을 선택하며, `v=20261031-korean-font-v2`은 브라우저 캐시 갱신용 쿼리입니다.

| 구분 | 바로가기 |
|---|---|
| **최신 Three.js 3D 탐방** | [Three.js 엔진 실행](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=three&v=20261031-korean-font-v2) |
| **기존 3D 렌더 복귀** | [Legacy 엔진 실행](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=legacy) |
| **원본 2D Gold Pixel Tour** | [2D 탐방](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_Campus.html) |
| **Gold Anatomy 개선 탐방** | [Gold Anatomy 실행](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_Gold_Anatomy.html) |
| **Gold Anatomy 8단계 보고서** | [개편 보고서](./architecture/GOLD_ANATOMY_8_STEP_REPORT_20261017.md) |
| **데이터센터 제품·BOM 툴** | [DataCenter 메인](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/) |
| **광케이블·커넥터 BOM 검증** | [SKU별 광도달거리·심수·MPO 종단 보완 기록](./OPTICAL-BOM-VALIDATION-20261018.md) |
| **LS전선 관점 설계 요약** | [DataCenter 메인](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/) 상단 **⚡ LS전선 관점** 버튼: 현재 설계의 트렁크 설치·구매 수량, 심수·커넥터, IT 전력·냉각 연계, 품목 선정 전 확인 사항을 표시 |
| **상세 버전업 이력 TXT** | [LS3D_VERSION_UPGRADE_HISTORY.txt](./LS3D_VERSION_UPGRADE_HISTORY.txt) |
| **20단계 릴리스 보고서** | [STEP20_RELEASE_REPORT.md](./architecture/STEP20_RELEASE_REPORT.md) |
| **단계별 검증 현황** | [LS3D_PROGRESS_STATUS.md](./LS3D_PROGRESS_STATUS.md) |

권장: WebGL2 지원 최신 Chrome/Edge. Three.js가 실행되지 않는 경우 기존 Legacy 링크로 복귀하세요.

## 2. 처음 시작하는 방법

1. 최신 3D 링크 접속 후 화면에 Three.js r186 · PBR 엔진 표시가 나오는지 확인합니다.
2. **운영 형태**에서 AI Data Center, 회사 서버실, On-Premises 중 선택합니다.
3. 왼쪽 7구역 메뉴(모바일은 **구역 선택**)로 원하는 위치를 고릅니다.
4. 화면의 장비나 랙을 클릭하면 오른쪽 설비 정보가 바뀝니다.
5. **랙 단독 보기/내부 보기**를 이용해 해당 설비를 조사합니다.
6. 작업자, 출입문, 광·전력·냉각 연결을 차례로 살펴봅니다.

| 구역 | 탐방할 설비 |
|---|---|
| Campus | 캠퍼스 전체, 출입 보안 및 외부 시설 |
| Utility Yard | 변압기, 수배전, 발전기 연계 |
| Cooling Plant | 냉각탑, Chiller, Pump, CDU |
| Gray Zone | UPS, 배터리, 분전 등 기계/전기 지원 |
| Data Hall | GPU 서버, ToR, ODF, CRAH, 고객 A/B/C 공간 |
| Network/MMR | Carrier 인입, ODF, DWDM/OTN, Core/Spine |
| Operations/Security | 경비원, 방문객, 직원 운영/출입 지원 |

## 3. 3D 카메라 조작

| 기능 | PC | 모바일 |
|---|---|---|
| 회전 | **드래그: 회전** 선택 후 왼쪽 드래그 | 한 손가락 드래그 |
| 확대·축소 | 휠 / 가운데 버튼 드래그 / Ctrl+드래그 / **드래그: 확대/축소** / +·− 키 | 두 손가락 핀치 |
| 화면 이동 | 우클릭 또는 Shift+드래그 / **드래그: 이동** / 방향키·WASD (Shift: 빠르게) | 두 손가락 함께 이동 |
| 설비 선택 | 클릭 | 탭 |
| 전체 캠퍼스 | **전체** 버튼 | **전체** 버튼 |
| 카메라 각도 | **3D** / **평면** | 같은 버튼 |
| 건물 내부 | **지붕 켜기** / **단면 보기** | 같은 버튼 |
| 탐방 | **걷기**, WASD 또는 방향키 | 기기별 조작 일부 제한 가능 |
| 화면 확대 | **전체 화면** | 브라우저 지원 시 사용 |

걷기·방문자 투어에서는 방향키/WASD로 이동하고 드래그로 시야를 바꿉니다. 위의 확대/축소와 화면 이동 드래그는 일반 3D 관찰 화면에서 사용합니다.

랙을 가까이 볼 때 일부 건축 벽/지붕을 일시적으로 숨기는 기능이 있습니다. 실제 CAD 충돌해석 기능은 아닙니다.

## 4. 랙 내부 조작

1. **Data Hall**에서 GPU Rack 또는 ToR Rack을 선택합니다.
2. 오른쪽의 **랙 단독 보기**를 눌러 내부 관찰 모드에 들어간 다음, **랙 조작 패널**의 **전면 카메라 / 후면 카메라**를 누릅니다.
3. **전면 문 열기/닫기**, **후면 문 열기/닫기**를 클릭해 실제 3D 문 회전을 확인합니다.
4. **이전 서버 / 다음 서버**로 서버를 선택하고 **선택 서버 인출/복귀**를 실행합니다.
5. **광 카세트 인출/복귀**를 눌러 내부 광 커넥터와 케이블을 조사합니다.
6. **ToR / 후면 PDU A·B / 서버 NIC 배선** 메뉴를 열어 광/전력 배선을 선택합니다.

랙 42/48U, ToR 위치, 서버 NIC, 광 카세트, PDU A/B 모델은 설명용 형상입니다. 실제 상품/발주 BOM과 동일하다는 보장은 없습니다.

### 서버 조작 패널 접기 / 펼치기 (모바일 개선)

서버 조작 패널의 오른쪽 위에 **「접기 ▴」 또는 「펼치기 ▾」 버튼**을 추가했습니다.

- **모바일(화면 폭 640px 이하)**: 랙을 선택하면 처음에는 화면 우측 하단에 작은 `랙 조작 · 랙 ID | 펼치기 ▾` 제목 표시줄만 나타납니다.
- **「펼치기 ▾」**: 이전 서버, 다음 서버, 선택 서버 인출/복귀, 광 카세트 인출/복귀, 문 열기/닫기 및 ToR/PDU 배선 제어가 다시 나타납니다.
- **「접기 ▴」**: 버튼 목록만 숨기고 3D 랙 화면을 더 넓게 봅니다.
- **PC(화면 폭 640px 초과)**: 기본은 펼침이며 원할 때 접을 수 있습니다.
- 서버 선택/문/인출 상태는 접거나 펼쳐도 **초기화되지 않습니다**. 다른 랙을 선택해도 접기 상태를 유지합니다.

## 5. MMR / 고객별 Co-location

**Network/MMR 구역:** Carrier, DWDM Handoff, ODF Cross-connect, Core의 4개 구획을 골라 장비, 광경로, 출입문 애니메이션을 확인할 수 있습니다. 광 연결 구간을 고르면 관련 경로가 선명해지고 나머지는 흐리게 표시됩니다.

**Data Hall 구역:** 고객 A/B/C의 3개 독립 Cage(격자 펜스) 중 하나를 선택합니다. 각 고객 출입문을 열고 Fiber 연결과 Rack PDU A/B 전력 경로를 독립적으로 확인할 수 있습니다.

## 6. 전력·냉각·광 통신 경로

오른쪽 **흐름 표시**에서 전력, 냉각, 광통신 버튼을 누릅니다. Three.js 화면의 **전력 · 냉각 · 광 3D 연결 보기** 패널을 열어 계통/연결 구간을 선택할 수 있습니다. 입체 Cable Tray와 Pipe, TubeGeometry 및 장비 연결 정보를 제공합니다.

연결은 교육용 개념 경로입니다. 실제 케이블 길이, 정격 전류, 광손실, 대역폭, 냉각수 압력/유량과 일치한다고 해석하면 안 됩니다.

## 7. 장애 상황·직원·보안·내보내기

- **운영 장애 시나리오:** 정상, 전원, 냉각, 네트워크 등 이벤트를 선택하고 KPI/장비 변화를 비교합니다.
- **작업자:** 상단의 **작업자** 또는 **업무 목록 · 시점 선택**을 열어 NPC 동선/근무 상태와 카메라 시점을 확인합니다.
- **방문객 보안:** Campus에서 접수/X-ray/금속탐지/카드리더/출입 게이트 연출을 확인합니다.
- **이중화 구성:** N/N+1/2N을 선택해 가정된 운영 차이를 비교합니다.
- **CSV 내보내기:** 상단 CSV 버튼으로 현재 제공되는 데이터를 저장합니다.
- **회사 서버실:** 소규모 실내 설비만 보고 외부 캠퍼스 경로를 숨기는 별도 시설 모드입니다.

## 8. 검증 상태 및 오류 대응

현재 확인된 결과: STEP 03 사용자 수동 브라우저 기본 점검 6/6 PASS, STEP 14~18의 기존 소스 기반 검증 결과와 별도로 **2026-10-16 Step 19 통합 QA #57 9/9 PASS / 별도 QA #11 5/5 PASS / Pages #937 배포 성공**을 실제 Actions 실행에서 확인했습니다. **서로 다른 커밋의 성공 결과이며**, 실제 모바일 기기 시험·지속 FPS 개선 수치·이전 모든 단계별 QA의 합격까지 검증한 것은 아닙니다. [상세 복구 보고서](./architecture/STEP19_QA_FAILURE_RECOVERY_20261016.md)를 참조하세요.

1. [GitHub Actions 통합 품질 검사](https://github.com/kimheeseo/LSCNS/actions/workflows/ls3d-step19-quality.yml)에서 최신 실행 상태를 확인합니다.
2. PASS가 나오면 해당 Actions 실행의 Artifacts에서 화면 캡처·추적·JSON 결과를 확인합니다.
3. 빈 화면이나 오류가 발생하면 Chrome/Edge의 F12 Console과 Network에서 WebGL2, three.module.js, three.core.js, 404, CORS, MIME 오류를 확인합니다.
4. 새 버전 표시가 보이지 않으면 브라우저 새로고침 또는 캐시 삭제 후 다시 접속합니다.
5. 문제가 계속되면 [Legacy 렌더](https://kimheeseo.github.io/LSCNS/DCI/DataCenter/LS_Datacenter_3D.html?engine=legacy)를 사용합니다.

### 개발자가 로컬에서 확인할 때

저장소를 다운로드하거나 Clone하여 루트 폴더에서 다음 테스트를 실행합니다.

- Node 회귀: node --test DCI/DataCenter/ls3d-three/step14.unit.test.mjs DCI/DataCenter/ls3d-three/step15.unit.test.mjs DCI/DataCenter/ls3d-three/step16.unit.test.mjs DCI/DataCenter/ls3d-three/step17.unit.test.mjs DCI/DataCenter/ls3d-three/step18.unit.test.mjs DCI/DataCenter/ls3d-three/step19.source.test.mjs
- 브라우저 패키지: npm install --no-save @playwright/test@1.56.1 three@0.186.1
- 브라우저 설치: npx playwright install --with-deps chromium
- 정적 서버: python3 -m http.server 8765 --bind 127.0.0.1
- 다른 터미널에서: npx playwright test --config DCI/DataCenter/ls3d-three/step19.playwright.config.mjs

## 9. 버전 업그레이드 및 보호 대상

**[LS3D_VERSION_UPGRADE_HISTORY.txt](./LS3D_VERSION_UPGRADE_HISTORY.txt)** 문서에서 1~20단계별 개발 내용, 소스 폴더 구성, import 버전 쿼리/캐시 무효화, 업그레이드 절차와 롤백 방법을 확인하세요. 최종 검증의 구체적 완료 조건은 **[STEP20_RELEASE_REPORT.md](./architecture/STEP20_RELEASE_REPORT.md)**에 기록합니다.

기존 2D Gold Pixel Tour와 DataCenter BOM의 원본은 이 Three.js 릴리스 범위에서 변경하지 않습니다.

> 주의: 이 도구는 교육/시각화/설계 검토용입니다. 제조사 성능 검증, 도면/CAD/BIM 적합성, 방재·보안·전력보호·통신 광손실 검사의 대체물이 아닙니다.

