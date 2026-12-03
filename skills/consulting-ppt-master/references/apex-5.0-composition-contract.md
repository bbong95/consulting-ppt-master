# APEX V5.0 COMPOSITION FIRST — G9
## 1. Reference grammar
레퍼런스의 화면을 그대로 캡처하거나 예시 수치를 가져오지 않는다. 밝고 어두운 장면의 리듬, 중심 피사체, 전후 대비, 연결 흐름, 그림과 설명의 시각 정박점, 색상·명암·타이포 위계, 여백과 보호 CI를 추출한다. 출처의 사실/디자인을 분리한다.
## 2. Compose first
장표별 하나의 핵심 질문과 관계를 정한다. 소스 관계에 맞춰 그래픽 중심, 네이티브 라벨, 각 요소의 앵커·시선 흐름·안전영역을 지정한다. 이미지 내 글자/숫자/로고 생성 금지. 이미지가 핵심 그래픽이 되도록 대형 불투명 카드가 피사체를 가리지 않게 하고, 필요한 곳에만 국소 페이드·명암 보정·정박선·캡션을 사용한다. 한 장마다 형태를 바꾸는 것이 아니라 내용에 맞는 구도를 선택한다. 비교·일정·정량 차트는 실제 관계와 값이 우선이다. 장면의 시각적 개념이 기술 관계와 어긋나면 편집형 도식으로 바꾼다.
## 3. Executable composition
`python scripts/compose_v50.py <composition-plan.json> --output <background.jpg>`: canvas, theme, art(파일 경로 매핑), windows(art,x,y,w,h,crop,center,fade,round,brightness,opacity)를 입력하는 실제 합성기. 1280×720 가상 좌표 또는 보호 영역에 맞춘 본문 캔버스 사용. 배경 생성 모델 확인 정책은 G7 유지. `layered_scene_v43.py`의 독립 PPTX/HTML 렌더러에서 편집형 정보 및 상태 전환을 결합한다.
## 4. G9 검사와 반복
`python scripts/composition_gate_v50.py <layered-manifest.json> --review <review.json> --output <result.json>`. manifest에 composition 배열(각 slide, pattern, theme, art_windows)을 추가한다. 검사기는 이미지 등록 영역/크롭/좌표, 독립 배경, 텍스트 위치, 실제 backplate 및 불투명 native fill의 추정 대비(15분위, 큰 글자 3:1, 기타 4.5:1), 텍스트 사각형 교차를 확인한다. 대비·충돌 플래그는 실제 렌더로 판단하고 수정한다. review의 reference_comparison, all_slide_full_size_review, independent_visual_review, core_candidate_comparison, post_fix_full_render는 실제 검증 근거 없이는 PASS 금지. 세 가지 서로 다른 핵심 후보와 전수 수정·재렌더 이력을 유지한다. 자동 검사는 글리프 경계, 정확한 이미지-의미 대응, 미학, 전문 심사, 실제 수주를 인증하지 않는다. 검증 미충족 또는 플래그 존재 시 BLOCKED; 기존 G1~G8도 실행. 생성 모델이 실제로 식별되지 않으면 UNKNOWN 기록.
