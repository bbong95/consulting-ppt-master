# APEX V4.2.0 — IMAGE FIRST / HYBRID NATIVE
V4.1의 여섯 게이트, 원문 정확성, 12대 관계, 21종 구조, 60종 패턴 및 기존 23개 스킬 유지. 아래 G7을 추가하며 이전 조항을 완화하지 않는다.

## G7 GENERATED HERO VISUAL
제안 발표/수주/프리미엄 시각 개편에서 자동 진입. 사용자가 지정한 생성 모델 우선. GPT Image 2.5 기본 모델은 `gpt-image-2.5-sunburst`, 빠른 반복용 `gpt-image-2.5-flare`는 명시 승인 또는 품질에 맞는 경우만. 공식 모델 ID는 OpenAI API 공식 문서에서 검증한다. 모델을 직접 선택할 수 있는 이미지 API/도구를 사용하되 키나 비밀을 임의 생성하지 않는다. ChatGPT 기본 생성 도구가 모델 ID를 제공하지 않으면 실제 모델 UNKNOWN, 정확한 버전 사용 주장을 하지 않는다. 지정 모델 검증 실패 시 DRAFT/BLOCKED. 타사 모델 임의 대체 금지. 생성 기능이 없으면 이미지 프롬프트/레이아웃 계획만 제시하거나 DRAFT 제공. 텍스트나 단순 도형을 생성 이미지로 위장 금지.

### Visual architecture
- Storyboard 단계에서 핵심 장표별 hero asset brief: 메시지, 목적, 사진/3D/일러스트 유형, 주 피사체, 텍스트 여백, 화면비, 색/조명, 사실·개념 구분, 사용 위치, 모션 의미. 기술 관계는 native 도형과 연결선으로 유지. 차트, 수치, 주요 한글, RFP ID, 기관 로고는 별도 편집형 객체. 이미지 안에 정밀 스펙/실제 화면/로고/인증/성과를 생성하지 않는다. 생성 장면은 실제 시설·구축 완료·실측 데이터가 아닌 개념 이미지로 표시.
- 표지/오프닝, 기술 핵심 장표, 시각 전환 장면, 결론에서 차별화된 생성 비주얼을 우선. 모든 페이지 강제 생성 금지. 핵심 이미지 사용 수와 장표 선택 근거를 기록하며, 반복/stock-like/저해상도/무의미한 네온 장식/텍스트 삽입/개념 오해는 교체한다. 최소 3개 핵심 장표는 실제 이미지 포함 후보 3개 서로 다른 구도 비교(기존 G3 유지). 원본 템플릿 보호 우선, 사진 원본 종횡비와 로고 바이트 보존, 합리적 크롭만 허용.
- PPTX는 생성 이미지 자체가 교체 가능한 개별 picture이고 정보/도식은 native editable. HTML은 같은 asset의 독립 SVG/DOM 레이어에 이미지 내장, 실제 D3 데이터 마크, 의미 중심 이미지 reveal/마스킹/패럴랙스/경로 강조, 모션 OFF 및 reduced-motion/정적 최종 프레임 유지. PNG/JPEG 한 장의 전체 슬라이드로 정보 대체 금지. 외부 리소스 및 온라인 API 런타임 의존 금지.
- 생성 이미지마다 실제 생성 ID, 도구, 요청 모델, 확인 모델/확인 근거, 원본과 파생 asset SHA256, 픽셀 크기, 크롭/보정 방식, 장표 번호, 시각 리뷰 결과/근거를 기록. 외부 사진/이미지의 권리 및 출처 별도 기록. 모델 확인 없는 이미지는 실제 생성 여부와 모델 확인을 분리한다.
- 제작 후 최종 PPTX/HTML의 실제 그림 byte hash, 장표별 사용, 독립 텍스트/도식, 시각적 오류/왜곡 및 외부 접근을 검증. `python scripts/image_gate_v42.py image-evidence.json --output image-gate.json` 및 기존 `release_gate_v41.py`를 모두 실행한다. 한쪽이라도 BLOCKED이면 최종본으로 배포 금지. 검사 코드는 파일 무결성 및 제한된 구조를 검증하며 전문 리뷰/모델 인증을 대체하지 않는다.

공식 모델 참고: https://developers.openai.com/api/docs/models/gpt-image-2.5-sunburst ; https://developers.openai.com/api/docs/guides/image-generation ; https://openai.com/index/introducing-chatgpt-images-2-5/
