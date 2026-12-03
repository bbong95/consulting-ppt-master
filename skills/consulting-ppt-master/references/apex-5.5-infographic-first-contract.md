# APEX V5.5 — PREMIUM INFOGRAPHIC FIRST (최우선 기본 실행 경로)

V5.4와 기존 30개 스킬, 60종 시각화, G1~G10 보존. 신규 기본 모드는 PREMIUM INFOGRAPHIC. 모든 신규·전면 재제작 PPTX/HTML에 적용. 사용자가 명시한 CLASSIC/교육/정밀표 전용/부분수정 등은 예외를 기록하되 프리미엄 완성본으로 부르지 않는다. 고객 CI와 보호 영역은 변경하지 않는다. 이전 DRAFT 허용은 필수 이미지가 전혀 없는 정상 제작 결과를 제공할 근거가 아니다.

## 실행 순서 (필수)
1. SOURCE: 원문 전체를 실제 읽고 정확 인용/위치/해시, 목적·독자, 판단 질문, 주장과 근거, 조건과 예외, 사실·제안·추론·예시 구분. 주제별 논리와 1장 1메시지. RFP의 상세 원문은 추적표로 분리. 근거 없는 주장·숫자 금지.
2. INFOGRAPHIC FIRST: 모든 장표의 visual.role, mode, relationship, focal_message, design_reason, motion_intent, information_zone을 명시. 핵심 이미지 대상 cover/opening/closing/visual_explainer 및 의미상 필요한 장표는 generated. 정밀 표/수치 중심은 data 모드 및 정밀성 근거를 명시. 그 외에는 native 관계와 선택 근거 기록. 기본 generated 최소 비율은 정밀 데이터 장표 제외 대상의 30%(올림), 표지·오프닝·결론 및 지정 핵심 장표 필수; 비율은 미학 점수가 아닌 무이미지 우회 방지 하한. 주제별 필요한 이미지 수는 늘릴 것. 동일 이미지 재사용으로 수를 채우지 않는다.
3. 실제 `premium_v55.py prepare` 실행. 생성 이미지가 없으면 WAITING_FOR_ACTUAL_IMAGE_GENERATION. 호스트는 art_workorder의 대상별 작업지시서를 실제 사용 가능한 이미지 생성 도구에 전달하여 생성·시각 검토·재생성한다. 기본 요청 모델은 기존 G7 정책. 이미지 모델 이름·호출 여부를 임의로 지어내지 않는다. 도구 없음/실제 이미지 없음/오류 시 BLOCKED, 보고서와 작업지시서만 제공. DRAFT 이름을 붙여 무이미지 덱을 제공하지 않는다. 이미지의 실제 byte SHA-256, 원본 출처·역할, generation_record(JSON)와 그 해시, 실제 tool/generation_id/requested_model/confirmed_model/model_confirmation_basis/image_sha256/visual_role/reviewer/critique/review/anchor_review/text_free_review를 연결한다. 모델 미확인은 UNKNOWN 기록, 내부 검토만 허용. 권한 없는 다른 모델 대체 금지. 검증은 기록 결속이지 모델 인증 아님.
4. COMPOSITION: 각 그림의 피사체·정박점과 정보 안전 영역을 공동 설계. 편집형 제목·수치·핵심 라벨 및 기술 연결선; 텍스트나 로고가 고정된 배경 이미지 금지. 유의미한 이미지 최소 한 변 512px, 슬라이드 실제 가시 영역 12% 이상(검사 하한, 배경/마스터/작은 로고만으로 대체 금지). 해시와 실제 PPTX 그림, HTML 내장 이미지 모두 대조. 정보 관계별 독립 시각 구조 선택. 기술 관계는 정확한 native 도식, 정책은 위임·책임·환류, 연구는 증거·결과·한계, 재무는 수치·대안·전제. 반복 균등 카드·표·문자 나열의 실제 위험을 보수적으로 탐지하되 정밀 표/실제 관계는 정당화.
5. TYPOGRAPHY: 공식 Pretendard (한글/영어) 및 Pretendard JP (일본어); 공식 9종에서 요청한 7종 Thin 100, Light 300, Regular 400, Medium 500, SemiBold 600, Bold 700, Black 900. 200/800은 기본 선택 제외. Thin은 큰 장식 숫자/짧은 디스플레이 전용, 작은 본문 금지. 실제 공식 static TTF/OTF는 사용자/실행 호스트가 공식 릴리스에서 설치. `APEX_PRETENDARD_DIR`에 두 가족의 7종씩 실제 파일이 있어야 한다. `typography_v55.py`가 fontTools 메타데이터/굵기/한글·가나·영문 cmap/문자별 glyph 검증. 크기 및 역할별 굵기, 언어별 얼굴 지정, PPTX run의 Latin/EA/CS, HTML family/weight 명시, 실제 측정 및 렌더 확인. 일본어(한자만 있는 경우 포함)는 lang=ja 또는 문서 APEX_LOCALE=ja로 명시. 로컬 설치 폰트 기반 HTML(네트워크 없음), 사용 환경에 설치 안 된 경우 실제 폰트 동일성 보장 불가. 폰트 원본 파일은 이 플러그인에 배포하지 않는다. 기존 CI의 고정 폰트는 보호 예외를 기록. PDF 폰트 fallback은 실제 렌더로 차단. 문서/스프레드시트 등 외부 제작기는 동일 정책을 적용하되 이 엔진은 PPTX/HTML 중심이며 그 형식의 실제 폰트 시험은 별도.
6. MOTION: DesignBookmark Motion은 UI 레퍼런스 디렉터리로서 확인 가능한 모션 패턴을 정보 목적에 맞춰 재설계. 외부 페이지 코드·미확인 컴포넌트를 전부 도입했다고 주장 금지. `layered_runtime_v55.html`은 기존 SVG/D3 3.5.6과 독립 WAAPI로 이미지 마스크 reveal, 단계별 클립/이동, 스프링 전개, 선 그리기, 관계 그래프 상태 전환, 실제 값 기준 D3 차트, 진척 표시, 단계 애니메이션 pause/seek/replay, 포커스, 모션 off/reduced-motion. 상태 반복 흐름과 유한 단계 타임라인은 구분. UI 기법은 적합한 곳에만 적용, 의미 없는 반복·광고성 효과 금지. 전체 HTML 자산 내장, 글꼴 로컬 사용. PPTX 정적 편집형 객체 및 실제 Office에서 지원하는 전환만 사용; HTML 웹 인터랙션을 PPTX 구현했다고 주장 금지.
7. BUILD: `premium_v55.py build`가 원문/시각계획/생성 이미지 실물/폰트 검사를 먼저 통과해야 임시 디렉터리에서 V5.4 후보를 실제 제작. 지원되지 않는 관계·고객 템플릿은 자동 단순화하지 말고 원본 보호 맞춤 설계를 수행하고 동일 preflight, actual output audit 필수. 후보 3종 실제 렌더·원문 텍스트/실물 이미지/폰트·가려짐 검사 및 실제 비평. 후보를 사용자에게 완성본으로 제공 금지.
8. SELECT: `premium_v55.py select`는 실제 3종 후보와 모든 후보 비평 및 해시, 원문과 자산을 재확인. 실제 선택본을 PDF로 렌더하고 본문·이미지 영역·폰트·가려짐 검사. 전체 실제 이미지 시각 검토, 수정, 재렌더, 브라우저 기능 검사, G1~G10을 실제 수행하기 전에는 REVIEW_ONLY. 최종 QA 미수행/미합격이면 최종 파일 제공 금지(사용자가 명시적으로 중간 검토본 요청한 경우에만 검토용). 항상 `audit`로 실제 전달 파일 확인. 실제 API/모델/미학/수주 보증 금지. 독립 의미/시각 전문가 검토 필요.
9. ANTI-BYPASS: 기본 프리미엄 작업은 기존 저수준 스크립트의 직접 호출로 대체하지 않는다. 수정한 8개 CLI는 guard로 legacy 명시 또는 premium custom brief 검증 전 실행 차단. 기존 라이브러리/API 및 기타 오래된 엔진은 호환용으로 남아 있어 OS 수준 우회 금지는 아님. 구형 엔진을 사용해 이미지가 없는 파일을 정상 완성본으로 제공하지 않는다.

## 실제 실행 명령
```
python scripts/premium_v55.py prepare brief.json --report preflight.json
python scripts/premium_v55.py build brief.json --out internal-candidates --report build.json
python scripts/premium_v55.py select brief.json internal-candidates selection.json --out internal-selected --report select.json
python scripts/premium_v55.py audit deliverable.pptx --brief brief.json --html deliverable.html --report audit.json
python scripts/test_premium_v55.py
```

신규 코드 검사만으로 G1~G10 합격이나 디자인 품질을 보증하지 않는다. 공식 Pretendard 저장소: https://github.com/orioncactus/pretendard (v1.3.9 공식 릴리스, Pretendard 및 JP). DesignBookmark Motion: https://designbookmark.com/motion (확인 가능한 UI 모션 레퍼런스, 전체 코드를 가져오지 않음).
