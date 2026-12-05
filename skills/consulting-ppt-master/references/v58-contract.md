# V5.8.0 Hancom Source and Pattern Engine (REVIEW_ONLY)

V5.5~V5.7의 기존 계약과 원본 보호 및 배포 차단을 완화하지 않는다. 신규 엔진은 다음 실행 경로를 제공한다.

## 원문 구조
- `python scripts/apex58_hancom.py input.hwp --output source-map.json` 또는 동일 명령에 `.hwpx` 입력. 로컬 읽기 전용. 원문 비변경 검증, HWP 압축 꼬리 CRC32/ISIZE 검증, HWPX MIME/manifest/spine/namespace 검증, XML 및 ZIP 안전성 검사.
- `apex56.py inventory`의 두 확장자는 같은 구조 스키마를 사용한다. 표, 행/열, 병합 범위, 문단 및 셀 위치 추적, 중첩 구조, 시각 객체 및 부속 리소스 검토 항목을 보존한다. HWP의 미확인 LIST_HEADER 변형과 암호화/DRM, 시각 및 OLE/수식 등은 검토 또는 차단하며 추정하지 않는다. HWPX 기존 ID는 재생성한다. `evidence_v52.py`의 `hancom_unit` locator를 직접 사용한다.
- 실제 사용자 자료는 로컬 시험에만 사용하고 패키지에는 익명 합계만 넣는다. 모든 추출 값에 의미 검수 및 필요한 한컴 원본 화면 검수를 추가한다. 본 제품은 한컴의 HWP 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.

## 시각화 및 서체
- `python scripts/apex58_patterns.py --help` 후 `apex-pattern-brief-v1` 데이터 작성. 각 P01~P60 유형은 자체 의미/입력 계약을 따르고 일부 레이아웃 기본 요소를 공유한다. 임의 값/관계 생성 금지. Source ID가 제공되었더라도 실제 원문 인벤토리와 대조해야 한다. 참조 제작 결과는 REVIEW_ONLY이며 실제 배경 이미지 및 잠금 템플릿을 자동 보장하지 않는다.
- `python scripts/apex58_fonts.py /local/font-directory --out new-probe`는 14개 실제 서체를 LibreOffice PDF와 Chromium CDP에서 검증한다. 입력 서체는 사용자가 적법하게 제공하고 설치해야 한다. 서체 바이너리를 번들하지 않는다. 실제 Windows PowerPoint 렌더 및 file://는 별도 확인.

## 외부 API
- 실제 API 사용은 외부 정보 전송/요금 동의 및 사용자가 설정한 OPENAI_API_KEY가 필요하다. 자동으로 키를 생성하거나 출력하지 않는다. 폐쇄망 및 기밀 원문 전송 금지. `apex58_provider.py generate --request job.json --out existing-empty-dir --allow-external`, 또는 `apex57_assets.py job.json --adapter apex58_openai_adapter.py --out new-dir --allow-external --retries 1` (job의 external_api_consent=true 필요). API 실패/결제 불확실 시 자동 재시도 금지. 실제 사용 가능한 모델 및 가격을 운영자가 사전 확인. 응답 모델 누락은 UNKNOWN, 모델 불일치는 차단. 이미지 자체가 증명되지 않은 경우 기존 G7 차단.
- `apex58_provider.py critique --image rendered.png --expected expected.txt --model <operator-selected-model> --out review.json --allow-external`은 실제 픽셀을 구조화 검토한다. 외부 전송 및 과금 동의 필수. 모델 출력은 참고 판단이며 전문가 독립 검토 대체 금지. 응답 해시와 이미지 해시 결속. 실제 실행 자격 없으면 미검증.

## Office 및 릴리스
- `apex58_office_animation.ps1`은 Windows Office COM이 실제 제공되는 경우에만 실행. `apex58-office-animation-v1` 계획에 input_sha256, scope=UNLOCKED_REVIEW_ONLY, protected_shape_keys, effects( slide, shape_id, shape_name, effect=fade, duration, delay )를 명시. 기존 애니메이션이 있는 슬라이드 및 잠금 자료는 거부. 원본 비변경, 신규 파일 저장 후 다시 열어 COM 효과를 검증. 미실행 상태를 PASS로 표시 금지. 실제 slideshow playback, G1~G10, 모든 원본 보호 조건 재검수.
- 신규 D3 v7 실물 번들은 확보되지 않았다. 기존 D3/WAAPI 런타임 보존. 기존 Lucian #447/#368 유지. #095/#170 및 신규 요소는 미이식. 본 릴리스는 V6.0 최종 완성판이 아니다.
