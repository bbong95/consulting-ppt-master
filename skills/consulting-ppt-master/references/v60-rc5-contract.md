# APEX V6.0.0 RC5 - Acceptance Register & PDF Replay

RC5는 정식 V6.0.0 수락이 아니다. 이전 모든 보호/프리미엄/한국어/게이트 계약을 유지한다. `v60-acceptance-checklist.md` 및 `.json`은 최초 100개 세부 항목, 상위 33개, 구도 위험 14개, 신규 5개를 모두 관리한다. 152행은 중복 상하위 요구를 포함한다. `VERIFIED_SCOPE`와 `RESOLVED_SCREEN`은 명시된 좁은 검증 범위의 결과만 뜻한다.

## 신규 실행
- `python scripts/apex64_acceptance.py references/v60-acceptance-checklist.json --out checklist-validation.json`으로 133개 필수 ID, 중복, 상태 및 증적 해시를 검사한다. 미해결 항목 또는 검사 오류가 있으면 반환값 2. 검사기가 실제 전문가 신원이나 실모델 응답을 독립 인증하지 않으며, 정식 출시 자동 승인을 부여하지 않는다.
- `python scripts/apex64_source_diff.py --root SOURCE_DIRECTORY --old OLD.hwpx --new NEW.hwpx --out NEW_DIFF.json`은 HWP/HWPX 등 기존 인벤토리 형식의 버전 변경을 정확한 locator 및 추출 내용의 해시로 기록한다. 문서 내용과 수치 비교, 추가/삭제, 검토 필요 객체를 구분한다. 원본 변경 금지, 의미 기반 자동 승인 및 자동 추적성 재매핑 금지. 파일 이름/경로가 달라 Source ID가 바뀌는 경우에도 추적성 재검토한다. 보고서에는 실제 원문 텍스트를 직접 저장하지 않는다. 실제 버전 비교 검증은 HWPX 2개, HWP 버전 비교는 신규 별도 실문서 쌍 미검증.
- `apex63_release.verify_pdf_screen`에서 실제 PDF 전체를 임시 디렉터리에 다시 렌더하고 픽셀, 메타데이터, 위험 목록, PDF 해시와 페이지 순서를 대조한다. 렌더 해시만 재계산한 위조 이미지를 거부한다. `apex57_pipeline.release_checks`는 실제 화면 재현과 명시적으로 합성 표시된 증적의 차단을 추가한다. 합성 표시가 없다는 사실 자체는 진짜 공급자/검토자 인증이 아니다.
- P28 의존성 그래프와 P44 의사결정 트리의 가로 방향, P30 그룹 배치의 표현을 수정했다. P45/P46/P48 입력은 실제 제공된 의사결정 임계값을 선택적으로 반영한다. 원래 시험 좌표/의미 또는 경고 임계값을 조작하지 않는다.
- `python scripts/apex60_selftest.py --out NEW_DIRECTORY`의 필수 20개 모듈 실제 전수 시험을 실시한다. 등록 시험 277건 PASS, 60종 참조 렌더 및 실제 PDF 픽셀 재현 60/60, 구조/텍스트/서체/브라우저 콘텐츠 오류 0, 유사 구도 경고 8건. 직접 file:// 미검증은 여전히 차단.

## 정식 수락 차단
실제 외부 생성형 모델/독립 Vision Critic, 프리미엄 실무 및 비잠금 G8/G9 어댑터, 잔여 8개 위험 검토, 범용 자동 수정 및 독립 에이전트, 최신 D3/Three.js 번들 실제 통합, Windows PowerPoint/한컴 원본 조판/직접 파일 및 물리적 폐쇄망 검증은 미완료다. 이전의 33개 상위 항목만이 아니라 최초 세부 100개도 검토 대상으로 유지한다. 모든 미래 문서의 무결점 보증은 불가능하다.
