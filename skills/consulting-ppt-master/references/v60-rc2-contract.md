# APEX V6.0.0 RC2 Full Regression Recovery and Source-to-Review

정식 V6.0.0 전체 수락을 인증하지 않는다. RC1의 기존 품질 및 보안 계약을 유지한다.

## 실행 경로
1. 기존 패키지의 전체 16개 시험 모듈 및 신규 test_apex61을 `python scripts/apex60_selftest.py --out NEW_DIRECTORY`로 실제 실행한다. 17개 필수 모듈을 모두 실행하고 누락/실패/건너뛰기 없이 합격한 결과만 회귀시험 합격이다. 시험 성공과 실제 업무/환경 합격을 분리한다.
2. 소규모 비잠금 참조 산출물에 한해서 `python scripts/apex61_workflow.py project.json --out NEW_DIRECTORY`를 사용한다. `schema=apex61-reference-project-v1`, `scope=UNLOCKED_REFERENCE_ONLY`, `network=OFFLINE`, `sources`(프로젝트 상대 경로 배열), `font_file`(실제 Pretendard Regular 상대 경로), `font_sha256`을 요구한다. 단순 원문 인용은 최대 24단위, 단위별 160자 이하이며 비텍스트/수식/시각 검토 항목은 명시 계획 및 검토가 필요하다. 복잡한 문서는 plan.slides와 plan.trace로 출처 연결을 완결한다. 새 카피는 수치/보호 문구 검사와 명시 의미 검토 기록이 필요하며, 기록만으로 독립 전문 윤문이 증명되지 않는다.
3. 서로 다른 세 구도에서 전체 실제 PPTX/PDF/HTML을 생성한다. 모든 후보에 구조, 텍스트, PDF 서체, 브라우저 콘텐츠 검사를 실행한다. 모든 후보가 성공하고 각 장표의 실제 렌더 해시가 다를 때만 비교한다. 시각 경고가 가장 적은 구도를 선택하여 새 디렉터리에 재렌더한다. 결과는 REVIEW_ONLY 또는 BLOCKED이며 프리미엄 이미지 및 잠금 템플릿 경로를 대체하지 않는다. 실행 종료 코드 2는 검토 전용 상태를 최종 합격으로 오인하지 않도록 한다.
4. HWP/HWPX 본문 및 표/셀 분석과 `hancom_unit` 기존 근거 검증을 유지한다. `python scripts/apex61_hancom_resources.py SOURCE --output REPORT.json`으로 내부 스트림/ZIP 멤버 해시, 래스터 형식/크기, XML 태그 집계, 이미지 참조를 별도 검증한다. 미지원 리소스, OLE, 수식, 원본 조판 및 의미는 독립 검토가 필요하다. 스크립트를 실행하지 않으며 기밀 문서를 패키지에 넣지 않는다.
5. 기존 V4.3/V5.1 native bar는 `apex61_legacy_chart.py`의 명시 범주/수치/최대축/주눈금/단위 계약을 사용한다. 음수는 해당 구형 렌더러에서 차단하며 데이터 범위가 잘리는 최대축, 중복 범주 및 과도한 눈금은 차단한다. 모든 구형 HTML 차트의 축과 단위는 실제 입력으로 설정한다. 최신 D3 번들로 대체한 것은 아니다.
6. G10의 산출물 경로는 검토 루트 아래 상대 경로로 제한한다. `gate-bundle-v57.example.json`에 지정된 8개 증적 파일의 해시를 결속하고 직접 G1~G10 실행 후 원본 증적/산출물 해시를 재확인한다. 이전 2개 해시만 포함한 번들은 재작성해야 한다. 전체 실무 수락, 실제 생성 모델, 비전 검토, Windows, file:// 및 물리적 폐쇄망 검증은 별도 의무이다.

## 적용 원칙
기존 35개 전문 스킬, 이미지 생성 확인, 원문 보존, 템플릿 보호, Pretendard, 전문 카피 및 가운뎃점 금지, Lucian #447/#368/#042, G1~G10을 유지한다. 외부 API, 독립 에이전트, 최신 D3/Three.js, 실제 Windows 및 원본 Hancom 조판을 시험하지 않았다면 합격을 주장하지 않는다. 실제 신규 모듈과 회귀시험의 합격은 전체 미래 산출물 무결점 보증이 아니다.
