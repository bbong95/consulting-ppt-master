# APEX V6.0.0 RC9 — Lossless Pagination & Viewport Coverage

기존 RC8 및 이전의 모든 보호/프리미엄/원문/독립 검토 계약을 유지. 정식판 수락 아님.

## 자동 분할
`apex61_workflow.py`의 `UNLOCKED_REFERENCE_ONLY` 프로젝트에서 `auto_paginate: true`를 명시. 선택적 `pagination_max_rows: 1..6`. 검증된 기존 계획의 행을 순서대로 유지하면서 제목만 반복하여 분할한다. 기존 source ID 직접/부분/별첨/제외 상태는 변경하지 않는다. 기존 3개 구도에 맞을 수 있는 최소 분할을 찾되 한 행이 단독으로도 불가능하거나 최대 150장 초과 시 차단한다. 전체 실제 후보 렌더 및 검수 후에만 REVIEW_ONLY. 기존 원문 계획 `original-plan.json`, 분할 계획 `plan.json`, 매핑 `pagination.json`을 함께 보존. 프리미엄 이미지/잠금 템플릿 제작에 적용 금지. 사용자가 장표 수 고정한 작업에는 자동 분할을 켜지 않는다.

## 직접 파일 검증 재현
`python scripts/apex56_browser_qa.py deck.html --expected expected.json --sha256 <검증대상 HTML SHA256> --out browser-direct.json`.
`expected.json`은 승인된 Scene에서 생성된 페이지별 예상 텍스트 배열. 필요 시 `--chromium <설치된 Chromium 실행파일>` 지정. `--content-only`는 진단 전용, 직접 실행 합격으로 처리하지 않는다. 정확한 file URI, 전체 장표 3개 뷰포트, 실행 전후 해시, 모든 보조 리소스 요청 검사를 수행. 실제 물리적 폐쇄망, Windows PowerPoint, 한컴 조판은 별도.

## 회귀 및 등록부
`python scripts/apex60_selftest.py --out new-regression` 24개 모듈 필수. `--reference-only`는 60종 실제 제작 및 세 뷰포트. 171개 필수 등록부 v5 및 RC9 버전 일치. 외부 및 전문 검토 미검증은 배포 금지.
