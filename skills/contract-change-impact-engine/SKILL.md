---
name: contract-change-impact-engine
description: "공공사업 불변 기준선 스냅샷 동결(freeze_baseline), 변경요청 영향 추적(impact_change), WBS/산출물/검수/비용/일정 STALE 연쇄 전파(apex98) 및 원본 파일 SHA-256 변경 시 재검증 트리거(apex100) 엔진."
---

# 계약 기준선 및 변경영향 전파 엔진 (`contract-change-impact-engine`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex98_public_lifecycle.py`, `../consulting-ppt-master/scripts/apex100_inspection_evidence.py`
- CLI:
  - `python apex_cli.py public-lifecycle freeze --plan plan.json --baseline-id BL-2026-01 --approver pm_lead`
  - `python apex_cli.py public-lifecycle change-impact --baseline baseline.json --change cr_001.json`
  - `python apex_cli.py public-audit retest --previous-report prev.json --updated-files changed.docx`

## 2. 공개 API 및 변경 체인
1. `freeze_baseline(lifecycle_plan, baseline_id, approver=None)`: 승인된 계약/계획 기준선을 불변 스냅샷으로 동결하여 신규 버전 객체만 반환한다(제자리 변이 거부).
2. `impact_change(baseline_plan, change_request)`: `SOURCE/CHANGE -> REQ IMPACT -> CONTRACT IMPACT -> WORK PACKAGE -> IMPLEMENTATION -> RE-VERIFICATION` 체인을 따라 영향받는 WBS, 산출물, 검사 기준, 비용, 일정 항목에 `STALE` 상태를 연쇄 전파한다.
3. `retest(previous_report, updated_files, changed_ids=None)`: 변경된 파일의 `SHA-256` 불일치를 탐지하여 과거 `PASS` 판정을 즉시 `STALE`로 무효화하고 재캡처/재검증을 강제한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI20`, `NI32`, `NIA-F13`, `NIA-F16` 게이트: 승인 전 기준선 수정, 원본 변경 후 과거 `PASS` 로그 재사용, `STALE` 미전파를 즉시 차단한다.
- 협상/변경안이 계약에 공식 편입되기 전에는 별도 변경 브랜치 상태로 유지하며 발주기관 및 CCB 승인 기록 없이는 기준선을 갱신하지 않는다.
