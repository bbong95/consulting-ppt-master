---
name: inspection-evidence-engine
description: "외부 LLM 호출 없는 오프라인 결정론적 No-AI 검사증적 엔진(apex100_inspection_evidence.py): 8개 문서 포맷(.hwp/.hwpx/.pdf/.pptx/.docx/.xlsx/.xlsm/.txt) 파싱, 근거 순위화, 원본/캡처 SHA-256 결속, 마스킹 로그, 분모 분리 및 원본 변경 시 STALE 자동 전파."
---

# 오프라인 검사증적 엔진 (`inspection-evidence-engine`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex100_inspection_evidence.py`
- 지원 8대 포맷(매크로 실행 금지): `.hwp`, `.hwpx`, `.pdf`, `.pptx`, `.docx`, `.xlsx`, `.xlsm`, `.txt`
- CLI:
  - `python apex_cli.py public-audit inspect --rfp criteria.json --candidates ./deliverables/*`
  - `python apex_cli.py public-audit retest --previous-report prev.json --updated-files updated.docx`

## 2. 공개 API 및 워크플로
1. `derive_acceptance_criteria(rfp_or_contract_data)`: 확정 계약, 협상안, RFP의 정식 요구사항 ID와 하위조건, 검사기준을 추출한다(자동 생성 조각을 정식 요구사항으로 합산 금지).
2. `rank_evidence(criteria, candidate_files)`: 결정론적 정규화 매칭으로 후보 위치(페이지, 슬라이드, 시트, 셀, 문단)를 추천하며 모호/0건 후보는 `NEEDS_HUMAN_REVIEW`로 분리한다.
3. `capture_original(source_path, page_or_sheet, out_dir, redact_patterns=None)`: 원본 해시와 캡처 해시(`SHA-256`)를 결속하고 파생 캡처 마스킹 이력을 기록한다(원문 이미지 위 추정 텍스트 덮어쓰기 금지).
4. `link_findings(criteria, evidence_captures, findings=None)` 및 `retest(previous_report, updated_files, changed_ids=None)`: 연결된 원본 파일의 `SHA-256` 변경 시 영향 항목을 자동으로 `STALE` 처리한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI30`~`NI32` 게이트: `total_criteria`, `evaluated_count`, `pass_count`, `fail_count`, `needs_human_review_count`, `not_applicable_count`, `stale_count` 분모를 엄격 분리한다.
- `MISSING`이나 `NEEDS_HUMAN_REVIEW`를 절대 `PASS`로 집계하지 않는다.
- 검사 증적 준비 상태와 발주기관 담당자의 법적 검사 승인은 별도 절차로 구분한다.
