---
name: regulatory-compliance-engine
description: "NIA 99852/99860/99953 게시판 전수 수집 및 6단계 생명주기 상태 검증(apex96), 5대 감리 역할 트랙, LAW-01 정보시스템 안정성 고시 운영/SOP/SLA(BASELINE_ONLY), 공공 AI 거버넌스 및 NI01..NI48 게이트 검증 엔진(apex102_compliance_audit.py)."
---

# 공공 규정, 감리 및 운영안정성 컴플라이언스 엔진 (`regulatory-compliance-engine`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex96_public_standard_kb.py`, `../consulting-ppt-master/scripts/apex102_compliance_audit.py`
- 카탈로그: `../consulting-ppt-master/references/nia-standards-registry.json`, `../consulting-ppt-master/references/nia-compliance-controls.json`
- CLI:
  - `python apex_cli.py standards discover --board 99852 --board 99860`
  - `python apex_cli.py standards verify-local --loc-01 ... --loc-02 ... --loc-03 ...`
  - `python apex_cli.py public-audit audit --artifacts artifacts.json --role-track VENDOR_PREP`
  - `python apex_cli.py public-ops playbook --system sys.json --sla-contract sla.json`
  - `python apex_cli.py public-ops ai-check --spec ai.json`
  - `python apex_cli.py public-gate verify --run-dir ./out`

## 2. 공개 API 및 워크플로
1. 표준 지식베이스(`apex96`): `discover_boards`, `sync_posts`, `ingest_attachment`, `index_spans`, `resolve_revision`, `evaluate_applicability`, `recover_garbled_pdf_pages`, `verify_local_standards`. 6개 불리언(`listed`, `post_opened`, `attachment_acquired`, `full_pages_parsed`, `review_approved`, `currency_verified`)과 8종 상태 열거형을 강제한다.
2. 5대 감리 역할(`apex102`): `compile_control_catalog`, `evaluate_controls`로 `AUDIT_PROCUREMENT`, `AUDITOR_WORKSPACE`, `VENDOR_PREP`, `OWNER_INSPECTION`, `INTERNAL_QA` 역할을 분리하고 `VERIFIED_CLOSED` 종결 시 사람 승인을 필수로 요구한다.
3. 운영안정성 및 공공 AI(`apex102`): `build_ops_playbook`(0 분모 가드, 중복 장애 제거, KST 정규화, 실측 부재 시 `BASELINE_ONLY` 강제), `evaluate_public_ai_compliance`(`REG-12`/`AI-02` vs `DRAFT_NOT_ENFORCED` 분리), `bind_visual_deliverables`(N13 `D73`..`D138`), `verify_release`(`NI01`..`NI48`).

## 3. 실패 조건 및 독립 검토 가드
- `NI01`~`NI11`, `NI26`~`NI29`, `NI38`~`NI48`, `NIA-F01`~`F06`, `NIA-F12`, `NIA-F14`~`F16` 게이트를 적용한다.
- 입안예고, 폐지된 2018/2021 지침, 깨진 CID 문자열, 미확보 첨부, 실측 없는 SLA 100%, 감리 법정 판정 자동 선언을 모두 차단한다.
- 비공개 고객/RFP/KB 자료의 외부 모델 전송 및 공개 저장소 커밋을 금지한다.
