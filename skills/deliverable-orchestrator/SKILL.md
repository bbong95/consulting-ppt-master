---
name: deliverable-orchestrator
description: "ISP, ISMP, SI/DR 구축, 운영/ITO, PMO, 감리 지원, 공공 AI 사업 유형별 논리 산출물 원장과 포맷 파생본(.docx/.hwpx/.xlsx/.pptx/.html) 대사, 고아 요구사항/중복 문서/승인 후 무단 수정 차단 오케스트레이터."
---

# 산출물 통합 오케스트레이터 (`deliverable-orchestrator`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 연계 모듈: `apex82_proposal_deliverables_gate.py`, `apex84_pm_deliverables.py`, `apex97_isp_ismp_methodology.py`, `apex98_public_lifecycle.py`, `apex102_compliance_audit.py`
- CLI:
  - `python apex_cli.py pm run --type SI_BUILD --out ./out_pm`
  - `python apex_cli.py public-lifecycle select --project-type SI_BUILD`
  - `python apex_cli.py public-gate verify --run-dir ./out_run`

## 2. 표준 워크플로 및 데이터 원장
1. 사업 유형(ISP, ISMP, 구축/SI/DR, 운영/ITO, PMO, 감리 지원, 공공 AI)과 확정 RFP, 계약, 표준 기준에 따라 제출 의무 산출물을 선정한다(`ALL_CATALOG`는 검토용이며 제출의무를 자동 증가시키지 않는다).
2. 산출물 원장 필드(`deliverable_id`, 문서번호, `title`, `phase`, `author_role`, `owner_role`, `input_ids`, `requirement_ids`, `rule_ids`, `source_spans`, `planned_due`, `actual_due`, `revision`, `approval`, `artifact_hash`, `primary_format`, `derivative_files`, `status`, `exception_reason`)를 기록한다.
3. 논리적 산출물 수와 포맷 파생 파일(`.docx`, `.hwpx`, `.pdf`, `.pptx`, `.html`) 수를 엄격히 분리 대사한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI21`, `NI22` 게이트: 고아 요구사항, 이름만 다른 중복 문서, 삭제된 기준선 참조, 원본과 파생본 불일치, 승인 후 해시 변조를 차단한다.
- 사업별 예산, 인력, WBS, 산출물 수를 고정 하드코딩하지 않고 실제 계약 및 RFP 입력에서 도출한다.
- 최종 제출 가능 여부는 담당자 승인 기록과 독립 검증 완료 후에만 판정한다.
