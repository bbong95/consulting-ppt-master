---
name: isp-final-review-auditor
description: "NIA ISP 수립 공통가이드 제9판(2025.12 일부개정, LOC-01 p25) 기반 4분야 12개 ISP 최종산출물 검토 기준(ISP-R01..ISP-R12) 및 클라우드 우선 적용 전환 검토 감사 엔진(apex97_isp_ismp_methodology.py)."
---

# ISP 최종산출물 검토 감사기 (`isp-final-review-auditor`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex97_isp_ismp_methodology.py`
- 카탈로그: `../consulting-ppt-master/references/nia-methodology-catalog.json`
- CLI:
  - `python apex_cli.py public-plan final-review --bundle deliverable_bundle.json --project project.json`

## 2. 공개 API 및 12개 검토 기준 (`ISP-R01` .. `ISP-R12`)
`audit_review(deliverable_bundle, project_profile=None)`는 다음 4분야 12개 항목의 근거 연결, 미해결 사항 및 2025.12 일부개정 반영 여부를 검증한다.
1. **필요성, 시급성, 중복성**: `ISP-R01`(현행 문제/개선 사유), `ISP-R02`(이행과제와 사업목표 일관성 및 고아 과제 탐지), `ISP-R03`(차년도 추진 시급성), `ISP-R04`(기관 내외 시스템 중복/연계 비교).
2. **추진 여건 및 기술 적정성**: `ISP-R05`(조직/인력 확보방안 RACI), `ISP-R06`(유관기관 협조체계), `ISP-R07`(단계별 법제도 정비), `ISP-R08`(기술 필수성 및 적용가능성), `ISP-R09`(공식 실용화 사례 및 한계).
3. **클라우드 우선 적용 (`2025.12` 개정 핵심)**: `ISP-R10`(DPG 기본원칙 우선 검토에서 클라우드 기술 우선 적용 및 DR 연계 검토로 전환 반영, 선정/미선정 사유 명시).
4. **규모 적정성**: `ISP-R11`(총구축비 완전성 및 이행과제 비용 일치, 운영유지관리비 분리), `ISP-R12`(TTA HW 용량 산정 버전, 입력/수식 및 결과 검증).

## 3. 실패 조건 및 독립 검토 가드
- `NI15`, `NI16` 게이트: 2025.12 개정 이전 기준을 최신 필수 규칙으로 유지하거나 고아 과제, 미대사 구축비, 미확인 용량 수치가 있으면 차단한다.
- 자동 검토 결과는 사전 점검 초안이며 실제 심사위원 및 주관기관 검토 승인을 대체하지 않는다.
