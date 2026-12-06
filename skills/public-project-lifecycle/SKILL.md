---
name: public-project-lifecycle
description: "전자정부지원사업 사업관리매뉴얼 V6.0(LOC-03) 기반 6단계 36개 표준 프로세스(PM.A01..PM.F03, F00 상시 트랙), 주체별 RACI 매트릭스 및 증거 기반 상태전이 엔진(apex98_public_lifecycle.py)."
---

# 공공사업 전 생애주기 프로세스 (`public-project-lifecycle`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex98_public_lifecycle.py`
- 카탈로그: `../consulting-ppt-master/references/nia-lifecycle-processes.json`
- 네임스페이스 불변식: `PM.A01`..`PM.F03` 코드를 사용하여 디자인 프로파일 `D01`..`D144`와 충돌을 원천 차단한다.
- CLI:
  - `python apex_cli.py public-lifecycle select --project-type SI_BUILD`
  - `python apex_cli.py public-lifecycle raci --project-type SI_BUILD`

## 2. 공개 API 및 워크플로
1. `select_processes(project_type, contract_type=None, scale=None)`: 발주/계획(`A`), 착수(`B`), 분석/설계(`C`), 구축/시험(`D`), 전개/종료(`E`), 상시관리(`F`, `F00` 전 주기 병행) 중 적용 프로세스와 LOC-03 부록 1~4 표준 산출물 목록을 선택한다.
2. `build_raci(selected_processes, stakeholders=None)`: 주관기관, 전문기관, 발주기관, 조달기관, 수행사업자, 감리법인의 복수 역할/공동수급/위임발주 RACI 매트릭스를 생성한다.
3. `transition(process_state, target_status, actor=None, evidence_ids=None)`: `NOT_STARTED`, `DRAFT`, `SUBMITTED`, `UNDER_REVIEW`, `CORRECTION_REQUIRED`, `APPROVED`, `SUPERSEDED`, `CANCELLED`, `BLOCKED` 간 증거 기반 상태전이를 수행한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI17`~`NI19` 게이트: `PM.D01` 네임스페이스 위반, `F00` 상시 트랙의 순차 종료 강제, 사용자 승인 증거 없는 `APPROVED` 위조를 차단한다.
- `PLAN_BASELINE_ONLY` 모드에서는 `actuals` 없는 진척률, EVM, 지급액, 검사 완료 판정을 금지한다.
- 사기업/해외 프로젝트에 NIA 공공 프로세스를 무조건 강제하지 않고 계약/사업 유형에 따라 선택 적용한다.
