---
name: project-management-deliverables
description: "SI 구축(SI_BUILD), ISP/ISMP 컨설팅(ISP_ISMP), 유지보수 및 운영(MAINTENANCE_ITO) 전 생애주기 PM 산출물(.md, .docx, .hwpx), 실수식 엑셀(WBS, EVM, RTM, RAID, SLA, ITSM, ICD/ERD, MM, FP/TCO, EOSL, MTBF/MTTR), 다중 패턴 PPTX(apex86), D3 v7.9.2 HTML 및 PM1~PM8 품질 게이트 통합 엔진."
---

# 사업관리(PM) 산출물 통합 엔진 (`project-management-deliverables`, APEX V7.0.0)

## 1. 개요 및 적용 표준
`apex84_pm_deliverables.py`는 공공 및 엔터프라이즈 IT 사업의 3대 유형(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)에 대해 전 생애주기 PM 산출물 패키지를 오프라인에서 결정론적으로 생성하고 Fail-Closed 품질 게이트(`PM1`~`PM8`)로 검증한다.
- 준수 표준: 전자정부 정보시스템 구축 및 운영 지침, 정보시스템 감리 기준, 전자정부 PMO 운영 지침, ITSM 및 ISO 20000, SW사업 대가산정 가이드, PMBOK
- 실행 모드:
  - `PLAN_BASELINE_ONLY` (기본값): 모든 WBS 작업의 `actual_pct=0.0`, `ev=0.0`, `ac=0.0` 유지, SPI/CPI를 `BASELINE_ONLY [실적 입력 필요]`로, SLA 달성률을 `BASELINE_ONLY [월간 실측 입력 필요]`로 표기하여 허위 진척률/성과 수치 생성을 원천 차단한다.
  - `EXECUTION_TRACKING`: 명시적 `actuals_source` (`--actuals`)가 제공된 경우에만 실행되며(미제공 시 Fail-Closed 중단), 실측 데이터 기반 EVM(SPI, CPI, EAC) 및 SLA 점수를 산출한다.
- 핵심 자산:
  - 엔진 모듈: `../consulting-ppt-master/scripts/apex84_pm_deliverables.py`
  - 테스트 스위트: `../consulting-ppt-master/scripts/test_apex84.py`
  - 산출물 카탈로그: `../consulting-ppt-master/templates/pm-deliverables-catalog.json`
  - 마스터 프롬프트: `../consulting-ppt-master/templates/pm-deliverables-master-prompt-v70.md`

---

## 2. 지원 사업유형 및 핵심 산출물 (`.md` + `.docx` + `.hwpx` + `.xlsx` + `.pptx` + `.html`)

모든 서술형 산출물은 `apex85_formal_doc_engine.publish_formal_bundle`을 통해 표지 메타데이터, 제개정 이력, R&R 매트릭스, 단계별 수행절차, 점검표(`[PENDING_AUDIT]` 준수), 승인 서명란을 갖춘 제출용 `.md`, `.docx`, `.hwpx`로 동시 발행되며 HWPX 라운드트립 검증을 수행한다.

### 2.1 `SI_BUILD` (구축사업: 시스템 구축, 고도화, 차세대, DR 구축)
- 생애주기: 착수, 분석, 설계, 구현, 시험, 전개, 완료
- 주요 산출물:
  1. `01_project_management_plan.{md,docx,hwpx}`: 사업수행계획서(PMP)
  2. `02_wbs_master_schedule.xlsx`: WBS, 선후행 의존성 DAG, 주공정(Critical Path), `=IF(SUM(...)=0,"실적 입력 필요",...)` 가드 적용 EVM 수식
  3. `03_requirements_traceability_matrix.xlsx`: RFP 추출 요구사항 추적 매트릭스(RTM) 및 준수율 수식
  4. `04_weekly_monthly_progress_report.{md,docx,hwpx}`: 주간 및 월간 공정 보고서
  5. `05_raid_risk_issue_register.xlsx`: RAID 위험/이슈/가정/의존성 대장(점수 및 등급 수식)
  6. `06_change_configuration_register.{md,docx,hwpx}`: 변경(CR/CCB) 및 형상(CI) 관리대장
  7. `07_qa_audit_checklist.{md,docx,hwpx}`: 품질보증 및 감리 점검표 (미수행 항목 `[PENDING_AUDIT]` 표기)
  8. `08_test_plan_results_defects.{md,docx,hwpx}`: 통합 및 인수시험 계획, 결과서 및 결함대장
  9. `09_security_management_checklist.{md,docx,hwpx}`: 보안관리 계획 및 점검표
  10. `10_training_handover_warranty_plan.{md,docx,hwpx}`: 교육, 기술이전, 인수인계 및 하자보수 계획서
  11. `11_interface_icd_and_erd_spec.xlsx`: 연계 인터페이스(ICD) 및 데이터 모델(ERD) 용량/보안 수식 명세서
  12. `12_data_migration_cutover_runbook.{md,docx,hwpx}`: T-24h..T+24h 시간대별 데이터 이관, 전환 및 롤백 실행서
  13. `13_monthly_mm_staffing_plan.xlsx`: 역할별 월별 투입공수(MM) 매트릭스 (`=SUM` 수식, 미확정 단가 `[제안사 확인 필요]`)
  14. `pm_report_deck.pptx` 및 `pm_dashboard.html`

### 2.2 `ISP_ISMP` (ISP/ISMP 컨설팅사업)
- 생애주기: 착수, 현황분석(As-Is), 목표모델(To-Be), 이행계획, 완료
- 주요 산출물:
  1. `01_isp_project_management_plan.{md,docx,hwpx}`: ISP 사업수행계획서
  2. `02_isp_wbs_schedule.xlsx`: ISP 5단계 WBS 및 일정표(Critical Path 및 EVM 수식 포함)
  3. `03_asis_interview_workshop_register.xlsx`: RFP 추출 이해관계자 인터뷰, 워크숍 및 자료수집 관리대장
  4. `04_ba_aa_da_ta_gap_analysis.{md,docx,hwpx}`: As-Is 및 To-Be 4대 아키텍처(BA, AA, DA, TA 및 보안) GAP 분석서
  5. `05_initiative_portfolio_priority_matrix.xlsx`: 이행과제 포트폴리오 및 우선순위 가중평가 매트릭스(가중점수 수식)
  6. `06_investment_tco_roi_next_rfp.{md,docx,hwpx}`: 투자소요예산(TCO, ROI, B-C, 미확정 단가 `[제안사 확인 필요]`) 및 차기 본사업 RFP 초안 구조
  7. `07_isp_weekly_monthly_report.{md,docx,hwpx}`: 주간 및 월간 보고서
  8. `08_isp_raid_qa_checklist.xlsx` 및 `08_isp_raid_qa_checklist.{md,docx,hwpx}`: RAID 및 품질검수표 (`[PENDING_AUDIT]`)
  9. `09_sw_fp_cost_estimation_framework.xlsx`: SW사업 기능점수(FP) 산정 및 5개년 TCO/ROI/B-C 수식 모델
  10. `pm_report_deck.pptx` 및 `pm_dashboard.html`

### 2.3 `MAINTENANCE_ITO` (유지보수 및 운영사업)
- 생애주기: 인수(Transition-In), 상시운영, 예방점검, 장애/요청/변경, SLA 평가, 인계(Transition-Out)
- 주요 산출물:
  1. `01_ito_operations_plan.{md,docx,hwpx}`: 통합유지관리 사업수행계획서
  2. `02_sla_definition_monthly_eval.xlsx` 및 `.{md,docx,hwpx}`: RFP 추출 SLA 정의서 및 월간 SLA 평가표(실측 대기 시 `BASELINE_ONLY [월간 실측 입력 필요]`)
  3. `03_itsm_operations_register.xlsx`: ITSM 운영 관리대장(SR, 장애 Incident+RCA, 문제 Problem, 변경 Change+CAB, 자산 CMDB)
  4. `04_preventive_maintenance_checklist.{md,docx,hwpx}`: 일, 주, 월, 분기 정기 예방점검 체크리스트
  5. `05_incident_escalation_drill_report.{md,docx,hwpx}`: 장애대응, 에스컬레이션 및 모의훈련 결과서
  6. `06_periodic_operations_report.{md,docx,hwpx}`: 월간, 분기 및 연간 운영실적 보고서
  7. `07_security_backup_checklist.{md,docx,hwpx}`: 보안 및 백업 점검표
  8. `08_transition_handover_certificate.{md,docx,hwpx}`: 인수인계 계획서 및 완료확인서
  9. `09_ito_raid_wbs_schedule.xlsx`: 운영사업 WBS 및 RAID 관리대장
  10. `10_eosl_license_capacity_register.xlsx`: EOSL, 라이선스 만료 D-Day(`=IF`) 경보 및 자원 용량 추이 관리대장
  11. `11_monthly_mtbf_mttr_trend.xlsx`: 월간 장애 MTBF 및 MTTR 자동 산출 수식 모델
  12. `pm_report_deck.pptx` 및 `pm_dashboard.html`

---

## 3. 다중 패턴 PPTX, D3 v7.9.2 HTML 및 Live Office 확장
- **편집형 PPTX (`pm_report_deck.pptx`)**: `apex86.compose_diverse_deck_pptx`를 통해 `cover_executive`, `wbs_gantt_timeline`, `evm_sla_scorecard`, `raid_matrix_2x2`, `evidence_guard_split` 아키타입을 자동 페이지네이션(`>8` 작업, `>6` RAID 항목 잘림 0건)으로 렌더링하며 `--template` 기업 템플릿 잠금과 `apex83` Visual DNA 및 WCAG 안전 대비를 적용한다.
- **오프라인 HTML (`pm_dashboard.html`)**: `apex86.build_v7_interactive_html(..., mode='pm')`로 내장 D3 v7.9.2, 엄격한 CSP(`connect-src 'none'`), 외부 URL 0건 대시보드를 생성한다.
- **선택적 검증 및 Live Office 옵션**:
  - `--excel-recalc`: Windows Excel COM(`win32com`) 가용 시 수식 강제 재계산 및 오류 셀 점검 (미설치 시 `EXCEL_COM_UNAVAILABLE` 정직 보고)
  - `--render-qa`: LibreOffice PDF 렌더링 + Visual QA + Playwright 3-뷰포트 검증 (미실행 시 `STATIC_ONLY_UNVERIFIED`)
  - `--interactive-office`: `apex87.build_interactive_xlsx` + `render_whatif_goalseek_widget`으로 매크로 없는(`vbaProject.bin` 0건) 인터랙티브 동반 `.xlsx` 생성

---

## 4. Fail-Closed 품질 게이트 (`PM1` ~ `PM8`)
`evaluate_pm_deliverables_gate`는 미확인 항목을 절대 `PASS`로 처리하지 않으며, 다음 8개 게이트를 검증한다.
- **PM1**: 사업유형 및 단계별 필수 산출물(`.md`, `.docx`, `.hwpx`, `.xlsx`, `.pptx`, `.html`) 완결성
- **PM2**: WBS 의존성 DAG 비순환(Cycle 0건), 주공정 산출 및 `PLAN_BASELINE_ONLY` 모드에서 허위 진척/성과 수치 0건 검증
- **PM3**: 엑셀 워크북(`.xlsx`) 실수식 존재, 에러 값(`#DIV/0!`, `#REF!` 등) 0건 및 선택적 `--excel-recalc` 검증
- **PM4**: RAID 위험과 완화조치 및 검증수단 연결, 변경요청(CR/CCB/CAB) 추적
- **PM5**: RFP 요구사항 및 SLA 지표에서 산출물, RTM, 평가표까지의 추적성
- **PM6**: Zero-Fabrication 준수 (`[제안사 확인 필요]` 태깅) 및 미수행 감리 체크리스트의 `- [PASS]` 하드코딩 차단(`[PENDING_AUDIT]` 필수)
- **PM7**: 신규 한국어 텍스트(`.md`, `.docx`, `.hwpx`, `.xlsx`, `.pptx`, `.html`) 가운뎃점 0건 및 UTF-8 무BOM, LF 개행 준수
- **PM8**: `pm_report_deck.pptx`, D3 v7.9.2 `pm_dashboard.html`(외부 URL 0건), 모든 `.docx`/`.hwpx` 라운드트립 및 정직한 `--render-qa` 검증

---

## 5. CLI 사용법
```bash
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py catalog
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py run --type SI_BUILD --mode PLAN_BASELINE_ONLY --phase ALL --out ./out_si --rfp sample_rfp.md
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py run --type MAINTENANCE_ITO --mode EXECUTION_TRACKING --actuals actuals.json --out ./out_ito --template corp.pptx --render-qa --excel-recalc --interactive-office
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py validate ./out_si --type SI_BUILD
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py wbs --type ISP_ISMP --mode PLAN_BASELINE_ONLY
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py sla --mode PLAN_BASELINE_ONLY
```

---

## 6. APEX V7.1.0 NIA 공공 프로세스 및 방법론 하위 트랙 연계
기존 3대 사업 유형(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`) 및 `PM1`~`PM8` 계약을 그대로 유지하면서, 대한민국 공공 정보화사업(NIA/행안부 기준)일 경우에만 다음 전문 스킬 및 엔진을 조건부로 연계한다(사기업 및 해외 프로젝트에는 불필요한 NIA 규칙을 자동 강제하지 않는다).
- **ISP 및 ISMP 방법론 트랙**: `public-isp-methodology`, `public-ismp-methodology`, `isp-final-review-auditor` (`apex97_isp_ismp_methodology.py`, `apex_cli.py public-plan`)
- **공공 36개 생애주기 및 변경영향 트랙**: `public-project-lifecycle`, `contract-change-impact-engine`, `deliverable-orchestrator` (`apex98_public_lifecycle.py`, `PM.A01`~`PM.F03` 네임스페이스, `apex_cli.py public-lifecycle`)
- **공식 서식 및 오프라인 검사증적 트랙**: `official-form-registry`, `inspection-evidence-engine` (`apex99_official_form_engine.py`, `apex100_inspection_evidence.py`, `apex_cli.py public-form`, `apex_cli.py public-audit`)
- **공공 비용/감리대가 및 규정/운영안정성 트랙**: `government-cost-estimator`, `regulatory-compliance-engine` (`apex96`, `apex101`, `apex102`, `apex_cli.py standards`, `public-cost`, `public-ops`, `public-gate`)
