---
name: project-management-deliverables
description: "SI 구축(SI_BUILD), ISP/ISMP 컨설팅(ISP_ISMP), 유지보수 및 운영(MAINTENANCE_ITO) 전 생애주기 PM 산출물, 실수식 엑셀(WBS, EVM, RTM, RAID, SLA, ITSM), 편집형 PPTX, 오프라인 HTML 대시보드 및 PM1~PM8 품질 게이트 통합 엔진."
---

# 사업관리(PM) 산출물 통합 엔진 (`project-management-deliverables`)

## 1. 개요 및 적용 표준
`apex84_pm_deliverables.py`는 공공 및 엔터프라이즈 IT 사업의 3대 유형(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)에 대해 전 생애주기 PM 산출물 패키지를 오프라인에서 결정론적으로 생성하고 Fail-Closed 품질 게이트(`PM1`~`PM8`)로 검증한다.
- 준수 표준: 전자정부 정보시스템 구축 및 운영 지침, 정보시스템 감리 기준, 전자정부 PMO 운영 지침, ITSM 및 ISO 20000, PMBOK
- 핵심 자산:
  - 엔진 모듈: `../consulting-ppt-master/scripts/apex84_pm_deliverables.py`
  - 테스트 스위트: `../consulting-ppt-master/scripts/test_apex84.py`
  - 산출물 카탈로그: `../consulting-ppt-master/templates/pm-deliverables-catalog.json`
  - 마스터 프롬프트: `../consulting-ppt-master/templates/pm-deliverables-master-prompt-v61.md`

---

## 2. 지원 사업유형 및 핵심 산출물

### 2.1 `SI_BUILD` (구축사업: 시스템 구축, 고도화, 차세대, DR 구축)
- 생애주기: 착수, 분석, 설계, 구현, 시험, 전개, 완료
- 주요 산출물:
  1. `01_project_management_plan.md`: 사업수행계획서(PMP)
  2. `02_wbs_master_schedule.xlsx`: WBS, 선후행 의존성, 주공정(Critical Path), EVM(`PV`, `EV`, `AC`, `SPI`, `CPI`, `EAC`) 실수식
  3. `03_requirements_traceability_matrix.xlsx`: 요구사항 추적 매트릭스(RTM) 및 준수율 수식
  4. `04_weekly_monthly_progress_report.md`: 주간 및 월간 공정 보고서
  5. `05_raid_risk_issue_register.xlsx`: RAID 위험/이슈/가정/의존성 대장(점수 및 등급 수식)
  6. `06_change_configuration_register.md`: 변경(CR/CCB) 및 형상(CI) 관리대장
  7. `07_qa_audit_checklist.md`: 품질보증 및 감리 점검표
  8. `08_test_plan_results_defects.md`: 통합 및 인수시험 계획, 결과서 및 결함대장
  9. `09_security_management_checklist.md`: 보안관리 계획 및 점검표
  10. `10_training_handover_warranty_plan.md`: 교육, 기술이전, 인수인계 및 하자보수 계획서
  11. `pm_report_deck.pptx` 및 `pm_dashboard.html`

### 2.2 `ISP_ISMP` (ISP/ISMP 컨설팅사업)
- 생애주기: 착수, 현황분석(As-Is), 목표모델(To-Be), 이행계획, 완료
- 주요 산출물:
  1. `01_isp_project_management_plan.md`: ISP 사업수행계획서
  2. `02_isp_wbs_schedule.xlsx`: ISP 5단계 WBS 및 일정표(Critical Path 및 EVM 수식 포함)
  3. `03_asis_interview_workshop_register.xlsx`: 현황조사 인터뷰, 워크숍 및 자료수집 관리대장
  4. `04_ba_aa_da_ta_gap_analysis.md`: As-Is 및 To-Be 4대 아키텍처(BA, AA, DA, TA 및 보안) GAP 분석서
  5. `05_initiative_portfolio_priority_matrix.xlsx`: 이행과제 포트폴리오 및 우선순위 가중평가 매트릭스(가중점수 수식)
  6. `06_investment_tco_roi_next_rfp.md`: 투자소요예산(TCO, ROI, B-C, 미확정 단가 `[제안사 확인 필요]`) 및 차기 본사업 RFP 초안 구조
  7. `07_isp_weekly_monthly_report.md`: 주간 및 월간 보고서
  8. `08_isp_raid_qa_checklist.xlsx` 및 `08_isp_raid_qa_checklist.md`: RAID 및 품질검수표
  9. `pm_report_deck.pptx` 및 `pm_dashboard.html`

### 2.3 `MAINTENANCE_ITO` (유지보수 및 운영사업)
- 생애주기: 인수(Transition-In), 상시운영, 예방점검, 장애/요청/변경, SLA 평가, 인계(Transition-Out)
- 주요 산출물:
  1. `01_ito_operations_plan.md`: 통합유지관리 사업수행계획서
  2. `02_sla_definition_monthly_eval.xlsx` 및 `.md`: SLA 정의서 및 월간 SLA 평가표(가동률, MTTA, MTTR, SR 적기처리율, 보안, 예방점검 가중 자동계산 수식)
  3. `03_itsm_operations_register.xlsx`: ITSM 운영 관리대장(SR, 장애 Incident+RCA, 문제 Problem, 변경 Change+CAB, 자산 CMDB)
  4. `04_preventive_maintenance_checklist.md`: 일, 주, 월, 분기 정기 예방점검 체크리스트
  5. `05_incident_escalation_drill_report.md`: 장애대응, 에스컬레이션 및 모의훈련 결과서
  6. `06_periodic_operations_report.md`: 월간, 분기 및 연간 운영실적 보고서
  7. `07_security_backup_checklist.md`: 보안 및 백업 점검표
  8. `08_transition_handover_certificate.md`: 인수인계 계획서 및 완료확인서
  9. `09_ito_raid_wbs_schedule.xlsx`: 운영사업 WBS 및 RAID 관리대장
  10. `pm_report_deck.pptx` 및 `pm_dashboard.html`

---

## 3. Fail-Closed 품질 게이트 (`PM1` ~ `PM8`)
`evaluate_pm_deliverables_gate`는 미확인 항목을 절대 `PASS`로 처리하지 않으며, 다음 8개 게이트를 검증한다.
- **PM1**: 사업유형 및 단계별 필수 산출물 파일 완결성
- **PM2**: WBS 의존성 DAG 비순환(Cycle 0건) 및 주공정(Critical Path) 산출
- **PM3**: 엑셀 워크북(`.xlsx`) 실수식 존재, 에러 값(`#DIV/0!`, `#REF!` 등) 0건 및 수치 무결성
- **PM4**: RAID 위험과 완화조치 및 검증수단 연결, 변경요청(CR/CCB/CAB) 추적
- **PM5**: RFP 요구사항 및 SLA 지표에서 산출물, RTM, 평가표까지의 추적성
- **PM6**: Zero-Fabrication 준수 (미확인 단가, 인력, 실적, 인증에 `[제안사 확인 필요]` 태깅)
- **PM7**: 신규 한국어 텍스트 가운뎃점 0건 및 UTF-8 무BOM, LF 개행 준수
- **PM8**: 편집형 `pm_report_deck.pptx`(Pretendard), `.xlsx`, 오프라인 `pm_dashboard.html`(외부 URL 0건) 구조 검증

---

## 4. CLI 사용법
```bash
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py catalog
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py run --type SI_BUILD --phase ALL --out ./out_si --rfp sample_rfp.md
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py validate ./out_si
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py wbs --type ISP_ISMP
python skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py sla
```
