---
name: government-cost-estimator
description: "순수 decimal.Decimal 기반 공공 정보화 구축비(FP/MM/HW/SW), 운영비, TCO, 감리대가 산정 및 NIA 공식 XLSX 계산기 오라클(정상 20건 이상/경계 20건 이상) 정합성 검증 엔진(apex101_government_cost_engine.py)."
---

# 공공 비용 및 감리대가 산정 엔진 (`government-cost-estimator`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex101_government_cost_engine.py`
- 카탈로그: `../consulting-ppt-master/references/nia-ratebooks-catalog.json`
- 연계 모듈: `apex94_office_recalc.py`
- CLI:
  - `python apex_cli.py public-cost estimate --workload spec.json --ratebook 2026.1`
  - `python apex_cli.py public-cost audit-fee --project-cost 1500000000 --ratebook-version 2026.1`
  - `python apex_cli.py public-cost compare-xlsx --workbook official_audit.xlsx`
  - `python apex_cli.py public-cost reconcile --items items.json`

## 2. 공개 API 및 워크플로
1. `import_ratebook(version_or_path)`: `2024.5`(FP 단가 `553,114` -> `605,784`), `2025.1`(감리원 MD `485,624` -> `502,494`), `2026.1`(감리원 MD `502,494` -> `572,934`) 공식 단가표 버전과 출처를 로드한다.
2. `compute_fp_mm_hw(workload_spec, ratebook=None)` 및 `compute_audit_fee(project_cost_krw, audit_type="THREE_STAGE", ratebook_version="2026.1", adjustments=None)`: 부동소수점 오차 없는 순수 `Decimal` 연산과 원 단위 법정 반올림을 적용한다.
3. `reconcile_costs(cost_items, budget_cap=None)`: `build_cost`, `ops_cost`, `tco`, `audit_fee`, `proposal_price`, `contract_price` 버킷을 엄격히 분리하고 과제/연차/품목/시스템 피벗 합계와 FP/MM 중복을 검증한다.
4. `compare_audit_workbook(workbook_path, test_vectors=None, use_excel_com=False)`: `apex94` 정적 수식 AST 검사(`=1/(1-1)`, 순환 참조, 외부 링크, 오류 캐시 차단) 및 선택적 Excel COM `CalculateFullRebuild` 오라클 대조를 수행한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI33`~`NI37`, `NIA-F08`, `NIA-F10`, `NIA-F11` 게이트: 구버전 계산식과 신버전 단가 임의 결합, 비용 버킷 무명시 혼합, 총액 역산/정량 기대효과 창작을 차단한다.
- 미확보 공식 XLSX 기반 계산 결과를 공식 오라클 완료로 표기하지 않고 `UNVERIFIED_CALC` 또는 `OPEN`으로 정직 보고한다.
- 최종 사업비 및 감리대가는 담당자 재검토와 별도 승인 기록 후에만 확정한다.
