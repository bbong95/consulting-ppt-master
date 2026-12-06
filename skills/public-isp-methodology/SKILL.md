---
name: public-isp-methodology
description: "NIA ISP 수립 공통가이드(제9판, 2025.12 일부개정) 기반 ISP-01..ISP-17 4단계 17개 활동 그래프, 15개 산출물 군 매핑, 클라우드 우선 적용 검토 및 20억원 미만 소규모 사업 자동 면제 차단 엔진(apex97_isp_ismp_methodology.py)."
---

# 공공 ISP 수립 방법론 (`public-isp-methodology`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex97_isp_ismp_methodology.py`
- 카탈로그: `../consulting-ppt-master/references/nia-methodology-catalog.json`
- CLI:
  - `python apex_cli.py public-plan classify --project project.json`
  - `python apex_cli.py public-plan isp --project project.json`

## 2. 공개 API 및 워크플로
1. `classify_methodology(project_profile)`: 사업 규모, 신규구축/대규모 개선/다부처 연계/재해복구/국가중요시스템 여부를 판별해 ISP/ISMP 적합성을 분류한다. 20억원 미만 사업이라는 사실만으로 ISP 면제를 자동 판정하지 않고 `CONDITIONAL_REVIEW_REQUIRED`를 반환한다.
2. `build_activity_graph("ISP", include_cloud_first=True)`: `ISP-01` 경영환경 분석부터 `ISP-17` 효과분석까지 4단계 17개 활동 의존성 DAG를 생성한다.
3. `derive_isp_deliverables(project_profile, selected_activities=None)`: 계약 산출물 매핑, 국고 구축비와 운영유지관리비 분리, TTA 용량 산정 근거 및 원문 `source_span` 추적을 구성한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI12`, `NI14`, `NI16` 게이트: `ISP-01`..`ISP-17` 중 누락 활동 또는 `source_span` 미연결 항목이 있으면 차단한다.
- 소규모 사업 자동 면제(`NIA-F05`/`NI14`), 작성사례(p82) 강제 모범화, 국고 구축비와 운영비/TCO 혼합(`NIA-F08`)을 거부한다.
- 제도상 사전검토 신청과 계약상 검사, 법정 감리는 별도 승인 주체와 독립 검토 기록으로 분리한다.
