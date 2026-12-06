---
name: public-ismp-methodology
description: "NIA ISMP 수립 공통가이드(제9판, 2025.12 일부개정) 기반 ISMP-01..ISMP-20 4단계 20개 활동, 다대다 요구사항 연관표(ISMP-13), 분리발주 가능성 평가(ISMP-17) 및 RFP/평가기준(ISMP-19/20) 양방향 추적 엔진(apex97_isp_ismp_methodology.py)."
---

# 공공 ISMP 수립 방법론 (`public-ismp-methodology`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex97_isp_ismp_methodology.py`
- 카탈로그: `../consulting-ppt-master/references/nia-methodology-catalog.json`
- 연계 모듈: `apex80_rfp_proposal_intel.py`
- CLI:
  - `python apex_cli.py public-plan ismp --project project.json --rfp-analysis rfp.json`

## 2. 공개 API 및 워크플로
1. `build_activity_graph("ISMP", include_cloud_first=True)`: `ISMP-01` 경영진 지원 조직 형성부터 `ISMP-20` 구축업체 선정/평가 지원까지 4단계 20개 활동 그래프를 구성한다.
2. `derive_ismp_requirements(project_profile, rfp_analysis=None)`: `ISMP-04`(산출물 미표기 항목 추적 유지), `ISMP-05`(선택 항목 수행/미수행 사유 기록), `ISMP-13` 다대다 요구사항 연관표, `ISMP-17` 분리발주 평가, `ISMP-19`/`ISMP-20` RFP 및 평가기준 양방향 추적을 생성한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI13` 게이트: `ISMP-01`..`ISMP-20` 원문 `source_span` 누락, 선택 항목 무근거 생략, 다대다 요구사항 링크 단절 시 차단한다.
- 20억원 미만 자동 면제 금지(`classify_methodology` 연동), 미승인 이해관계자 검토(`ISMP-07`/`ISMP-15`)의 확정 상태 위조를 금지한다.
- 최종 RFP(`ISMP-19`)와 평가기준(`ISMP-20`)은 발주기관 담당자의 별도 검토 승인을 필수로 표기한다.
