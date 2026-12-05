---
name: design-diversity-engine
description: "레이아웃 반복 방지, 디자인 후보 경쟁과 전체 시각 리듬 검토에 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# design-diversity-engine
`../consulting-ppt-master/references/elite-policy.md` 및 해당 작업에 필요한 기존 마스터 규칙을 읽는다. 아래 파일명은 공통 스킬 `../consulting-ppt-master/` 하위 references, templates, scripts, assets 경로를 뜻한다.

12대 관계와 주 구조가 먼저다. 장표마다 후보 2개, 핵심 3~4개를 설계하고 가능하면 실제 렌더 비교. `candidate-review.csv`와 `visual-qa-rubric.md` 사용. 후보별 메시지 20/시각 20/논리 15/내용 15/차별성 10/가독성 10/편집 10의 근거와 상태를 기록. 치명 오류 후보는 탈락. 설계안 평가와 렌더 평가를 구분. `scripts/check_design_plan.py`로 3장 동일 패턴/구도 반복, 누락 후보, 근거 ID 및 패턴 ID를 검사하되 경고는 의도된 비교를 허용. 동일한 회색 카드의 반복을 피하고 장표마다 주 시각 요소, 정보밀도, 12열 구도를 기록. 개별 장표의 미학보다 덱 전체 흐름을 검토.
