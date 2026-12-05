---
name: motion-engine
description: "사용자가 애니메이션, 전환, 단계적 공개를 요청한 PPTX에서 선택적으로 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# motion-engine
`../consulting-ppt-master/references/elite-policy.md` 및 해당 작업에 필요한 기존 마스터 규칙을 읽는다. 아래 파일명은 공통 스킬 `../consulting-ppt-master/` 하위 references, templates, scripts, assets 경로를 뜻한다.

정적 가독성과 편집성이 먼저다. 실제 PowerPoint에서 지원되는 전환만 사용. `scripts/render_plan.py`의 선택적 fade 전환은 OOXML로 저장되나 PowerPoint 재생 확인이 필요하다. 자동 재생/과도한 이동/회전/장식 금지. 시간/클릭 공개는 실제 실행 순서에 맞춘다. Morph 및 개별 객체 타이밍은 호스트 지원 시에만 구현하며 미구현을 표시. 정적 PDF에서 모든 핵심 내용이 보여야 한다. 발표 장비에서 재생 검증 불가 시 확인 불가.
