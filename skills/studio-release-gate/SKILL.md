---
name: studio-release-gate
description: "최종 PPTX의 시각 품질, 차트 정합성, 실제 편집형 객체, 오프라인 모션 및 제작 증적을 검사할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# studio-release-gate
`../consulting-ppt-master/references/studio-policy.md`, `chart-craft.md`, 기존 QA 읽기. `studio_qa.py`는 포함된 지원 장면의 정적/브라우저 검사. `audit_pptx.py`는 일반 PPTX 정적 검사. 실제 전수 렌더 후 개별 이미지와 contact sheet 확인, 수치 및 원문 추적, 값 레이블, 제목·출처 겹침, 한글 및 그림자, 일관된 시각 언어를 검수. 결함 수정 후 다시 렌더. PowerPoint 직접 조작 미실행은 확인 불가. 원문 누락/잘림/이미지화 등 치명 오류는 미적 점수와 무관하게 차단. 실행 기록과 가정/한계를 최종 공개.
