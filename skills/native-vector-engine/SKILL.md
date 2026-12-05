---
name: native-vector-engine
description: "PowerPoint 편집형 벡터 도형, 정밀 도식, 재사용 가능한 네이티브 컴포넌트를 제작할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# native-vector-engine
`../consulting-ppt-master/references/elite-policy.md` 및 해당 작업에 필요한 기존 마스터 규칙을 읽는다. 아래 파일명은 공통 스킬 `../consulting-ppt-master/` 하위 references, templates, scripts, assets 경로를 뜻한다.

도형 텍스트 직접 입력, 정수 pt, 테마/글꼴 우선, 동일 위계, 연결점 유지. `assets/elite-pattern-gallery.pptx`의 편집형 예제를 복제하거나 실제 프로젝트용 `render_plan.py` 신규 생성기 사용. 복잡한 기술 장표는 개별 도형/연결선/표/차트 사용. 비핵심 사진·SVG 이미지는 예외로 구분하고 핵심 관계를 이미지로 굳히지 않는다. XML 정적 검사와 실제 이동·편집 테스트는 별개. 지원하지 않는 형태를 지원한다고 주장 금지.

`assets/elite-signature-demo.pptx`와 `templates/demo-render-plan.json`은 6장 가상 시연 예제다. 생성기 사용법·제약은 루트 README 및 `references/release-validation.md`를 확인한다.
