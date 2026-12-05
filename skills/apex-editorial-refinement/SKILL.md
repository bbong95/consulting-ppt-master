---
name: apex-editorial-refinement
description: "원문 인용·파일 해시 검증, 의미 관계 기반 인포그래픽 구도, 실제 후보 렌더 비교, 편집형 PPTX와 독립 HTML 품질 개선에 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# APEX V5.2 Editorial Refinement
`../consulting-ppt-master/references/apex-5.2-editorial-contract.md`를 먼저 읽고 이전 G1~G10 전체와 연결. 원문 파싱→실제 인용/해시→독자 판단→주장·근거·검증→관계→시각 요소·앵커→최소 3종 실제 후보→구도 선택→PPTX/HTML→실제 렌더→수정→전수 재렌더. `evidence_v52.py`, `editorial_scene_v52.py`, `universal_render_v52.py`, `candidate_gate_v52.py` 실제 적용. 원본 마스터 보호가 필수이면 새 제작기가 아니라 잠금 작업 경로. 디자인 과밀·글자 잘림·라벨 의미 불일치·근거 오류를 보이면 다시 설계. 직접 인용 검사나 후보 해시 통과를 사실 해석, 미학, 전체 원문 커버리지, 실제 운영환경 검증 완료로 해석하지 않는다. 생성 이미지 모델 검증 및 기존 배포 게이트 미충족 시 DRAFT.
