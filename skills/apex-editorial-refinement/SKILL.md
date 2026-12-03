---
name: apex-editorial-refinement
description: "원문 인용·파일 해시 검증, 의미 관계 기반 인포그래픽 구도, 실제 후보 렌더 비교, 편집형 PPTX와 독립 HTML 품질 개선에 사용한다."
---
# APEX V5.2 Editorial Refinement
`../consulting-ppt-master/references/apex-5.2-editorial-contract.md`를 먼저 읽고 이전 G1~G10 전체와 연결. 원문 파싱→실제 인용/해시→독자 판단→주장·근거·검증→관계→시각 요소·앵커→최소 3종 실제 후보→구도 선택→PPTX/HTML→실제 렌더→수정→전수 재렌더. `evidence_v52.py`, `editorial_scene_v52.py`, `universal_render_v52.py`, `candidate_gate_v52.py` 실제 적용. 원본 마스터 보호가 필수이면 새 제작기가 아니라 잠금 작업 경로. 디자인 과밀·글자 잘림·라벨 의미 불일치·근거 오류를 보이면 다시 설계. 직접 인용 검사나 후보 해시 통과를 사실 해석, 미학, 전체 원문 커버리지, 실제 운영환경 검증 완료로 해석하지 않는다. 생성 이미지 모델 검증 및 기존 배포 게이트 미충족 시 DRAFT.
