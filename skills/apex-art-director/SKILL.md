---
name: apex-art-director
description: "APEX 제안 발표 및 시각적 전면 개편에서 디자인 품질과 실제 후보 렌더 비교를 통제한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# APEX V4.1 Art Direction
1. `../consulting-ppt-master/references/apex-4.1-contract.md`, `apex-policy.md`, `visual-patterns.json`을 읽는다. 원문 근거, 평가 항목, 청중, 발표 시간, 고객 템플릿/CI 보호 범위 고정. 레퍼런스와 콘텐츠 근거 분리.
2. 각 장표의 판단 메시지, 실제 12대 관계, 21종 논리 구조와 60종 표현 패턴, 지배적 시각 요소, 12열 그리드, 정보밀도 및 시선 흐름을 결정. 예제 색·문구·도형 기계 복제 금지.
3. 핵심 장표 최소 3개 서로 다른 구도 후보를 실제 렌더하고 후보 이미지 해시, layout signature, 메시지/논리/시각/가독성/편집성/차별성 평가 및 선택 이유 기록. 단순 색 변경은 후보 아님. 미렌더/부족 시 RELEASE BLOCKED.
4. 전체 리듬, 동일 레이아웃 반복, 큰 타이포, 여백, 대비, 템플릿 보호, 한글 및 데이터 라벨 점검. 실제 결과를 보고 크리틱, 수정, 전수 재렌더. 미학 점수 꾸며내기 금지.
5. 원문·수치·편집성·범위가 미관보다 우선. 최종 렌더의 증적을 release gate에 연결.

## V4.2 필수 연계
`../consulting-ppt-master/references/apex-4.2-image-contract.md` 및 `apex-image-art-director` 적용. 생성 hero asset 실제 사용, 개별 이미지/편집형 정보 분리, 모델·출처·해시 및 시각 검수. G7과 기존 V4.1 검사 둘 다 실제 실행.

## V4.3 연계
`../consulting-ppt-master/references/apex-4.3-layer-contract.md` 및 `apex-layered-infographic` 적용. L1/L2/L3 분리와 실제 G8 구조 검사 추가. 기존 G1~G7 검증은 유지.


## V5.0 구성 우선 연계
`../consulting-ppt-master/references/apex-5.0-composition-contract.md` 및 `apex-composition-director` 적용. 이미지와 텍스트의 시각적 결합을 실제 렌더에서 검토하고, G9를 G1~G8과 함께 실행한다. 미검증은 DRAFT.
