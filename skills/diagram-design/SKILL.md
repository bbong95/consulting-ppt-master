---
name: diagram-design
description: "컨설팅 장표의 12대 관계, 21종 도식, 17종 도형 규칙에 따라 시각 구조를 설계하거나 기존 본문 도식, 목표 이미지, 참고 PPT를 재구성할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# 논리 기반 도식 설계
`../consulting-ppt-master/references/master-v1.0-clean.md` PART 2~10, 14 및 `../consulting-ppt-master/references/layout-library.md`, `../consulting-ppt-master/references/design-tokens.json`, `../consulting-ppt-master/references/implementation-policy.md`를 읽는다.

1. 핵심 관계를 12대 관계 중 선택한다. 실제 시간 순서와 단순 독서 순서를 구분한다. 병렬은 화살표 없이, 실제 흐름은 방향선, 대응은 정렬/매핑선, 계층은 포함/트리, 분기는 조건·결과 라벨로 표현한다. 미확정 관계에 선을 그려 확정하지 않는다.
2. 21종 중 주 구조 하나, 필요시 보조 구조 하나 선택. 선택 이유와 대안 배제 이유를 기록한다. 구조 필수 슬롯은 근거 있는 항목만 채운다. 보조 구조가 별도 판단이면 분리한다.
3. 도형/연결선은 PART 3/4의 역할별 규칙 준수. 실제 DB·문서·승인·자동화·우열·순서를 근거 없이 그리지 않는다. 선의 의미는 필요한 경우 범례로 명시한다. 실제 커넥터의 시작/끝 위치 및 방향을 확인한다.
4. 기존 덱은 마스터·레이아웃·로고·페이지·비대상 객체를 조사하고 유지한다. 제목/거버닝/설명/근거 공간과 본문 그리드를 구분한다. 동일 위계의 도형 크기, 간격, 색, 정렬, 여백 통일. 현재 마스터와 사용자 값이 우선한다.
5. 도형 안 텍스트는 직접 입력, 제목/거버닝/출처/관계 라벨 등 독립 텍스트만 별도 상자. 작은 글꼴로 문제를 숨기지 않는다. 모든 지정 글자 크기는 정수 pt. 한글 줄바꿈과 글꼴 가용성을 확인한다.
6. 레퍼런스는 실제 객체 속성과 시각적 해석을 분리하고, 슬라이드 수/객체 수/명시적 run 글꼴은 PART 1의 집계 정의에 따르며 고객사 정보·수치·기능을 전용하지 않는다.

산출: 각 슬라이드의 선택 구조와 이유, 영역별 정확한 문구, 도형 유형·역할·연결, 유지/삭제/보완, 근거 ID, 미확정 사항. 필요 시 `../consulting-ppt-master/templates/slide-plan.schema.json`에 맞는 설계 JSON을 작성한다. 기존 도식만 수정 시 제목/거버닝/우측 설명 등 보호 영역을 명시한다. 스키마는 데이터 계약이며 제작 엔진이 아니다.

## V2.0.0 연계
ELITE 모드에서는 `../visual-pattern-engine/SKILL.md`, `../creative-director/SKILL.md` 적용 후 같은 논리 구조에 여러 표현 후보를 비교한다.
