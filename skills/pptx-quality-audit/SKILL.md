---
name: pptx-quality-audit
description: "PowerPoint와 원본 자료의 내용·논리·시각·편집 가능성 검수, 한글 및 겹침 검사, 원본 대비 변경 통제, PPTX XML 속성 점검이 필요할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# 독립 품질 검수
`../consulting-ppt-master/references/master-v1.0-clean.md` PART 15 전체 및 PART 0/1/4/10, `../consulting-ppt-master/references/implementation-policy.md`, `../consulting-ppt-master/templates/qa-report.md`를 읽는다.

1. 실제 원문과 최종 파일을 확보하고 추적성 표와 대조. 필수 조건, 수치, 날짜, 명칭, ID, 범위, 사실/제안 구분, 미매핑 이슈 확인. 제목·거버닝·본문·결론의 일치, 모든 7개 내용 및 7개 논리 항목을 검토한다.
2. 정적 구조 검사: 실행 가능한 환경에서 `python ../consulting-ppt-master/scripts/audit_pptx.py <deck.pptx> --output <qa.json>`(스킬 폴더를 기준으로 한 예시, 실제 경로로 해석)을 사용하거나 동등한 검사를 수행한다. 스크립트는 ZIP/XML 구조, 슬라이드 수, 명시 글꼴 크기, 개별 객체 유형, 일부 연결점, 최상위 객체 경계 후보를 확인한다. 결과는 후보 및 관찰값이며 의미 검수나 렌더 검증의 대체가 아니다.
3. 전 페이지 렌더링 후 실제 이미지에서 텍스트 잘림, 넘침, 겹침, 한글 깨짐, 정렬, 간격, 선 교차, 제목/바닥글을 검토한다. 단순 좌표 중첩은 의도된 배경/그룹일 수 있어 자동 불합격 금지. 렌더 불가 시 확인 불가.
4. 실제 PowerPoint 편집 테스트 또는 객체/XML 근거로 도형 텍스트 직접 입력, 연결점 부착, 편집형 표와 차트, 정수 pt, 마스터 일관성을 확인한다. 상속 글꼴과 화면 실제 글꼴을 단정하지 않는다. 직접 이동 테스트가 불가하면 그 항목을 구분한다.
5. 수정 작업은 원본/최종 보호 대상의 텍스트, 좌표, 마스터, 로고, 순서 등 비교. 허용 변경 외 차이를 확인하고 원본 유지 여부를 기록한다.
6. 각 항목을 적합/부적합/확인 불가/해당 없음으로 판정하고 검증 근거(페이지, 객체 ID, 원문 위치)를 제공한다. 검수만 요청 시 수정하지 않는다. 제작 또는 수정 요청이면 오류 수정 후 재검수하며 잔여 오류를 공개한다.

산출: 장표별 검수 결과, 원문 추적성 상태, 미확인 범위, 수정/재검수 기록, 실제 파일 제공 여부. 확인되지 않은 검사 수치와 합격률을 추정하지 않는다.

## V2.0.0 연계
ELITE 제작은 `../visual-qa-engine/SKILL.md`와 `../consulting-ppt-master/templates/visual-qa-rubric.md` 추가 적용. 정적 검사 PASS와 디자인 점수는 별개.
