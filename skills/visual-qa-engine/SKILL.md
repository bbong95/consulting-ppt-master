---
name: visual-qa-engine
description: "실제 렌더링으로 디자인 완성도, 시각적 위계, 정보밀도, 반복 및 가독성을 독립 검수할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# visual-qa-engine
`../consulting-ppt-master/references/elite-policy.md` 및 해당 작업에 필요한 기존 마스터 규칙을 읽는다. 아래 파일명은 공통 스킬 `../consulting-ppt-master/` 하위 references, templates, scripts, assets 경로를 뜻한다.

기존 24개 내용/논리/객체 Gate와 별개로 `visual-qa-rubric.md` 적용. 전체 페이지 원본 크기 렌더, 축소 콘택트시트, 핵심 장표 확대 확인. 한글/잘림/겹침/대비/여백/정렬/시선/도식/반복/브랜드/발표 흐름 확인. 실제 렌더 증거와 수정 이력을 기록. 정적 검사 및 `check_design_plan.py`는 후보 경고이며 시각 합격 대체 불가. 100점은 근거가 있는 내부 평가에 한하며 미확인 영역이 있으면 점수 미확정. 치명 결함은 점수와 무관 부적합. 확인 결함 수정 후 재렌더, 최종 잔여/미검증 공개.

이 릴리스 예제의 시험 범위는 `references/release-validation.md`에 기록되어 있다. 이 결과를 실제 사용자 프로젝트의 품질검수 결과로 재사용하지 않는다.
