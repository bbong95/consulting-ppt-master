---
name: source-storyboard
description: "원문·회의록·RFP·보고서·기존 PPT의 사실 분석, 추적성 매핑, 컨설팅 장표 스토리보드 및 거버닝 메시지 작성이 필요할 때 사용한다."
---

## V6.1.0 RFP 전수 분석 및 원자적 요구사항 분해 연계
입찰 제안용 RFP 작업 시 `../rfp-proposal-engine/SKILL.md` 및 `../consulting-ppt-master/scripts/apex80_rfp_proposal_intel.py`를 우선 적용한다. `analyze_rfp_full`로 본문, 표, 각주, 붙임/별첨에서 9개 도메인과 누락, 충돌, 모호성을 추출하고, `decompose_requirements_deep`으로 모든 요구사항을 `SUB-001` 이상 원자적 세부조건으로 분해하여 10항목 대응 청사진과 `06_requirement_traceability_matrix.csv` 및 `07_evaluation_mapping_table.csv`에 연결한다. 가짜 평가 배점 생성 및 동어반복(`detect_rfp_parrot`)을 차단하며 미확인 제안사 사실은 `[제안사 확인 필요]`로 분류한다.

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# 원문 분석 및 스토리보드
먼저 `../consulting-ppt-master/references/master-v1.0-clean.md` PART 0, 2, 6, 9, 11, 12, 14 및 `../consulting-ppt-master/references/implementation-policy.md`를 읽는다.

1. 첨부 자료를 전수 읽을 수 있는 실제 파일 도구로 접근한다. 표/차트/그림/부록이 중요하면 해당 페이지를 직접 확인한다. 접근 실패 및 미확인 범위를 표시한다. 원문 사실·표현 참고·사례를 구분한다.
2. 원문 단위마다 SRC-번호, 파일명, 실제 페이지/시트/셀/절, 원문 내용, 유지 여부, 사실/제안/예시/확인 필요 상태를 기록한다. 수치·단위·분모·기간·ID·명칭·예외·조건·범위를 보존한다.
3. 내용에서 대상·문제·기준·주체·활동·단계·결과·공통 기반을 구분한다. 미확정 관계/자료 충돌을 독립 기록한다. 미매핑 현황 이슈는 별도 후속 검토로 유지하고 제외 범위를 현재 과제에 재삽입하지 않는다.
4. 독자·목적·프로젝트 수준에 맞게 스토리라인을 만든다. 장표별 결론 하나, 제목(대상명)과 거버닝(핵심 판단)을 분리한다. 설명층으로 입증할 수 없는 판단 금지. 본문은 명사구 중심이되 거버닝을 기계적으로 명사형으로 바꾸지 않는다.
5. 각 슬라이드에 제목, 거버닝, 관계, 주/보조 구조 후보, 필수 항목, 예외, 근거 ID, 미확정 사항을 매핑한다. 장수 고정 시 먼저 정보 압축/관계 압축을 사용한다.
6. 추적성 표의 각 SRC는 직접 반영/부분 반영/공통 연계/미매핑/범위 제외/별도 부록 중 하나 이상으로 근거와 함께 기록한다. 부분 반영은 잔여 항목도 기록한다. 전체 누락 없음은 실제 원문 매핑 확인 후에만 선언한다.

산출: 원문 근거 목록, 스토리보드, 원문 매핑표, 검토 사항. 설계안만 요청된 경우 PPT 제작을 시작하지 않는다. 사용자가 전체 PPTX를 요청하면 다음 스킬로 진행한다.

## V2.0.0 연계
ELITE 발표는 `../presentation-narrative/SKILL.md` 추가 적용. 본문, 편집형 상세 부록, 원문 보존 부록을 별도 매핑하고 직접/부분/참조 상태를 혼용하지 않는다.
