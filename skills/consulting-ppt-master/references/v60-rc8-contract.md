# APEX V6.0.0 RC8 - Semantic Data Fidelity

RC8은 정식 V6.0.0 수락이 아니다. RC7 및 이전의 원문, 실제 이미지, 전문 한국어 윤문, 보호 템플릿, 프리미엄 및 G1~G10, 안전 렌더 계약을 유지한다. 기존 RC7 계약의 실제 제작/재생성 경로를 사용한다.

## 참조 시각화 입력 계약 추가
- P45/P46/P48: bounds=[xmin,xmax,ymin,ymax], x_label, y_label, points(1~12) 각 항목 label/x/y/source_ids 필수. 값이 동일하거나 화면상 근접하면 번호를 공유하지만 실제 좌표와 원본 목록은 그대로 남긴다. regions가 필요한 경우 thresholds=[x,y] 및 4개 전체 영역을 명시. 각 영역 quadrant(upper_left,upper_right,lower_left,lower_right), label, tone(neutral,positive,caution,critical), source_ids. 임계값과 분류 규칙은 입력 자료에서 입증되어야 한다. 미제공시 중립적인 좌표 구분만 수행한다. 등급과 우선순위는 추론하지 않는다. 12개 이하라도 실제 텍스트가 넘치거나 안전한 배치가 불가능하면 재설계 또는 분할.
- P47: 숫자 모드는 score_scale=[min,max], score_unit, scores(1~6) 각각 id,label,value,target(선택),source_ids. 범주형 headers/rows와 동시 입력 금지. 수치 막대와 목표선은 실제 값에 비례한다. 기존 범주형 P47 계약은 그대로 유지.
- 그래프와 그룹 연결의 선택적 label은 화면 하단의 출처 결속 관계 목록으로 보존한다. 6개 초과 명시 연결 조건은 분할/상세장표 필요. 무방향 관계는 단순 연결로 표현한다. 연결 방향/수치/원문을 임의 수정하지 않는다.
- 참조 엔진은 여전히 REVIEW_ONLY이며 프리미엄 및 잠금 템플릿 우회 금지.

## 전체 시험 및 수락 등록부
`python scripts/apex60_selftest.py --out new-regression` (23개 모듈 필수). `--reference-only` 60종 실제 재렌더. 실제 정적 Pretendard 및 `APEX_PRETENDARD_DIR` 필요. `python scripts/apex64_acceptance.py references/v60-acceptance-checklist.json --out register-audit.json`은 현재 v4/RC8 버전을 검증한다. 과거 검수 기록은 `--historical`으로만 구조 검사. 168개 행 전부 필수. 실제 모델/독립 검토/실환경이 없는 상태는 수락 금지.
