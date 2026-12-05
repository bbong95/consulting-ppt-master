# V6.0.0 RC14 — Source Object Ledger & Chart Cache Binding

## 실제 변경
- apex72_source_objects.py: PDF 이미지 실제 표시 occurrence와 별도 리소스 xref/원시 스트림 SHA-256, 표 후보의 셀 문자와 좌표, 주석, 위젯, 첨부 존재를 읽기 전용으로 기록. 이미지 표시 위치와 리소스 연결을 증명하지 않으며, 표 검출은 의미 확정이 아니다.
- OOXML 관계를 ZIP 내부 경로에 한정해 해석하고 외부 관계를 호출하지 않음. 이미지, 차트, embedded package, drawing/diagram, pivot, active opaque 및 미해결 관계를 기록. 중첩 ZIP 제한, 중복 관계 및 경로 탈출 차단. 지원 내장 Workbook의 명시 셀, 공유 문자열, 수식 및 캐시를 분리하고 수식은 평가하지 않음.
- chart cache 참조와 명시 내장 Workbook 셀을 비교. 일치, 불일치, 추가 검토 상태를 구분. 지원하지 않는 참조/수식/구조는 자동 합격시키지 않는다. 실제 변조된 내장 Workbook 값에 대한 테스트 통과.
- apex56_integrity.py의 공통 inventory와 연결. 기존 source locator를 보존하면서 신규 객체는 review_required로 추적 대상에 추가. 원문 해시 전후 비교. 신규 객체가 포함된 문서는 기존 추적표를 다시 생성하고 검토해야 한다.

## 실행 증적
- 기존 440개 포함 28개 unittest 모듈 457개 재실행 통과, 신규 17개. 실패 및 skip 0. 전체 60/501장 신규 렌더링은 수행하지 않았다.
- 기존 번들 PPTX 실물 4개 읽기 전용 검사, 원본 해시 변화 없음, 파서 차단 0. 차트 13개, 내장 Workbook 13개, 셀 132개, 명시 셀과 chart cache 결속 46건 모두 일치. 이 수치는 해당 번들 자산과 지원 참조 구조에 한정한다.
- 182개 기존 관리 ID 유지, 신규 결과를 기존 행의 observed/evidence에 연결. PDF 이미지 의미 분석, 전체 Office 객체 해석, 복잡한 수식/원본 외부 Workbook 매핑, 실제 화면 및 독립 실무 검수는 아직 검증되지 않았으므로 기존 PARTIAL 상태를 임의 상향하지 않았다. 55 VERIFIED_SCOPE, 8 RESOLVED_SCREEN, 93 PARTIAL, 19 BLOCKED_EXTERNAL, 7 OPEN. 미수락 관리 행 119개는 상하위 중복 관리 항목을 포함한다.
- RC13 이전 제작/검수/수량/보안/모델 선택 계약은 유지한다. 실제 외부 환경과 독립 최종 수락을 대체하지 않으며 V6.0.0 정식판 수락은 보류.
