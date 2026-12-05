# APEX V6.0.0 RC14 — Source Object Ledger & Chart Cache Binding

- RC13 이전 실행 및 전체 수락 계약 유지. 장표 고정 최대 수량 금지, 고객 원문 및 잠금 템플릿 보호, bounded ZIP/nested-package 사전 검사 유지.
- PDF/OOXML 공통 원문 인벤토리에 apex72_source_objects.py를 적용한다. 기존 문자 locator와 원문 SHA-256 보존. PDF 표 후보와 셀 좌표/문자, 이미지 occurrence 및 별도 resource stream hash, 주석/위젯/첨부 존재를 검토 대상으로 기록한다. 이미지 의미/표 조판/표 병합 해석 또는 시각적 인증으로 간주하지 않는다.
- OOXML 내장 객체와 관계, 중첩 workbook 명시 값/수식/cache를 읽기 전용으로 기록한다. 외부 참조를 호출하거나 프로그램, OLE, 수식, 매크로를 실행하지 않는다. 지원되는 명시 셀과 chart cache의 비교 결과는 일치/불일치/추가 검토로 구분한다. 불일치/미확정은 실제 리뷰 없이 승인하지 않는다.
- 모든 신규 객체 unit에 review_required를 부여한다. 기존 원문 trace는 새 inventory를 기준으로 다시 생성하고 명시적으로 disposition 및 review evidence를 확보한다. 원문/수치/대상 파일의 SHA-256 검증 유지.
- 28개 모듈 457개 실제 회귀시험 통과, 기존 182개 관리 ID 유지. 실제 독립 전문 검토, Office/한컴, 물리적 폐쇄망 및 외부 모델 실행 검증이 완료되지 않은 범위를 정식 승인하지 않는다.
