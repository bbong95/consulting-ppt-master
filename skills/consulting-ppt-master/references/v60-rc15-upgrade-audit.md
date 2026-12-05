# APEX V6.0.0 RC15 — Exact-Subset Formula Audit & Three-Way Chart Binding

## 실제 구현
- 루트 XLSX/XLSM 및 PPTX/DOCX 등의 ZIP 기반 내장 Workbook의 명시 수식과 숫자 셀을 읽기 전용으로 조사한다. 기존 원문 locator를 유지하고 수식 산술 검토 단위를 별도로 추가한다.
- `apex73_formula_audit.py`: A1/절대 참조/동일 Workbook 시트 간 참조, 사칙연산, 괄호, 단항 부호, SUM/AVERAGE/MIN/MAX/COUNT의 제한된 정확 산술을 Fraction으로 계산한다. 입력과 중간값 및 결과가 이진 표현 및 15자리 유효숫자 제약에서 정확한 경우만 검토값을 산출한다. 지원하지 않는 문법, 순환, 빈 셀, 비수치, 외부/이름 참조, 근사 소수, precision-as-displayed/반복 계산/비-A1 설정은 검토 대상으로 남긴다. 실행 가능한 Excel 수식/매크로/프로그램을 호출하지 않는다.
- 원본 Workbook 저장 캐시, 정확 산술 검토값, native chart cache의 세 방향 비교. 문자/숫자 명시 셀 비교 계약 유지. 수식이 관련된 일치는 `MATCH_EXACT_FORMULA_SUBSET_REVIEW`, 차이는 `FORMULA_DIFFERENCE_REVIEW`로 구분하고 자동 승인하지 않는다. XLSX 자체 native chart의 내부 Workbook 참조도 비교한다.
- 원문 해시, 기존 고객 잠금 템플릿, 사용자 지정 장표 수, 자원/ZIP 보안 한계, 이미지 모델 선택, G1~G10 및 독립 검수 계약 유지.

## 실제 시험
- 신규 17개 시험: 정확 계산, 의존성, 수식 캐시 변조/누락, 외부/미지원 참조, 순환, 분수/집계, 내장 Workbook, 원문 검토 단위, 수치 범위, native chart cache, 표시 정밀도 설정, 3방향 일치 및 양쪽 캐시 변조. 합성 XLSX/내장 ZIP 및 실제 native chart 구조를 사용했다.
- 최종 소스 29개 모듈, 474개 시험 실제 실행. 실패 0, skip 0. 이전 470개 시험 실행 후 4개 시험 추가 및 전체 재실행.
- 기존 번들 PPTX 4개 재검사. 원본 변경 0, 내장 Workbook 13개, 명시 셀 132개, 46개 chart cache 참조 모두 명시 셀 일치. 번들에는 수식 셀이 없으므로 실제 고객 문서 수식 검증으로 오인하지 않는다.

## 수락 현황 및 한계
- 기존 182개 ID 유지, 119개 미수락 관리 행 그대로 유지. 신규 증적은 E01/E08/UPG-009/UPG-011/UPG-054/UPG-055 등의 부분 구현 항목에 연결. 원래 전체 수락 조건은 변경하지 않는다.
- 전체 Excel 함수/정밀도/표시 형식/단위 변환/외부 Workbook 매핑/실제 Office 계산 및 화면 검증은 미완료. 수식/캐시 일치 자체는 Excel 완전 호환 또는 실무 승인 증적이 아니다.
- 실제 생성 모델과 독립 Vision, 최신 D3/Three.js, Windows Office, 한컴, 물리적 폐쇄망, 실무 G1~G10은 별도 검증이 필요하다. 이번 변경에서 전체 60/501장 렌더를 다시 수행하지 않았다. 정식 V6.0.0 수락 보류.
