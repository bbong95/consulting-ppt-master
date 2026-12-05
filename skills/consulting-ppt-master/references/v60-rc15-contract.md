# APEX V6.0.0 RC15 최우선 수치 검수 계약

- RC14 이전의 원문 보호, 전체 장표 수 고정 상한 금지, 고객 템플릿, 보안, 모델 및 G1~G10 수락 기준 유지.
- `apex72_source_objects.py` 및 `apex73_formula_audit.py`를 원문 인벤토리로 실행. 원본 수식과 저장 캐시를 보존한다. 정확 산술 범위 내 별도 검토값과 transitive dependency를 기록한다. 실행 가능한 외부 수식/매크로/API는 실행하지 않는다.
- formula audit status의 MATCH_EXACT_SUBSET 및 chart MATCH_EXACT_FORMULA_SUBSET_REVIEW를 최종 수락으로 해석하지 않는다. DIFFERENCE_REVIEW, FORMULA_DIFFERENCE_REVIEW, NO_STORED_CACHE_REVIEW, REVIEW_REQUIRED 및 MISMATCH는 원본 근거를 검토한다. 근거 없이 수치를 수정하거나 최신값으로 단정하지 않는다.
- 신규 원문 review unit을 trace에 포함한다. 미지원 함수, 근사 계산, 외부 Workbook, 표시 정밀도 및 전체 단위 변환은 검토 대상으로 유지한다. 실제 Office 계산 결과를 대체하지 않는다.
- 29개 모듈 474개 실제 회귀시험, 182개 수락 ID. 정식 수락 미완료.
