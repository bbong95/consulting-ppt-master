---
name: official-form-registry
description: "전자정부지원사업 사업관리방안(2018.12, LOC-02) 별지 28종(FORM-2018-01..28) 및 첨부 52종 메타데이터 등록부, 4종 출처 모드(CUSTOMER_LOCKED/OFFICIAL_NATIVE/RECONSTRUCTED_REFERENCE/INTERNAL_DRAFT), PII 마스킹, 서명 위조 차단 및 편집형 DOCX/HWPX/XLSX 렌더링 엔진(apex99_official_form_engine.py)."
---

# 공식 서식 등록 및 렌더링 (`official-form-registry`, APEX V7.1.0 NIA)

## 1. 핵심 엔진 및 CLI
- 모듈: `../consulting-ppt-master/scripts/apex99_official_form_engine.py`
- 카탈로그: `../consulting-ppt-master/references/nia-official-forms-registry.json`
- 연계 모듈: `apex85_formal_doc_engine.py`, `apex71_locked_text.py`
- CLI:
  - `python apex_cli.py public-form list`
  - `python apex_cli.py public-form render --form-id FORM-2018-14 --data payload.json --out-dir ./out_forms`
  - `python apex_cli.py public-form compare --original orig.hwpx --rendered out.hwpx`

## 2. 공개 API 및 워크플로
1. `list_official_forms(category=None)` / `import_form(form_id_or_path, mode="OFFICIAL_NATIVE")` / `compile_field_schema(form_id)`: `FORM-2018-01`..`28` 별지와 현행 개정 서식 매핑, 필수/반복/민감도 필드 스키마를 조회한다.
2. `render_form(form_id, data_payload, out_dir, formats=("docx", "hwpx", "xlsx"), mode="OFFICIAL_NATIVE")`: 4종 출처 모드(`CUSTOMER_LOCKED`, `OFFICIAL_NATIVE`, `RECONSTRUCTED_REFERENCE`, `INTERNAL_DRAFT`)를 구분하여 편집형 문서를 출력한다.
3. `compare_protected_layout(original_path, rendered_path)`: 원본과 렌더링 결과의 표 병합, 머리말/바닥글, 서명란 및 보호 영역 일치를 검증한다.

## 3. 실패 조건 및 독립 검토 가드
- `NI23`~`NI25`, `NIA-F09` 게이트: 주민등록번호, 전화번호, 이메일, 계좌번호 등 미승인 PII 노출 및 가짜 디지털 직인/서명/자동 `SIGNED`/`APPROVED` 주입을 차단하고 `[서명 필요 / HUMAN_APPROVAL_REQUIRED]`를 강제한다.
- 재구성 서식(`RECONSTRUCTED_REFERENCE`)을 공식 동일 원본 양식으로 표기하는 것을 금지한다.
- 실제 한컴/Word 시각 조판 검토 없이 `verify_hwpx_roundtrip`만으로 최종 승인하지 않는다.
