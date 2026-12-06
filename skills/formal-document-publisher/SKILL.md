---
name: formal-document-publisher
description: "공공 및 엔터프라이즈 공식 제안서, 보고서, 산출물 문서(KS X 6101 OWPML .hwpx, 경영진 보고용 .docx, Markdown .md, LibreOffice 기반 PDF)를 단일 구조화 명세(doc_spec)에서 일관되게 생성하고 구조 및 무결성을 검증하는 공식 문서 발행 엔진."
---

# 공식 문서 발행 엔진 (`formal-document-publisher`)

## 1. 개요 및 목적
`apex85_formal_doc_engine.py`는 단일 구조화 문서 명세(`doc_spec`)를 기반으로 한국 공공 및 기업 환경에서 요구하는 공식 문서를 오프라인에서 결정론적으로 생성하고 검증한다.
- 핵심 모듈: `../consulting-ppt-master/scripts/apex85_formal_doc_engine.py`
- 테스트 스위트: `../consulting-ppt-master/scripts/test_apex85.py`
- 연계 모듈: `apex58_hancom.py`(HWPX 구조 추출 검증), `apex56_integrity.py`(무결성 및 가운뎃점 검사), `apex_platform.py`(LibreOffice 실행 경로 탐지)

---

## 2. 핵심 기능 및 공개 API

### 2.1 순수 파이썬 KS X 6101 OWPML `.hwpx` 생성 및 왕복 검증
- `build_hwpx_document(doc_spec, out_hwpx, *, profile_spec=None)`
  - 표준 패키지 구성: 비압축 첫 번째 엔트리 `mimetype`(`application/hwp+zip`), `version.xml`, `META-INF/container.xml`, `META-INF/manifest.xml`, `Contents/content.hpf`, `Contents/header.xml`, `Contents/section0.xml`, `Preview/PrvText.txt`
  - 지원 요소: 표지 메타데이터, 문서 제개정 이력 표, 다단계 절 제목(Heading 1~3), 본문 문단, 글머리 기호, 스타일 적용 표(`hp:tbl`), 콜아웃 박스(`[제안사 확인 필요]`), 검토 및 승인 서명란
- `verify_hwpx_roundtrip(hwpx_path)`
  - `zipfile.ZipFile` 무결성 및 XML 파싱 검증과 `apex58_hancom.extract()` 왕복 추출을 수행하여 문단, 표(`full_grid`), 셀 추출 및 가운뎃점 0건을 확인한다.

### 2.2 경영진 보고용 `.docx` 생성 및 구조 검증
- `build_docx_document(doc_spec, out_docx, *, profile_spec=None)`
  - `python-docx` 기반 A4 문서 생성: 표지 페이지, 문서 이력 및 목차 요약 표, Heading 1~3 계층, 디자인 프로필 강조색 기반 교차 음영 표(WCAG 대비 기반 `on_accent` 자동 선택), 강조 콜아웃 박스, 본문 페이지 머리글 및 바닥글(`PAGE`/`NUMPAGES` 필드), 승인 서명 표
  - 한글 글꼴(`Pretendard`)을 `w:ascii`, `w:hAnsi`, `w:eastAsia`, `w:cs` 슬롯에 일괄 바인딩한다.
- `verify_docx_structure(docx_path)`
  - 문단, 제목, 표, 셀, 페이지 번호 필드 존재 여부 및 가운뎃점 0건 여부를 점검한다.

### 2.3 인쇄용 PDF 내보내기 (Honest Status)
- `export_document_pdf(source_path, out_pdf)`
  - `apex_platform.find_libreoffice()`로 `soffice` headless 변환을 수행한다.
  - 성공 시 `RENDERED`(파일 경로 및 SHA-256 포함), 미설치 시 `LIBREOFFICE_UNAVAILABLE`(`pdf_path: None`), 변환 실패 시 `RENDER_FAILED`를 정직하게 반환하며 절대 임의로 `PASS`를 위조하지 않는다.

### 2.4 LLM 콘텐츠 슬롯 주입 및 Zero-Fabrication 통제
- `apply_content_envelope(doc_spec, content_envelope, *, strict=True, on_unverified='raise')`
  - LLM이 작성한 섹션 본문, 글머리 기호, 표, 콜아웃을 `doc_spec` 슬롯에 병합한다.
  - 병합 과정에서 금지된 가운뎃점을 제거하고, 지정된 수치 앵커(`numeric_anchors`) 누락 여부를 검증하며, 미확인 제안사 주장(실적 건수, 실명 기술자, 확정 단가, 인증번호)에 `[제안사 확인 필요]` 태그가 누락된 경우 차단한다.

### 2.5 다중 포맷 번들 발행 및 CLI
- `publish_formal_bundle(doc_spec, out_dir, stem, *, formats=('md', 'docx', 'hwpx'), profile_spec=None, export_pdf=False)`
  - `md`, `docx`, `hwpx` 및 선택적 `pdf` 산출물을 일괄 생성하고 검증 결과를 반환한다.

```bash
python skills/consulting-ppt-master/scripts/apex85_formal_doc_engine.py build --demo --out-dir ./out_doc --stem proposal_summary
python skills/consulting-ppt-master/scripts/apex85_formal_doc_engine.py build --spec doc_spec.json --envelope envelope.json --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python skills/consulting-ppt-master/scripts/apex85_formal_doc_engine.py validate-hwpx ./out_doc/formal_report.hwpx
python skills/consulting-ppt-master/scripts/apex85_formal_doc_engine.py validate-docx ./out_doc/formal_report.docx
```
