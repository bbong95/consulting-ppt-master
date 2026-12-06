---
name: rfp-proposal-engine
description: "15대 엔진 및 V7.0.0 통합 파이프라인 기반 다중 파일/.docx RFP 전수 분석, 사전질의서(11), 요구사항 분해 및 대사, 평가표 계층 실측, 10항목 상세 제안, .docx/.hwpx 공식 문서(apex85), 9대 아키텍처 PPTX 및 D3 v7.9.2 HTML(apex86), 1:1 발표 스크립트, PM 기준선 부록(12), 옵트인 라이브 오피스(apex87), 레드팀(CRITICAL/HIGH 차단) 및 Bid Gates B1~B10 + G1~G10 입찰 제안서 제작 워크플로."
---

# RFP-to-Proposal 15대 통합 엔진 (`rfp-proposal-engine`, APEX V7.0.0)

## 1. 개요 및 모듈 구성
V7.0.0 RFP 제안 통합 엔진은 기존 V6.0/V6.1 시각, 편집, 게이트 무결성(`apex56`~`apex79`) 위에 입찰 제안 전 과정을 `apex80`~`apex87` 모듈로 통합한다.
- **`../consulting-ppt-master/scripts/apex80_rfp_proposal_intel.py`** (Engines 1~5): 단일 및 다중 파일 번들(`analyze_rfp_bundle`) RFP 전수 분석(`.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md`, `.txt`), PDF 연속 표 병합 및 스캔 PDF(`ocr_required`) 탐지, 발주기관 사전질의서(`generate_prebid_inquiry_sheet`), 22종 이상 전자정부 접두어(`CNR`, `ACR`, `PSR` 등) 및 요약/상세 대사(`requirement_reconciliation`), 평가표 경계 차단 및 계층/환산점수 대사, 분량/발표시간 제한 검증, 원자적 요구사항 분해 및 10항목 대응 설계, 무창작 분류, 수주 전략 수립.
- **`../consulting-ppt-master/scripts/apex81_proposal_kb_builder.py`** (Engines 6~10): 13폴더 `PROPOSAL_KNOWLEDGE_BASE/` 구축, 5종 바이너리 실문서(`.pdf`, `.hwp`/`.hwpx`, `.docx`, `.xlsx`, `.pptx`) 및 사이드카 `.meta.json` 인덱싱, 한국어 동의어 확장 BM25 검색, `korean-law-node` 법령 검증 바인딩(`attach_law_verification`), 6대 도메인 기술 제안, 방법론 계획, 제안사 증빙 검증, 공수 및 비용 산정 계획.
- **`../consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py`** (Engines 11~15 + V7.0.0 통합 CLI): 상세 제안서 및 요약서 작성, 1:1 슬라이드 동기화 발표자 스크립트, `.csv`/`.json`/`.xlsx` 수식 추적표 및 평가매핑표, `.docx`/`.hwpx` 동반 발행(`apex85`) 및 `--content-json` 병합, 9대 아키타입 PPTX 및 D3 v7.9.2 HTML(`apex86`), `12_pm_plan_annex/`(`apex84` `PLAN_BASELINE_ONLY`), 옵트인 `--interactive-office`(`apex87`), 독립 레드팀 검수(`CRITICAL` 및 `HIGH` 모두 차단), 기록 후 OOXML ZIP 포함 유출 스캔 및 Fail-Closed 게이트(`B1`~`B10` + `G1`~`G10`).
- **`../consulting-ppt-master/scripts/apex83_design_profiles.py`**: 12개 주제 카테고리(`CAT-01`~`CAT-12`) 및 72개 Visual DNA 프로파일(`D01`~`D72`, 8쌍 WCAG AA 대비 및 CVD 검증) 멀티 프로파일 페어링.

---

## 2. 7단계 V7.0.0 RFP-to-Proposal 표준 워크플로
1. **1단계 다중 파일 RFP 전수 파싱 및 사전질의서 (`analyze_rfp_full`, `analyze_rfp_bundle`, `generate_prebid_inquiry_sheet`)**: `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md`, `.txt` 원문의 본문, 병합 표, 중첩 목록, 각주, 붙임/별첨, 머리글/바닥글을 파싱하여 9개 구조화 도메인과 `omissions`, `conflicts`(`cross_doc_conflicts` 포함), `ambiguities`를 추출하고 `11_prebid_inquiry_sheet.{xlsx,md,json}`을 생성한다.
2. **2단계 원자적 요구사항 분해 및 요약/상세 대사 (`decompose_requirements_deep`)**: 22종 접두어(`CNR`, `ACR`, `PSR`, `FNR`, `SFR` 등) 및 동적 발견 접두어 요구사항을 `SUB-001` 이상 원자적 세부조건으로 분해하고 `requirement_reconciliation`으로 요약표와 상세표 누락/불일치를 검증하며, 10항목 대응 청사진을 생성한다.
3. **3단계 평가표 계층 실측 및 수주 전략 (`analyze_evaluation_criteria`, `build_proposal_strategy`)**: 평가표 헤더 경계 검증으로 요구사항 행 혼입을 차단하고, 병합 상위/하위 계층 및 `is_subtotal` 중복 합산 방지, `raw_score`와 `converted_weight` 분리, `weight_reconciliation_status` 검증을 수행한다. 미명시 배점은 `UNSPECIFIED_IN_RFP`로 처리한다.
4. **4단계 다중 포맷 KB 검색, 증빙 검증 및 법령 바인딩 (`query_proposal_kb`, `verify_vendor_evidence`, `attach_law_verification`)**: 바이너리 문서와 `.meta.json`을 한국어 동의어 BM25로 검색하고, 미확인 제안사 증빙은 `[제안사 확인 필요]`로 분리하며, 외부 표준 및 법령은 `ExternalReferenceRegistry`에 분리 기록한다.
5. **5단계 기술, 방법론, 공수 설계 및 PM 기준선 부록 (`build_technical_proposal`, `build_methodology_plan`, `build_cost_resource_plan`, `12_pm_plan_annex/`)**: 6대 도메인 기술 제안과 제4장 연계 `12_pm_plan_annex/`(`apex84` `PLAN_BASELINE_ONLY` 모드, 허위 진척률 0건)를 생성한다.
6. **6단계 Visual DNA 결합, 공식 문서(.docx/.hwpx), 9대 아키타입 PPTX 및 D3 v7.9.2 HTML (`generate_proposal_package`)**: `apex83` 72프로파일 `visual_dna`, `apex85` `.docx`/`.hwpx` 및 `--content-json` 병합, `apex86` 9대 아키타입 PPTX(문구 잘림 0건, `--template` 잠금) 및 D3 v7.9.2 HTML, 1:1 슬라이드 동기화 `05_presenter_script`, 선택적 `--interactive-office`(`apex87` 무매크로 동반 파일)를 생성한다.
7. **7단계 레드팀 검수, 기록 후 ZIP 유출 스캔 및 Fail-Closed 게이트 (`run_proposal_red_team`, `evaluate_proposal_release_gate`)**: 레드팀 `CRITICAL` 및 `HIGH` 모두 차단, 디스크 기록 후 OOXML ZIP 내부 포함 비밀키/PII 스캔 후 SHA-256 결속, `--render-qa` 정직 보고(`UNVERIFIED` vs `VERIFIED` vs `FAILED`)를 적용하여 `B1`~`B10`과 `G1`~`G10`으로 `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE`, `BLOCKED`를 판정한다.

---

## 3. 9개 RFP 전수 분석 도메인 및 감사 종결 규칙
`analyze_rfp_full` 및 `analyze_rfp_bundle`은 다음 9개 도메인과 `omissions`, `conflicts`, `ambiguities`, `requirement_reconciliation`을 추출한다.
1. `project_overview`: 다중 행 사업명, 사업목적, 기간, 예산, 범위
2. `as_is_status`: 현행 시스템, 업무 현황, 문제점
3. `requirements`: 요구사항 ID(22종 접두어 및 동적 발견), 명칭, 정의, 세부조건, `mandatory` 실제 판정, `source_id`, 위치(`section`) — `supplementary_clauses` 분리로 `REQ-AUTO-*` 오염 차단
4. `deliverables`: 제출 대상 산출물, 작성 기준, 제출 일정
5. `technical_conditions`: 아키텍처, 기술 표준, 성능 지표, 보안 요구
6. `contract_conditions`: 검사 기준, 인수인계, 하자보수 조건
7. `evaluation_criteria`: 평가항목, 원점수/환산점수, 평가방법 (`demo_mode=False`에서 미명시 시 `UNSPECIFIED_IN_RFP`)
8. `writing_guidelines`: RFP 지정 목차, 규격, `max_pages`, `max_presentation_minutes`, `max_qa_minutes`, `paper_size`, `submission_formats` (`audit_bid_compliance`에서 초과 시 `VOLUME_LIMIT_EXCEEDED` / `PRESENTATION_TIME_EXCEEDED` 차단)
9. `constraints`: 필수 준수조건, 제한 및 예외사항

---

## 4. 요구사항 10항목 대응 청사진 및 동어반복(Parrot) 금지
모든 요구사항 응답은 단순 RFP 복붙을 금지(`detect_rfp_parrot` 검출)하며, 다음 10항목을 반드시 포함한다.
1. 요구사항 이해
2. 제안 전략
3. 세부 수행방안
4. 적용 기술 및 방법론
5. 단계별 수행절차
6. 담당 역할 및 책임
7. 산출물
8. 검증 및 완료 기준
9. 기대효과
10. 원문 요구사항 대응 근거

---

## 5. Zero-Fabrication 및 `[제안사 확인 필요]` 원칙
`classify_proposal_claims`는 모든 제안 문장을 `RFP_FACT`, `PROPOSAL_APPROACH`, `ASSUMPTION`, `UNCONFIRMED`, `VENDOR_EVIDENCE_REQUIRED` 5종으로 분류한다. 아래 7개 영역에서 검증된 KB 증빙이 없는 항목은 절대 창작하지 않고 `[제안사 확인 필요]`와 필요 증빙서류를 명시한다.
- 수행실적 (실적증명서)
- 투입인력 및 경력 (경력증명서, 자격증 사본)
- 보유 특허 및 인증 (특허등록증, 인증서 사본)
- 보유 제품 및 솔루션 (제품 규격서, 저작권/총판 증명)
- 확정 사업비 및 견적 (공식 견적서, 단가 산출내역)
- 협력사 및 공급사 (협력사 확약서, 공급 확약서)
- 법적 확약 및 계약상 보증사항 (확약서, 이행보증 조건)

또한 RFP 지정 목차가 최우선이며 임의의 슬라이드 수 상한을 두지 않는다(단, RFP 명시 분량/발표시간 제한은 준수). 상세 제안서, 발표자료, 증빙자료의 역할은 엄격히 분리한다.

---

## 6. Bid Gates (B1 ~ B10) 및 Cross-Gates (G1 ~ G10)
- **B1 (전수 파싱 및 추적성)**: 9개 도메인 및 본문, 표, 각주, 붙임 원문 위치와 `SUB-*` 세부조건 100% 연결.
- **B2 (10항목 대응 및 동어반복 차단)**: 요구사항별 10항목 구비, `detect_rfp_parrot` 동어반복 차단.
- **B3 (평가기준 실측 정합성)**: 가짜/임의 배점 생성 0건, 실제 배점 기반 장표 비중 및 전략 연결.
- **B4 (지침 및 역할 분리)**: RFP 지정 목차 우선, 분량/시간 준수, 무제한 슬라이드 아키텍처, 상세/발표/증빙 분리.
- **B5 (카피 무결성)**: 신규 한국어 텍스트 가운뎃점 0건 및 한국어 전문 카피라이팅 준수.
- **B6 (Zero-Fabrication 준수)**: 7대 제안사 사실 영역 미증빙 항목 전원 `[제안사 확인 필요]` 표기.
- **B7 (Visual DNA 및 WCAG AA)**: 12카테고리 72프로파일 멀티 페어링 및 WCAG AA 대비 준수.
- **B8 (필수 산출물 완결성)**: V7.0.0 전체 산출물 파일 생성 및 10대 이상 패키지 정합성.
- **B9 (사전질의서, 공식 문서 및 PM 부록)**: `11_prebid_inquiry_sheet.*`, `.docx`/`.hwpx` 왕복 검증, `12_pm_plan_annex/`(`PLAN_BASELINE_ONLY`) 검증 통과.
- **B10 (1:1 스크립트, WCAG 안전 대비, 라이브 오피스 및 렌더 QA 정직성)**: `05_presenter_script` 슬라이드 수 1:1 일치, `on_accent`/`on_highlight` WCAG AA 안전, `--interactive-office` 검증, `--render-qa` 미실행 시 `UNVERIFIED` 정직 보고.
- **G1 ~ G10**: 양방향 추적 100%(G1), 가운뎃점 0건(G2), 평가배점 실측(G3), RFP 수치 앵커 교차검증(G4), Pretendard OOXML 슬롯(G5), 네이티브 편집형 PPTX 구조(G6), 외부 공식자료 출처 분리 및 일자 검증(G7), 오프라인 D3 v7.9.2 모션 HTML 0-외부링크(G8), 독립 레드팀 `CRITICAL 0건` 및 `HIGH 0건`(G9), 기록 후 OOXML ZIP 포함 KB/시크릿/PII 유출 0건 및 SHA-256 결속(G10).

---

## 7. V7.0.0 전체 산출물 패키지 및 CLI 명령
`apex82_proposal_deliverables_gate.py run` 실행 시 출력 디렉터리에 아래 산출물을 생성한다.
1. `01_detailed_technical_proposal.pptx`, `.md`, `.docx`, `.hwpx`
2. `02_executive_summary.md`, `.docx`, `.hwpx`
3. `03_bid_presentation.pptx` (및 `--interactive-office` 시 `03_bid_presentation_interactive.pptx`)
4. `04_offline_motion_deck.html` (벤더 내장 D3 v7.9.2)
5. `05_presenter_script.md`, `.docx`, `.hwpx` (`03_bid_presentation.pptx`와 1:1 동기화)
6. `06_requirement_traceability_matrix.csv`, `.json`, `.xlsx` (엑셀 수식 포함)
7. `07_evaluation_mapping_table.csv`, `.json`, `.xlsx` (엑셀 수식 포함)
8. `08_vendor_required_evidence.md`, `.json`, `.docx`
9. `09_evaluator_predicted_qa.md`, `.json`, `.docx`
10. `10_proposal_quality_gate_report.json`, `.md`
11. `11_prebid_inquiry_sheet.xlsx`, `.md`, `.json`
12. `12_pm_plan_annex/` (`PLAN_BASELINE_ONLY` 기반 사업관리 기준선 부록)

```bash
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py analyze <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py decompose <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py evaluate <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-init <kb_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-audit <kb_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py run --rfp notice.pdf --rfp rfp.hwpx --rfp sow.docx --out <out_dir> --kb <kb_dir> --template <corp.pptx> --content-json <envelope.json> --duration-min 15 --theme CAT-02 --render-qa --interactive-office --export-pdf
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py gate <out_dir> --rfp <rfp_path> --render-qa --interactive-office
```

상세 계약은 `../consulting-ppt-master/references/v70-contract.md` 및 `../consulting-ppt-master/templates/rfp-master-prompt-v70.md`를 참조한다.
