# APEX V7.0.0 Engineering & Release Contract

- **Version**: `7.0.0`
- **Baseline Preserved**: APEX V6.1.0 & V6.0.0 Official Release (`207` prior acceptance IDs: `182` V6.0.0 + `25` V6.1.0 `V61-001`..`V61-025`, `G1`~`G10`, customer template lock, source fidelity, Pretendard typography, zero middle dots)
- **Scope**: Multi-file & `.docx` RFP + Pre-Bid Inquiry (`apex80`), Multi-Format Binary KB + BM25 + `korean-law-node` Verification (`apex81`), 12-Category / 72-Profile True Visual DNA + 8-Pair WCAG AA + CVD (`apex83`), 3-Track Deep Baseline-Safe PM Deliverables + Static Excel AST Auditor (`apex84`), Formal `.docx`/OWPML `.hwpx`/PDF Publisher & LLM Content Envelope (`apex85`), 9-Archetype Diverse Visual Bridge + Vendored D3 v7.9.2 Offline HTML (`apex86`), Opt-In Macro-Free Live Interactive Office Embed (`apex87`), and `APEX61_Technical_Audit.md` P0/P1 closure (`apex_cli.py doctor`).
- **Ecosystem Totals**: **42 Skills**, **43 Regression Suites**, **237 Acceptance IDs** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 `V70-001`..`V70-030`).

---

## 1. Module Architecture (`apex80` ~ `apex87` & `apex_cli.py`)

| Module | Role | Key V7.0.0 Capabilities & Audit Closures | Test Suite |
|---|---|---|---|
| `scripts/apex80_rfp_proposal_intel.py` | 다중 파일 RFP 전수 분석 및 사전질의서 엔진 | `.docx` 파싱, `analyze_rfp_bundle`(다중 파일 통합 및 `cross_doc_conflicts`), PDF 다중 페이지 표 병합, 스캔 PDF 탐지(`scanned_pages`, `ocr_required`), `generate_prebid_inquiry_sheet`(`prebid_inquiry_sheet.{xlsx,md,json}`), P0-1(22종 접두어 `CNR`/`ACR`/`PSR` 등 + 동적 접두어 + 요약/상세 대사 `requirement_reconciliation` + `mandatory` 분기), P0-2(평가표 경계 차단 + 병합 상위/하위 복원 + `is_subtotal` + 원점수/환산 분리 + `weight_reconciliation_status`), P0-3(다중 행 사업명/목적 + 분량/발표시간 제한 검증) | `test_apex80.py` |
| `scripts/apex81_proposal_kb_builder.py` | 다중 포맷 지식베이스 및 법령 검증 엔진 | `.pdf`, `.hwp`/`.hwpx`, `.docx`, `.xlsx`/`.xlsm`, `.pptx` 실본문/표 추출 및 사이드카 `.meta.json` 로드, 한국어 IT 동의어 확장 BM25 검색(`query_proposal_kb`), `ExternalReferenceRegistry.attach_law_verification`(`korean-law-node` 검증 상태 바인딩), 13폴더 보안 및 유출 스캔(`scan_public_repo_leak`) | `test_apex81.py` |
| `scripts/apex82_proposal_deliverables_gate.py` | 입찰 제안 산출물 통합 오케스트레이터 및 B1~B10/G1~G10 게이트 | 다중 `--rfp` 번들, `11_prebid_inquiry_sheet.{xlsx,md,json}`, `.docx`/`.hwpx` 동반 발행(`apex85`), `--content-json` 슬롯 병합, `apex86` 9대 아키타입 PPTX 및 D3 v7.9.2 HTML, `--template` 잠금, `--theme`, 1:1 슬라이드 동기화 `05_presenter_script`, `06`/`07` `.xlsx` 수식 워크북, `12_pm_plan_annex/`(`PLAN_BASELINE_ONLY`), `--interactive-office`(`apex87`), `--render-qa`(미실행 시 `UNVERIFIED`), P0-4/P0-5(`G4` 수치 앵커 대조, `G7` 외부 참조 Fail-Closed, `G9` 레드팀 `CRITICAL`/`HIGH` 모두 차단, `G10` OOXML ZIP 내부 포함 기록 후 유출 스캔 및 이후 SHA-256 결속) | `test_apex82.py` |
| `scripts/apex83_design_profiles.py` & `scripts/studio_theme.py` | 12카테고리 72프로파일 Visual DNA 디렉터 | `apex-design-profiles-v70` (`7.0.0`), 72프로파일 `visual_dna`(`chrome_style`, `header_layout`, `card_style`, `corner_radius_pt`, `border_width_pt`, `accent_motif`, `grid_system`, `bg_motif`), 13종 Pretendard 기반 서체 페어링, 6종 `grid_columns`, 14종 `elevation`, 정량 다양성(`unique_bg_colors >= 55`, `unique_accent_colors >= 55`, `unique_chrome_styles >= 12`, `unique_grid_systems >= 6`, `unique_elevation_styles >= 8`, `unique_font_pairings >= 8`, 중복 0), 8쌍 WCAG 2.1 AA(`>= 4.5:1`, `on_accent`, `on_highlight`, `accent_on_bg`, `accent_on_surface` 포함), CVD(`CVD_MIN_DELTA_E = 15.0`) 검증, `recommended_patterns`, `resolve_profile_render_spec`, `build_profile_showcase_html`/`pptx`, `studio_theme.load_profile_palette` | `test_apex83.py` |
| `scripts/apex84_pm_deliverables.py` | 3트랙 기준선 안전 PM 산출물 및 정적 수식 AST 엔진 | `PLAN_BASELINE_ONLY`(기본, `actual_pct=0.0`, `ev=0.0`, `ac=0.0`, SPI/CPI/SLA 가짜 수치 0건) vs `EXECUTION_TRACKING`(`--actuals` 필수), 미수행 감리 체크리스트 `[PENDING_AUDIT]` 강제(하드코딩 `[PASS]` 차단), `apex85` 제출용 `.md`/`.docx`/`.hwpx` 동시 발행, 신규 도메인 워크북/런북(SI: `11_interface_icd_and_erd_spec.xlsx`, `12_data_migration_cutover_runbook`, `13_monthly_mm_staffing_plan.xlsx`; ISP: `09_sw_fp_cost_estimation_framework.xlsx`; ITO: `10_eosl_license_capacity_register.xlsx`, `11_monthly_mtbf_mttr_trend.xlsx`), `apex86` PPTX/HTML, P0-6 정적 Excel 수식 AST 검사(`_EXCEL_FUNC_WHITELIST`, 범위 초과 셀 차단, `/0` 및 미보호 0/빈 분모 차단), `--excel-recalc`, `--render-qa`, `--interactive-office` | `test_apex84.py` |
| `scripts/apex85_formal_doc_engine.py` | 공식 `.docx` / KS X 6101 `.hwpx` / PDF 발행 엔진 | `build_hwpx_document`, `verify_hwpx_roundtrip`(`apex58_hancom.extract` 왕복 검증), `build_docx_document`, `verify_docx_structure`, `export_document_pdf`(LibreOffice 정직 상태 반환), `apply_content_envelope`(슬롯 병합, 가운뎃점 제거, 수치 앵커 및 `[제안사 확인 필요]` 강제), `publish_formal_bundle` | `test_apex85.py` |
| `scripts/apex86_visual_bridge.py` | 9대 아키타입 PPTX 및 D3 v7.9.2 시각 브리지 | `compose_diverse_deck_pptx`(9종 네이티브 아키타입, 13종 `chrome_style` 기하/테두리/모서리 반경 렌더러, `Pretendard` `a:ea`/`a:cs` 바인딩, 자동 페이지네이션, `--template` 무변조 복제), `audit_deck_visual_and_diversity`(`VISUAL_RENDER_VERIFIED` / `VISUAL_RENDER_FAILED` / `STATIC_ONLY_UNVERIFIED`), `build_v7_interactive_html`(인라인 D3 `7.9.2`, `connect-src 'none'`, 슬라이드별 동적 `palette`/`visual_dna` CSS 변수 및 9종 아키타입별 모션 클래스 `motion-*`), `verify_html_3viewports`(Playwright 3뷰포트) | `test_apex86.py` |
| `scripts/apex87_live_office_embed.py` | 옵트인 무매크로 라이브 오피스 인터랙티브 임베드 | M365 `we:webextension`(`fa000000210`, `sdxcatalog`) + `mc:AlternateContent` + HiDPI PNG `mc:Fallback`, `inject_m365_fit_shim`(`<iframe>` 및 외부 URL 차단), `build_interactive_pptx`, `chunk_base64_for_excel`(`<= 32000`, `+` 시작 시 `<= 8000` 분할) + `build_interactive_xlsx`, `render_paper_stack_3d_slide`, `render_whatif_goalseek_widget`, `compile_standalone_deck_html`, `validate_interactive_pptx`/`xlsx`(`defusedxml`, `vbaProject.bin` 0건), `emit_ltsc_job_manifest`(`MACRO_OPT_IN_EXTERNAL_ONLY`) | `test_apex87.py` |
| `apex_cli.py` | 통합 CLI 및 `doctor` 환경 진단 | 기존 `selftest`, `accept`, `proposal`, `profiles`, `pm` 라우팅에 더해 V7.0.0 `doctor` 진단 및 신규 엔진 연동 지원 | `apex60_selftest.py` |

---

## 2. 42 Skills & 43 Test Suites Contract
- **42 Skills**: 기존 V6.1.0 39개 스킬 + 신규 V7.0.0 3개 스킬(`formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed`).
  - 모든 `skills/*/SKILL.md`는 유효한 `---` YAML 프론트매터(`name:`이 디렉터리명과 일치, `description:` 포함), UTF-8 무BOM, LF(`\n`) 개행을 준수한다.
- **43 Regression Suites**: 기존 V6.1.0 40개 스위트(`test_art_workorder_v54`..`test_apex84`) + 신규 V7.0.0 3개 스위트(`test_apex85`, `test_apex86`, `test_apex87`).
  - 모든 단위/회귀 테스트는 외부 네트워크 호출 0건, API 키 비의존 오프라인 환경에서 `0 failed`, `0 skipped`로 통과해야 한다.

---

## 3. 237 Acceptance IDs (`207` V6.1.0 + `V70-001` ~ `V70-030`)
기존 207개 ID(`182` V6.0.0 + `V61-001`..`V61-025`)를 전수 유지하고, V7.0.0 신규 및 감사 종결 요구사항 30개(`V70-001`~`V70-030`)를 추가한다.

| ID | Verification Target | Primary Evidence |
|---|---|---|
| `V70-001` | `.docx` RFP 파싱(본문, 제목, 병합 셀 중복 제거 표, 머리글/바닥글) 지원 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-002` | 다중 파일 `analyze_rfp_bundle` 통합 파싱 및 `cross_doc_conflicts` 검출 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-003` | PDF 다중 페이지 연속 표 병합 및 스캔/이미지 PDF(`ocr_required`) 경고 탐지 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-004` | 발주기관 사전질의서 `generate_prebid_inquiry_sheet` (`.xlsx` 수식/`.md`/`.json`) 생성 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-005` | P0-1: 22종 전자정부/범용 요구사항 접두어(`CNR`/`ACR`/`PSR` 등) + 동적 발견 + 요약/상세 대사 + `mandatory` 문구 반영 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-006` | P0-2: 평가표 경계 차단(요구사항 혼입 금지), 병합 계층 복원, `is_subtotal`, 원점수/환산 및 합계 대사 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-007` | P0-3: 다중 행 사업명/사업목적 추출 및 분량/발표시간 제한(`VOLUME_LIMIT_EXCEEDED`, `PRESENTATION_TIME_EXCEEDED`) 강제 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V70-008` | 5종 바이너리 KB(`.pdf`/`.hwp`/`.hwpx`/`.docx`/`.xlsx`/`.pptx`) 실내용 추출 및 사이드카 `.meta.json` 로드 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V70-009` | 한국어 IT 동의어 확장 및 BM25 IDF/길이 정규화 기반 `query_proposal_kb` 검색 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V70-010` | `ExternalReferenceRegistry.attach_law_verification`(`korean-law-node`) 법령 실조회 바인딩 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V70-011` | 12카테고리 72프로파일 `visual_dna`(`chrome_style`, `header_layout`, `card_style`, `corner_radius_pt`, `border_width_pt`, `grid_system`) 적용 | `apex83_design_profiles.py`, `design-profiles-catalog.json` |
| `V70-012` | 정량 다양성 게이트(`unique_bg >= 55`, `unique_accent >= 55`, `chrome >= 12`, `grid >= 6`, `elevation >= 8`, `font >= 8`, 중복 0) | `apex83_design_profiles.py`, `test_apex83.py` |
| `V70-013` | P1-9/P1-10: 72프로파일 전수 8쌍 WCAG AA(`on_accent`, `on_highlight`, `accent_on_bg`, `accent_on_surface` 포함) 및 CVD(`>= 15.0`) 통과 | `apex83_design_profiles.py`, `test_apex83.py` |
| `V70-014` | 72프로파일 인터랙티브 HTML/PPTX 쇼케이스 및 `studio_theme.load_profile_palette` 연동 | `apex83_design_profiles.py`, `studio_theme.py` |
| `V70-015` | 순수 파이썬 KS X 6101 OWPML `.hwpx` 생성 및 `apex58_hancom.extract` 왕복 검증 | `apex85_formal_doc_engine.py`, `test_apex85.py` |
| `V70-016` | 제출용 `.docx` 생성, `apply_content_envelope` 슬롯 병합 및 `export_document_pdf` 정직 상태 반환 | `apex85_formal_doc_engine.py`, `test_apex85.py` |
| `V70-017` | 9대 네이티브 PPTX 아키타입 및 12+ `chrome_style` 기하 구조/반경/테두리/서체 렌더링 | `apex86_visual_bridge.py`, `test_apex86.py` |
| `V70-018` | 고객 템플릿 잠금 복제(`template_pptx`) 및 LibreOffice 실렌더/Hamming 다양성 `audit_deck_visual_and_diversity` | `apex86_visual_bridge.py`, `test_apex86.py` |
| `V70-019` | P1-7: 벤더 내장 D3 v7.9.2 HTML 슬라이드별 동적 `palette`/`visual_dna` 적용, 9종 모션 안무 및 3뷰포트 검증 | `apex86_visual_bridge.py`, `test_apex86.py` |
| `V70-020` | `PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING` 분리 및 허위 진척률/SPI/CPI/SLA 제거 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V70-021` | 미수행 감리/품질 점검표 `[PENDING_AUDIT]` 강제 및 하드코딩 `[PASS]` 원천 차단 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V70-022` | 3트랙 심화 산출물(`.docx`/`.hwpx` 번들, SI ICD/ERD/Cutover/MM, ISP FP/TCO, ITO EOSL/MTBF/MTTR `.xlsx`) | `apex84_pm_deliverables.py`, `pm-deliverables-catalog.json` |
| `V70-023` | P0-6: 정적 Excel 수식 AST 감사(미등록 함수, 범위 초과 셀, `/0` 및 미보호 0/빈 분모 차단) 및 `--excel-recalc` | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V70-024` | 제안 패키지 V7.0.0 통합(다중 RFP, `11_prebid_inquiry_sheet`, `12_pm_plan_annex`, 1:1 스크립트, `06`/`07` `.xlsx`, `B1`~`B10`) | `apex82_proposal_deliverables_gate.py`, `test_apex82.py` |
| `V70-025` | P0-4/P0-5: `G4` 수치 앵커 대조, `G7` 외부참조 Fail-Closed, `G9` 레드팀 `HIGH` 차단, `G10` OOXML ZIP 포함 기록 후 유출 스캔 | `apex82_proposal_deliverables_gate.py`, `test_apex82.py` |
| `V70-026` | M365 무매크로 `we:webextension`(`fa000000210`) + `mc:AlternateContent` + PNG 폴백 `.pptx`/`.xlsx` 임베딩 및 `vbaProject.bin` 0건 | `apex87_live_office_embed.py`, `test_apex87.py` |
| `V70-027` | `inject_m365_fit_shim`(`<iframe>` 및 외부 URL 차단), Excel `+ > 8000`자 청크 가드 및 `defusedxml` 보안 검증 | `apex87_live_office_embed.py`, `test_apex87.py` |
| `V70-028` | 3D 원근 스택 위젯, What-If GoalSeek 시뮬레이터, 독립 HTML 덱 및 LTSC 옵트인 매니페스트(`MACRO_OPT_IN_EXTERNAL_ONLY`) | `apex87_live_office_embed.py`, `external-reference-register.md` |
| `V70-029` | `apex_cli.py doctor` 환경 및 의존성 진단 및 통합 CLI 실행 정합성 | `apex_cli.py`, `v70-contract.md` |
| `V70-030` | 42개 스킬 프론트매터, 43개 테스트 스위트(`0 failed`, `0 skipped`), LF/무BOM/가운뎃점 0건 및 문서 계약 정합성 | `skills/*/SKILL.md`, `templates/rfp-master-prompt-v70.md` |

---

## 4. APEX61 Technical Audit Closure Guarantees (`P0-1` ~ `P0-6`, `P1-7` ~ `P1-10`)
1. **P0-1 (요구사항 ID 누락 및 대사)**: 22종 접두어 + 동적 테이블 접두어 탐지, 요약표와 상세표 간 `requirement_reconciliation` 불일치 시 `REQUIREMENT_ID_RECONCILIATION_MISMATCH` 경고, 선택 문구의 `mandatory=False` 정확 판정.
2. **P0-2 (평가표 오염 및 가중치 왜곡)**: 평가표 헤더 경계 검증으로 요구사항 행 혼입 차단, 병합 부모/자식 계층 복원, `is_subtotal` 중복 합산 방지, `raw_score`와 `converted_weight` 분리 및 `weight_reconciliation_status` 판정.
3. **P0-3 (제약조건 및 사업개요 누락)**: 다중 행 사업명/목적 추출 및 `max_pages`, `max_presentation_minutes`, `max_qa_minutes` 초과 시 `VOLUME_LIMIT_EXCEEDED` / `PRESENTATION_TIME_EXCEEDED` 위반 차단.
4. **P0-4 (게이트 허위 통과 및 Red Team 약화)**: `G4` 수치 토큰 교차 검증, `G7` 외부참조 미검증 차단, `G9` 레드팀 `CRITICAL` 및 `HIGH` 모두 차단, `--render-qa` 미실행 시 `UNVERIFIED` 정직 보고.
5. **P0-5 (기록 후 OOXML ZIP 유출 검사)**: 모든 최종 파일(`.pptx`, `.docx`, `.hwpx`, `.xlsx`, `.html`, `11_*`, `12_*`) 디스크 기록 완료 후 ZIP 내부 파트 포함 비밀키/PII 스캔을 수행하고 통과 후 SHA-256 해시를 결속.
6. **P0-6 (정적 Excel 수식 AST 감사)**: `_inspect_xlsx_formulas`가 미등록 함수(`#NAME?` 위험), `XFD`/`1048576` 초과 셀, `/0` 및 미보호 0/빈 분모를 정적 차단하며 `evaluation_mode`를 정직하게 보고.
7. **P1-7 (HTML 동적 테마 및 모션 안무)**: `build_v7_interactive_html`의 `renderSlide()`가 슬라이드별 `palette` 및 `visual_dna` CSS 변수를 동적 적용하고 9종 아키타입별 차별화된 `motion-*` 안무를 실행.
8. **P1-9 / P1-10 (색채 대비 및 CVD)**: 전 72개 프로파일 `accent_on_bg` 및 `accent_on_surface` `>= 4.5:1` 강제 및 Deuteranopia/Protanopia CIELAB Delta-E `>= 15.0` 검증.
9. **통합 진단 (`apex_cli.py doctor`)**: 실행 환경의 Python 패키지, Pretendard 폰트, LibreOffice, Playwright Chromium, Windows Office COM, 한컴오피스 및 회귀 준비 상태를 투명하게 진단한다.
