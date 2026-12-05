# APEX V6.1.0 Engineering & Release Contract

- **Version**: `6.1.0`
- **Baseline Preserved**: APEX V6.0.0 Official Release (`182 / 182` acceptance IDs, `G1`~`G10`, customer template lock, source fidelity, Pretendard typography, zero middle dots)
- **Scope**: 15-Engine RFP-to-Proposal Integrated Platform (`apex80`~`apex83`) + 3-Track PM Deliverables Engine (`apex84`), 39 Skills, 40 Test Suites, 207 Acceptance IDs (`182` V6.0.0 + `V61-001`~`V61-025`), 12-Category / 72-Profile Design Matrix (`CAT-01`~`CAT-12`, `D01`~`D72`), 13-Folder `PROPOSAL_KNOWLEDGE_BASE/`, and 10 Proposal Deliverables.

---

## 1. Module Architecture (`apex80` ~ `apex84`)

| Module | Role | Engines / Scope | Test Suite |
|---|---|---|---|
| `scripts/apex80_rfp_proposal_intel.py` | RFP 전수 분석 및 전략 엔진 | Engines 1~5 (`analyze_rfp_full`, `decompose_requirements_deep`, `detect_rfp_parrot`, `analyze_evaluation_criteria`, `audit_bid_compliance`, `classify_proposal_claims`, `build_proposal_strategy`) | `test_apex80.py` |
| `scripts/apex81_proposal_kb_builder.py` | 제안 지식베이스 및 기술설계 엔진 | Engines 6~10 (`init_proposal_kb`, `index_proposal_kb`, `query_proposal_kb`, `validate_kb_reuse`, `scan_public_repo_leak`, `audit_kb_security`, `build_technical_proposal`, `ExternalReferenceRegistry`, `build_methodology_plan`, `verify_vendor_evidence`, `build_cost_resource_plan`) | `test_apex81.py` |
| `scripts/apex82_proposal_deliverables_gate.py` | 산출물 생성, 레드팀 및 통합 게이트 CLI | Engines 11~15 + Unified CLI (`write_detailed_proposal`, `enforce_korean_proposal_copy`, `build_compliance_matrices`, `build_proposal_pptx`, `build_bid_presentation_pptx`, `build_offline_motion_html`, `generate_predicted_qa`, `run_proposal_red_team`, `evaluate_proposal_release_gate`, `generate_proposal_package`, `main`) | `test_apex82.py` |
| `scripts/apex83_design_profiles.py` | 12카테고리 72프로파일 디자인 디렉터 | `design-profiles-catalog.json` (`apex-design-profiles-v61`), `elite-design-profiles.json` 하위호환, WCAG 2.1 AA 대비 검증, `pair-for-proposal`, `export-design-md`, `export-studio-theme` | `test_apex83.py` |
| `scripts/apex84_pm_deliverables.py` | 3트랙 사업관리(PM) 산출물 및 PM1~PM8 게이트 엔진 | `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` 전 생애주기 산출물, 실수식 `.xlsx`, `pm_report_deck.pptx`, `pm_dashboard.html`, `generate_pm_deliverables_package`, `evaluate_pm_deliverables_gate` | `test_apex84.py` |

---

## 2. 39 Skills & 40 Test Suites Contract
- **39 Skills**: 기존 V6.0.0 35개 스킬(`consulting-ppt-master`, `apex-execution-core`, `apex-infographic-first`, `apex-korean-copywriting`, `apex-release-audit`, `creative-director`, `design-diversity-engine`, `source-storyboard` 등) + 신규 V6.1.0 4개 스킬(`rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`).
  - 모든 `skills/*/SKILL.md`는 `---` YAML 프론트매터(`name:`, `description:`), UTF-8 무BOM, LF(`\n`) 개행을 준수한다.
- **40 Test Suites**: 기존 `apex60_selftest.py`의 35개 필수 스위트(`test_art_workorder_v54`..`test_apex79`) + 신규 5개 스위트(`test_apex80`, `test_apex81`, `test_apex82`, `test_apex83`, `test_apex84`).
  - 모든 테스트는 오프라인 환경(외부 API 키 제외, 네트워크 호출 0건)에서 `0 failed`, `0 skipped`로 실행되어야 한다.

---

## 3. 207 Acceptance IDs (`182` V6.0.0 + `V61-001` ~ `V61-025`)
기존 `v60-acceptance-checklist.json`의 182개 ID를 전수 유지하고, V6.1.0 신규 요구사항 25개(`V61-001`~`V61-025`)를 추가한다.

| ID | Verification Target | Primary Evidence |
|---|---|---|
| `V61-001` | 9개 도메인 RFP 전수 추출 및 본문, 표, 각주, 붙임 파싱 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V61-002` | 원자적 세부조건(`SUB-*`) 분해 및 원문 위치(`source_id`, `section`, `origin_type`) 결합 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V61-003` | 요구사항 10항목 대응 청사진 및 `detect_rfp_parrot` 동어반복 차단 | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V61-004` | 평가기준 실측 및 가짜/임의 배점 생성 차단 (`UNSPECIFIED_IN_RFP`) | `apex80_rfp_proposal_intel.py`, `test_apex80.py` |
| `V61-005` | RFP 지정 목차 최우선, 무제한 슬라이드 수, 상세/발표/증빙 역할 분리 | `apex80_rfp_proposal_intel.py`, `apex82_proposal_deliverables_gate.py` |
| `V61-006` | Zero-Fabrication 5종 분류 및 7대 영역 `[제안사 확인 필요]` 태깅 | `apex80_rfp_proposal_intel.py`, `apex81_proposal_kb_builder.py` |
| `V61-007` | 13폴더 `PROPOSAL_KNOWLEDGE_BASE/` 스키마 및 `kb_manifest.json` 생성 | `apex81_proposal_kb_builder.py`, `templates/proposal-kb-manifest.schema.json` |
| `V61-008` | KB 신선도 및 도메인 일치 재사용 검증 (`validate_kb_reuse`) | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V61-009` | `.gitignore` 및 `scan_public_repo_leak` 기반 민감정보 및 PII 유출 차단 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V61-010` | 6대 도메인 기술 설계 및 `ExternalReferenceRegistry` 외부 출처 분리 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V61-011` | 6대 사업유형 방법론, WBS, 공수 및 미확인 단가 무창작 검증 | `apex81_proposal_kb_builder.py`, `test_apex81.py` |
| `V61-012` | 12카테고리(`CAT-01`~`CAT-12`) 및 72프로파일(`D01`~`D72`) 카탈로그 완결성 | `apex83_design_profiles.py`, `references/design-profiles-catalog.json` |
| `V61-013` | 기존 `D01`~`D10` 및 `elite-design-profiles.json` 100% 하위 호환 | `references/elite-design-profiles.json`, `test_apex58.py`, `test_apex83.py` |
| `V61-014` | 72프로파일 전수 WCAG 2.1 AA 명도 대비(4.5:1 이상) 및 멀티 프로파일 페어링 | `apex83_design_profiles.py`, `test_apex83.py` |
| `V61-015` | `DESIGN.md` 및 `studio_theme` 내보내기 (`export-design-md`, `export-studio-theme`) | `apex83_design_profiles.py`, `test_apex83.py` |
| `V61-016` | 10대 산출물 패키지 E2E 생성 및 편집형 PPTX (`python-pptx`) 검증 | `apex82_proposal_deliverables_gate.py`, `test_apex82.py` |
| `V61-017` | 오프라인 모션 HTML (`04_offline_motion_deck.html`) 외부 요청 0건 검증 | `apex82_proposal_deliverables_gate.py`, `test_apex82.py` |
| `V61-018` | 신규 한국어 카피 가운뎃점(U+00B7, U+318D, U+30FB) 0건 및 RFP 수치 보존 검증 | `apex80`~`apex84`, `test_apex80`~`test_apex84` |
| `V61-019` | 독립 레드팀 검수 및 Bid Gates `B1`~`B8` + `G1`~`G10` Fail-Closed 판정 | `apex82_proposal_deliverables_gate.py`, `test_apex82.py` |
| `V61-020` | 39개 스킬 프론트매터, 통합 마스터 프롬프트, 1문장 UX, 40개 테스트 스위트 정합성 | `skills/*/SKILL.md`, `templates/rfp-master-prompt-v61.md`, `references/v61-contract.md` |
| `V61-021` | `SI_BUILD` 구축사업 생애주기 산출물, EVM/RTM `.xlsx` 수식 및 `PM1`~`PM8` 검증 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V61-022` | `ISP_ISMP` 컨설팅 산출물, 4대 아키텍처 GAP 분석 및 가중평가 매트릭스 `.xlsx` 수식 검증 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V61-023` | `MAINTENANCE_ITO` 유지관리 산출물, SLA 월간 자동계산 `.xlsx` 및 ITSM 대장 검증 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V61-024` | PM 경영진 보고 PPTX(`pm_report_deck.pptx`) 및 오프라인 HTML 대시보드(`pm_dashboard.html`) 검증 | `apex84_pm_deliverables.py`, `test_apex84.py` |
| `V61-025` | `project-management-deliverables` 스킬, 카탈로그(`pm-deliverables-catalog.json`) 및 마스터 프롬프트 정합성 | `skills/project-management-deliverables/SKILL.md`, `templates/pm-deliverables-master-prompt-v61.md` |

---

## 4. 12-Category / 72-Profile Design Matrix (`CAT-01` ~ `CAT-12`)
`references/design-profiles-catalog.json` (`schema: "apex-design-profiles-v61"`, `version: "6.1.0"`)은 다음 12개 카테고리에 걸쳐 `D01`~`D72` 프로파일을 제공한다.
- `CAT-01` (`D01`~`D10`): Core Consulting & Executive Strategy (기존 `D01`~`D10` 완전 보존)
- `CAT-02` (`D11`~`D16`): Public Sector, Gov-Tech & RFP Bidding
- `CAT-03` (`D17`~`D22`): Enterprise Cloud, DevTools & Infrastructure
- `CAT-04` (`D23`~`D28`): AI, Deep-Tech & Cybernetic Systems
- `CAT-05` (`D29`~`D34`): Finance, Banking, Fintech & IR
- `CAT-06` (`D35`~`D40`): Editorial, Publishing, Media & Research
- `CAT-07` (`D41`~`D46`): SaaS, Product & Workspace Design
- `CAT-08` (`D47`~`D51`): Healthcare, Bio-Pharma & Life Sciences
- `CAT-09` (`D52`~`D57`): Manufacturing, Mobility, Energy & Industrial
- `CAT-10` (`D58`~`D62`): Commerce, Retail, Brand & Agency
- `CAT-11` (`D63`~`D67`): Data Visualization, BI & Executive Dashboards
- `CAT-12` (`D68`~`D72`): Atmospheric, Tactile & Signature Art Direction

---

## 5. 10대 제안 산출물 및 3트랙 PM 산출물 연계
`apex82_proposal_deliverables_gate.py run <rfp_path> --out <out_dir>` 실행 시 아래 10대 산출물을 생성하며, `evaluate_proposal_release_gate`는 `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE`, `BLOCKED` 중 하나로만 판정한다(미확인 항목 `PASS` 금지).
1. `01_detailed_technical_proposal.pptx` (및 `.md`)
2. `02_executive_summary.md`
3. `03_bid_presentation.pptx`
4. `04_offline_motion_deck.html`
5. `05_presenter_script.md`
6. `06_requirement_traceability_matrix.csv` (및 `.json`)
7. `07_evaluation_mapping_table.csv` (및 `.json`)
8. `08_vendor_required_evidence.md` (및 `.json`)
9. `09_evaluator_predicted_qa.md` (및 `.json`)
10. `10_proposal_quality_gate_report.json` (및 `.md`)

수주 후 착수 및 수행 단계에서는 `skills/consulting-ppt-master/scripts/apex84_pm_deliverables.py` (`project-management-deliverables`)를 통해 `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` 3대 트랙 PM 산출물 패키지(`.xlsx`, `.md`, `.json`, `pm_report_deck.pptx`, `pm_dashboard.html`)를 생성하고 `PM1`~`PM8` Fail-Closed 게이트로 검증한다.
