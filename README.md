# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

> **Public development preview — December 2026.** The repository's main manifest is 7.0.0, with later NIA engineering-candidate code; it is not the private 7.1.1 package or a fully certified release. [Current stability work](https://github.com/bbong95/consulting-ppt-master/pull/3) | [Regression results](https://github.com/bbong95/consulting-ppt-master/actions/runs/47717889667): 58 of 59 suites passed; 1 native Windows suite remains host-blocked, 0 failed in portable scope. [Latest portable CI](https://github.com/bbong95/consulting-ppt-master/actions/runs/47721696643); stability PR #3 is merged. Historical badges below describe prior scope, not current certification.
>
> **Start here:** clone the repository, use Python 3.12, create an isolated virtual environment, install `requirements.txt`, and run `python apex_cli.py --help` and `python apex_cli.py doctor`. List the extended design catalog with `python apex_cli.py profiles list --v71`. See the [user guide](docs/USER_GUIDE.md). Native Office, Hancom, fonts and browsers require host-specific verification. No real customer documents should be submitted as public issue attachments.
>
> **Rights:** public visibility is not an open-source license. MIT is the selected license for rights-cleared original code only; project-wide and third-party rights review remain pending. See [licensing and public-package policy](docs/LICENSING.md). Do not assume redistribution rights. See [security policy](SECURITY.md).


**English** | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#complete-52-skill-ecosystem)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#24-category-144-profile-visual-dna-matrix)

> **Official Release `v7.0.0` (Pinned) + `v7.1.0-nia-ec` NIA Public IT Engine (Engineering Candidate)** — Preserves the certified `v7.0.0` baseline (`plugin.json` pinned at `"7.0.0"`, `42` baseline skills, `237/237` V7.0.0 acceptance IDs, `7` demo/JS assets) and extends it to **`52` unified skills**, **`58` regression suites** (`apex01`–`apex102`), **`333` acceptance IDs** (`237` V7.0.0 + `48` V7.1 + `48` NIA `NI01`–`NI48`), **`24`-Category / `144`-Profile Visual DNA**, and **`29` unified `apex_cli.py` subcommands** (including `8` lazy NIA Public IT subcommands).
>
> 📖 **Step-by-Step User Guides**: [English User Guide](docs/USER_GUIDE.md) | [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) | [V7.1.0 NIA Contract](skills/consulting-ppt-master/references/v71-nia-contract.md) — 5-minute quickstart, 1-sentence RFP & PM prompt recipes, Task Input Card, full `apex_cli.py` reference, `G1`–`G10` / `B1`–`B10` / `PM1`–`PM8` / `NI01`–`NI48` gates & FAQ.

---

## What's New in V7.1.0-NIA (`apex88`–`apex102`)

1. **NIA Public Standards KB & Local Verification (`apex96_public_standard_kb.py`, `apex_cli.py standards`)**:
   - Polite discovery & sync for NIA boards (`99852`, `99860`, `99953`), content-addressed attachment ingestion, garbled CID PDF recovery, `LOC-01`–`LOC-03` SHA-256 verification, 6 strict lifecycle booleans (`listed`, `post_opened`, `attachment_acquired`, `full_pages_parsed`, `review_approved`, `currency_verified`), and 8 status enums.
2. **ISP/ISMP Methodology & 2025.12 Final Review (`apex97_isp_ismp_methodology.py`, `apex_cli.py public-plan`)**:
   - Encodes `ISP-01`–`ISP-17` (4 phases), `ISMP-01`–`ISMP-20` (4 phases), and `ISP-R01`–`ISP-R12` (with 2025.12 9th edition cloud-first & DR alignment). Rejects automatic `<20억 KRW` ISP exemptions (`CONDITIONAL_REVIEW_REQUIRED`).
3. **36-Process e-Gov Lifecycle & Immutable Change Impact (`apex98_public_lifecycle.py`, `apex_cli.py public-lifecycle`)**:
   - Registers `PM.A01`–`PM.F03` (`F00` continuous track, zero `D01`–`D144` collision), stakeholder RACI, evidence-gated transitions, immutable frozen baseline snapshots, and `STALE` cascade propagation across WBS, deliverables, inspection, cost, and schedule.
4. **28 Official Forms & Offline 8-Format Inspection Evidence (`apex99_official_form_engine.py`, `apex100_inspection_evidence.py`, `public-form`, `public-audit`)**:
   - Registers `FORM-2018-01`–`FORM-2018-28` + 52 attachments across 4 provenance modes (`CUSTOMER_LOCKED`, `OFFICIAL_NATIVE`, `RECONSTRUCTED_REFERENCE`, `INTERNAL_DRAFT`) with PII masking and `[서명 필요 / HUMAN_APPROVAL_REQUIRED]` forgery guards.
   - Offline deterministic No-AI inspection across 8 formats (`.hwp`, `.hwpx`, `.pdf`, `.pptx`, `.docx`, `.xlsx`, `.xlsm`, `.txt`) with SHA-256 source/capture binding, strict denominator separation, and automatic `STALE` retesting.
5. **Pure `Decimal` Cost, Audit Fee & Excel Oracle Parity (`apex101_government_cost_engine.py`, `apex_cli.py public-cost`)**:
   - Pure `decimal.Decimal` arithmetic with KRW statutory rounding, strict separation of `build_cost`, `ops_cost`, `tco`, `audit_fee`, `proposal_price`, and `contract_price`, versioned ratebooks (`2024.5`, `2025.1`, `2026.1`), static Excel AST checks, and Excel COM parity comparison.
6. **5-Track Audit, LAW-01 Ops/SLA, Public AI, N13 Visuals & Release Gate (`apex102_compliance_audit.py`, `public-audit`, `public-ops`, `public-gate`)**:
   - Enforces 5 audit role tracks (`AUDIT_PROCUREMENT`, `AUDITOR_WORKSPACE`, `VENDOR_PREP`, `OWNER_INSPECTION`, `INTERNAL_QA`), LAW-01 ops/SOP/SLA playbooks (`BASELINE_ONLY` when actuals absent), Public AI `REG-12`/`AI-02` vs draft separation, N13 `D73`–`D138` visual binding, and `NI01`–`NI48` fail-closed verification.
7. **V7.1 Core Forensics, Security, 144 Visual DNA, M01–M32 Motion & Excel AST (`apex88`–`apex95`)**:
   - Adds `forensic`, `runtime`, `release`, `motion`, and `critic` CLI commands alongside 24-category / 144-profile Visual DNA (`design-profiles-catalog-v71.json`) and M01–M32 semantic motion.

---

## What's New in V7.0.0 (Preserved Certified Baseline)

1. **Multi-File RFP-to-Proposal Integrated Engine (`apex80`, `apex81`, `apex82`)**:
   - **Multi-File & `.docx` RFP Bundle (`analyze_rfp_bundle`)**: Parses `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md`, and `.txt` together, merges multi-page PDF tables, emits `ocr_required` warnings for scanned PDFs, and flags `cross_doc_conflicts`.
   - **22+ e-Gov Prefixes, Eval Hierarchy & Volume/Time Limits (`P0-1`–`P0-3`)**: Detects `CNR`/`ACR`/`PSR` and 22+ prefixes with summary/detail `requirement_reconciliation` and `mandatory` branching; blocks evaluation table bleed with merged parent/child hierarchy, `is_subtotal` deduplication, and `raw_score`/`converted_weight` reconciliation; enforces `max_pages` and `max_presentation_minutes` / `max_qa_minutes`.
   - **Pre-Bid Inquiry Sheet & 5-Format Binary KB**: Auto-generates `11_prebid_inquiry_sheet.{xlsx,md,json}`; indexes `.pdf`, `.hwp`/`.hwpx`, `.docx`, `.xlsx`/`.xlsm`, `.pptx` + `.meta.json` sidecars with Korean IT synonym BM25 search and `ExternalReferenceRegistry.attach_law_verification` (`korean-law-node` hook).
   - **1:1 Slide-Synced Script, PM Annex & Fail-Closed Gates (`B1`–`B10` + `G1`–`G10`)**: Syncs `05_presenter_script` 1:1 with every slide of `03_bid_presentation.pptx`, attaches `12_pm_plan_annex/` (`PLAN_BASELINE_ONLY`), enforces Red Team `CRITICAL` AND `HIGH` blocking (`G9`), cross-checks `G4` numeric anchors, runs post-write OOXML ZIP leak scans across `.pptx`/`.docx`/`.hwpx`/`.xlsx` parts (`G10`), and binds SHA-256 hashes only after passing.
2. **12-Category / 72-Profile True Visual DNA (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`apex-design-profiles-v70`) equips all 72 profiles (`CAT-01`..`CAT-12`, `D01`..`D72`) with `visual_dna` (`72` unique backgrounds, `67` unique accents, `13` `chrome_style` geometries, `8` `grid_system` layouts, `6` `grid_columns`, `14` `elevation` styles, `13` Pretendard-based font pairings, `0` duplicates).
   - Verifies **8 color contrast pairs** per profile at WCAG 2.1 AA >= 4.5:1 (including `accent_on_bg`, `accent_on_surface`, `on_accent`, `on_highlight`), **CVD separation (`Delta-E >= 15.0`)**, and interactive 72-profile HTML/PPTX showcases + `studio_theme.load_profile_palette`.
3. **Formal Document Publisher (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - Generates pure-Python **KS X 6101 OWPML `.hwpx`** (round-trip verified via `apex58_hancom.extract`), executive **`.docx`** (`python-docx`, Pretendard across all 4 font slots, WCAG-safe accent tables, `PAGE`/`NUMPAGES`), honest-status LibreOffice **`.pdf`** (`RENDERED` / `LIBREOFFICE_UNAVAILABLE` / `RENDER_FAILED`), and LLM **`apply_content_envelope`** slot merging with zero middle dots and `[제안사 확인 필요]` enforcement.
4. **9-Archetype Visual Render Bridge (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - Renders 9 native OOXML slide archetypes across `13` `chrome_style` geometries with auto-pagination (zero text truncation) and Customer Template Lock (`--template`).
   - Compiles vendored **D3 `7.9.2`** offline HTML (`connect-src 'none'`) with per-slide dynamic `palette`/`visual_dna` CSS variables and 9 archetype motion classes (`motion-*`), verified via LibreOffice PDF + `apex56_visual_qa` + Hamming diversity and Playwright 3-viewport QA (`1440x900`, `1024x768`, `390x844`). Reports `render_qa.status = "UNVERIFIED"` honestly if `--render-qa` is omitted.
5. **3-Track Baseline-Safe PM Deliverables & Static Excel AST (`apex84_pm_deliverables.py`)**:
   - Separates `PLAN_BASELINE_ONLY` (default: `ev=0.0`, `ac=0.0`, `spi="BASELINE_ONLY [실적 입력 필요]"`, `[PENDING_AUDIT]` with zero hardcoded `[PASS]`) from `EXECUTION_TRACKING` (`--actuals` required).
   - Emits `.docx`/`.hwpx`/formula `.xlsx` across `SI_BUILD` (ICD/ERD, migration/cutover runbook, monthly MM), `ISP_ISMP` (SW FP + 5Y TCO/ROI), and `MAINTENANCE_ITO` (EOSL/capacity, MTBF/MTTR), audited by a static Excel formula AST checker (`_EXCEL_FUNC_WHITELIST`, out-of-range ref block, `/0` & unguarded denominator block) and `--excel-recalc` (Excel COM / LibreOffice).
6. **Opt-In Macro-Free Live Interactive Office Embed (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - Embeds macro-free M365 `we:webextension` (`fa000000210`, `sdxcatalog`) + `mc:AlternateContent` + HiDPI PNG `mc:Fallback` into `.pptx` and `.xlsx` (`0` `vbaProject.bin`, `0` `<iframe>`, `0` external URLs, Excel `+ > 8000` char chunk guard in `veryHidden` `xlhtml_data`, `defusedxml` verified).
   - Includes 3D Paper-Stack & What-If GoalSeek widgets, Shadow DOM standalone HTML deck, and LTSC opt-in manifest compatibility (`MACRO_OPT_IN_EXTERNAL_ONLY`) with clean MIT attribution for `Krocean/PPHTML-BD`, `Krocean/XLHTML-BD`, and `Krocean/ppt-html-examples` in [external-reference-register.md](skills/consulting-ppt-master/references/external-reference-register.md).
7. **Unified 16-Subcommand CLI & Environment `doctor` (`apex_cli.py`)**:
   - Adds `doc`, `visual`, `live-office`, and `doctor` (preflight check for Python, core packages, vendored JS, Pretendard, LibreOffice, Playwright Chromium, and Windows Office/Hancom COM).

---

## Architecture & End-to-End Pipeline

```mermaid
flowchart LR
    A["Multi-File RFP Bundle (.pdf/.hwpx/.docx/.xlsx) + 5-Format KB"] --> B["RFP Forensics & Pre-Bid Sheet (apex80/81/88) + NIA Standards KB (apex96)"]
    B --> C["24-Cat / 144-Profile Visual DNA (apex83/91) & 52 Skills"]
    C --> D["9-Archetype PPTX + M01-M32 Motion (apex86/90/92) & Formal .docx/.hwpx (apex85/99)"]
    D --> E["Proposal + 1:1 Script (apex82) & 3-Track PM / 36-Process Lifecycle (apex84/97/98)"]
    E --> F["Opt-In Macro-Free M365 Embed (apex87) & Decimal Audit Cost Oracle (apex101)"]
    E --> G["Fail-Closed Gates: G1-G10 + B1-B10 + PM1-PM8 + NI01-NI48 + OOXML ZIP Scan"]
    F --> G
    G --> H["Verified Deliverables + 333 Managed Acceptance IDs + SBOM"]
```

---

## Official V7.0.0 Certification Summary

| Pillar | Scope & Verified Outcome | Evidence |
|---|---|---|
| **Pillar A — 43-Suite Regression** (`apex60_selftest.py`) | **`43 / 43` suites, `817 / 817` tests PASS** (`0` failures, `0` skips; `586` V6.0.0 baseline + `231` across `test_apex80` 36, `test_apex81` 34, `test_apex82` 34, `test_apex83` 30, `test_apex84` 31, `test_apex85` 20, `test_apex86` 23, `test_apex87` 23) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — 12-Cat / 72-Profile Visual DNA** (`apex83_design_profiles.py`) | **`12 / 12` categories, `72 / 72` profiles**: `72` unique BGs, `67` unique accents, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` font pairings, `0` duplicates, `0` 8-pair WCAG AA failures, `0` CVD failures; HTML (`178,157` bytes) & 13-slide PPTX (`91,079` bytes) showcases | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — Multi-File Proposal Full-Stack E2E** (`apex82` / `apex85` / `apex86` / `apex87`) | **4-format bundle** (`.pdf`+`.hwpx`+`.docx`+`.xlsx`), `34` reqs/`11` prefixes, `7` eval criteria, `3` pre-bid inquiries, `30` files + `12_pm_plan_annex/` (`13` files), `01_detailed` (`42` slides) & `03_bid` (`44` slides <-> `44`-slide script) `VISUAL_RENDER_VERIFIED`, D3 `7.9.2` HTML `PLAYWRIGHT_3VP_PASS` (`0` external requests), `.docx` `5/5`, `.hwpx` `3/3`, interactive PPTX (`macro_free: true`), Red Team `critical: 0 / high: 0`, `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — 3-Track PM Full-Stack E2E** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` x `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`), **`1,478` Excel formulas** (`EXCEL_RECALC_PASS` on all 6), `INTERACTIVE_XLSX_VALID` (`macro_free: true`), `VISUAL_RENDER_VERIFIED` PPTX, `PLAYWRIGHT_3VP_PASS` HTML (`0` external requests), `.docx` & `.hwpx` 100% PASS | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — Preserved V6.0.0 Baseline & Doctor** (`apex76` / `apex79` / `apex_cli.py`) | **60-Slide Diversity** `PASS_ZERO_SIMILARITY` (`min_distance = 11`) + **Golden E2E** `FULL_LIVE_E2E_PASS` + **Doctor** `CORE_READY` (`Python 3.13.2`, `14` Pretendard fonts, LibreOffice `26.2.2.2`, Playwright Chromium, Windows Excel/PowerPoint/Hancom COM) + 4 original demo PPTXs intact | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — 237-Item Acceptance Register** (`apex64_acceptance.py`) | **`237 / 237` resolved** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 `V70-001`..`V70-030`; `VERIFIED_SCOPE: 221`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, schema `apex-v7-acceptance-register-v1`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### V7.1.0 + NIA Integrated Verification Summary

| Pillar | Scope & Verified Outcome | Evidence |
|---|---|---|
| **58-Suite Regression** (`apex60_selftest.py`) | **`58 / 58` suites, `904 / 904` tests PASS** (`0` failures, `0` skips across `apex01`–`apex102`; GitHub Actions Linux CI runs `40` self-contained suites) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **24-Cat / 144-Profile Visual DNA Atlas** (`apex83` / `apex91` / `apex92`) | **`24 / 24` categories, `144 / 144` profiles (`D01`–`D144`)**, `432` profile source bindings (`design-sources/`), `M01`–`M32` semantic motion recipes & CLI `--v71` / `--all` atlas | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **NIA Standards, Cost Oracle & 52 Skills** (`apex96`–`apex102`) | **`52` skills** (`42` V7.0 + `10` NIA), **`333` acceptance IDs** (`237` V7.0 + `48` V7.1 + `48` `NI01`–`NI48`), `29` CLI subcommands (`27` NIA actions), **`0/120` Excel COM oracle mismatches** vs official NIA `AUD-01`–`03` XLSX (`max_abs_diff_krw = 0`), `235` + `108` live NIA board posts indexed | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="24-category-144-profile-visual-dna-matrix"></a>

## 24-Category / 144-Profile Visual DNA Matrix (`D01`–`D144`)

All **72 baseline profiles (`CAT-01`–`CAT-12`, `D01`–`D72`)** in [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) and all **72 extended NIA / domain profiles (`CAT-13`–`CAT-24`, `D73`–`D144`)** in [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) (144 total, `432` individual source bindings) enforce WCAG 2.1 AA contrast (`>= 4.5:1`), CVD separation, unique `visual_dna` tokens, and CLI access via `python apex_cli.py profiles categories --v71` and `python apex_cli.py profiles list --v71`.

| Category ID | Topic Category | Profile Range | Count | Primary Use Cases |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Boardroom proposals, ISP consulting, governance (`elite-design-profiles.json` compatible) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Public RFP bidding, compliance matrices, digital government, defense, smart cities |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Cloud-native architecture, DevOps platforms, developer tooling, distributed infra |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Foundation models, GPU compute clusters, agentic AI workflows, autonomous systems |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Payments, institutional banking, digital assets, cross-border settlement, investor relations |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Research monographs, investigative briefs, academic journals, Swiss typographic grids |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B SaaS products, collaborative workspaces, telemetry analytics, command UIs |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Clinical trials, pharmaceutical R&D, hospital EMR platforms, genomics, patient care |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automotive engineering, aerospace telemetry, smart factories, clean energy ESG, fabs |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Consumer platforms, hospitality brands, creative agencies, luxury retail, brand media |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Real-time OLAP dashboards, BI reporting, observability ops, visual data explainers |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | High-impact signature covers, dark glass, tactile skeuomorphic controls, keynotes |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | NIA ISP/ISMP masterplans, As-Is/To-Be roadmaps, cloud-first & budget planning |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | National disaster response, active-active DR topology, RTO/RPO resilience drills |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | Zero-trust architecture, ISMS-P/PIPA privacy controls, SOC threat telemetry |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | Data mesh/lineage, metadata quality catalogs, public open-data ecosystems |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | e-Gov statutory audits, procurement rules, public AI compliance & policy briefs |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | EdTech platforms, university research grants, scientific methodology decks |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | Public welfare networks, regional digital health, accessible senior care UI |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | Smart grid telemetry, ESG decarbonization, SCADA & environmental monitoring |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | Public budget allocation, FP/MM/audit-fee TCO analysis, investment cases |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | Citizen journey blueprints, digital service redesign, UX benchmark studies |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | 36-process e-Gov PMO war-rooms, SLA/EVM control towers, audit findings tracking |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | Documentary keynotes, architectural monochrome, WebGL cosmos & kinetic manifestos |

---

## Detailed Installation Guide

### Prerequisites

- **Python**: `3.10`–`3.13` (GitHub Actions CI runs `25` suites + `doctor` + `profiles validate` + `pm catalog` on Python `3.12`)
- **Git**: Any recent version with `.gitattributes` LF support enabled
- **Browser Engine**: Playwright Chromium (`python -m playwright install chromium`) for `file://` interactive QA across `1440x900`, `1024x768`, and `390x844`
- **Optional Fonts**: All 14 static weights (`100, 300, 400, 500, 600, 700, 900`) of **Pretendard** & **Pretendard JP** (`APEX_PRETENDARD_DIR`)
- **Optional Render & Office Backends**: LibreOffice (`soffice`/`libreoffice`), Windows Microsoft PowerPoint & Excel (`pywin32` COM) + Hancom Office 2024, OpenAI / Gemini API keys or OAuth Codex CLI (`--vision-provider codex-cli`)

### Method 1 — Git Clone + Local CLI (Recommended for Developers)

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# Verify repository integrity, 52 skills, 144 Visual DNA sources, 237/285/333 registers, and environment readiness
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py doctor
python apex_cli.py --help
```

**macOS / Linux (Bash):**

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master

python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

python ci/check_source.py --require-original
python apex_cli.py doctor
python apex_cli.py --help
```

### Method 2 — Official Release ZIP (`v7.0.0`)

1. Download `consulting-ppt-master-v7.0.0-official.zip` from [GitHub Releases (`v7.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0).
2. Extract the archive, install dependencies, and verify integrity:

```bash
unzip consulting-ppt-master-v7.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
python apex_cli.py doctor
```

### Method 3 — Unified Global Multi-LLM Skills Setup (`~/.agents/skills/` SSOT)

Install all **52 skills** once into `~/.agents/skills/` and link every AI coding assistant on your workstation:

| Host / Agent | Integration Entry in Repo | Global Skills Target |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + host `image-generator` | `~/.agents/skills/` (direct SSOT) |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell) Global SSOT Installation:**

```powershell
$ssot = Join-Path $HOME ".agents\skills"
New-Item -ItemType Directory -Force -Path $ssot | Out-Null

Get-ChildItem ".\skills" -Directory | ForEach-Object {
    $dest = Join-Path $ssot $_.Name
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    Copy-Item $_.FullName $dest -Recurse -Force
}

$targets = @(
    (Join-Path $HOME ".claude\skills"),
    (Join-Path $HOME ".codex\skills"),
    (Join-Path $HOME ".gemini\skills"),
    (Join-Path $HOME ".cursor\skills"),
    (Join-Path $HOME ".codeium\windsurf\skills")
)
foreach ($t in $targets) {
    $parent = Split-Path $t -Parent
    New-Item -ItemType Directory -Force -Path $parent | Out-Null
    if (-not (Test-Path $t)) {
        New-Item -ItemType Junction -Path $t -Target $ssot | Out-Null
    }
}
```

**macOS / Linux (Bash) Global SSOT Installation:**

```bash
SSOT="$HOME/.agents/skills"
mkdir -p "$SSOT"
cp -R skills/* "$SSOT/"

for target in \
  "$HOME/.claude/skills" \
  "$HOME/.codex/skills" \
  "$HOME/.gemini/skills" \
  "$HOME/.cursor/skills" \
  "$HOME/.codeium/windsurf/skills"; do
  mkdir -p "$(dirname "$target")"
  ln -sfn "$SSOT" "$target"
done
```

---

## Verified CLI & Practical Usage Examples

### Example 1 — Multi-File RFP-to-Proposal Package (`proposal`)

```bash
# Initialize & audit 13-folder 5-format PROPOSAL_KNOWLEDGE_BASE (gitignored)
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE

# Multi-file RFP bundle -> formal .docx/.hwpx, 9-archetype PPTX, D3 v7.9.2 HTML, 1:1 script, prebid .xlsx, PM annex, interactive PPTX & render QA
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --rfp ./sla.xlsx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx
```

### Example 2 — 24-Category / 144-Profile Visual DNA Matrix (`profiles`)

```bash
python apex_cli.py profiles categories --v71
python apex_cli.py profiles list --v71
python apex_cli.py profiles list --v71 --category CAT-13
python apex_cli.py profiles recommend public_cloud --v71 --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --v71 --rfp-title "Public Cloud DR Migration"
python apex_cli.py profiles validate
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py profiles export-design-md D73 --v71 --output DESIGN.md
```

### Example 3 — 3-Track Baseline-Safe & Execution-Tracked PM Deliverables (`pm`)

```bash
python apex_cli.py pm catalog

# Baseline-safe planning mode (default PLAN_BASELINE_ONLY: zero fabricated SPI/CPI/progress)
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.hwpx --excel-recalc --render-qa --interactive-office
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp --excel-recalc --render-qa
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito --excel-recalc --render-qa

# Execution tracking mode (requires real --actuals JSON)
python apex_cli.py pm run --type SI_BUILD --mode EXECUTION_TRACKING --actuals ./actuals.json --out ./out_pm_si_exec
python apex_cli.py pm validate ./out_pm_si
```

### Example 4 — Formal Docs, Visual Render Bridge, Live Office Embed & Doctor (`doc`, `visual`, `live-office`, `doctor`)

```bash
# Environment preflight diagnostic
python apex_cli.py doctor

# Pure-Python KS X 6101 .hwpx, executive .docx & LibreOffice PDF
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py doc validate-hwpx ./out_doc/formal_report.hwpx
python apex_cli.py doc validate-docx ./out_doc/formal_report.docx

# 9-archetype PPTX, D3 v7.9.2 HTML & LibreOffice + Playwright 3-viewport QA
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx --deck-title "Executive Deck"
python apex_cli.py visual audit-pptx ./out_visual.pptx --out-dir ./out_visual_qa
python apex_cli.py visual build-html ./payload.json --out-html ./out_visual.html --mode proposal
python apex_cli.py visual verify-html ./out_visual.html --out-dir ./out_vp_qa

# Opt-in macro-free M365 WebExtension embed & LTSC manifest
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
python apex_cli.py live-office embed-pptx --spec ./deck_spec.json --out-pptx ./out_interactive.pptx
python apex_cli.py live-office embed-xlsx --base-xlsx ./model.xlsx --widget-html ./out_live/whatif_goalseek.html --out-xlsx ./out_interactive.xlsx
python apex_cli.py live-office validate --path ./out_interactive.pptx
python apex_cli.py live-office emit-ltsc-job --slides-dir ./html_slides --out-dir ./ltsc_out --mode pphtml
```

### Example 5 — Integrity, Acceptance (`237` / `285` / `333`) & 58-Suite Regression Verification

```bash
# Pure-stdlib SHA-256 registers (237 + 285 + 333) + 52-skill + 72-Visual-DNA-profile + 4 demo PPTX check
python ci/check_source.py --require-original

# Full 237-item V7.0.0 acceptance register validation
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json

# NIA 333-item V7.1.0-nia-ec acceptance register validation
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json

# Run all 58 registered regression suites (apex01..apex102)
python apex_cli.py selftest --out .verify/selftest
```

### Example 6 — NIA Public IT CLI Workflows (`standards`, `public-plan`, `public-lifecycle`, `public-form`, `public-audit`, `public-cost`, `public-ops`, `public-gate`)

```bash
python apex_cli.py standards discover --board 99852 --board 99860
python apex_cli.py public-plan classify --project ./project.json
python apex_cli.py public-lifecycle select --project-type SI_BUILD
python apex_cli.py public-form list
python apex_cli.py public-audit inspect --rfp ./rfp_criteria.json --candidates ./out/report.docx
python apex_cli.py public-cost audit-fee --project-cost 1500000000 --ratebook-version 2026.1
python apex_cli.py public-ops playbook --system ./system.json --sla-contract ./sla.json
python apex_cli.py public-gate verify --run-dir ./out_nia
```

### Example 7 — Natural-Language AI Agent Prompts (1-Sentence UX Ready)

1. **1-Sentence Multi-File RFP-to-Proposal Package**:
   > *"`@consulting-ppt-master` Analyze the attached multi-file RFP bundle and build a complete V7.0.0 bid proposal package (`.docx`/`.hwpx`, 9-archetype PPTX, D3 v7.9.2 HTML, 1:1 script, pre-bid `.xlsx`, PM annex) with Red Team and `B1`–`B10` / `G1`–`G10` gate verification."*
2. **1-Sentence Baseline-Safe 3-Track PM Deliverables**:
   > *"`@project-management-deliverables` Generate the baseline-safe PM deliverables package (`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`) with audited Excel formulas, submission `.docx`/`.hwpx`, Pretendard PPTX, offline HTML dashboard, and `PM1`–`PM8` verification."*
3. **Visual DNA Pairing + Locked Template + Opt-In Interactive Embed**:
   > *"Use `design-profile-director` (`CAT-02`/`CAT-03` Visual DNA), `visual-render-bridge`, and `live-office-interactive-embed` on locked `corp-template.pptx` to build a WCAG AA deck with macro-free M365 WebExtension widgets and LibreOffice/Playwright QA."*

---

<a id="complete-52-skill-ecosystem"></a>

## Complete 52-Skill Ecosystem (42 Baseline + 10 NIA Domain Skills)

| Category | Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Core** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP Proposal, KB, Design Profiles, PM, Formal Docs, Visual Bridge & Live Office (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **NIA Public IT Standards, Methodology, Lifecycle, Forms, Inspection, Cost & Compliance (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **Narrative & Copywriting** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visual Systems** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographics, Diagrams & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web Runtime & Dual Render** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Production & Release QA Gates** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(Total: `3 + 7 + 10 + 3 + 9 + 8 + 6 + 6 = 52` verified skills under `skills/`.)*

---

## Core V6.0.0–V7.0.0 Engine Modules (`skills/consulting-ppt-master/scripts/`)

| Module | Primary Responsibility |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel workbook/chart binding, Pretendard OOXML font injection, `chart1.xml` parity |
| `apex75_consulting_intel.py` | Deep consulting source intelligence (RFP, PDF, XLSX, HWP/HWPX) + Hancom Office 2024 checks |
| `apex76_layout_diversity.py` | Constraint solver, autonomous overlap/overflow repair & 60-slide zero-similarity verification |
| `apex77_runtime_v6.py` | Standalone `file://` HTML runtime compiler & 3-viewport Playwright QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | 14-weight Pretendard typography metric engine + Windows PowerPoint/Excel 16.0 COM automation |
| `apex79_live_ai_orchestrator.py` | DAG orchestrator, cross-provider Vision Critic, CycloneDX 1.5 SBOM, fuzzing, egress policy & hash-chained ledger |
| `apex80_rfp_proposal_intel.py` | Multi-file & `.docx` RFP bundle parser, scanned PDF warning, 22+ prefixes (`CNR`/`ACR`/`PSR` etc.), eval hierarchy reconciliation, volume/time guards & pre-bid `.xlsx` |
| `apex81_proposal_kb_builder.py` | 13-folder `PROPOSAL_KNOWLEDGE_BASE/`, 5-format binary extraction + `.meta.json`, Korean IT synonym BM25, `korean-law-node` hook & `scan_public_repo_leak` |
| `apex82_proposal_deliverables_gate.py` | Proposal orchestrator: `--content-json`, 1:1 speaker script, `11_prebid_inquiry_sheet`, `12_pm_plan_annex/`, `--render-qa`, `--interactive-office`, Red Team `HIGH` block, post-write OOXML ZIP leak scan & `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | 12-category / 72-profile True Visual DNA (`design-profiles-catalog.json`), 8-pair WCAG AA + CVD `Delta-E >= 15.0`, quantitative diversity gates & HTML/PPTX showcases |
| `apex84_pm_deliverables.py` | 3-track PM engine (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`): `PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`, `[PENDING_AUDIT]`, `.docx`/`.hwpx`/formula `.xlsx`, static Excel AST auditor & `PM1`–`PM8` |
| `apex85_formal_doc_engine.py` | Formal publisher: pure-Python KS X 6101 `.hwpx` (+ `apex58_hancom` round-trip), executive `.docx`, honest LibreOffice `.pdf` & `apply_content_envelope` |
| `apex86_visual_bridge.py` | 9-archetype PPTX (`13` `chrome_style` geometries, auto-pagination, `--template` lock), D3 `7.9.2` HTML (per-slide palette & 9 motion classes) & LibreOffice/Playwright QA |
| `apex87_live_office_embed.py` | Opt-in macro-free M365 `we:webextension` (`fa000000210`) + `mc:AlternateContent` + PNG fallback for `.pptx`/`.xlsx`, 3D Stack & GoalSeek widgets, LTSC manifests (MIT attribution for `Krocean/*`) |
| `apex88_source_forensics.py` – `apex95_runtime_adapters.py` | V7.1 RFP source forensics (`apex88`), fail-closed ZIP/security evidence gate (`apex89`), SceneIR (`apex90`), 144-profile Visual Atlas (`apex91`), M01–M32 semantic motion (`apex92`), render critic (`apex93`), real Excel formula AST & COM/LO recalc (`apex94`), host runtime adapters (`apex95`) |
| `apex96_public_standard_kb.py` | NIA board discovery & sync (`99852`, `99860`, `99953`), 6 lifecycle booleans, 8 status enums, `LOC-01`–`LOC-03` verification & garbled CID PDF recovery (`nia-standards-registry.json`) |
| `apex97_isp_ismp_methodology.py` | `ISP-01`–`17`, `ISMP-01`–`20`, `ISP-R01`–`12` (2025.12 9th ed. cloud-first & DR alignment), zero `<20억` auto-exemption (`nia-methodology-catalog.json`) |
| `apex98_public_lifecycle.py` | `PM.A01`–`PM.F03` 36-process e-Gov catalog (`F00` continuous track), stakeholder RACI, immutable frozen baseline & `STALE` cascade propagation (`nia-lifecycle-processes.json`) |
| `apex99_official_form_engine.py` | `FORM-2018-01`–`28` + 52 attachments, 4 provenance modes, PII masking, `[서명 필요 / HUMAN_APPROVAL_REQUIRED]` forgery guard & layout fidelity comparison (`nia-official-forms-registry.json`) |
| `apex100_inspection_evidence.py` | Offline deterministic No-AI 8-format (`.hwp`/`.hwpx`/`.pdf`/`.pptx`/`.docx`/`.xlsx`/`.xlsm`/`.txt`) inspection, SHA-256 capture binding, strict denominator separation & `STALE` retest |
| `apex101_government_cost_engine.py` | Pure `Decimal` FP/MM/HW and audit fee estimation, strict cost bucket separation, `2024.5`/`2025.1`/`2026.1` ratebooks, AST checks & Excel COM parity (`nia-ratebooks-catalog.json`) |
| `apex102_compliance_audit.py` | 5 audit role tracks, LAW-01 ops/SOP/SLA (`BASELINE_ONLY`), Public AI `REG-12`/`AI-02` vs draft separation, N13 `D73`–`D138` visual binding & `NI01`–`NI48` release gate (`nia-compliance-controls.json`) |

---

## Troubleshooting & Further Documentation

- **Pre-flight Environment Check**: Run `python apex_cli.py doctor` to inspect Python, 13 core packages, vendored JS, Pretendard fonts, LibreOffice, Playwright Chromium, and Windows Office/Hancom COM availability.
- **SHA-256 mismatch on Windows checkouts**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .` if local CRLF conversions occurred.
- **PDF & Excel dependencies**: `requirements.txt` pins conservative bounds (`PyMuPDF>=1.24,<2.0`, `openpyxl>=3.1.2,<4.0`, `python-docx`, `defusedxml`) verified with `pip check`.
- **Private Proposal KB Protection**: `PROPOSAL_KNOWLEDGE_BASE/` is listed in `.gitignore`, audited by `apex_cli.py proposal kb-audit`, and scanned post-write inside OOXML ZIP parts by `G10`.
- **Documentation**: [User Guide (EN)](docs/USER_GUIDE.md) | [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) | [V7.0.0 Contract](skills/consulting-ppt-master/references/v70-contract.md) | [V7.1.0-NIA Contract](skills/consulting-ppt-master/references/v71-nia-contract.md) | [V7.1.0-NIA 333-ID Register](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) | [V7.0.0 Release Audit](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [External Reference Register](skills/consulting-ppt-master/references/external-reference-register.md) | [docs/INSTALL.md](docs/INSTALL.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Official `v7.0.0` Release](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
