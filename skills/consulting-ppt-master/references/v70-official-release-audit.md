# APEX V7.0.0 Official Release Audit

- **Version**: `7.0.0` (Sovereign Proposal, PM & Visual Studio)
- **Preserved Baseline**: APEX V6.0.0 & V6.1.0 Official Release (`207 / 207` prior acceptance IDs: `182` V6.0.0 + `25` V6.1.0 `V61-001`..`V61-025`, `60 / 60` visual diversity 0 warnings, Windows Office COM / Hancom / Chrome `file://` 3-viewport E2E, `G1`~`G10`, customer template lock, Pretendard typography, 4 original upstream demo PPTX files intact)
- **Audit Scope**: Full 7-Pillar Verification (`apex60_selftest.py`, `apex83_design_profiles.py`, `apex82_proposal_deliverables_gate.py`, `apex84_pm_deliverables.py`, `apex85_formal_doc_engine.py`, `apex86_visual_bridge.py`, `apex87_live_office_embed.py`, `apex64_acceptance.py`, `ci/check_source.py --require-original`) + `APEX61_Technical_Audit.md` `P0-1`..`P0-6` & `P1-7`..`P1-11` closure

## Pillar A — Full 43-Suite Regression (`v70-official-selftest.json`)
- **Status**: `REGRESSION_SUITE_PASS_ONLY` (`errors: []`)
- **Suites**: **43 / 43** required and discovered test suites (`test_apex56`..`test_apex87`, `test_apex56_scene`, plus 10 baseline `test_*_v41..v55` suites)
- **Tests**: **817 / 817** passed, **0** failed, **0** skipped (executed offline post-final-edit with paid API keys stripped)
- **V7.0.0 Engine Suite Breakdown (231 tests across `apex80`..`apex87` + 586 baseline = 817)**:
  - `test_apex80` (Multi-file & `.docx` RFP, 22+ e-Gov prefixes `CNR`/`ACR`/`PSR`, eval hierarchy, multi-line overview/constraints, pre-bid inquiry): **36 / 36** PASS
  - `test_apex81` (5-format binary KB + `.meta.json`, Korean IT synonym BM25, `korean-law-node` hook, leak scanner): **34 / 34** PASS
  - `test_apex82` (Multi-file proposal package, 1:1 script, `.docx`/`.hwpx`, `11_prebid`, `12_pm_plan_annex`, Red Team `HIGH` block, post-write OOXML ZIP leak scan, `G1`..`G10` + `B1`..`B10`): **34 / 34** PASS
  - `test_apex83` (12-Category / 72-Profile Visual DNA, 8-pair WCAG 2.1 AA, CVD `Delta-E >= 15.0`, quantitative diversity thresholds, 72-profile showcase): **30 / 30** PASS
  - `test_apex84` (`PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`, zero `[PASS]` on unexecuted audits, 3-track domain workbooks, static Excel AST auditor): **31 / 31** PASS
  - `test_apex85` (Pure-Python KS X 6101 `.hwpx` + `apex58_hancom` round-trip, executive `.docx`, LibreOffice PDF, `apply_content_envelope`): **20 / 20** PASS
  - `test_apex86` (9-archetype PPTX, 13 `chrome_style` geometries, template lock, D3 v7.9.2 HTML per-slide theme & 9 motion classes, LibreOffice + Playwright QA): **23 / 23** PASS
  - `test_apex87` (Macro-free M365 `we:webextension` + `mc:AlternateContent` + PNG fallback `.pptx`/`.xlsx`, Excel `+` chunk guard, `defusedxml`, 3D stack, What-If GoalSeek, LTSC manifest): **23 / 23** PASS

## Pillar B — 12-Category / 72-Profile Visual DNA Audit (`v70-design-profiles-audit.json`)
- **Schema / Version**: `apex-design-profiles-v70` / `7.0.0`
- **Categories & Profiles**: **12 / 12** (`CAT-01`..`CAT-12`), **72 / 72** (`D01`..`D72`, `D01`..`D10` backward-compatible)
- **Accessibility & Diversity**: **0** WCAG 2.1 AA failures across 8 checked pairs per profile, **0** CVD failures (`>= 15.0`), `unique_bg_colors=72`, `unique_accent_colors=67`, `unique_chrome_styles=13`, `unique_grid_systems=8`, `unique_grid_columns=6`, `unique_elevation_styles=14`, `unique_font_pairings=13`, `duplicate_bg_accent_chrome_count=0`
- **Showcase**: Offline HTML (`72` profiles, `all_aa_passed=true`, `178,157` bytes) and editable PPTX (`13` slides, `91,079` bytes)

## Pillar C — Multi-File Full-Stack Proposal E2E (`v70-live-fullstack-e2e.json`)
- **Bundle**: 4-format RFP bundle (`01_rfp_main.pdf`, `02_rfp_security_annex.hwpx`, `03_rfp_interface_spec.docx`, `04_rfp_sla_appendix.xlsx`) -> **34** extracted requirements across **11** prefixes (`ACR`, `CNR`, `DAR`, `INR`, `INT`, `MAR`, `PER`, `PSR`, `QUR`, `SEC`, `SFR`), **7** evaluation criteria, **3** pre-bid inquiries
- **Deliverables (`30` files + `12_pm_plan_annex/`)**:
  - `01_detailed_technical_proposal.pptx` (`42` slides) & `03_bid_presentation.pptx` (`44` slides <-> `44`-slide `05_presenter_script.md` 1:1 parity): both `VISUAL_RENDER_VERIFIED`, `0` critical, `0` similarity warnings
  - `04_offline_motion_deck.html`: `PLAYWRIGHT_3VP_PASS` across `1440x900`, `1024x768`, `390x844` (D3 `7.9.2`, `0` console/page errors, `0` external requests)
  - Formal `.docx` (`5/5` passed) & `.hwpx` (`3/3` round-trip passed), `11_prebid_inquiry_sheet.{xlsx,md,json}`, `12_pm_plan_annex/` (`PLAN_BASELINE_ONLY`, `13` files), `03_bid_presentation_interactive.pptx` (`ok: true`, `macro_free: true`, `webextension_count: 2`)
  - Gates: `failed_or_unverified_gates: []`, Red Team `PASS` (`critical_count: 0`, `high_count: 0`), `overall_status: DRAFT_PENDING_VENDOR_EVIDENCE`

## Pillar D — 3-Track Baseline-Safe & Execution-Tracked PM E2E (`v70-live-fullstack-e2e.json`)
- **All 6 Runs Verified (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` x `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`)**:
  - `all_6_runs_passed: true`, `failed_or_unverified_gates: []`, **1,478** Excel formulas across 6 runs (`EXCEL_RECALC_PASS` via Excel COM / AST audit)
  - `PLAN_BASELINE_ONLY`: `actuals_provided: false`, `ev=0.0`, `ac=0.0`, `spi="BASELINE_ONLY [실적 입력 필요]"`
  - `EXECUTION_TRACKING`: real computed SPI/CPI (`SI_BUILD`: `0.318`/`1.028`, `ISP_ISMP`: `0.376`/`1.025`, `MAINTENANCE_ITO`: `0.273`/`1.017`)
  - All 6 runs: `INTERACTIVE_XLSX_VALID` (`macro_free: true`), `pptx_status: VISUAL_RENDER_VERIFIED`, `html_3vp_status: PLAYWRIGHT_3VP_PASS` (`0` external requests), `.docx` & `.hwpx` 100% passed

## Pillar E — 237-Item Acceptance Register & Source Integrity (`v70-acceptance-checklist.json`)
- **Ecosystem**: **42 / 42** skills (`39` V6.1.0 + `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed`), **4** original upstream demo PPTX files intact
- **Checklist Coverage**: **237 / 237** items resolved (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 `V70-001`..`V70-030`, `0` unresolved), bound to LF-normalized SHA-256 digests (`formal_release_eligible: true`)
- **Environment Doctor (`apex_cli.py doctor`)**: `CORE_READY` (`Python 3.13.2`, `13/13` core packages, `3/3` vendored JS, `Pretendard` 14 fonts, LibreOffice `26.2.2.2`, Playwright Chromium, Windows Excel/PowerPoint/Hancom COM available)
