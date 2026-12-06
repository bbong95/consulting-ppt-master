# APEX V7.1.0 NIA Public IT Engine Engineering & Acceptance Contract

- **Contract Version**: `7.1.0-nia-ec` (`Engineering Candidate`, separate from V7.0.0 `plugin.json` pinned at `"7.0.0"`)
- **Schema**: `apex-v71-nia-acceptance-register-v1`
- **Baseline Preserved**:
  - `plugin.json` and `.codex-plugin/plugin.json` pinned to `"7.0.0"`
  - Exact 7 files under `skills/consulting-ppt-master/assets/` intact (`apex/showcase.pptx`, `elite-pattern-gallery.pptx`, `elite-signature-demo.pptx`, `studio-showcase.pptx`, `d3.v3.min.js`, `d3.v7.min.js`, `three.min.js`)
  - All 42 baseline V7.0 skills preserved + 10 NIA skills = **52 total skills**
  - All 51 V7.1 regression suites preserved + `test_apex96`..`test_apex102` = **58 regression suites**
  - All 285 V7.1 acceptance IDs (`237` V7.0.0 + `A01`..`A36` + `DS01`..`DS12`) preserved + 48 NIA IDs (`NI01`..`NI48`) = **333 managed acceptance IDs**

---

## 1. NIA Engine Modules & Reference Catalogs (`apex96` .. `apex102`)

| Module | Reference Catalog | Public API & Core Responsibilities |
|---|---|---|
| `apex96_public_standard_kb.py` | `nia-standards-registry.json` | `discover_boards`, `sync_posts`, `ingest_attachment`, `index_spans`, `resolve_revision`, `evaluate_applicability`, `recover_garbled_pdf_pages`, `verify_local_standards`, `build_source_registry`. Enforces 6 lifecycle booleans (`listed`, `post_opened`, `attachment_acquired`, `full_pages_parsed`, `review_approved`, `currency_verified`) and status enum (`ACQUIRED`, `PARSED`, `VERIFIED`, `SUPERSEDED`, `HISTORICAL_REFERENCE`, `DRAFT_NOT_ENFORCED`, `BLOCKED_SOURCE_ACCESS`, `REVIEW_ONLY`). |
| `apex97_isp_ismp_methodology.py` | `nia-methodology-catalog.json` | `classify_methodology`, `build_activity_graph`, `derive_isp_deliverables`, `derive_ismp_requirements`, `audit_review`. Encodes `ISP-01`..`ISP-17` (4 phases, 17 activities), `ISMP-01`..`ISMP-20` (4 phases, 20 activities), `ISP-R01`..`ISP-R12` (with 2025.12 9th edition cloud-first & DR alignment). Rejects automatic `<20억 KRW` exemption (`CONDITIONAL_REVIEW_REQUIRED`). |
| `apex98_public_lifecycle.py` | `nia-lifecycle-processes.json` | `select_processes`, `build_raci`, `transition`, `freeze_baseline`, `impact_change`. Uses `PM.A01`..`PM.F03` namespace (36 processes, `F00` continuous track) avoiding collision with Design Profile `D01`..`D144`. Enforces immutable frozen baseline snapshots, evidence-gated transitions, and `STALE` cascade propagation across WBS, deliverables, inspection, cost, and schedule. |
| `apex99_official_form_engine.py` | `nia-official-forms-registry.json` | `import_form`, `compile_field_schema`, `render_form`, `compare_protected_layout`, `list_official_forms`. Registers `FORM-2018-01`..`FORM-2018-28` + 52 attachment metadata entries. Enforces 4 provenance modes (`CUSTOMER_LOCKED`, `OFFICIAL_NATIVE`, `RECONSTRUCTED_REFERENCE`, `INTERNAL_DRAFT`), PII detection/masking, and signature forgery guard (`[서명 필요 / HUMAN_APPROVAL_REQUIRED]`). |
| `apex100_inspection_evidence.py` | (uses `apex80`/`apex99` & SHA-256 capture store) | `derive_acceptance_criteria`, `rank_evidence`, `capture_original`, `link_findings`, `retest`. Offline deterministic No-AI inspection across 8 formats (`.hwp`, `.hwpx`, `.pdf`, `.pptx`, `.docx`, `.xlsx`, `.xlsm`, `.txt`) with source+capture SHA-256 binding, redaction log, strict denominator separation, and automatic `STALE` invalidation on source hash drift. |
| `apex101_government_cost_engine.py` | `nia-ratebooks-catalog.json` | `import_ratebook`, `compute_fp_mm_hw`, `reconcile_costs`, `compare_audit_workbook`, `compute_audit_fee`. Pure `decimal.Decimal` arithmetic, KRW statutory rounding, strict separation of cost buckets (`build_cost`, `ops_cost`, `tco`, `audit_fee`, `proposal_price`, `contract_price`), versioned ratebooks (`2024.5`, `2025.1`, `2026.1`), static Excel formula AST checks, and Excel COM parity comparison. |
| `apex102_compliance_audit.py` | `nia-compliance-controls.json` | `compile_control_catalog`, `evaluate_controls`, `build_ops_playbook`, `evaluate_public_ai_compliance`, `bind_visual_deliverables`, `verify_release`. Enforces 5 audit role tracks (`AUDIT_PROCUREMENT`, `AUDITOR_WORKSPACE`, `VENDOR_PREP`, `OWNER_INSPECTION`, `INTERNAL_QA`), LAW-01 ops/SOP/SLA playbook (`BASELINE_ONLY` when actuals absent, zero-denominator guard, KST normalization), Public AI `REG-12`/`AI-02` vs draft separation, N13 `D73`..`D138` visual binding, and `NI01`..`NI48` fail-closed release verification. |

---

## 2. Unified CLI Subcommands (`apex_cli.py`)

All 8 NIA subcommands import `apex96`..`apex102` lazily inside action handlers so `python apex_cli.py --help` and subcommand `--help` operate without pre-importing optional or not-yet-merged engines:

1. `python apex_cli.py standards {discover|sync|verify-local|status}`
2. `python apex_cli.py public-plan {classify|ismp|isp|final-review}`
3. `python apex_cli.py public-lifecycle {select|raci|freeze|change-impact}`
4. `python apex_cli.py public-form {list|render|compare}`
5. `python apex_cli.py public-audit {inspect|audit|retest}`
6. `python apex_cli.py public-cost {estimate|audit-fee|compare-xlsx|reconcile}`
7. `python apex_cli.py public-ops {playbook|sla|ai-check|visualize}`
8. `python apex_cli.py public-gate {verify|acceptance}`

---

## 3. 10 NIA Domain Skills (`skills/*/SKILL.md`)

1. `public-isp-methodology` (`apex97`, `ISP-01`..`ISP-17`, no `<20억` auto-exemption)
2. `public-ismp-methodology` (`apex97`, `ISMP-01`..`ISMP-20`, bidirectional RFP-to-ISMP trace)
3. `public-project-lifecycle` (`apex98`, `PM.A01`..`PM.F03` 36-process orchestration & RACI)
4. `official-form-registry` (`apex99`, `FORM-2018-01`..`28`, 4 provenance modes, PII/signature guard)
5. `deliverable-orchestrator` (`apex82`/`apex84`/`apex98`/`apex102`, logical deliverables vs format derivatives)
6. `inspection-evidence-engine` (`apex100`, offline deterministic 8-format No-AI capture & denominator separation)
7. `government-cost-estimator` (`apex101`, `Decimal` FP/MM/HW, bucket separation, ratebooks & Excel parity)
8. `regulatory-compliance-engine` (`apex96`/`apex102`, board discovery, 6 lifecycle booleans, LAW-01 ops/SLA, Public AI)
9. `isp-final-review-auditor` (`apex97`, `ISP-R01`..`ISP-R12` review checklist & 2025.12 cloud-first alignment)
10. `contract-change-impact-engine` (`apex98`/`apex100`, immutable baseline freeze & `STALE` cascade propagation)

---

## 4. 48 NIA Acceptance Gates (`NI01` .. `NI48`) & Negative Fixtures (`NIA-F01` .. `NIA-F16`)

### 4.1 Gate Scope Summary

- `NI01`..`NI05`: Board pagination reconciliation (`99852`, `99860`, `99953`), per-post inspection, content-addressed attachment integrity/MIME, resume/diff sync, and ZIP/XXE/symlink/path-traversal security (`NIA-F01`..`NIA-F03`).
- `NI06`..`NI11`: Local `LOC-01`..`LOC-03` SHA-256 & 221 vs 222 page reconciliation, garbled CID PDF font recovery, structure/merged-table preservation, version graph & applicability separation, and rights/law conflict blocking (`NIA-F04`..`NIA-F06`).
- `NI12`..`NI16`: `ISP-01`..`17`, `ISMP-01`..`20`, ISP/ISMP branching without `<20억` auto-exemption, `ISP-R01`..`12` with 2025.12 cloud-first revision, and application/cost condition separation.
- `NI17`..`NI22`: `PM.A01`..`PM.F03` 36-process catalog, conditional workflow & `F00` continuous track, human approval & role separation, immutable baseline freeze + `STALE` propagation, logical vs file deliverable reconciliation, and zero fabricated actuals (`NIA-F07`, `NIA-F13`).
- `NI23`..`NI25`: `FORM-2018-01`..`28` registry & current mappings, protected layout rendering, PII/signature forgery blocking (`NIA-F09`).
- `NI26`..`NI32`: Current audit law applicability, 5 audit role tracks & independent judgment separation, `AUD-05`/`06`/`09` evidence-backed checklists, `VERIFIED_CLOSED` corrective action retest, 8-format offline deterministic inspection, denominator separation, and hash-bound captures (`NIA-F12`, `NIA-F14`).
- `NI33`..`NI37`: Multi-axis cost reconciliation, strict cost bucket separation, `2024.5`/`2025.1`/`2026.1` ratebook version tracking, `>=20` normal + `>=20` boundary audit fee Excel oracle parity, and static AST + Excel recalculation checks (`NIA-F08`, `NIA-F10`, `NIA-F11`).
- `NI38`..`NI43`: LAW-01 stability controls & `REG-01`..`04` linkage, editable SOP process graphs, `BASELINE_ONLY` SLA evaluation with zero-denominator guard, preventive/incident logs, DR/backup verification gating, and Public AI `REG-12`/`AI-02` vs draft separation.
- `NI44`..`NI48`: Real `apex80`..`apex102` CLI/API execution trace, N13 `D73`..`D138` visual/formal deliverable binding (`NIA-F15`), E2E fixture chain, offline/closed-network regression without external egress, and `NI01`..`NI48` + `285` prior ID (`333` total) hash-bound release gate (`NIA-F16`).

### 4.2 Honest Engineering Candidate Status Policy

- While live NIA board acquisition, local private RFP Golden fixtures, or Windows Excel COM recalculation remain pending or blocked by host/network boundaries, affected register items MUST be recorded honestly as `PARTIAL`, `BLOCKED_EXTERNAL`, or `OPEN` with `formal_release_eligible: false`.
- Newly authored Korean prose in NIA contracts, skills, and checklists MUST contain zero decorative middle dots (`U+00B7`, `U+318D`, `U+30FB`, `U+2027`, `U+2219`, `U+FF65`), use UTF-8 without BOM, and use LF (`\n`) line endings.
