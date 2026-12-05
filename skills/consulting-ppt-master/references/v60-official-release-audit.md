# APEX V6.0.0 Official Release Audit

- **Version**: `6.0.0` (Formal Release Candidate Promoted to Official V6.0.0)
- **Audit Scope**: Full 4-Pillar Verification (`apex60_selftest.py`, `apex76_layout_diversity.audit_60_pattern_diversity`, `apex79_live_e2e.py`, `apex64_acceptance.py`)

## Pillar A — Full Regression Suite (`v60-official-selftest.json`)
- **Status**: `REGRESSION_SUITE_PASS_ONLY` (`errors: []`)
- **Suites**: **35 / 35** required & discovered test suites (`test_apex56`..`test_apex79`, `test_apex56_scene`, plus 10 baseline `test_*_v41..v55` suites)
- **Tests**: **586 / 586** passed, **0** failed, **0** skipped (executed with API keys stripped from test env)

## Pillar B — 60-Slide Visual Diversity Audit (`v60-60slide-diversity.json`)
- **Status**: `PASS_ZERO_SIMILARITY`
- **Pages Rendered**: **60 / 60** (`P01..P60` via LibreOffice PDF + `apex56_visual_qa.scan`)
- **Pairwise Check**: **1,770** pairs checked at Hamming threshold `<= 8` (unchanged); `min_distance: 11`
- **Similarity Warnings**: **0 / 60** (all 7 open `VIS-*` pairs resolved cleanly)
- **Critical / Text Errors / Other Warnings**: `[]` / `[]` / `[]`

## Pillar C — Real Live Golden Sample E2E (`v60-official-live-e2e.json`, `v60-sbom.json`)
- **Status**: `FULL_LIVE_E2E_PASS` (`final_state: RELEASE_APPROVED`)
- **Golden Project**: 공공 클라우드 DR 전환 및 ISP 마스터플랜 (`rfp_public_cloud_dr.md`, `dr_budget_metrics.xlsx`, `dr_plan_sample.hwpx`)
- **Generated Hero Images (G7)**: 2 signed 1376x768 host AI images (`google-antigravity-host` / `antigravity-host-image-generator`, SHA-256 & dHash dedup verified, zero synthetic fixtures)
- **Cross-Provider Vision Critic (G9)**: `openai-codex-cli` (`OpenAI GPT-6`, `request_id: 01a246d6-635c-7c13-b103-f9c58a0912bd`) independently audited all 5 rendered PNGs (`decision: APPROVE`, 0 blocker defects)
- **Windows Office COM (G4/G5/G9)**:
  - PowerPoint `16.0` COM: `PASS` (3 animations verified via `TimeLine.MainSequence`, master/locked invariants preserved, PDF font audit `PASS` with Pretendard, 0 leftover `POWERPNT.EXE` PIDs, LibreOffice 5/5 page parity)
  - Excel `16.0` COM: `PASS` (3 formulas recalculated via `CalculateFull()`, 0 formula errors, 0 leftover `EXCEL.EXE` PIDs)
- **Hancom Office 2024**: `HANCOM_WINDOWS_VERIFIED` (`Hwp.exe` `13, 0, 0, 711`, COM security module registered)
- **Standalone Offline HTML (`file://` 3-Viewport QA, G8)**: `PASS_FILE_URI_OFFLINE` across `1440x900`, `1024x768`, and `390x844` (D3 `7.9.2`, Three.js `0.187.0` r187, 12 curated MIT Lucian V6.0 components, motion completion parity `PASS`, 0 external network requests, 0 console/page errors)
- **Security & Supply Chain (G10)**: CycloneDX `1.5` SBOM (`30` components in `v60-sbom.json`), Security Fuzz `7/7` blocked (traversal, XXE, zip bomb, encrypted zip, VBA/EXE, external rels, symlink), hash-chained `ImmutableAuditLedger` (`12` entries, head hash `4020a5ff260cd9c0e4c7a79e7b3830674d9ba249d5dff30dd9bd3a8f27780113`), `secret_leak_scan: CLEAN`
- **All Cross-Gates**: `G1`..`G10` all `PASS`

## Pillar D — Formal Acceptance Register (`v60-acceptance-checklist.json`)
- **Schema / Version**: `apex-v6-acceptance-register-v9` / `6.0.0`
- **Checklist Coverage**: **182 / 182** items resolved (`VERIFIED_SCOPE` / `RESOLVED_SCREEN`, **0** `PARTIAL`, **0** `OPEN`, **0** `BLOCKED_EXTERNAL`), SHA-256 bound to committed reference artifacts
- **Formal Release Gate**: `formal_release_eligible: true`
