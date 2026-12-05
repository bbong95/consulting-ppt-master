# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

**Official Release `v6.0.0`** — Multi-LLM presentation engineering framework (`35` skills) for Korean & English consulting decks, public-sector ISP/cloud-DR proposals, locked client templates, native Excel-bound PPTX charts, and offline D3 v7.9.2 / Three.js r187 interactive HTML deliverables.

## Official V6.0.0 Certification Summary

- **Full Regression Suite**: **35 / 35 modules, 586 / 586 tests PASS** (`0` failures, `0` skips) — [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json)
- **60-Pattern Visual Diversity Audit**: **`PASS_ZERO_SIMILARITY`** (`60 / 60` pages, `1,770` pairs checked at `threshold <= 8`, `min_distance = 11`, **`0`** similarity warnings, `critical = []`) — [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json)
- **Live Full-Stack Golden E2E**: **`FULL_LIVE_E2E_PASS`** (`RELEASE_APPROVED`, `secret_leak_scan = CLEAN`) — [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json)
  - Real `1376x768` host-generated hero visuals (`google-antigravity-host`) + live cross-provider OpenAI Codex CLI Vision Critic (`openai-codex-cli`, `APPROVE`)
  - Real Windows Microsoft PowerPoint 16.0 COM animations + PDF comparison, Excel 16.0 COM formula recalculation, Hancom Office 2024 check, 14 static Pretendard & Pretendard JP weights
  - Offline Chrome `file://` direct-open verification across `1440x900`, `1024x768`, `390x844` (bundled **D3 v7.9.2**, **Three.js r187**, **12 Lucian MIT UI components**, WCAG 2.1 AA, Presenter Mode)
  - Full G1–G10 cross-gate integrity, CycloneDX 1.5 SBOM ([v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json)), security fuzz checks, SHA-256 hash-chained audit ledger
- **182-Item Acceptance Register**: **`182 / 182` resolved** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `0` unresolved, `formal_release_eligible: true`) — [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) | [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md)

## Quick Start

```powershell
# 1. Install dependencies
python -m pip install -r requirements.txt
python -m playwright install chromium

# 2. Verify repository integrity, provenance, and 182/182 acceptance register
python ci/check_source.py --require-original

# 3. Inspect unified CLI & run V6.0.0 suites
python apex_cli.py --help
python apex_cli.py selftest --out .verify/selftest
python apex_cli.py runtime-v6 showcase --out .verify/deck.html --verify-out .verify/browser_qa
```

See [docs/INSTALL.md](docs/INSTALL.md), [AGENTS.md](AGENTS.md), and [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) for detailed setup and multi-LLM instructions.
