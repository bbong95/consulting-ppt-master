# Consulting PPT Master V6.0.0 — Complete User Guide

[한국어](USER_GUIDE.ko.md) | **English** | [English README](../README.md) | [한국어 README](../README.ko.md) | [Install Guide](INSTALL.md)

> **Friendly, End-to-End Practical Manual** — Everything from zero-code AI agent prompt recipes (Antigravity, Claude Code, Codex, Gemini CLI, Cursor, Windsurf) to locked corporate template protection, live Excel-bound PowerPoint charts, `apex_cli.py` automation, and G1–G10 quality verification.

---

## 30-Second Role Finder

| Your Role & Goal | Jump Directly To | First Action to Try |
|---|---|---|
| **Consultant · Strategist · PM** (Generate proposals/decks via AI chat) | [Chapter 2](#chapter-2--how-to-direct-ai-agents-effectively) · [Chapter 3](#chapter-3--5-ready-to-copy-real-world-prompt-recipes) | Fill the Task Input Card + paste a prompt recipe |
| **Corporate Brand / Template Owner** (Edit slides without breaking locked masters) | [Recipe 3](#recipe-3-locked-corporate-template-safe-update) · [Chapter 4](#chapter-4--core-safeguards--quality-contracts) | Enforce `TEMPLATE LOCK` + allowed target ranges |
| **Developer · Automation Engineer** (Build CI/CD, PPTX, or offline HTML pipelines) | [Chapter 1](#chapter-1--5-minute-first-run-quickstart) · [Chapter 5](#chapter-5--complete-apex_clipy-reference--walkthrough) | Run `prepare` → `build` → `select` → `audit` & `runtime-v6` |
| **QA · Security · Release Auditor** (Inspect G1–G10 gates, SBOM, 182-item register) | [Chapter 7](#chapter-7--understanding-g1g10-quality-gates--verdicts) · [Chapter 8](#chapter-8--faq--troubleshooting-recipes) | Run `selftest` (586/586), `accept` (182/182), `orchestrate` |

---

<a id="chapter-1--5-minute-first-run-quickstart"></a>

## Chapter 1 — 5-Minute First-Run Quickstart

Once installed, follow these **3 steps** in order to confirm repository health, multi-LLM skill availability, and your first offline interactive HTML deck.

### Step 1: Verify Package Integrity & 182/182 Register (10 seconds)

```powershell
python ci/check_source.py --require-original
```

You should see exit code `0` with all three verification lines:

```text
Source syntax and skill inventory: 35 skills; 0 issue(s).
Acceptance register V6.0.0: 182/182 resolved, stdlib SHA-256 check passed.
Static check V6.0.0: 35 skills; 0 issue(s).
```

### Step 2: Confirm Global Multi-LLM Skills Link

```powershell
# Windows PowerShell: verify unified SSOT directory (~/.agents/skills/)
Get-ChildItem "$HOME\.agents\skills" -Directory | Where-Object { $_.Name -match '^(consulting-ppt-master|apex-|creative-director|pptx-|visual-|studio-|source-|presentation-|data-|diagram-|architecture-|chart-|design-|dual-|motion-|native-|semantic-)' } | Measure-Object

# Gemini CLI verification
gemini skills list
```

### Step 3: Build & Open Your First Offline Interactive HTML Deck (10 seconds)

Generate a standalone D3 v7.9.2 + Three.js r187 HTML presentation that runs offline via `file://` in any browser:

```powershell
python apex_cli.py runtime-v6 showcase --out-html .verify/my-first-deck.html --verify-dir .verify/my-first-qa
```

- Open `.verify/my-first-deck.html` directly in Chrome or Edge (`file://`) to explore responsive layouts (`1440x900`, `1024x768`, `390x844`), 12 Lucian MIT UI components, and Presenter Mode.
- `.verify/my-first-qa` contains Playwright screenshots and automated DOM/console verification logs.

---

<a id="chapter-2--how-to-direct-ai-agents-effectively"></a>

## Chapter 2 — How to Direct AI Agents Effectively

Giving your AI assistant a structured **Task Input Card** and an explicit **Work Mode** dramatically improves first-pass fidelity over vague prompts.

### 2-1. Copy-Pasteable Task Input Card (Based on `task-input.md`)

Adapted from [task-input.md](../skills/consulting-ppt-master/templates/task-input.md):

```markdown
# Task Input Card
- Target file / pages / objects: draft.pptx or Net-New Build
- Work mode: Full New Build
- Project / Client / Delivery team: Next-Gen Public Cloud DR ISP / Ministry / Strategy Practice
- Engagement tier: ISP
- Audience / Context / Duration: 7 Evaluation Committee Members / Final Proposal Pitch / 15 min (18-22 slides)
- Governing thesis: Achieve RTO <= 15 min and RPO 0s via multi-region Active-Active DR migration
- Mandatory facts, metrics, dates, IDs: rfp.hwpx REQ-001..REQ-024, budget.xlsx tables, Phase 1 Go-Live Q4 2026
- Confirmed flow: As-Is Diagnosis -> Target Architecture -> 3-Phase Roadmap -> Financial ROI
- Assumptions / Exclusions: Vendor unit pricing estimated at RFP ceiling until final contract
- Source evidence files: rfp.hwpx, budget.xlsx, dr-spec.pdf
- Aspect ratio / Slide count / Master: 16:9 / 20 slides / Net-new or locked corp-template.pptx
- CI_MAIN / CI_TINT_LIGHT / CI_TINT_MID / CI_FONT: #0B3C5D / #EEF4FA / #CFE0F0 / Pretendard
- Client logo: assets/client-logo.png (lock aspect ratio and coordinates)
- Preserve verbatim: Cover/divider masters and existing slide numbers
- Output formats & verification: Editable PPTX + offline file:// HTML + source-mapping.csv + G1-G10 audit
```

### 2-2. Supported Work Modes

State your desired scope explicitly in the first line of your prompt:

| Work Mode | Best Used When | Agent Behavior |
|---|---|---|
| **Full New Build** | Creating a proposal or strategy deck from source files | Full pipeline: source traceability → storyboard → 60-pattern diversity → PPTX + HTML + G1–G10 QA |
| **Restructure Existing Deck** | An existing draft PPTX has weak narrative flow or messy structure | Inspects existing masters/protected objects first, reorders flow, upgrades layouts |
| **Slide Diagram / Body Only** | Updating charts or diagrams on specific slides without touching others | Records protected zones, replaces only targeted slide diagrams with native vectors |
| **Hero / Target Visual** | Generating 1–2 high-impact To-Be vision or hero infographic visuals | Generates visuals via authorized host/model adapter + verifies G7/G8 layering |
| **Copywriting / Polish Only** | Refining slide headlines and governing messages without moving boxes | Preserves exact source numbers/meanings, removes decorative middle dots (`·`/`ㆍ`) |
| **Design / Storyboard Only** | Reviewing slide plan and visual architecture before creating files | Outputs structured storyboard/plan only (no binary file edits before approval) |
| **Audit Only** | Running forensic QA on a finished PPTX without altering it | Read-only G1–G10 diagnostics, overlap/clipping/chart-cache check, markdown report |
| **Requirement Mapping / Reference Analysis** | Building `source-mapping.csv` from RFPs or dissecting reference decks | Maps `SRC-ID` ↔ deliverable requirements 1:1 and summarizes reference patterns |

---

<a id="chapter-3--5-ready-to-copy-real-world-prompt-recipes"></a>

## Chapter 3 — 5 Ready-to-Copy Real-World Prompt Recipes

### Recipe 1: Public-Sector ISP / Cloud DR Proposal

```text
Use consulting-ppt-master (source-storyboard, data-storytelling, architecture-visualizer, dual-render-studio)
to analyze rfp.hwpx, budget.xlsx, and dr-spec.pdf without dropping any source requirements.

Requirements:
1. Work mode: Full New Build (20 slides for a 15-min presentation, 16:9, Pretendard typography)
2. Every metric and requirement ID (REQ-*) must link to a source evidence ID (SRC-ID) in source-mapping.csv
3. Build financial/budget charts as editable native OOXML charts bound to budget.xlsx (no static chart images)
4. Enforce layout diversity (design-diversity-engine) and ban decorative middle dots (·/ㆍ) in Korean copy
5. Export out/proposal.pptx, out/proposal.html (offline file:// D3 v7.9.2 + Three.js r187), and the G1-G10 audit report.
```

### Recipe 2: Executive Board Quarterly Strategy Deck

```text
Apply presentation-narrative, apex-korean-copywriting, and chart-craft-director to synthesize
quarterly-results.xlsx and board-notes.md into an 18-slide executive board presentation.

- Strictly follow one governing message per slide backed by explicit source_fact evidence IDs.
- No invented statistics, unverified claims, or middle-dot bullet concatenation.
- Populate Speaker Notes with executive Q&A talking points tailored for a 15-minute briefing.
```

<a id="recipe-3-locked-corporate-template-safe-update"></a>

### Recipe 3: Locked Corporate Template Safe Update (`TEMPLATE LOCK`)

```text
[CRITICAL: TEMPLATE LOCK MODE]
Never overwrite corp-template.pptx; write changes only to a copy at out/q4-updated.pptx.

- Preserve slide masters, layouts, theme XML, client logo bytes/aspect ratio/coordinates, headers, footers, and page numbers untouched.
- Only update body content regions on slides 4 through 11 using new-kpi.xlsx; leave all other slides and objects unmodified.
- Verify master/logo parity after editing with apex71_locked_text and Gate G1.
```

### Recipe 4: Existing PPTX Quality Audit + Auto-Repair + Chart Upgrade

```text
Audit draft-deck.pptx first with pptx-quality-audit and visual-qa-engine:
1. Report all text overflows, overlapping boxes, misalignment, and contrast failures.
2. Automatically repair layout collisions via apex76_layout_diversity.py.
3. Replace static bitmap charts on slides 6, 9, and 14 with editable native OOXML charts linked to data.xlsx.
4. Export re-rendered PDF comparison and cross-provider Vision Critic findings to out/qa-report.md.
```

### Recipe 5: Air-Gapped / Conference Offline Interactive HTML Deck (`file://`)

```text
Use apex77_runtime_v6.py, apex-lucian-uxui, and semantic-motion-director to build an offline HTML
presentation designed to open directly via file:// in Chrome with zero internet access.

- Zero external CDN references (bundle local D3 v7.9.2 and Three.js r187 only).
- Include Lucian UI controls (Presenter Mode, section navigation, keyboard shortcuts).
- Verify 0 console errors across 1440x900, 1024x768, and 390x844 viewports in Playwright.
```

---

<a id="chapter-4--core-safeguards--quality-contracts"></a>

## Chapter 4 — Core Safeguards & Quality Contracts

Four enforced engineering contracts distinguish Consulting PPT Master V6.0.0 from ad-hoc slide generators:

| Safeguard | What It Prevents | Underlying Mechanism |
|---|---|---|
| **1. `TEMPLATE LOCK`** | Distorted client logos, corrupted master XML, overwritten original templates | Locks master/theme XML & logo bytes outside authorized edit regions; fails closed at Gate G1 (`apex71_locked_text.py`) |
| **2. Excel Workbook Binding** | Chart bars visually contradicting their underlying numbers | Matches Excel cell coordinates against embedded OOXML `chart1.xml` caches and recalculates via Excel COM (`apex74_workbook_binding.py`, `apex78_office_typo.py`) |
| **3. Source Traceability** | LLM-invented percentages, dates, or unsupported claims | Binds every claim to `evidence_ids`, file SHA-256 hashes, and line/page/cell locators (`apex56_integrity.py`, `apex75_consulting_intel.py`) |
| **4. Typography & 60-Pattern Diversity** | Cookie-cutter repetitive slides, overflowing text boxes, middle-dot clutter | Measures 14 static Pretendard weights precisely, bans `·`/`ㆍ`, guarantees zero-similarity diversity (`min_distance = 11`, `0` warnings) (`apex76_layout_diversity.py`) |

---

<a id="chapter-5--complete-apex_clipy-reference--walkthrough"></a>

## Chapter 5 — Complete `apex_cli.py` Reference & Walkthrough

### 5-1. Sample `brief.json` Input Schema

Based on [semantic-brief-v52.example.json](../skills/consulting-ppt-master/templates/semantic-brief-v52.example.json):

```json
{
  "title": "Cloud DR Migration Proposal",
  "evidence": [
    {
      "id": "E1",
      "file": "rfp.txt",
      "sha256": "<actual_sha256_of_source_file>",
      "locator": { "kind": "line", "index": 12 },
      "quote": "Achieve RTO <= 15 minutes and zero data loss (RPO 0)"
    }
  ],
  "slides": [
    {
      "title": "Multi-Region Active-Active DR Guarantees 15-Minute RTO",
      "decision": "How will recovery stay strictly under 15 minutes?",
      "conclusion": "Synchronous replication paired with automated GLB failover",
      "layout": "formula",
      "items": [
        { "title": "Real-Time Replication", "detail": "Zero data loss via synchronous DB/block sync" },
        { "title": "Automated Failover", "detail": "Health-check triggered cutover under 15 minutes" }
      ],
      "output": "99.99% Availability SLA",
      "evidence_ids": ["E1"],
      "claims": [
        {
          "text": "RTO <= 15 minutes guaranteed",
          "status": "source_fact",
          "evidence_ids": ["E1"]
        }
      ]
    }
  ]
}
```

### 5-2. Full Subcommand Reference

| Subcommand | Exact Command Example | Output & Notes |
|---|---|---|
| **`prepare`** | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | Runs V5.5/V6.0 preflight checks and creates infographic workorders |
| **`build`** | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | Generates candidate slide builds (optional flags: `--theme`, `--d3`, `--lo`) |
| **`select`** | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | Assembles winning candidates into the final `.pptx` deliverable |
| **`audit`** | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | Audits final PPTX/HTML deliverables against brief & source evidence |
| **`runtime-v6 showcase`** | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa` | Compiles offline D3 v7.9.2 + Three.js r187 HTML and runs 3-viewport `file://` QA |
| **`runtime-v6 verify`** | `python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | Directly verifies any standalone V6 HTML file via `file://` |
| **`selftest`** | `python apex_cli.py selftest --out .verify/selftest` | Executes all 35 regression suites (`586` tests; optional: `--reference-render`, `--reference-only`) |
| **`accept`** | `python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json` | Verifies 182-item V6.0.0 acceptance register & SHA-256 bindings (`--historical` for archived inspection) |
| **`orchestrate`** | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | Generates CycloneDX 1.5 SBOM / runs input fuzz suite / verifies outbound URL allowlist (exit `0` ALLOWED; adding `--offline` blocks outbound hosts with exit `2`) / validates hash-chained ledger |
| **`live-e2e`** | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | Runs full golden E2E pipeline (`--local-verify-only` for zero-billing local COM/Hancom/Playwright checks; `--vision-provider`: `auto`, `codex-cli`, `openai`, `google`) |

---

<a id="chapter-6--multi-llm-host-tips"></a>

## Chapter 6 — Multi-LLM Host Integration Tips

| AI Host | Entry Config | Practical Workflow Tip |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` (Direct SSOT) | Pairs with the built-in `image-generator` host adapter to supply signed visual receipts (`--host-receipts`) to `live-e2e` without external API keys. |
| **Claude Code** | [CLAUDE.md](../CLAUDE.md), `~/.claude/skills/` | Auto-loads repository rules from `CLAUDE.md`; start your prompt by naming `consulting-ppt-master` and the desired Work Mode. |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](../.codex-plugin/plugin.json), [AGENTS.md](../AGENTS.md) | With OAuth Codex CLI signed in, pass `--vision-provider codex-cli` to run independent cross-provider Vision Critic review without `OPENAI_API_KEY`. |
| **Gemini CLI** | [GEMINI.md](../GEMINI.md), `~/.gemini/skills/` | Run `gemini skills list` to confirm all 35 skills are enabled in your workspace/global scope. |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc) | Cursor automatically enforces typography, traceability, and G1–G10 rules whenever skills or files in this repo are referenced. |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md) | Keeps V6.0.0 execution paths and copywriting constraints active automatically across multi-file edits. |

---

<a id="chapter-7--understanding-g1g10-quality-gates--verdicts"></a>

## Chapter 7 — Understanding G1–G10 Quality Gates & Verdicts

### 7-1. Quality Gates G1–G10

| Gate | Verification Focus |
|---|---|
| **G1** | Source/ZIP integrity, locked template master/layout/theme/logo byte parity, OOXML validity |
| **G2** | Bidirectional source traceability (`SRC-ID`, SHA-256 hashes) and numeric/requirement coverage |
| **G3** | Native PPTX editability (editable shapes, tables, integer `pt`, Excel-bound chart parity) |
| **G4** | Professional Korean/English copywriting (zero `·`/`ㆍ`, 1 message per slide, speaker notes) |
| **G5** | Pretendard 14-weight font metrics, overflow/clipping/overlap/contrast enforcement |
| **G6** | 60-pattern visual diversity (`PASS_ZERO_SIMILARITY`, `0` warnings) & output hash binding |
| **G7** | Live/host generated image provenance (`model`, request metadata, SHA-256 & pHash receipts) |
| **G8** | Clean layer separation (text-free background visuals vs editable foreground objects) |
| **G9** | Composition balance, art windows, safe margins, label anchors & non-locked replay checks |
| **G10** | Semantic scene contract, offline `file://` 3-viewport HTML QA, motion & cross-provider Vision Critic |

### 7-2. Release Verdicts

- **`RELEASE_APPROVED`**: All G1–G10 gates plus live COM/Browser/Vision Critic checks passed cleanly with `secret_leak_scan = CLEAN`.
- **`REVIEW_ONLY`**: Local verification completed cleanly (`--local-verify-only`), or live external visual/critic approval was intentionally withheld (never auto-promoted to final release).
- **`BLOCKED`**: One or more G1–G10 gates failed, a locked template was altered, required evidence is missing, or potential secret leakage was flagged.

---

<a id="chapter-8--faq--troubleshooting-recipes"></a>

## Chapter 8 — FAQ & Troubleshooting Recipes

### Q1. Can I run Consulting PPT Master without paid OpenAI or Gemini API keys?
- **Yes.** Core workflows (`prepare`/`build`/`select`/`audit`, `runtime-v6`, `selftest`, `accept`, `orchestrate`) require zero paid API keys.
- For `live-e2e`, pass `--local-verify-only` for free local verification, or supply host-generated visual receipts (`--host-receipts`) paired with OAuth Codex CLI (`--vision-provider codex-cli`).

### Q2. Does it work on macOS and Linux?
- **Yes.** Python engines, LibreOffice PDF rasterization, Playwright Chromium `file://` QA, and all 17 core CI regression suites are verified on Linux (`ubuntu-latest` CI) and macOS. Only Windows PowerPoint/Excel COM and Hancom Office 2024 steps require Windows.

### Q3. Why do Korean characters wrap unexpectedly or fall back to another font?
- Install the 14 official static weights of **Pretendard** and **Pretendard JP** (`100, 300, 400, 500, 600, 700, 900`) and set `APEX_PRETENDARD_DIR` to that directory (Korean-only decks only require the 7 Pretendard weights).

### Q4. Why does `ci/check_source.py` report a SHA-256 mismatch right after cloning on Windows?
- Make sure [.gitattributes](../.gitattributes) (`* text=auto eol=lf`) is active and renormalize any local CRLF working-tree conversions:
  ```powershell
  git add --renormalize .
  python ci/check_source.py --require-original
  ```

### Q5. PDF table/drawing extraction tests fail after installing packages manually.
- Newer `PyMuPDF` 2.x releases alter synthetic drawing table detection. Always install pinned versions via `python -m pip install -r requirements.txt` (`PyMuPDF>=1.24,<2.0`).

### Q6. Is there a maximum slide count limit?
- **No.** Starting from RC12+, Consulting PPT Master prohibits arbitrary slide-count truncation or forced splitting and has been regression-tested with up to 120-slide pattern decks and 501-slide text decks.

---

### Further Reading

- [English README](../README.md) · [한국어 README](../README.ko.md) · [한국어 상세 사용 가이드](USER_GUIDE.ko.md)
- [Installation Guide](INSTALL.md) · [Host Integrations](../adapters/README.md) · [Deployment Status](../DEPLOYMENT_STATUS.md)
- [Official V6.0.0 Release Audit](../skills/consulting-ppt-master/references/v60-official-release-audit.md) · [182-Item Acceptance Checklist](../skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
