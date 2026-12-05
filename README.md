# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

**English** | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#complete-39-skill-ecosystem)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12-category-72-profile-design-matrix)

> **Official Release `v6.1.0`** — Multi-LLM presentation, RFP bidding, and project management engineering framework (`39` unified skills). Expands the V6.0.0 consulting slide & offline `file://` HTML studio with a **15-Engine RFP-to-Proposal Suite** (`apex80`–`apex82`), a **12-Category / 72-Profile WCAG 2.1 AA Design Matrix** (`apex83`), and a **3-Track Lifecycle Project Management Deliverables Engine** (`apex84`: `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`) with live Excel formulas, editable Pretendard PPTX decks, and offline HTML dashboards.
>
> 📖 **Step-by-Step User Guides**: [English User Guide](docs/USER_GUIDE.md) | [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) — 5-minute quickstart, 1-sentence RFP & PM prompt recipes, Task Input Card, full `apex_cli.py` reference, `G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` gates & FAQ.

---

## What's New in V6.1.0

1. **RFP-to-Proposal 15-Engine Integrated Suite (`apex80`, `apex81`, `apex82`)**:
   - **9-Domain RFP Forensic Parsing**: Extracts body, tables, footnotes, and annexes across all 9 domains (`project_overview`, `as_is_status`, `requirements`, `deliverables`, `technical_conditions`, `contract_conditions`, `evaluation_criteria`, `writing_guidelines`, `constraints`) plus `omissions`, `conflicts`, and `ambiguities`.
   - **Atomic Decomposition & Anti-Parrot Defense**: Decomposes requirements into atomic `SUB-*` sub-conditions bound to source coordinates, enforces a **10-section response blueprint**, and blocks copy-paste parroting (`detect_rfp_parrot`).
   - **Real Weight Guard & Zero-Fabrication**: Uses only real RFP evaluation weights (`UNSPECIFIED_IN_RFP` when omitted — zero invented weights) and separates unverified vendor proofs into `[제안사 확인 필요]` across 7 vendor fact domains.
   - **13-Folder `PROPOSAL_KNOWLEDGE_BASE/` & Leak Guard**: Standardized KB manifest (`kb_manifest.json`), freshness/domain reuse validation (`validate_kb_reuse`), strict `.gitignore`, and `scan_public_repo_leak` PII/secret scanner.
   - **Red Team + Fail-Closed Release Gate (`G1`–`G10` + `B1`–`B8`)**: One command (`python apex_cli.py proposal run <rfp> --out <dir>`) generates all **10 deliverables (16 files)** and renders `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE`, or `BLOCKED`.
2. **12-Category / 72-Profile Topic-Categorized Design Matrix (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`CAT-01`..`CAT-12`, `D01`..`D72`) with **72 / 72 WCAG 2.1 AA >= 4.5:1** contrast verified (`0` failures) and 100% backward compatibility for `D01`..`D10` (`elite-design-profiles.json`).
   - Role-based multi-profile deck pairing (`pair-for-proposal`), `DESIGN.md` export, and `studio_theme` export.
3. **3-Track Project Management Deliverables Engine (`apex84_pm_deliverables.py`, `project-management-deliverables`)**:
   - Full lifecycle PM deliverables for **SI Build (`SI_BUILD`)**, **ISP/ISMP Consulting (`ISP_ISMP`)**, and **Maintenance & Operations (`MAINTENANCE_ITO`)**.
   - Generates **formula-driven Excel workbooks** (`365` verified live formulas across all 3 tracks: WBS/EVM SPI & CPI, RTM, RAID, ISP Priority Matrix, 6-sheet ITSM register, weighted SLA monthly scorecard), editable Pretendard `pm_report_deck.pptx`, zero-network `pm_dashboard.html`, and Fail-Closed `PM1`–`PM8` gate verification.

---

## Architecture & End-to-End Pipeline

```mermaid
flowchart LR
    A["Source Docs (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9-Domain RFP Forensics & Atomic SUB-* (apex56 / apex75 / apex80 / apex81)"]
    B --> C["Storyline, 72-Profile Matrix & 39 Skills (apex83)"]
    C --> D["Constraint Layout & 60-Pattern Diversity (apex76)"]
    D --> E["10-Deliverable Proposal Package (apex82: PPTX / HTML / RTM / Red Team)"]
    D --> F["3-Track PM Deliverables (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed Gates: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["Release-Approved Deliverables + CycloneDX 1.5 SBOM"]
```

---

## Official V6.1.0 Certification Summary

| Pillar | Scope & Verified Outcome | Evidence |
|---|---|---|
| **Pillar A — 40-Suite Regression** (`apex60_selftest.py`) | **`40 / 40` suites, `697 / 697` tests PASS** (`0` failures, `0` skips; `586` V6.0.0 + `111` V6.1.0: `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — 12-Cat / 72-Profile Matrix** (`apex83_design_profiles.py`) | **`12 / 12` categories (`CAT-01`..`CAT-12`), `72 / 72` profiles (`D01`..`D72`)**, `72 / 72` WCAG 2.1 AA >= 4.5:1 PASS (`0` contrast failures, `0` errors) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — 15-Engine RFP Proposal E2E** (`apex82_proposal_deliverables_gate.py`) | **`10` deliverables (`16` files)**, editable Pretendard PPTX (`01_detailed` 9 slides / 77 shapes, `03_bid` 8 slides / 85 shapes), `0`-network HTML, Red Team `CRITICAL: 0 / HIGH: 0`, `G1`–`G10` & `B1`–`B8` all PASS (`DRAFT_PENDING_VENDOR_EVIDENCE`, `7` `[제안사 확인 필요]` separated) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — 3-Track PM Deliverables E2E** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**, **`365` live Excel formulas** (`0` errors): `SI_BUILD` (15 files / 115 formulas), `ISP_ISMP` (14 files / 119 formulas), `MAINTENANCE_ITO` (15 files / 131 formulas); 5-slide Pretendard PPTX, `0`-network HTML, `PM1`–`PM8` all PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — Preserved V6.0.0 Baseline** (`apex76` / `apex79`) | **60-Slide Visual Diversity** `PASS_ZERO_SIMILARITY` (`min_distance = 11`, `0` warnings) + **Live Golden E2E** `FULL_LIVE_E2E_PASS` (`RELEASE_APPROVED`, Office COM, Hancom 2024, Chrome `file://` 3-viewport, CycloneDX 1.5 SBOM) + 4 original demo PPTXs intact | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — 207-Item Acceptance Register** (`apex64_acceptance.py`) | **`207 / 207` resolved** (`182` V6.0.0 + `V61-001`..`V61-025`; `VERIFIED_SCOPE: 191`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, schema `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="12-category-72-profile-design-matrix"></a>

## 12-Category / 72-Profile Topic-Categorized Design Matrix

All 72 profiles in [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) (`apex-design-profiles-v61`) are 100% WCAG 2.1 AA (>= 4.5:1) verified and support multi-profile deck pairing (`pair-for-proposal`).

| Category ID | Topic Category | Profile Range | Count | Primary Use Cases |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Boardroom proposals, ISP consulting, governance, executive keynotes (`elite-design-profiles.json` compatible) |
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

---

## Detailed Installation Guide

### Prerequisites

- **Python**: `3.10`–`3.12` (GitHub Actions CI runs `22` suites + `profiles validate` + `pm catalog` on Python `3.12`)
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

# Verify repository integrity, 39 skills, 72 profiles, and 207/207 SHA-256 register
python ci/check_source.py --require-original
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
python apex_cli.py --help
```

### Method 2 — Official Release ZIP (`v6.1.0`)

1. Download `consulting-ppt-master-v6.1.0-official.zip` from [GitHub Releases (`v6.1.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0).
2. Extract the archive, install dependencies, and verify integrity:

```bash
unzip consulting-ppt-master-v6.1.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### Method 3 — Unified Global Multi-LLM Skills Setup (`~/.agents/skills/` SSOT)

Install all **39 skills** once into `~/.agents/skills/` and link every AI coding assistant on your workstation:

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

### Example 1 — 1-Command RFP-to-Proposal 10-Deliverable Package (`proposal`)

```bash
# Initialize & audit 13-folder private PROPOSAL_KNOWLEDGE_BASE (gitignored)
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE

# Generate all 10 deliverables (16 files): detailed PPTX, bid PPTX, offline HTML, RTM, evaluation mapping, Q&A, Red Team & gate report
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md
```

### Example 2 — 12-Category / 72-Profile Design Matrix (`profiles`)

```bash
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR Migration"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md
```

### Example 3 — 3-Track Lifecycle PM Deliverables (`pm`)

```bash
# Inspect full PM deliverables catalog
python apex_cli.py pm catalog

# Generate complete lifecycle PM packages (live Excel formulas + Pretendard PPTX + offline HTML + PM1-PM8 gate)
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si
```

### Example 4 — Integrity, 207-Item Acceptance & 40-Suite Regression Verification

```bash
# Pure-stdlib SHA-256 register + 39-skill + 72-profile + 4 demo PPTX provenance check
python ci/check_source.py --require-original

# Full 207-item V6.1.0 acceptance register validation
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json

# Run all 40 test suites (697 tests)
python apex_cli.py selftest --out .verify/selftest
```

<a id="example-2--offline-interactive-v61-html-deck"></a>

### Example 5 — Offline Interactive HTML Runtime, Deck Pipeline & Enterprise Governance

```bash
# Offline D3 v7.9.2 + Three.js r187 showcase & 3-viewport file:// QA
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# Consulting deck build pipeline (prepare -> build -> select -> audit)
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json

# CycloneDX 1.5 SBOM, fuzzing, egress guard, hash ledger & local golden E2E
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only
```

### Example 6 — Natural-Language AI Agent Prompts (1-Sentence UX Ready)

1. **1-Sentence RFP-to-Proposal Bid Package**:
   > *"`@consulting-ppt-master` Analyze the attached RFP and build a complete submission-ready 10-deliverable bid proposal package with Red Team and `B1`–`B8` / `G1`–`G10` gate verification."*
2. **1-Sentence 3-Track PM Deliverables Package**:
   > *"`@project-management-deliverables` Generate the full lifecycle PM deliverables package (`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`) with live Excel formulas, Pretendard executive PPTX, offline HTML dashboard, and `PM1`–`PM8` verification."*
3. **Multi-Profile Design Pairing + Locked Corporate Template**:
   > *"Use `design-profile-director` (`CAT-02`/`CAT-03`) and `apex-execution-core` on locked `corp-template.pptx` and `financials.xlsx` to produce a 16-slide Q4 board deck with WCAG AA contrast, zero similarity warnings, and cross-provider Vision Critic QA."*

---

## Complete 39-Skill Ecosystem

| Category | Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Core** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP Proposal, KB, Design Profiles & PM (V6.1.0)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **Narrative & Copywriting** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visual Systems** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographics, Diagrams & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web Runtime & Dual Render** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Production & Release QA Gates** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(Total: `3 + 4 + 3 + 9 + 8 + 6 + 6 = 39` verified skills under `skills/`.)*

---

## Core V6.0.0–V6.1.0 Engine Modules (`skills/consulting-ppt-master/scripts/`)

| Module | Primary Responsibility |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel workbook/chart binding, Pretendard OOXML font injection, `chart1.xml` parity |
| `apex75_consulting_intel.py` | Deep consulting source intelligence (RFP, PDF, XLSX, HWP/HWPX) + Hancom Office 2024 checks |
| `apex76_layout_diversity.py` | Constraint solver, autonomous overlap/overflow repair & 60-slide zero-similarity verification |
| `apex77_runtime_v6.py` | Standalone `file://` HTML runtime compiler & 3-viewport Playwright QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | 14-weight Pretendard typography metric engine + Windows PowerPoint/Excel 16.0 COM automation |
| `apex79_live_ai_orchestrator.py` | DAG orchestrator, cross-provider Vision Critic, CycloneDX 1.5 SBOM, fuzzing, egress policy & hash-chained ledger |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 Engines 1–5**: 9-domain RFP forensic parsing, atomic `SUB-*` decomposition, 10-section blueprint, Anti-Parrot detector, real weight guard, zero-fabrication & win strategy |
| `apex81_proposal_kb_builder.py` | **V6.1.0 Engines 6–10**: 13-folder `PROPOSAL_KNOWLEDGE_BASE/`, freshness/reuse guard, PII/secret leak scanner, 6-domain technical design + `ExternalReferenceRegistry`, methodology/WBS/cost-resource |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 Engines 11–15**: 10-deliverable package (16 files), editable PPTX, offline motion HTML, evaluator Q&A, Red Team & Fail-Closed `B1`–`B8` + `G1`–`G10` gates |
| `apex83_design_profiles.py` | **V6.1.0 Design Director**: 12-category / 72-profile WCAG 2.1 AA matrix (`design-profiles-catalog.json`), multi-profile `pair-for-proposal`, `DESIGN.md` & `studio_theme` export |
| `apex84_pm_deliverables.py` | **V6.1.0 3-Track PM Engine**: `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` lifecycle deliverables, live Excel formulas (WBS/EVM, RTM, RAID, Priority Matrix, ITSM, SLA), Pretendard PPTX, offline HTML & `PM1`–`PM8` gate |

---

## Troubleshooting & Further Documentation

- **SHA-256 mismatch on Windows checkouts**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .` if local CRLF conversions occurred.
- **PDF table parsing regression**: `requirements.txt` pins `PyMuPDF>=1.24,<2.0` and `openpyxl>=3.1.2,<4.0` for deterministic table extraction and Excel formula generation.
- **Private Proposal KB Protection**: `PROPOSAL_KNOWLEDGE_BASE/` is listed in `.gitignore` and audited by `apex_cli.py proposal kb-audit` so client/vendor PII and pricing sheets are never pushed to GitHub.
- **Playwright executable missing**: Run `python -m playwright install chromium` after installing Python packages.
- **Documentation**: [User Guide (EN)](docs/USER_GUIDE.md) | [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) | [V6.1.0 Contract](skills/consulting-ppt-master/references/v61-contract.md) | [V6.1.0 Release Audit](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [docs/INSTALL.md](docs/INSTALL.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Official `v6.1.0` Release](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
