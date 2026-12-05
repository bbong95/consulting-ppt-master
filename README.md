# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

**English** | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#complete-35-skill-ecosystem)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#example-2--offline-interactive-v60-html-deck)

> **Official Release `v6.0.0`** — Multi-LLM presentation engineering framework (`35` unified skills) for consulting strategy decks, public-sector ISP & cloud-DR proposals, locked corporate templates, native Excel-bound PowerPoint charts, and zero-network `file://` interactive D3 v7.9.2 / Three.js r187 HTML deliverables.
>
> 📖 **Step-by-Step User Guides**: [English User Guide](docs/USER_GUIDE.md) · [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) — 5-minute quickstart, Task Input Card, 5 copy-paste prompt recipes, full `apex_cli.py` reference, G1–G10 gates & FAQ.

---

## Architecture & End-to-End Pipeline

Consulting PPT Master V6.0.0 combines source forensic traceability (`apex56`, `apex74`, `apex75`), constraint-driven slide layout synthesis with 60-pattern diversity verification (`apex76`), native Pretendard OOXML + Windows Office COM + Hancom 2024 verification (`apex78`), and offline `file://` WebGL/SVG dashboards (`apex77`) under a cross-provider security and Vision Critic orchestrator (`apex79`).

```mermaid
flowchart LR
    A["Source Docs (RFP / HWPX / PDF / XLSX)"] --> B["Forensic Ingestion & Traceability (apex56 / apex74 / apex75)"]
    B --> C["Storyline & 7-Layer Scene Spec (35 Skills)"]
    C --> D["Constraint Layout & Diversity Engine (apex76)"]
    D --> E["Native Editable PPTX (Excel-Bound Charts & Pretendard)"]
    D --> F["Offline HTML Runtime (D3 v7.9.2 + Three.js r187)"]
    E --> G["Cross-Provider Vision Critic & G1-G10 Gates (apex79)"]
    F --> G
    G --> H["Release-Approved Deliverables + CycloneDX 1.5 SBOM"]
```

---

## Official V6.0.0 Certification Summary

| Pillar | Scope & Outcome | Evidence |
|---|---|---|
| **Pillar A — Full Regression Suite** (`apex60_selftest.py`) | **`35 / 35` modules, `586 / 586` tests PASS** (`0` failures, `0` skips) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — 60-Pattern Visual Diversity** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` pages, `1,770` pairs at `threshold <= 8`, `min_distance = 11`, `0 / 60` warnings) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — Live Golden E2E** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**, `RELEASE_APPROVED`, `secret_leak_scan = CLEAN` (`1376x768` host visuals, 5-slide live cross-provider Vision Critic `APPROVE`, Windows PowerPoint & Excel 16.0 COM, Hancom 2024, Chrome `file://` 3-viewport QA `1440x900` / `1024x768` / `390x844`, 12 Lucian MIT components, G1–G10, CycloneDX 1.5 SBOM `30` components, hash-chained audit ledger) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — Acceptance Register** (`apex64_acceptance.py`) | **`182 / 182` resolved** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## Detailed Installation Guide

### Prerequisites

- **Python**: `3.10`–`3.12` (GitHub Actions CI verified on Python `3.12`)
- **Git**: Any recent version with `.gitattributes` LF support enabled
- **Browser Engine**: Playwright Chromium (`python -m playwright install chromium`) for `file://` interactive QA across `1440x900`, `1024x768`, and `390x844`
- **Optional Fonts**: All 14 static weights (`100, 300, 400, 500, 600, 700, 900`) of **Pretendard** & **Pretendard JP** (point `APEX_PRETENDARD_DIR` to your font folder; Korean-only decks only need the 7 Pretendard weights)
- **Optional Render & Office Backends**: LibreOffice (`soffice`/`libreoffice`) for PDF rasterization; Windows Microsoft PowerPoint & Excel (`pywin32` COM) + Hancom Office 2024 for native COM/HWP verification; live OpenAI / Gemini API keys or OAuth Codex CLI (`--vision-provider codex-cli`) for live Vision Critic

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

# Optional environment variables
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# Verify repository integrity, 35 skills, and 182/182 SHA-256 register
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

# Optional environment variables
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### Method 2 — Official Release ZIP (`v6.0.0`)

1. Download `consulting-ppt-master-v6.0.0-official.zip` from [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0).
2. Extract the archive and install runtime dependencies:

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### Method 3 — Unified Global Multi-LLM Skills Setup (`~/.agents/skills/` SSOT)

Install all **35 skills** once into the canonical Single Source of Truth (`~/.agents/skills/`) and link every AI coding assistant on your workstation:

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

### Example 1 — Integrity, Acceptance & Full Regression Verification

```bash
# Pure-stdlib SHA-256 register + 35-skill + demo provenance check
python ci/check_source.py --require-original

# Full 182-item acceptance verification report
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json

# Run all 35 test suites (586 tests)
python apex_cli.py selftest --out .verify/selftest
```

<a id="example-2--offline-interactive-v60-html-deck"></a>

### Example 2 — Offline Interactive V6.0 HTML Deck (D3 v7.9.2 + Three.js r187)

```bash
# Compile offline showcase deck and verify via file:// across 3 viewports
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# Verify an existing standalone V6 HTML deliverable directly via file://
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### Example 3 — Consulting Deck Build Pipeline (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### Example 4 — Enterprise Governance, SBOM, Security Fuzzing & Hash Ledger

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### Example 5 — Full Golden E2E Pipeline (`live-e2e`)

```bash
# Zero-billing local verification mode (COM / Hancom / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# Full live cross-provider run with OAuth Codex CLI Vision Critic
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### Example 6 — Natural-Language AI Agent Prompts

1. **Public-Sector Cloud DR / ISP Proposal**:
   > *"Use `consulting-ppt-master` (`source-storyboard`, `data-storytelling`, `architecture-visualizer`, `dual-render-studio`) to analyze `rfp.hwpx`, `budget.xlsx`, and `dr-spec.pdf`. Generate an editable 25-slide executive proposal PPTX with Excel-bound charts and Pretendard typography, plus an offline `file://` D3 v7.9.2 + Three.js r187 HTML deck, and run G1–G10 audit."*
2. **Board Strategy Deck with Locked Corporate Template**:
   > *"Apply `apex-execution-core` and `design-diversity-engine` using our locked `corp-template.pptx`. Build a 16-slide Q4 board deck linked to `financials.xlsx`, verify `0` similarity warnings across slides, and run cross-provider Vision Critic QA."*
3. **Forensic PPTX Audit & Visual Redesign**:
   > *"Audit `draft-deck.pptx` with `pptx-quality-audit` and `visual-qa-engine`. Repair overlapping boxes and text truncation via `apex76_layout_diversity.py`, replace static bitmap charts with native editable OOXML charts via `chart-craft-director`, and export a PDF + HTML verification report."*

---

## Complete 35-Skill Ecosystem

| Category | Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Core** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Narrative & Copywriting** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visual Systems** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographics, Diagrams & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web Runtime & Dual Render** (5) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` *(6 total in motion/web)* |
| **Production & Release QA Gates** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(Total: `3 + 3 + 9 + 8 + 6 + 6 = 35` verified skills under `skills/`.)*

---

## Core V6.0.0 Engine Modules (`skills/consulting-ppt-master/scripts/`)

| Module | Primary Responsibility |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel workbook/chart binding, Pretendard OOXML font injection, `chart1.xml` parity |
| `apex75_consulting_intel.py` | Deep consulting source intelligence (RFP, PDF, XLSX, HWP/HWPX) + Hancom Office 2024 checks |
| `apex76_layout_diversity.py` | Constraint solver, autonomous overlap/overflow repair & 60-slide zero-similarity verification |
| `apex77_runtime_v6.py` | Standalone `file://` HTML runtime compiler & 3-viewport Playwright QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | 14-weight Pretendard typography metric engine + Windows PowerPoint/Excel 16.0 COM automation |
| `apex79_live_ai_orchestrator.py` | DAG orchestrator, cross-provider Vision Critic, CycloneDX 1.5 SBOM, fuzzing, egress policy & hash-chained ledger |

---

## Troubleshooting & Further Documentation

- **SHA-256 mismatch on Windows checkouts**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .` if local CRLF conversions occurred.
- **PDF table parsing regression**: `requirements.txt` pins `PyMuPDF>=1.24,<2.0` to preserve deterministic vector drawing/table extraction.
- **Playwright executable missing**: Run `python -m playwright install chromium` after installing Python packages.
- **Documentation**: [User Guide (EN)](docs/USER_GUIDE.md) · [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [Official `v6.0.0` Release](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
