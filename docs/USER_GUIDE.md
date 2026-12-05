# Consulting PPT Master V6.0.0 — Everyday User Guide

[한국어](USER_GUIDE.ko.md) | **English** | [English README](../README.md) | [한국어 README](../README.ko.md) | [Install Guide](INSTALL.md)

> **No coding experience required!**
> Drop your everyday documents (HWPX, PDF, Excel, Word, or a draft PPT) into a folder and ask your AI assistant in plain language. Consulting PPT Master builds **fully editable PowerPoint slides (`.pptx`)** and **offline interactive web slides (`.html`)**, while automatically checking numbers, layouts, and brand templates for you.

![Consulting PPT Master V6.0.0 4-Step Workflow](images/01-workflow-overview-en.png)

---

## Find Your Starting Point in 30 Seconds

| What You Want to Do | Jump Straight To |
|---|---|
| **Create proposals or strategy decks via AI chat (No coding)** | [See Real Output Examples](#what-you-actually-get) → [Step 2: 4-Point Secret](#step-2--the-4-point-secret-to-great-slides) |
| **Update a company template safely without moving logos or headers** | [Scenario C: Locked Company Template Update](#scenario-c-safely-updating-a-locked-company-template) |
| **Fix text overlaps and upgrade screenshot charts in an existing PPT** | [Scenario D: Audit & Upgrade an Existing Draft PPT](#scenario-d-polishing--upgrading-an-existing-ppt-draft) |
| **Run CLI automation (`apex_cli.py`) or inspect G1–G10 gates (Developers)** | [Appendix: Developer & Auditor Reference](#appendix-developer--auditor-reference) |

---

<a id="what-you-actually-get"></a>

## What You Actually Get (Visual Showcase)

### 1. Fully Editable Native PowerPoint Slides (`.pptx`)

Nothing is baked into flat images unless you ask for background art. Open the generated `.pptx` in PowerPoint and every headline, table, architecture block, roadmap milestone, and chart bar remains **100% editable**.

![Editable Native PPTX Output Examples](images/02-sample-pptx-slides.png)

> **What to notice**: From the dark editorial cover (top-left) to the waterfall variance chart (top-right), dual-site DR architecture diagram (bottom-left), and 4-phase roadmap (bottom-right), each slide chooses the right visual structure automatically.

---

### 2. Automatic Anti-Repetition Across 60 Proven Slide Patterns

When every slide looks like another bullet list, audiences tune out. Consulting PPT Master selects cleanly across 60 consulting-grade structures (Service Blueprints, Dual-Site Topologies, Donut Breakdowns, Decision Trees, Gantt Charts, KPI Bentos) with zero repetitive pattern warnings.

![60-Pattern Anti-Repetition Gallery Sample](images/03-pattern-gallery-preview.png)

---

### 3. Clean Separation Between Visual Artwork & Editable Foreground Text

When creating hero cover or To-Be vision slides, background artwork is rendered without baked-in text so headlines, callouts, and labels sit cleanly on top as editable PowerPoint text boxes.

![V6.0.0 Hero Infographics Showcase](images/04-hero-visuals-showcase.png)

---

### 4. Zero-Network Interactive HTML Decks (`file://` Double-Click Ready)

Even on conference-room PCs without PowerPoint or internet access, opening the `.html` deliverable in Chrome or Edge launches responsive interactive slides with built-in **Presenter Mode, Slide Search, Section Navigator, and Speaker Notes**.

![Offline Interactive HTML Deck Preview](images/05-interactive-html-desktop.png)

---

## Step 1 — Easiest Way to Start

If you already use **Antigravity, Claude Code, Codex (ChatGPT), Gemini CLI, Cursor, or Windsurf**, just open your project folder in that AI assistant and describe what you want in everyday English.

<details>
<summary><b>First-Time Setup on Your Computer (Click to expand)</b></summary>

If this is your first time setting up the project locally, run these one-time steps:

**Windows (PowerShell):**
```powershell
# 1) Clone the repository
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

# 2) Install Python runtime & Chromium for browser preview checks
python -m pip install -r requirements.txt
python -m playwright install chromium

# 3) Verify everything is healthy ("0 issue(s)" = ready!)
python ci/check_source.py --require-original
```

**Link all 35 skills globally to your AI assistants on Windows:**
```powershell
$ssot = Join-Path $HOME ".agents\skills"
New-Item -ItemType Directory -Force -Path $ssot | Out-Null
Get-ChildItem ".\skills" -Directory | ForEach-Object {
    $dest = Join-Path $ssot $_.Name
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    Copy-Item $_.FullName $dest -Recurse -Force
}
@(".claude\skills", ".codex\skills", ".gemini\skills", ".cursor\skills", ".codeium\windsurf\skills") | ForEach-Object {
    $t = Join-Path $HOME $_
    New-Item -ItemType Directory -Force -Path (Split-Path $t -Parent) | Out-Null
    if (-not (Test-Path $t)) { New-Item -ItemType Junction -Path $t -Target $ssot | Out-Null }
}
```

**macOS / Linux users:** Copy the Bash snippet from [Install Guide (INSTALL.md)](INSTALL.md) or the [English README](../README.md).

</details>

**Want a 10-second preview right now?** Run this optional command and double-click `.verify/my-first-deck.html` in Chrome or Edge:

```powershell
python apex_cli.py runtime-v6 showcase --out-html .verify/my-first-deck.html --verify-dir .verify/my-first-qa
```

---

<a id="step-2--the-4-point-secret-to-great-slides"></a>

## Step 2 — The 4-Point Secret to Great Slides

Simply asking *"Make me a nice 20-slide PPT"* forces the AI to guess which numbers matter and risks altering your corporate layout. Including **four short details** transforms your first draft immediately:

![Clear 4-Point Prompt Comparison](images/06-before-after-en.png)

### Simple Copy-Paste Request Card

Paste this into your AI chat and fill in the brackets:

```text
Please build a presentation using consulting-ppt-master.

1. Source files to use: (e.g., rfp.hwpx, budget.xlsx, specs.pdf)
2. Audience / time / slide count: (e.g., Executive Committee / 15-min pitch / 18 slides, 16:9)
3. Work mode: (New Build / Redesign Existing PPT / Update Charts Only / Polish Text Only / Audit Only)
4. Company template rules: (e.g., Keep logos, headers, and masters in corp-template.pptx locked; use Pretendard font)
5. Output files wanted: (e.g., out/final-deck.pptx and offline HTML out/web-deck.html)
```

> **Tip**: Want to approve the outline before generating slides? Add: *"First show me only the slide-by-slide outline/storyboard and wait for my confirmation before generating any PPTX file."*

---

## Step 3 — 5 Ready-to-Copy Real-World Prompt Examples

Pick the scenario closest to yours, swap in your filenames, and paste it straight into chat.

### Scenario A: New Public-Sector / Enterprise Proposal from Documents

**What to say:**
```text
Use consulting-ppt-master to read rfp.hwpx, budget.xlsx, and dr-spec.pdf in this folder and build a proposal deck.
- Audience & length: 20 slides (16:9) for a 15-minute evaluation briefing.
- Accuracy: Use only verified facts and requirement IDs from the source files; never invent numbers.
- Charts: Build budget charts as editable PowerPoint charts linked to budget.xlsx (no static chart images).
- Outputs: Save out/proposal.pptx, offline out/proposal.html, and source-mapping.csv showing where each slide figure came from.
```

**What you receive:**
- A 20-slide editable PowerPoint file (`out/proposal.pptx`)
- An offline browser deck (`out/proposal.html`)
- A traceability spreadsheet (`source-mapping.csv`) linking claims to source documents

---

### Scenario B: Executive / Board Strategy Briefing (15-Minute Format)

**What to say:**
```text
Use consulting-ppt-master on quarterly-results.xlsx and board-notes.md to produce an 18-slide Q4 board briefing.
- Put one crisp takeaway headline ("governing message") at the top of every slide backed by verified numbers and charts.
- Avoid repetitive layouts across slides.
- Add likely executive Q&A talking points into Speaker Notes for each key slide.
```

**What you receive:**
- Decision-ready board deck with sharp slide takeaways and Speaker Notes prepared for Q&A.

---

<a id="scenario-c-safely-updating-a-locked-company-template"></a>

### Scenario C: Safely Updating a Locked Company Template (`TEMPLATE LOCK`)

**What to say:**
```text
[CRITICAL: TEMPLATE LOCK MODE]
Never overwrite corp-template.pptx; write output only to a copy at out/q4-updated.pptx.
- Keep all slide masters, themes, company logos (size & position), headers, footers, and page numbers 100% untouched.
- Update only the content inside slides 4 through 11 using data from new-kpi.xlsx; leave all other slides alone.
```

**What you receive:**
- Untouched original `corp-template.pptx` plus a safe copy (`out/q4-updated.pptx`) with your exact corporate branding intact.

---

<a id="scenario-d-polishing--upgrading-an-existing-ppt-draft"></a>

### Scenario D: Polishing & Upgrading an Existing Draft PPT

**What to say:**
```text
Please inspect draft-deck.pptx and clean it up:
1. First list any overlapping shapes, clipped text boxes, alignment issues, or low-contrast text.
2. Automatically repair the layout collisions and save to out/polished-deck.pptx.
3. Replace the static screenshot charts on slides 6, 9, and 14 with real editable PowerPoint charts driven by data.xlsx.
```

**What you receive:**
- A clean audit summary plus an upgraded PPTX with repaired layouts and real editable Excel-backed charts.

---

### Scenario E: Air-Gapped / Conference-Room Offline HTML Deck (`file://`)

**What to say:**
```text
Build an offline interactive HTML presentation (out/conference-deck.html) from the materials in this folder so it opens via file:// in Chrome without internet access.
- Do not rely on any external CDN URLs; bundle everything needed locally.
- Enable keyboard arrow navigation and Presenter Mode with speaker notes.
```

**What you receive:**
- A self-contained HTML presentation ready to copy onto a USB drive and present anywhere.

---

## Step 4 — How to Review & Request Follow-Up Edits (5-Point Checklist)

1. **Click inside PowerPoint**: Confirm headlines, bullets, and chart bars can be clicked and edited normally.
2. **Spot-check key numbers**: Compare KPIs and financials against `source-mapping.csv`.
3. **Ask for targeted single-slide tweaks**: No need to regenerate everything — reference slide numbers directly:
   - *"Change Slide 7 from a table into a clean 3-step horizontal process diagram."*
   - *"Shorten the body text on Slide 12 into 3 concise takeaways."*
4. **Test the offline `.html` file**: Open it in Chrome/Edge and try Left/Right arrow keys and **Presenter Mode**.
5. **Confirm original template safety**: Verify your original corporate `.pptx` timestamp/file remained untouched and changes live in `out/...`.

---

## Step 5 — Everyday FAQ

**Q1. Do I need to know Python or coding to use this?**
- **No.** Once set up (either locally or linked into Claude Code / Codex / Antigravity / Gemini CLI / Cursor / Windsurf), you simply describe your presentation goal in everyday language.

**Q2. Do I need paid OpenAI or Gemini API keys?**
- **No.** Document ingestion, editable PPTX generation, offline HTML compilation, and local verification work without paid API keys. (Optional external image generation and cross-provider vision review run when your host adapter or API keys are configured.)

**Q3. Will my company template or logo get messed up?**
- **No.** In `TEMPLATE LOCK` mode, the original file is never overwritten and any unintended byte/pixel change to locked masters, themes, or logos blocks completion automatically.

**Q4. Can the AI hallucinate fake statistics or case studies?**
- All metrics and citations bind to source file hashes and line/cell locators. Unsupported stats are flagged rather than silently invented.

**Q5. Is there a limit on slide count (e.g., 50+ or 100+ page RFPs)?**
- **No.** V6.0.0 explicitly bans arbitrary slide truncation or forced splitting and has been regression-tested up to 120-slide pattern decks and 501-slide text decks.

**Q6. Does it work on macOS and Linux?**
- **Yes.** PPTX generation, LibreOffice PDF rendering, offline HTML compilation, and Playwright browser QA all run natively on Windows, macOS, and Linux. (Only Microsoft Office COM & Hancom Office 2024 steps run exclusively on Windows.)

**Q7. Why do Korean line wraps look slightly off on a fresh PC?**
- Install the official static **Pretendard** font weights on your machine so PowerPoint and PDF metrics match cleanly.

---

<a id="appendix-developer--auditor-reference"></a>

## Appendix: Developer & Auditor Reference

<details>
<summary><b>1) Full <code>apex_cli.py</code> Subcommand Reference &amp; <code>brief.json</code> Schema (Expand)</b></summary>

### Sample `brief.json` (`semantic-brief-v52.example.json`)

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

### 9 CLI Subcommands

| Subcommand | Exact Command | Purpose |
|---|---|---|
| `prepare` | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | Preflight & infographic workorder |
| `build` | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | Candidate slide generation |
| `select` | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | Assemble winning candidates |
| `audit` | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | Audit PPTX/HTML deliverables |
| `runtime-v6 showcase` | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa` | Build offline D3 v7.9.2 + Three.js r187 HTML & run 3-viewport `file://` QA |
| `runtime-v6 verify` | `python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | Direct `file://` HTML QA |
| `selftest` | `python apex_cli.py selftest --out .verify/selftest` | Run 35 suites (586 tests) |
| `accept` | `python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json` | Validate 182/182 SHA-256 acceptance register |
| `orchestrate` | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM / Fuzz suite / Egress policy (`--offline` exits `2`) / Ledger integrity |
| `live-e2e` | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | Golden E2E pipeline |

</details>

<details>
<summary><b>2) G1–G10 Quality Gates &amp; Release Verdicts (Expand)</b></summary>

| Gate | Focus |
|---|---|
| **G1** | Source/ZIP integrity & locked template master/logo byte parity |
| **G2** | Bidirectional source traceability (`SRC-ID`, SHA-256) |
| **G3** | Native PPTX editability & Excel-bound `chart1.xml` parity |
| **G4** | Copywriting quality (no decorative middle dots, 1 message/slide, speaker notes) |
| **G5** | Pretendard metrics, overflow, overlap & contrast verification |
| **G6** | 60-pattern diversity (`PASS_ZERO_SIMILARITY`, `0` warnings) & output hashes |
| **G7** | Live/host generated image provenance (`model`, SHA-256, pHash) |
| **G8** | Layer separation (text-free background visuals + editable foreground objects) |
| **G9** | Composition balance, art windows, safe margins & label anchors |
| **G10** | Semantic scene contract, 3-viewport `file://` QA & cross-provider Vision Critic |

- **Verdicts**: `RELEASE_APPROVED` (all gates + live checks passed) · `REVIEW_ONLY` (local verification / awaiting external review) · `BLOCKED` (gate failure, template tampering, or secret leak detected)

</details>

<details>
<summary><b>3) Troubleshooting &amp; Host Integration Paths (Expand)</b></summary>

- **Windows SHA-256 mismatch**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .`
- **PDF table parsing**: Use `requirements.txt` pinned `PyMuPDF>=1.24,<2.0`
- **Host Configs**: Antigravity (`~/.agents/skills/`), Claude Code ([CLAUDE.md](../CLAUDE.md)), Codex ([AGENTS.md](../AGENTS.md), [.codex-plugin/plugin.json](../.codex-plugin/plugin.json)), Gemini CLI ([GEMINI.md](../GEMINI.md)), Cursor ([.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc)), Windsurf ([.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md))

</details>

---

### Related Documentation
- [English README](../README.md) · [한국어 README](../README.ko.md) · [한국어 사용 설명서](USER_GUIDE.ko.md) · [Install Guide](INSTALL.md)
- [Host Integrations](../adapters/README.md) · [Official V6.0.0 Audit Report](../skills/consulting-ppt-master/references/v60-official-release-audit.md)
