# Consulting PPT Master V6.1.0 — Everyday User Guide

[한국어](USER_GUIDE.ko.md) | **English** | [English README](../README.md) | [한국어 README](../README.ko.md) | [Install Guide](INSTALL.md)

> **No coding experience required!**
> Drop your everyday documents (RFP, HWPX, PDF, Excel, Word, or a draft PPT) into a folder and ask your AI assistant in plain language. Consulting PPT Master V6.1.0 builds **fully editable PowerPoint slides (`.pptx`)**, **10-deliverable RFP bid proposal packages**, **3-track lifecycle Project Management deliverables (live Excel formulas + PPTX + HTML)**, and **zero-network interactive web decks (`.html`)** using **72 WCAG AA design profiles** across **12 topic categories** while automatically auditing numbers, layouts, and brand templates.

![Consulting PPT Master V6.1.0 4-Step Workflow](images/01-workflow-overview-en.png)

---

## Find Your Starting Point in 30 Seconds

| What You Want to Do | Jump Straight To |
|---|---|
| **Turn an RFP into a 10-deliverable bid proposal in 1 sentence** | [Scenario A: 1-Sentence RFP-to-Proposal Package](#scenario-a-1-sentence-rfp-to-proposal-10-deliverable-package) |
| **Generate SI / ISP / Maintenance PM deliverables (Excel + PPTX + HTML)** | [Scenario B: 3-Track Project Management Deliverables](#scenario-b-3-track-lifecycle-pm-deliverables) |
| **Pick from 12 topic categories / 72 WCAG AA design profiles** | [12-Category / 72-Profile Design Matrix](#12-category-72-profile-design-matrix) |
| **Update a company template safely without moving logos or headers** | [Scenario D: Locked Company Template Update](#scenario-d-safely-updating-a-locked-company-template) |
| **Fix text overlaps and upgrade screenshot charts in an existing PPT** | [Scenario E: Audit & Upgrade an Existing Draft PPT](#scenario-e-polishing--upgrading-an-existing-ppt-draft) |
| **Run CLI automation (`apex_cli.py`) or inspect `G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` gates** | [Appendix: Developer & Auditor Reference](#appendix-developer--auditor-reference) |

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

![V6.1.0 Hero Infographics Showcase](images/04-hero-visuals-showcase.png)

---

### 4. Zero-Network Interactive HTML Decks & PM Dashboards (`file://` Double-Click Ready)

Even on conference-room PCs without PowerPoint or internet access, opening the `.html` deliverable (`04_offline_motion_deck.html` or `pm_dashboard.html`) in Chrome or Edge launches responsive interactive slides or live PM dashboards with **0 external network requests**.

![Offline Interactive HTML Deck Preview](images/05-interactive-html-desktop.png)

---

<a id="12-category-72-profile-design-matrix"></a>

## 12-Category / 72-Profile Design Matrix (`D01`–`D72`)

V6.1.0 expands the visual system to **72 WCAG 2.1 AA (>= 4.5:1) verified design profiles** organized by industry and presentation topic (`design-profiles-catalog.json`). The engine can automatically combine complementary profiles across cover, strategy, architecture, data/cost, and program management slides (`pair-for-proposal`).

| Category ID | Topic Category | Profiles | Best For |
|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01`–`D10` | Boardroom decks, ISP strategy, governance (`elite-design-profiles.json` compatible) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11`–`D16` | Public RFP bids, compliance matrices, digital government, smart cities |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17`–`D22` | Cloud-native architecture, DevOps platforms, distributed DR infra |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23`–`D28` | Foundation models, GPU compute clusters, agentic AI workflows |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29`–`D34` | Institutional banking, payments, fintech, investor relations |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35`–`D40` | Research monographs, policy briefs, Swiss typographic grids |
| `CAT-07` | SaaS, Product & Workspace Design | `D41`–`D46` | B2B SaaS roadmaps, workspace telemetry, product reviews |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47`–`D51` | Clinical trials, pharma R&D, hospital EMR, genomics |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52`–`D57` | Smart factories, mobility, aerospace, clean energy ESG, fabs |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58`–`D62` | Consumer platforms, brand storytelling, luxury retail, agencies |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63`–`D67` | Real-time OLAP dashboards, BI reporting, observability ops |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68`–`D72` | High-impact covers, dark glass, tactile skeuomorphic keynotes |

---

## Step 1 — Easiest Way to Start

If you already use **Antigravity, Claude Code, Codex (ChatGPT), Gemini CLI, Cursor, or Windsurf**, open your project folder in that AI assistant and describe what you want in everyday English.

<details>
<summary><b>First-Time Setup on Your Computer (Click to expand)</b></summary>

**Windows (PowerShell):**
```powershell
# 1) Clone the repository
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

# 2) Install Python runtime & Chromium for browser preview checks
python -m pip install -r requirements.txt
python -m playwright install chromium

# 3) Verify everything is healthy (39 skills, 72 profiles, 207/207 register -> "0 issue(s)")
python ci/check_source.py --require-original
```

**Link all 39 skills globally to your AI assistants on Windows:**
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

**Want a 10-second preview right now?** Run any of these quick commands:

```powershell
# Preview offline interactive HTML deck
python apex_cli.py runtime-v6 showcase --out-html .verify/my-first-deck.html --verify-dir .verify/my-first-qa

# Validate all 72 WCAG AA design profiles
python apex_cli.py profiles validate

# Inspect 3-track PM deliverables catalog
python apex_cli.py pm catalog
```

---

<a id="step-2--the-4-point-secret-to-great-slides"></a>

## Step 2 — The 4-Point Secret to Great Slides

Simply asking *"Make me a nice 20-slide PPT"* forces the AI to guess which numbers matter and risks altering your corporate layout. Including **four short details** transforms your first draft immediately:

![Clear 4-Point Prompt Comparison](images/06-before-after-en.png)

### Simple Copy-Paste Request Card

Paste this into your AI chat and fill in the brackets:

```text
Please build deliverables using consulting-ppt-master V6.1.0.

1. Source files to use: (e.g., rfp.hwpx, budget.xlsx, specs.pdf, or PROPOSAL_KNOWLEDGE_BASE/)
2. Deliverable mode: (10-Deliverable RFP Proposal / 3-Track PM Deliverables [SI_BUILD|ISP_ISMP|MAINTENANCE_ITO] / Executive Deck / Locked Template Update / Audit)
3. Design category or template rules: (e.g., pair CAT-02 + CAT-03 WCAG AA profiles, or keep corp-template.pptx locked)
4. Audience / length / slide rules: (e.g., Public Evaluation Committee / follow RFP TOC strictly with no artificial slide cap)
5. Output folder: (e.g., out/proposal_pkg or out/pm_si)
```

---

## Step 3 — 7 Ready-to-Copy Real-World Prompt Examples

<a id="scenario-a-1-sentence-rfp-to-proposal-10-deliverable-package"></a>

### Scenario A: 1-Sentence RFP-to-Proposal 10-Deliverable Package (NEW in V6.1.0)

**What to say (1-sentence UX):**
```text
@consulting-ppt-master Analyze the attached RFP and build a complete submission-ready bid proposal package.
```

**What you receive automatically (10 deliverables / 16 files):**
1. `01_detailed_technical_proposal.pptx` (+ `.md`) — 10-section response blueprint per requirement, Anti-Parrot checked
2. `02_executive_summary.md` — evaluator & executive summary tied to real RFP weights
3. `03_bid_presentation.pptx` — editable Pretendard oral pitch deck with multi-profile design pairing
4. `04_offline_motion_deck.html` — zero-network interactive presentation (`file://` ready)
5. `05_presenter_script.md` — timed speaker script
6. `06_requirement_traceability_matrix.csv` (+ `.json`) — atomic `SUB-*` bidirectional traceability
7. `07_evaluation_mapping_table.csv` (+ `.json`) — real RFP criteria & score mapping (`UNSPECIFIED_IN_RFP` if absent)
8. `08_vendor_required_evidence.md` (+ `.json`) — every unverified vendor proof separated as `[제안사 확인 필요]`
9. `09_evaluator_predicted_qa.md` (+ `.json`) — predicted committee Q&A
10. `10_proposal_quality_gate_report.json` (+ `.md`) — Red Team + Fail-Closed `B1`–`B8` & `G1`–`G10` gate verdict

---

<a id="scenario-b-3-track-lifecycle-pm-deliverables"></a>

### Scenario B: 3-Track Lifecycle PM Deliverables (NEW in V6.1.0)

**What to say (1-sentence UX):**
```text
@project-management-deliverables Generate the full lifecycle PM deliverables package for this SI_BUILD (or ISP_ISMP / MAINTENANCE_ITO) project and validate PM1-PM8 quality gates.
```

**What you receive by project track:**
- **`SI_BUILD` (System Build / Next-Gen / DR — 15 files, 115 live Excel formulas)**: PMP, WBS Master Schedule with Critical Path & EVM (`PV/EV/AC/SPI/CPI/EAC`) formulas, RTM Excel, Weekly/Monthly Report, RAID Excel, Change/Config Register, QA & Audit Checklist, Test Plan/Defects, Security Checklist, Training/Handover/Warranty Plan, `pm_report_deck.pptx`, and offline `pm_dashboard.html`.
- **`ISP_ISMP` (Consulting Masterplan — 14 files, 119 live Excel formulas)**: ISP PMP, 5-Phase ISP WBS/EVM Excel, As-Is Interview/Workshop Excel, 4-Architecture (`BA/AA/DA/TA` + Security) GAP Analysis, Weighted Initiative Portfolio Priority Matrix Excel, Investment TCO/ROI & Next RFP Draft, Progress Report, RAID/QA Excel, `pm_report_deck.pptx`, and offline `pm_dashboard.html`.
- **`MAINTENANCE_ITO` (Operations & Maintenance — 15 files, 131 live Excel formulas)**: ITO Operations Plan, Weighted Monthly SLA Evaluation Excel, 6-Sheet ITSM Register (`SR`, `Incident+RCA`, `Problem`, `Change+CAB`, `CMDB`, `ITSM_Dashboard`), Preventive Maintenance Checklist, Incident Drill Report, Periodic Operations Report, Security/Backup Checklist, Transition Handover Certificate, ITO WBS/RAID Excel, `pm_report_deck.pptx`, and offline `pm_dashboard.html`.

---

### Scenario C: Executive / Board Strategy Briefing with 72-Profile Pairing

**What to say:**
```text
Use consulting-ppt-master and design-profile-director (CAT-01 + CAT-05) on quarterly-results.xlsx and board-notes.md to produce an 18-slide Q4 board briefing.
- Put one crisp takeaway headline ("governing message") at the top of every slide backed by verified numbers and Excel-bound charts.
- Verify WCAG 2.1 AA contrast (>= 4.5:1) and zero repetitive layout warnings.
- Add likely executive Q&A talking points into Speaker Notes for each key slide.
```

---

<a id="scenario-d-safely-updating-a-locked-company-template"></a>

### Scenario D: Safely Updating a Locked Company Template (`TEMPLATE LOCK`)

**What to say:**
```text
[CRITICAL: TEMPLATE LOCK MODE]
Never overwrite corp-template.pptx; write output only to a copy at out/q4-updated.pptx.
- Keep all slide masters, themes, company logos (size & position), headers, footers, and page numbers 100% untouched.
- Update only the content inside slides 4 through 11 using data from new-kpi.xlsx; leave all other slides alone.
```

---

<a id="scenario-e-polishing--upgrading-an-existing-ppt-draft"></a>

### Scenario E: Polishing & Upgrading an Existing Draft PPT

**What to say:**
```text
Please inspect draft-deck.pptx and clean it up:
1. First list any overlapping shapes, clipped text boxes, alignment issues, or low-contrast text.
2. Automatically repair the layout collisions and save to out/polished-deck.pptx.
3. Replace the static screenshot charts on slides 6, 9, and 14 with real editable PowerPoint charts driven by data.xlsx.
```

---

### Scenario F: Private Proposal Knowledge Base Setup & Security Audit

**What to say:**
```text
Use proposal-knowledge-base to initialize a 13-folder PROPOSAL_KNOWLEDGE_BASE/ outside Git tracking, verify .gitignore protection, and run kb-audit to ensure no expired certifications, stale pricing, or PII leaks exist.
```

---

### Scenario G: Air-Gapped / Conference-Room Offline HTML Deck (`file://`)

**What to say:**
```text
Build an offline interactive HTML presentation (out/conference-deck.html) from the materials in this folder so it opens via file:// in Chrome without internet access.
- Do not rely on any external CDN URLs; bundle everything needed locally.
- Enable keyboard arrow navigation and Presenter Mode with speaker notes.
```

---

## Step 4 — How to Review & Request Follow-Up Edits (5-Point Checklist)

1. **Click inside PowerPoint & Excel**: Confirm slide text/shapes remain editable and Excel KPI/EVM/SLA cells contain real formulas (`=SUM`, `=IF`, `=ROUND`, zero `#DIV/0!`/`#REF!`).
2. **Check `[제안사 확인 필요]` separation**: Review `08_vendor_required_evidence.md` and supply official company certificates/pricing before final submission.
3. **Verify zero-fabrication traceability**: Spot-check requirements and scores against `06_requirement_traceability_matrix.csv` and `07_evaluation_mapping_table.csv`.
4. **Test the offline `.html` file**: Double-click `04_offline_motion_deck.html` or `pm_dashboard.html` in Chrome/Edge with Wi-Fi disabled.
5. **Confirm original template & KB safety**: Verify your locked corporate `.pptx` stayed untouched and `PROPOSAL_KNOWLEDGE_BASE/` remains untracked by Git.

---

## Step 5 — Everyday FAQ

**Q1. Do I need to know Python or coding to use this?**
- **No.** Once set up (locally or linked into Claude Code / Codex / Antigravity / Gemini CLI / Cursor / Windsurf), you can run full RFP proposals or PM deliverables with a single plain-language sentence.

**Q2. Do I need paid OpenAI or Gemini API keys?**
- **No.** RFP parsing, 10-deliverable proposal packaging, 72-profile pairing, 3-track PM deliverables (Excel/PPTX/HTML), offline HTML compilation, and all `40` regression suites (`697` tests) run 100% offline with zero paid API keys.

**Q3. Will my private company references, resumes, or pricing leak to GitHub?**
- **No.** `PROPOSAL_KNOWLEDGE_BASE/` is listed in `.gitignore`, and `apex_cli.py proposal kb-audit` runs `scan_public_repo_leak` to detect unredacted pricing, Korean resident IDs, phone numbers, personal emails, and secrets.

**Q4. Can the AI fabricate company references, certifications, or fake RFP scoring weights?**
- **No.** `apex80` enforces `UNSPECIFIED_IN_RFP` when weights are absent, blocks RFP parroting (`detect_rfp_parrot`), and tags all unverified vendor claims across 7 fact domains with `[제안사 확인 필요]` so Fail-Closed gates return `DRAFT_PENDING_VENDOR_EVIDENCE` until verified proofs are attached.

**Q5. Is there a limit on slide count for huge RFPs?**
- **No.** V6.1.0 prioritizes the RFP's mandated table of contents, explicitly bans arbitrary slide caps (e.g., 20-slide limits), and separates detailed technical proposals, oral pitch decks, and evidence checklists.

**Q6. Does it work on macOS and Linux?**
- **Yes.** RFP proposal generation, 72-profile validation, 3-track PM Excel/PPTX/HTML generation, LibreOffice rendering, and Playwright browser QA all run natively on Windows, macOS, and Linux. (Only Microsoft Office COM & Hancom Office 2024 checks run exclusively on Windows.)

---

<a id="appendix-developer--auditor-reference"></a>

## Appendix: Developer & Auditor Reference

<details>
<summary><b>1) Full 12-Subcommand <code>apex_cli.py</code> Reference (Expand)</b></summary>

| Subcommand | Exact Command | Purpose |
|---|---|---|
| `proposal` | `python apex_cli.py proposal run rfp.md --out out_prop`<br>`python apex_cli.py proposal gate out_prop --rfp rfp.md`<br>`python apex_cli.py proposal kb-init PROPOSAL_KNOWLEDGE_BASE`<br>`python apex_cli.py proposal kb-audit PROPOSAL_KNOWLEDGE_BASE` | 15-Engine RFP-to-Proposal 10-deliverable package (16 files), 13-folder KB, Red Team & `B1`–`B8` + `G1`–`G10` gate |
| `profiles` | `python apex_cli.py profiles categories`<br>`python apex_cli.py profiles list --category CAT-02`<br>`python apex_cli.py profiles recommend public_cloud --top-k 5`<br>`python apex_cli.py profiles pair-for-proposal public_cloud`<br>`python apex_cli.py profiles validate`<br>`python apex_cli.py profiles export-design-md D11 --output DESIGN.md` | 12-Category / 72-Profile WCAG 2.1 AA Design Matrix (`design-profiles-catalog.json`) |
| `pm` | `python apex_cli.py pm catalog`<br>`python apex_cli.py pm run --type SI_BUILD --out out_si --rfp rfp.md`<br>`python apex_cli.py pm run --type ISP_ISMP --out out_isp`<br>`python apex_cli.py pm run --type MAINTENANCE_ITO --out out_ito`<br>`python apex_cli.py pm validate out_si` | 3-Track Lifecycle PM Deliverables (live Excel formulas, Pretendard PPTX, offline HTML & `PM1`–`PM8` gate) |
| `selftest` | `python apex_cli.py selftest --out .verify/selftest` | Run all **40** regression suites (**697** tests) |
| `accept` | `python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json` | Validate **207 / 207** SHA-256 acceptance register (`schema v10`) |
| `runtime-v6` | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa`<br>`python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | Compile & verify offline D3 v7.9.2 + Three.js r187 HTML via `file://` across 3 viewports |
| `prepare` | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | Preflight & infographic workorder |
| `build` | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | Candidate slide generation |
| `select` | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | Assemble winning candidates |
| `audit` | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | Audit PPTX/HTML deliverables |
| `orchestrate` | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM / Fuzz suite / Egress policy / Hash-chained audit ledger |
| `live-e2e` | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | Golden E2E pipeline |

</details>

<details>
<summary><b>2) Quality Gates: G1–G10, Bid Gates B1–B8 &amp; PM Gates PM1–PM8 (Expand)</b></summary>

### Core V6.0.0 Cross-Gates (`G1`–`G10`)
| Gate | Focus |
|---|---|
| **G1** | Source/ZIP integrity, locked template byte parity & 100% bidirectional requirement traceability |
| **G2** | Bidirectional source traceability (`SRC-ID`, SHA-256) & text/copy integrity |
| **G3** | Native PPTX editability, Excel-bound `chart1.xml` parity & real RFP scoring integrity |
| **G4** | Cost/numeric consistency, copywriting quality (zero decorative middle dots) & speaker notes |
| **G5** | Pretendard OOXML font binding, overflow, overlap & contrast verification |
| **G6** | 60-pattern diversity (`PASS_ZERO_SIMILARITY`), native editable PPTX structure & WCAG contrast |
| **G7** | Live/host image provenance (`model`, SHA-256, pHash) & external reference separation |
| **G8** | Layer separation & zero-network offline HTML (`0` external links) |
| **G9** | Composition balance & independent Red Team (`CRITICAL: 0`) |
| **G10** | Security/SBOM, 3-viewport `file://` QA, Vision Critic & zero KB/PII leaks |

### V6.1.0 Bid Release Gates (`B1`–`B8`)
- **B1**: 9-domain RFP forensic parsing across body, tables, footnotes, and annexes + `SUB-*` traceability
- **B2**: 10-section response blueprint per requirement + Anti-Parrot defense
- **B3**: Real RFP evaluation criteria & zero fabricated weights (`UNSPECIFIED_IN_RFP`)
- **B4**: RFP-mandated TOC priority, unlimited slide architecture & deliverable role separation
- **B5**: Professional Korean copywriting & zero middle dots in newly written Korean prose
- **B6**: Zero-Fabrication (`[제안사 확인 필요]`) separation across 7 vendor fact domains + KB security
- **B7**: Multi-profile WCAG 2.1 AA design pairing (`CAT-01`..`CAT-12`, `D01`..`D72`)
- **B8**: Complete 10-deliverable package (16 files) consistency & Red Team pass
- **Verdicts**: `SUBMISSION_READY` | `DRAFT_PENDING_VENDOR_EVIDENCE` | `BLOCKED`

### V6.1.0 PM Deliverables Gates (`PM1`–`PM8`)
- **PM1**: Required lifecycle deliverable completeness per track (`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`)
- **PM2**: WBS predecessor DAG acyclic (`0` cycles) & Critical Path computed
- **PM3**: Live Excel formulas present (`=SUM`, `=IF`, `=ROUND`, etc.) & `0` error cells (`#DIV/0!`, `#REF!`)
- **PM4**: RAID mitigation/verification linkage & CR/CCB/CAB traceability
- **PM5**: RFP/SLA bidirectional traceability into RTM, WBS, and SLA scorecards
- **PM6**: Zero-Fabrication (`[제안사 확인 필요]` on unconfirmed pricing, staffing, references, certifications)
- **PM7**: Zero middle dots in newly written Korean text + UTF-8 no-BOM + LF line endings
- **PM8**: Editable Pretendard `pm_report_deck.pptx`, valid `.xlsx`, and zero-network `pm_dashboard.html`
- **Verdicts**: `DELIVERY_READY` | `DRAFT_PENDING_VENDOR_CONFIRMATION` | `BLOCKED`

</details>

<details>
<summary><b>3) Troubleshooting &amp; Host Integration Paths (Expand)</b></summary>

- **Windows SHA-256 mismatch**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .`
- **PDF & Excel dependencies**: Use `requirements.txt` pinned `PyMuPDF>=1.24,<2.0` and `openpyxl>=3.1.2,<4.0`
- **Host Configs**: Antigravity (`~/.agents/skills/`), Claude Code ([CLAUDE.md](../CLAUDE.md)), Codex ([AGENTS.md](../AGENTS.md), [.codex-plugin/plugin.json](../.codex-plugin/plugin.json)), Gemini CLI ([GEMINI.md](../GEMINI.md)), Cursor ([.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc)), Windsurf ([.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md))

</details>

---

### Related Documentation
- [English README](../README.md) | [한국어 README](../README.ko.md) | [한국어 사용 설명서](USER_GUIDE.ko.md) | [Install Guide](INSTALL.md)
- [V6.1.0 Contract](../skills/consulting-ppt-master/references/v61-contract.md) | [Official V6.1.0 Audit Report](../skills/consulting-ppt-master/references/v61-official-release-audit.md) | [Host Integrations](../adapters/README.md)
