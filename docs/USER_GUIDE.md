# Consulting PPT Master V7.0.0 + V7.1.0-NIA — Everyday User Guide

[한국어](USER_GUIDE.ko.md) | **English** | [English README](../README.md) | [한국어 README](../README.ko.md) | [Install Guide](INSTALL.md)

> **No coding experience required!**
> Drop your everyday documents (multi-file RFP bundles across `.pdf`, `.hwpx`, `.docx`, `.xlsx`, or a draft `.pptx`) into a folder and ask your AI assistant in plain language. Consulting PPT Master V7.0.0 + V7.1.0-NIA builds **9-archetype editable PowerPoint decks (`.pptx`)**, **submission-grade Word (`.docx`) and pure-Python KS X 6101 Hancom (`.hwpx`) documents**, **12-deliverable RFP bid packages**, **3-track baseline-safe Project Management deliverables**, **zero-network D3 `7.9.2` HTML decks**, **opt-in macro-free M365 live interactive Office embeds**, and full **NIA Public IT Engine workflows (`apex88`–`apex102`, `52` unified skills, `58` regression suites, `144` Visual DNA profiles, `29` unified CLI subcommands)** with fail-closed gates.

![Consulting PPT Master V7.0.0 4-Step Workflow](images/01-workflow-overview-en.png)

---

## Find Your Starting Point in 30 Seconds

| What You Want to Do | Jump Straight To |
|---|---|
| **Turn a multi-file RFP bundle into a 12-part bid proposal in 1 sentence** | [Scenario A: 1-Sentence Multi-File RFP-to-Proposal Package](#scenario-a-1-sentence-rfp-to-proposal-10-deliverable-package) |
| **Generate baseline-safe SI / ISP / Maintenance PM deliverables (`.xlsx` + `.docx`/`.hwpx` + PPTX + HTML)** | [Scenario B: 3-Track Project Management Deliverables](#scenario-b-3-track-lifecycle-pm-deliverables) |
| **Pick from 24 topic categories / 144 Visual DNA profiles (WCAG AA + CVD)** | [24-Category / 144-Profile Visual DNA Matrix](#24-category-144-profile-design-matrix) |
| **Update a company template safely without moving logos or headers** | [Scenario D: Locked Company Template Update](#scenario-d-safely-updating-a-locked-company-template) |
| **Fix text overlaps and upgrade screenshot charts in an existing PPT** | [Scenario E: Audit & Upgrade an Existing Draft PPT](#scenario-e-polishing--upgrading-an-existing-ppt-draft) |
| **Run NIA Public IT workflows (ISP/ISMP, 36-process lifecycle, 28 forms, Decimal audit cost)** | [Scenario H: NIA Public IT Engine (`V7.1.0-NIA`)](#scenario-h-nia-public-it-engine-v710-nia) |
| **Run CLI automation (`apex_cli.py`, 29 subcommands) or inspect `G1`–`G10` / `B1`–`B10` / `PM1`–`PM8` / `NI01`–`NI48` gates** | [Appendix: Developer & Auditor Reference](#appendix-developer--auditor-reference) |

---

<a id="what-you-actually-get"></a>

## What You Actually Get (Visual Showcase)

### 1. 9-Archetype Editable PowerPoint Slides (`.pptx`) & Formal `.docx` / `.hwpx`

Nothing is baked into flat images unless you ask for background art. V7.0.0 composes 9 native consulting slide archetypes (`cover_executive`, `strategy_pillars`, `architecture_layered`, `requirement_bento`, `evaluation_split_chart`, `wbs_gantt_timeline`, `evm_sla_scorecard`, `raid_matrix_2x2`, `evidence_guard_split`) across `13` `chrome_style` geometries with auto-pagination, alongside submission-grade `.docx` and KS X 6101 `.hwpx` documents.

![Editable Native PPTX Output Examples](images/02-sample-pptx-slides.png)

> **What to notice**: Every headline, table, architecture block, roadmap milestone, Gantt bar, and OOXML chart remains **100% editable** inside PowerPoint, while formal `.docx` and `.hwpx` editions share the same verified facts and `[제안사 확인 필요]` boundaries.

---

### 2. Automatic Anti-Repetition Across 60 Proven Slide Patterns & 72 Visual DNA Profiles

When every slide looks like another bullet list, audiences tune out. Consulting PPT Master selects cleanly across 60 consulting structures (`P01`–`P60`) and pairs `visual_dna` tokens (`72` unique backgrounds, `13` `chrome_style` geometries, `8` `grid_system` layouts, `13` Pretendard font pairings) with zero repetitive layout warnings.

![60-Pattern Anti-Repetition Gallery Sample](images/03-pattern-gallery-preview.png)

---

### 3. Clean Separation Between Visual Artwork & Editable Foreground Text

When creating hero cover or To-Be vision slides, background artwork is rendered without baked-in text so headlines, callouts, and labels sit cleanly on top as editable PowerPoint text boxes.

![V7.0.0 Hero Infographics Showcase](images/04-hero-visuals-showcase.png)

---

### 4. Zero-Network D3 `7.9.2` HTML Decks & Opt-In Macro-Free Live Office Widgets

Even on conference-room PCs without PowerPoint or internet access, opening `04_offline_motion_deck.html` or `pm_dashboard.html` in Chrome/Edge launches responsive interactive slides with per-slide dynamic `palette`/`visual_dna` CSS variables, 9 archetype motion classes (`motion-*`), and **0 external network requests**. When `--interactive-office` is enabled, V7.0.0 also emits macro-free M365 `we:webextension` (`fa000000210`) `.pptx`/`.xlsx` files (`0` VBA macros, `0` `<iframe>`, HiDPI PNG fallback) featuring 3D Paper-Stack and What-If GoalSeek widgets.

![Offline Interactive HTML Deck Preview](images/05-interactive-html-desktop.png)

---

<a id="24-category-144-profile-design-matrix"></a>

## 24-Category / 144-Profile Visual DNA Matrix (`D01`–`D144`)

All **72 baseline profiles (`CAT-01`–`CAT-12`, `D01`–`D72`)** in [design-profiles-catalog.json](../skills/consulting-ppt-master/references/design-profiles-catalog.json) and all **72 extended NIA / domain profiles (`CAT-13`–`CAT-24`, `D73`–`D144`)** in [design-profiles-catalog-v71.json](../skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) enforce WCAG 2.1 AA contrast, CVD separation, and unique visual geometry (`python apex_cli.py profiles categories --v71`).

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
| `CAT-13` | Public ISP & Information Planning | `D73`–`D78` | NIA ISP/ISMP plans, As-Is/To-Be roadmaps, cloud-first transitions |
| `CAT-14` | Disaster Safety & Business Continuity | `D79`–`D84` | National disaster response, DR architecture, RTO/RPO resilience |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85`–`D90` | Zero-trust systems, ISMS-P/PIPA compliance, SOC telemetry |
| `CAT-16` | Data Governance & Analytics | `D91`–`D96` | Data lineage, quality catalogs, public open-data architecture |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97`–`D102` | e-Gov statutory audits, procurement rules, public AI compliance |
| `CAT-18` | Education, Research & Academic | `D103`–`D108` | EdTech platforms, university research grants, scientific briefs |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109`–`D114` | Public welfare systems, regional health, accessible UIs |
| `CAT-20` | Industrial, Energy & Environment | `D115`–`D120` | Smart grid telemetry, ESG decarbonization, environmental monitoring |
| `CAT-21` | Finance, Budget & Investment | `D121`–`D126` | Public budgets, FP/MM/audit-fee TCO analysis, investment decks |
| `CAT-22` | Product, UX & Service Innovation | `D127`–`D132` | Citizen service design, UX benchmarks, digital transformation |
| `CAT-23` | Program Management & PMO Operations | `D133`–`D138` | 36-process e-Gov PMO war-rooms, SLA/EVM control towers |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139`–`D144` | Documentary keynotes, architectural monochrome, WebGL cosmos |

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

# 3) Verify repository & environment (52 skills, 144 Visual DNA sources, 237/285/333 registers -> "0 issue(s)")
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py doctor
```

**Link all 52 skills globally to your AI assistants on Windows:**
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
# Run V7.0.0 preflight environment doctor
python apex_cli.py doctor

# Inspect 24-category / 144-profile Visual DNA & generate Atlas showcase
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir .verify/atlas_144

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
Please build deliverables using consulting-ppt-master V7.0.0.

1. Source files to use: (e.g., notice.pdf + rfp.hwpx + spec.docx + sla.xlsx, or PROPOSAL_KNOWLEDGE_BASE/)
2. Deliverable mode: (Multi-File RFP Proposal / 3-Track PM Deliverables [SI_BUILD|ISP_ISMP|MAINTENANCE_ITO; PLAN_BASELINE_ONLY|EXECUTION_TRACKING] / Formal DOCX+HWPX / Locked Template / Audit)
3. Design category or template rules: (e.g., pair CAT-02 + CAT-03 Visual DNA profiles, or keep corp-template.pptx locked)
4. Audience / length / interactive options: (e.g., Public Evaluation Committee / follow RFP TOC & time limits / --render-qa / --interactive-office)
5. Output folder: (e.g., out/proposal_pkg or out/pm_si)
```

---

## Step 3 — 7 Ready-to-Copy Real-World Prompt Examples

<a id="scenario-a-1-sentence-rfp-to-proposal-10-deliverable-package"></a>

### Scenario A: 1-Sentence Multi-File RFP-to-Proposal Package (Upgraded in V7.0.0)

**What to say (1-sentence UX):**
```text
@consulting-ppt-master Analyze the attached RFP bundle and build a complete submission-ready V7.0.0 bid proposal package.
```

**What you receive automatically (12-part package):**
1. `01_detailed_technical_proposal.{pptx,md,docx,hwpx}` — 9-archetype PPTX + submission `.docx`/`.hwpx` with 10-section response blueprint per requirement & Anti-Parrot defense
2. `02_executive_summary.{md,docx,hwpx}` — evaluator & executive summary tied to real RFP weights
3. `03_bid_presentation.pptx` (+ optional `03_bid_presentation_interactive.pptx` via `--interactive-office`) — 9-archetype oral pitch deck with 72-profile Visual DNA pairing
4. `04_offline_motion_deck.html` — vendored D3 `7.9.2` zero-network interactive deck (`file://` ready, per-slide dynamic palette & motion choreography)
5. `05_presenter_script.{md,docx,hwpx}` — 1:1 slide-synced speaker script proportional to `--duration-min`
6. `06_requirement_traceability_matrix.{csv,json,xlsx}` — atomic `SUB-*` bidirectional traceability with live Excel formulas
7. `07_evaluation_mapping_table.{csv,json,xlsx}` — real RFP criteria & score reconciliation (`UNSPECIFIED_IN_RFP` if absent, `is_subtotal` deduplicated)
8. `08_vendor_required_evidence.{md,json,docx}` — every unverified vendor proof separated as `[제안사 확인 필요]`
9. `09_evaluator_predicted_qa.{md,json,docx}` — predicted committee Q&A
10. `10_proposal_quality_gate_report.{json,md}` — Red Team (`CRITICAL` & `HIGH` blocking) + Fail-Closed `B1`–`B10` & `G1`–`G10` gate verdict + post-write OOXML ZIP leak scan
11. `11_prebid_inquiry_sheet.{xlsx,md,json}` — pre-bid clarification questions generated from omissions, `cross_doc_conflicts`, and ambiguities
12. `12_pm_plan_annex/` — `PLAN_BASELINE_ONLY` baseline-safe PM execution plan annex linked to Chapter 4

---

<a id="scenario-b-3-track-lifecycle-pm-deliverables"></a>

### Scenario B: 3-Track Baseline-Safe & Execution-Tracked PM Deliverables (Upgraded in V7.0.0)

**What to say (1-sentence UX):**
```text
@project-management-deliverables Generate the baseline-safe PM deliverables package for this SI_BUILD (or ISP_ISMP / MAINTENANCE_ITO) project with .docx/.hwpx/formula .xlsx and validate PM1-PM8 quality gates.
```

**What you receive by project track (all with `PLAN_BASELINE_ONLY` default, `[PENDING_AUDIT]` enforcement, `.docx`/`.hwpx` companions, static Excel AST formula checks, `pm_report_deck.pptx`, and offline `pm_dashboard.html`):**
- **`SI_BUILD` (System Build / Next-Gen / DR)**: PMP, WBS Master Schedule + Critical Path + EVM (`PV/EV/AC/SPI/CPI/EAC`) formulas, RTM Excel, Weekly/Monthly Report, RAID Excel, Change/Config Register, QA & Audit Checklist (`[PENDING_AUDIT]`), Test Plan/Defects, Security Checklist, Training/Handover/Warranty Plan, **`11_interface_icd_and_erd_spec.xlsx`**, **`12_data_migration_cutover_runbook`**, **`13_monthly_mm_staffing_plan.xlsx`**, `pm_report_deck.pptx`, and `pm_dashboard.html`.
- **`ISP_ISMP` (Consulting Masterplan)**: ISP PMP, 5-Phase ISP WBS/EVM Excel, As-Is Interview/Workshop Excel, 4-Architecture (`BA/AA/DA/TA` + Security) GAP Analysis, Weighted Initiative Portfolio Priority Matrix Excel, **`09_sw_fp_cost_estimation_framework.xlsx`** (SW Function Point + 5-Year TCO/ROI), Progress Report, RAID/QA Excel, `pm_report_deck.pptx`, and `pm_dashboard.html`.
- **`MAINTENANCE_ITO` (Operations & Maintenance)**: ITO Operations Plan, Weighted Monthly SLA Evaluation Excel, 6-Sheet ITSM Register (`SR`, `Incident+RCA`, `Problem`, `Change+CAB`, `CMDB`, `ITSM_Dashboard`), Preventive Maintenance Checklist, Incident Drill Report, Periodic Operations Report, Security/Backup Checklist, Transition Handover Certificate, ITO WBS/RAID Excel, **`10_eosl_license_capacity_register.xlsx`**, **`11_monthly_mtbf_mttr_trend.xlsx`**, `pm_report_deck.pptx`, and `pm_dashboard.html`.
- *Note*: Switch to `EXECUTION_TRACKING` only when supplying verified `--actuals <json>`; otherwise `PLAN_BASELINE_ONLY` keeps `ev=0.0`, `ac=0.0`, and `spi="BASELINE_ONLY [실적 입력 필요]"`.

---

### Scenario C: Executive / Board Strategy Briefing with Visual DNA Pairing

**What to say:**
```text
Use consulting-ppt-master, design-profile-director (CAT-01 + CAT-05 Visual DNA), and visual-render-bridge on quarterly-results.xlsx and board-notes.md to produce an 18-slide Q4 board briefing.
- Put one crisp takeaway headline ("governing message") at the top of every slide backed by verified numbers and Excel-bound charts.
- Verify 8-pair WCAG 2.1 AA contrast (>= 4.5:1), CVD separation, and zero repetitive layout warnings.
- Emit formal .docx/.hwpx executive summaries alongside the PPTX and D3 v7.9.2 HTML deck.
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
3. Replace the static screenshot charts on slides 6, 9, and 14 with real editable PowerPoint charts driven by data.xlsx, then run LibreOffice render QA.
```

---

### Scenario F: 5-Format Private Proposal Knowledge Base & Law Hook Audit

**What to say:**
```text
Use proposal-knowledge-base to initialize a 13-folder PROPOSAL_KNOWLEDGE_BASE/ outside Git tracking, index .pdf/.hwpx/.docx/.xlsx/.pptx assets with .meta.json sidecars, verify .gitignore protection, and run kb-audit to ensure no expired certifications, stale pricing, or PII leaks exist.
```

---

### Scenario G: Air-Gapped Offline HTML Deck & Opt-In Macro-Free M365 Office Embed

**What to say:**
```text
Build an offline D3 v7.9.2 interactive HTML presentation (out/conference-deck.html) and an opt-in macro-free M365 interactive PowerPoint (out/conference-interactive.pptx) with 0 VBA macros, 0 <iframe> tags, and 0 external URLs, verified via Playwright 3-viewport QA.
```

---

### Scenario H: NIA Public IT Engine (`V7.1.0-NIA`)

Run NIA public IT standards verification, ISP/ISMP planning (2025.12 9th ed. cloud-first update), 36-process `PM.A01`–`PM.F03` lifecycle management, 28 official forms, offline 8-format inspection evidence, `Decimal` audit-fee Excel COM oracle parity, and `NI01`–`NI48` release gates:

```bash
python apex_cli.py standards discover --board 99852 --board 99860
python apex_cli.py public-plan classify --project ./project.json
python apex_cli.py public-lifecycle select --project-type SI_BUILD
python apex_cli.py public-form render --form-id FORM-2018-14 --data ./form_data.json --out-dir ./out_nia/forms
python apex_cli.py public-audit inspect --rfp ./rfp_criteria.json --candidates ./out_nia/forms/FORM-2018-14.hwpx
python apex_cli.py public-cost audit-fee --project-cost 1500000000 --audit-type THREE_STAGE --ratebook-version 2026.1
python apex_cli.py public-ops playbook --system ./system.json --sla-contract ./sla.json
python apex_cli.py public-gate verify --run-dir ./out_nia --out ./out_nia/gate_verify.json
```

---

## Step 4 — How to Review & Request Follow-Up Edits (5-Point Checklist)

1. **Click inside PowerPoint, Word, Hancom & Excel**: Confirm `.pptx` shapes/charts remain editable, `.docx`/`.hwpx` render cleanly, and `.xlsx` cells contain AST-audited formulas (`=SUM`, `=IF`, `=ROUND`, zero `#DIV/0!`/`#REF!`).
2. **Check `[제안사 확인 필요]` & `PLAN_BASELINE_ONLY` separation**: Review `08_vendor_required_evidence.md`/`.docx` and confirm PM baseline files have zero fabricated SPI/CPI or `[PASS]` placeholders.
3. **Verify zero-fabrication traceability & pre-bid sheet**: Spot-check `06_requirement_traceability_matrix.xlsx`, `07_evaluation_mapping_table.xlsx`, and `11_prebid_inquiry_sheet.xlsx`.
4. **Test offline `.html` & optional `_interactive.pptx`**: Double-click `04_offline_motion_deck.html` or `pm_dashboard.html` in Chrome/Edge offline (`0` external requests).
5. **Confirm original template & KB safety**: Verify your locked corporate `.pptx` stayed untouched and `PROPOSAL_KNOWLEDGE_BASE/` remains untracked by Git.

---

## Step 5 — Everyday FAQ

**Q1. Do I need to know Python or coding to use this?**
- **No.** Once set up (or linked into Claude Code / Codex / Antigravity / Gemini CLI / Cursor / Windsurf), you can run multi-file RFP proposals, `.docx`/`.hwpx` publishing, or 3-track PM deliverables with a single plain-language sentence.

**Q2. Do I need paid OpenAI or Gemini API keys?**
- **No.** Multi-file RFP parsing, 12-part proposal packaging, `.docx`/`.hwpx` building, 144-profile Visual DNA pairing, 3-track PM deliverables, macro-free M365 Office embedding, D3 `7.9.2` HTML compilation, the 7 NIA engines, and all `58` regression suites (`904` tests) run 100% offline with zero paid API keys.

**Q3. Will my private company references, resumes, or pricing leak to GitHub?**
- **No.** `PROPOSAL_KNOWLEDGE_BASE/` is gitignored, `kb-audit` runs `scan_public_repo_leak`, and V7.0.0 `G10` runs a post-write leak scan across all generated files **including internal OOXML ZIP XML parts** (`.pptx`/`.docx`/`.hwpx`/`.xlsx`).

**Q4. Can the AI fabricate company references, fake RFP scoring weights, or fake PM progress?**
- **No.** `apex80` enforces `UNSPECIFIED_IN_RFP` when weights are absent and blocks RFP parroting; `apex82` tags unverified vendor claims as `[제안사 확인 필요]` and blocks both `CRITICAL` and `HIGH` Red Team issues; `apex84` defaults to `PLAN_BASELINE_ONLY` (`ev=0.0`, `ac=0.0`) and enforces `[PENDING_AUDIT]` instead of hardcoded `[PASS]`.

**Q5. Does the live interactive Office embed use VBA macros or iframes?**
- **No.** `apex87_live_office_embed.py` is opt-in (`--interactive-office`) and generates macro-free M365 `we:webextension` (`fa000000210`) + `mc:AlternateContent` + HiDPI PNG fallbacks (`0` `vbaProject.bin`, `0` `<iframe>`, `0` external URLs). Optional LTSC job manifests (`MACRO_OPT_IN_EXTERNAL_ONLY`) are emitted for external user execution only.

**Q6. Does it work on macOS and Linux?**
- **Yes.** Multi-file RFP generation, pure-Python `.docx`/`.hwpx` building & round-trip checks, 72-profile Visual DNA validation, 3-track PM generation + static Excel AST checks, LibreOffice PDF rendering, and Playwright browser QA all run natively on Windows, macOS, and Linux. Run `python apex_cli.py doctor` to see exact tool availability and fallbacks on your machine.

---

<a id="appendix-developer--auditor-reference"></a>

## Appendix: Developer & Auditor Reference

<details>
<summary><b>1) Full 29-Subcommand <code>apex_cli.py</code> Reference (21 Core + 8 NIA, Expand)</b></summary>

| Subcommand | Exact Command | Purpose |
|---|---|---|
| `doctor` | `python apex_cli.py doctor` | Inspect Python, 13 core packages, vendored JS, Pretendard, LibreOffice, Playwright Chromium & Windows COM readiness |
| `proposal` | `python apex_cli.py proposal run --rfp a.pdf --rfp b.hwpx --out out_prop --render-qa --interactive-office`<br>`python apex_cli.py proposal gate out_prop --rfp b.hwpx`<br>`python apex_cli.py proposal kb-init PROPOSAL_KNOWLEDGE_BASE`<br>`python apex_cli.py proposal kb-audit PROPOSAL_KNOWLEDGE_BASE` | Multi-file RFP-to-Proposal package (`.docx`/`.hwpx`, 9-archetype PPTX, D3 v7.9.2 HTML, 1:1 script, pre-bid `.xlsx`, PM annex, Red Team & `B1`–`B10` + `G1`–`G10` gate) |
| `profiles` | `python apex_cli.py profiles categories`<br>`python apex_cli.py profiles list --category CAT-02`<br>`python apex_cli.py profiles recommend public_cloud --top-k 5`<br>`python apex_cli.py profiles pair-for-proposal public_cloud`<br>`python apex_cli.py profiles validate`<br>`python apex_cli.py profiles showcase --out-dir out_prof`<br>`python apex_cli.py profiles export-design-md D11 --output DESIGN.md` | 12-Category / 72-Profile Visual DNA (`design-profiles-catalog.json`, 8-pair WCAG AA + CVD `Delta-E >= 15.0`) |
| `pm` | `python apex_cli.py pm catalog`<br>`python apex_cli.py pm run --type SI_BUILD --out out_si --rfp rfp.hwpx --excel-recalc --render-qa`<br>`python apex_cli.py pm run --type ISP_ISMP --out out_isp`<br>`python apex_cli.py pm run --type MAINTENANCE_ITO --out out_ito`<br>`python apex_cli.py pm validate out_si` | 3-Track Baseline-Safe & Execution-Tracked PM Deliverables (static AST + Excel COM, `.docx`/`.hwpx`, PPTX, HTML & `PM1`–`PM8`) |
| `doc` | `python apex_cli.py doc build --demo --out-dir out_doc --stem report --formats md,docx,hwpx`<br>`python apex_cli.py doc validate-hwpx out_doc/report.hwpx`<br>`python apex_cli.py doc validate-docx out_doc/report.docx` | Pure-Python KS X 6101 `.hwpx` (+ `apex58_hancom` round-trip), executive `.docx`, LibreOffice `.pdf` & `apply_content_envelope` |
| `visual` | `python apex_cli.py visual compose-pptx specs.json --out-pptx out.pptx`<br>`python apex_cli.py visual audit-pptx out.pptx --out-dir qa_out`<br>`python apex_cli.py visual build-html payload.json --out-html out.html --mode proposal`<br>`python apex_cli.py visual verify-html out.html --out-dir vp_out` | 9-archetype PPTX (`13` `chrome_style` geometries, `--template` lock), D3 `7.9.2` HTML & LibreOffice/Playwright QA |
| `live-office` | `python apex_cli.py live-office showcase-widgets --out-dir out_live`<br>`python apex_cli.py live-office embed-pptx --spec deck.json --out-pptx out.pptx`<br>`python apex_cli.py live-office embed-xlsx --base-xlsx model.xlsx --widget-html w.html --out-xlsx out.xlsx`<br>`python apex_cli.py live-office validate --path out.pptx`<br>`python apex_cli.py live-office emit-ltsc-job --slides-dir html --out-dir ltsc --mode pphtml` | Opt-in macro-free M365 `we:webextension` (`fa000000210`) embed, 3D Stack & GoalSeek widgets, LTSC manifests |
| `selftest` | `python apex_cli.py selftest --out .verify/selftest` | Run all **58** regression suites (**904** tests) |
| `accept` | `python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json` | Validate **237 / 237** SHA-256 acceptance register (`apex-v7-acceptance-register-v1`) |
| `runtime-v6` | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa`<br>`python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | Compile & verify offline D3 v7.9.2 + Three.js r187 HTML via `file://` across 3 viewports |
| `prepare` | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | Preflight & infographic workorder |
| `build` | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | Candidate slide generation |
| `select` | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | Assemble winning candidates |
| `audit` | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | Audit PPTX/HTML deliverables |
| `orchestrate` | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM / Fuzz suite / Egress policy / Hash-chained audit ledger |
| `live-e2e` | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | Golden E2E pipeline |
| `forensic` / `runtime` / `release` / `motion` / `critic` | `python apex_cli.py forensic rfp.pdf --out out_f`<br>`python apex_cli.py motion --out out_m`<br>`python apex_cli.py critic --pptx out.pptx` | V7.1 RFP forensics, runtime adapters, ZIP security gate, M01–M32 motion & render critic (`apex88`–`apex95`) |
| `standards` | `python apex_cli.py standards discover --board 99852 --board 99860`<br>`python apex_cli.py standards status --source-id LAW-01 --as-of 2026-12-07` | NIA board discovery/sync, CID PDF OCR recovery & law currency verification (`apex96`) |
| `public-plan` | `python apex_cli.py public-plan classify --project proj.json`<br>`python apex_cli.py public-plan final-review --bundle b.json` | `ISP-01`–`17`, `ISMP-01`–`20`, `ISP-R01`–`12` review & `<20B` non-auto-exemption (`apex97`) |
| `public-lifecycle` | `python apex_cli.py public-lifecycle select --project-type SI_BUILD`<br>`python apex_cli.py public-lifecycle freeze --plan p.json --baseline-id BL-1` | `PM.A01`–`PM.F03` 36 processes, RACI, immutable baseline & `STALE` propagation (`apex98`) |
| `public-form` | `python apex_cli.py public-form list`<br>`python apex_cli.py public-form render --form-id FORM-2018-14 --data d.json --out-dir out_f` | 28 official forms + 52 attachments, PII masking & signature-forgery guard (`apex99`) |
| `public-audit` | `python apex_cli.py public-audit inspect --rfp rfp.json --candidates a.hwpx`<br>`python apex_cli.py public-audit audit --artifacts a.json --role-track VENDOR_PREP` | Offline 8-format inspection, 5-track audit controls & `STALE` retest (`apex100`/`102`) |
| `public-cost` | `python apex_cli.py public-cost audit-fee --project-cost 1500000000 --ratebook-version 2026.1`<br>`python apex_cli.py public-cost compare-xlsx --workbook calc.xlsx --use-excel-com` | Pure `Decimal` costing, 6 cost buckets & NIA audit XLSX COM oracle parity (`apex101`) |
| `public-ops` | `python apex_cli.py public-ops playbook --system sys.json --sla-contract sla.json`<br>`python apex_cli.py public-ops visualize --bundle b.json --out-dir out_vis` | `LAW-01` ops/SOP/SLA (`BASELINE_ONLY`), Public AI & N13 `D73`–`D138` visuals (`apex102`) |
| `public-gate` | `python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json`<br>`python apex_cli.py public-gate verify --run-dir runs/nia --out .verify/nia_gate.json` | **333 / 333** NIA acceptance register & `NI01`–`NI48` fail-closed gate (`apex64`/`102`) |

</details>

<details>
<summary><b>2) Quality Gates: G1–G10, Bid Gates B1–B10 &amp; PM Gates PM1–PM8 (Expand)</b></summary>

### Core Cross-Gates (`G1`–`G10`, with V7.0.0 Fail-Closed Upgrades)
| Gate | Focus |
|---|---|
| **G1** | Source/ZIP integrity, locked template byte parity & 100% bidirectional requirement traceability |
| **G2** | Bidirectional source traceability (`SRC-ID`, SHA-256) & zero-middle-dot copy integrity |
| **G3** | Native PPTX editability, Excel-bound `chart1.xml` parity & real RFP scoring integrity |
| **G4** | Numeric anchor cross-check against RFP tokens, copywriting quality & 1:1 synced speaker script |
| **G5** | Pretendard OOXML font binding across `a:latin`/`a:ea`/`a:cs`, overflow, overlap & 8-pair WCAG contrast |
| **G6** | 60-pattern diversity (`PASS_ZERO_SIMILARITY`), 9-archetype PPTX structure & quantitative profile diversity |
| **G7** | Image provenance & Fail-Closed `external_refs_audit` verification (`korean-law-node` separation) |
| **G8** | Layer separation & zero-network D3 v7.9.2 offline HTML (`0` external links, `connect-src 'none'`) |
| **G9** | Composition balance & independent Red Team blocking BOTH `CRITICAL > 0` AND `HIGH > 0` |
| **G10** | Security/SBOM, 3-viewport `file://` QA, Vision Critic & post-write OOXML ZIP leak scan before SHA-256 binding |

### V7.0.0 Bid Release Gates (`B1`–`B10`)
- **B1**: Multi-file & `.docx` RFP forensic parsing (`analyze_rfp_bundle`, scanned PDF warning, 22+ prefixes, summary/detail reconciliation)
- **B2**: 10-section response blueprint per requirement + Anti-Parrot defense
- **B3**: Strict eval table boundary, merged hierarchy, `is_subtotal` deduplication & real weight reconciliation (`UNSPECIFIED_IN_RFP`)
- **B4**: RFP-mandated TOC priority, `max_pages` / `max_presentation_minutes` compliance & deliverable separation
- **B5**: Professional Korean copywriting & zero middle dots in newly written Korean prose
- **B6**: Zero-Fabrication (`[제안사 확인 필요]`) across 7 vendor fact domains + 5-format KB security/BM25
- **B7**: 12-category / 72-profile Visual DNA WCAG AA (`on_accent`/`on_highlight`/`accent`) & CVD pairing
- **B8**: Complete package consistency, Red Team (`CRITICAL=0`, `HIGH=0`) & honest `render_qa.status`
- **B9**: Formal `.docx`/`.hwpx` round-trip verification (`apex58_hancom.extract`), 1:1 speaker script parity & `11_prebid_inquiry_sheet`
- **B10**: `12_pm_plan_annex/` (`PLAN_BASELINE_ONLY`), static Excel formula AST check & optional `apex87` macro-free M365 validation
- **Verdicts**: `SUBMISSION_READY` | `DRAFT_PENDING_VENDOR_EVIDENCE` | `BLOCKED`

### V7.0.0 PM Deliverables Gates (`PM1`–`PM8`)
- **PM1**: Required lifecycle deliverable completeness per track (`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`) incl. `.docx`/`.hwpx` & deep workbooks
- **PM2**: WBS predecessor DAG acyclic (`0` cycles) & Critical Path computed
- **PM3**: Static Excel formula AST audit (`_EXCEL_FUNC_WHITELIST`, range/division-by-zero checks) & `--excel-recalc` (`0` error cells)
- **PM4**: RAID mitigation/verification linkage & CR/CCB/CAB traceability
- **PM5**: RFP/SLA bidirectional traceability into RTM, WBS, and SLA scorecards
- **PM6**: `PLAN_BASELINE_ONLY` zero fake SPI/CPI/progress + `[PENDING_AUDIT]` (zero hardcoded `[PASS]`) + `[제안사 확인 필요]`
- **PM7**: Zero middle dots in newly written Korean text + UTF-8 no-BOM + LF line endings
- **PM8**: Editable Pretendard `pm_report_deck.pptx`, valid `.xlsx` (plus optional macro-free `_interactive.xlsx`), and zero-network `pm_dashboard.html`
- **Verdicts**: `DELIVERY_READY` | `DRAFT_PENDING_VENDOR_CONFIRMATION` | `BLOCKED`

</details>

<details>
<summary><b>3) Troubleshooting &amp; Host Integration Paths (Expand)</b></summary>

- **Quick Environment Diagnosis**: Run `python apex_cli.py doctor`
- **Windows SHA-256 mismatch**: Ensure `.gitattributes` (`* text=auto eol=lf`) is active and run `git add --renormalize .`
- **PDF & Excel dependencies**: Verified with `requirements.txt` (`PyMuPDF>=1.24,<2.0`, `openpyxl>=3.1.2,<4.0`, `python-docx`, `defusedxml`) and `pip check`
- **Host Configs**: Antigravity (`~/.agents/skills/`), Claude Code ([CLAUDE.md](../CLAUDE.md)), Codex ([AGENTS.md](../AGENTS.md), [.codex-plugin/plugin.json](../.codex-plugin/plugin.json)), Gemini CLI ([GEMINI.md](../GEMINI.md)), Cursor ([.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc)), Windsurf ([.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md))

</details>

---

### Related Documentation
- [English README](../README.md) | [한국어 README](../README.ko.md) | [한국어 사용 설명서](USER_GUIDE.ko.md) | [Install Guide](INSTALL.md)
- [V7.0.0 Contract](../skills/consulting-ppt-master/references/v70-contract.md) | [Official V7.0.0 Audit Report](../skills/consulting-ppt-master/references/v70-official-release-audit.md) | [External Reference Register](../skills/consulting-ppt-master/references/external-reference-register.md) | [Host Integrations](../adapters/README.md)
