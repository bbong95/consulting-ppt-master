# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | **Deutsch** | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#vollständiges-42-skill-ökosystem)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#24-kategorien-144-profile-design-matrix)

> **Offizielles Release `v7.0.0` + `v7.1.0-nia-ec` NIA Public IT Engine (Engineering Candidate)** — Bewahrt die zertifizierte `v7.0.0`-Basis (`42` Basis-Skills, `237` Abnahme-IDs, `7` Kern-Assets) und erweitert sie auf **`52` vereinheitlichte Skills**, **`58` Regressions-Suites (`apex01`–`apex102`, `904` Tests PASS)**, **`333` Abnahme-IDs (inkl. `NI01`–`NI48`)**, **`24` Kategorien / `144` Visual-DNA-Profile** und **`29` CLI-Unterbefehle (inkl. `8` NIA-Befehle)**.
>
> 📖 **Ausführliche Benutzerhandbücher**: [English User Guide](docs/USER_GUIDE.md) | [Koreanisches Handbuch (한국어)](docs/USER_GUIDE.ko.md) | [V7.1.0-NIA-Vertrag](skills/consulting-ppt-master/references/v71-nia-contract.md)

---

## Was ist neu in V7.1.0-NIA (`apex88`–`apex102`)

1. **NIA-Standards-KB & Gesetzesprüfung (`apex96`, `standards`)**: Synchronisation der NIA-Boards (`99852`, `99860`, `99953`), CID-PDF-OCR-Wiederherstellung und `LOC-01`–`LOC-03` SHA-256-Prüfung.
2. **ISP/ISMP-Methodik & 9. Ausg. 2025.12 Cloud-First (`apex97`, `public-plan`)**: `ISP-01`–`17`, `ISMP-01`–`20`, `ISP-R01`–`12` inkl. Sperre automatischer `<20 Mrd. KRW`-Ausnahmen (`CONDITIONAL_REVIEW_REQUIRED`).
3. **36-Prozess-E-Gov-Lebenszyklus (`apex98`, `public-lifecycle`)**: `PM.A01`–`PM.F03` (`F00` Dauerprozess), RACI, unveränderliche Baseline-Snapshots & `STALE`-Kaskade.
4. **28 offizielle Formulare & Offline-8-Format-Prüfung (`apex99`, `apex100`, `public-form`, `public-audit`)**: PII-Maskierung, Signaturfälschungsschutz, editierbarer `.docx`/`.hwpx`/`.xlsx`-Export und deterministische Offline-Evidenz ohne KI.
5. **Reine `Decimal`-Kosten & Excel-COM-Auditgebühren-Parität (`apex101`, `public-cost`)**: 6 getrennte Kosten-Buckets, `2021.1`–`2026.1`-Tarife und 40-Vektor-Excel-COM-Parität gegen offizielle NIA-XLSX (0 Abweichungen).
6. **5-Rollen-Audit, LAW-01 SLA, Public AI, N13-Visualisierung & `NI01`–`NI48`-Gate (`apex102`, `public-ops`, `public-gate`)**: Erzwingt `BASELINE_ONLY` ohne Istwerte, bindet `D73`–`D138` und prüft Fail-Closed.

---

## Was ist neu in V7.0.0 (Bewahrte offizielle Basis)

1. **Multi-File-RFP-to-Proposal-Engine (`apex80`, `apex81`, `apex82`)**:
   - **Multi-File- & `.docx`-RFP-Bündel (`analyze_rfp_bundle`)**: Parst `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md` und `.txt` gemeinsam, führt mehrseitige PDF-Tabellen zusammen, meldet `ocr_required` bei gescannten PDFs und erkennt `cross_doc_conflicts`.
   - **22+ E-Gov-Präfixe, Bewertungshierarchie & Umfangs-/Zeitlimits (`P0-1`–`P0-3`)**: Erkennt `CNR`/`ACR`/`PSR` (22+ Präfixe) inkl. Summen-/Detail-Abgleich, schützt Bewertungstabellen vor Vermischung (`is_subtotal`, Roh-/Gewichtungsabgleich) und erzwingt `max_pages` / `max_presentation_minutes`.
   - **Pre-Bid-Fragebogen, 5-Format-KB, 1:1-Skript & Fail-Closed-Gates (`B1`–`B10` + `G1`–`G10`)**: Erstellt `11_prebid_inquiry_sheet.{xlsx,md,json}`, durchsucht 5 Binärformate + `.meta.json` via koreanischem Synonym-BM25 & `korean-law-node`, synchronisiert `05_presenter_script` 1:1 mit `03_bid_presentation.pptx`, fügt `12_pm_plan_annex/` an, blockiert Red-Team-`CRITICAL` UND `HIGH` (`G9`) und scannt alle OOXML-ZIP-Inhalte nach dem Schreiben auf Leaks (`G10`).
2. **12-Kategorien- / 72-Profile-True-Visual-DNA (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`apex-design-profiles-v70`) liefert für alle 72 Profile (`CAT-01`..`CAT-12`, `D01`..`D72`) `visual_dna` (`72` eindeutige Hintergründe, `67` Akzente, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` Pretendard-Schriftpaare, `0` Duplikate), 8-Paar-WCAG-2.1-AA-Kontrast und CVD-Trennung (`Delta-E >= 15.0`).
3. **Formal-Document-Publisher (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - Erstellt reines Python-**KS X 6101 `.hwpx`** (Round-Trip-geprüft über `apex58_hancom.extract`), Executive-**`.docx`**, ehrliches LibreOffice-**`.pdf`** sowie LLM-`apply_content_envelope`.
4. **9-Archetyp-Visual-Render-Bridge (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - Erzeugt 9 native PPTX-Archetypen (`13` `chrome_style`-Geometrien, Auto-Pagination, `--template`-Lock) und **D3 `7.9.2`**-Offline-HTML (`connect-src 'none'`, dynamisches Pro-Folie-Theme, 9 `motion-*`-Klassen) mit LibreOffice- + Playwright-3-Viewport-QA.
5. **Baseline-sichere 3-Track-PM-Engine & statischer Excel-AST (`apex84_pm_deliverables.py`)**:
   - Trennt `PLAN_BASELINE_ONLY` (Standard: `ev=0.0`, `ac=0.0`, `[PENDING_AUDIT]` ohne hartcodiertes `[PASS]`) von `EXECUTION_TRACKING` (`--actuals`). Liefert tiefgehende `.docx`/`.hwpx`/`.xlsx`-Pakete für `SI_BUILD`, `ISP_ISMP` und `MAINTENANCE_ITO` inkl. statischem Excel-Formel-AST-Auditor + `--excel-recalc`.
6. **Optionale makrofreie M365-Live-Office-Einbettung (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - Bettet `we:webextension` (`fa000000210`) + `mc:AlternateContent` + HiDPI-PNG-Fallback in `.pptx`/`.xlsx` ein (`0` VBA-Makros, `0` `<iframe>`, `0` externe URLs, Excel-`+ > 8000`-Chunk-Guard, `defusedxml`), inkl. 3D-Stack-, What-If-GoalSeek-Widgets und LTSC-Manifesten (`Krocean/*` MIT-Attribution).
7. **Vereinheitlichte 16-Befehl-CLI & `doctor`-Diagnose (`apex_cli.py`)**:
   - Neu: `doc`, `visual`, `live-office` und `doctor`.

---

## Architektur & End-to-End-Pipeline

```mermaid
flowchart LR
    A["Multi-File RFP (.pdf/.hwpx/.docx/.xlsx) + 5-Format-KB"] --> B["RFP-Forensik, Pre-Bid & BM25/Law (apex80 / apex81)"]
    B --> C["72 Visual DNA & 42 Skills (apex83)"]
    C --> D["9-Archetyp-PPTX + D3 v7.9.2 HTML (apex86) & .docx/.hwpx (apex85)"]
    D --> E["Angebotspaket + 1:1-Skript + PM-Anhang (apex82) & 3-Track-PM (apex84)"]
    E --> F["Optionale makrofreie M365-Einbettung (apex87)"]
    E --> G["Fail-Closed-Gates: G1-G10 + B1-B10 + PM1-PM8 + OOXML-ZIP-Scan"]
    F --> G
    G --> H["Freigegebene Lieferobjekte + 237/237-Register + SBOM"]
```

---

## Offizielle V7.0.0-Zertifizierungsübersicht

| Prüfsäule | Umfang & verifiziertes Ergebnis | Nachweis |
|---|---|---|
| **Pillar A — 43-Suite-Regression** (`apex60_selftest.py`) | **`43 / 43` Suites, `817 / 817` Tests PASS** (`0` Fehler, `0` übersprungen; `586` V6.0.0 + `231` über `test_apex80`..`test_apex87`) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — 12-Kat. / 72-Profile-Visual-DNA** (`apex83_design_profiles.py`) | **`12 / 12` Kategorien, `72 / 72` Profile**: `72` Hintergründe, `67` Akzente, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` Schriftpaare, `0` WCAG/CVD-Fehler; HTML (`178.157` B) & PPTX (`91.079` B) Showcases | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — Multi-File-RFP-Fullstack-E2E** (`apex82`–`apex87`) | 4-Format-Bündel, `34` Anforderungen / `11` Präfixe, `7` Kriterien, `3` Pre-Bid-Fragen, `30` Dateien + `12_pm_plan_annex/` (`13`), PPTX (`42` & `44` Folien) `VISUAL_RENDER_VERIFIED`, D3 `7.9.2` HTML `PLAYWRIGHT_3VP_PASS`, `.docx` `5/5`, `.hwpx` `3/3`, Red Team `critical 0 / high 0`, `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — 3-Track-PM-Fullstack-E2E** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` in `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`), **`1.478` Excel-Formeln** (`EXCEL_RECALC_PASS`), `INTERACTIVE_XLSX_VALID`, `VISUAL_RENDER_VERIFIED` PPTX, `PLAYWRIGHT_3VP_PASS` HTML | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — V6.0.0-Baseline & `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | 60-Folien-Diversität `PASS_ZERO_SIMILARITY` + Golden-E2E `FULL_LIVE_E2E_PASS` + `doctor` `CORE_READY` (`Python 3.13.2`, `14` Pretendard, LibreOffice `26.2.2.2`, Playwright, Windows COM) + 4 Demo-PPTX intakt | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — 237-Punkte-Abnahmeregister** (`apex64_acceptance.py`) | **`237 / 237` abgeschlossen** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0; `VERIFIED_SCOPE: 221`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, Schema `apex-v7-acceptance-register-v1`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### V7.1.0 + NIA Integrierte Verifizierung

| Säule | Umfang & Ergebnis | Nachweis |
|---|---|---|
| **58-Suite-Regression** (`apex60_selftest.py`) | **`58 / 58` Suites, `904 / 904` Tests PASS** (`0` Fehler, `0` übersprungen; `40` CI-Module in GitHub Actions) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **24-Kat. / 144-Profile Visual DNA Atlas** (`apex83` / `apex91`) | **`24 / 24` Kategorien, `144 / 144` Profile (`D01`–`D144`)**, `432` Quellenbindungen, `M01`–`M32` Motion, CLI `--v71` / `--all` | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52 Skills, 333 IDs & Excel-COM-Orakel** (`apex96`–`102`) | **`52` Skills** (`42` Basis + `10` NIA), **`333` Abnahme-IDs** (inkl. `NI01`–`NI48`), **`0 / 120` Excel-COM-Abweichungen** vs. NIA `AUD-01`–`03` | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="24-kategorien-144-profile-design-matrix"></a>

## 24-Kategorien- / 144-Profile-Visual-DNA-Matrix (`D01`–`D144`)

Vereint die 72 Basisprofile in [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) (`CAT-01`–`12`, `D01`–`D72`) mit den 72 erweiterten Domänen- und NIA-Profilen in [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) (`CAT-13`–`24`, `D73`–`D144`) (`python apex_cli.py profiles categories --v71`).

| Kategorie-ID | Themenkategorie | Bereich | Anzahl | Hauptanwendungsfälle |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Vorstandsvorlagen, ISP-Beratung, Governance |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Öffentliche RFP-Ausschreibungen, Compliance, E-Government |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Cloud-Native-Architektur, DevOps, verteilte DR-Infrastruktur |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Foundation Models, GPU-Cluster, agentische KI-Workflows |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Zahlungsverkehr, Institutional Banking, IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Forschungsberichte, Dossiers, Schweizer Typografie-Raster |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B-SaaS-Produkte, kollaborative Workspaces, Telemetrie |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Klinische Studien, Pharma-F&E, Krankenhaus-EMR, Genomik |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automotive, Luftfahrt, Smart Factories, Clean Energy ESG |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Konsumentenplattformen, Hospitality, Luxus-Retail |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Echtzeit-OLAP-Dashboards, BI-Reporting, Observability |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Signature-Cover, Dark Glass, Keynotes |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | NIA-ISP/ISMP-Masterpläne, As-Is/To-Be, Cloud-First-Migration |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | Katastrophenschutz, DR-Topologie, RTO/RPO-Notfallbetrieb |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | Zero Trust, ISMS-P/Datenschutz-Kontrollen, SOC-Telemetrie |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | Data Lineage, Qualitätskataloge, Open-Data-Plattformen |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | E-Gov-Rechtsaudits, Vergaberecht, Public-AI-Compliance |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | EdTech-Plattformen, Forschungsanträge, Methodik-Dossiers |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | Sozialsysteme, regionale Gesundheit, barrierefreie UIs |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | Smart Grid, ESG-Dekarbonisierung, Umweltmonitoring |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | Öffentliche Haushalte, FP/MM/Prüfungsgebühren-TCO |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | Bürger-Journeys, digitale Verwaltungsmodernisierung, UX |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | 36-Prozess-PMO, SLA/EVM-Kontrolltürme, Audit-Verfolgung |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | Dokumentar-Keynotes, Architektur-Monochrom, WebGL-Kosmos |

---

## Schnellinstallation & verifizierte CLI-Beispiele

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium

# 1. Diagnose, Integrität, Register 237/285/333 & 58 Suites (904 Tests)
python apex_cli.py doctor
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. Multi-File-RFP-Angebotspaket & B1-B10 + G1-G10
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. 24-Kat. / 144 Visual DNA & Baseline-sichere 3-Track-PM-Lieferobjekte
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. Formale Dokumente (.docx/.hwpx), Visual Bridge (9 Archetypen/D3), makrofreies M365-Embed
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

---

<a id="vollständiges-42-skill-ökosystem"></a>

## Vollständiges 52-Skill-Ökosystem (42 Basis + 10 NIA)

| Kategorie | Enthaltene Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestrierung & Kern** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP, KB, Visual DNA, PM, Docs, Visual Bridge & Live Office (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **NIA-Standards, Methodik, Lebenszyklus, Formulare, Prüfung, Kosten & Audit (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **Dramaturgie & Text** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visuelle Systeme** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografiken, Diagramme & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web-Runtime & Dual-Render** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Produktion & Release-Qualitätstore** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Zentrale V6.0.0–V7.0.0-Engine-Module (`skills/consulting-ppt-master/scripts/`)

| Modul | Hauptaufgabe |
|---|---|
| `apex74`–`apex79` | Excel-Bindung, Quellenanalyse, 60-Folien-Diversitäts-Layout, Offline-HTML, Pretendard / Office COM, Vision Critic & SBOM |
| `apex80`–`apex82` | Multi-File- & `.docx`-RFP-Bündel, Pre-Bid-`.xlsx`, 5-Format-KB + BM25 + Gesetz-Hook, 1:1-Skript, PM-Anhang, OOXML-ZIP-Scan, `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | 12-Kat. / 72-Profile True Visual DNA, 8-Paar WCAG AA & CVD `Delta-E >= 15.0` |
| `apex84_pm_deliverables.py` | 3-Track-PM-Engine (`PLAN_BASELINE_ONLY` vs. `EXECUTION_TRACKING`, `[PENDING_AUDIT]`, `.docx`/`.hwpx`/`.xlsx`) & statischer Excel-AST-Auditor |
| `apex85_formal_doc_engine.py` | Publisher für KS X 6101 `.hwpx`, `.docx`, `.pdf` & `apply_content_envelope` |
| `apex86_visual_bridge.py` | 9-Archetyp-PPTX (`13` `chrome_style`, Auto-Pagination, `--template`-Lock) & D3 `7.9.2` HTML |
| `apex87_live_office_embed.py` | Makrofreie M365-`we:webextension`-Einbettung, 3D-Stack & GoalSeek, LTSC-Manifeste (`Krocean/*` MIT) |

---

## Weiterführende Dokumentation

[Benutzerhandbuch (EN)](docs/USER_GUIDE.md) | [Benutzerhandbuch (KO)](docs/USER_GUIDE.ko.md) | [V7.0.0-Vertrag](skills/consulting-ppt-master/references/v70-contract.md) | [V7.0.0-Audit](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [Externes Referenzregister](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Offizielles Release `v7.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
