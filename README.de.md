# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | **Deutsch** | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#vollständiges-39-skill-ökosystem)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12-kategorien-72-profile-design-matrix)

> **Offizielles Release `v6.1.0`** — Multi-LLM-Framework (`39` vereinheitlichte Skills) für Strategiepräsentationen, Ausschreibungsangebote (`RFP-to-Proposal`) und Projektmanagement-Lieferobjekte (`PM`). Erweitert das editierbare PPTX- und Offline-`file://`-HTML-Studio von V6.0.0 um die **15-Engine-RFP-Angebots-Suite (`apex80`–`apex82`)**, eine **thematisch gegliederte 12-Kategorien-/72-Profile-WCAG-2.1-AA-Design-Matrix (`apex83`)** sowie eine **3-Track-PM-Lieferobjekt-Engine (`apex84`: `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)** mit echten Excel-Formeln, Pretendard-PPTX-Decks und Offline-HTML-Dashboards.
>
> 📖 **Ausführliche Benutzerhandbücher**: [English User Guide](docs/USER_GUIDE.md) | [Koreanisches Handbuch (한국어)](docs/USER_GUIDE.ko.md) — 5-Minuten-Schnellstart, 1-Satz-RFP- & PM-Prompts, `apex_cli.py`-Referenz (12 Unterbefehle), `G1`–`G10` / `B1`–`B8` / `PM1`–`PM8`-Gates & FAQ.

---

## Was ist neu in V6.1.0

1. **RFP-to-Proposal 15-Engine-Suite (`apex80`, `apex81`, `apex82`)**:
   - **Forensisches 9-Domänen-RFP-Parsing**: Vollständige Extraktion von Fließtext, Tabellen, Fußnoten und Anhängen über 9 Domänen plus Lücken-, Konflikt- und Mehrdeutigkeitsanalyse.
   - **Atomare Zerlegung & Anti-Parrot-Schutz**: Zerlegung in atomare `SUB-*`-Teilbedingungen, verpflichtender **10-Abschnitte-Antwort-Blueprint** und Copy-Paste-Erkennung (`detect_rfp_parrot`).
   - **Echte Gewichtungsprüfung & Zero-Fabrication**: Keine erfundenen Bewertungsgewichte (`UNSPECIFIED_IN_RFP` bei fehlender Angabe); ungeprüfte Anbieter-Nachweise über 7 Faktenbereiche werden strikt als `[제안사 확인 필요]` getrennt.
   - **13-Ordner-`PROPOSAL_KNOWLEDGE_BASE/` & Leak-Scanner**: Standardisiertes Manifest (`kb_manifest.json`), Aktualitäts-/Domänenprüfung (`validate_kb_reuse`), `.gitignore`-Schutz und `scan_public_repo_leak` für PII/Geheimnisse.
   - **Red Team + Fail-Closed-Release-Gate (`G1`–`G10` + `B1`–`B8`)**: Ein Befehl (`python apex_cli.py proposal run <rfp> --out <dir>`) erzeugt alle **10 Lieferobjekte (16 Dateien)** mit striktem Urteil (`SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE` oder `BLOCKED`).
2. **12-Kategorien- / 72-Profile-Design-Matrix (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`CAT-01`..`CAT-12`, `D01`..`D72`) zu **72 / 72 WCAG 2.1 AA (>= 4.5:1)** geprüft (`0` Kontrastfehler), 100 % abwärtskompatibel zu `D01`..`D10` (`elite-design-profiles.json`), inklusive Multi-Profil-Pairing (`pair-for-proposal`) sowie `DESIGN.md`- und `studio_theme`-Export.
3. **3-Track-Projektmanagement-Engine (`apex84_pm_deliverables.py`, `project-management-deliverables`)**:
   - Komplette Lebenszyklus-Lieferobjekte für **Systemaufbau (`SI_BUILD`)**, **ISP/ISMP-Beratung (`ISP_ISMP`)** und **Wartung/Betrieb (`MAINTENANCE_ITO`)**.
   - Generiert **formelgestützte Excel-Arbeitsmappen** (`365` geprüfte Live-Formeln über alle 3 Tracks ohne Fehlerzellen: WBS/EVM SPI & CPI, RTM, RAID, ISP-Prioritätsmatrix, 6-Blatt-ITSM-Register, gewichtete SLA-Scorecard), editierbares Pretendard-`pm_report_deck.pptx`, netzwerkfreies `pm_dashboard.html` und Fail-Closed-`PM1`–`PM8`-Gate.

---

## Architektur & End-to-End-Pipeline

```mermaid
flowchart LR
    A["Quelldokumente (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9-Domänen-RFP-Forensik & SUB-* (apex56 / apex75 / apex80 / apex81)"]
    B --> C["Storyline, 72-Profile-Matrix & 39 Skills (apex83)"]
    C --> D["Constraint-Layout & 60-Muster-Diversität (apex76)"]
    D --> E["10-Lieferobjekte-Angebotspaket (apex82: PPTX / HTML / RTM / Red Team)"]
    D --> F["3-Track-PM-Paket (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed-Gates: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["Freigegebene Lieferobjekte + CycloneDX 1.5 SBOM"]
```

---

## Offizielle V6.1.0-Zertifizierungsübersicht

| Prüfsäule | Umfang & verifiziertes Ergebnis | Nachweis |
|---|---|---|
| **Pillar A — 40-Suite-Regression** (`apex60_selftest.py`) | **`40 / 40` Suites, `697 / 697` Tests PASS** (`0` Fehler, `0` übersprungen; `586` V6.0.0 + `111` V6.1.0: `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — 12-Kat. / 72-Profile-Audit** (`apex83_design_profiles.py`) | **`12 / 12` Kategorien (`CAT-01`..`CAT-12`), `72 / 72` Profile (`D01`..`D72`)**, `72 / 72` WCAG 2.1 AA >= 4.5:1 PASS (`0` Kontrastfehler) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — 15-Engine-RFP-E2E** (`apex82_proposal_deliverables_gate.py`) | **`10` Lieferobjekte (`16` Dateien)**, editierbares Pretendard-PPTX (`01_detailed` 9 Folien / 77 Formen, `03_bid` 8 Folien / 85 Formen), Offline-HTML ohne externe Links, Red Team `CRITICAL 0 / HIGH 0`, `G1`–`G10` & `B1`–`B8` alle PASS (`DRAFT_PENDING_VENDOR_EVIDENCE`, 7 `[제안사 확인 필요]` getrennt) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — 3-Track-PM-E2E** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**, **`365` Live-Excel-Formeln** (`0` Fehler): `SI_BUILD` (15 Dateien / 115 Formeln), `ISP_ISMP` (14 Dateien / 119 Formeln), `MAINTENANCE_ITO` (15 Dateien / 131 Formeln), 5-Folien-PPTX, Offline-HTML, `PM1`–`PM8` alle PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — Erhaltene V6.0.0-Baseline** (`apex76` / `apex79`) | 60-Folien-Diversität `PASS_ZERO_SIMILARITY` (`min_distance = 11`, `0` Warnungen) + Live-Golden-E2E `FULL_LIVE_E2E_PASS` + 4 originale Demo-PPTX-Dateien unverändert | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — 207-Punkte-Abnahmeregister** (`apex64_acceptance.py`) | **`207 / 207` abgeschlossen** (`182` V6.0.0 + `V61-001`..`V61-025`; `VERIFIED_SCOPE: 191`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, Schema `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="12-kategorien-72-profile-design-matrix"></a>

## 12-Kategorien- / 72-Profile-Design-Matrix

Alle 72 Profile in [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) sind nach WCAG 2.1 AA (>= 4.5:1) geprüft.

| Kategorie-ID | Themenkategorie | Bereich | Anzahl | Hauptanwendungsfälle |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Vorstandsvorlagen, ISP-Beratung, Governance (`elite-design-profiles.json`-kompatibel) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Öffentliche RFP-Ausschreibungen, Compliance-Matrizen, E-Government, Smart Cities |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Cloud-Native-Architektur, DevOps-Plattformen, verteilte DR-Infrastruktur |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Foundation Models, GPU-Cluster, agentische KI-Workflows, autonome Systeme |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Zahlungsverkehr, Institutional Banking, digitale Assets, Investor Relations |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Forschungsberichte, Dossiers, Fachzeitschriften, Schweizer Typografie-Raster |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B-SaaS-Produkte, kollaborative Workspaces, Telemetrie-Analysen |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Klinische Studien, Pharma-F&E, Krankenhaus-EMR, Genomik & Patientenversorgung |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automotive, Luft- und Raumfahrt, Smart Factories, Clean Energy ESG, Fabs |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Konsumentenplattformen, Hospitality, Kreativagenturen, Luxus-Retail |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Echtzeit-OLAP-Dashboards, BI-Reporting, Observability & Daten-Explainer |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Signature-Cover, Dark Glass, taktile Oberflächen & Keynotes |

---

## Schnellinstallation & verifizierte CLI-Beispiele

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium
python ci/check_source.py --require-original

# 1. 10-Lieferobjekte-RFP-Angebotspaket (16 Dateien) & KB-Audit
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. 12-Kategorien- / 72-Profile-Design-Matrix
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. 3-Track-PM-Lieferobjekte & PM1-PM8-Gate
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. 207-Punkte-Register & 40 Regressions-Suites (697 Tests)
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

### 1-Satz-Prompts für KI-Agenten

1. **Komplettes RFP-Angebotspaket in 1 Satz**:
   > *„`@consulting-ppt-master` Analysiere das angehängte RFP und erstelle ein einreichungsfertiges 10-Lieferobjekte-Angebotspaket inklusive Red-Team-Review und `B1`–`B8`- / `G1`–`G10`-Gate-Prüfung.“*
2. **3-Track-PM-Lieferobjekte in 1 Satz**:
   > *„`@project-management-deliverables` Erstelle das vollständige PM-Lieferobjekte-Paket (`SI_BUILD`, `ISP_ISMP` oder `MAINTENANCE_ITO`) mit Live-Excel-Formeln, Pretendard-PPTX, Offline-HTML-Dashboard und `PM1`–`PM8`-Prüfung.“*

---

<a id="vollständiges-39-skill-ökosystem"></a>

## Vollständiges 39-Skill-Ökosystem

| Kategorie | Enthaltene Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestrierung & Kern** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP-Angebot, KB, 72 Profile & PM (V6.1.0)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **Dramaturgie & Text** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visuelle Systeme** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografiken, Diagramme & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web-Runtime & Dual-Render** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Produktion & Release-Qualitätstore** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Zentrale V6.0.0–V6.1.0-Engine-Module (`skills/consulting-ppt-master/scripts/`)

| Modul | Hauptaufgabe |
|---|---|
| `apex74`–`apex79` | Excel-Bindung, Quellenanalyse, 60-Folien-Diversitäts-Layout, Offline-HTML (`file://`), Pretendard / Office COM, Vision Critic & SBOM |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 Engines 1–5**: 9-Domänen-RFP-Parsing, `SUB-*`-Zerlegung, 10-Abschnitte-Blueprint, Anti-Parrot, Gewichtungsprüfung & Zero-Fabrication |
| `apex81_proposal_kb_builder.py` | **V6.1.0 Engines 6–10**: 13-Ordner-KB, Aktualitätsprüfung, PII-Leak-Scanner, 6-Domänen-Technikdesign & Methodik/Kosten |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 Engines 11–15**: 10-Lieferobjekte-Paket (16 Dateien), editierbares PPTX, Offline-HTML, Q&A, Red Team & `B1`–`B8` + `G1`–`G10` |
| `apex83_design_profiles.py` | **V6.1.0 Design Director**: 12-Kategorien-/72-Profile-WCAG-AA-Matrix, Multi-Profil-Pairing, `DESIGN.md`- & `studio_theme`-Export |
| `apex84_pm_deliverables.py` | **V6.1.0 3-Track-PM-Engine**: `SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`, Live-Excel-Formeln, Pretendard-PPTX, Offline-HTML & `PM1`–`PM8` |

---

## Weiterführende Dokumentation

[Benutzerhandbuch (EN)](docs/USER_GUIDE.md) | [Benutzerhandbuch (KO)](docs/USER_GUIDE.ko.md) | [V6.1.0-Vertrag](skills/consulting-ppt-master/references/v61-contract.md) | [V6.1.0-Audit](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Offizielles Release `v6.1.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
