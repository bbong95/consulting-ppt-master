# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | **Deutsch** | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#vollständiges-35-skill-ökosystem)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#beispiel-2--interaktives-offline-html-deck-v60-d3-v792--threejs-r187)

> **Offizielles Release `v6.0.0`** — Multi-LLM-Framework für Präsentationstechnik (`35` vereinheitlichte Skills) zur Erstellung von Strategieberatungs-Decks, öffentlichen ISP- und Cloud-DR-Ausschreibungsangeboten, geschützten Unternehmensvorlagen, nativen Excel-gebundenen PowerPoint-Diagrammen sowie ohne Netzwerk via `file://` lauffähigen interaktiven D3-v7.9.2- / Three.js-r187-HTML-Lieferobjekten.
>
> 📖 **Ausführliche Schritt-für-Schritt-Handbücher**: [English User Guide](docs/USER_GUIDE.md) · [Koreanisches Handbuch (한국어)](docs/USER_GUIDE.ko.md) — 5-Minuten-Schnellstart, Aufgaben-Eingabekarte, 5 kopierfertige Prompt-Rezepte, vollständige `apex_cli.py`-Referenz, G1–G10-Gates & FAQ.

---

## Architektur & End-to-End-Pipeline

Consulting PPT Master V6.0.0 verbindet forensische Quellenanalyse und bidirektionale Rückverfolgbarkeit (`apex56`, `apex74`, `apex75`), regelbasierte Layout-Synthese mit 60-Muster-Null-Ähnlichkeitsgarantie (`apex76`), Pretendard-OOXML- + Windows-Office-COM- + Hancom-2024-Verifizierung (`apex78`) sowie Offline-`file://`-Dashboards (`apex77`) unter einem anbieterübergreifenden Vision Critic und Sicherheits-Orchestrator (`apex79`).

```mermaid
flowchart LR
    A["Quelldokumente (RFP / HWPX / PDF / XLSX)"] --> B["Forensische Analyse & Rückverfolgbarkeit (apex56 / apex74 / apex75)"]
    B --> C["Storyline & 7-Schichten-Szenenspezifikation (35 Skills)"]
    C --> D["Constraint-Layout & Diversitäts-Engine (apex76)"]
    D --> E["Editierbares natives PPTX (Excel-Diagramme & Pretendard)"]
    D --> F["Offline-HTML-Runtime (D3 v7.9.2 + Three.js r187)"]
    E --> G["Anbieterübergreifender Vision Critic & G1-G10-Gates (apex79)"]
    F --> G
    G --> H["Freigegebene Lieferobjekte + CycloneDX 1.5 SBOM"]
```

---

## Offizielle V6.0.0-Zertifizierungsübersicht

| Prüfsäule | Umfang & gemessenes Ergebnis | Nachweis |
|---|---|---|
| **Pillar A — Vollständige Regression** (`apex60_selftest.py`) | **`35 / 35` Module, `586 / 586` Tests PASS** (`0` Fehler, `0` übersprungen) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — 60-Folien-Diversitätsaudit** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` Seiten, `1,770` Paare bei `threshold <= 8`, `min_distance = 11`, `0 / 60` Warnungen) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — Live-Golden-E2E** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**, `RELEASE_APPROVED`, `secret_leak_scan = CLEAN` (`1376x768`-Host-Visuals, 5-Folien-Live-Vision-Critic `APPROVE`, Windows PowerPoint & Excel 16.0 COM, Hancom 2024, Chrome-`file://`-QA in 3 Viewports `1440x900` / `1024x768` / `390x844`, 12 Lucian-MIT-Komponenten, G1–G10, CycloneDX 1.5 SBOM mit `30` Komponenten, SHA-256-verkettetes Audit-Ledger) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — Abnahmeregister** (`apex64_acceptance.py`) | **`182 / 182` Punkte abgeschlossen** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## Detaillierte Installationsanleitung

### Voraussetzungen

- **Python**: `3.10`–`3.12` (in GitHub Actions CI mit Python `3.12` verifiziert)
- **Git**: aktuelle Version mit Unterstützung für `.gitattributes` (LF-Zeilenenden)
- **Browser-Engine**: Playwright Chromium (`python -m playwright install chromium`) für automatisierte `file://`-QA (`1440x900`, `1024x768`, `390x844`)
- **Optionale Schriftarten**: alle 14 statischen Schnitte (`100, 300, 400, 500, 600, 700, 900`) von **Pretendard** & **Pretendard JP** über `APEX_PRETENDARD_DIR` (rein koreanische Decks benötigen nur die 7 Pretendard-Schnitte)
- **Optionale Office- & KI-Backends**: LibreOffice (`soffice`/`libreoffice`) für PDF-Rasterisierung; Windows Microsoft PowerPoint & Excel (`pywin32` COM) + Hancom Office 2024; OpenAI-/Gemini-API-Schlüssel oder OAuth Codex CLI (`--vision-provider codex-cli`)

### Methode 1 — Git Clone + Lokale CLI (Empfohlen für Entwickler)

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# Optionale Umgebungsvariablen
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# Integrität, 35 Skills und 182/182 SHA-256-Register prüfen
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

# Optionale Umgebungsvariablen
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### Methode 2 — Offizielles Release-ZIP (`v6.0.0`)

1. Laden Sie `consulting-ppt-master-v6.0.0-official.zip` von [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0) herunter.
2. Entpacken Sie das Archiv und installieren Sie die Abhängigkeiten:

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### Methode 3 — Einheitliche globale Multi-LLM-Skill-Installation (`~/.agents/skills/` SSOT)

Installieren Sie alle **35 Skills** einmalig in die zentrale Single Source of Truth (`~/.agents/skills/`) und verknüpfen Sie sie mit allen KI-Assistenten:

| Host / Agent | Integration im Repository | Globaler Skill-Pfad |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + Host-Adapter `image-generator` | `~/.agents/skills/` (direktes SSOT) |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell):**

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

**macOS / Linux (Bash):**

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

## Verifizierte CLI- & Praxisbeispiele

### Beispiel 1 — Quellintegrität, Abnahmeregister & Regressionstest-Suite

```bash
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

<a id="beispiel-2--interaktives-offline-html-deck-v60-d3-v792--threejs-r187"></a>

### Beispiel 2 — Interaktives Offline-HTML-Deck V6.0 (`D3 v7.9.2 + Three.js r187`)

```bash
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### Beispiel 3 — Beratungs-Deck-Pipeline (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### Beispiel 4 — Enterprise-Governance, CycloneDX SBOM, Fuzzing & Hash-Ledger

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### Beispiel 5 — Golden-E2E-Gesamtpipeline (`live-e2e`)

```bash
# Kostenfreier lokaler Verifizierungsmodus (COM / Hancom / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# Vollständiger Live-Lauf mit OAuth Codex CLI Vision Critic
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### Beispiel 6 — Natürlichsprachliche Prompts für KI-Agenten

1. **Öffentliches Cloud-DR- / ISP-Angebot**:
   > *„Analysiere `rfp.hwpx`, `budget.xlsx` und `dr-spec.pdf` mit `consulting-ppt-master` (`source-storyboard`, `data-storytelling`, `architecture-visualizer`, `dual-render-studio`). Erstelle ein editierbares 25-Folien-PPTX mit Excel-gebundenen Diagrammen und Pretendard-Typografie sowie ein offline per `file://` nutzbares D3-v7.9.2- + Three.js-r187-HTML-Deck und führe das G1–G10-Audit aus.“*
2. **Vorstands-Strategiedeck auf Basis geschützter Unternehmensvorlage**:
   > *„Wende `apex-execution-core` und `design-diversity-engine` auf die geschützte Vorlage `corp-template.pptx` und `financials.xlsx` an, erstelle ein 16-Folien-Q4-Vorstandsdeck mit 0 Ähnlichkeitswarnungen und schließe die Prüfung über den anbieterübergreifenden Vision Critic ab.“*
3. **Forensisches Audit & visuelles Redesign bestehender PPTX-Dateien**:
   > *„Prüfe `draft-deck.pptx` mit `pptx-quality-audit` und `visual-qa-engine`, behebe Überlappungen und Textabschneidungen automatisch via `apex76_layout_diversity.py`, ersetze statische Bilddiagramme über `chart-craft-director` durch editierbare OOXML-Diagramme und exportiere einen PDF- und HTML-Prüfbericht.“*

---

## Vollständiges 35-Skill-Ökosystem

| Kategorie | Enthaltene Skills (`skills/*/SKILL.md`) |
|---|---|
| **Orchestrierung & Kern** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Dramaturgie & Text** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Art Direction & Visuelle Systeme** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografiken, Diagramme & Charts** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Motion, Web-Runtime & Dual-Render** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Produktion & Release-Qualitätstore** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Zentrale V6.0.0-Engine-Module (`skills/consulting-ppt-master/scripts/`)

| Modul | Hauptaufgabe |
|---|---|
| `apex74_workbook_binding.py` | RC16-Excel-Arbeitsmappen-/-Diagrammbindung, Pretendard-OOXML-Font-Injektion, `chart1.xml`-Parität |
| `apex75_consulting_intel.py` | Tiefenanalyse von Beratungsquellen (RFP / PDF / XLSX / HWP·HWPX) & Hancom-Office-2024-Prüfung |
| `apex76_layout_diversity.py` | Constraint-Solver, autonome Überlappungs-/Überlaufreparatur & 60-Folien-Null-Ähnlichkeitsprüfung |
| `apex77_runtime_v6.py` | Eigenständiger `file://`-HTML-Compiler & Playwright-3-Viewport-QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | 14-Schnitte-Pretendard-Metrik-Engine & Windows PowerPoint / Excel 16.0 COM-Automatisierung |
| `apex79_live_ai_orchestrator.py` | DAG-Orchestrator, Vision Critic, CycloneDX 1.5 SBOM, Fuzzing, Egress-Richtlinie & Hash-verkettetes Audit-Ledger |

---

## Fehlerbehebung & weiterführende Dokumentation

- **SHA-256-Abweichung unter Windows**: Stellen Sie sicher, dass `.gitattributes` (`* text=auto eol=lf`) aktiv ist, und führen Sie bei lokalen CRLF-Änderungen `git add --renormalize .` aus.
- **Abweichung bei PDF-Tabellenextraktion**: `requirements.txt` fixiert `PyMuPDF>=1.24,<2.0`, um deterministische Vektor- und Tabellenextraktion zu gewährleisten.
- **Fehlender Playwright-Browser**: Führen Sie nach Installation der Python-Pakete `python -m playwright install chromium` aus.
- **Dokumentation**: [Benutzerhandbuch (EN)](docs/USER_GUIDE.md) · [Benutzerhandbuch (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [Offizielles Release `v6.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
