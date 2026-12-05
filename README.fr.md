# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | **Français** | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#écosystème-complet-des-35-compétences)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#exemple-2--présentation-html-interactive-hors-ligne-d3-v792--threejs-r187)

> **Version officielle `v6.0.0`** — Framework d'ingénierie de présentations multi-LLM (`35` compétences unifiées) conçu pour les supports de conseil stratégique, les propositions publiques ISP / Cloud DR, les modèles d'entreprise verrouillés, les graphiques PowerPoint natifs liés à Excel et les livrables HTML interactifs D3 v7.9.2 / Three.js r187 exécutables hors ligne via `file://`.
>
> 📖 **Guides d'utilisation détaillés étape par étape** : [English User Guide](docs/USER_GUIDE.md) · [Guide complet coréen (한국어)](docs/USER_GUIDE.ko.md) — démarrage en 5 minutes, fiche de mission, 5 modèles de prompts prêts à copier, référence complète `apex_cli.py`, portes G1–G10 et FAQ.

---

## Architecture et pipeline de bout en bout

Consulting PPT Master V6.0.0 unifie l'analyse forensique et la traçabilité des sources (`apex56`, `apex74`, `apex75`), la synthèse de mises en page sous contraintes garantissant zéro similarité sur 60 modèles (`apex76`), la vérification Pretendard OOXML + Windows Office COM + Hancom 2024 (`apex78`) et les tableaux de bord HTML hors ligne `file://` (`apex77`), sous le contrôle d'un orchestrateur de sécurité et d'un Vision Critic multi-fournisseurs (`apex79`).

```mermaid
flowchart LR
    A["Documents sources (RFP / HWPX / PDF / XLSX)"] --> B["Extraction forensique & traçabilité (apex56 / apex74 / apex75)"]
    B --> C["Narration & spécification 7 couches (35 Skills)"]
    C --> D["Moteur de mise en page & diversité (apex76)"]
    D --> E["PPTX natif éditable (Graphiques Excel & Pretendard)"]
    D --> F["Runtime HTML hors ligne (D3 v7.9.2 + Three.js r187)"]
    E --> G["Vision Critic multi-fournisseurs & Portes G1-G10 (apex79)"]
    F --> G
    G --> H["Livrables certifiés + SBOM CycloneDX 1.5"]
```

---

## Synthèse de certification officielle V6.0.0

| Pilier de certification | Périmètre et résultats mesurés | Preuves |
|---|---|---|
| **Pillar A — Suite complète de régression** (`apex60_selftest.py`) | **`35 / 35` modules, `586 / 586` tests PASS** (`0` échec, `0` ignoré) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — Audit de diversité sur 60 modèles** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` pages, `1,770` paires au seuil `threshold <= 8`, `min_distance = 11`, `0 / 60` alerte) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — E2E complet en conditions réelles** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**, `RELEASE_APPROVED`, `secret_leak_scan = CLEAN` (visuels générés `1376x768`, Vision Critic multi-fournisseurs sur 5 diapositives `APPROVE`, Windows PowerPoint & Excel 16.0 COM, Hancom 2024, QA Chrome `file://` sur 3 écrans `1440x900` / `1024x768` / `390x844`, 12 composants Lucian MIT, portes G1–G10, SBOM CycloneDX 1.5 à `30` composants, registre d'audit chaîné SHA-256) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — Registre d'acceptation** (`apex64_acceptance.py`) | **`182 / 182` éléments résolus** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## Guide d'installation détaillé

### Prérequis

- **Python** : `3.10`–`3.12` (validé sous Python `3.12` dans GitHub Actions CI)
- **Git** : version récente prenant en charge `.gitattributes` (fins de ligne LF)
- **Moteur navigateur** : Playwright Chromium (`python -m playwright install chromium`) pour la QA automatique `file://` en `1440x900`, `1024x768` et `390x844`
- **Polices optionnelles** : les 14 graisses statiques (`100, 300, 400, 500, 600, 700, 900`) de **Pretendard** et **Pretendard JP** via `APEX_PRETENDARD_DIR` (les supports uniquement coréens n'exigent que les 7 graisses Pretendard)
- **Outils Office et IA optionnels** : LibreOffice (`soffice`/`libreoffice`) pour la rastérisation PDF ; Windows Microsoft PowerPoint & Excel (`pywin32` COM) + Hancom Office 2024 ; clés API OpenAI / Gemini ou OAuth Codex CLI (`--vision-provider codex-cli`)

### Méthode 1 — Clonage Git + CLI locale (Recommandée pour développeurs)

**Windows (PowerShell 5.1+) :**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# Variables d'environnement optionnelles
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# Vérifier l'intégrité, les 35 compétences et le registre SHA-256 (182/182)
python ci/check_source.py --require-original
python apex_cli.py --help
```

**macOS / Linux (Bash) :**

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master

python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# Variables d'environnement optionnelles
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### Méthode 2 — Archive ZIP officielle (`v6.0.0`)

1. Téléchargez `consulting-ppt-master-v6.0.0-official.zip` depuis [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0).
2. Extrayez l'archive, installez les dépendances et vérifiez l'intégrité :

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### Méthode 3 — Installation globale unifiée multi-LLM (`~/.agents/skills/` SSOT)

Installez les **35 compétences** une seule fois dans la source de vérité unique (`~/.agents/skills/`) puis liez-la à tous vos assistants IA :

| Hôte / Agent | Point d'intégration dans le dépôt | Cible globale des compétences |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + adaptateur `image-generator` | `~/.agents/skills/` (SSOT direct) |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell) :**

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

**macOS / Linux (Bash) :**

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

## Exemples CLI vérifiés et cas d'usage pratiques

### Exemple 1 — Intégrité des sources, registre d'acceptation et régression complète

```bash
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

<a id="exemple-2--présentation-html-interactive-hors-ligne-d3-v792--threejs-r187"></a>

### Exemple 2 — Présentation HTML interactive hors ligne (`D3 v7.9.2 + Three.js r187`)

```bash
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### Exemple 3 — Chaîne de production de présentation (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### Exemple 4 — Gouvernance d'entreprise, CycloneDX SBOM, fuzzing et journal haché

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### Exemple 5 — Pipeline complet Golden E2E (`live-e2e`)

```bash
# Mode local sans facturation (COM / Hancom / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# Exécution live multi-fournisseurs avec OAuth Codex CLI Vision Critic
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### Exemple 6 — Prompts en langage naturel pour agents IA

1. **Proposition publique Cloud DR / ISP** :
   > *« Utilise `consulting-ppt-master` (`source-storyboard`, `data-storytelling`, `architecture-visualizer`, `dual-render-studio`) pour analyser `rfp.hwpx`, `budget.xlsx` et `dr-spec.pdf`. Génère un PPTX éditable de 25 diapositives avec graphiques liés à Excel et typographie Pretendard, plus un deck HTML hors ligne `file://` (D3 v7.9.2 + Three.js r187), puis exécute l'audit G1–G10. »*
2. **Présentation stratégique du conseil d'administration sur modèle verrouillé** :
   > *« Applique `apex-execution-core` et `design-diversity-engine` au modèle verrouillé `corp-template.pptx` avec `financials.xlsx` pour produire un deck T4 de 16 diapositives, vérifier zéro alerte de similarité et valider par Vision Critic multi-fournisseurs. »*
3. **Audit forensique et refonte visuelle d'un PPTX existant** :
   > *« Audite `draft-deck.pptx` avec `pptx-quality-audit` et `visual-qa-engine`, corrige automatiquement chevauchements et troncatures via `apex76_layout_diversity.py`, remplace les graphiques image par des graphiques OOXML natifs via `chart-craft-director` et exporte un rapport PDF et HTML. »*

---

## Écosystème complet des 35 compétences

| Catégorie | Compétences incluses (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Noyau** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Narration & Rédaction** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Direction artistique & Systèmes visuels** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographies, Schémas & Graphiques** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Mouvement, Runtime Web & Double rendu** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Production & Portes Qualité** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Modules moteurs V6.0.0 principaux (`skills/consulting-ppt-master/scripts/`)

| Module | Rôle principal |
|---|---|
| `apex74_workbook_binding.py` | Liaison classeurs/graphiques Excel RC16, injection Pretendard OOXML et parité `chart1.xml` |
| `apex75_consulting_intel.py` | Analyse approfondie des sources (RFP / PDF / XLSX / HWP·HWPX) et vérification Hancom Office 2024 |
| `apex76_layout_diversity.py` | Solveur de contraintes, réparation autonome des collisions/débordements et diversité sur 60 diapositives |
| `apex77_runtime_v6.py` | Compilateur HTML `file://` autonome et QA Playwright 3 écrans (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | Moteur métrique Pretendard 14 graisses et automatisation Windows PowerPoint / Excel 16.0 COM |
| `apex79_live_ai_orchestrator.py` | Orchestrateur DAG, Vision Critic multi-fournisseurs, SBOM CycloneDX 1.5, fuzzing, politique Egress et registre SHA-256 chaîné |

---

## Dépannage et documentation complémentaire

- **Écart SHA-256 sous Windows** : conservez `.gitattributes` (`* text=auto eol=lf`) actif et exécutez `git add --renormalize .` si des conversions CRLF locales apparaissent.
- **Régression d'extraction de tableaux PDF** : `requirements.txt` fige `PyMuPDF>=1.24,<2.0` pour garantir l'extraction déterministe des vecteurs et tableaux.
- **Exécutable Playwright manquant** : exécutez `python -m playwright install chromium` après `pip install -r requirements.txt`.
- **Documentation** : [Guide utilisateur (EN)](docs/USER_GUIDE.md) · [Guide utilisateur (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [Release officielle `v6.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
