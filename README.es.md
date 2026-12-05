# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Español**

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#ecosistema-completo-de-35-habilidades)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#ejemplo-2--presentación-html-interactiva-sin-conexión-d3-v792--threejs-r187)

> **Lanzamiento oficial `v6.0.0`** — Framework multi-LLM de ingeniería de presentaciones (`35` habilidades unificadas) para presentaciones de consultoría estratégica, propuestas del sector público ISP / Cloud DR, plantillas corporativas bloqueadas, gráficos nativos de PowerPoint vinculados a Excel y entregables HTML interactivos D3 v7.9.2 / Three.js r187 ejecutables sin red mediante `file://`.
>
> 📖 **Guías completas paso a paso**: [English User Guide](docs/USER_GUIDE.md) · [Guía detallada en coreano (한국어)](docs/USER_GUIDE.ko.md) — inicio rápido en 5 minutos, tarjeta de tarea, 5 recetas de prompts listas para copiar, referencia completa de `apex_cli.py`, puertas G1–G10 y preguntas frecuentes.

---

## Arquitectura y flujo de extremo a extremo

Consulting PPT Master V6.0.0 integra ingestión forense y trazabilidad de fuentes (`apex56`, `apex74`, `apex75`), síntesis de diseño con restricciones y cero similitud entre 60 patrones (`apex76`), verificación Pretendard OOXML + Windows Office COM + Hancom 2024 (`apex78`) y paneles HTML sin conexión mediante `file://` (`apex77`), bajo un orquestador de seguridad y Vision Critic multiproveedor (`apex79`).

```mermaid
flowchart LR
    A["Documentos fuente (RFP / HWPX / PDF / XLSX)"] --> B["Ingestión forense y trazabilidad (apex56 / apex74 / apex75)"]
    B --> C["Narrativa y especificación en 7 capas (35 Skills)"]
    C --> D["Motor de maquetación y diversidad (apex76)"]
    D --> E["PPTX nativo editable (Gráficos Excel y Pretendard)"]
    D --> F["Runtime HTML sin conexión (D3 v7.9.2 + Three.js r187)"]
    E --> G["Vision Critic multiproveedor y puertas G1-G10 (apex79)"]
    F --> G
    G --> H["Entregables aprobados + CycloneDX 1.5 SBOM"]
```

---

## Resumen oficial de certificación V6.0.0

| Pilar de certificación | Alcance y resultados verificados | Evidencia |
|---|---|---|
| **Pillar A — Suite completa de regresión** (`apex60_selftest.py`) | **`35 / 35` módulos, `586 / 586` pruebas PASS** (`0` fallos, `0` omitidos) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — Auditoría de diversidad de 60 patrones** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` diapositivas, `1,770` pares con `threshold <= 8`, `min_distance = 11`, `0 / 60` alertas) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — E2E dorado en entorno real** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**, `RELEASE_APPROVED`, `secret_leak_scan = CLEAN` (visuales generados `1376x768`, Vision Critic en vivo de 5 diapositivas `APPROVE`, Windows PowerPoint y Excel 16.0 COM, Hancom 2024, QA en Chrome `file://` en 3 resoluciones `1440x900` / `1024x768` / `390x844`, 12 componentes Lucian MIT, puertas G1–G10, CycloneDX 1.5 SBOM con `30` componentes, registro de auditoría encadenado con SHA-256) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — Registro de aceptación** (`apex64_acceptance.py`) | **`182 / 182` elementos resueltos** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## Guía detallada de instalación

### Requisitos previos

- **Python**: `3.10`–`3.12` (validado en GitHub Actions CI con Python `3.12`)
- **Git**: versión reciente compatible con reglas LF en `.gitattributes`
- **Motor de navegador**: Playwright Chromium (`python -m playwright install chromium`) para QA automatizado vía `file://` en `1440x900`, `1024x768` y `390x844`
- **Fuentes opcionales**: los 14 pesos estáticos (`100, 300, 400, 500, 600, 700, 900`) de **Pretendard** y **Pretendard JP** mediante `APEX_PRETENDARD_DIR` (las presentaciones solo en coreano únicamente requieren los 7 pesos de Pretendard)
- **Backends opcionales de Office e IA**: LibreOffice (`soffice`/`libreoffice`) para rasterización PDF; Windows Microsoft PowerPoint y Excel (`pywin32` COM) + Hancom Office 2024; claves API de OpenAI / Gemini o OAuth Codex CLI (`--vision-provider codex-cli`)

### Método 1 — Clonación Git + CLI local (Recomendado para desarrolladores)

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# Variables de entorno opcionales
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# Verificar integridad, 35 habilidades y registro SHA-256 (182/182)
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

# Variables de entorno opcionales
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### Método 2 — Archivo ZIP oficial (`v6.0.0`)

1. Descargue `consulting-ppt-master-v6.0.0-official.zip` desde [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0).
2. Descomprima el paquete, instale las dependencias y verifique la integridad:

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### Método 3 — Instalación global unificada multi-LLM (`~/.agents/skills/` SSOT)

Instale las **35 habilidades** una única vez en la fuente única de verdad (`~/.agents/skills/`) y enlácelas con todos sus asistentes de IA:

| Plataforma / Agente | Punto de integración en el repo | Destino global de habilidades |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + adaptador `image-generator` | `~/.agents/skills/` (SSOT directo) |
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

## Ejemplos CLI verificados y casos de uso prácticos

### Ejemplo 1 — Integridad del código, registro de aceptación y regresión completa

```bash
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

<a id="ejemplo-2--presentación-html-interactiva-sin-conexión-d3-v792--threejs-r187"></a>

### Ejemplo 2 — Presentación HTML interactiva sin conexión (`D3 v7.9.2 + Three.js r187`)

```bash
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### Ejemplo 3 — Flujo de construcción de presentaciones (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### Ejemplo 4 — Gobernanza empresarial, CycloneDX SBOM, fuzzing y registro hash

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### Ejemplo 5 — Pipeline dorado E2E completo (`live-e2e`)

```bash
# Modo de verificación local sin costes (COM / Hancom / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# Ejecución en vivo multiproveedor con OAuth Codex CLI Vision Critic
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### Ejemplo 6 — Prompts en lenguaje natural para agentes de IA

1. **Propuesta pública Cloud DR / ISP**:
   > *"Usa `consulting-ppt-master` (`source-storyboard`, `data-storytelling`, `architecture-visualizer`, `dual-render-studio`) para analizar `rfp.hwpx`, `budget.xlsx` y `dr-spec.pdf`. Genera un PPTX editable de 25 diapositivas con gráficos vinculados a Excel y tipografía Pretendard, más una presentación HTML sin conexión vía `file://` (D3 v7.9.2 + Three.js r187), y ejecuta la auditoría G1–G10."*
2. **Presentación estratégica del consejo sobre plantilla corporativa bloqueada**:
   > *"Aplica `apex-execution-core` y `design-diversity-engine` sobre la plantilla bloqueada `corp-template.pptx` y `financials.xlsx` para crear una presentación de 16 diapositivas del Q4, verificar 0 alertas de similitud y completar la revisión con Vision Critic multiproveedor."*
3. **Auditoría forense y rediseño visual de un PPTX existente**:
   > *"Audita `draft-deck.pptx` con `pptx-quality-audit` y `visual-qa-engine`, repara automáticamente solapamientos y recortes mediante `apex76_layout_diversity.py`, sustituye gráficos estáticos por gráficos OOXML nativos editables con `chart-craft-director` y exporta un informe de verificación en PDF y HTML."*

---

## Ecosistema completo de 35 habilidades

| Categoría | Habilidades incluidas (`skills/*/SKILL.md`) |
|---|---|
| **Orquestación y núcleo** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Narrativa y redacción** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Dirección artística y sistemas visuales** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografías, diagramas y gráficos** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Movimiento, runtime web y renderizado dual** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Producción y puertas de calidad** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Módulos centrales del motor V6.0.0 (`skills/consulting-ppt-master/scripts/`)

| Módulo | Responsabilidad principal |
|---|---|
| `apex74_workbook_binding.py` | Vinculación de libros y gráficos Excel RC16, inyección de fuentes Pretendard OOXML y paridad `chart1.xml` |
| `apex75_consulting_intel.py` | Análisis profundo de fuentes de consultoría (RFP / PDF / XLSX / HWP·HWPX) y verificación Hancom Office 2024 |
| `apex76_layout_diversity.py` | Solucionador de restricciones, reparación autónoma de solapamientos/desbordes y auditoría de cero similitud en 60 diapositivas |
| `apex77_runtime_v6.py` | Compilador HTML `file://` autónomo y QA en Playwright en 3 resoluciones (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | Motor métrico Pretendard de 14 pesos y automatización COM de Windows PowerPoint / Excel 16.0 |
| `apex79_live_ai_orchestrator.py` | Orquestador DAG, Vision Critic multiproveedor, CycloneDX 1.5 SBOM, fuzzing, política Egress y libro mayor encadenado con hash |

---

## Solución de problemas y documentación adicional

- **Diferencias SHA-256 al clonar en Windows**: asegúrese de mantener `.gitattributes` (`* text=auto eol=lf`) activo y ejecute `git add --renormalize .` si hubiera conversiones locales CRLF.
- **Inconsistencias al extraer tablas de PDF**: `requirements.txt` fija `PyMuPDF>=1.24,<2.0` para preservar una extracción determinista de vectores y tablas.
- **Falta el navegador de Playwright**: ejecute `python -m playwright install chromium` después de instalar las dependencias Python.
- **Documentación**: [Guía de uso (EN)](docs/USER_GUIDE.md) · [Guía de uso (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [Lanzamiento oficial `v6.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
