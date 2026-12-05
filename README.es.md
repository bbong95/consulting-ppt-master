# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Español**

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#ecosistema-completo-de-39-habilidades)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#matriz-de-diseño-12-categorías-72-perfiles)

> **Lanzamiento oficial `v6.1.0`** — Framework multi-LLM (`39` habilidades unificadas) para presentaciones estratégicas, propuestas de licitación (`RFP-to-Proposal`) y entregables de gestión de proyectos (`PM`). Amplía el estudio PPTX editable y HTML sin conexión `file://` de V6.0.0 con una **suite integrada RFP-to-Proposal de 15 motores (`apex80`–`apex82`)**, una **matriz de diseño de 12 categorías / 72 perfiles WCAG 2.1 AA (`apex83`)** y un **motor de entregables PM de 3 rutas (`apex84`: `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)** con libros Excel con fórmulas reales, PPTX Pretendard editables y paneles HTML sin red.
>
> 📖 **Guías paso a paso**: [English User Guide](docs/USER_GUIDE.md) | [Guía detallada en coreano (한국어)](docs/USER_GUIDE.ko.md) — inicio rápido en 5 minutos, prompts de 1 frase para RFP y PM, referencia completa de `apex_cli.py` (12 subcomandos), puertas `G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` y FAQ.

---

## Novedades de V6.1.0

1. **Suite integrada RFP-to-Proposal de 15 motores (`apex80`, `apex81`, `apex82`)**:
   - **Análisis forense de RFP en 9 dominios**: extrae cuerpo, tablas, notas al pie y anexos en 9 dominios estructurados más omisiones, conflictos y ambigüedades.
   - **Descomposición atómica y defensa Anti-Parrot**: divide cada requisito en subcondiciones `SUB-*`, aplica un **plan de respuesta de 10 secciones** y bloquea la repetición literal (`detect_rfp_parrot`).
   - **Guarda de ponderaciones reales y Zero-Fabrication**: impide inventar pesos de evaluación (`UNSPECIFIED_IN_RFP` si no figuran en el RFP) y separa toda evidencia no verificada del proveedor como `[제안사 확인 필요]` en 7 áreas.
   - **Base de conocimiento `PROPOSAL_KNOWLEDGE_BASE/` (13 carpetas) y escáner anti-fugas**: manifiesto `kb_manifest.json`, validación de vigencia/dominio (`validate_kb_reuse`), `.gitignore` y escáner PII/secretos `scan_public_repo_leak`.
   - **Red Team + puertas Fail-Closed (`G1`–`G10` + `B1`–`B8`)**: un comando (`python apex_cli.py proposal run <rfp> --out <dir>`) genera los **10 entregables (16 archivos)** y emite `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE` o `BLOCKED`.
2. **Matriz de diseño temática de 12 categorías / 72 perfiles (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`CAT-01`..`CAT-12`, `D01`..`D72`) con **72 / 72 WCAG 2.1 AA (>= 4.5:1)** verificado (`0` fallos), 100 % compatible con `D01`..`D10` (`elite-design-profiles.json`), emparejamiento multiperfil (`pair-for-proposal`) y exportación a `DESIGN.md` / `studio_theme`.
3. **Motor de entregables PM de 3 rutas (`apex84_pm_deliverables.py`, `project-management-deliverables`)**:
   - Ciclo de vida completo para **Construcción (`SI_BUILD`)**, **Consultoría `ISP_ISMP`** y **Mantenimiento y Operación (`MAINTENANCE_ITO`)**.
   - Genera **libros Excel con fórmulas reales** (`365` fórmulas verificadas sin errores en las 3 rutas: WBS/EVM SPI y CPI, RTM, RAID, matriz de prioridades ISP, registro ITSM de 6 hojas, tarjeta SLA ponderada), `pm_report_deck.pptx` editable Pretendard, `pm_dashboard.html` sin conexión y puerta Fail-Closed `PM1`–`PM8`.

---

## Arquitectura y flujo de extremo a extremo

```mermaid
flowchart LR
    A["Documentos fuente (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["Forense RFP 9 dominios y SUB-* (apex56 / apex75 / apex80 / apex81)"]
    B --> C["Narrativa, Matriz 72 perfiles y 39 habilidades (apex83)"]
    C --> D["Maquetación con restricciones y 60 patrones (apex76)"]
    D --> E["Paquete 10 entregables RFP (apex82: PPTX / HTML / RTM / Red Team)"]
    D --> F["Entregables PM 3 rutas (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Puertas Fail-Closed: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["Entregables aprobados + CycloneDX 1.5 SBOM"]
```

---

## Resumen oficial de certificación V6.1.0

| Pilar de certificación | Alcance y resultados verificados | Evidencia |
|---|---|---|
| **Pillar A — Regresión 40 suites** (`apex60_selftest.py`) | **`40 / 40` suites, `697 / 697` pruebas PASS** (`0` fallos, `0` omitidos; `586` V6.0.0 + `111` V6.1.0: `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — Auditoría 12 cat. / 72 perfiles** (`apex83_design_profiles.py`) | **`12 / 12` categorías (`CAT-01`..`CAT-12`), `72 / 72` perfiles (`D01`..`D72`)**, `72 / 72` WCAG 2.1 AA >= 4.5:1 PASS (`0` fallos de contraste) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — E2E Propuesta RFP (15 motores)** (`apex82_proposal_deliverables_gate.py`) | **`10` entregables (`16` archivos)**, PPTX Pretendard editable (`01_detailed` 9 diapositivas / 77 formas, `03_bid` 8 diapositivas / 85 formas), HTML sin enlaces externos, Red Team `CRITICAL 0 / HIGH 0`, `G1`–`G10` y `B1`–`B8` todos PASS (`DRAFT_PENDING_VENDOR_EVIDENCE`, 7 `[제안사 확인 필요]` separados) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — E2E Entregables PM 3 rutas** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**, **`365` fórmulas Excel reales** (`0` errores): `SI_BUILD` (15 archivos / 115 fórmulas), `ISP_ISMP` (14 archivos / 119 fórmulas), `MAINTENANCE_ITO` (15 archivos / 131 fórmulas), PPTX 5 diapositivas, HTML sin conexión, `PM1`–`PM8` todos PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — Línea base V6.0.0 preservada** (`apex76` / `apex79`) | Diversidad 60 diapositivas `PASS_ZERO_SIMILARITY` (`min_distance = 11`, `0` alertas) + E2E dorado `FULL_LIVE_E2E_PASS` + 4 PPTX demo originales intactos | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — Registro de aceptación 207 ítems** (`apex64_acceptance.py`) | **`207 / 207` resueltos** (`182` V6.0.0 + `V61-001`..`V61-025`; `VERIFIED_SCOPE: 191`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, esquema `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="matriz-de-diseño-12-categorías-72-perfiles"></a>

## Matriz de diseño temática (12 categorías / 72 perfiles)

Los 72 perfiles de [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) cumplen 100 % WCAG 2.1 AA (>= 4.5:1).

| ID Categoría | Categoría temática | Rango | Cant. | Casos de uso principales |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Consejos de dirección, consultoría ISP, gobernanza (compatible `elite-design-profiles.json`) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Licitaciones públicas RFP, matrices de cumplimiento, gobierno digital, ciudades inteligentes |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Arquitectura cloud-native, plataformas DevOps, infraestructura distribuida y DR |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Modelos fundacionales, clústeres GPU, flujos de IA agéntica y sistemas autónomos |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Pagos, banca institucional, activos digitales y relaciones con inversores |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Monografías de investigación, informes analíticos y cuadrículas tipográficas suizas |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | Productos B2B SaaS, espacios colaborativos, telemetría e interfaces de mando |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Ensayos clínicos, I+D farmacéutica, plataformas hospitalarias EMR y genómica |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automoción, aeroespacial, fábricas inteligentes, energía limpia ESG y semiconductores |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Plataformas de consumo, hostelería, agencias creativas y retail de lujo |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Paneles OLAP en tiempo real, informes BI y observabilidad operativa |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Portadas de alto impacto, cristal oscuro, controles táctiles y keynotes |

---

## Instalación rápida y ejemplos CLI verificados

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium
python ci/check_source.py --require-original

# 1. Paquete de 10 entregables RFP (16 archivos) y auditoría KB
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. Matriz de diseño de 12 categorías / 72 perfiles
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. Entregables PM de 3 rutas y puerta PM1-PM8
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. Registro 207/207 y 40 suites de regresión (697 pruebas)
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

### Prompts de 1 frase para agentes de IA

1. **Paquete RFP completo en 1 frase**:
   > *"`@consulting-ppt-master` Analiza el RFP adjunto y genera el paquete completo de licitación de 10 entregables con revisión Red Team y validación de puertas `B1`–`B8` / `G1`–`G10`."*
2. **Entregables PM de 3 rutas en 1 frase**:
   > *"`@project-management-deliverables` Genera el paquete completo de entregables PM (`SI_BUILD`, `ISP_ISMP` o `MAINTENANCE_ITO`) con libros Excel con fórmulas reales, PPTX Pretendard, panel HTML sin conexión y validación `PM1`–`PM8`."*

---

<a id="ecosistema-completo-de-39-habilidades"></a>

## Ecosistema completo de 39 habilidades

| Categoría | Habilidades incluidas (`skills/*/SKILL.md`) |
|---|---|
| **Orquestación y núcleo** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Propuesta RFP, KB, 72 Perfiles y PM (V6.1.0)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **Narrativa y redacción** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Dirección artística y sistemas visuales** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografías, diagramas y gráficos** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Movimiento, runtime web y renderizado dual** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Producción y puertas de calidad** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Módulos centrales V6.0.0–V6.1.0 (`skills/consulting-ppt-master/scripts/`)

| Módulo | Responsabilidad principal |
|---|---|
| `apex74`–`apex79` | Vinculación Excel, análisis forense, maquetación 60 patrones, HTML `file://` (D3 v7.9.2 + Three.js r187), Pretendard / Office COM, Vision Critic y SBOM |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 Motores 1–5**: análisis RFP 9 dominios, `SUB-*`, plan 10 secciones, Anti-Parrot, guarda de pesos reales y Zero-Fabrication |
| `apex81_proposal_kb_builder.py` | **V6.1.0 Motores 6–10**: `PROPOSAL_KNOWLEDGE_BASE/` (13 carpetas), vigencia, escáner PII, diseño técnico 6 dominios y costes/WBS |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 Motores 11–15**: paquete 10 entregables (16 archivos), PPTX editable, HTML sin conexión, Q&A, Red Team y puertas `B1`–`B8` + `G1`–`G10` |
| `apex83_design_profiles.py` | **V6.1.0 Director de Diseño**: matriz 12 categorías / 72 perfiles WCAG 2.1 AA, emparejamiento multiperfil, exportación `DESIGN.md` y `studio_theme` |
| `apex84_pm_deliverables.py` | **V6.1.0 Motor PM 3 rutas**: `SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`, Excel con fórmulas reales, PPTX Pretendard, HTML sin conexión y `PM1`–`PM8` |

---

## Documentación adicional

[Guía de uso (EN)](docs/USER_GUIDE.md) | [Guía de uso (KO)](docs/USER_GUIDE.ko.md) | [Contrato V6.1.0](skills/consulting-ppt-master/references/v61-contract.md) | [Auditoría V6.1.0](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Lanzamiento oficial `v6.1.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
