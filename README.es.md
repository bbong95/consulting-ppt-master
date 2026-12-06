# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Español**

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#ecosistema-completo-de-42-habilidades)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#matriz-de-diseño-24-categorías-144-perfiles)

> **Lanzamiento oficial `v7.0.0` + Motor TI Público NIA `v7.1.0-nia-ec` (Engineering Candidate)** — Conserva la base certificada `v7.0.0` (`42` habilidades base, `237` criterios, `7` activos clave) y la amplía a **`52` habilidades unificadas**, **`58` suites de regresión (`apex01`–`apex102`, `904` pruebas PASS)**, **`333` criterios de aceptación (incluidos `NI01`–`NI48`)**, **`24` categorías / `144` perfiles Visual DNA** y **`29` subcomandos CLI (incluidos `8` de NIA)**.
>
> 📖 **Guías paso a paso**: [English User Guide](docs/USER_GUIDE.md) | [Guía detallada en coreano (한국어)](docs/USER_GUIDE.ko.md) | [Contrato V7.1.0-NIA](skills/consulting-ppt-master/references/v71-nia-contract.md)

---

## Novedades de V7.1.0-NIA (`apex88`–`apex102`)

1. **Base de estándares públicos NIA y vigencia legal (`apex96`, `standards`)**: sincronización de tableros NIA (`99852`, `99860`, `99953`), recuperación OCR de PDF CID y verificación SHA-256 `LOC-01`–`LOC-03`.
2. **Metodología ISP/ISMP y 9.ª ed. rev. 2025.12 (`apex97`, `public-plan`)**: `ISP-01`–`17`, `ISMP-01`–`20`, `ISP-R01`–`12` (prioridad nube / DR) y bloqueo de exención automática bajo 2000M KRW (`CONDITIONAL_REVIEW_REQUIRED`).
3. **Ciclo de vida e-Gov de 36 procesos (`apex98`, `public-lifecycle`)**: `PM.A01`–`PM.F03` (`F00` continuo), RACI, líneas base inmutables y propagación `STALE`.
4. **28 formularios oficiales e inspección offline en 8 formatos (`apex99`, `apex100`, `public-form`, `public-audit`)**: enmascaramiento PII, guardia antifalsificación de firmas, exportación `.docx`/`.hwpx`/`.xlsx` e inspección determinista sin IA.
5. **Costos `Decimal` puros y paridad Excel COM de auditoría (`apex101`, `public-cost`)**: separación en 6 categorías, tarifas `2021.1`–`2026.1` y paridad de 40 vectores Excel COM con hojas oficiales NIA (`0` diferencias).
6. **Auditoría 5 roles, SLA LAW-01, IA pública, visuales N13 y puerta `NI01`–`NI48` (`apex102`, `public-ops`, `public-gate`)**: exige `BASELINE_ONLY` sin datos reales, enlaza `D73`–`D138` y verifica Fail-Closed.

---

## Novedades de V7.0.0 (Base oficial certificada)

1. **Suite integrada RFP-to-Proposal multiarchivo (`apex80`, `apex81`, `apex82`)**:
   - **Paquete RFP multiarchivo y `.docx` (`analyze_rfp_bundle`)**: analiza conjuntamente `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md` y `.txt`, fusiona tablas PDF multipágina, advierte `ocr_required` en PDF escaneados y detecta `cross_doc_conflicts`.
   - **22+ prefijos e-Gov, jerarquía de evaluación y límites de volumen/tiempo (`P0-1`–`P0-3`)**: detecta `CNR`/`ACR`/`PSR` (22+ prefijos) con conciliación resumen/detalle, aísla criterios de evaluación (`is_subtotal`, puntuación bruta/convertida) y exige cumplimiento de `max_pages` y `max_presentation_minutes`.
   - **Consultas previas, KB de 5 formatos, guion 1:1 y puertas Fail-Closed (`B1`–`B10` + `G1`–`G10`)**: genera `11_prebid_inquiry_sheet.{xlsx,md,json}`, indexa 5 formatos binarios + `.meta.json` con BM25 sinónimos y `korean-law-node`, sincroniza `05_presenter_script` 1:1 con `03_bid_presentation.pptx`, adjunta `12_pm_plan_annex/`, bloquea Red Team `CRITICAL` Y `HIGH` (`G9`) y escanea partes internas OOXML ZIP tras escribir (`G10`).
2. **Matriz True Visual DNA 12 categorías / 72 perfiles (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`apex-design-profiles-v70`) dota a los 72 perfiles (`CAT-01`..`CAT-12`, `D01`..`D72`) de `visual_dna` (`72` fondos únicos, `67` acentos, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` pares tipográficos Pretendard, `0` duplicados), 8 pares WCAG 2.1 AA y separación CVD (`Delta-E >= 15.0`).
3. **Publicador de documentos formales (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - Genera **`.hwpx` KS X 6101** en Python puro (validado ida y vuelta con `apex58_hancom.extract`), **`.docx`** ejecutivo, **`.pdf`** LibreOffice con estado honesto y fusión LLM `apply_content_envelope`.
4. **Puente de renderizado visual de 9 arquetipos (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - Compone 9 arquetipos PPTX nativos (`13` geometrías `chrome_style`, paginación automática, bloqueo de plantilla `--template`) y compila HTML sin conexión **D3 `7.9.2`** (`connect-src 'none'`, tema dinámico por diapositiva, 9 clases `motion-*`), verificado con LibreOffice + Playwright 3 vistas.
5. **Motor PM de 3 rutas seguro en línea base y AST Excel (`apex84_pm_deliverables.py`)**:
   - Separa `PLAN_BASELINE_ONLY` (por defecto: `ev=0.0`, `ac=0.0`, `[PENDING_AUDIT]` sin `[PASS]` fijo) de `EXECUTION_TRACKING` (`--actuals`). Emite `.docx`/`.hwpx`/`.xlsx` especializados para `SI_BUILD`, `ISP_ISMP` y `MAINTENANCE_ITO` con auditor AST estático de fórmulas Excel + `--excel-recalc`.
6. **Incrustación interactiva M365 sin macros opcional (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - Incrusta `we:webextension` (`fa000000210`) + `mc:AlternateContent` + respaldo PNG HiDPI en `.pptx`/`.xlsx` (`0` macros VBA, `0` `<iframe>`, `0` URL externas, guardia de troceado Excel `+ > 8000`, `defusedxml`), widgets 3D Stack & What-If GoalSeek y manifiestos LTSC (atribución MIT `Krocean/*`).
7. **CLI unificada de 16 subcomandos y diagnóstico `doctor` (`apex_cli.py`)**:
   - Añade `doc`, `visual`, `live-office` y `doctor`.

---

## Arquitectura y flujo de extremo a extremo

```mermaid
flowchart LR
    A["Paquete RFP multiarchivo (.pdf/.hwpx/.docx/.xlsx) + KB 5 formatos"] --> B["Forense RFP, Consultas previas & BM25/Ley (apex80 / apex81)"]
    B --> C["72 Visual DNA & 42 Habilidades (apex83)"]
    C --> D["PPTX 9 arquetipos + HTML D3 v7.9.2 (apex86) & .docx/.hwpx (apex85)"]
    D --> E["Paquete Oferta + Guion 1:1 + Anexo PM (apex82) & PM 3 rutas (apex84)"]
    E --> F["Incrustación M365 sin macros opcional (apex87)"]
    E --> G["Puertas Fail-Closed: G1-G10 + B1-B10 + PM1-PM8 + Escaneo OOXML ZIP"]
    F --> G
    G --> H["Entregables aprobados + Registro 237/237 + SBOM"]
```

---

## Resumen oficial de certificación V7.0.0

| Pilar de certificación | Alcance y resultados verificados | Evidencia |
|---|---|---|
| **Pillar A — Regresión 43 suites** (`apex60_selftest.py`) | **`43 / 43` suites, `817 / 817` pruebas PASS** (`0` fallos, `0` omitidos; `586` base V6.0.0 + `231` en `test_apex80`..`test_apex87`) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — Auditoría Visual DNA (12 cat. / 72 perfiles)** (`apex83_design_profiles.py`) | **`12 / 12` categorías, `72 / 72` perfiles**: `72` fondos, `67` acentos, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` pares tipográficos, `0` fallos WCAG/CVD; vitrinas HTML (`178.157` B) y PPTX (`91.079` B) | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — E2E Propuesta RFP multiarchivo** (`apex82`–`apex87`) | Paquete 4 formatos, `34` requisitos / `11` prefijos, `7` criterios, `3` consultas previas, `30` archivos + `12_pm_plan_annex/` (`13`), PPTX (`42` & `44` diapositivas) `VISUAL_RENDER_VERIFIED`, HTML D3 `7.9.2` `PLAYWRIGHT_3VP_PASS`, `.docx` `5/5`, `.hwpx` `3/3`, Red Team `critical 0 / high 0`, `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — E2E PM 3 rutas × 2 modos** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` en `PLAN_BASELINE_ONLY` y `EXECUTION_TRACKING`), **`1.478` fórmulas Excel** (`EXCEL_RECALC_PASS` en las 6), `INTERACTIVE_XLSX_VALID`, `VISUAL_RENDER_VERIFIED` PPTX, `PLAYWRIGHT_3VP_PASS` HTML | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — Línea base V6.0.0 y `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | Diversidad 60 diapositivas `PASS_ZERO_SIMILARITY` + E2E dorado `FULL_LIVE_E2E_PASS` + `doctor` `CORE_READY` (`Python 3.13.2`, `14` Pretendard, LibreOffice `26.2.2.2`, Playwright, Windows COM) + 4 PPTX demo intactos | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — Registro de aceptación 237 ítems** (`apex64_acceptance.py`) | **`237 / 237` resueltos** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0; `VERIFIED_SCOPE: 221`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, esquema `apex-v7-acceptance-register-v1`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### Resumen de verificación integrada V7.1.0 + NIA

| Pilar | Alcance y resultados | Evidencia |
|---|---|---|
| **Regresión 58 suites** (`apex60_selftest.py`) | **`58 / 58` suites, `904 / 904` pruebas PASS** (`0` fallos, `0` omitidos; `40` suites autónomas en GitHub Actions CI) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **Atlas Visual DNA 24 cat. / 144 perfiles** (`apex83` / `apex91`) | **`24 / 24` categorías, `144 / 144` perfiles (`D01`–`D144`)**, `432` fuentes vinculadas, `M01`–`M32` motion, CLI `--v71` / `--all` | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52 habilidades, 333 IDs y Oráculo Excel COM** (`apex96`–`102`) | **`52` habilidades** (`42` base + `10` NIA), **`333` IDs** (incluidos `NI01`–`NI48`), **`0 / 120` diferencias Excel COM** frente a XLSX oficiales NIA (`max_abs_diff_krw = 0`) | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="matriz-de-diseño-24-categorías-144-perfiles"></a>

## Matriz Visual DNA (24 categorías / 144 perfiles: `D01`–`D144`)

Combina los 72 perfiles base de [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) (`CAT-01`–`12`, `D01`–`D72`) con los 72 perfiles extendidos sectoriales y NIA en [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) (`CAT-13`–`24`, `D73`–`D144`) (`python apex_cli.py profiles categories --v71`).

| ID Categoría | Categoría temática | Rango | Cant. | Casos de uso principales |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Consejos de dirección, consultoría ISP, gobernanza |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Licitaciones públicas RFP, cumplimiento, gobierno digital |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Arquitectura cloud-native, DevOps, infraestructura DR |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Modelos fundacionales, clústeres GPU, IA agéntica |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Pagos, banca institucional, activos digitales, IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Monografías de investigación, cuadrículas suizas |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | Productos B2B SaaS, espacios colaborativos, telemetría |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Ensayos clínicos, I+D farmacéutica, EMR y genómica |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automoción, aeroespacial, fábricas inteligentes, ESG |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Consumo, hostelería, agencias creativas, retail de lujo |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Paneles OLAP en tiempo real, informes BI, observabilidad |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Portadas signature, cristal oscuro y keynotes |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | Planes NIA ISP/ISMP, hojas de ruta cloud-first |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | Respuesta ante desastres, topología DR, continuidad RTO/RPO |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | Zero-trust, controles ISMS-P/privacidad y telemetría SOC |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | Linaje de datos, catálogos de calidad, datos abiertos |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | Auditorías normativas e-Gov, contratación pública e IA |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | EdTech, proyectos de investigación y metodología |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | Bienestar social, salud regional y diseño accesible |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | Redes inteligentes, descarbonización ESG, control ambiental |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | Presupuesto público, TCO FP/MM/auditoría e inversión |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | Mapas ciudadanos, rediseño digital y UX |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | PMO de 36 procesos e-Gov, torres SLA/EVM y auditorías |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | Keynotes documentales, planos monocromos y WebGL |

---

## Instalación rápida y ejemplos CLI verificados

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium

# 1. Diagnóstico, integridad, registros 237/285/333 y 58 suites (904 pruebas)
python apex_cli.py doctor
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. Paquete RFP multiarchivo y puertas B1-B10 + G1-G10
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. 24 cat. / 144 Visual DNA y entregables PM seguros en línea base
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. Documentos formales (.docx/.hwpx), puente visual (9 arquetipos/D3), incrustación M365 sin macros
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

---

<a id="ecosistema-completo-de-42-habilidades"></a>

## Ecosistema completo de 52 habilidades (42 base + 10 NIA)

| Categoría | Habilidades incluidas (`skills/*/SKILL.md`) |
|---|---|
| **Orquestación y núcleo** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP, KB, Visual DNA, PM, Docs formales, Puente visual y Office live (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **Estándares, Metodología, Ciclo de vida, Formularios, Inspección, Costos y Auditoría NIA (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **Narrativa y redacción** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Dirección artística y sistemas visuales** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infografías, diagramas y gráficos** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Movimiento, runtime web y renderizado dual** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Producción y puertas de calidad** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Módulos centrales V6.0.0–V7.0.0 (`skills/consulting-ppt-master/scripts/`)

| Módulo | Responsabilidad principal |
|---|---|
| `apex74`–`apex79` | Vinculación Excel, análisis forense, maquetación 60 patrones, HTML `file://`, Pretendard / Office COM, Vision Critic y SBOM |
| `apex80`–`apex82` | Paquete RFP multiarchivo y `.docx`, consultas previas `.xlsx`, KB 5 formatos + BM25 + ley, guion 1:1, anexo PM, escaneo OOXML ZIP, `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | Matriz True Visual DNA 12 categorías / 72 perfiles, 8 pares WCAG AA y CVD `Delta-E >= 15.0` |
| `apex84_pm_deliverables.py` | Motor PM 3 rutas (`PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`, `[PENDING_AUDIT]`, `.docx`/`.hwpx`/`.xlsx`) y auditor AST Excel |
| `apex85_formal_doc_engine.py` | Publicador `.hwpx` (KS X 6101), `.docx`, `.pdf` y `apply_content_envelope` |
| `apex86_visual_bridge.py` | PPTX 9 arquetipos (`13` `chrome_style`, paginación auto, bloqueo plantilla) y HTML D3 `7.9.2` |
| `apex87_live_office_embed.py` | Incrustación M365 `we:webextension` sin macros, widgets 3D Stack & GoalSeek, manifiestos LTSC (atribución MIT `Krocean/*`) |

---

## Documentación adicional

[Guía de uso (EN)](docs/USER_GUIDE.md) | [Guía de uso (KO)](docs/USER_GUIDE.ko.md) | [Contrato V7.0.0](skills/consulting-ppt-master/references/v70-contract.md) | [Auditoría V7.0.0](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [Registro de referencias externas](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Lanzamiento oficial `v7.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
