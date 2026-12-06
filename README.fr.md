# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | **Français** | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#écosystème-complet-des-42-compétences)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#matrice-design-24-catégories-144-profils)

> **Release officielle `v7.0.0` + Moteur IT Public NIA `v7.1.0-nia-ec` (Engineering Candidate)** — Préserve la base certifiée `v7.0.0` (`42` compétences, `237` critères d'acceptation, `7` actifs de base) tout en l'étendant à **`52` compétences unifiées**, **`58` suites de régression (`apex01`–`apex102`, `904` tests PASS)**, **`333` critères d'acceptation (dont `NI01`–`NI48`)**, **`24` catégories / `144` profils Visual DNA** et **`29` sous-commandes CLI unifiées (dont `8` commandes NIA)**.
>
> 📖 **Guides d'utilisation détaillés** : [English User Guide](docs/USER_GUIDE.md) | [Guide complet coréen (한국어)](docs/USER_GUIDE.ko.md) | [Contrat V7.1.0-NIA](skills/consulting-ppt-master/references/v71-nia-contract.md)

---

## Nouveautés V7.1.0-NIA (`apex88`–`apex102`)

1. **Base de normes publiques NIA & vérification légale (`apex96`, `standards`)** : synchronisation des tableaux NIA (`99852`, `99860`, `99953`), récupération OCR des PDF CID dégradés et validation SHA-256 `LOC-01`–`LOC-03`.
2. **Méthodologie ISP/ISMP & 9e éd. révisée 2025.12 (`apex97`, `public-plan`)** : `ISP-01`–`17`, `ISMP-01`–`20`, `ISP-R01`–`12` (cloud-first / DR) et blocage d'exemption automatique sous 2 milliards KRW (`CONDITIONAL_REVIEW_REQUIRED`).
3. **Cycle de vie e-Gov 36 processus & impact de changement (`apex98`, `public-lifecycle`)** : `PM.A01`–`PM.F03` (`F00` continu), RACI, base figée immuable et propagation `STALE`.
4. **28 formulaires officiels & inspection hors ligne 8 formats (`apex99`, `apex100`, `public-form`, `public-audit`)** : masquage PII, garde anti-falsification de signature, export `.docx`/`.hwpx`/`.xlsx` et inspection déterministe sans IA.
5. **Coûts `Decimal` purs & parité Excel COM des honoraires d'audit (`apex101`, `public-cost`)** : séparation de 6 postes budgétaires, barèmes `2021.1`–`2026.1` et parité 40 vecteurs Excel COM sur les classeurs officiels NIA (0 écart).
6. **Audit 5 rôles, SLA LAW-01, IA publique, visuels N13 & porte `NI01`–`NI48` (`apex102`, `public-ops`, `public-gate`)** : mode `BASELINE_ONLY` sans mesures réelles, liaison `D73`–`D138` et validation Fail-Closed.

---

## Nouveautés majeures de la V7.0.0 (Base certifiée préservée)

1. **Suite intégrée RFP-to-Proposal multi-fichiers (`apex80`, `apex81`, `apex82`)** :
   - **Lot RFP multi-fichiers & `.docx` (`analyze_rfp_bundle`)** : analyse conjointe `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md`, `.txt`, fusion des tableaux PDF multi-pages, alerte `ocr_required` sur PDF scannés et détection des conflits inter-documents (`cross_doc_conflicts`).
   - **22+ préfixes e-Gov, hiérarchie d'évaluation & limites de volume/temps (`P0-1`–`P0-3`)** : détection `CNR`/`ACR`/`PSR` (22+ préfixes) avec réconciliation sommaire/détail et branchement `mandatory`, étanchéité des critères d'évaluation (`is_subtotal`, notes brutes/converties) et contrôle `max_pages` / `max_presentation_minutes`.
   - **Questions préalables, KB 5 formats, script 1:1 & portes Fail-Closed (`B1`–`B10` + `G1`–`G10`)** : génère `11_prebid_inquiry_sheet.{xlsx,md,json}`, indexe 5 formats binaires + `.meta.json` (BM25 synonymes coréens + `korean-law-node`), synchronise `05_presenter_script` 1:1 avec `03_bid_presentation.pptx`, joint `12_pm_plan_annex/`, bloque `CRITICAL` ET `HIGH` en Red Team (`G9`) et scanne les parties internes OOXML ZIP après écriture (`G10`).
2. **Matrice True Visual DNA 12 catégories / 72 profils (`apex83_design_profiles.py`)** :
   - `design-profiles-catalog.json` (`apex-design-profiles-v70`) dote les 72 profils (`CAT-01`..`CAT-12`, `D01`..`D72`) de `visual_dna` (`72` fonds uniques, `67` accents, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` paires typographiques Pretendard, `0` doublon), 8 paires WCAG 2.1 AA >= 4.5:1 et séparation CVD (`Delta-E >= 15.0`).
3. **Éditeur de documents formels (`apex85_formal_doc_engine.py`, `formal-document-publisher`)** :
   - Génère **`.hwpx` KS X 6101** pur Python (vérifié aller-retour via `apex58_hancom.extract`), **`.docx`** exécutif (Pretendard 4 slots, tableaux WCAG, `PAGE`/`NUMPAGES`), **`.pdf`** LibreOffice à statut honnête et fusion LLM `apply_content_envelope`.
4. **Pont de rendu visuel 9 archétypes (`apex86_visual_bridge.py`, `visual-render-bridge`)** :
   - Compose 9 archétypes PPTX natifs (`13` géométries `chrome_style`, pagination auto, verrouillage modèle `--template`) et compile du HTML hors ligne **D3 `7.9.2`** (`connect-src 'none'`, thème dynamique par diapositive, 9 classes `motion-*`), vérifié par LibreOffice + Playwright 3 vues (`1440x900`, `1024x768`, `390x844`).
5. **Moteur PM 3 filières sûr sur la ligne de base & AST Excel (`apex84_pm_deliverables.py`)** :
   - Sépare `PLAN_BASELINE_ONLY` (par défaut : `ev=0.0`, `ac=0.0`, `[PENDING_AUDIT]` sans `[PASS]` codé en dur) de `EXECUTION_TRACKING` (`--actuals`). Génère `.docx`/`.hwpx`/`.xlsx` spécialisés (`SI_BUILD` ICD/ERD/migration/MM, `ISP_ISMP` FP+TCO/ROI, `MAINTENANCE_ITO` EOSL/MTBF/MTTR) avec auditeur AST statique de formules Excel + `--excel-recalc`.
6. **Intégration Office interactive M365 sans macro en option (`apex87_live_office_embed.py`, `live-office-interactive-embed`)** :
   - Intègre `we:webextension` (`fa000000210`) + `mc:AlternateContent` + secours PNG HiDPI dans `.pptx`/`.xlsx` (`0` macro VBA, `0` `<iframe>`, `0` URL externe, garde de découpage Excel `+ > 8000`, `defusedxml`), widgets 3D Stack & What-If GoalSeek et manifestes LTSC (`MACRO_OPT_IN_EXTERNAL_ONLY`, attribution MIT `Krocean/*`).
7. **CLI unifiée à 16 sous-commandes & diagnostic `doctor` (`apex_cli.py`)** :
   - Ajoute `doc`, `visual`, `live-office` et `doctor`.

---

## Architecture et pipeline de bout en bout

```mermaid
flowchart LR
    A["Lot RFP multi-fichiers (.pdf/.hwpx/.docx/.xlsx) + KB 5 formats"] --> B["Forensique RFP, Questions préalables & BM25/Loi (apex80 / apex81)"]
    B --> C["72 Visual DNA & 42 Compétences (apex83)"]
    C --> D["PPTX 9 archétypes + HTML D3 v7.9.2 (apex86) & .docx/.hwpx (apex85)"]
    D --> E["Dossier Offre + Script 1:1 + Annexe PM (apex82) & PM 3 filières (apex84)"]
    E --> F["Intégration M365 sans macro en option (apex87)"]
    E --> G["Portes Fail-Closed : G1-G10 + B1-B10 + PM1-PM8 + Scan OOXML ZIP"]
    F --> G
    G --> H["Livrables certifiés + Registre 237/237 + SBOM"]
```

---

## Synthèse de certification officielle V7.0.0

| Pilier de certification | Périmètre et résultats vérifiés | Preuves |
|---|---|---|
| **Pillar A — Régression 43 suites** (`apex60_selftest.py`) | **`43 / 43` suites, `817 / 817` tests PASS** (`0` échec, `0` ignoré ; `586` socle V6.0.0 + `231` sur `test_apex80`..`test_apex87`) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — Audit Visual DNA (12 cat. / 72 profils)** (`apex83_design_profiles.py`) | **`12 / 12` catégories, `72 / 72` profils** : `72` fonds, `67` accents, `13` `chrome_style`, `8` `grid_system`, `14` `elevation`, `13` paires typographiques, `0` échec WCAG/CVD ; vitrines HTML (`178 157` o) et PPTX (`91 079` o) | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — E2E Offre RFP multi-fichiers** (`apex82`–`apex87`) | Lot 4 formats, `34` exigences / `11` préfixes, `7` critères, `3` questions préalables, `30` fichiers + `12_pm_plan_annex/` (`13`), PPTX (`42` & `44` slides) `VISUAL_RENDER_VERIFIED`, HTML D3 `7.9.2` `PLAYWRIGHT_3VP_PASS`, `.docx` `5/5`, `.hwpx` `3/3`, Red Team `critical 0 / high 0`, `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — E2E PM 3 filières × 2 modes** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` en `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`), **`1 478` formules Excel** (`EXCEL_RECALC_PASS` sur les 6), `INTERACTIVE_XLSX_VALID`, `VISUAL_RENDER_VERIFIED` PPTX, `PLAYWRIGHT_3VP_PASS` HTML | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — Socle V6.0.0 & `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | Diversité 60 slides `PASS_ZERO_SIMILARITY` + Golden E2E `FULL_LIVE_E2E_PASS` + `doctor` `CORE_READY` (`Python 3.13.2`, `14` Pretendard, LibreOffice `26.2.2.2`, Playwright, Windows COM) + 4 PPTX démo intacts | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — Registre d'acceptation 237 points** (`apex64_acceptance.py`) | **`237 / 237` résolus** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 ; `VERIFIED_SCOPE: 221`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, schéma `apex-v7-acceptance-register-v1`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### Synthèse de vérification intégrée V7.1.0 + NIA

| Pilier | Périmètre et résultats vérifiés | Preuves |
|---|---|---|
| **58 suites de régression** (`apex60_selftest.py`) | **`58 / 58` suites, `904 / 904` tests PASS** (`0` échec, `0` ignoré ; `40` suites autonomes sur GitHub Actions CI) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **Atlas Visual DNA 24 cat. / 144 profils** (`apex83` / `apex91`) | **`24 / 24` catégories, `144 / 144` profils (`D01`–`D144`)**, `432` sources liées, `M01`–`M32` motion, CLI `--v71` / `--all` | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52 compétences, 333 IDs & Oracle Excel COM** (`apex96`–`102`) | **`52` compétences** (`42` socle + `10` NIA), **`333` IDs** (dont `NI01`–`NI48`), **`0 / 120` écart Excel COM** face aux classeurs NIA officiels (`max_abs_diff_krw = 0`) | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="matrice-design-24-catégories-144-profils"></a>

## Matrice Visual DNA (24 catégories / 144 profils : `D01`–`D144`)

Associe les 72 profils de base [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) (`CAT-01`–`12`, `D01`–`D72`) aux 72 profils étendus sectoriels et NIA de [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) (`CAT-13`–`24`, `D73`–`D144`) (`python apex_cli.py profiles categories --v71`).

| ID Catégorie | Catégorie thématique | Plage | Nb | Cas d'usage principaux |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Comités de direction, conseil ISP, gouvernance |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Appels d'offres publics, conformité, État numérique |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Architecture cloud-native, DevOps, infra distribuée & PRA |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Modèles de fondation, clusters GPU, IA agentique |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Paiements, banque institutionnelle, actifs numériques, IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Monographies de recherche, grilles typographiques suisses |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | Produits B2B SaaS, télémétrie, interfaces de commande |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Essais cliniques, R&D pharma, EMR, génomique |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automobile, aérospatiale, usines intelligentes, ESG |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Grand public, hôtellerie, agences, retail de luxe |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Tableaux OLAP temps réel, BI, observabilité |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Couvertures signature, verre sombre, keynotes |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | Schémas directeurs NIA ISP/ISMP, cloud-first & feuilles de route |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | Sécurité civile, topologies DR, continuité RTO/RPO |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | Zero-trust, ISMS-P / protection des données, télémétrie SOC |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | Lignage de données, catalogues qualité, open data public |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | Audits réglementaires e-Gov, marchés publics, conformité IA |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | EdTech, subventions académiques, dossiers scientifiques |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | Réseaux de protection sociale, santé territoriale, accessibilité |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | Réseaux intelligents, décarbonation ESG, suivi environnemental |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | Budgets publics, TCO FP/MM/audit, dossiers d'investissement |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | Parcours citoyens, refonte de services publics, UX |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | PMO 36 processus e-Gov, tours de contrôle SLA/EVM, audits |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | Keynotes documentaires, architecture monochrome, cosmos WebGL |

---

## Installation rapide & exemples CLI vérifiés

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium

# 1. Diagnostic, intégrité, registres 237/285/333 & 58 suites (904 tests)
python apex_cli.py doctor
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. Lot RFP multi-fichiers & portes B1-B10 + G1-G10
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. 24 cat. / 144 Visual DNA & livrables PM 3 filières sûrs sur la ligne de base
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. Documents formels (.docx/.hwpx), pont visuel (9 archétypes/D3), intégration M365 sans macro
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

---

<a id="écosystème-complet-des-42-compétences"></a>

## Écosystème complet des 52 compétences (42 socle + 10 NIA)

| Catégorie | Compétences incluses (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Noyau** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP, KB, Visual DNA, PM, Docs formels, Pont visuel & Office live (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **Normes, Méthodologie, Cycle de vie, Formulaires, Inspection, Coûts & Audit NIA (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **Narration & Rédaction** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Direction artistique & Systèmes visuels** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographies, Schémas & Graphiques** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Mouvement, Runtime Web & Double rendu** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Production & Portes Qualité** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Modules moteurs V6.0.0–V7.0.0 (`skills/consulting-ppt-master/scripts/`)

| Module | Rôle principal |
|---|---|
| `apex74`–`apex79` | Liaison Excel, analyse forensique, mise en page 60 modèles, HTML `file://`, Pretendard / Office COM, Vision Critic & SBOM |
| `apex80`–`apex82` | Lot RFP multi-fichiers & `.docx`, questions préalables, KB 5 formats + BM25 + loi, script 1:1, annexe PM, scan OOXML ZIP, `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | Matrice True Visual DNA 12 catégories / 72 profils, 8 paires WCAG AA & CVD `Delta-E >= 15.0` |
| `apex84_pm_deliverables.py` | Moteur PM 3 filières (`PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`, `[PENDING_AUDIT]`, `.docx`/`.hwpx`/`.xlsx`) & auditeur AST Excel |
| `apex85_formal_doc_engine.py` | Éditeur `.hwpx` (KS X 6101), `.docx`, `.pdf` & `apply_content_envelope` |
| `apex86_visual_bridge.py` | PPTX 9 archétypes (13 `chrome_style`, pagination auto, verrouillage modèle) & HTML D3 `7.9.2` |
| `apex87_live_office_embed.py` | Intégration M365 `we:webextension` sans macro, widgets 3D Stack & GoalSeek, manifestes LTSC (attribution MIT `Krocean/*`) |

---

## Documentation complémentaire

[Guide utilisateur (EN)](docs/USER_GUIDE.md) | [Guide utilisateur (KO)](docs/USER_GUIDE.ko.md) | [Contrat V7.0.0](skills/consulting-ppt-master/references/v70-contract.md) | [Audit V7.0.0](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [Registre externe](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Release officielle `v7.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
