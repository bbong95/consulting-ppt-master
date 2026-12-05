# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | **Français** | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#écosystème-complet-des-39-compétences)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#matrice-design-12-catégories-72-profils)

> **Version officielle `v6.1.0`** — Framework multi-LLM d'ingénierie de présentations, de réponses aux appels d'offres (RFP) et de livrables de gestion de projet (`39` compétences unifiées). Enrichit le studio PPTX éditable et HTML hors ligne `file://` de la V6.0.0 avec une **suite intégrée RFP-to-Proposal à 15 moteurs (`apex80`–`apex82`)**, une **matrice design de 12 catégories / 72 profils WCAG 2.1 AA (`apex83`)** et un **moteur de livrables PM sur 3 filières (`apex84` : `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)** avec classeurs Excel à formules réelles, decks PPTX Pretendard et tableaux de bord HTML sans réseau.
>
> 📖 **Guides d'utilisation détaillés** : [English User Guide](docs/USER_GUIDE.md) | [Guide complet coréen (한국어)](docs/USER_GUIDE.ko.md) — démarrage en 5 minutes, prompts en 1 phrase RFP & PM, fiche de mission, référence complète `apex_cli.py` (12 sous-commandes), portes `G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` et FAQ.

---

## Nouveautés majeures de la V6.1.0

1. **Suite intégrée RFP-to-Proposal à 15 moteurs (`apex80`, `apex81`, `apex82`)** :
   - **Analyse forensique RFP sur 9 domaines** : extraction complète du corps, des tableaux, notes de bas de page et annexes sur 9 domaines structurés, avec détection des omissions, conflits et ambiguïtés.
   - **Décomposition atomique & détection Anti-Parrot** : décomposition en sous-conditions `SUB-*` liées aux coordonnées sources, plan de réponse obligatoire en **10 sections** et blocage du copier-coller (`detect_rfp_parrot`).
   - **Garde de pondération réelle & Zero-Fabrication** : aucun poids inventé (`UNSPECIFIED_IN_RFP` si absent du RFP) et séparation systématique des preuves fournisseur non vérifiées via `[제안사 확인 필요]` sur 7 domaines.
   - **Base de connaissances `PROPOSAL_KNOWLEDGE_BASE/` (13 dossiers) & garde anti-fuite** : manifeste `kb_manifest.json`, contrôle de fraîcheur/domaine (`validate_kb_reuse`), protection `.gitignore` et scanner PII/secrets `scan_public_repo_leak`.
   - **Red Team + portes Fail-Closed (`G1`–`G10` + `B1`–`B8`)** : une seule commande (`python apex_cli.py proposal run <rfp> --out <dir>`) génère les **10 livrables (16 fichiers)** et émet `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE` ou `BLOCKED`.
2. **Matrice design thématique 12 catégories / 72 profils (`apex83_design_profiles.py`)** :
   - `design-profiles-catalog.json` (`CAT-01`..`CAT-12`, `D01`..`D72`) vérifié **72 / 72 WCAG 2.1 AA (>= 4.5:1)** (`0` échec), 100 % rétrocompatible avec `D01`..`D10` (`elite-design-profiles.json`), avec appariement multi-profils (`pair-for-proposal`) et export `DESIGN.md` / `studio_theme`.
3. **Moteur de livrables PM 3 filières (`apex84_pm_deliverables.py`, `project-management-deliverables`)** :
   - Cycle de vie complet pour **Intégration / Build (`SI_BUILD`)**, **Conseil `ISP_ISMP`** et **Maintenance / Exploitation (`MAINTENANCE_ITO`)**.
   - Génère des **classeurs Excel à formules réelles** (`365` formules vérifiées sans erreur sur les 3 filières : WBS/EVM SPI & CPI, RTM, RAID, matrice de priorités ISP, registre ITSM à 6 feuilles, tableau de bord SLA pondéré), `pm_report_deck.pptx` éditable Pretendard, `pm_dashboard.html` hors ligne et portes Fail-Closed `PM1`–`PM8`.

---

## Architecture et pipeline de bout en bout

```mermaid
flowchart LR
    A["Documents sources (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["Forensique RFP 9 domaines & SUB-* (apex56 / apex75 / apex80 / apex81)"]
    B --> C["Narration, Matrice 72 profils & 39 compétences (apex83)"]
    C --> D["Mise en page sous contraintes & 60 modèles (apex76)"]
    D --> E["Pack 10 livrables RFP (apex82 : PPTX / HTML / RTM / Red Team)"]
    D --> F["Livrables PM 3 filières (apex84 : SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Portes Fail-Closed : G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["Livrables certifiés + SBOM CycloneDX 1.5"]
```

---

## Synthèse de certification officielle V6.1.0

| Pilier de certification | Périmètre et résultats vérifiés | Preuves |
|---|---|---|
| **Pillar A — Régression 40 suites** (`apex60_selftest.py`) | **`40 / 40` suites, `697 / 697` tests PASS** (`0` échec, `0` ignoré ; `586` V6.0.0 + `111` V6.1.0 : `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — Audit 12 catégories / 72 profils** (`apex83_design_profiles.py`) | **`12 / 12` catégories (`CAT-01`..`CAT-12`), `72 / 72` profils (`D01`..`D72`)**, `72 / 72` WCAG 2.1 AA >= 4.5:1 PASS (`0` défaut de contraste) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — E2E Proposition RFP (15 moteurs)** (`apex82_proposal_deliverables_gate.py`) | **`10` livrables (`16` fichiers)**, PPTX Pretendard éditable (`01_detailed` 9 slides / 77 formes, `03_bid` 8 slides / 85 formes), HTML sans lien externe, Red Team `CRITICAL 0 / HIGH 0`, `G1`–`G10` & `B1`–`B8` tous PASS (`DRAFT_PENDING_VENDOR_EVIDENCE`, 7 preuves `[제안사 확인 필요]` séparées) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — E2E Livrables PM 3 filières** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**, **`365` formules Excel réelles** (`0` erreur) : `SI_BUILD` (15 fichiers / 115 formules), `ISP_ISMP` (14 fichiers / 119 formules), `MAINTENANCE_ITO` (15 fichiers / 131 formules), PPTX 5 slides, HTML hors ligne, `PM1`–`PM8` tous PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — Socle V6.0.0 préservé** (`apex76` / `apex79`) | Diversité 60 diapositives `PASS_ZERO_SIMILARITY` (`min_distance = 11`, `0` alerte) + Golden E2E `FULL_LIVE_E2E_PASS` + 4 PPTX démo originaux intacts | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — Registre d'acceptation 207 points** (`apex64_acceptance.py`) | **`207 / 207` résolus** (`182` V6.0.0 + `V61-001`..`V61-025` ; `VERIFIED_SCOPE: 191`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, schéma `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="matrice-design-12-catégories-72-profils"></a>

## Matrice design thématique (12 catégories / 72 profils)

Les 72 profils de [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) sont tous vérifiés WCAG 2.1 AA (>= 4.5:1).

| ID Catégorie | Catégorie thématique | Plage | Nb | Cas d'usage principaux |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | Comités de direction, conseil ISP, gouvernance (compatible `elite-design-profiles.json`) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | Appels d'offres publics, matrices de conformité, État numérique, villes intelligentes |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | Architecture cloud-native, plateformes DevOps, infra distribuée & PRA |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | Modèles de fondation, clusters GPU, flux IA agentiques, systèmes autonomes |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | Paiements, banque institutionnelle, actifs numériques, relations investisseurs |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | Monographies de recherche, notes d'analyse, grilles typographiques suisses |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | Produits B2B SaaS, espaces collaboratifs, télémétrie et interfaces de commande |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | Essais cliniques, R&D pharmaceutique, plateformes EMR hospitalières, génomique |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | Automobile, aérospatiale, usines intelligentes, énergie propre ESG, semi-conducteurs |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | Plateformes grand public, hôtellerie, agences créatives, retail de luxe |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | Tableaux de bord OLAP temps réel, reporting BI, observabilité opérationnelle |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | Couvertures signature, verre sombre, contrôles tactiles et keynotes |

---

## Installation rapide & exemples CLI vérifiés

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium
python ci/check_source.py --require-original

# 1. Pack 10 livrables RFP (16 fichiers) & audit KB
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. Matrice design 12 catégories / 72 profils
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. Livrables PM 3 filières & portes PM1-PM8
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. Registre 207/207 & 40 suites de régression (697 tests)
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

### Prompts en 1 phrase pour agents IA

1. **Pack proposition RFP en 1 phrase** :
   > *« `@consulting-ppt-master` Analyse le RFP joint et génère le dossier complet de soumission en 10 livrables avec revue Red Team et vérification des portes `B1`–`B8` / `G1`–`G10`. »*
2. **Pack livrables PM 3 filières en 1 phrase** :
   > *« `@project-management-deliverables` Génère l'ensemble des livrables PM du cycle de vie (`SI_BUILD`, `ISP_ISMP` ou `MAINTENANCE_ITO`) avec classeurs Excel à formules réelles, PPTX Pretendard, tableau de bord HTML hors ligne et validation `PM1`–`PM8`. »*

---

<a id="écosystème-complet-des-39-compétences"></a>

## Écosystème complet des 39 compétences

| Catégorie | Compétences incluses (`skills/*/SKILL.md`) |
|---|---|
| **Orchestration & Noyau** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **Proposition RFP, KB, 72 Profils & PM (V6.1.0)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **Narration & Rédaction** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **Direction artistique & Systèmes visuels** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **Infographies, Schémas & Graphiques** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **Mouvement, Runtime Web & Double rendu** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **Production & Portes Qualité** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## Modules moteurs V6.0.0–V6.1.0 (`skills/consulting-ppt-master/scripts/`)

| Module | Rôle principal |
|---|---|
| `apex74`–`apex79` | Liaison Excel, analyse forensique, mise en page 60 modèles, HTML `file://` (D3 v7.9.2 + Three.js r187), Pretendard / Office COM, Vision Critic & SBOM |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 Moteurs 1–5** : analyse RFP 9 domaines, `SUB-*`, plan 10 sections, Anti-Parrot, garde de pondération, Zero-Fabrication & stratégie |
| `apex81_proposal_kb_builder.py` | **V6.1.0 Moteurs 6–10** : `PROPOSAL_KNOWLEDGE_BASE/` (13 dossiers), contrôle de fraîcheur, scanner PII, conception 6 domaines & coûts/WBS |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 Moteurs 11–15** : pack 10 livrables (16 fichiers), PPTX éditable, HTML hors ligne, Q&A, Red Team & portes `B1`–`B8` + `G1`–`G10` |
| `apex83_design_profiles.py` | **V6.1.0 Directeur Design** : matrice 12 catégories / 72 profils WCAG 2.1 AA, appariement multi-profils, export `DESIGN.md` & `studio_theme` |
| `apex84_pm_deliverables.py` | **V6.1.0 Moteur PM 3 filières** : `SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`, Excel à formules réelles, PPTX Pretendard, HTML hors ligne & `PM1`–`PM8` |

---

## Documentation complémentaire

[Guide utilisateur (EN)](docs/USER_GUIDE.md) | [Guide utilisateur (KO)](docs/USER_GUIDE.ko.md) | [Contrat V6.1.0](skills/consulting-ppt-master/references/v61-contract.md) | [Audit V6.1.0](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [Release officielle `v6.1.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
