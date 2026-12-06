# Consulting PPT Master V7.0.0 (Sovereign Proposal, PM & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | **日本語** | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![Skills 42](https://img.shields.io/badge/Skills-42%20Unified-1F883D)](#42種類の統合スキルエコシステム)
[![Tests 817/817](https://img.shields.io/badge/Tests-817%2F817%20PASS-1F883D)](skills/consulting-ppt-master/references/v70-official-selftest.json)
[![Acceptance 237/237](https://img.shields.io/badge/Acceptance-237%2F237%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v70-acceptance-checklist.md)
[![Design Matrix 72 Visual DNA](https://img.shields.io/badge/Visual%20DNA-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12カテゴリ72プロファイルvisual-dnaマトリクス)

> **正式リリース `v7.0.0`** — 複数ファイル RFP 入札提案、公式文書（`.docx` および純粋 Python KS X 6101 `.hwpx`）発行、ベースライン安全 3 トラック PM 成果物（静的 Excel AST 監査）、72 種 True Visual DNA レンダリング、さらにオプトイン無マクロ M365 ライブオフィス埋め込みまで統合するマルチ LLM **Sovereign Proposal, PM & Visual Studio**（`42` 統合スキル、`43` 回帰スイート、`817` テスト、`237` 受入基準）です。
>
> 📖 **詳細ユーザーガイド**: [English User Guide](docs/USER_GUIDE.md) | [韓国語詳細ガイド (한국어)](docs/USER_GUIDE.ko.md) — 5分クイックスタート、1文 RFP・PM プロンプト、`apex_cli.py` 全16コマンド解説、`G1`–`G10` / `B1`–`B10` / `PM1`–`PM8` ゲート、FAQ 収録。

---

## V7.0.0 の主な新機能

1. **複数ファイル RFP-to-Proposal 統合エンジン (`apex80`, `apex81`, `apex82`)**:
   - **複数ファイル・`.docx` RFP バンドル (`analyze_rfp_bundle`)**: `.pdf`、`.hwp`、`.hwpx`、`.docx`、`.xlsx`、`.md`、`.txt` を統合解析し、複数ページ PDF 表の結合、スキャン PDF 警告（`ocr_required`）、文書間競合（`cross_doc_conflicts`）を検出します。
   - **22 種以上の電子政府接頭辞・評価階層照合・分量/時間制限 (`P0-1`–`P0-3`)**: `CNR`/`ACR`/`PSR` 等 22 種以上の接頭辞とサマリー/詳細照合（`requirement_reconciliation`）、`mandatory` 分岐を実装。評価表境界の混入を遮断し、結合親子階層と `is_subtotal`、原点数/換算点を照合、ページ/発表時間上限を厳格検証します。
   - **事前質問票・5 フォーマット KB・1:1 スクリプト・Fail-Closed ゲート (`B1`–`B10` + `G1`–`G10`)**: `11_prebid_inquiry_sheet.{xlsx,md,json}` を生成し、`.pdf`/`.hwp`/`.hwpx`/`.docx`/`.xlsx`/`.pptx` + `.meta.json` を韓国語 IT 同義語 BM25 と `korean-law-node` フックで検索。`05_presenter_script` を `03_bid_presentation.pptx` と 1:1 同期し、`12_pm_plan_annex/` を連携、Red Team `HIGH` 遮断（`G9`）と書き込み後 OOXML ZIP 漏洩スキャン（`G10`）を実行します。
2. **12 カテゴリ / 72 プロファイル True Visual DNA (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json`（`apex-design-profiles-v70`）の全 72 プロファイル（`CAT-01`..`CAT-12`, `D01`..`D72`）に `visual_dna`（背景色 `72`、アクセント色 `67`、`chrome_style` `13`、`grid_system` `8`、`elevation` `14`、Pretendard 系書体ペア `13`、重複 `0`）を定義。8 ペア WCAG 2.1 AA >= 4.5:1 と CVD 分離（`Delta-E >= 15.0`）を全件合格し、HTML/PPTX ショーケースを提供します。
3. **公式文書パブリッシャー (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - 純粋 Python **KS X 6101 `.hwpx`**（`apex58_hancom.extract` 往復検証済み）、提出用 **`.docx`**（Pretendard 4 スロットバインド、WCAG 準拠表、`PAGE`/`NUMPAGES`）、LibreOffice **`.pdf`** 正直ステータス返却、および LLM `apply_content_envelope` スロット統合を実行します。
4. **9 アーキタイプ視覚レンダリングブリッジ (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - 9 種ネイティブ PPTX アーキタイプと `13` 種 `chrome_style` 幾何を自動改ページ・顧客テンプレートロック（`--template`）で構築し、同梱 **D3 `7.9.2`** オフライン HTML（`connect-src 'none'`、スライド別動的 `palette`/`visual_dna`、9 種モーション `motion-*`）を LibreOffice + Playwright 3 ビューポート QA で検証します（`--render-qa` 未実行時は `UNVERIFIED` を正直報告）。
5. **3 トラックベースライン安全 PM 成果物 & 静的 Excel AST (`apex84_pm_deliverables.py`)**:
   - `PLAN_BASELINE_ONLY`（デフォルト: 虚偽進捗/SPI/CPI ゼロ、未実施監査 `[PENDING_AUDIT]` 強制）と `EXECUTION_TRACKING`（`--actuals` 必須）を分離。`SI_BUILD`（ICD/ERD、移行/切替ランブック、月次 MM）、`ISP_ISMP`（SW FP + TCO/ROI）、`MAINTENANCE_ITO`（EOSL/容量、MTBF/MTTR）の `.docx`/`.hwpx`/数式 `.xlsx` を生成し、静的 Excel 数式 AST 監査と `--excel-recalc` で検証します。
6. **オプトイン無マクロ ライブオフィス埋め込み (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - M365 `we:webextension`（`fa000000210`）+ `mc:AlternateContent` + HiDPI PNG フォールバックで `.pptx`/`.xlsx` へ安全埋め込み（VBA マクロ `0`、`<iframe>` `0`、外部 URL `0`、Excel `+ > 8000` 文字チャンク保護、`defusedxml` 検証）。3D スタック・What-If GoalSeek ウィジェット・LTSC マニフェスト（`Krocean/*` MIT 出典明記）を提供します。
7. **統合 16 サブコマンド CLI & 環境診断 `doctor` (`apex_cli.py`)**:
   - `doc`、`visual`、`live-office`、`doctor` を追加し、Python・パッケージ・Pretendard・LibreOffice・Playwright・Windows COM の準備状態を即座に診断します。

---

## アーキテクチャおよびエンドツーエンド・パイプライン

```mermaid
flowchart LR
    A["複数ファイル RFP (.pdf/.hwpx/.docx/.xlsx) + 5形式 KB"] --> B["RFP 解析・事前質問票 & BM25/法令フック (apex80 / apex81)"]
    B --> C["72 Visual DNA & 42 スキル (apex83)"]
    C --> D["9アーキタイプ PPTX + D3 v7.9.2 HTML (apex86) & 公式 .docx/.hwpx (apex85)"]
    D --> E["提案パッケージ + 1:1 スクリプト + PM 付録 (apex82) & 3トラック PM (apex84)"]
    E --> F["オプトイン無マクロ M365 ライブオフィス埋込 (apex87)"]
    E --> G["Fail-Closed ゲート: G1-G10 + B1-B10 + PM1-PM8 + OOXML ZIP スキャン"]
    F --> G
    G --> H["承認済み成果物 + 237/237 受入台帳 + SBOM"]
```

---

## 正式版 V7.0.0 認証サマリー

| 検証領域 | 範囲および実測結果 | 証跡ドキュメント |
|---|---|---|
| **Pillar A — 43 スイート全回帰テスト** (`apex60_selftest.py`) | **`43 / 43` スイート、`817 / 817` テスト PASS**（`0` 失敗、`0` スキップ；V6.0.0 `586` + 新規 `231`: `test_apex80` 36, `test_apex81` 34, `test_apex82` 34, `test_apex83` 30, `test_apex84` 31, `test_apex85` 20, `test_apex86` 23, `test_apex87` 23） | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — 12 カテゴリ / 72 Visual DNA 監査** (`apex83_design_profiles.py`) | **`12 / 12` カテゴリ、`72 / 72` プロファイル**: 背景 `72`・アクセント `67`・`chrome_style` `13`・`grid_system` `8`・`elevation` `14`・書体 `13`・重複 `0`、8 ペア WCAG AA 失敗 `0`、CVD 失敗 `0`；HTML（`178,157`B）・13 枚 PPTX（`91,079`B）ショーケース | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — 複数ファイル RFP 提案フルスタック E2E** (`apex82` / `apex85` / `apex86` / `apex87`) | **4 形式バンドル**（`.pdf`+`.hwpx`+`.docx`+`.xlsx`）、要件 `34` 件 / `11` 接頭辞、評価 `7` 件、事前質問 `3` 件、`30` ファイル + `12_pm_plan_annex/`（`13` ファイル）、`01_detailed`（`42` 枚）& `03_bid`（`44` 枚 <-> `44` 枚スクリプト）`VISUAL_RENDER_VERIFIED`、D3 `7.9.2` HTML `PLAYWRIGHT_3VP_PASS`（外部通信 `0`）、`.docx` `5/5`、`.hwpx` `3/3`、インタラクティブ PPTX（`macro_free: true`）、Red Team `critical 0 / high 0`、`failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — 3 トラック PM フルスタック E2E** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`**（`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO` x `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`）、**Excel 数式 `1,478` 個**（全 6 回 `EXCEL_RECALC_PASS`）、`INTERACTIVE_XLSX_VALID`（`macro_free: true`）、`VISUAL_RENDER_VERIFIED` PPTX、`PLAYWRIGHT_3VP_PASS` HTML（外部通信 `0`）、`.docx`/`.hwpx` 100% PASS | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — V6.0.0 ベースライン & `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | **60 枚視覚多様性** `PASS_ZERO_SIMILARITY` + **ゴールデン E2E** `FULL_LIVE_E2E_PASS` + **Doctor** `CORE_READY`（`Python 3.13.2`、Pretendard `14` 種、LibreOffice `26.2.2.2`、Playwright Chromium、Windows COM）+ 原典デモ PPTX 4 種無変更 | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — 237 項目受入台帳** (`apex64_acceptance.py`) | **`237 / 237` 全項目解決済み**（`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 `V70-001`..`V70-030`；`VERIFIED_SCOPE: 221`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`、スキーマ `apex-v7-acceptance-register-v1`） | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

---

<a id="12カテゴリ72プロファイルvisual-dnaマトリクス"></a>

## 12 カテゴリ / 72 プロファイル Visual DNA マトリクス

[design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)（`apex-design-profiles-v70`）の全 72 プロファイルが 8 ペア WCAG 2.1 AA（>= 4.5:1）と CVD 分離（`Delta-E >= 15.0`）をクリアしています。

| カテゴリ ID | トピックカテゴリ | プロファイル範囲 | 数 | 主な用途 |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | 取締役会資料、ISP 戦略、ガバナンス（`elite-design-profiles.json` 互換） |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | 公共 RFP 入札、要件準拠表、デジタル政府、防衛・スマートシティ |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | クラウドネイティブ設計、DevOps 基盤、分散インフラ・DR |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | 基盤モデル、GPU クラスタ、エージェンティック AI、自律システム |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | 決済、機関銀行、デジタル資産、クロスボーダー決済、投資家向け IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | 研究モノグラフ、調査ブリーフ、学術誌、スイス・タイポグラフィ |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B SaaS 製品、協業ワークスペース、テレメトリ分析、コマンド UI |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | 臨床試験、製薬 R&D、病院 EMR 基盤、ゲノミクス、医療ケア |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | 自動車、航空宇宙テレメトリ、スマート工場、クリーンエネルギー ESG |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | 消費者プラットフォーム、ホスピタリティ、クリエイティブ・リテール |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | リアルタイム OLAP、BI レポート、オブザーバビリティ運用、データ解説 |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | シグネチャー表紙、ダークグラス、タクタイル表現、キーノート |

---

## クイックインストール & 検証済み CLI コマンド

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install --upgrade pip && python -m pip install -r requirements.txt
python -m playwright install chromium

# 1. 環境診断・整合性検証・237 項目台帳・43 スイート (817 テスト)
python apex_cli.py doctor
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. 複数ファイル RFP-to-Proposal パッケージ & ゲート検証
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. Visual DNA 72 プロファイル & 3 トラック PM 成果物
python apex_cli.py profiles validate
python apex_cli.py profiles showcase --out-dir ./out_profiles
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. 公式文書 (.docx/.hwpx)・視覚ブリッジ (9アーキタイプ/D3)・無マクロ M365 埋込
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

- **公式リリース ZIP (`v7.0.0`)**: [GitHub Releases (`v7.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
- **統合グローバル SSOT**: `skills/` 配下の全 **42 スキル** を `~/.agents/skills/` へコピーし、Claude Code（[CLAUDE.md](CLAUDE.md)）/ Codex（[AGENTS.md](AGENTS.md)）/ Gemini CLI（[GEMINI.md](GEMINI.md)）/ Cursor / Windsurf へリンクしてください（スクリプトは [README.md](README.md) 参照）。

### AI エージェント自然言語プロンプト例（1 文実行 UX）

1. **1 文複数ファイル RFP 入札提案書パッケージ**:
   > *「`@consulting-ppt-master` 添付 RFP バンドルを解析し、公式 `.docx`/`.hwpx`、9 アーキタイプ PPTX、D3 v7.9.2 HTML、1:1 スクリプト、事前質問票、PM 付録、Red Team 及び `B1`–`B10` / `G1`–`G10` ゲートを通過する V7.0.0 提案パッケージを作成してください。」*
2. **1 文ベースライン安全 3 トラック PM 成果物**:
   > *「`@project-management-deliverables` `SI_BUILD`（または `ISP_ISMP` / `MAINTENANCE_ITO`）向けにベースライン安全 PM 成果物（AST 検証済み Excel、`.docx`/`.hwpx`、PPTX、HTML）を生成し `PM1`–`PM8` を検証してください。」*

---

<a id="42種類の統合スキルエコシステム"></a>

## 42 種類の統合スキルエコシステム

| カテゴリ | スキル名 (`skills/*/SKILL.md`) |
|---|---|
| **オーケストレーション・コア** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 提案・KB・Visual DNA・PM・公式文書・視覚・ライブオフィス (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **構成・コピーライティング** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **アートディレクション・視覚体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **インフォグラフィック・図解・チャート** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **モーション・Web ランタイム・デュアル出力** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **制作・リリース品質ゲート** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## コア V6.0.0–V7.0.0 エンジンモジュール (`skills/consulting-ppt-master/scripts/`)

| モジュール | 主な役割 |
|---|---|
| `apex74`–`apex79` | Excel 連動バインディング、原典解析、60 枚多様性レイアウト、オフライン HTML、Pretendard / Office COM、Vision Critic・SBOM・監査台帳 |
| `apex80_rfp_proposal_intel.py` | 複数ファイル・`.docx` RFP 解析、スキャン PDF 警告、22+ 接頭辞、評価階層照合、分量/時間制限、事前質問票 `.xlsx` |
| `apex81_proposal_kb_builder.py` | 13 フォルダ KB、5 形式実内容抽出 + `.meta.json`、韓国語同義語 BM25、`korean-law-node` 法令フック、漏洩スキャナ |
| `apex82_proposal_deliverables_gate.py` | V7.0.0 提案統合、1:1 スクリプト、`11_prebid`、`12_pm_plan_annex/`、Red Team `HIGH` 遮断、OOXML ZIP スキャン、`B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | 12 カテゴリ / 72 プロファイル True Visual DNA、8 ペア WCAG AA + CVD `Delta-E >= 15.0`、HTML/PPTX ショーケース |
| `apex84_pm_deliverables.py` | 3 トラック PM エンジン（`PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`、`[PENDING_AUDIT]`、`.docx`/`.hwpx`/`.xlsx`、静的 Excel AST 監査） |
| `apex85_formal_doc_engine.py` | 純粋 Python KS X 6101 `.hwpx`（`apex58_hancom` 往復検証）、`.docx`、LibreOffice `.pdf`、`apply_content_envelope` |
| `apex86_visual_bridge.py` | 9 アーキタイプ PPTX（13 `chrome_style`、自動改ページ、`--template` ロック）、D3 `7.9.2` HTML、LibreOffice/Playwright QA |
| `apex87_live_office_embed.py` | オプトイン無マクロ M365 `we:webextension` 埋込、3D スタック・GoalSeek ウィジェット、LTSC マニフェスト（`Krocean/*` MIT 準拠） |

---

## 関連ドキュメント

[User Guide (EN)](docs/USER_GUIDE.md) | [詳細ガイド (KO)](docs/USER_GUIDE.ko.md) | [V7.0.0 契約書](skills/consulting-ppt-master/references/v70-contract.md) | [V7.0.0 監査レポート](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [外部参照レジスタ](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [公式リリース `v7.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
