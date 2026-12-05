# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | **日本語** | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#39種類の統合スキルエコシステム)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12カテゴリ72プロファイルデザインマトリクス)

> **正式リリース `v6.1.0`** — プレゼンテーション制作、RFP 入札提案、および受注後のプロジェクト管理（PM）成果物までを統合自動化するマルチ LLM エンジニアリングフレームワーク（`39` 統合スキル）です。V6.0.0 の編集可能 PPTX およびオフライン `file://` HTML スタジオを基盤に、**RFP-to-Proposal 15 エンジン統合スイート（`apex80`–`apex82`）**、**12 カテゴリ / 72 WCAG 2.1 AA デザインプロファイルマトリクス（`apex83`）**、さらに **SI 構築（`SI_BUILD`）・ISP/ISMP コンサルティング（`ISP_ISMP`）・保守運用（`MAINTENANCE_ITO`）の 3 トラック PM 成果物エンジン（`apex84`）** を正式搭載しました。
>
> 📖 **詳細ユーザーガイド**: [English User Guide](docs/USER_GUIDE.md) | [韓国語詳細ガイド (한국어)](docs/USER_GUIDE.ko.md) — 5分クイックスタート、1文 RFP 提案書・PM 成果物プロンプト、タスク入力カード、`apex_cli.py` 全12コマンド解説、`G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` ゲート、FAQ 収録。

---

## V6.1.0 の主な新機能

1. **RFP-to-Proposal 15 エンジン統合スイート (`apex80`, `apex81`, `apex82`)**:
   - **9 ドメイン RFP フォレンジック解析**: 本文・表・脚注・別添/付録を全件解析し、9 領域（事業概要、現行状況、要件、提出成果物、技術条件、契約条件、評価基準、作成指針、制約条件）と欠落・矛盾・曖昧さを抽出します。
   - **原子的詳細条件分解とオウム返し防止**: 全要件を `SUB-*` 単位に分解して原典座標へ紐付け、**10 項目対応ブループリント** と `detect_rfp_parrot` により単純コピー応答を遮断します。
   - **実配点ガードと Zero-Fabrication**: RFP 原典にない仮想配点の生成を禁止（`UNSPECIFIED_IN_RFP`）し、未確認の提案社証跡（実績・要員・認証・単価等 7 領域）を `[제안사 확인 필요]` として厳格分離します。
   - **13 フォルダ `PROPOSAL_KNOWLEDGE_BASE/` と情報漏洩防止**: 標準マニフェスト（`kb_manifest.json`）、鮮度・ドメイン適合検証（`validate_kb_reuse`）、`.gitignore` 保護、および `scan_public_repo_leak` PII/機密スキャナを備えます。
   - **レッドチーム & Fail-Closed ゲート (`G1`–`G10` + `B1`–`B8`)**: 1 コマンド（`python apex_cli.py proposal run <rfp> --out <dir>`）で **10 大提案成果物（16 ファイル）** を一括生成し、`SUBMISSION_READY` / `DRAFT_PENDING_VENDOR_EVIDENCE` / `BLOCKED` のいずれかで判定します。
2. **12 カテゴリ / 72 プロファイル・トピック別デザインマトリクス (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json`（`CAT-01`..`CAT-12`, `D01`..`D72`）全件 **72 / 72 WCAG 2.1 AA（4.5:1 以上）** 検証済み（`0` 失敗）、既存 `D01`..`D10`（`elite-design-profiles.json`）と 100% 後方互換です。
   - スライド役割別のマルチプロファイル組合せ（`pair-for-proposal`）、`DESIGN.md` および `studio_theme` エクスポートに対応します。
3. **3 トラック PM 成果物エンジン (`apex84_pm_deliverables.py`, `project-management-deliverables`)**:
   - **SI 構築（`SI_BUILD`）**、**ISP/ISMP コンサルティング（`ISP_ISMP`）**、**保守運用（`MAINTENANCE_ITO`）** の全ライフサイクル成果物をオフラインで決定論的に生成します。
   - **実数式入り Excel ワークブック**（3 トラック合計 `365` 数式検証済み: WBS/EVM SPI・CPI、RTM、RAID、ISP 優先度加重マトリクス、6 シート ITSM 台帳、月次 SLA 加重評価表）、編集可能 Pretendard `pm_report_deck.pptx`、ゼロネットワーク `pm_dashboard.html` を生成し、Fail-Closed `PM1`–`PM8` ゲートで検証します。

---

## アーキテクチャおよびエンドツーエンド・パイプライン

```mermaid
flowchart LR
    A["原典資料 (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9ドメイン RFP 解析・SUB-* 分解 (apex56 / apex75 / apex80 / apex81)"]
    B --> C["構成設計・72プロファイル・39スキル (apex83)"]
    C --> D["制約レイアウト・60パターン多様性エンジン (apex76)"]
    D --> E["10大提案成果物パッケージ (apex82: PPTX / HTML / RTM / Red Team)"]
    D --> F["3トラック PM 成果物 (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed ゲート: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["リリース承認済み成果物 + CycloneDX 1.5 SBOM"]
```

---

## 正式版 V6.1.0 認証サマリー

| 検証領域 | 範囲および実測結果 | 証跡ドキュメント |
|---|---|---|
| **Pillar A — 40 スイート全回帰テスト** (`apex60_selftest.py`) | **`40 / 40` スイート、`697 / 697` テスト PASS**（`0` 失敗、`0` スキップ；V6.0.0 `586` + V6.1.0 `111`: `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25） | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — 12 カテゴリ / 72 プロファイル監査** (`apex83_design_profiles.py`) | **`12 / 12` カテゴリ（`CAT-01`..`CAT-12`）、`72 / 72` プロファイル（`D01`..`D72`）**、`72 / 72` WCAG 2.1 AA >= 4.5:1 PASS（`0` 失敗、`0` エラー） | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — 15 エンジン RFP 提案 E2E** (`apex82_proposal_deliverables_gate.py`) | **`10` 大成果物（`16` ファイル）**、編集可能 Pretendard PPTX（`01_detailed` 9 枚 / 77 図形、`03_bid` 8 枚 / 85 図形）、外部参照 0 件 HTML、Red Team `CRITICAL 0 / HIGH 0`、`G1`–`G10`・`B1`–`B8` 全 PASS（`DRAFT_PENDING_VENDOR_EVIDENCE`、`[제안사 확인 필요]` 7 件分離） | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — 3 トラック PM 成果物 E2E** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**、**実数式 Excel `365` 個**（エラー `0`）: `SI_BUILD`（15 ファイル / 115 数式）、`ISP_ISMP`（14 ファイル / 119 数式）、`MAINTENANCE_ITO`（15 ファイル / 131 数式）、5 枚 Pretendard PPTX、オフライン HTML、`PM1`–`PM8` 全 PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — V6.0.0 ベースライン保全** (`apex76` / `apex79`) | **60 枚視覚多様性** `PASS_ZERO_SIMILARITY`（`min_distance = 11`、警告 `0`）+ **ゴールデン E2E** `FULL_LIVE_E2E_PASS`（`RELEASE_APPROVED`、Office COM、Hancom 2024、Chrome `file://` 3 ビューポート、CycloneDX 1.5 SBOM）+ 原典デモ PPTX 4 種無変更 | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — 207 項目受入台帳** (`apex64_acceptance.py`) | **`207 / 207` 全項目解決済み**（V6.0.0 `182` + `V61-001`..`V61-025`；`VERIFIED_SCOPE: 191`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`、スキーマ `v10`） | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="12カテゴリ72プロファイルデザインマトリクス"></a>

## 12 カテゴリ / 72 プロファイル・トピック別デザインマトリクス

[design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)（`apex-design-profiles-v61`）の 72 プロファイルすべてが WCAG 2.1 AA（4.5:1 以上）検証済みです。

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

## 詳細インストールガイド

### 方法 1 — Git クローン + ローカル CLI（開発者推奨）

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install --upgrade pip && python -m pip install -r requirements.txt
python -m playwright install chromium

# リポジトリ整合性、39スキル、72プロファイル、207/207 SHA-256 台帳を検証
python ci/check_source.py --require-original
python apex_cli.py --help
```

### 方法 2 — 公式リリース ZIP (`v6.1.0`)

[GitHub Releases (`v6.1.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0) から `consulting-ppt-master-v6.1.0-official.zip` をダウンロードして展開し、`pip install -r requirements.txt` と `python ci/check_source.py --require-original` を実行します。

### 方法 3 — 統合グローバル・マルチ LLM スキル設定（`~/.agents/skills/` SSOT）

**39 スキル** を `~/.agents/skills/` へコピーし、Antigravity / Claude Code（[CLAUDE.md](CLAUDE.md)）/ Codex（[AGENTS.md](AGENTS.md)）/ Gemini CLI（[GEMINI.md](GEMINI.md)）/ Cursor / Windsurf へジャンクションまたはシンボリックリンク接続します（PowerShell / Bash スクリプトは [README.md](README.md) 参照）。

---

## 検証済み CLI コマンドおよび実践使用例

```bash
# 1. RFP-to-Proposal 10 大成果物パッケージ一括生成 & ゲート検証
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. 12 カテゴリ / 72 プロファイル・デザインマトリクス操作
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. 3 トラック PM 成果物生成 & PM1-PM8 検証
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. 整合性検証・207 項目受入台帳・40 スイート（697 テスト）全回帰
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

### AI エージェント自然言語プロンプト例（1 文実行 UX）

1. **1 文 RFP 入札提案書パッケージ**:
   > *「`@consulting-ppt-master` 添付した RFP を解析し、Red Team 監査と `B1`–`B8` / `G1`–`G10` ゲートを通過する 10 大入札提案成果物パッケージを作成してください。」*
2. **1 文 3 トラック PM 成果物パッケージ**:
   > *「`@project-management-deliverables` 添付 RFP / 事業情報に基づき、`SI_BUILD`（または `ISP_ISMP` / `MAINTENANCE_ITO`）向け全ライフサイクル PM 成果物（実数式 Excel、Pretendard PPTX、オフライン HTML）を生成し、`PM1`–`PM8` を検証してください。」*

---

<a id="39種類の統合スキルエコシステム"></a>

## 39 種類の統合スキルエコシステム

| カテゴリ | スキル名 (`skills/*/SKILL.md`) |
|---|---|
| **オーケストレーション・コア** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 提案・KB・72 プロファイル・PM (V6.1.0 新規)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **構成・コピーライティング** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **アートディレクション・視覚体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **インフォグラフィック・図解・チャート** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **モーション・Web ランタイム・デュアル出力** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **制作・リリース品質ゲート** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## コア V6.0.0–V6.1.0 エンジンモジュール (`skills/consulting-ppt-master/scripts/`)

| モジュール | 主な役割 |
|---|---|
| `apex74`–`apex79` | Excel 連動バインディング、原典解析、60 枚多様性レイアウト、オフライン HTML（D3 v7.9.2 + Three.js r187）、Pretendard 14 ウェイト / Office COM、Vision Critic・SBOM・監査台帳 |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 Engines 1–5**: 9 ドメイン RFP 解析、`SUB-*` 分解、10 項目ブループリント、オウム返し防止、実配点ガード、Zero-Fabrication & 受注戦略 |
| `apex81_proposal_kb_builder.py` | **V6.1.0 Engines 6–10**: 13 フォルダ `PROPOSAL_KNOWLEDGE_BASE/`、鮮度検証、PII 漏洩スキャナ、6 ドメイン技術設計、方法論・WBS・工数計画 |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 Engines 11–15**: 10 大提案成果物（16 ファイル）、編集可能 PPTX、オフライン HTML、想定 Q&A、Red Team & `B1`–`B8` + `G1`–`G10` ゲート |
| `apex83_design_profiles.py` | **V6.1.0 デザインディレクター**: 12 カテゴリ / 72 プロファイル WCAG 2.1 AA マトリクス、マルチプロファイル組合せ、`DESIGN.md` / `studio_theme` 出力 |
| `apex84_pm_deliverables.py` | **V6.1.0 3 トラック PM エンジン**: `SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO` 成果物、実数式 Excel、Pretendard PPTX、オフライン HTML、`PM1`–`PM8` ゲート |

---

## 関連ドキュメント

[User Guide (EN)](docs/USER_GUIDE.md) | [詳細ガイド (KO)](docs/USER_GUIDE.ko.md) | [V6.1.0 契約書](skills/consulting-ppt-master/references/v61-contract.md) | [V6.1.0 監査レポート](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [公式リリース `v6.1.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
