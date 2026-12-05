# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | **日本語** | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#35種類の統合スキルエコシステム)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#例2--オフライン対話型-v60-html-デッキd3-v792--threejs-r187)

> **正式リリース `v6.0.0`** — コンサルティング戦略資料、公共分野 ISP・クラウド DR 提案書、ロック済み企業テンプレート、Excel 実データ連動ネイティブ PowerPoint チャート、およびネットワーク不要で `file://` から即座に動作する D3 v7.9.2 / Three.js r187 インタラクティブ HTML 成果物を生成・検証するマルチ LLM プレゼンテーション・エンジニアリング・フレームワーク（`35` 統合スキル）です。
>
> 📖 **詳細ユーザーガイド（ステップバイステップ解説）**: [English User Guide](docs/USER_GUIDE.md) · [韓国語詳細ガイド (한국어)](docs/USER_GUIDE.ko.md) — 5分クイックスタート、タスク入力カード、実践プロンプト5選、`apex_cli.py` 全コマンド解説、G1–G10 ゲート、FAQ 収録。

---

## アーキテクチャおよびエンドツーエンド・パイプライン

Consulting PPT Master V6.0.0 は、原典トレーサビリティ解析（`apex56`、`apex74`、`apex75`）、60 パターン類似度ゼロを保証する制約ベース・レイアウト合成（`apex76`）、Pretendard OOXML・Windows Office COM・Hancom 2024 検証（`apex78`）、オフライン `file://` ダッシュボード（`apex77`）を、クロスプロバイダー Vision Critic およびセキュリティ・オーケストレーター（`apex79`）の下で統合します。

```mermaid
flowchart LR
    A["原典資料 (RFP / HWPX / PDF / XLSX)"] --> B["根拠抽出・トレーサビリティ解析 (apex56 / apex74 / apex75)"]
    B --> C["構成設計・7レイヤーシーン仕様 (35 Skills)"]
    C --> D["制約レイアウト・多様性エンジン (apex76)"]
    D --> E["編集可能ネイティブ PPTX (Excelチャート連動・Pretendard)"]
    D --> F["オフライン HTML ランタイム (D3 v7.9.2 + Three.js r187)"]
    E --> G["クロスプロバイダー Vision Critic & G1-G10 ゲート (apex79)"]
    F --> G
    G --> H["リリース承認済み成果物 + CycloneDX 1.5 SBOM"]
```

---

## 正式版 V6.0.0 認証サマリー

| 検証領域 | 範囲および実測結果 | 証跡ドキュメント |
|---|---|---|
| **Pillar A — 全回帰テストスイート** (`apex60_selftest.py`) | **`35 / 35` モジュール、`586 / 586` テスト PASS**（`0` 失敗、`0` スキップ） | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — 60パターン視覚多様性監査** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`**（`60 / 60` ページ、`1,770` ペアを `threshold <= 8` で検証、`min_distance = 11`、警告 `0 / 60`） | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — 実環境ゴールデン E2E** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**、`RELEASE_APPROVED`、`secret_leak_scan = CLEAN`（`1376x768` 生成ビジュアル、5枚クロスプロバイダー Vision Critic `APPROVE`、Windows PowerPoint & Excel 16.0 COM、Hancom 2024、Chrome `file://` 3ビューポート QA `1440x900` / `1024x768` / `390x844`、Lucian MIT 12コンポーネント、G1–G10、CycloneDX 1.5 SBOM `30` コンポーネント、ハッシュ連鎖監査台帳） | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — 受入チェックリスト** (`apex64_acceptance.py`) | **`182 / 182` 全項目解決済み**（`VERIFIED_SCOPE: 166`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`） | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## 詳細インストールガイド

### 前提要件

- **Python**: `3.10`–`3.12`（GitHub Actions CI では Python `3.12` で検証済み）
- **Git**: `.gitattributes` による LF 改行管理が有効な最新 Git
- **ブラウザエンジン**: Playwright Chromium（`python -m playwright install chromium`）— `1440x900` / `1024x768` / `390x844` の `file://` 自動 QA 用
- **任意フォント**: **Pretendard** および **Pretendard JP** 静的フォント全14ウェイト（`100, 300, 400, 500, 600, 700, 900`）— 環境変数 `APEX_PRETENDARD_DIR` にフォルダを指定（韓国語専用資料は Pretendard 7種のみで可）
- **任意レンダリング・Office 環境**: LibreOffice（`soffice`/`libreoffice`）、Windows Microsoft PowerPoint & Excel（`pywin32` COM）+ Hancom Office 2024、ライブ Vision Critic 用 OpenAI / Gemini API キーまたは OAuth Codex CLI（`--vision-provider codex-cli`）

### 方法 1 — Git クローン + ローカル CLI（開発者推奨）

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# 任意の環境変数設定
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# リポジトリ整合性、35スキル、182/182 SHA-256 台帳を検証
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

# 任意の環境変数設定
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### 方法 2 — 公式リリース ZIP (`v6.0.0`)

1. [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0) から `consulting-ppt-master-v6.0.0-official.zip` をダウンロードします。
2. 展開後、依存パッケージをインストールして検証を実行します。

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### 方法 3 — 統合グローバル・マルチ LLM スキル設定（`~/.agents/skills/` SSOT）

**35 スキル**を共通の単一信頼ソース（`~/.agents/skills/`）へ一度インストールし、すべての AI コーディングエージェントへ連携します。

| ホスト / エージェント | リポジトリ内の統合ファイル | グローバルスキル配置先 |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + ホスト `image-generator` | `~/.agents/skills/`（直接 SSOT） |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell) グローバル SSOT インストール:**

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

**macOS / Linux (Bash) グローバル SSOT インストール:**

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

## 検証済み CLI コマンドおよび実践使用例

### 例 1 — ソース整合性・受入台帳・全回帰テストの検証

```bash
# 標準ライブラリのみによる SHA-256 台帳 + 35スキル + デモ来歴検証
python ci/check_source.py --require-original

# 182項目の受入チェックリスト検証レポート出力
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json

# 全35テストスイート（586テスト）の実行
python apex_cli.py selftest --out .verify/selftest
```

<a id="例2--オフライン対話型-v60-html-デッキd3-v792--threejs-r187"></a>

### 例 2 — オフライン対話型 V6.0 HTML デッキ（`D3 v7.9.2 + Three.js r187`）

```bash
# オフライン・ショーケース HTML をビルドし、3ビューポート file:// QA を実行
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# 既存のスタンドアロン V6 HTML 成果物を直接 file:// で検証
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### 例 3 — コンサルティング資料生成パイプライン (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### 例 4 — エンタープライズ・ガバナンス、SBOM、セキュリティファジング、ハッシュ台帳

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### 例 5 — ゴールデン E2E 全自動パイプライン (`live-e2e`)

```bash
# 課金なしのローカル検証モード（COM / Hancom / Playwright / G1-G10）
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# OAuth Codex CLI Vision Critic を用いたライブクロスプロバイダー E2E 実行
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### 例 6 — AI エージェントへの自然言語プロンプト例

1. **公共クラウド DR / ISP 提案書の一括生成**:
   > *「`consulting-ppt-master`（`source-storyboard`、`data-storytelling`、`architecture-visualizer`、`dual-render-studio`）を使い、`rfp.hwpx`、`budget.xlsx`、`dr-spec.pdf` を解析して、Excel 連動チャートと Pretendard 書体を備えた 25 枚の編集可能 PPTX と、オフライン `file://` 動作の D3 v7.9.2 + Three.js r187 HTML デッキを生成し、G1–G10 監査を実行してください。」*
2. **ロック済み企業テンプレートを用いた取締役会戦略資料**:
   > *「ロックされた `corp-template.pptx` と `financials.xlsx` に `apex-execution-core` と `design-diversity-engine` を適用し、16 枚の Q4 取締役会資料を作成してください。スライド間の類似度警告 0 件とクロスプロバイダー Vision Critic 検収まで完了させてください。」*
3. **既存 PPTX のフォレンジック監査および視覚的リデザイン**:
   > *「`draft-deck.pptx` を `pptx-quality-audit` と `visual-qa-engine` で診断し、重なりや文字切れを `apex76_layout_diversity.py` で自動修復した上で、静的画像チャートを `chart-craft-director` で編集可能なネイティブ OOXML チャートへ置換し、PDF と HTML の検証レポートを出力してください。」*

---

## 35種類の統合スキルエコシステム

| カテゴリ | スキル名 (`skills/*/SKILL.md`) |
|---|---|
| **オーケストレーション・コア** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **構成・コピーライティング** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **アートディレクション・視覚体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **インフォグラフィック・図解・チャート** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **モーション・Web ランタイム・デュアル出力** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **制作・リリース品質ゲート** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## コア V6.0.0 エンジンモジュール (`skills/consulting-ppt-master/scripts/`)

| モジュール | 主な役割 |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel ワークブック・チャート連動、Pretendard OOXML フォント埋め込み、`chart1.xml` 整合性保証 |
| `apex75_consulting_intel.py` | 高度コンサルティング原典解析（RFP / PDF / XLSX / HWP・HWPX）および Hancom Office 2024 検証 |
| `apex76_layout_diversity.py` | 制約レイアウト・ソルバー、重なり/文字溢れの自律修復、60スライド類似度ゼロ検証 |
| `apex77_runtime_v6.py` | スタンドアロン `file://` HTML ランタイム・コンパイラ & Playwright 3ビューポート QA（D3 `7.9.2`、Three.js `0.187.0`、Lucian UI） |
| `apex78_office_typo.py` | Pretendard 14ウェイト計測エンジンおよび Windows PowerPoint / Excel 16.0 COM 自動化 |
| `apex79_live_ai_orchestrator.py` | DAG オーケストレーター、クロスプロバイダー Vision Critic、CycloneDX 1.5 SBOM、ファジング、Egress 制御、ハッシュ連鎖監査台帳 |

---

## トラブルシューティングおよび関連ドキュメント

- **Windows チェックアウト時の SHA-256 不一致**: `.gitattributes`（`* text=auto eol=lf`）を有効にした状態で `git add --renormalize .` を実行し、LF 改行を維持してください。
- **PDF ベクター表抽出の不整合**: `requirements.txt` では確定的な図形・表抽出を維持するため `PyMuPDF>=1.24,<2.0` を固定しています。
- **Playwright 実行ファイル不足**: Python パッケージ導入後、必ず `python -m playwright install chromium` を実行してください。
- **ドキュメント一覧**: [User Guide (EN)](docs/USER_GUIDE.md) · [詳細ガイド (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [公式リリース `v6.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
