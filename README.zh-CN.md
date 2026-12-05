# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | **简体中文** | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#完整-35-项统一技能生态)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#示例-2--离线交互式-v60-html-演示文稿d3-v792--threejs-r187)

> **正式发布版 `v6.0.0`** — 面向多模型协作的演示工程框架（集成 `35` 项统一技能），专为咨询战略报告、公共部门 ISP 与云灾备（DR）方案书、锁定版企业模板、绑定原生 Excel 数据的 PowerPoint 图表以及免联网通过 `file://` 直接运行的 D3 v7.9.2 / Three.js r187 交互式 HTML 交付物打造。
>
> 📖 **完整分步使用指南**: [English User Guide](docs/USER_GUIDE.md) · [韩文完整指南 (한국어)](docs/USER_GUIDE.ko.md) — 包含 5 分钟快速入门、任务输入卡、5 个即用型提示词模板、`apex_cli.py` 全命令参考、G1–G10 门禁说明与常见问题排查。

---

## 架构与端到端流水线

Consulting PPT Master V6.0.0 将源文件取证与双向可追溯性（`apex56`、`apex74`、`apex75`）、保障 60 种版式零相似度的约束布局引擎（`apex76`）、Pretendard OOXML + Windows Office COM + Hancom 2024 校验（`apex78`）以及离线 `file://` 交互看板（`apex77`）统一纳入跨供应商 Vision Critic 与安全编排器（`apex79`）之中。

```mermaid
flowchart LR
    A["原始文档 (RFP / HWPX / PDF / XLSX)"] --> B["取证解析与双向溯源 (apex56 / apex74 / apex75)"]
    B --> C["叙事结构与 7 层场景规范 (35 Skills)"]
    C --> D["约束布局与版式多样性引擎 (apex76)"]
    D --> E["可编辑原生 PPTX (Excel 图表绑定 & Pretendard)"]
    D --> F["离线 HTML 运行时 (D3 v7.9.2 + Three.js r187)"]
    E --> G["跨供应商 Vision Critic 与 G1-G10 门禁 (apex79)"]
    F --> G
    G --> H["已批准发布交付物 + CycloneDX 1.5 SBOM"]
```

---

## 正式版 V6.0.0 认证摘要

| 认证支柱 | 覆盖范围与实测结果 | 审计证据 |
|---|---|---|
| **Pillar A — 全量回归测试** (`apex60_selftest.py`) | **`35 / 35` 模块，`586 / 586` 用例全部 PASS**（`0` 失败，`0` 跳过） | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — 60 版式视觉多样性审计** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`**（`60 / 60` 页，在 `threshold <= 8` 下对比 `1,770` 组，`min_distance = 11`，`0 / 60` 相似告警） | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — 真机黄金 E2E 验证** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**、`RELEASE_APPROVED`、`secret_leak_scan = CLEAN`（`1376x768` 主机生成主视觉、5 页实时跨供应商 Vision Critic `APPROVE`、Windows PowerPoint & Excel 16.0 COM、Hancom 2024、Chrome `file://` 三视口 QA `1440x900` / `1024x768` / `390x844`、12 项 Lucian MIT UI 组件、G1–G10 门禁、CycloneDX 1.5 SBOM `30` 个组件、哈希链不可篡改审计账本） | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — 验收清单闭环** (`apex64_acceptance.py`) | **`182 / 182` 全部闭环**（`VERIFIED_SCOPE: 166`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`） | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## 详细安装指南

### 环境前置要求

- **Python**：`3.10`–`3.12`（GitHub Actions CI 在 Python `3.12` 上完成全量验证）
- **Git**：启用 `.gitattributes` LF 换行规则的最新 Git 客户端
- **浏览器内核**：Playwright Chromium（`python -m playwright install chromium`），用于 `1440x900`、`1024x768`、`390x844` 下的 `file://` 自动化 QA
- **可选字体**：**Pretendard** 与 **Pretendard JP** 全部 14 个静态字重（`100, 300, 400, 500, 600, 700, 900`），可通过环境变量 `APEX_PRETENDARD_DIR` 指定目录（纯韩文文稿仅需 Pretendard 7 个字重）
- **可选渲染与办公组件**：LibreOffice（`soffice`/`libreoffice`）用于 PDF 栅格化；Windows Microsoft PowerPoint & Excel（`pywin32` COM）+ Hancom Office 2024；OpenAI / Gemini API 密钥或 OAuth Codex CLI（`--vision-provider codex-cli`）

### 方式 1 — Git 克隆 + 本地 CLI 安装（推荐开发者使用）

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# 可选环境变量
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# 校验仓库完整性、35 项技能以及 182/182 SHA-256 验收台账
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

# 可选环境变量
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### 方式 2 — 官方发布归档 ZIP (`v6.0.0`)

1. 前往 [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0) 下载 `consulting-ppt-master-v6.0.0-official.zip`。
2. 解压后安装依赖并执行来源与完整性检查：

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### 方式 3 — 统一全局多模型技能安装（`~/.agents/skills/` SSOT）

只需将全部 **35 项技能**安装到唯一可信源（`~/.agents/skills/`），即可一键接入本机所有 AI 编程助手：

| 宿主 / 代理平台 | 仓库内集成入口 | 全局技能目录 |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + 宿主 `image-generator` | `~/.agents/skills/`（直接 SSOT） |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell) 全局 SSOT 安装脚本：**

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

**macOS / Linux (Bash) 全局 SSOT 安装脚本：**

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

## 已验证 CLI 与实战使用示例

### 示例 1 — 源码完整性、验收台账与全量回归检验

```bash
# 纯标准库 SHA-256 验收台账 + 35 项技能 + 演示资产溯源校验
python ci/check_source.py --require-original

# 生成 182 项验收台账完整核验报告
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json

# 运行全部 35 个回归测试套件（586 条测试）
python apex_cli.py selftest --out .verify/selftest
```

<a id="示例-2--离线交互式-v60-html-演示文稿d3-v792--threejs-r187"></a>

### 示例 2 — 离线交互式 V6.0 HTML 演示文稿（`D3 v7.9.2 + Three.js r187`）

```bash
# 编译离线展示 HTML 并在 3 个视口下执行 file:// QA 校验
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# 直接通过 file:// 协议验证已有独立 V6 HTML 交付物
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### 示例 3 — 咨询文稿构建流水线 (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### 示例 4 — 企业治理、CycloneDX SBOM、安全模糊测试与哈希账本

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### 示例 5 — 黄金 E2E 全流程验证 (`live-e2e`)

```bash
# 零计费本地验证模式（COM / Hancom / Playwright / G1-G10）
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# 使用 OAuth Codex CLI Vision Critic 的实时跨供应商 E2E 运行
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### 示例 6 — AI 代理自然语言提示词示例

1. **公共云灾备（DR）/ ISP 标书一键生成**:
   > *“请调用 `consulting-ppt-master`（`source-storyboard`、`data-storytelling`、`architecture-visualizer`、`dual-render-studio`）分析 `rfp.hwpx`、`budget.xlsx` 和 `dr-spec.pdf`，生成 25 页绑定 Excel 原生图表与 Pretendard 字体的可编辑 PPTX，以及离线 `file://` 可运行的 D3 v7.9.2 + Three.js r187 HTML 演示包，并完成 G1–G10 审计。”*
2. **基于锁定企业模板的董事会战略报告**:
   > *“使用锁定的 `corp-template.pptx` 与 `financials.xlsx`，通过 `apex-execution-core` 和 `design-diversity-engine` 生成 16 页 Q4 董事会汇报 PPT，确保幻灯片之间版式相似度告警为 0，并完成跨供应商 Vision Critic 复核。”*
3. **既有 PPTX 取证审计与视觉重构**:
   > *“使用 `pptx-quality-audit` 和 `visual-qa-engine` 诊断 `draft-deck.pptx`，通过 `apex76_layout_diversity.py` 自动修复元素重叠与文本截断，利用 `chart-craft-director` 将静态位图图表替换为可编辑原生 OOXML 图表，并导出 PDF 与 HTML 验证报告。”*

---

## 完整 35 项统一技能生态

| 类别 | 包含技能 (`skills/*/SKILL.md`) |
|---|---|
| **核心编排** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **叙事与文案规范** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **艺术指导与视觉体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **信息图、架构图与图表** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **动效、Web 运行时与双端渲染** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **工程交付与发布门禁** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## 核心 V6.0.0 引擎模块 (`skills/consulting-ppt-master/scripts/`)

| 模块 | 核心职责 |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel 工作簿与图表实时绑定、Pretendard OOXML 字体注入、`chart1.xml` 一致性校验 |
| `apex75_consulting_intel.py` | 深度咨询源文档解析（RFP / PDF / XLSX / HWP·HWPX）与 Hancom Office 2024 校验 |
| `apex76_layout_diversity.py` | 约束求解器、元素重叠与溢出自动修复、60 页零相似度审计 |
| `apex77_runtime_v6.py` | 独立 `file://` HTML 运行时编译器与 3 视口 Playwright QA（D3 `7.9.2`、Three.js `0.187.0`、Lucian UI） |
| `apex78_office_typo.py` | Pretendard 14 字重排版度量引擎与 Windows PowerPoint / Excel 16.0 COM 自动化 |
| `apex79_live_ai_orchestrator.py` | DAG 编排器、跨供应商 Vision Critic、CycloneDX 1.5 SBOM、模糊测试、出口策略校验及哈希链审计账本 |

---

## 故障排查与延伸文档

- **Windows 检出时 SHA-256 不匹配**：确保 `.gitattributes`（`* text=auto eol=lf`）生效，若工作区存在 CRLF，请执行 `git add --renormalize .` 恢复 LF 换行。
- **PDF 表格解析异常**：`requirements.txt` 固定锁定 `PyMuPDF>=1.24,<2.0`，以保证矢量线段与表格提取行为稳定。
- **Playwright 浏览器可执行文件缺失**：安装 Python 依赖后请执行 `python -m playwright install chromium`。
- **更多文档**：[完整指南 (EN)](docs/USER_GUIDE.md) · [完整指南 (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [官方 `v6.0.0` 发布页](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
