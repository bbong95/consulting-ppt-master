# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | **简体中文** | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#完整-39-项统一技能生态)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12-分类-72-设计配置矩阵)

> **正式发布版 `v6.1.0`** — 集战略咨询演示、RFP 招投标方案生成与中标后项目管理（PM）交付于一体的多模型工程框架（`39` 项统一技能）。在 V6.0.0 可编辑 PPTX 与离线 `file://` HTML 工作室基础上，正式引入 **RFP-to-Proposal 15 引擎集成套件（`apex80`–`apex82`）**、**12 主题分类 / 72 项 WCAG 2.1 AA 设计配置矩阵（`apex83`）**，以及面向 **系统建设（`SI_BUILD`）、ISP/ISMP 咨询（`ISP_ISMP`）、运维保障（`MAINTENANCE_ITO`）的三轨 PM 交付物引擎（`apex84`）**。
>
> 📖 **完整分步使用指南**: [English User Guide](docs/USER_GUIDE.md) | [韩文完整指南 (한국어)](docs/USER_GUIDE.ko.md) — 5 分钟快速入门、一句话 RFP 标书与 PM 交付提示词、任务输入卡、`apex_cli.py` 全 12 项命令参考、`G1`–`G10` / `B1`–`B8` / `PM1`–`PM8` 门禁及 FAQ。

---

## V6.1.0 核心升级亮点

1. **RFP-to-Proposal 15 引擎集成套件 (`apex80`, `apex81`, `apex82`)**：
   - **9 大领域 RFP 取证解析**：全量解析正文、表格、脚注与附件，提取 9 大结构化领域（项目概况、现状、需求、交付物、技术条件、合同条件、评分标准、编写指南、约束条件）及遗漏、冲突、歧义项。
   - **原子化细则拆解与防复读检测**：将需求拆解为 `SUB-*` 原子条款并绑定原文坐标，强制执行 **10 项响应蓝图**，并通过 `detect_rfp_parrot` 拦截简单复读响应。
   - **真实评分权重守卫与零虚构原则**：RFP 未注明权重时严禁编造分值（标记 `UNSPECIFIED_IN_RFP`）；7 类投标人资质/业绩/报价/人员等未验证项一律分离为 `[제안사 확인 필요]`。
   - **13 目录 `PROPOSAL_KNOWLEDGE_BASE/` 与防泄漏扫描**：内置标准清单（`kb_manifest.json`）、时效与领域匹配复用校验（`validate_kb_reuse`）、`.gitignore` 隔离及 `scan_public_repo_leak` PII/涉密扫描。
   - **独立红队评审 + Fail-Closed 门禁 (`G1`–`G10` + `B1`–`B8`)**：一条命令（`python apex_cli.py proposal run <rfp> --out <dir>`）生成全部 **10 大投标交付物（16 个文件）**，严格判定 `SUBMISSION_READY`、`DRAFT_PENDING_VENDOR_EVIDENCE` 或 `BLOCKED`。
2. **12 分类 / 72 配置主题化设计矩阵 (`apex83_design_profiles.py`)**：
   - `design-profiles-catalog.json`（`CAT-01`..`CAT-12`, `D01`..`D72`）全部 **72 / 72 通过 WCAG 2.1 AA（>= 4.5:1）** 对比度验证（`0` 失败），与 `D01`..`D10`（`elite-design-profiles.json`）保持 100% 向后兼容。
   - 支持按页面角色多配置自动配对（`pair-for-proposal`）以及 `DESIGN.md` / `studio_theme` 导出。
3. **三轨项目管理（PM）交付物引擎 (`apex84_pm_deliverables.py`, `project-management-deliverables`)**：
   - 完整覆盖 **建设类项目（`SI_BUILD`）**、**ISP/ISMP 规划咨询（`ISP_ISMP`）** 与 **运维托管项目（`MAINTENANCE_ITO`）** 全生命周期交付物。
   - 生成 **真实公式驱动 Excel 工作簿**（三轨累计验证 `365` 个实时公式：WBS/EVM SPI 与 CPI、RTM、RAID、ISP 优先级加权矩阵、6 表 ITSM 运维台账、月度 SLA 加权评分卡）、可编辑 Pretendard `pm_report_deck.pptx`、零外联 `pm_dashboard.html`，并通过 Fail-Closed `PM1`–`PM8` 门禁验证。

---

## 架构与端到端流水线

```mermaid
flowchart LR
    A["原始文档 (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9 领域 RFP 取证与 SUB-* 拆解 (apex56 / apex75 / apex80 / apex81)"]
    B --> C["叙事结构、72 设计配置与 39 项技能 (apex83)"]
    C --> D["约束布局与 60 版式多样性引擎 (apex76)"]
    D --> E["10 大投标交付包 (apex82: PPTX / HTML / RTM / 红队)"]
    D --> F["三轨 PM 交付包 (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed 门禁: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["已批准发布交付物 + CycloneDX 1.5 SBOM"]
```

---

## 正式版 V6.1.0 认证摘要

| 认证支柱 | 覆盖范围与实测结果 | 审计证据 |
|---|---|---|
| **Pillar A — 40 套件全量回归** (`apex60_selftest.py`) | **`40 / 40` 套件，`697 / 697` 用例全部 PASS**（`0` 失败，`0` 跳过；V6.0.0 `586` + V6.1.0 `111`：`test_apex80` 21、`test_apex81` 24、`test_apex82` 23、`test_apex83` 18、`test_apex84` 25） | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — 12 分类 / 72 设计配置审计** (`apex83_design_profiles.py`) | **`12 / 12` 分类（`CAT-01`..`CAT-12`），`72 / 72` 配置（`D01`..`D72`）**，`72 / 72` WCAG 2.1 AA >= 4.5:1 PASS（`0` 对比失败，`0` 错误） | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — 15 引擎 RFP 标书 E2E** (`apex82_proposal_deliverables_gate.py`) | **`10` 大交付物（`16` 个文件）**，可编辑 Pretendard PPTX（`01_detailed` 9 页 / 77 形状、`03_bid` 8 页 / 85 形状），零外联 HTML，红队 `CRITICAL 0 / HIGH 0`，`G1`–`G10` 与 `B1`–`B8` 全 PASS（`DRAFT_PENDING_VENDOR_EVIDENCE`，7 项 `[제안사 확인 필요]` 分离） | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — 三轨 PM 交付物 E2E** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**，**实时 Excel 公式 `365` 个**（`0` 错误）：`SI_BUILD`（15 文件 / 115 公式）、`ISP_ISMP`（14 文件 / 119 公式）、`MAINTENANCE_ITO`（15 文件 / 131 公式），5 页 Pretendard PPTX，离线 HTML，`PM1`–`PM8` 全 PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — V6.0.0 基线完好保留** (`apex76` / `apex79`) | **60 页视觉多样性** `PASS_ZERO_SIMILARITY`（`min_distance = 11`，告警 `0`）+ **真机黄金 E2E** `FULL_LIVE_E2E_PASS`（`RELEASE_APPROVED`、Office COM、Hancom 2024、Chrome `file://` 三视口、CycloneDX 1.5 SBOM）+ 4 个原始示例 PPTX 完整保留 | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — 207 项验收台账闭环** (`apex64_acceptance.py`) | **`207 / 207` 全部闭环**（V6.0.0 `182` + `V61-001`..`V61-025`；`VERIFIED_SCOPE: 191`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`、Schema `v10`） | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="12-分类-72-设计配置矩阵"></a>

## 12 分类 / 72 项主题化设计配置矩阵

[design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)（`apex-design-profiles-v61`）全部 72 项配置均通过 WCAG 2.1 AA（>= 4.5:1）验证。

| 分类 ID | 主题分类 | 配置范围 | 数量 | 适用场景 |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | 董事会战略报告、ISP 咨询、治理与高管主题演讲（兼容 `elite-design-profiles.json`） |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | 公共部门 RFP 投标、合规矩阵、数字政府、国防与智慧城市 |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | 云原生架构、DevOps 平台、开发者工具与分布式灾备基础设施 |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | 基础大模型、GPU 算力集群、智能体工作流与自主系统 |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | 支付清算、机构银行、数字资产、跨境结算与投资者关系 IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | 研究专著、深度简报、学术期刊与瑞士网格排版 |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B SaaS 产品、协作工作台、遥测分析与现代命令界面 |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | 临床试验、医药研发、医院 EMR 平台、基因组学与患者护理 |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | 汽车工程、航空航天遥测、智能工厂、清洁能源 ESG 与晶圆制造 |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | 消费平台、酒店品牌、创意代理、奢侈零售与品牌传播 |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | 实时 OLAP 看板、BI 报表、可观测性运维与可视化数据解读 |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | 高冲击力封面、暗色玻璃质感、拟物交互与主题演讲 |

---

## 快速安装与全局技能配置

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install --upgrade pip && python -m pip install -r requirements.txt
python -m playwright install chromium

# 校验仓库完整性、39 项技能、72 设计配置与 207/207 SHA-256 验收台账
python ci/check_source.py --require-original
python apex_cli.py --help
```

- **官方发布 ZIP (`v6.1.0`)**：前往 [GitHub Releases (`v6.1.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0) 下载 `consulting-ppt-master-v6.1.0-official.zip`。
- **统一全局多模型 SSOT**：将 `skills/` 下全部 **39 项技能** 复制至 `~/.agents/skills/`，并链接至 Claude Code（[CLAUDE.md](CLAUDE.md)）、Codex（[AGENTS.md](AGENTS.md)）、Gemini CLI（[GEMINI.md](GEMINI.md)）、Cursor 与 Windsurf（完整脚本见 [README.md](README.md)）。

---

## 已验证 CLI 与实战示例

```bash
# 1. 一键 RFP-to-Proposal 10 大交付包（16 文件）及知识库安全审计
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. 12 分类 / 72 配置设计矩阵查询、配对与验证
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. 三轨 PM 交付物生成与 PM1-PM8 门禁校验
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. 源码完整性、207 项验收台账与 40 套件（697 用例）全量回归
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

### AI 代理一句话自然语言提示词示例

1. **一句话生成 RFP 投标交付包**：
   > *“请调用 `@consulting-ppt-master` 分析附带的 RFP 文件，生成完整的 10 大投标提交交付物包，并完成红队复核与 `B1`–`B8` / `G1`–`G10` 门禁验证。”*
2. **一句话生成三轨 PM 交付物包**：
   > *“请调用 `@project-management-deliverables` 基于附带 RFP 或项目说明，生成 `SI_BUILD`（或 `ISP_ISMP` / `MAINTENANCE_ITO`）全生命周期 PM 交付包（含实时公式 Excel、Pretendard PPTX 与离线 HTML 看板）并执行 `PM1`–`PM8` 门禁校验。”*

---

<a id="完整-39-项统一技能生态"></a>

## 完整 39 项统一技能生态

| 类别 | 包含技能 (`skills/*/SKILL.md`) |
|---|---|
| **核心编排** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 提案、知识库、72 配置与 PM (V6.1.0 新增)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **叙事与文案规范** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **艺术指导与视觉体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **信息图、架构图与图表** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **动效、Web 运行时与双端渲染** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **工程交付与发布门禁** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## 核心 V6.0.0–V6.1.0 引擎模块 (`skills/consulting-ppt-master/scripts/`)

| 模块 | 核心职责 |
|---|---|
| `apex74`–`apex79` | Excel 图表实时绑定、深度源文档解析、60 页零相似布局引擎、离线 HTML（D3 v7.9.2 + Three.js r187）、Pretendard 14 字重 / Office COM、Vision Critic、CycloneDX 1.5 SBOM 与审计账本 |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 引擎 1–5**：9 领域 RFP 解析、原子 `SUB-*` 拆解、10 项响应蓝图、防复读检测、真实评分权重守卫、零虚构与赢标策略 |
| `apex81_proposal_kb_builder.py` | **V6.1.0 引擎 6–10**：13 目录 `PROPOSAL_KNOWLEDGE_BASE/`、时效与领域复用校验、PII 泄漏扫描、6 大技术方案、方法论/WBS/工时计划 |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 引擎 11–15**：10 大投标交付包（16 文件）、可编辑 PPTX、离线动效 HTML、预测 Q&A、独立红队及 `B1`–`B8` + `G1`–`G10` 门禁 |
| `apex83_design_profiles.py` | **V6.1.0 设计总监**：12 分类 / 72 项 WCAG 2.1 AA 矩阵、多配置自动配对、`DESIGN.md` 与 `studio_theme` 导出 |
| `apex84_pm_deliverables.py` | **V6.1.0 三轨 PM 引擎**：`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO` 交付物、实时公式 Excel、Pretendard PPTX、离线 HTML 与 `PM1`–`PM8` 门禁 |

---

## 延伸文档

[完整指南 (EN)](docs/USER_GUIDE.md) | [完整指南 (KO)](docs/USER_GUIDE.ko.md) | [V6.1.0 工程契约](skills/consulting-ppt-master/references/v61-contract.md) | [V6.1.0 审计报告](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [官方 `v6.1.0` 发布页](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
