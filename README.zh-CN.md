# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | **简体中文** | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#完整-42-项统一技能生态)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#24-分类-144-visual-dna-矩阵)

> **正式基线 `v7.0.0` + `v7.1.0-nia-ec` NIA 公共信息化专业引擎 (Engineering Candidate)** — 在完整保留 `v7.0.0` 基线（`42` 项基础技能、`237` 项验收标准、`7` 项核心资产）基础上，扩展至 **`52` 项统一技能**、**`58` 套回归测试 (`apex01`–`apex102`, `904` 项通过)**、**`333` 项验收标准（含 `NI01`–`NI48`）**、**`24` 分类 / `144` 配置 Visual DNA** 及 **`29` 个 `apex_cli.py` 命令（含 `8` 个 NIA 公共 IT 子命令）**。
>
> 📖 **完整分步使用指南**: [English User Guide](docs/USER_GUIDE.md) | [韩文完整指南 (한국어)](docs/USER_GUIDE.ko.md) | [V7.1.0-NIA 契约](skills/consulting-ppt-master/references/v71-nia-contract.md)

---

## V7.1.0-NIA 核心升级 (`apex88`–`apex102`)

1. **NIA 公共标准知识库与法规时效核验 (`apex96_public_standard_kb.py`, `standards`)**：同步 NIA 公告栏 (`99852`, `99860`, `99953`)，支持乱码 CID PDF 渲染 OCR 恢复与 `LOC-01`–`LOC-03` SHA-256 校验。
2. **ISP/ISMP 方法论及第 9 版 2025.12 云优先修订 (`apex97`, `public-plan`)**：涵盖 `ISP-01`–`17`、`ISMP-01`–`20`、`ISP-R01`–`12`，禁止 20 亿韩元以下自动豁免 (`CONDITIONAL_REVIEW_REQUIRED`)。
3. **电子政务 36 流程生命周期与不可变基线 (`apex98`, `public-lifecycle`)**：`PM.A01`–`PM.F03`（含 `F00` 常态轨道）、RACI、冻结基线及变更触发 `STALE` 级联传播。
4. **28 项官方表单与 8 格式离线检验取证 (`apex99`, `apex100`, `public-form`, `public-audit`)**：PII 自动脱敏、防伪签名守卫、`FORM-2018-01`–`28` 可编辑导出及无 AI 确定性检验。
5. **纯 `Decimal` 造价与监理费 Excel COM 对账 (`apex101`, `public-cost`)**：严格分离 6 类金额桶，支持 `2021.1`–`2026.1` 费率库，通过 NIA 官方 XLSX 40 向量 Excel COM 一致性核验（0 偏差）。
6. **5 角色监理、LAW-01 SLA、公共 AI、N13 可视化与 `NI01`–`NI48` 门禁 (`apex102`, `public-ops`, `public-gate`)**：无实测值强制 `BASELINE_ONLY`，支持 `D73`–`D138` 绑定与 Fail-Closed 门禁校验。

---

## V7.0.0 核心升级亮点（保留官方认证基线）

1. **多文件 RFP-to-Proposal 集成引擎 (`apex80`, `apex81`, `apex82`)**：
   - **多文件及 `.docx` RFP 包 (`analyze_rfp_bundle`)**：联合解析 `.pdf`、`.hwp`、`.hwpx`、`.docx`、`.xlsx`、`.md`、`.txt`，合并跨页 PDF 表格，针对扫描件输出 `ocr_required` 告警并检测跨文档冲突（`cross_doc_conflicts`）。
   - **22+ 电子政务前缀、评分层级校验与篇幅/时长守卫 (`P0-1`–`P0-3`)**：支持 `CNR`/`ACR`/`PSR` 等 22+ 前缀与汇总/明细对账（`requirement_reconciliation`）及 `mandatory` 分支；严格隔离评分表边界，恢复合并父子层级、`is_subtotal` 去重及原分/折算分对账；拦截超出 `max_pages` 与 `max_presentation_minutes` 的方案。
   - **标前答疑表、5 格式二进制 KB 与 Fail-Closed 门禁 (`B1`–`B10` + `G1`–`G10`)**：自动生成 `11_prebid_inquiry_sheet.{xlsx,md,json}`；支持 `.pdf`/`.hwp`/`.hwpx`/`.docx`/`.xlsx`/`.pptx` + `.meta.json` 同义词 BM25 检索及 `korean-law-node` 法规核验钩子；`05_presenter_script` 与 `03_bid_presentation.pptx` 1:1 同步，附带 `12_pm_plan_annex/`（`PLAN_BASELINE_ONLY`），阻断红队 `CRITICAL` 与 `HIGH`（`G9`），并在落盘后执行 OOXML ZIP 内部泄漏扫描（`G10`）再绑定 SHA-256。
2. **12 分类 / 72 配置 True Visual DNA (`apex83_design_profiles.py`)**：
   - `design-profiles-catalog.json`（`apex-design-profiles-v70`）为全 72 项配置（`CAT-01`..`CAT-12`, `D01`..`D72`）注入 `visual_dna`（`72` 种独立背景色、`67` 种强调色、`13` 种 `chrome_style` 几何结构、`8` 种 `grid_system`、`14` 种 `elevation`、`13` 种 Pretendard 字体搭配、`0` 重复）。全部通过 8 组 WCAG 2.1 AA（>= 4.5:1）及色觉障碍 CVD 分离（`Delta-E >= 15.0`），并提供交互式 HTML/PPTX 展示集。
3. **正式文档签发引擎 (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**：
   - 生成纯 Python **KS X 6101 OWPML `.hwpx`**（通过 `apex58_hancom.extract` 往返校验）、高管报告 **`.docx`**（Pretendard 四槽位绑定、WCAG 安全配色表、`PAGE`/`NUMPAGES`）、如实返回状态的 LibreOffice **`.pdf`**，以及强制零中圆点与 `[제안사 확인 필요]` 的 LLM `apply_content_envelope` 槽位合并。
4. **9 大原型视觉渲染桥 (`apex86_visual_bridge.py`, `visual-render-bridge`)**：
   - 以 9 种原生 OOXML 原型与 `13` 种 `chrome_style` 几何结构自动分页构建可编辑 PPTX，并支持客户模板锁（`--template`）。
   - 编译内置 **D3 `7.9.2`** 离线 HTML（`connect-src 'none'`，按页动态注入 `palette`/`visual_dna` CSS 变量与 9 类动效 `motion-*`），经 LibreOffice PDF 与 Playwright 三视口（`1440x900`、`1024x768`、`390x844`）验证（未开启 `--render-qa` 时如实标记 `UNVERIFIED`）。
5. **三轨基线安全 PM 交付物与静态 Excel AST 审计 (`apex84_pm_deliverables.py`)**：
   - 严格区分 `PLAN_BASELINE_ONLY`（默认：零虚假进度/SPI/CPI，未执行审计项强制 `[PENDING_AUDIT]`，禁止硬编码 `[PASS]`）与 `EXECUTION_TRACKING`（须提供 `--actuals`）。覆盖 `SI_BUILD`（ICD/ERD、迁移切换手册、月度 MM）、`ISP_ISMP`（软件功能点 FP + TCO/ROI）、`MAINTENANCE_ITO`（EOSL/容量、MTBF/MTTR）的 `.docx`/`.hwpx`/公式 `.xlsx`，并通过静态 Excel 公式 AST 审计与 `--excel-recalc`。
6. **可选无宏 M365 实时办公交互嵌入 (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**：
   - 通过 M365 `we:webextension`（`fa000000210`）+ `mc:AlternateContent` + HiDPI PNG 回退向 `.pptx`/`.xlsx` 嵌入交互组件（零 VBA 宏、零 `<iframe>`、零外部 URL、Excel `+ > 8000` 字符分片防护、`defusedxml` 校验），内置 3D 堆叠与 What-If GoalSeek 组件，并兼容 LTSC 外置清单（`Krocean/*` MIT 规范署名）。
7. **统一 16 子命令 CLI 与环境诊断 `doctor` (`apex_cli.py`)**：
   - 新增 `doc`、`visual`、`live-office`、`doctor`，一键体检 Python、核心依赖、内置 JS、Pretendard 字体、LibreOffice、Playwright Chromium 与 Windows COM 状态。

---

## 架构与端到端流水线

```mermaid
flowchart LR
    A["多文件 RFP (.pdf/.hwpx/.docx/.xlsx) + 5格式 KB"] --> B["RFP 取证、标前答疑与 BM25/法规钩子 (apex80 / apex81)"]
    B --> C["72 项 Visual DNA 与 42 项技能 (apex83)"]
    C --> D["9原型 PPTX + D3 v7.9.2 HTML (apex86) & 正式 .docx/.hwpx (apex85)"]
    D --> E["投标交付包 + 1:1 讲稿 + PM 附录 (apex82) & 三轨 PM (apex84)"]
    E --> F["可选无宏 M365 实时交互嵌入 (apex87)"]
    E --> G["Fail-Closed 门禁: G1-G10 + B1-B10 + PM1-PM8 + OOXML ZIP 扫描"]
    F --> G
    G --> H["已批准发布交付物 + 237/237 验收台账 + SBOM"]
```

---

## 正式版 V7.0.0 认证摘要

| 认证支柱 | 覆盖范围与实测结果 | 审计证据 |
|---|---|---|
| **Pillar A — 43 套件全量回归** (`apex60_selftest.py`) | **`43 / 43` 套件，`817 / 817` 用例全部 PASS**（`0` 失败，`0` 跳过；V6.0.0 `586` + 新增 `231`：`test_apex80` 36、`test_apex81` 34、`test_apex82` 34、`test_apex83` 30、`test_apex84` 31、`test_apex85` 20、`test_apex86` 23、`test_apex87` 23） | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — 12 分类 / 72 Visual DNA 审计** (`apex83_design_profiles.py`) | **`12 / 12` 分类，`72 / 72` 配置**：独立背景 `72`、强调色 `67`、`chrome_style` `13`、`grid_system` `8`、`elevation` `14`、字体搭配 `13`、重复 `0`、8 组 WCAG AA 失败 `0`、CVD 失败 `0`；HTML（`178,157`B）及 13 页 PPTX（`91,079`B）展示 | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — 多文件标书全栈 E2E** (`apex82` / `apex85` / `apex86` / `apex87`) | **4 格式 RFP 包**（`.pdf`+`.hwpx`+`.docx`+`.xlsx`），`34` 需求/`11` 前缀，`7` 评分项，`3` 答疑，`30` 文件 + `12_pm_plan_annex/`（`13` 文件），`01_detailed`（`42` 页）与 `03_bid`（`44` 页 <-> `44` 页讲稿）`VISUAL_RENDER_VERIFIED`，D3 `7.9.2` HTML `PLAYWRIGHT_3VP_PASS`（零外联），`.docx` `5/5`，`.hwpx` `3/3`，交互 PPTX（`macro_free: true`），红队 `critical 0 / high 0`，`failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — 三轨 PM 全栈 E2E** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`**（`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO` x `PLAN_BASELINE_ONLY` & `EXECUTION_TRACKING`），**`1,478` 个实时 Excel 公式**（6 轮全部 `EXCEL_RECALC_PASS`），`INTERACTIVE_XLSX_VALID`（`macro_free: true`），`VISUAL_RENDER_VERIFIED` PPTX，`PLAYWRIGHT_3VP_PASS` HTML（零外联），`.docx`/`.hwpx` 100% PASS | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — V6.0.0 基线与 `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | **60 页多样性** `PASS_ZERO_SIMILARITY` + **黄金 E2E** `FULL_LIVE_E2E_PASS` + **Doctor** `CORE_READY`（`Python 3.13.2`、`14` Pretendard 字体、LibreOffice `26.2.2.2`、Playwright Chromium、Windows COM）+ 4 个原始示例 PPTX 完整保留 | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — 237 项验收台账闭环** (`apex64_acceptance.py`) | **`237 / 237` 全部闭环**（`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0 `V70-001`..`V70-030`；`VERIFIED_SCOPE: 221`、`RESOLVED_SCREEN: 16`、`formal_release_eligible: true`、`errors: []`、Schema `apex-v7-acceptance-register-v1`） | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### V7.1.0 + NIA 集成验证摘要

| 验证维度 | 覆盖范围与实测结果 | 证据文件 |
|---|---|---|
| **58 套件全量回归** (`apex60_selftest.py`) | **`58 / 58` 套件，`904 / 904` 用例 PASS**（`0` 失败，`0` 跳过；GitHub Actions CI 执行 `40` 个自包含模块） | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **24 分类 / 144 Visual DNA 图谱** (`apex83` / `apex91`) | **`24 / 24` 分类，`144 / 144` 配置 (`D01`–`D144`)**、`432` 来源绑定、`M01`–`M32` 语义动效、支持 `--v71` / `--all` CLI | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52 技能・333 验收 ID・Excel COM 对账** (`apex96`–`102`) | **`52` 技能**（基底 `42` + NIA `10`）、**`333` 验收 ID**（含 `NI01`–`NI48`）、**`0 / 120` Excel COM 偏差**（NIA 官方 `AUD-01`–`03` XLSX，`max_abs_diff_krw = 0`） | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="24-分类-144-visual-dna-矩阵"></a>

## 24 分类 / 144 项 Visual DNA 矩阵 (`D01`–`D144`)

结合 [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)（V7.0 基线 `CAT-01`–`12`, `D01`–`D72`）与 [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json)（V7.1-NIA 扩展 `CAT-13`–`24`, `D73`–`D144`，共 144 项 / 432 来源），通过 WCAG 2.1 AA 与 CVD 分离验证（`python apex_cli.py profiles categories --v71`）。

| 分类 ID | 主题分类 | 配置范围 | 数量 | 适用场景 |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | 董事会战略报告、ISP 咨询、治理与高管演讲 |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | 公共部门 RFP 投标、合规矩阵、数字政府与智慧城市 |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | 云原生架构、DevOps 平台、分布式灾备基础设施 |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | 基础大模型、GPU 集群、智能体工作流与自主系统 |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | 支付清算、机构银行、数字资产与投资者关系 IR |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | 研究专著、深度简报、学术期刊与瑞士网格排版 |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | B2B SaaS、协作工作台、遥测分析与命令界面 |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | 临床试验、医药研发、医院 EMR 与基因组学 |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | 汽车航天、智能工厂、清洁能源 ESG 与半导体 |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | 消费平台、酒店、创意代理与高端零售 |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | 实时 OLAP 看板、BI 报表与可观测性运维 |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | 标志性封面、暗色玻璃质感与主题演讲 |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | NIA ISP/ISMP 规划、现状目标蓝图与云优先路线 |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | 国家应急响应、主备灾备拓扑与 RTO/RPO 连续性 |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | 零信任安全、ISMS-P/隐私合规与 SOC 态势 |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | 数据血缘、质量目录与公共开放数据体系 |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | 电子政务法规审计、采购规范与公共 AI 合规 |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | 教育科技平台、高校科研立项与方法论简报 |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | 公共福利协同、区域医疗与适老化界面 |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | 智能电网遥测、ESG 脱碳与环境监测 |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | 公共预算分配、FP/MM 监理 TCO 与投资决策 |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | 公民旅程蓝图、政务体验重构与服务基准 |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | 36 流程 PMO 作战室、SLA/EVM 控制塔 |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | 纪录片主旨演讲、建筑单色制图与 WebGL 宇宙视觉 |

---

## 快速安装与已验证 CLI 示例

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install --upgrade pip && python -m pip install -r requirements.txt
python -m playwright install chromium

# 1. 环境体检、源码完整性、333 项台账与 58 套件 (904 用例) 全量回归
python apex_cli.py doctor
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. 多文件 RFP-to-Proposal 交付包与门禁校验
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. 24 分类 / 144 Visual DNA 图谱与三轨基线安全 PM 交付物
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. 正式文档 (.docx/.hwpx)、视觉渲染桥 (9原型/D3)、无宏 M365 交互嵌入
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

- **发布 ZIP 下载**：前往 [GitHub Releases](https://github.com/bbong95/consulting-ppt-master/releases) 下载最新版本压缩包。
- **统一全局多模型 SSOT**：将 `skills/` 下全部 **52 项技能** 复制至 `~/.agents/skills/`，并链接至 Claude Code（[CLAUDE.md](CLAUDE.md)）、Codex（[AGENTS.md](AGENTS.md)）、Gemini CLI（[GEMINI.md](GEMINI.md)）、Cursor 与 Windsurf（脚本见 [README.md](README.md)）。

### AI 代理一句话自然语言提示词示例

1. **一句话生成多文件 RFP 投标交付包**：
   > *“请调用 `@consulting-ppt-master` 分析附带的多文件 RFP 包，生成含 `.docx`/`.hwpx`、9 原型 PPTX、D3 v7.9.2 HTML、1:1 讲稿、标前答疑表、PM 附录在内的完整 V7.0.0 交付包，并完成红队复核与 `B1`–`B10` / `G1`–`G10` 门禁验证。”*
2. **一句话生成基线安全三轨 PM 交付物包**：
   > *“请调用 `@project-management-deliverables` 基于附带 RFP 或项目说明，生成 `SI_BUILD`（或 `ISP_ISMP` / `MAINTENANCE_ITO`）基线安全 PM 交付包（含 AST 审计公式 Excel、`.docx`/`.hwpx`、PPTX 与离线 HTML 看板）并执行 `PM1`–`PM8` 门禁校验。”*

---

<a id="完整-42-项统一技能生态"></a>

## 完整 52 项统一技能生态 (基础 42 项 + NIA 10 项)

| 类别 | 包含技能 (`skills/*/SKILL.md`) |
|---|---|
| **核心编排** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 提案、KB、Visual DNA、PM、正式文档、视觉桥与实时办公 (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **NIA 公共标准、方法论、生命周期、表单、取证、造价与合规 (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **叙事与文案规范** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **艺术指导与视觉体系** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **信息图、架构图与图表** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **动效、Web 运行时与双端渲染** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **工程交付与发布门禁** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## 核心 V6.0.0–V7.0.0 引擎模块 (`skills/consulting-ppt-master/scripts/`)

| 模块 | 核心职责 |
|---|---|
| `apex74`–`apex79` | Excel 图表实时绑定、深度源文档解析、60 页零相似布局引擎、离线 HTML、Pretendard 14 字重 / Office COM、Vision Critic 与 SBOM |
| `apex80_rfp_proposal_intel.py` | 多文件及 `.docx` RFP 解析、扫描 PDF 告警、22+ 前缀、评分层级对账、篇幅/时长守卫与标前答疑 `.xlsx` |
| `apex81_proposal_kb_builder.py` | 13 目录 `PROPOSAL_KNOWLEDGE_BASE/`、5 格式实内容提取 + `.meta.json`、韩语同义词 BM25、`korean-law-node` 钩子与防泄漏扫描 |
| `apex82_proposal_deliverables_gate.py` | V7.0.0 投标集成：1:1 讲稿、`11_prebid`、`12_pm_plan_annex/`、阻断红队 `HIGH`、落盘后 OOXML ZIP 扫描及 `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | 12 分类 / 72 项 True Visual DNA、8 组 WCAG AA + CVD `Delta-E >= 15.0` 与交互式 HTML/PPTX 展示 |
| `apex84_pm_deliverables.py` | 三轨 PM 引擎（`PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`、`[PENDING_AUDIT]`、`.docx`/`.hwpx`/`.xlsx` 与静态 Excel AST 审计） |
| `apex85_formal_doc_engine.py` | 纯 Python KS X 6101 `.hwpx`（`apex58_hancom` 往返校验）、`.docx`、LibreOffice `.pdf` 与 `apply_content_envelope` |
| `apex86_visual_bridge.py` | 9 原型 PPTX（13 `chrome_style`、自动分页、`--template` 锁定）、D3 `7.9.2` HTML 与 LibreOffice/Playwright QA |
| `apex87_live_office_embed.py` | 可选无宏 M365 `we:webextension` 嵌入、3D 堆叠与 GoalSeek 组件、LTSC 清单（遵守 `Krocean/*` MIT 署名） |

---

## 延伸文档

[完整指南 (EN)](docs/USER_GUIDE.md) | [完整指南 (KO)](docs/USER_GUIDE.ko.md) | [V7.0.0 工程契约](skills/consulting-ppt-master/references/v70-contract.md) | [V7.0.0 审计报告](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [外部参照登记表](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [官方 `v7.0.0` 发布页](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
