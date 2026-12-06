<div dir="rtl">

# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | **العربية** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#منظومة-المهارات-الموحدة-42-مهارة)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#مصفوفة-التصميم-المصنفة-24-فئة-144-ملفًا)

> **الإصدار الرسمي `v7.0.0` + محرك NIA للأنظمة العامة `v7.1.0-nia-ec` (مرشح هندسي)** — يحافظ على خط الأساس المعتمد (`42` مهارة أساسية، `237` بند قبول، `7` أصول أساسية) ويوسّعه إلى **`52` مهارة موحدة**، و**`58` حزمة اختبار انحداري (`apex01`–`apex102`, `904` اختبارات ناجحة)**، و**`333` بند قبول (شاملة `NI01`–`NI48`)**، و**`24` فئة / `144` ملف Visual DNA**، و**`29` أمرًا عبر `apex_cli.py` (تشمل `8` أوامر NIA)**.
>
> 📖 **أدلة الاستخدام المفصلة**: [الدليل الإنجليزي (English User Guide)](docs/USER_GUIDE.md) | [الدليل الكوري المفصل (한국어)](docs/USER_GUIDE.ko.md) | [عقد V7.1.0-NIA](skills/consulting-ppt-master/references/v71-nia-contract.md)

---

## أبرز إضافات V7.1.0-NIA (`apex88`–`apex102`)

1. **قاعدة معايير NIA والتحقق من القوانين (`apex96`, `standards`)**: مزامنة لوحات NIA (`99852`, `99860`, `99953`)، واستعادة PDF عبر OCR، والتحقق من SHA-256 لـ `LOC-01`–`LOC-03`.
2. **منهجية ISP/ISMP ومراجعة الإصدار 9 (2025.12) (`apex97`, `public-plan`)**: تنفيذ `ISP-01`–`17` و`ISMP-01`–`20` و`ISP-R01`–`12` مع منع الإعفاء التلقائي دون 20 مليار وون (`CONDITIONAL_REVIEW_REQUIRED`).
3. **دورة حياة الحكومة الإلكترونية من 36 عملية (`apex98`, `public-lifecycle`)**: مسارات `PM.A01`–`PM.F03` (`F00`)، ومصفوفة RACI، وتجميد خط الأساس ونشر حالة `STALE`.
4. **28 نموذجًا رسميًا وفحص 8 صيغ دون اتصال (`apex99`, `apex100`, `public-form`, `public-audit`)**: حماية PII ومنع تزوير التواقيع، وتوليد `.docx`/`.hwpx`/`.xlsx`، والفحص الحتمي دون ذكاء اصطناعي.
5. **محرك التكاليف بدقة `Decimal` ومطابقة Excel COM (`apex101`, `public-cost`)**: فصل 6 سلال مالية، ومطابقة حاسبات NIA الرسمية عبر 40 متجهًا في Excel COM دون أي فرق (`0`).
6. **تدقيق 5 مسارات، تشغيل SLA وفق LAW-01، ذكاء اصطناعي عام وبوابة `NI01`–`NI48` (`apex102`, `public-ops`, `public-gate`)**: فرض `BASELINE_ONLY` عند غياب القياسات الفعلية وربط تصاميم `D73`–`D138`.

---

## أبرز إضافات الإصدار V7.0.0 (خط الأساس المعتمد)

1. **محرك RFP-to-Proposal متعدد الملفات (`apex80`، `apex81`، `apex82`)**:
   - **حزمة RFP متعددة الملفات وتنسيق `.docx` (`analyze_rfp_bundle`)**: تحليل `.pdf` و`.hwp` و`.hwpx` و`.docx` و`.xlsx` و`.md` و`.txt` مع دمج جداول PDF متعددة الصفحات وتحذير PDF الممسوح ضوئيًا (`ocr_required`) وكشف التعارضات بين المستندات (`cross_doc_conflicts`).
   - **22+ بادئة حكومية ومطابقة هرمية التقييم (`P0-1`–`P0-3`)**: كشف `CNR`/`ACR`/`PSR` وأكثر من 22 بادئة مع مطابقة الملخص/التفاصيل وفرض حدود الصفحات ووقت العرض.
   - **استفسارات ما قبل العطاء وقاعدة معرفة 5 صيغ ونص 1:1 وبوابات (`B1`–`B10` + `G1`–`G10`)**: توليد `11_prebid_inquiry_sheet.{xlsx,md,json}`، وفهرسة 5 صيغ مع BM25 ومؤشر `korean-law-node`، ومزامنة `05_presenter_script` 1:1 مع شرائح `03_bid_presentation.pptx`، وإلحاق `12_pm_plan_annex/`، وحظر Red Team لدرجة `HIGH` (`G9`) وفحص تسرب أجزاء OOXML ZIP بعد الكتابة (`G10`).
2. **مصفوفة True Visual DNA (12 فئة / 72 ملفًا) (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json` (`apex-design-profiles-v70`) بـ `72` خلفية فريدة، `67` لون تمييز، `13` نمط `chrome_style`، `8` أنظمة `grid_system`، `14` نمط `elevation`، `13` اقتران خطوط Pretendard، `0` تكرار، والتحقق من 8 أزواج WCAG 2.1 AA وفصل CVD (`Delta-E >= 15.0`).
3. **ناشر المستندات الرسمية (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - توليد **`.hwpx` (KS X 6101)** ببايثون نقي مع تحقق دائري عبر `apex58_hancom.extract`، و**`.docx`** تنفيذي، و**`.pdf`** عبر LibreOffice بحالة صادقة، ودمج LLM via `apply_content_envelope`.
4. **جسر العرض البصري ذو 9 أنماط (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - بناء 9 أنماط PPTX أصلية مع تقسيم تلقائي وقفل قوالب العملاء (`--template`)، وHTML دون شبكة بـ **D3 `7.9.2`** مع ثيم وحركة مخصصة لكل شريحة وفحص LibreOffice + Playwright لـ 3 مقاسات شاشة.
5. **محرك إدارة المشاريع ثلاثي المسارات الآمن لخط الأساس (`apex84_pm_deliverables.py`)**:
   - فصل `PLAN_BASELINE_ONLY` (الافتراضي: `ev=0.0`، `ac=0.0`، ومنع `[PASS]` الثابت لصالح `[PENDING_AUDIT]`) عن `EXECUTION_TRACKING` (`--actuals`). يتضمن مخرجات `.docx`/`.hwpx`/`.xlsx` متعمقة ومدقق AST ثابت لصيغ Excel + `--excel-recalc`.
6. **تضمين Office تفاعلي دون ماكرو (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - تضمين M365 `we:webextension` (`fa000000210`) + `mc:AlternateContent` + صور PNG احتياطية دون أي وحدات ماكرو VBA أو `<iframe>` أو روابط خارجية، مع حارس تقسيم Excel (`+ > 8000`) وفحص `defusedxml`، وودجات 3D Stack وGoalSeek، وتوافق LTSC الاختياري وفق إسناد MIT لـ `Krocean/*`.
7. **واجهة CLI موحدة بـ 16 أمرًا فرعيًا وأمر `doctor` (`apex_cli.py`)**:
   - إضافة `doc` و`visual` و`live-office` و`doctor`.

---

## البنية المعمارية وخط الإنتاج المتكامل

<div dir="ltr">

```mermaid
flowchart LR
    A["Multi-File RFP (.pdf/.hwpx/.docx/.xlsx) + 5-Format KB"] --> B["RFP Forensics, Pre-Bid Sheet & BM25/Law Hook (apex80 / apex81)"]
    B --> C["72-Profile Visual DNA & 42 Skills (apex83)"]
    C --> D["9-Archetype PPTX + D3 v7.9.2 HTML (apex86) & Formal .docx/.hwpx (apex85)"]
    D --> E["Proposal Package + 1:1 Script + PM Annex (apex82) & 3-Track PM (apex84)"]
    E --> F["Opt-In Macro-Free M365 Embed (apex87)"]
    E --> G["Fail-Closed Gates: G1-G10 + B1-B10 + PM1-PM8 + OOXML ZIP Scan"]
    F --> G
    G --> H["Release-Approved Deliverables + 237/237 Register + SBOM"]
```

</div>

---

## ملخص الاعتماد الرسمي للإصدار V7.0.0

| ركيزة التحقق | النطاق والنتائج الفعلية | مستند الإثبات |
|---|---|---|
| **Pillar A — الاختبارات الانحدارية (43 حزمة)** (`apex60_selftest.py`) | **`43 / 43` حزمة، `817 / 817` اختبار PASS** (`0` فشل، `0` تخطي؛ `586` أساس V6.0.0 + `231` عبر `test_apex80`..`test_apex87`) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — تدقيق Visual DNA (12 فئة / 72 ملفًا)** (`apex83_design_profiles.py`) | **`12 / 12` فئة، `72 / 72` ملفًا**: `72` خلفية فريدة، `67` لون تمييز، `13` `chrome_style`، `8` `grid_system`، `14` `elevation`، `13` اقتران خطوط، `0` فشل WCAG/CVD؛ عروض HTML (`178,157` بايت) وPPTX (`91,079` بايت) | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — اختبار E2E لمقترح RFP متعدد الملفات** (`apex82`–`apex87`) | حزمة 4 صيغ، `34` متطلبًا / `11` بادئة، `7` معايير تقييم، `3` استفسارات، `30` ملفًا + `12_pm_plan_annex/` (`13` ملفًا)، PPTX (`42` و`44` شريحة) `VISUAL_RENDER_VERIFIED`، HTML `PLAYWRIGHT_3VP_PASS`، `.docx` `5/5`، `.hwpx` `3/3`، Red Team `critical 0 / high 0`، `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — اختبار E2E لإدارة المشاريع (3 مسارات × وضعين)** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO` في `PLAN_BASELINE_ONLY` و`EXECUTION_TRACKING`)، **`1,478` صيغة Excel** (`EXCEL_RECALC_PASS` للجميع)، `INTERACTIVE_XLSX_VALID`، `VISUAL_RENDER_VERIFIED` PPTX، `PLAYWRIGHT_3VP_PASS` HTML | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — خط أساس V6.0.0 وفحص `doctor`** (`apex76` / `apex79` / `apex_cli.py`) | تنوع 60 شريحة `PASS_ZERO_SIMILARITY` + E2E ذهبي + `doctor` `CORE_READY` (`Python 3.13.2`، Pretendard `14`، LibreOffice `26.2.2.2`، Playwright، Windows COM) + 4 ملفات PPTX أصلية سليمة | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — سجل القبول الرسمي (237 بندًا)** (`apex64_acceptance.py`) | **إغلاق `237 / 237` بندًا بالكامل** (`182` V6.0.0 + `25` V6.1.0 + `30` V7.0.0؛ `VERIFIED_SCOPE: 221`، `RESOLVED_SCREEN: 16`، `formal_release_eligible: true`، `errors: []`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### ملخص التحقق المتكامل للإصدار V7.1.0 + NIA

| محور التحقق | النطاق والنتائج | الدليل |
|---|---|---|
| **اختبارات الانحدار (58 حزمة)** (`apex60_selftest.py`) | **`58 / 58` حزمة، `904 / 904` اختبار PASS** (`0` فشل، `0` تخطي؛ يشغل GitHub Actions CI `40` وحدة ذاتية الاكتفاء) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **مصفوفة 24 فئة / 144 ملف Visual DNA** (`apex83` / `apex91`) | **`24 / 24` فئة، `144 / 144` ملفًا (`D01`–`D144`)**، `432` مرجع تصميم، وصفات حركة `M01`–`M32`، ودعم `--v71` / `--all` عبر CLI | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52 مهارة و333 بند قبول ومطابقة Excel COM** (`apex96`–`102`) | **`52` مهارة** (`42` أساسية + `10` لـ NIA)، **`333` بند قبول** (شاملة `NI01`–`NI48`)، و**`0 / 120` فوارق Excel COM** مقابل ملفات NIA الرسمية | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="مصفوفة-التصميم-المصنفة-24-فئة-144-ملفًا"></a>

## مصفوفة التصميم المصنفة (24 فئة / 144 ملفًا: `D01`–`D144`)

تجمع بين الملفات الأساسية الـ 72 في [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) (`CAT-01`–`12`, `D01`–`D72`) والملفات الـ 72 الإضافية للقطاعات وNIA في [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) (`CAT-13`–`24`, `D73`–`D144`)، معتمدة وفق WCAG 2.1 AA وCVD (`python apex_cli.py profiles categories --v71`).

| معرف الفئة | الفئة الموضوعية | النطاق | العدد | الاستخدام الرئيسي |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | عروض مجالس الإدارة واستشارات ISP والحوكمة |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | مناقصات القطاع العام ومصفوفات الامتثال والحكومة الرقمية |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | البنية السحابية الأصلية ومنصات DevOps والبنية الموزعة |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | النماذج التأسيسية وعناقيد GPU وتدفقات الذكاء الوكيل |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | المدفوعات والبنوك المؤسسية والأصول الرقمية وعلاقات المستثمرين |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | الأبحاث التخصصية والموجزات والشبكات السويسرية |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | منتجات SaaS ومساحات العمل ولوحات التتبع |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | التجارب السريرية وأبحاث الأدوية ومنصات EMR |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | السيارات والطيران والمصانع الذكية والطاقة النظيفة |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | منصات المستهلك والضيافة والوكالات الإبداعية |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | لوحات OLAP الفورية وتقارير BI والمراقبة التشغيلية |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | أغلفة مميزة والزجاج الداكن والعروض الرئيسية |
| `CAT-13` | Public ISP & Information Planning | `D73` – `D78` | 6 | تخطيط ISP/ISMP العام وخرائط التحول السحابي |
| `CAT-14` | Disaster Safety & Business Continuity | `D79` – `D84` | 6 | الاستجابة للكوارث وبنية التعافي واستمرارية الأعمال |
| `CAT-15` | Cybersecurity & Privacy Governance | `D85` – `D90` | 6 | الثقة الصفرية وضوابط ISMS-P والخصوصية وعمليات SOC |
| `CAT-16` | Data Governance & Analytics | `D91` – `D96` | 6 | تتبع البيانات وجودة الكتالوجات والبيانات الحكومية المفتوحة |
| `CAT-17` | Legal, Policy & Regulatory Compliance | `D97` – `D102` | 6 | تدقيق اللوائح الحكومية والمشتريات وحوكمة الذكاء الاصطناعي |
| `CAT-18` | Education, Research & Academic | `D103` – `D108` | 6 | منصات التعليم والمنح البحثية والمنهجيات العلمية |
| `CAT-19` | Healthcare, Senior Care & Welfare | `D109` – `D114` | 6 | شبكات الرعاية العامة والصحة الإقليمية والواجهات الميسرة |
| `CAT-20` | Industrial, Energy & Environment | `D115` – `D120` | 6 | الشبكات الذكية وبيانات ESG والمراقبة البيئية |
| `CAT-21` | Finance, Budget & Investment | `D121` – `D126` | 6 | توزيع الميزانية العامة وتكاليف FP/MM وتكلفة التدقيق |
| `CAT-22` | Product, UX & Service Innovation | `D127` – `D132` | 6 | تصميم تجربة المواطن وإعادة هندسة الخدمات الرقمية |
| `CAT-23` | Program Management & PMO Operations | `D133` – `D138` | 6 | مكاتب إدارة المشاريع لـ 36 عملية ولوحات SLA/EVM |
| `CAT-24` | Signature Design, Culture & Storytelling | `D139` – `D144` | 6 | العروض الوثائقية والرسومات المعمارية ومشاهد WebGL |

---

## التثبيت وأمثلة سطر الأوامر المعتمدة

<div dir="ltr">

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium

# 1. التشخيص وسلامة المستودع وسجل 333/333 و58 حزمة (904 اختبارات)
python apex_cli.py doctor
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json
python apex_cli.py selftest --out .verify/selftest

# 2. حزمة مقترح RFP متعدد الملفات وبوابات B1-B10 + G1-G10
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx

# 3. مصفوفة 24 فئة / 144 Visual DNA ومخرجات PM الآمنة لخط الأساس
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --excel-recalc --render-qa --interactive-office

# 4. المستندات الرسمية (.docx/.hwpx) وجسر العرض البصري وتضمين M365 دون ماكرو
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
```

</div>

---

<a id="منظومة-المهارات-الموحدة-42-مهارة"></a>

## منظومة المهارات الموحدة (52 مهارة: 42 أساسية + 10 NIA)

| الفئة | المهارات المشمولة (`skills/*/SKILL.md`) |
|---|---|
| **التنسيق والنواة الأساسية** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP وKB والتصميم وPM والوثائق الرسمية وجسر العرض وتضمين Office (V6.1–V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **معايير ومنهجيات ونماذج وتدقيق وتكاليف NIA العامة (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **السرد وصياغة المحتوى** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **التوجيه الفني والأنظمة البصرية** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **الإنفوجرافيك والمخططات والرسوم البيانية** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **الحركة وبيئة الويب والعرض المزدوج** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **الإنتاج وبوابات جودة الإصدار** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## وحدات المحرك V6.0.0–V7.0.0 (`skills/consulting-ppt-master/scripts/`)

| الوحدة | المسؤولية الرئيسية |
|---|---|
| `apex74`–`apex79` | ربط Excel، تحليل المصادر، التخطيط المقيد لـ 60 شريحة، HTML عبر `file://`، Pretendard / Office COM، مراجعة Vision Critic وSBOM |
| `apex80`–`apex82` | حزمة RFP متعددة الملفات وتنسيق `.docx`، استفسارات ما قبل العطاء، قاعدة معرفة 5 صيغ، نص 1:1، ملحق PM، فحص OOXML ZIP، بوابات `B1`–`B10` + `G1`–`G10` |
| `apex83_design_profiles.py` | مصفوفة 12 فئة / 72 ملفًا True Visual DNA و8 أزواج WCAG AA وفصل CVD |
| `apex84_pm_deliverables.py` | محرك PM ثلاثي المسارات الآمن لخط الأساس (`PLAN_BASELINE_ONLY` مقابل `EXECUTION_TRACKING`) ومدقق AST لصيغ Excel |
| `apex85_formal_doc_engine.py` | ناشر `.hwpx` (KS X 6101) و`.docx` و`.pdf` ودمج `apply_content_envelope` |
| `apex86_visual_bridge.py` | PPTX بـ 9 أنماط أصلية (13 `chrome_style`، تقسيم تلقائي، قفل القوالب) وD3 `7.9.2` HTML |
| `apex87_live_office_embed.py` | تضمين M365 `we:webextension` دون ماكرو، ودجات 3D Stack وGoalSeek، وتوافق LTSC (إسناد MIT لـ `Krocean/*`) |

---

## الوثائق والمراجع

[دليل الاستخدام (EN)](docs/USER_GUIDE.md) | [دليل الاستخدام (KO)](docs/USER_GUIDE.ko.md) | [عقد V7.0.0](skills/consulting-ppt-master/references/v70-contract.md) | [تقرير تدقيق V7.0.0](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [سجل المراجع الخارجية](skills/consulting-ppt-master/references/external-reference-register.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [الإصدار الرسمي `v7.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)

</div>
