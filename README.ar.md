<div dir="rtl">

# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | **العربية** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#منظومة-المهارات-الموحدة-39-مهارة)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#مصفوفة-التصميم-المصنفة-12-فئة-72-ملفًا)

> **الإصدار الرسمي `v6.1.0`** — إطار عمل هندسي متعدد النماذج اللغوية (`39` مهارة موحدة) يجمع بين إنتاج العروض الاستشارية، وهندسة مقترحات المناقصات (`RFP-to-Proposal`)، ومخرجات إدارة المشاريع (`PM`). يضيف إلى استوديو V6.0.0 القابل للتعديل وHTML غير المتصل بالإنترنت **حزمة مقترحات RFP بـ 15 محركًا (`apex80`–`apex82`)**، و**مصفوفة تصميم من 12 فئة و72 ملفًا متوافقًا مع WCAG 2.1 AA (`apex83`)**، و**محرك مخرجات إدارة المشاريع ثلاثي المسارات (`apex84`: `SI_BUILD`، `ISP_ISMP`، `MAINTENANCE_ITO`)** بمصنفات Excel حية بالصيغ وعروض PPTX ولوحات HTML دون إنترنت.
>
> 📖 **أدلة الاستخدام المفصلة**: [الدليل الإنجليزي (English User Guide)](docs/USER_GUIDE.md) | [الدليل الكوري المفصل (한국어)](docs/USER_GUIDE.ko.md) — البداية السريعة في 5 دقائق، أوامر الجملة الواحدة لمقترحات RFP وإدارة المشاريع، مرجع `apex_cli.py` الكامل (12 أمرًا)، وبوابات `G1`–`G10` و`B1`–`B8` و`PM1`–`PM8`.

---

## أبرز إضافات الإصدار V6.1.0

1. **حزمة RFP-to-Proposal المتكاملة بـ 15 محركًا (`apex80`، `apex81`، `apex82`)**:
   - **التحليل الجنائي لـ 9 مجالات في RFP**: استخراج النص والجداول والهوامش والملاحق عبر 9 مجالات كاملة مع فصل الثغرات والتعارضات والغموض.
   - **التفكيك الذري ومنع التكرار الحرفي**: تفكيك المتطلبات إلى شروط فرعية `SUB-*` مع مخطط استجابة من **10 أقسام** وكاشف منع النسخ الحرفي (`detect_rfp_parrot`).
   - **حماية الأوزان الحقيقية ومنع التلفيق (`Zero-Fabrication`)**: استخدام أوزان التقييم الفعلية فقط (`UNSPECIFIED_IN_RFP` عند غيابها) وفصل الإثباتات غير المؤكدة بوسم `[제안사 확인 필요]`.
   - **قاعدة معرفة المقترحات من 13 مجلدًا (`PROPOSAL_KNOWLEDGE_BASE/`)**: إدارة الصلاحية والمجال (`validate_kb_reuse`) وحماية `.gitignore` وفحص تسرب البيانات الشخصية (`scan_public_repo_leak`).
   - **فحص الفريق الأحمر وبوابات الإطلاق (`G1`–`G10` + `B1`–`B8`)**: أمر واحد (`python apex_cli.py proposal run <rfp> --out <dir>`) يولّد **10 مخرجات كاملة (16 ملفًا)** بحكم صارم Fail-Closed.
2. **مصفوفة التصميم بـ 12 فئة و72 ملفًا (`apex83_design_profiles.py`)**:
   - تغطي `CAT-01`..`CAT-12` و`D01`..`D72` بتحقق **72 / 72 WCAG 2.1 AA >= 4.5:1** (`0` فشل)، مع توافق كامل مع `D01`..`D10`، وإقران متعدد الملفات (`pair-for-proposal`) وتصدير `DESIGN.md`.
3. **محرك مخرجات إدارة المشاريع ثلاثي المسارات (`apex84_pm_deliverables.py`، `project-management-deliverables`)**:
   - يغطي دورة الحياة الكاملة لمشاريع **البناء (`SI_BUILD`)** و**الاستشارات (`ISP_ISMP`)** و**الصيانة والتشغيل (`MAINTENANCE_ITO`)** عبر مصنفات Excel بصيغ حقيقية (`365` صيغة معتمدة دون أخطاء: WBS/EVM SPI وCPI، RTM، RAID، مصفوفة أولويات ISP، سجل ITSM من 6 أوراق، بطاقة SLA الموزونة)، وعرض `pm_report_deck.pptx` بخط Pretendard، ولوحة `pm_dashboard.html` دون شبكة، وبوابة `PM1`–`PM8`.

---

## البنية المعمارية وخط الإنتاج المتكامل

<div dir="ltr">

```mermaid
flowchart LR
    A["Source Docs (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9-Domain RFP Forensics & Atomic SUB-* (apex56 / apex75 / apex80 / apex81)"]
    B --> C["Storyline, 72-Profile Matrix & 39 Skills (apex83)"]
    C --> D["Constraint Layout & 60-Pattern Diversity (apex76)"]
    D --> E["10-Deliverable Proposal Package (apex82: PPTX / HTML / RTM / Red Team)"]
    D --> F["3-Track PM Deliverables (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed Gates: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["Release-Approved Deliverables + CycloneDX 1.5 SBOM"]
```

</div>

---

## ملخص الاعتماد الرسمي للإصدار V6.1.0

| ركيزة التحقق | النطاق والنتائج الفعلية | مستند الإثبات |
|---|---|---|
| **Pillar A — الاختبارات الانحدارية (40 حزمة)** (`apex60_selftest.py`) | **`40 / 40` حزمة، `697 / 697` اختبار PASS** (`0` فشل، `0` تخطي؛ `586` أساس V6.0.0 + `111` جديد: `test_apex80` 21، `test_apex81` 24، `test_apex82` 23، `test_apex83` 18، `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — تدقيق مصفوفة التصميم (12 فئة / 72 ملفًا)** (`apex83_design_profiles.py`) | **`12 / 12` فئة (`CAT-01`..`CAT-12`)، `72 / 72` ملف (`D01`..`D72`)**، نجاح `72 / 72` في WCAG 2.1 AA >= 4.5:1 (`0` إخفاق تباين) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — اختبار E2E لمقترحات RFP** (`apex82_proposal_deliverables_gate.py`) | **`10` مخرجات (`16` ملفًا)**، عروض Pretendard قابلة للتعديل (`01_detailed` 9 شرائح / 77 شكلًا، `03_bid` 8 شرائح / 85 شكلًا)، HTML دون روابط خارجية، Red Team `CRITICAL 0 / HIGH 0`، نجاح جميع بوابات `G1`–`G10` و`B1`–`B8` (`DRAFT_PENDING_VENDOR_EVIDENCE`، فصل 7 عناصر `[제안사 확인 필요]`) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — اختبار E2E لإدارة المشاريع (3 مسارات)** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**، **`365` صيغة Excel حية** (`0` أخطاء): `SI_BUILD` (15 ملفًا / 115 صيغة)، `ISP_ISMP` (14 ملفًا / 119 صيغة)، `MAINTENANCE_ITO` (15 ملفًا / 131 صيغة)، عروض PPTX من 5 شرائح، HTML دون شبكة، نجاح `PM1`–`PM8` | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — الحفاظ على خط أساس V6.0.0** (`apex76` / `apex79`) | تنوع بصري 60 شريحة `PASS_ZERO_SIMILARITY` (`min_distance = 11`، تحذيرات `0`) + اختبار ذهبي حي `FULL_LIVE_E2E_PASS` + سلامة ملفات PPTX التجريبية الأصلية الـ 4 | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — سجل القبول الرسمي (207 بنود)** (`apex64_acceptance.py`) | **إغلاق `207 / 207` بندًا بالكامل** (`182` من V6.0.0 + `V61-001`..`V61-025`؛ `VERIFIED_SCOPE: 191`، `RESOLVED_SCREEN: 16`، `formal_release_eligible: true`، `errors: []`، المخطط `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="مصفوفة-التصميم-المصنفة-12-فئة-72-ملفًا"></a>

## مصفوفة التصميم المصنفة (12 فئة / 72 ملفًا)

جميع الملفات الـ 72 في [design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json) معتمدة وفق WCAG 2.1 AA (>= 4.5:1).

| معرف الفئة | الفئة الموضوعية | النطاق | العدد | الاستخدام الرئيسي |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | `D01` – `D10` | 10 | عروض مجالس الإدارة واستشارات ISP والحوكمة (متوافق مع `elite-design-profiles.json`) |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | `D11` – `D16` | 6 | مناقصات القطاع العام، مصفوفات الامتثال، الحكومة الرقمية والمدن الذكية |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | `D17` – `D22` | 6 | البنية السحابية الأصلية، منصات DevOps، والبنية التحتية الموزعة |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | `D23` – `D28` | 6 | النماذج التأسيسية، عناقيد GPU، وتدفقات الذكاء الاصطناعي الوكيل |
| `CAT-05` | Finance, Banking, Fintech & IR | `D29` – `D34` | 6 | المدفوعات، البنوك المؤسسية، الأصول الرقمية، وعلاقات المستثمرين |
| `CAT-06` | Editorial, Publishing, Media & Research | `D35` – `D40` | 6 | الأبحاث التخصصية، الموجزات التحليلية، والشبكات الطباعية السويسرية |
| `CAT-07` | SaaS, Product & Workspace Design | `D41` – `D46` | 6 | منتجات B2B SaaS، مساحات العمل التعاونية، ولوحات القياس |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | `D47` – `D51` | 5 | التجارب السريرية، أبحاث الأدوية، منصات المستشفيات EMR وعلم الجينوم |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | `D52` – `D57` | 6 | هندسة السيارات، الطيران، المصانع الذكية، والطاقة النظيفة ESG |
| `CAT-10` | Commerce, Retail, Brand & Agency | `D58` – `D62` | 5 | منصات المستهلك، الضيافة، الوكالات الإبداعية، وتجارة التجزئة الفاخرة |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | `D63` – `D67` | 5 | لوحات OLAP الفورية، تقارير BI، والمراقبة التشغيلية |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | `D68` – `D72` | 5 | أغلفة مميزة عالية التأثير، زجاج داكن، وعروض رئيسية |

---

## التثبيت وأمثلة سطر الأوامر المعتمدة

<div dir="ltr">

```bash
# التثبيت والتحقق (39 مهارة، 72 ملف تصميم، سجل 207/207)
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt && python -m playwright install chromium
python ci/check_source.py --require-original

# 1. حزمة مقترح RFP من 10 مخرجات (16 ملفًا) وفحص قاعدة المعرفة
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md

# 2. مصفوفة 12 فئة / 72 ملف تصميم
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "Public Cloud DR"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md

# 3. مخرجات إدارة المشاريع ثلاثية المسارات وبوابات PM1-PM8
python apex_cli.py pm catalog
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si

# 4. التحقق من سجل القبول (207/207) والاختبارات الانحدارية (40 حزمة / 697 اختبارًا)
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

</div>

### أوامر الجملة الواحدة باللغة الطبيعية

1. **مقترح مناقصة كامل في جملة واحدة**:
   > *"`@consulting-ppt-master` حلّل ملف RFP المرفق وأنشئ حزمة المقترح الكاملة من 10 مخرجات مع فحص Red Team وبوابات `B1`–`B8` و`G1`–`G10`."*
2. **حزمة مخرجات إدارة المشاريع في جملة واحدة**:
   > *"`@project-management-deliverables` أنشئ حزمة مخرجات إدارة المشاريع لدورة الحياة الكاملة (`SI_BUILD` أو `ISP_ISMP` أو `MAINTENANCE_ITO`) بمصنفات Excel حية بالصيغ وعرض PPTX ولوحة HTML مع التحقق من `PM1`–`PM8`."*

---

<a id="منظومة-المهارات-الموحدة-39-مهارة"></a>

## منظومة المهارات الموحدة (39 مهارة)

| الفئة | المهارات المشمولة (`skills/*/SKILL.md`) |
|---|---|
| **التنسيق والنواة الأساسية** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **مقترحات RFP وقاعدة المعرفة والتصميم وإدارة المشاريع (V6.1.0)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **السرد وصياغة المحتوى** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **التوجيه الفني والأنظمة البصرية** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **الإنفوجرافيك والمخططات والرسوم البيانية** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **الحركة وبيئة الويب والعرض المزدوج** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **الإنتاج وبوابات جودة الإصدار** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## وحدات المحرك V6.0.0–V6.1.0 (`skills/consulting-ppt-master/scripts/`)

| الوحدة | المسؤولية الرئيسية |
|---|---|
| `apex74`–`apex79` | ربط Excel، تحليل المصادر العميق، التخطيط المقيد لـ 60 شريحة، HTML عبر `file://`، Pretendard / Office COM، مراجعة Vision Critic وSBOM |
| `apex80_rfp_proposal_intel.py` | **محركات V6.1.0 (1–5)**: تحليل RFP عبر 9 مجالات، تفكيك `SUB-*`، مخطط 10 أقسام، منع النسخ الحرفي، حراسة الأوزان، ومنع التلفيق |
| `apex81_proposal_kb_builder.py` | **محركات V6.1.0 (6–10)**: قاعدة معرفة 13 مجلدًا، تحقق الصلاحية، فاحص تسرب PII، التصميم التقني لـ 6 مجالات، والمنهجية والتكاليف |
| `apex82_proposal_deliverables_gate.py` | **محركات V6.1.0 (11–15)**: حزمة 10 مخرجات (16 ملفًا)، PPTX قابل للتعديل، HTML دون شبكة، أسئلة متوقعة، Red Team وبوابات `B1`–`B8` + `G1`–`G10` |
| `apex83_design_profiles.py` | **مدير ملفات التصميم V6.1.0**: مصفوفة 12 فئة / 72 ملفًا WCAG 2.1 AA، الإقران المتعدد، وتصدير `DESIGN.md` و`studio_theme` |
| `apex84_pm_deliverables.py` | **محرك إدارة المشاريع V6.1.0**: مخرجات `SI_BUILD` / `ISP_ISMP` / `MAINTENANCE_ITO`، Excel بصيغ حية، Pretendard PPTX، HTML دون شبكة وبوابات `PM1`–`PM8` |

---

## الوثائق والمراجع

[دليل الاستخدام (EN)](docs/USER_GUIDE.md) | [دليل الاستخدام (KO)](docs/USER_GUIDE.ko.md) | [عقد V6.1.0](skills/consulting-ppt-master/references/v61-contract.md) | [تقرير تدقيق V6.1.0](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [الإصدار الرسمي `v6.1.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)

</div>
