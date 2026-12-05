<div dir="rtl">

# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | [한국어](README.ko.md) | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | **العربية** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#منظومة-المهارات-الموحدة-35-مهارة)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#مثال-2--عرض-html-تفاعلي-يعمل-دون-إنترنت-d3-v792--threejs-r187)

> **الإصدار الرسمي `v6.0.0`** — إطار عمل هندسي متعدد النماذج اللغوية (`35` مهارة موحدة) لإنتاج عروض الاستشارات الاستراتيجية، ومقترحات القطاع العام وخطط التعافي السحابي من الكوارث (`ISP / Cloud DR`)، والقوالب المؤسسية المقفلة، ورسوم PowerPoint البيانية المرتبطة ببيانات Excel الحقيقية، ومخرجات HTML التفاعلية التي تعمل عبر `file://` دون اتصال بالإنترنت باستخدام D3 v7.9.2 وThree.js r187.
>
> 📖 **دليل الاستخدام الشامل خطوة بخطوة**: [الدليل الإنجليزي (English User Guide)](docs/USER_GUIDE.md) · [الدليل الكوري المفصل (한국어)](docs/USER_GUIDE.ko.md) — البداية السريعة في 5 دقائق، بطاقة إدخال المهام، 5 نماذج أوامر جاهزة للنسخ، مرجع `apex_cli.py` الكامل، بوابات G1–G10 والأسئلة الشائعة.

---

## البنية المعمارية وخط الإنتاج المتكامل

يدمج Consulting PPT Master V6.0.0 بين التحليل الجنائي للمصادر والتتبع ثنائي الاتجاه (`apex56` و`apex74` و`apex75`)، وتوليد التخطيطات المقيد مع ضمان التنوع عبر 60 نمطًا دون تشابه (`apex76`)، والتحقق عبر Pretendard OOXML وWindows Office COM وHancom 2024 (`apex78`)، ولوحات HTML التفاعلية عبر `file://` (`apex77`)، ضمن منسق أمني ونظام Vision Critic مستقل متعدد المزودين (`apex79`).

<div dir="ltr">

```mermaid
flowchart LR
    A["Source Docs (RFP / HWPX / PDF / XLSX)"] --> B["Forensic Ingestion & Traceability (apex56 / apex74 / apex75)"]
    B --> C["Storyline & 7-Layer Scene Spec (35 Skills)"]
    C --> D["Constraint Layout & Diversity Engine (apex76)"]
    D --> E["Native Editable PPTX (Excel-Bound Charts & Pretendard)"]
    D --> F["Offline HTML Runtime (D3 v7.9.2 + Three.js r187)"]
    E --> G["Cross-Provider Vision Critic & G1-G10 Gates (apex79)"]
    F --> G
    G --> H["Release-Approved Deliverables + CycloneDX 1.5 SBOM"]
```

</div>

---

## ملخص الاعتماد الرسمي للإصدار V6.0.0

| ركيزة التحقق | النطاق والنتائج الفعلية | مستند الإثبات |
|---|---|---|
| **Pillar A — الاختبارات الانحدارية الشاملة** (`apex60_selftest.py`) | **`35 / 35` وحدة، `586 / 586` اختبار ناجح PASS** (`0` فشل، `0` تخطي) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — تدقيق التنوع البصري لـ 60 شريحة** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` صفحة، فحص `1,770` زوجًا عند `threshold <= 8`، `min_distance = 11`، تحذيرات `0 / 60`) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — الاختبار الذهبي الشامل الحي** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`** و`RELEASE_APPROVED` و`secret_leak_scan = CLEAN` (مرئيات حقيقية `1376x768`، مراجعة Vision Critic حية لـ 5 شرائح `APPROVE`، أتمتة Windows PowerPoint & Excel 16.0 COM، Hancom 2024، فحص Chrome `file://` عبر 3 مقاسات `1440x900` / `1024x768` / `390x844`، 12 مكونًا من Lucian MIT، بوابات G1–G10، وثيقة CycloneDX 1.5 SBOM بـ `30` مكونًا، سجل تدقيق متسلسل بـ SHA-256) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — سجل القبول الرسمي** (`apex64_acceptance.py`) | **إغلاق `182 / 182` بندًا بالكامل** (`VERIFIED_SCOPE: 166`، `RESOLVED_SCREEN: 16`، `formal_release_eligible: true`، `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## دليل التثبيت التفصيلي

### المتطلبات الأساسية

- **Python**: الإصدار `3.10`–`3.12` (تم التحقق في GitHub Actions CI على Python `3.12`)
- **Git**: إصدار حديث يدعم قواعد `.gitattributes` لأسطر LF
- **محرك المتصفح**: Playwright Chromium (`python -m playwright install chromium`) لاختبارات `file://` عبر `1440x900` و`1024x768` و`390x844`
- **خطوط اختيارية**: الأوزان الثابتة الـ 14 لخطي **Pretendard** و**Pretendard JP** (`100, 300, 400, 500, 600, 700, 900`) عبر المتغير `APEX_PRETENDARD_DIR`
- **أدوات المكتب والذكاء الاصطناعي الاختيارية**: LibreOffice (`soffice`/`libreoffice`)، وWindows Microsoft PowerPoint & Excel (`pywin32` COM) + Hancom Office 2024، ومفاتيح OpenAI / Gemini API أو OAuth Codex CLI (`--vision-provider codex-cli`)

### الطريقة 1 — استنساخ Git + أداة سطر الأوامر المحلية (موصى بها للمطورين)

**Windows (PowerShell 5.1+):**

<div dir="ltr">

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# متغيرات بيئة اختيارية / Optional environment variables
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

</div>

**macOS / Linux (Bash):**

<div dir="ltr">

```bash
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master

python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# متغيرات بيئة اختيارية / Optional environment variables
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

</div>

### الطريقة 2 — أرشيف الإصدار الرسمي ZIP (`v6.0.0`)

1. نزّل الملف `consulting-ppt-master-v6.0.0-official.zip` من [صفحة الإصدارات على GitHub (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0).
2. فك الضغط ثم ثبّت المتطلبات وتحقق من سلامة الحزمة:

<div dir="ltr">

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

</div>

### الطريقة 3 — تثبيت المهارات الشاملة الموحدة لجميع النماذج (`~/.agents/skills/` SSOT)

ثبّت جميع **المهارات الـ 35** مرة واحدة في المصدر الموحد (`~/.agents/skills/`) واربطها بجميع وكلاء البرمجة لديك:

| المنصة / الوكيل | ملف التكامل في المستودع | مسار المهارات العام |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + محول `image-generator` | `~/.agents/skills/` (مباشر SSOT) |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**تثبيت Windows (PowerShell):**

<div dir="ltr">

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

</div>

**تثبيت macOS / Linux (Bash):**

<div dir="ltr">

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

</div>

---

## أمثلة سطر الأوامر المعتمدة والاستخدام العملي

### مثال 1 — التحقق من السلامة وسجل القبول والاختبارات الانحدارية

<div dir="ltr">

```bash
python ci/check_source.py --require-original
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json
python apex_cli.py selftest --out .verify/selftest
```

</div>

<a id="مثال-2--عرض-html-تفاعلي-يعمل-دون-إنترنت-d3-v792--threejs-r187"></a>

### مثال 2 — عرض HTML تفاعلي يعمل دون إنترنت (`D3 v7.9.2 + Three.js r187`)

<div dir="ltr">

```bash
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

</div>

### مثال 3 — خط إنتاج العروض الاستشارية (`prepare` ← `build` ← `select` ← `audit`)

<div dir="ltr">

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

</div>

### مثال 4 — الحوكمة المؤسسية ووثيقة SBOM واختبار Fuzzing وسجل التجزئة

<div dir="ltr">

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

</div>

### مثال 5 — خط التحقق الشامل الحي (`live-e2e`)

<div dir="ltr">

```bash
# التحقق المحلي دون رسوم (COM / Hancom / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# التشغيل الحي عبر مزودين متعددين باستخدام OAuth Codex CLI Vision Critic
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

</div>

### مثال 6 — أمثلة أوامر باللغة الطبيعية لوكلاء الذكاء الاصطناعي

1. **مقترح القطاع العام والتعافي السحابي من الكوارث (`ISP / Cloud DR`)**:
   > *"استخدم `consulting-ppt-master` (`source-storyboard` و`data-storytelling` و`architecture-visualizer` و`dual-render-studio`) لتحليل `rfp.hwpx` و`budget.xlsx` و`dr-spec.pdf`، وأنشئ عرض PPTX قابلًا للتعديل من 25 شريحة برسوم بيانية مرتبطة بملف Excel وخطوط Pretendard، بالإضافة إلى عرض HTML يعمل عبر `file://` باستخدام D3 v7.9.2 وThree.js r187 مع إتمام فحص G1–G10."*
2. **عرض استراتيجي لمجلس الإدارة بقالب مؤسسي مقفل**:
   > *"طبّق `apex-execution-core` و`design-diversity-engine` على القالب المقفل `corp-template.pptx` وملف `financials.xlsx` لإنتاج عرض من 16 شريحة لمجلس الإدارة، مع التحقق من عدم وجود أي تحذيرات تشابه بصري وإجراء مراجعة Vision Critic متعددة المزودين."*
3. **التدقيق الجنائي وإعادة التصميم البصري لملف PPTX قائم**:
   > *"افحص الملف `draft-deck.pptx` باستخدام `pptx-quality-audit` و`visual-qa-engine`، وأصلح تداخل العناصر واقتطاع النصوص تلقائيًا عبر `apex76_layout_diversity.py`، واستبدل الصور الثابتة برسوم OOXML أصلية قابلة للتعديل عبر `chart-craft-director` ثم صدّر تقرير التحقق PDF وHTML."*

---

## منظومة المهارات الموحدة (35 مهارة)

| الفئة | المهارات المشمولة (`skills/*/SKILL.md`) |
|---|---|
| **التنسيق والنواة الأساسية** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **السرد وصياغة المحتوى** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **التوجيه الفني والأنظمة البصرية** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **الإنفوجرافيك والمخططات والرسوم البيانية** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **الحركة وبيئة الويب والعرض المزدوج** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **الإنتاج وبوابات جودة الإصدار** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

---

## وحدات المحرك الأساسية للإصدار V6.0.0 (`skills/consulting-ppt-master/scripts/`)

| الوحدة | المسؤولية الرئيسية |
|---|---|
| `apex74_workbook_binding.py` | ربط مصنفات ورسوم Excel في RC16، وحقن خطوط Pretendard OOXML، وضمان تطابق `chart1.xml` |
| `apex75_consulting_intel.py` | تحليل المصادر الاستشارية العميق (RFP / PDF / XLSX / HWP·HWPX) وفحص Hancom Office 2024 |
| `apex76_layout_diversity.py` | محرك التخطيط المقيد، والإصلاح الذاتي للتداخل والفيض، وضمان عدم التشابه عبر 60 شريحة |
| `apex77_runtime_v6.py` | مترجم HTML المستقل عبر `file://` واختبارات Playwright لثلاثة مقاسات (D3 `7.9.2`، Three.js `0.187.0`، Lucian UI) |
| `apex78_office_typo.py` | محرك قياس الأوزان الـ 14 لخط Pretendard وأتمتة Windows PowerPoint / Excel 16.0 COM |
| `apex79_live_ai_orchestrator.py` | منسق DAG، مراجعة Vision Critic، وثيقة CycloneDX 1.5 SBOM، اختبارات Fuzzing، سياسة الخروج، وسجل التدقيق المتسلسل بالتجزئة |

---

## استكشاف الأخطاء وإصلاحها والوثائق الإضافية

- **اختلاف SHA-256 عند السحب على Windows**: تأكد من تفعيل `.gitattributes` (`* text=auto eol=lf`) وشغّل `git add --renormalize .` للحفاظ على نهايات الأسطر LF.
- **تباين استخراج الجداول من PDF**: يثبت الملف `requirements.txt` الحزمة عند `PyMuPDF>=1.24,<2.0` للحفاظ على استخراج متجهات الجداول بدقة ثابتة.
- **نقص متصفح Playwright**: بعد تثبيت حزم Python نفّذ دائمًا `python -m playwright install chromium`.
- **الوثائق والمراجع**: [دليل الاستخدام (EN)](docs/USER_GUIDE.md) · [دليل الاستخدام (KO)](docs/USER_GUIDE.ko.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [الإصدار الرسمي `v6.0.0`](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)

</div>
