# Consulting PPT Master V6.0.0 (APEX Autonomous Studio)

[English](README.md) | **한국어** | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.0.0](https://img.shields.io/badge/Release-v6.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
[![Skills 35](https://img.shields.io/badge/Skills-35%20Unified-1F883D)](#전체-35개-통합-스킬-생태계)
[![Tests 586/586](https://img.shields.io/badge/Tests-586%2F586%20PASS-1F883D)](skills/consulting-ppt-master/references/v60-official-selftest.json)
[![Acceptance 182/182](https://img.shields.io/badge/Acceptance-182%2F182%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
[![Offline HTML](https://img.shields.io/badge/Offline%20HTML-D3%20v7.9.2%20%2B%20Three.js%20r187-6E40C9)](#예시-2--오프라인-인터랙티브-v60-html-덱-d3-v792--threejs-r187)

> **공식 정식 릴리즈 `v6.0.0`** — 전략 컨설팅 보고서, 공공기관 ISP 및 클라우드 DR 제안서, 클라이언트 잠금 템플릿, Excel 실데이터 연동 네이티브 차트 PPTX, 그리고 네트워크 없이 `file://`로 즉시 실행되는 D3 v7.9.2 / Three.js r187 인터랙티브 HTML 결과물을 생성·검증하는 멀티 LLM 프레젠테이션 엔지니어링 프레임워크(`35`개 통합 스킬)입니다.
>
> 📖 **친절한 완전 상세 사용 가이드**: [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) · [English User Guide](docs/USER_GUIDE.md) — 5분 빠른 시작, 작업 입력 카드, 복붙 프롬프트 5선, `apex_cli.py` 전체 명령어, G1–G10 게이트 및 FAQ 수록.

---

## 아키텍처 및 엔드투엔드 파이프라인

Consulting PPT Master V6.0.0은 원문 추적성 분석(`apex56`, `apex74`, `apex75`), 60종 패턴 유사도 제로 보장 제약 레이아웃 합성(`apex76`), Pretendard OOXML + Windows Office COM + 한컴오피스 2024 검증(`apex78`), 오프라인 `file://` 대시보드(`apex77`)를 교차 제공자 Vision Critic 및 보안 오케스트레이터(`apex79`) 아래 하나로 통합합니다.

```mermaid
flowchart LR
    A["원문 자료 (RFP / HWPX / PDF / XLSX)"] --> B["근거 추적 및 정밀 분석 (apex56 / apex74 / apex75)"]
    B --> C["스토리라인 및 7레이어 씬 명세 (35 Skills)"]
    C --> D["제약 기반 레이아웃 및 다양성 엔진 (apex76)"]
    D --> E["편집형 네이티브 PPTX (Excel 차트 연동 및 Pretendard)"]
    D --> F["오프라인 HTML 런타임 (D3 v7.9.2 + Three.js r187)"]
    E --> G["교차 제공자 Vision Critic 및 G1-G10 게이트 (apex79)"]
    F --> G
    G --> H["배포 승인 산출물 + CycloneDX 1.5 SBOM"]
```

---

## 공식 V6.0.0 인증 요약

| 검증 영역 | 범위 및 실측 결과 | 증적 문서 |
|---|---|---|
| **Pillar A — 전체 회귀 테스트** (`apex60_selftest.py`) | **`35 / 35` 모듈, `586 / 586` 테스트 PASS** (`0` 실패, `0` 스킵) | [v60-official-selftest.json](skills/consulting-ppt-master/references/v60-official-selftest.json) |
| **Pillar B — 60장 시각 다양성 감사** (`audit_60_pattern_diversity`) | **`PASS_ZERO_SIMILARITY`** (`60 / 60` 슬라이드, `1,770` 쌍 비교 `threshold <= 8`, `min_distance = 11`, 경고 `0 / 60`) | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) |
| **Pillar C — 실환경 골든 E2E** (`apex79_live_e2e.py`) | **`FULL_LIVE_E2E_PASS`**, `RELEASE_APPROVED`, `secret_leak_scan = CLEAN` (`1376x768` 실생성 비주얼, 5장 실시간 교차 제공자 Vision Critic `APPROVE`, Windows PowerPoint & Excel 16.0 COM, 한컴오피스 2024, Chrome `file://` 3종 뷰포트 `1440x900` / `1024x768` / `390x844`, Lucian MIT 12종 컴포넌트, G1–G10, CycloneDX 1.5 SBOM `30` 컴포넌트, 해시 체인 감사 원장) | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v60-sbom.json](skills/consulting-ppt-master/references/v60-sbom.json) |
| **Pillar D — 수용 점검표** (`apex64_acceptance.py`) | **`182 / 182` 전항목 해소** (`VERIFIED_SCOPE: 166`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`) | [v60-acceptance-checklist.md](skills/consulting-ppt-master/references/v60-acceptance-checklist.md) \| [v60-official-release-audit.md](skills/consulting-ppt-master/references/v60-official-release-audit.md) |

---

## 상세 설치 가이드

### 사전 요구사항

- **Python**: `3.10`–`3.12` (GitHub Actions CI 검증 기준 `3.12`)
- **Git**: `.gitattributes` LF 줄바꿈 설정이 유지되는 최신 Git
- **브라우저 엔진**: Playwright Chromium (`python -m playwright install chromium`) — `1440x900`, `1024x768`, `390x844` `file://` 자동 QA용
- **선택 폰트**: **Pretendard** 및 **Pretendard JP** 정적 폰트 14종(`100, 300, 400, 500, 600, 700, 900`) — `APEX_PRETENDARD_DIR` 환경변수로 지정 (한국어 전용 덱은 Pretendard 7종만 필요)
- **선택 오피스 및 AI 백엔드**: LibreOffice (`soffice`/`libreoffice`) PDF 래스터화, Windows Microsoft PowerPoint & Excel (`pywin32` COM) + 한컴오피스 2024, 실시간 Vision Critic용 OpenAI / Gemini API 키 또는 OAuth Codex CLI (`--vision-provider codex-cli`)

### 방법 1 — Git 클론 + 로컬 CLI 설치 (개발자 권장)

**Windows (PowerShell 5.1+):**

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m playwright install chromium

# 선택 환경변수 설정
# $env:APEX_PRETENDARD_DIR = "C:\Fonts\Pretendard"
# $env:OPENAI_API_KEY = "sk-..."
# $env:GEMINI_API_KEY = "AIza..."

# 저장소 무결성, 35개 스킬 및 182/182 SHA-256 수용 원장 검증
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

# 선택 환경변수 설정
# export APEX_PRETENDARD_DIR="$HOME/Fonts/Pretendard"
# export OPENAI_API_KEY="sk-..."
# export GEMINI_API_KEY="AIza..."

python ci/check_source.py --require-original
python apex_cli.py --help
```

### 방법 2 — 공식 릴리즈 ZIP (`v6.0.0`) 설치

1. [GitHub Releases (`v6.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)에서 `consulting-ppt-master-v6.0.0-official.zip`을 다운로드합니다.
2. 압축을 해제한 뒤 의존성과 무결성을 확인합니다.

```bash
unzip consulting-ppt-master-v6.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### 방법 3 — 통합 전역 멀티 LLM 스킬 설치 (`~/.agents/skills/` SSOT)

**35개 스킬**을 단일 진실 공급원(`~/.agents/skills/`)에 한 번 설치하고, 사용 중인 모든 AI 에이전트와 자동 연결합니다.

| 호스트 / 에이전트 | 저장소 내 연동 파일 | 전역 스킬 경로 |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` + 호스트 `image-generator` | `~/.agents/skills/` (직접 SSOT) |
| **Claude Code** | [CLAUDE.md](CLAUDE.md) | `~/.claude/skills/` |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](.codex-plugin/plugin.json), [AGENTS.md](AGENTS.md) | `~/.codex/skills/` |
| **Gemini CLI** | [GEMINI.md](GEMINI.md) (`gemini skills list`) | `~/.gemini/skills/` |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](.cursor/rules/consulting-ppt-master.mdc) | `~/.cursor/skills/` |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](.windsurf/rules/consulting-ppt-master.md) | `~/.codeium/windsurf/skills/` |

**Windows (PowerShell) 전역 SSOT 설치 스크립트:**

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

**macOS / Linux (Bash) 전역 SSOT 설치 스크립트:**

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

## 검증된 CLI 및 실전 사용 예시

### 예시 1 — 소스 무결성, 182개 수용 원장 및 전체 회귀 검증

```bash
# 표준 라이브러리 기반 SHA-256 원장 + 35개 스킬 + 데모 자산 정합성 검사
python ci/check_source.py --require-original

# 182개 수용 항목 전체 검증 리포트 생성
python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json

# 35개 테스트 스위트(586개 테스트) 전체 실행
python apex_cli.py selftest --out .verify/selftest
```

<a id="예시-2--오프라인-인터랙티브-v60-html-덱-d3-v792--threejs-r187"></a>

### 예시 2 — 오프라인 인터랙티브 V6.0 HTML 덱 (`D3 v7.9.2 + Three.js r187`)

```bash
# 오프라인 쇼케이스 HTML 생성 및 3종 뷰포트 file:// 자동 QA 실행
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# 기존 독립 V6 HTML 파일을 file://로 직접 검증
python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report
```

### 예시 3 — 컨설팅 덱 제작 파이프라인 (`prepare` → `build` → `select` → `audit`)

```bash
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json
```

### 예시 4 — 엔터프라이즈 보안, CycloneDX SBOM, 퍼징 및 해시 감사 원장

```bash
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline
python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl
```

### 예시 5 — 골든 E2E 전체 파이프라인 (`live-e2e`)

```bash
# 과금 없는 로컬 검증 모드 (COM / 한컴 / Playwright / G1-G10)
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only

# OAuth Codex CLI Vision Critic 기반 실시간 교차 제공자 E2E 실행
python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli
```

### 예시 6 — AI 에이전트 자연어 프롬프트 활용 예시

1. **공공 클라우드 DR / ISP 제안서 일괄 제작**:
   > *"consulting-ppt-master(source-storyboard, data-storytelling, architecture-visualizer, dual-render-studio)로 `rfp.hwpx`, `budget.xlsx`, `dr-spec.pdf`를 분석해 Excel 연동 네이티브 차트와 Pretendard 폰트가 적용된 25장 편집형 PPTX와 오프라인 `file://` D3 v7.9.2 + Three.js r187 HTML 덱을 생성하고 G1–G10 감사를 완료해줘."*
2. **기업 잠금 템플릿 기반 이사회 전략 보고서**:
   > *"잠금 처리된 `corp-template.pptx`와 `financials.xlsx`에 apex-execution-core 및 design-diversity-engine을 적용해 16장 이사회 보고서를 만들고, 슬라이드 간 유사도 경고 0건 및 교차 제공자 Vision Critic 검수까지 끝내줘."*
3. **기존 PPTX 정밀 진단 및 시각 리디자인**:
   > *"`draft-deck.pptx`를 pptx-quality-audit 및 visual-qa-engine으로 진단해 겹침/잘림을 `apex76_layout_diversity.py`로 자동 복구하고, 정적 비트맵 차트를 `chart-craft-director`로 편집형 네이티브 OOXML 차트로 교체한 뒤 PDF/HTML 검증 리포트를 생성해줘."*

---

## 전체 35개 통합 스킬 생태계

| 분류 | 포함 스킬 (`skills/*/SKILL.md`) |
|---|---|
| **오케스트레이션 및 코어** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **스토리라인 및 카피라이팅** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **아트 디렉션 및 시각 체계** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **인포그래픽, 다이어그램 및 차트** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **모션, 웹 런타임 및 듀얼 렌더** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **프로덕션 및 릴리즈 품질 게이트** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(총 `35`개 스킬이 `skills/` 하위에 정식 탑재되어 있습니다.)*

---

## 핵심 V6.0.0 엔진 모듈 (`skills/consulting-ppt-master/scripts/`)

| 모듈 | 주요 역할 |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel 워크북/차트 실데이터 바인딩, Pretendard OOXML 폰트 주입, `chart1.xml` 정합성 보장 |
| `apex75_consulting_intel.py` | 원문 정밀 분석(RFP, PDF, XLSX, HWP/HWPX) 및 한컴오피스 2024 연동 검증 |
| `apex76_layout_diversity.py` | 제약 기반 레이아웃 솔버, 겹침/잘림 자율 복구 및 60장 유사도 제로 감사 |
| `apex77_runtime_v6.py` | 독립 `file://` HTML 런타임 컴파일러 및 Playwright 3종 뷰포트 QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | Pretendard 14종 웨이트 타이포그래피 메트릭 엔진 및 Windows PowerPoint/Excel 16.0 COM 자동화 |
| `apex79_live_ai_orchestrator.py` | DAG 오케스트레이터, 교차 제공자 Vision Critic, CycloneDX 1.5 SBOM, 퍼징, 이그레스 정책 및 해시 체인 감사 원장 |

---

## 문제 해결 및 추가 문서

- **Windows 체크아웃 시 SHA-256 불일치 발생**: `.gitattributes` (`* text=auto eol=lf`)가 적용된 상태에서 `git add --renormalize .`로 LF 줄바꿈을 유지하세요.
- **PDF 벡터 표 추출 오류**: `requirements.txt`는 일관된 표/드로잉 추출을 위해 `PyMuPDF>=1.24,<2.0` 버전을 고정합니다.
- **Playwright 실행 파일 누락**: Python 패키지 설치 후 반드시 `python -m playwright install chromium`을 실행하세요.
- **참고 문서**: [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) · [User Guide (EN)](docs/USER_GUIDE.md) · [docs/INSTALL.md](docs/INSTALL.md) · [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) · [AGENTS.md](AGENTS.md) · [CLAUDE.md](CLAUDE.md) · [GEMINI.md](GEMINI.md) · [adapters/README.md](adapters/README.md) · [공식 `v6.0.0` 릴리즈](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.0.0)
