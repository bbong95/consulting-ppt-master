# Consulting PPT Master V6.1.0 (APEX Autonomous Studio)

[English](README.md) | **한국어** | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v6.1.0](https://img.shields.io/badge/Release-v6.1.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
[![Skills 39](https://img.shields.io/badge/Skills-39%20Unified-1F883D)](#전체-39개-통합-스킬-생태계)
[![Tests 697/697](https://img.shields.io/badge/Tests-697%2F697%20PASS-1F883D)](skills/consulting-ppt-master/references/v61-official-selftest.json)
[![Acceptance 207/207](https://img.shields.io/badge/Acceptance-207%2F207%20Resolved-0A66C2)](skills/consulting-ppt-master/references/v61-acceptance-checklist.md)
[![Design Matrix 72 Profiles](https://img.shields.io/badge/Design%20Matrix-12%20Cat%20%2F%2072%20Profiles%20WCAG%20AA-6E40C9)](#12-카테고리-72-프로파일-디자인-매트릭스)

> **공식 정식 릴리즈 `v6.1.0`** — 전략 컨설팅 보고서, 입찰 제안서 및 수주 후 사업관리(PM) 산출물까지 한 번에 자동화하는 멀티 LLM 엔지니어링 프레임워크(`39`개 통합 스킬)입니다. 기존 V6.0.0의 편집형 PPTX와 오프라인 `file://` HTML 스튜디오 위에 **RFP-to-Proposal 15대 통합 엔진(`apex80`~`apex82`)**, **12개 주제 카테고리 / 72개 WCAG 2.1 AA 디자인 프로파일 매트릭스(`apex83`)**, 그리고 **구축사업(`SI_BUILD`), ISP/ISMP 컨설팅(`ISP_ISMP`), 유지보수 및 운영사업(`MAINTENANCE_ITO`) 3트랙 PM 산출물 엔진(`apex84`)**을 정식 탑재했습니다.
>
> 📖 **친절한 완전 상세 사용 가이드**: [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) | [English User Guide](docs/USER_GUIDE.md) — 5분 빠른 시작, 1문장 RFP 제안서 및 PM 산출물 프롬프트, 작업 입력 카드, `apex_cli.py` 전체 명령어, `G1`~`G10` / `B1`~`B8` / `PM1`~`PM8` 게이트 및 FAQ 수록.

---

## V6.1.0 핵심 업그레이드

1. **RFP-to-Proposal 15대 통합 엔진 (`apex80`, `apex81`, `apex82`)**:
   - **9개 도메인 RFP 전수 포렌식 파싱**: 본문, 표, 각주, 붙임/별첨까지 전수 추출해 9대 영역(`사업개요`, `현행현황`, `요구사항`, `제출산출물`, `기술조건`, `계약조건`, `평가기준`, `작성지침`, `제약조건`)과 누락, 충돌, 모호성을 자동 정리합니다.
   - **원자적 세부조건 분해 및 동어반복(Parrot) 차단**: 모든 요구사항을 `SUB-*` 단위로 분해해 원문 좌표에 결합하고, **10항목 대응 청사진**과 `detect_rfp_parrot` 검출기로 단순 복붙 응답을 차단합니다.
   - **실제 배점 가드 및 무창작(Zero-Fabrication) 원칙**: RFP 원문에 없는 배점은 임의 생성을 금지(`UNSPECIFIED_IN_RFP`)하며, 미확인 제안사 증빙(실적, 인력, 인증, 단가, 협력사 등 7대 영역)은 예외 없이 `[제안사 확인 필요]`로 분리합니다.
   - **13폴더 `PROPOSAL_KNOWLEDGE_BASE/` 및 유출 차단기**: 표준 사내 지식베이스 스키마(`kb_manifest.json`), 유효기간 및 도메인 적합성 재사용 검사(`validate_kb_reuse`), `.gitignore` 보호 및 `scan_public_repo_leak` PII/기밀 유출 스캐너를 제공합니다.
   - **독립 레드팀 및 Fail-Closed 게이트(`G1`~`G10` + `B1`~`B8`)**: 명령 한 줄(`python apex_cli.py proposal run <rfp> --out <dir>`)로 **10대 제안 산출물(16개 파일)**을 생성하고 `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE`, `BLOCKED` 중 하나로 엄격 판정합니다.
2. **12카테고리 / 72프로파일 주제별 디자인 매트릭스 (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json`(`CAT-01`~`CAT-12`, `D01`~`D72`) 전수 **72 / 72 WCAG 2.1 AA(4.5:1 이상)** 명도 대비를 검증(`0` 실패)했으며 기존 `D01`~`D10`(`elite-design-profiles.json`)과 100% 하위 호환됩니다.
   - 장표 역할별 멀티 프로파일 조합(`pair-for-proposal`), `DESIGN.md` 및 `studio_theme` 내보내기를 지원합니다.
3. **3트랙 사업관리(PM) 산출물 엔진 (`apex84_pm_deliverables.py`, `project-management-deliverables`)**:
   - **구축사업(`SI_BUILD`)**, **ISP/ISMP 컨설팅(`ISP_ISMP`)**, **유지보수 및 운영사업(`MAINTENANCE_ITO`)** 전 생애주기 산출물을 오프라인에서 결정론적으로 생성합니다.
   - **실수식 포함 엑셀 워크북**(3트랙 합계 `365`개 실수식 검증: WBS/EVM SPI 및 CPI, RTM, RAID, ISP 가중평가 우선순위 매트릭스, 6시트 ITSM 운영대장, 월간 SLA 가중 평가표), Pretendard 편집형 `pm_report_deck.pptx`, 외부 네트워크 요청 0건의 `pm_dashboard.html`을 생성하고 Fail-Closed `PM1`~`PM8` 게이트로 검증합니다.

---

## 아키텍처 및 엔드투엔드 파이프라인

```mermaid
flowchart LR
    A["원문 자료 (RFP / HWPX / PDF / XLSX) + Proposal KB"] --> B["9도메인 RFP 포렌식 및 SUB-* 분해 (apex56 / apex75 / apex80 / apex81)"]
    B --> C["스토리라인, 72프로파일 매트릭스 및 39개 스킬 (apex83)"]
    C --> D["제약 기반 레이아웃 및 60패턴 다양성 엔진 (apex76)"]
    D --> E["10대 제안 산출물 패키지 (apex82: PPTX / HTML / RTM / 레드팀)"]
    D --> F["3트랙 PM 산출물 패키지 (apex84: SI / ISP / ITO Excel + PPTX + HTML)"]
    E --> G["Fail-Closed 게이트: G1-G10 + B1-B8 + PM1-PM8 + Vision Critic (apex79)"]
    F --> G
    G --> H["배포 승인 산출물 + CycloneDX 1.5 SBOM"]
```

---

## 공식 V6.1.0 인증 요약

| 검증 영역 | 범위 및 실측 결과 | 증적 문서 |
|---|---|---|
| **Pillar A — 40개 스위트 전체 회귀** (`apex60_selftest.py`) | **`40 / 40` 스위트, `697 / 697` 테스트 PASS** (`0` 실패, `0` 스킵; V6.0.0 `586` + V6.1.0 `111`: `test_apex80` 21, `test_apex81` 24, `test_apex82` 23, `test_apex83` 18, `test_apex84` 25) | [v61-official-selftest.json](skills/consulting-ppt-master/references/v61-official-selftest.json) |
| **Pillar B — 12카테고리 72프로파일 감사** (`apex83_design_profiles.py`) | **`12 / 12` 카테고리(`CAT-01`~`CAT-12`), `72 / 72` 프로파일(`D01`~`D72`)**, `72 / 72` WCAG 2.1 AA 4.5:1 이상 PASS (`0` 대비 실패, `0` 오류) | [v61-design-profiles-audit.json](skills/consulting-ppt-master/references/v61-design-profiles-audit.json) |
| **Pillar C — 15대 엔진 RFP 제안서 E2E** (`apex82_proposal_deliverables_gate.py`) | **`10`대 산출물(`16`개 파일)**, 편집형 Pretendard PPTX(`01_detailed` 9장 / 77도형, `03_bid` 8장 / 85도형), 외부요청 0건 HTML, 레드팀 `CRITICAL 0 / HIGH 0`, `G1`~`G10` 및 `B1`~`B8` 전원 PASS (`DRAFT_PENDING_VENDOR_EVIDENCE`, `[제안사 확인 필요]` 7건 분리) | [v61-proposal-e2e.json](skills/consulting-ppt-master/references/v61-proposal-e2e.json) |
| **Pillar D — 3트랙 PM 산출물 E2E** (`apex84_pm_deliverables.py`) | **`all_tracks_valid: true`**, **실수식 엑셀 `365`개** (`0` 수식 오류): `SI_BUILD`(15파일 / 115수식), `ISP_ISMP`(14파일 / 119수식), `MAINTENANCE_ITO`(15파일 / 131수식), 5장 Pretendard PPTX, 오프라인 HTML, `PM1`~`PM8` 전원 PASS | [v61-pm-deliverables-e2e.json](skills/consulting-ppt-master/references/v61-pm-deliverables-e2e.json) |
| **Pillar E — V6.0.0 시각 다양성 및 실환경 기준선 보존** (`apex76` / `apex79`) | **60장 시각 다양성** `PASS_ZERO_SIMILARITY`(`min_distance = 11`, 경고 `0`) + **골든 E2E** `FULL_LIVE_E2E_PASS`(`RELEASE_APPROVED`, Office COM, 한컴 2024, Chrome `file://` 3뷰포트, CycloneDX 1.5 SBOM) + 원본 데모 PPTX 4종 무손상 | [v60-60slide-diversity.json](skills/consulting-ppt-master/references/v60-60slide-diversity.json) \| [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) |
| **Pillar F — 207항목 수용 원장** (`apex64_acceptance.py`) | **`207 / 207` 전항목 해소** (V6.0.0 `182` + `V61-001`~`V61-025`; `VERIFIED_SCOPE: 191`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, 스키마 `v10`) | [v61-acceptance-checklist.md](skills/consulting-ppt-master/references/v61-acceptance-checklist.md) \| [v61-official-release-audit.md](skills/consulting-ppt-master/references/v61-official-release-audit.md) |

---

<a id="12-카테고리-72-프로파일-디자인-매트릭스"></a>

## 12카테고리 / 72프로파일 주제별 디자인 매트릭스

[design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)(`apex-design-profiles-v61`)의 72개 프로파일은 전수 WCAG 2.1 AA(4.5:1 이상) 검증을 통과했으며 장표 역할별 멀티 프로파일 페어링(`pair-for-proposal`)을 지원합니다.

| 카테고리 ID | 주제 영역 (한국어) | 영문 주제명 | 프로파일 범위 | 개수 |
|---|---|---|---|---|
| `CAT-01` | 핵심 컨설팅 및 임원 전략 | Core Consulting & Executive Strategy | `D01` ~ `D10` | 10 |
| `CAT-02` | 공공 부문 거브테크 및 RFP 입찰 | Public Sector, Gov-Tech & RFP Bidding | `D11` ~ `D16` | 6 |
| `CAT-03` | 엔터프라이즈 클라우드 및 개발 인프라 | Enterprise Cloud, DevTools & Infrastructure | `D17` ~ `D22` | 6 |
| `CAT-04` | 인공지능 딥테크 및 사이버네틱스 | AI, Deep-Tech & Cybernetic Systems | `D23` ~ `D28` | 6 |
| `CAT-05` | 금융 은행 핀테크 및 투자자 IR | Finance, Banking, Fintech & IR | `D29` ~ `D34` | 6 |
| `CAT-06` | 에디토리얼 출판 미디어 및 연구 | Editorial, Publishing, Media & Research | `D35` ~ `D40` | 6 |
| `CAT-07` | SaaS 프로덕트 및 워크스페이스 | SaaS, Product & Workspace Design | `D41` ~ `D46` | 6 |
| `CAT-08` | 헬스케어 바이오 제약 및 생명과학 | Healthcare, Bio-Pharma & Life Sciences | `D47` ~ `D51` | 5 |
| `CAT-09` | 제조 모빌리티 에너지 및 산업 | Manufacturing, Mobility, Energy & Industrial | `D52` ~ `D57` | 6 |
| `CAT-10` | 커머스 리테일 브랜드 및 에이전시 | Commerce, Retail, Brand & Agency | `D58` ~ `D62` | 5 |
| `CAT-11` | 데이터 시각화 BI 및 임원 대시보드 | Data Visualization, BI & Executive Dashboards | `D63` ~ `D67` | 5 |
| `CAT-12` | 아트 디렉션 시그니처 및 감성 연출 | Atmospheric, Tactile & Signature Art Direction | `D68` ~ `D72` | 5 |

---

## 상세 설치 가이드

### 사전 요구사항

- **Python**: `3.10`~`3.12` (GitHub Actions CI 기준 `3.12`, 22개 스위트 + `profiles validate` + `pm catalog` 자동 실행)
- **Git**: `.gitattributes` LF 줄바꿈 설정이 유지되는 최신 Git
- **브라우저 엔진**: Playwright Chromium (`python -m playwright install chromium`) — `1440x900`, `1024x768`, `390x844` `file://` 자동 QA용
- **선택 폰트**: **Pretendard** 및 **Pretendard JP** 정적 폰트 14종 (`APEX_PRETENDARD_DIR`)
- **선택 오피스 및 AI 백엔드**: LibreOffice (`soffice`/`libreoffice`), Windows Microsoft PowerPoint & Excel (`pywin32` COM) + 한컴오피스 2024, OpenAI / Gemini API 키 또는 OAuth Codex CLI (`--vision-provider codex-cli`)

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

# 저장소 무결성, 39개 스킬, 72프로파일 및 207/207 SHA-256 수용 원장 검증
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

python ci/check_source.py --require-original
python apex_cli.py --help
```

### 방법 2 — 공식 릴리즈 ZIP (`v6.1.0`) 설치

1. [GitHub Releases (`v6.1.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)에서 `consulting-ppt-master-v6.1.0-official.zip`을 다운로드합니다.
2. 압축을 해제한 뒤 의존성과 무결성을 확인합니다.

```bash
unzip consulting-ppt-master-v6.1.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
```

### 방법 3 — 통합 전역 멀티 LLM 스킬 설치 (`~/.agents/skills/` SSOT)

**39개 스킬**을 단일 진실 공급원(`~/.agents/skills/`)에 한 번 설치하고, 사용 중인 모든 AI 에이전트와 자동 연결합니다.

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

### 예시 1 — 원커맨드 RFP-to-Proposal 10대 산출물 패키지 (`proposal`)

```bash
# 13폴더 사내 PROPOSAL_KNOWLEDGE_BASE 초기화 및 유출/신선도 감사 (.gitignore 보호)
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE

# 10대 제안 산출물(16개 파일) 일괄 생성 및 B1-B8 / G1-G10 게이트 판정
python apex_cli.py proposal run ./rfp.md --out ./out_proposal
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.md
```

### 예시 2 — 12카테고리 72프로파일 디자인 매트릭스 (`profiles`)

```bash
python apex_cli.py profiles categories
python apex_cli.py profiles list --category CAT-02
python apex_cli.py profiles recommend public_cloud --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --rfp-title "공공 클라우드 DR 전환"
python apex_cli.py profiles validate
python apex_cli.py profiles export-design-md D11 --output DESIGN.md
```

### 예시 3 — 3트랙 사업관리(PM) 산출물 패키지 (`pm`)

```bash
# PM 산출물 전체 카탈로그 조회
python apex_cli.py pm catalog

# 구축(SI_BUILD), ISP/ISMP 컨설팅(ISP_ISMP), 유지보수/운영(MAINTENANCE_ITO) 패키지 생성 및 PM1-PM8 검증
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.md
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito
python apex_cli.py pm validate ./out_pm_si
```

### 예시 4 — 소스 무결성, 207개 수용 원장 및 40스위트 전체 회귀 검증

```bash
# 표준 라이브러리 기반 SHA-256 원장 + 39개 스킬 + 72프로파일 + 원본 데모 PPTX 4종 검증
python ci/check_source.py --require-original

# 207개 V6.1.0 수용 항목 전체 검증 리포트 생성
python apex_cli.py accept skills/consulting-ppt-master/references/v61-acceptance-checklist.json --out .verify/acceptance.json

# 40개 테스트 스위트(697개 테스트) 전체 실행
python apex_cli.py selftest --out .verify/selftest
```

### 예시 5 — 오프라인 인터랙티브 HTML, 컨설팅 덱 빌드 및 보안 오케스트레이션

```bash
# D3 v7.9.2 + Three.js r187 오프라인 쇼케이스 HTML 및 3뷰포트 file:// QA
python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa

# 컨설팅 덱 파이프라인 (prepare -> build -> select -> audit)
python apex_cli.py prepare brief.json --report .verify/prepare_report.json
python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json
python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json
python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json

# CycloneDX 1.5 SBOM, 퍼징 시험 및 로컬 골든 E2E
python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json
python apex_cli.py orchestrate fuzz --out .verify/fuzz.json
python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only
```

### 예시 6 — AI 에이전트 자연어 프롬프트 활용 예시 (1문장 즉시 실행)

1. **1문장 RFP 입찰 제안서 일괄 제작**:
   > *"`@consulting-ppt-master` 첨부한 RFP를 분석하여 입찰 제출용 제안서를 작성해."*
2. **1문장 3트랙 사업관리(PM) 산출물 패키지 제작**:
   > *"`@project-management-deliverables` 첨부한 RFP 또는 사업 정보를 기반으로 사업유형별(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`) PM 산출물 패키지를 생성하고 품질 게이트(`PM1`~`PM8`)를 검증해."*
3. **72프로파일 멀티 페어링 + 기업 잠금 템플릿 보고서**:
   > *"잠금 처리된 `corp-template.pptx`와 `financials.xlsx`에 `design-profile-director`(`CAT-01`/`CAT-05`)와 `apex-execution-core`를 적용해 16장 이사회 보고서를 만들고, WCAG AA 대비, 유사도 경고 0건 및 교차 제공자 Vision Critic 검수까지 끝내줘."*

---

<a id="전체-39개-통합-스킬-생태계"></a>

## 전체 39개 통합 스킬 생태계

| 분류 | 포함 스킬 (`skills/*/SKILL.md`) |
|---|---|
| **오케스트레이션 및 코어** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 제안, 지식베이스, 72프로파일 및 PM (V6.1.0 신규)** (4) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables` |
| **스토리라인 및 카피라이팅** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **아트 디렉션 및 시각 체계** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **인포그래픽, 다이어그램 및 차트** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **모션, 웹 런타임 및 듀얼 렌더** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **프로덕션 및 릴리즈 품질 게이트** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(총 `39`개 스킬이 `skills/` 하위에 정식 탑재되어 있습니다.)*

---

## 핵심 V6.0.0~V6.1.0 엔진 모듈 (`skills/consulting-ppt-master/scripts/`)

| 모듈 | 주요 역할 |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel 워크북/차트 실데이터 바인딩, Pretendard OOXML 폰트 주입, `chart1.xml` 정합성 보장 |
| `apex75_consulting_intel.py` | 원문 정밀 분석(RFP, PDF, XLSX, HWP/HWPX) 및 한컴오피스 2024 연동 검증 |
| `apex76_layout_diversity.py` | 제약 기반 레이아웃 솔버, 겹침/잘림 자율 복구 및 60장 유사도 제로 감사 |
| `apex77_runtime_v6.py` | 독립 `file://` HTML 런타임 컴파일러 및 Playwright 3종 뷰포트 QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | Pretendard 14종 웨이트 타이포그래피 메트릭 엔진 및 Windows PowerPoint/Excel 16.0 COM 자동화 |
| `apex79_live_ai_orchestrator.py` | DAG 오케스트레이터, 교차 제공자 Vision Critic, CycloneDX 1.5 SBOM, 퍼징, 이그레스 정책 및 해시 체인 감사 원장 |
| `apex80_rfp_proposal_intel.py` | **V6.1.0 엔진 1~5**: 9도메인 RFP 전수 파싱, 원자적 `SUB-*` 분해, 10항목 청사진, 동어반복 차단, 실배점 가드, 무창작 분류 및 수주 전략 |
| `apex81_proposal_kb_builder.py` | **V6.1.0 엔진 6~10**: 13폴더 `PROPOSAL_KNOWLEDGE_BASE/`, 신선도 및 도메인 재사용 검증, PII 유출 스캐너, 6대 도메인 기술 설계, 방법론/WBS/공수 |
| `apex82_proposal_deliverables_gate.py` | **V6.1.0 엔진 11~15**: 10대 산출물(16파일) 일괄 생성, 편집형 PPTX, 오프라인 모션 HTML, 예상 질의응답, 독립 레드팀 및 `B1`~`B8` + `G1`~`G10` 게이트 |
| `apex83_design_profiles.py` | **V6.1.0 디자인 디렉터**: 12카테고리 72프로파일 WCAG 2.1 AA 매트릭스(`design-profiles-catalog.json`), 멀티 프로파일 페어링, `DESIGN.md` 및 `studio_theme` 내보내기 |
| `apex84_pm_deliverables.py` | **V6.1.0 3트랙 PM 엔진**: `SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` 전 생애주기 산출물, 실수식 엑셀(WBS/EVM, RTM, RAID, 우선순위 매트릭스, ITSM, SLA), Pretendard PPTX, 오프라인 HTML 및 `PM1`~`PM8` 게이트 |

---

## 문제 해결 및 추가 문서

- **Windows 체크아웃 시 SHA-256 불일치 발생**: `.gitattributes` (`* text=auto eol=lf`)가 적용된 상태에서 `git add --renormalize .`로 LF 줄바꿈을 유지하세요.
- **PDF 표 추출 및 엑셀 수식 생성**: `requirements.txt`는 `PyMuPDF>=1.24,<2.0`과 `openpyxl>=3.1.2,<4.0`을 고정해 일관된 표 추출과 실수식 워크북 생성을 보장합니다.
- **사내 제안 지식베이스 보호**: `PROPOSAL_KNOWLEDGE_BASE/`는 `.gitignore`에 기본 등록되어 있으며 `apex_cli.py proposal kb-audit`로 개인정보와 단가 유출을 사전 차단합니다.
- **Playwright 실행 파일 누락**: Python 패키지 설치 후 반드시 `python -m playwright install chromium`을 실행하세요.
- **참고 문서**: [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) | [User Guide (EN)](docs/USER_GUIDE.md) | [V6.1.0 계약서](skills/consulting-ppt-master/references/v61-contract.md) | [V6.1.0 감사 리포트](skills/consulting-ppt-master/references/v61-official-release-audit.md) | [docs/INSTALL.md](docs/INSTALL.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [공식 `v6.1.0` 릴리즈](https://github.com/bbong95/consulting-ppt-master/releases/tag/v6.1.0)
