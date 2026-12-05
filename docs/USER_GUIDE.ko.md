# Consulting PPT Master V6.0.0 완전 상세 사용 가이드

**한국어** | [English](USER_GUIDE.md) | [한국어 README](../README.ko.md) | [English README](../README.md) | [설치 가이드](INSTALL.md)

> **누구에게나 친절한 실전 매뉴얼** — 코딩을 몰라도 AI 에이전트(Antigravity, Claude Code, Codex, Gemini CLI, Cursor, Windsurf)에 복붙해 바로 쓰는 방법부터, 고객사 잠금 템플릿 보호, Excel 실데이터 차트 연동, `apex_cli.py` 자동화 및 G1–G10 품질 검수까지 한 번에 익힐 수 있습니다.

---

## 30초 역할별 빠른 시작 ("나에게 맞는 시작 방법")

| 당신의 역할과 목적 | 지금 바로 읽을 장 | 바로 실행해 볼 핵심 |
|---|---|---|
| **컨설턴트 · 기획자 · PM** (코딩 없이 AI 채팅으로 제안서/보고서 제작) | [2장](#2장-ai-에이전트에게-정확히-지시하는-법) · [3장](#3장-바로-복사해-쓰는-실전-프롬프트-레시피-5선) | 작업 입력 카드 + 실전 프롬프트 5종 복사 실행 |
| **기업 템플릿 · 로고 보호 담당자** (기존 사내 양식을 망가뜨리지 않고 장표만 보완) | [3장 시나리오 3](#시나리오-3-기업-잠금-템플릿-안전-업데이트) · [4장](#4장-핵심-안전장치와-품질-계약-쉽게-이해하기) | `TEMPLATE LOCK` + 허용 범위만 안전 수정 |
| **개발자 · CLI 자동화 엔지니어** (`apex_cli.py` 파이프라인/HTML/CI 연동) | [1장](#1장-5분-첫-실행-빠른-시작) · [5장](#5장-apex_clipy-전체-명령어-상세-레퍼런스) | `prepare` → `build` → `select` → `audit` & `runtime-v6` |
| **QA · 보안 · 릴리즈 감사자** (G1–G10 게이트, SBOM, 182개 수용 원장 확인) | [7장](#7장-g1g10-품질-게이트와-배포-판정-이해하기) · [8장](#8장-자주-묻는-질문faq-및-트러블슈팅-레시피) | `selftest` (586/586) · `accept` (182/182) · `orchestrate` |

---

<a id="1장-5분-첫-실행-빠른-시작"></a>

## 1장. 5분 첫 실행 빠른 시작

설치가 막 끝났다면 아래 **3단계**만 순서대로 따라 해보세요. 5분 안에 환경 검증과 첫 오프라인 인터랙티브 데크 실행까지 확인할 수 있습니다.

### 1단계: 설치 무결성과 182/182 수용 원장 확인 (10초)

```powershell
python ci/check_source.py --require-original
```

다음 3줄이 출력되고 종료 코드가 `0`이면 모든 소스, 35개 스킬, 4개 원본 데모 PPTX, 182개 수용 원장 SHA-256이 완벽히 정상입니다.

```text
Source syntax and skill inventory: 35 skills; 0 issue(s).
Acceptance register V6.0.0: 182/182 resolved, stdlib SHA-256 check passed.
Static check V6.0.0: 35 skills; 0 issue(s).
```

### 2단계: 전역 멀티 LLM 스킬 연결 확인

모든 AI 도구에서 `consulting-ppt-master`와 34개 하위 스킬을 인식하는지 확인합니다.

```powershell
# Windows: SSOT 폴더 확인 (35개 이상 폴더 확인)
Get-ChildItem "$HOME\.agents\skills" -Directory | Where-Object { $_.Name -match '^(consulting-ppt-master|apex-|creative-director|pptx-|visual-|studio-|source-|presentation-|data-|diagram-|architecture-|chart-|design-|dual-|motion-|native-|semantic-)' } | Measure-Object

# Gemini CLI 사용 시
gemini skills list
```

### 3단계: 내 첫 오프라인 인터랙티브 HTML 데크 생성 및 열기 (10초)

PowerPoint 없이도 네트워크가 끊긴 보안망에서 `file://`로 즉시 열리는 D3 v7.9.2 + Three.js r187 쇼케이스 HTML을 만들어 봅니다.

```powershell
python apex_cli.py runtime-v6 showcase --out-html .verify/my-first-deck.html --verify-dir .verify/my-first-qa
```

- 생성된 `.verify/my-first-deck.html`을 Chrome/Edge에서 더블클릭하거나 `file://`로 열면 데스크톱(`1440x900`), 태블릿(`1024x768`), 모바일(`390x844`) 반응형 레이아웃, Lucian MIT 12종 UI 컴포넌트, 발표자 모드(Presenter Mode)를 바로 체험할 수 있습니다.
- `.verify/my-first-qa` 폴더에는 Playwright 자동 검수 스크린샷과 검증 리포트가 함께 저장됩니다.

---

<a id="2장-ai-에이전트에게-정확히-지시하는-법"></a>

## 2장. AI 에이전트에게 정확히 지시하는 법

`consulting-ppt-master`는 막연한 요청("PPT 멋지게 만들어줘")보다 **작업 입력 카드**와 **작업 모드**를 명확히 알려줄수록 컨설팅 펌 수준의 1차 완성도가 극적으로 올라갑니다.

### 2-1. 작업 입력 카드 (복사해 빈칸만 채우세요)

원본 템플릿([task-input.md](../skills/consulting-ppt-master/templates/task-input.md)) 기반 실전 작성 예시입니다.

```markdown
# 작업 입력 카드
- 작업 대상 파일/페이지/객체: draft.pptx 또는 신규 제작
- 작업 모드: 전체 신규
- 사업명/고객사/수행사: 차세대 공공 클라우드 DR 구축 ISP / 행정안전부 / 컨설팅 본부
- 프로젝트 수준: ISP
- 독자/사용 상황/보고 목적/발표 시간: 평가위원 7인 / 최종 제안 발표 / 수주 평가 / 15분(18~22장)
- 핵심 메시지: 무중단 멀티리전 액티브-액티브 DR 전환으로 RTO 15분 · RPO 0초 달성
- 반드시 포함할 원문, 수치, 날짜, 명칭, 요구사항 ID, 항목 수: rfp.hwpx 요구사항 REQ-001~REQ-024, budget.xlsx 예산표, 2026년 4분기 1단계 개통
- 확정 관계/순서: 현황 진단 → 목표 아키텍처 → 3단계 이행 로드맵 → 기대효과/ROI
- 미확정 사항/전제/예외/제외 범위: 벤더 단가는 RFP 상한 기준 추정치(추후 계약 시 확정)
- 내용 근거 파일: rfp.hwpx, budget.xlsx, dr-spec.pdf
- 페이지 비율·장수·마스터: 16:9 / 20장 / 신규 또는 제공된 corp-template.pptx
- CI_MAIN / CI_TINT_LIGHT / CI_TINT_MID / CI_FONT: #0B3C5D / #EEF4FA / #CFE0F0 / Pretendard
- 고객사 로고: assets/client-logo.png (비율·위치 고정)
- 유지할 제목·거버닝·설명·번호·페이지·객체: 기존 표지/간지 마스터 유지
- 출력 형식/원문 매핑/검수: 편집형 PPTX + 오프라인 file:// HTML + source-mapping.csv + G1~G10 검수
```

### 2-2. 8가지 지원 작업 모드 안내

원하는 작업 깊이에 따라 아래 모드 중 하나를 첫 문장에 명시하세요.

| 작업 모드 | 언제 쓰나요? | AI가 수행하는 동작 |
|---|---|---|
| **전체 신규** | 백지 상태에서 제안서·보고서를 처음부터 제작할 때 | 원문 추적 → 스토리보드 → 60패턴 다양성 설계 → PPTX + HTML + G1~G10 전수 검수 |
| **기존 구조 재구성** | 초안 PPTX의 논리 순서나 슬라이드 구성이 산만할 때 | 기존 마스터/보호 객체 먼저 조사 → 구조 재편 → 레이아웃·도식 업그레이드 |
| **본문 도식** | 나머지 장표는 두고 특정 페이지의 도표/아키텍처만 고칠 때 | 보호 영역 기록 → 지정 페이지 본문만 네이티브 벡터/도식으로 교체 |
| **목표 이미지** | To-Be 비전 슬라이드나 히어로 비주얼 1~2장을 생성할 때 | 호스트/승인 모델로 고해상도 비주얼 생성 + G7/G8 레이어 정합 검수 |
| **문구** | 도형/배치는 그대로 두고 거버닝 메시지와 카피만 다듬을 때 | 원문 수치/의미 100% 보존 + 한국어 가운뎃점(`·`/`ㆍ`) 제거 + 윤문 |
| **설계만** | 파일을 바로 만들기 전 장표별 기획서/스토리보드만 먼저 볼 때 | `slide-plan` / `storyboard` 설계안만 작성 (승인 전 파일 수정 금지) |
| **검수만** | 이미 완성된 PPTX의 결함·오탈자·수치 불일치만 점검할 때 | 읽기 전용으로 G1~G10, 유사도, 겹침/잘림, 차트 캐시 불일치 진단만 보고 |
| **과제 매핑 / 참고 분석** | RFP 요구사항 추적표(`source-mapping.csv`)나 벤치마크 덱 분석 | 원문 `SRC-ID` ↔ 과제/슬라이드 1:1 추적표 및 레퍼런스 패턴 분석 |

---

<a id="3장-바로-복사해-쓰는-실전-프롬프트-레시피-5선"></a>

## 3장. 바로 복사해 쓰는 실전 프롬프트 레시피 5선

### 시나리오 1: 공공기관 ISP / 클라우드 DR 제안서 일괄 제작

```text
consulting-ppt-master(source-storyboard, data-storytelling, architecture-visualizer, dual-render-studio)로
이 폴더의 rfp.hwpx, budget.xlsx, dr-spec.pdf를 원문 손실 없이 분석해줘.

[요구사항]
1. 작업 모드: 전체 신규 (15분 발표 기준 20장, 16:9, Pretendard 폰트)
2. 모든 수치와 요구사항 ID(REQ-*)는 원문 근거 ID(SRC-ID)와 source-mapping.csv로 100% 추적 가능해야 함
3. 재무/예산 차트는 정적 이미지 금지, budget.xlsx 실데이터와 연결된 편집형 네이티브 OOXML 차트로 생성
4. 동일한 레이아웃 패턴 반복 금지(design-diversity-engine 적용) 및 장식용 가운뎃점(·/ㆍ) 사용 금지
5. 최종 산출물로 out/proposal.pptx, out/proposal.html(오프라인 file:// D3 v7.9.2 + Three.js r187), G1~G10 검수 리포트를 생성해줘.
```

### 시나리오 2: 임원/이사회 분기 전략 보고서 (15분 발표 최적화)

```text
presentation-narrative와 apex-korean-copywriting, chart-craft-director를 적용해
quarterly-results.xlsx와 board-notes.md를 바탕으로 18장 이사회 전략 보고서를 만들어줘.

- 슬라이드당 1개 거버닝 메시지 원칙을 지키고, 모든 주장에 source_fact 근거 ID를 붙여줘.
- 근거 없는 마케팅 미사여구, 가상 수치 생성, 가운뎃점(·) 나열을 금지해줘.
- 발표자 노트(Speaker Notes)에는 15분 발표용 핵심 Q&A 예상 질문과 답변 요지를 포함해줘.
```

<a id="시나리오-3-기업-잠금-템플릿-안전-업데이트"></a>

### 시나리오 3: 기업 잠금 템플릿 안전 업데이트 (`TEMPLATE LOCK`)

```text
[중요: TEMPLATE LOCK 모드]
원본 corp-template.pptx 파일을 절대 덮어쓰지 말고 복사본(out/q4-updated.pptx)에서만 작업해줘.

- 마스터 슬라이드, 레이아웃, 테마 XML, 회사 로고 바이트/비율/위치, 머리글/바닥글/페이지 번호는 원본 그대로 100% 보존할 것
- 4~11번 슬라이드 본문 영역만 new-kpi.xlsx 데이터로 업데이트하고, 허용 범위 외 객체는 일절 건드리지 마.
- 작업 후 apex71_locked_text 및 G1 게이트로 원본 마스터·로고 보존 여부를 검증해줘.
```

### 시나리오 4: 기존 PPTX 품질 진단 + 자동 복구 + 정적 차트 네이티브 전환

```text
draft-deck.pptx를 pptx-quality-audit와 visual-qa-engine으로 먼저 전수 검수해줘.
1. 텍스트 잘림, 도형 겹침, 정렬 이탈, 대비 부족 항목 목록을 먼저 보고하고
2. apex76_layout_diversity.py 기준으로 레이아웃 충돌을 자동 복구하고
3. 슬라이드 6, 9, 14의 스크린샷/비트맵 차트를 data.xlsx 기반 편집형 네이티브 PPTX 차트로 교체한 뒤
4. 최종 PDF 재렌더링과 교차 비전 크리틱(Vision Critic) 검수 결과까지 out/qa-report.md로 저장해줘.
```

### 시나리오 5: 폐쇄망/컨퍼런스용 오프라인 인터랙티브 HTML (`file://`) 제작

```text
apex77_runtime_v6.py와 apex-lucian-uxui, semantic-motion-director를 사용해
네트워크 연결이 없는 발표장 PC에서 Chrome으로 바로 여는(file://) 오프라인 HTML 프레젠테이션을 빌드해줘.

- 외부 CDN 링크 일절 금지 (내장 D3 v7.9.2 및 Three.js r187 로컬 번들만 사용)
- Lucian UI 컨트롤(발표자 모드, 섹션 내비게이션, 키보드 단축키) 포함
- 빌드 후 1440x900, 1024x768, 390x844 세 해상도에서 console error 0건을 Playwright로 실측 검증해줘.
```

---

<a id="4장-핵심-안전장치와-품질-계약-쉽게-이해하기"></a>

## 4장. 핵심 안전장치와 품질 계약 쉽게 이해하기

Consulting PPT Master V6.0.0이 일반 PPT 자동 생성기와 다른 이유는 **"망가지지 않고, 거짓 수치를 만들지 않는 4대 안전장치"** 가 코드 레벨에서 강제되기 때문입니다.

| 안전장치 | 무엇을 막아주나요? | 작동 방식 (관련 모듈) |
|---|---|---|
| **1. 템플릿 잠금 (`TEMPLATE LOCK`)** | 고객사 로고 찌그러짐, 마스터 XML 손상, 원본 파일 덮어쓰기 방지 | 허용된 영역 외 객체·로고 바이트·테마 XML을 잠그고 차이 발생 시 G1에서 즉시 차단 (`apex71_locked_text.py`) |
| **2. Excel 실데이터 연동 (`Workbook Binding`)** | 숫자와 차트 막대 높이가 따로 노는 현상(가짜 차트) 방지 | `budget.xlsx` 셀 좌표와 PPTX 내장 워크북/`chart1.xml` 캐시를 대조하고 Windows Excel COM으로 수식 재계산 (`apex74_workbook_binding.py`, `apex78_office_typo.py`) |
| **3. 원문 100% 추적성 (`Source Traceability`)** | AI가 그럴듯한 통계나 실적을 지어내는 환각(Hallucination) 차단 | 모든 슬라이드 주장에 `evidence_ids`, 파일 SHA-256, 줄/페이지/셀 좌표를 묶어 원문 없는 수치를 차단 (`apex56_integrity.py`, `apex75_consulting_intel.py`) |
| **4. 타이포 · 카피 · 60종 다양성 규칙** | 모든 장표가 똑같이 생기거나 글자가 넘치고 `·` 기호가 난무하는 문제 방지 | Pretendard 14종 정적 폰트 폭 정밀 계측, 가운뎃점(`·`/`ㆍ`) 억제, 60패턴 거리 계산(`min_distance = 11`, 경고 `0`건) (`apex76_layout_diversity.py`) |

---

<a id="5장-apex_clipy-전체-명령어-상세-레퍼런스"></a>

## 5장. `apex_cli.py` 전체 명령어 상세 레퍼런스

### 5-1. `brief.json` 입력 형식 예시

`prepare` / `build` / `select` 파이프라인에 전달하는 브리프 JSON 구조입니다([semantic-brief-v52.example.json](../skills/consulting-ppt-master/templates/semantic-brief-v52.example.json) 기반).

```json
{
  "title": "클라우드 DR 전환 제안",
  "evidence": [
    {
      "id": "E1",
      "file": "rfp.txt",
      "sha256": "<원문_파일의_실제_sha256>",
      "locator": { "kind": "line", "index": 12 },
      "quote": "목표 복구시간(RTO) 15분 이내 및 무손실 복구(RPO 0) 달성"
    }
  ],
  "slides": [
    {
      "title": "멀티리전 액티브-액티브 DR 전환으로 RTO 15분 달성",
      "decision": "목표 복구시간 15분 이내를 어떻게 보장할 것인가?",
      "conclusion": "이중화 액티브-액티브 구성과 자동 페일오버 전환",
      "layout": "formula",
      "items": [
        { "title": "실시간 복제", "detail": "동기식 블록/DB 복제로 RPO 0 구현" },
        { "title": "자동 절체", "detail": "DNS/GLB 헬스체크 기반 15분 이내 서비스 전환" }
      ],
      "output": "가용성 99.99% 보장",
      "evidence_ids": ["E1"],
      "claims": [
        {
          "text": "목표 복구시간(RTO) 15분 이내 달성",
          "status": "source_fact",
          "evidence_ids": ["E1"]
        }
      ]
    }
  ]
}
```

### 5-2. 9개 하위 명령어 완전 가이드

| 명령어 | 정확한 사용 예시 | 생성물 및 의미 |
|---|---|---|
| **`prepare`** | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | 사전 점검 및 인포그래픽 작업지시서 생성 |
| **`build`** | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | 슬라이드별 레이아웃 후보군 생성 (선택 옵션: `--theme`, `--d3`, `--lo`) |
| **`select`** | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | 최적 후보를 선정해 최종 `.pptx` 조립 |
| **`audit`** | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | 완성된 PPTX·HTML·원문 간 정합성 및 품질 감사 |
| **`runtime-v6 showcase`** | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa` | D3 v7.9.2 + Three.js r187 오프라인 HTML 빌드 및 3뷰포트 `file://` QA |
| **`runtime-v6 verify`** | `python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | 기존 독립 V6 HTML 파일을 `file://`로 직접 재검증 |
| **`selftest`** | `python apex_cli.py selftest --out .verify/selftest` | 35개 모듈 / 586개 전수 회귀 테스트 실행 (옵션: `--reference-render`, `--reference-only`) |
| **`accept`** | `python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json` | 182개 수용 원장과 증적 파일 SHA-256 바인딩 검증 (구버전 조회: `--historical`) |
| **`orchestrate`** | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM 생성 / 입력 퍼징 시험 / 이그레스 허용목록 점검(`--offline` 추가 시 외부 통신 차단 `BLOCKED`, 종료 코드 `2`) / 해시 감사 원장 무결성 검증 |
| **`live-e2e`** | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | 전체 골든 E2E 파이프라인 실행 (`--local-verify-only`: 무과금 로컬 검증 / `--vision-provider`: `auto`, `codex-cli`, `openai`, `google`) |

---

<a id="6장-멀티-llm-호스트별-활용-팁"></a>

## 6장. 멀티 LLM 호스트별 활용 팁

| AI 도구 | 핵심 설정 파일 | 실전 활용 팁 |
|---|---|---|
| **Antigravity** | `~/.agents/skills/` (직접 SSOT) | 기본 `image-generator` 호스트 어댑터와 결합하면 별도 유료 API 키 없이도 히어로 이미지를 생성해 `--host-receipts`로 `live-e2e`에 공급할 수 있습니다. |
| **Claude Code** | [CLAUDE.md](../CLAUDE.md), `~/.claude/skills/` | 루트 `CLAUDE.md`가 자동으로 로드됩니다. 작업 시작 시 `consulting-ppt-master`와 작업 모드(예: `전체 신규`, `TEMPLATE LOCK`)만 지정하세요. |
| **OpenAI Codex / ChatGPT** | [.codex-plugin/plugin.json](../.codex-plugin/plugin.json), [AGENTS.md](../AGENTS.md) | OAuth 로그인된 Codex CLI가 있다면 `--vision-provider codex-cli` 플래그로 별도 `OPENAI_API_KEY` 과금 없이 교차 제공자 Vision Critic 검수를 실행할 수 있습니다. |
| **Gemini CLI** | [GEMINI.md](../GEMINI.md), `~/.gemini/skills/` | `gemini skills list` 명령으로 35개 스킬 활성화 여부를 바로 확인할 수 있습니다. |
| **Cursor** | [.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc) | Cursor Rules가 `.mdc` 형태로 자동 주입되므로 채팅창에서 `@consulting-ppt-master` 또는 스킬명을 호출하면 즉시 규칙이 적용됩니다. |
| **Windsurf** | [.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md) | Windsurf Workspace Rules를 통해 G1–G10 및 Pretendard 타이포 규칙이 자동 유지됩니다. |

---

<a id="7장-g1g10-품질-게이트와-배포-판정-이해하기"></a>

## 7장. G1–G10 품질 게이트와 배포 판정 이해하기

### 7-1. 품질 게이트 G1–G10 요약

| 게이트 | 검증 항목 |
|---|---|
| **G1** | 소스·ZIP 패키지 무결성, 잠금 템플릿 마스터/로고 XML 바이트 보존, 기본 구조 검사 |
| **G2** | 원문 추적성(`SRC-ID`, SHA-256) 및 수치/단위/과제 매핑 무결성 |
| **G3** | PPTX 네이티브 편집성 (도형, 표, 정수 `pt`, Excel 워크북 연동 차트 정합성) |
| **G4** | 한국어 전문 카피라이팅 (가운뎃점 금지, 1메시지 원칙, 발표자 노트 검증) |
| **G5** | Pretendard 타이포그래피 메트릭, 텍스트 잘림·겹침·대비 검사 |
| **G6** | 60종 레이아웃 다양성 (`PASS_ZERO_SIMILARITY`, 유사도 경고 0건) 및 최종 해시 결속 |
| **G7** | 실생성 이미지 증적 (`model` / `request` / SHA-256 / pHash 출처 확인) |
| **G8** | 레이어 분리 (텍스트 없는 배경 아트와 편집 가능한 전경 텍스트/도형 분리) |
| **G9** | 구도·아트 윈도우·안전영역·라벨 정박점 및 비잠금 후보 재현 검수 |
| **G10** | 의미 관계(`semantic_scene`), HTML 오프라인 `file://` 3종 뷰포트 QA, 모션 및 교차 Vision Critic |

### 7-2. 최종 판정 상태 의미

- **`RELEASE_APPROVED`**: G1–G10 및 모든 필수 검수(실환경 COM/Browser/Vision Critic 포함)를 통과한 정식 배포 가능 상태.
- **`REVIEW_ONLY`**: 로컬 `--local-verify-only` 실행 또는 선택적 외부 AI 백엔드 미연결로 인해 실비전/이미지 생성 승인이 보류된 검토 전용 상태(허위 합격 금지 원칙).
- **`BLOCKED`**: G1~G10 중 실패, 템플릿 훼손, 누락된 필수 증적, 혹은 비밀키 노출 감지(`secret_leak_scan`)가 발생해 배포가 차단된 상태.

---

<a id="8장-자주-묻는-질문faq-및-트러블슈팅-레시피"></a>

## 8장. 자주 묻는 질문(FAQ) 및 트러블슈팅 레시피

### Q1. OpenAI나 Gemini 유료 API 키가 없거나 잔액이 없어도 사용할 수 있나요?
- **네, 가능합니다.** 로컬 파이프라인(`prepare`/`build`/`select`/`audit`, `runtime-v6`, `selftest`, `accept`, `orchestrate`)은 API 키 없이 동작합니다.
- E2E 파이프라인은 `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`로 과금 없이 실행할 수 있고, 호스트 이미지 생성 + OAuth Codex CLI가 있다면 `--host-receipts <manifest.json> --vision-provider codex-cli`로 실행할 수 있습니다.

### Q2. macOS나 Linux에서도 동작하나요?
- **네.** Python 엔진, LibreOffice PDF 렌더링, Playwright Chromium `file://` QA, 35개 모듈 핵심 테스트는 Linux(`ubuntu-latest` GitHub Actions CI)와 macOS에서 모두 검증되었습니다.
- 단, Windows 전용 단계인 Microsoft PowerPoint / Excel 16.0 COM과 Hancom Office 2024 검증만 Windows 환경에서 실행됩니다.

### Q3. 한글이 깨지거나 줄바꿈 폭이 어긋나요.
- 공식 **Pretendard** 및 **Pretendard JP** 정적 폰트 14종(`100, 300, 400, 500, 600, 700, 900`)을 설치한 뒤 환경변수 `APEX_PRETENDARD_DIR`을 해당 폴더로 지정하세요. (한국어 전용 문서는 Pretendard 7종만 있어도 됩니다.)

### Q4. Windows에서 `git clone` 직후 `ci/check_source.py` SHA-256 해시가 안 맞아요.
- 저장소 루트의 [.gitattributes](../.gitattributes) (`* text=auto eol=lf`)가 CRLF 변환을 막아줍니다. 만약 기존 로컬 클론에 CRLF가 남아 있다면 아래 명령으로 LF 정규화를 실행하세요:
  ```powershell
  git add --renormalize .
  python ci/check_source.py --require-original
  ```

### Q5. PDF 표/드로잉 테스트에서 오류가 납니다.
- `PyMuPDF` 2.x 신버전 동작 변경을 피하기 위해 [requirements.txt](../requirements.txt)는 `PyMuPDF>=1.24,<2.0`으로 고정되어 있습니다. 반드시 `python -m pip install -r requirements.txt`로 지정 버전을 설치하세요.

### Q6. 슬라이드 장수 상한 제한이 있나요?
- **없습니다.** V6.0.0(RC12 이후 정식 반영)부터 임의 장수 축소·분할·누락을 금지하며, 실제 회귀 테스트에서 120장 패턴 데크 및 501장 텍스트 데크 생성까지 검증되었습니다.

---

### 더 읽어보기

- [한국어 README](../README.ko.md) · [English README](../README.md) · [English User Guide](USER_GUIDE.md)
- [설치 가이드](INSTALL.md) · [멀티 호스트 연동 요약](../adapters/README.md) · [배포 상태](../DEPLOYMENT_STATUS.md)
- [공식 V6.0.0 릴리즈 감사 리포트](../skills/consulting-ppt-master/references/v60-official-release-audit.md) · [182개 수용 점검표](../skills/consulting-ppt-master/references/v60-acceptance-checklist.md)
