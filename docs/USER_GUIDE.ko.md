# Consulting PPT Master V7.0.0 + V7.1.0-NIA — 누구나 쉽게 쓰는 친절한 사용 설명서

**한국어** | [English](USER_GUIDE.md) | [한국어 README](../README.ko.md) | [English README](../README.md) | [설치 안내](INSTALL.md)

> **코딩을 몰라도 괜찮습니다!**
> 다중 파일 제안요청서(`.pdf`, `.hwpx`, `.docx`, `.xlsx`), 초안 PPT 파일만 폴더에 넣고 AI에게 평소 말하듯 한 문장만 입력하면, **9대 아키타입 편집형 파워포인트(`.pptx`)**, **제출용 워드(`.docx`) 및 순수 파이썬 KS X 6101 한글(`.hwpx`) 문서**, **12종 입찰 제안 산출물 패키지**, **3트랙 기준선 안전 사업관리(PM) 산출물**, **인터넷 없는 회의실에서도 열리는 D3 `7.9.2` 오프라인 웹 자료(`.html`)**, **옵트인 무매크로 M365 인터랙티브 오피스 파일**은 물론 **V7.1.0-NIA 공공 정보화사업 전문 엔진(`apex88`~`apex102`, 통합 `52`개 스킬, `58`개 회귀 스위트, `144`종 Visual DNA, `29`개 CLI 명령)**까지 자동 생성하고 검증해 드립니다.

![Consulting PPT Master V7.0.0 4단계 작업 흐름](images/01-workflow-overview-ko.png)

---

## 나에게 맞는 시작 방법 찾기 (30초 안내)

| 지금 하려는 작업 | 바로 읽어볼 곳 |
|---|---|
| **다중 파일 RFP로 1문장 만에 입찰 제안서 패키지 만들기** | [시나리오 A: 1문장 RFP-to-Proposal 통합 패키지](#시나리오-a-1문장-rfp-to-proposal-10대-산출물-패키지) |
| **구축(SI) / ISP / 유지보수 기준선 안전 PM 산출물 일괄 생성하기** | [시나리오 B: 3트랙 기준선 안전 사업관리(PM) 산출물 패키지](#시나리오-b-3트랙-사업관리pm-산출물-패키지) |
| **24개 주제 카테고리 / 144개 Visual DNA 프로파일 고르기** | [24카테고리 144프로파일 Visual DNA 매트릭스](#24카테고리-144프로파일-디자인-매트릭스) |
| **회사 로고와 기존 양식(템플릿)은 그대로 두고 내용만 채우기** | [시나리오 D: 회사 기존 템플릿 안전하게 채우기](#시나리오-d-회사-기존-템플릿-안전하게-채우기) |
| **이미 만든 PPT의 겹침, 오탈자, 차트만 깔끔하게 손보기** | [시나리오 E: 기존 PPT 다듬고 차트 업그레이드하기](#시나리오-e-기존-ppt-초안-다듬고-차트-업그레이드하기) |
| **NIA 공공 정보화사업(ISP/ISMP/감리/대가/공식서식) 수행하기** | [시나리오 H: NIA 공공 정보화사업 전문 엔진 (`V7.1.0-NIA`)](#시나리오-h-nia-공공-정보화사업-전문-엔진-v710-nia) |
| **자동화 명령어(`apex_cli.py` 29개) 및 품질 게이트 확인 (개발자용)** | [부록: 개발자 및 고급 사용자 참고서](#부록-개발자-및-고급-사용자-참고서) |

---

<a id="실제로-이런-결과물이-나옵니다"></a>

## 실제로 이런 결과물이 나옵니다

### 1. 9대 아키타입 편집형 슬라이드(`.pptx`) 및 공식 제출 문서(`.docx` / `.hwpx`)

이미지 한 장으로 통째로 굳어진 슬라이드가 아닙니다. V7.0.0은 9종 네이티브 아키타입(`cover_executive`, `strategy_pillars`, `architecture_layered`, `requirement_bento`, `evaluation_split_chart`, `wbs_gantt_timeline`, `evm_sla_scorecard`, `raid_matrix_2x2`, `evidence_guard_split`)과 `13`종 `chrome_style` 기하 구조를 자동 페이지네이션으로 구성하며, 동일한 근거를 담은 제출용 `.docx`와 KS X 6101 `.hwpx` 문서도 함께 발행합니다.

![편집형 네이티브 PPTX 실제 출력 예시](images/02-sample-pptx-slides.png)

> **눈여겨볼 점**: 파워포인트로 열면 제목, 본문, 표, 도형, 계층 아키텍처, 간트 막대, OOXML 차트 숫자까지 **모든 요소를 직접 클릭해 수정**할 수 있습니다.

---

### 2. 똑같은 레이아웃 반복 없이 60가지 구성과 72종 Visual DNA 자동 조합

발표자료가 매 장마다 똑같은 글머리 기호(Bullet) 나열처럼 보이면 설득력이 떨어집니다. Consulting PPT Master는 60가지 검증 패턴(`P01`~`P60`)과 72종 `visual_dna`(`72`개 고유 배경색, `13`종 `chrome_style`, `8`종 `grid_system`, `13`종 Pretendard 서체 페어링)를 중복 경고 0건으로 자동 조합합니다.

![60종 레이아웃 패턴 갤러리 샘플](images/03-pattern-gallery-preview.png)

---

### 3. 표지와 비전 장표를 돋보이게 하는 배경 아트 (글자 겹침 없는 분리 구조)

핵심 비전 슬라이드에는 고해상도 일러스트를 생성해 넣고, 그 위에 올리는 **제목과 설명 글자는 파워포인트 편집 가능 텍스트로 분리**해 생성하므로 나중에 글자가 뭉개지지 않고 자유롭게 고칠 수 있습니다.

![V7.0.0 히어로 비주얼 배경 예시](images/04-hero-visuals-showcase.png)

---

### 4. 인터넷 없는 회의실용 D3 `7.9.2` 웹 자료(`.html`) 및 무매크로 M365 임베드

파워포인트가 설치되지 않은 PC나 폐쇄망에서도 `04_offline_motion_deck.html` 또는 `pm_dashboard.html`을 열면 슬라이드별 동적 `palette`/`visual_dna` 테마와 9종 모션 안무(`motion-*`)가 적용된 웹 자료를 바로 발표할 수 있습니다(외부 네트워크 요청 **0건**). 또한 `--interactive-office` 옵션을 켜면 VBA 매크로 없이(`vbaProject.bin` 0건, `<iframe>` 0건) M365 `we:webextension`(`fa000000210`) + 고해상도 PNG 폴백이 내장된 3D 스택 및 What-If GoalSeek 위젯(`.pptx`/`.xlsx`)도 함께 생성됩니다.

![오프라인 인터랙티브 HTML 발표자료 화면](images/05-interactive-html-desktop.png)

---

<a id="24카테고리-144프로파일-디자인-매트릭스"></a>

## 24카테고리 / 144프로파일 Visual DNA 매트릭스 (`D01`~`D144`)

[design-profiles-catalog.json](../skills/consulting-ppt-master/references/design-profiles-catalog.json)(V7.0.0 기준 72종 `D01`~`D72`)과 [design-profiles-catalog-v71.json](../skills/consulting-ppt-master/references/design-profiles-catalog-v71.json)(V7.1.0-NIA 통합 144종 `D01`~`D144`, `432`건 출처 바인딩) 전체에 고유 `visual_dna` 기하/서체 규칙, WCAG 2.1 AA 대비, CVD 색각이상 분리 검증을 적용했습니다. `python apex_cli.py profiles categories --v71`로 전체 조회할 수 있습니다.

| 카테고리 ID | 주제 영역 (한국어) | 영문 주제명 | 프로파일 |
|---|---|---|---|
| `CAT-01` | 핵심 컨설팅 및 임원 전략 | Core Consulting & Executive Strategy | `D01`~`D10` |
| `CAT-02` | 공공 부문 거브테크 및 RFP 입찰 | Public Sector, Gov-Tech & RFP Bidding | `D11`~`D16` |
| `CAT-03` | 엔터프라이즈 클라우드 및 개발 인프라 | Enterprise Cloud, DevTools & Infrastructure | `D17`~`D22` |
| `CAT-04` | 인공지능 딥테크 및 사이버네틱스 | AI, Deep-Tech & Cybernetic Systems | `D23`~`D28` |
| `CAT-05` | 금융 은행 핀테크 및 투자자 IR | Finance, Banking, Fintech & IR | `D29`~`D34` |
| `CAT-06` | 에디토리얼 출판 미디어 및 연구 | Editorial, Publishing, Media & Research | `D35`~`D40` |
| `CAT-07` | SaaS 프로덕트 및 워크스페이스 | SaaS, Product & Workspace Design | `D41`~`D46` |
| `CAT-08` | 헬스케어 바이오 제약 및 생명과학 | Healthcare, Bio-Pharma & Life Sciences | `D47`~`D51` |
| `CAT-09` | 제조 모빌리티 에너지 및 산업 | Manufacturing, Mobility, Energy & Industrial | `D52`~`D57` |
| `CAT-10` | 커머스 리테일 브랜드 및 에이전시 | Commerce, Retail, Brand & Agency | `D58`~`D62` |
| `CAT-11` | 데이터 시각화 BI 및 임원 대시보드 | Data Visualization, BI & Executive Dashboards | `D63`~`D67` |
| `CAT-12` | 아트 디렉션 시그니처 및 감성 연출 | Atmospheric, Tactile & Signature Art Direction | `D68`~`D72` |
| `CAT-13` | 공공 ISP 및 정보화 기획 | Public ISP & Information Planning | `D73`~`D78` |
| `CAT-14` | 재난안전 및 업무연속성 | Disaster Safety & Business Continuity | `D79`~`D84` |
| `CAT-15` | 사이버보안 및 개인정보 | Cybersecurity & Privacy Governance | `D85`~`D90` |
| `CAT-16` | 데이터 거버넌스 및 분석 | Data Governance & Analytics | `D91`~`D96` |
| `CAT-17` | 법률 정책 및 규제 | Legal, Policy & Regulatory Compliance | `D97`~`D102` |
| `CAT-18` | 교육 연구 및 학술 발표 | Education, Research & Academic | `D103`~`D108` |
| `CAT-19` | 보건의료 고령친화 및 복지 | Healthcare, Senior Care & Welfare | `D109`~`D114` |
| `CAT-20` | 산업 에너지 및 환경 | Industrial, Energy & Environment | `D115`~`D120` |
| `CAT-21` | 금융 예산 및 투자 의사결정 | Finance, Budget & Investment | `D121`~`D126` |
| `CAT-22` | 제품 UX 및 서비스 혁신 | Product, UX & Service Innovation | `D127`~`D132` |
| `CAT-23` | 사업관리 운영 및 PMO | Program Management & PMO Operations | `D133`~`D138` |
| `CAT-24` | 시그니처 디자인 문화 및 스토리텔링 | Signature Design, Culture & Storytelling | `D139`~`D144` |

---

## 1단계: 가장 쉽게 시작하는 방법

이미 **Antigravity, Claude Code, Codex(ChatGPT), Gemini CLI, Cursor, Windsurf** 중 하나를 쓰고 계신다면, 별도의 코딩 지식 없이 **사용 중인 AI 채팅창에서 작업 폴더를 열고 일상 한국어로 요청**하시면 됩니다.

<details>
<summary><b>처음 한 번만 PC에 설치할 때 (여기를 눌러 펼치기)</b></summary>

**Windows (PowerShell)에서 한 번 설치하기:**
```powershell
# 1) 저장소 내려받기
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

# 2) 필요한 프로그램 설치
python -m pip install -r requirements.txt
python -m playwright install chromium

# 3) 정상 설치 및 환경 진단 확인 (52개 스킬, 144 Visual DNA, 237/285/333 원장 -> "0 issue(s)" + CORE_READY!)
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py doctor
```

**Windows에서 내가 쓰는 모든 AI 도구에 52개 스킬 한 번에 연결하기:**
```powershell
$ssot = Join-Path $HOME ".agents\skills"
New-Item -ItemType Directory -Force -Path $ssot | Out-Null
Get-ChildItem ".\skills" -Directory | ForEach-Object {
    $dest = Join-Path $ssot $_.Name
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    Copy-Item $_.FullName $dest -Recurse -Force
}
@(".claude\skills", ".codex\skills", ".gemini\skills", ".cursor\skills", ".codeium\windsurf\skills") | ForEach-Object {
    $t = Join-Path $HOME $_
    New-Item -ItemType Directory -Force -Path (Split-Path $t -Parent) | Out-Null
    if (-not (Test-Path $t)) { New-Item -ItemType Junction -Path $t -Target $ssot | Out-Null }
}
```

**macOS / Linux 사용자는?** [설치 안내(INSTALL.md)](INSTALL.md) 또는 [한국어 README](../README.ko.md)의 Bash 명령을 그대로 복사해 실행하시면 됩니다.

</details>

**설치가 잘 되었는지 10초 만에 확인해 보기** (선택사항):

```powershell
# V7.0.0 사전 환경 진단
python apex_cli.py doctor

# 24카테고리 144프로파일 Visual DNA 조회 및 72/144 아틀라스 쇼케이스 생성
python apex_cli.py profiles validate
python apex_cli.py profiles categories --v71
python apex_cli.py profiles showcase --all --out-dir .verify/atlas_144

# 3트랙 PM 산출물 카탈로그 확인
python apex_cli.py pm catalog
```

---

<a id="2단계-원하는-슬라이드를-한-번에-얻는-4가지-비결"></a>

## 2단계: 원하는 결과물을 한 번에 얻는 4가지 비결

AI에게 그냥 *"PPT 멋지게 만들어줘"*라고 하면 AI가 임의로 숫자를 추정하거나 회사 양식을 바꿀 수 있습니다. 아래 **4가지만 함께 적어주시면** 첫 번째 결과물부터 훨씬 정확하고 깔끔하게 나옵니다.

![잘 되는 요청과 아쉬운 요청 비교](images/06-before-after-ko.png)

### 그대로 복사해 빈칸만 채워 쓰는 [간단 요청 카드]

```text
consulting-ppt-master V7.0.0으로 산출물을 만들어줘.

1. 참고할 파일: (예: 공고문.pdf + 제안요청서.hwpx + 규격서.docx + SLA.xlsx 또는 PROPOSAL_KNOWLEDGE_BASE/)
2. 작업 유형: (다중 RFP 제안서 패키지 / 3트랙 PM 산출물 [SI_BUILD|ISP_ISMP|MAINTENANCE_ITO; PLAN_BASELINE_ONLY|EXECUTION_TRACKING] / 공식 DOCX+HWPX / 회사 템플릿 채우기 / 기존 PPT 점검)
3. 디자인 카테고리 또는 회사 양식: (예: CAT-02 + CAT-03 Visual DNA 페어링, 또는 company-template.pptx 로고와 마스터 절대 보호)
4. 대상과 옵션 규칙: (예: 공공 평가위원 / RFP 지정 목차 및 발표시간 준수 / --render-qa / --interactive-office)
5. 저장 폴더: (예: out/proposal_pkg 또는 out/pm_si)
```

---

## 3단계: 상황별 복붙 실전 예시 7가지

<a id="시나리오-a-1문장-rfp-to-proposal-10대-산출물-패키지"></a>

### 시나리오 A: 1문장 다중 파일 RFP-to-Proposal 통합 패키지 (V7.0.0 고도화)

**이렇게 한 문장만 말해보세요 (복사 & 붙여넣기):**
```text
@consulting-ppt-master 첨부한 다중 파일 RFP 번들을 분석하여 입찰 제출용 V7.0.0 제안서 패키지를 작성해.
```

**자동으로 생성되는 12종 제안 산출물 패키지:**
1. `01_detailed_technical_proposal.{pptx,md,docx,hwpx}` — 9대 아키타입 PPTX 및 공식 `.docx`/`.hwpx`, 요구사항별 10항목 대응 청사진, 동어반복(Parrot) 자동 차단
2. `02_executive_summary.{md,docx,hwpx}` — RFP 실제 배점 기준 경영진 및 평가위원 요약서
3. `03_bid_presentation.pptx` (`--interactive-office` 선택 시 `03_bid_presentation_interactive.pptx` 추가) — 72프로파일 Visual DNA 페어링과 Pretendard를 적용한 입찰 발표용 편집형 PPTX
4. `04_offline_motion_deck.html` — 벤더 내장 D3 `7.9.2` 기반 외부 네트워크 요청 0건의 오프라인 모션 HTML 덱
5. `05_presenter_script.{md,docx,hwpx}` — `03_bid_presentation.pptx` 전 슬라이드와 1:1 동기화된 발표자 스크립트(`--duration-min` 비례 배분)
6. `06_requirement_traceability_matrix.{csv,json,xlsx}` — 원자적 `SUB-*` 세부조건 양방향 추적표(실수식 엑셀 포함)
7. `07_evaluation_mapping_table.{csv,json,xlsx}` — RFP 원문 평가기준 계층 및 점수 대사표 (미명시 시 `UNSPECIFIED_IN_RFP`, `is_subtotal` 중복 합산 차단)
8. `08_vendor_required_evidence.{md,json,docx}` — 미확인 실적, 인력, 인증, 단가 등을 `[제안사 확인 필요]`로 자동 분리
9. `09_evaluator_predicted_qa.{md,json,docx}` — 평가위원 예상 질의응답
10. `10_proposal_quality_gate_report.{json,md}` — 독립 레드팀(`CRITICAL` 및 `HIGH` 모두 차단), 기록 후 OOXML ZIP 유출 스캔 및 `B1`~`B10` + `G1`~`G10` 판정 보고서
11. `11_prebid_inquiry_sheet.{xlsx,md,json}` — 누락, 문서 간 충돌(`cross_doc_conflicts`), 모호성을 정리한 발주기관 사전질의서(실수식 엑셀 포함)
12. `12_pm_plan_annex/` — 제4장 사업관리 연계 `PLAN_BASELINE_ONLY` 기준선 안전 PM 부록 패키지

---

<a id="시나리오-b-3트랙-사업관리pm-산출물-패키지"></a>

### 시나리오 B: 3트랙 기준선 안전 및 실적 추적 사업관리(PM) 산출물 (V7.0.0 고도화)

**이렇게 한 문장만 말해보세요:**
```text
@project-management-deliverables 첨부한 RFP 또는 사업 정보를 기반으로 사업유형별(SI_BUILD / ISP_ISMP / MAINTENANCE_ITO) 기준선 안전 PM 산출물(.docx/.hwpx/수식 .xlsx/PPTX/HTML)을 생성하고 품질 게이트(PM1~PM8)를 검증해.
```

**사업유형별로 생성되는 전 생애주기 산출물 (기본 `PLAN_BASELINE_ONLY` 허위 진척률 0건, 미수행 점검 `[PENDING_AUDIT]` 강제, 정적 Excel AST 감사 포함):**
- **구축사업 (`SI_BUILD`)**: 사업수행계획서(PMP), WBS/EVM(`PV/EV/AC/SPI/CPI/EAC`) 실수식 엑셀, RTM 엑셀, 주간/월간 보고서, RAID 엑셀, 변경/형상 대장, 품질보증/감리 점검표(`[PENDING_AUDIT]`), 시험/결함대장, 보안점검표, 교육/인수인계 계획서, **`11_interface_icd_and_erd_spec.xlsx`**, **`12_data_migration_cutover_runbook`**, **`13_monthly_mm_staffing_plan.xlsx`**, `.docx`/`.hwpx` 제출본, `pm_report_deck.pptx`, 오프라인 `pm_dashboard.html`.
- **ISP/ISMP 컨설팅 (`ISP_ISMP`)**: ISP 사업수행계획서, 5단계 WBS/EVM 엑셀, 인터뷰/워크숍 관리대장 엑셀, 4대 아키텍처(`BA/AA/DA/TA` 및 보안) GAP 분석서, 우선순위 가중평가 매트릭스 엑셀, **`09_sw_fp_cost_estimation_framework.xlsx`**(SW 기능점수 FP + 5년 TCO/ROI), 진도보고서, RAID/품질검수 엑셀, `.docx`/`.hwpx` 제출본, `pm_report_deck.pptx`, 오프라인 `pm_dashboard.html`.
- **유지보수 및 운영사업 (`MAINTENANCE_ITO`)**: 통합유지관리 계획서, 월간 SLA 가중 평가표 엑셀, 6시트 ITSM 운영대장 엑셀(`SR`, `장애+RCA`, `문제`, `변경+CAB`, `CMDB`, `ITSM_Dashboard`), 예방점검 체크리스트, 장애모의훈련 결과서, 운영보고서, 보안/백업 점검표, 인수인계 확인서, 운영 WBS/RAID 엑셀, **`10_eosl_license_capacity_register.xlsx`**, **`11_monthly_mtbf_mttr_trend.xlsx`**, `.docx`/`.hwpx` 제출본, `pm_report_deck.pptx`, 오프라인 `pm_dashboard.html`.
- *실적 추적 전환*: 실제 진척 JSON(`--actuals`)을 넣은 `EXECUTION_TRACKING` 모드에서만 실측 SPI/CPI를 계산합니다.

---

### 시나리오 C: Visual DNA 페어링 기반 임원/이사회 보고서 (15분 브리핑)

**이렇게 말해보세요:**
```text
consulting-ppt-master, design-profile-director(CAT-01 + CAT-05 Visual DNA), visual-render-bridge로 quarterly-results.xlsx와 board-notes.md를 정리해 18장 이사회 보고서(.pptx, D3 v7.9.2 .html, 임원 요약 .docx/.hwpx)를 만들어줘.
- 슬라이드 1장마다 맨 위에 결론 한 문장(거버닝 메시지)을 두고, Excel 연동 편집형 차트로 근거를 제시해줘.
- 8쌍 WCAG 2.1 AA 명도 대비와 CVD 색각이상 분리를 검증하고, 발표자 노트에 임원 예상 질의응답 3줄 요약을 넣어줘.
```

---

<a id="시나리오-d-회사-기존-템플릿-안전하게-채우기"></a>

### 시나리오 D: 회사 기존 템플릿 안전하게 채우기 (`TEMPLATE LOCK`)

**이렇게 말해보세요:**
```text
[중요: 회사 템플릿 보호 모드]
원본 corp-template.pptx 파일은 절대 수정하거나 덮어쓰지 말고, 복사본인 out/q4-report.pptx 로 저장해줘.
- 원본에 있는 회사 로고 위치와 크기, 표지, 목차, 머리글, 바닥글, 슬라이드 번호, 마스터 디자인은 100% 그대로 유지해줘.
- 4번부터 11번 슬라이드 안쪽 내용만 new-kpi.xlsx 수치로 채우고, 나머지 슬라이드는 손대지 마.
```

---

<a id="시나리오-e-기존-ppt-초안-다듬고-차트-업그레이드하기"></a>

### 시나리오 E: 기존 PPT 초안 다듬고 차트 업그레이드하기

**이렇게 말해보세요:**
```text
draft-deck.pptx 파일을 먼저 점검하고 깔끔하게 고쳐줘.
1. 글자가 상자 밖으로 삐져나오거나 도형끼리 겹친 곳, 배경색과 글자색 대비가 약해 잘 안 보이는 곳을 먼저 찾아서 알려줘.
2. 찾은 레이아웃 문제를 자동으로 고쳐서 out/polished-deck.pptx 로 저장해줘.
3. 특히 6번, 9번, 14번 슬라이드에 캡처 이미지로 들어간 차트를 data.xlsx 수치 기반의 편집형 파워포인트 차트로 교체하고 LibreOffice 실렌더 QA까지 실행해줘.
```

---

### 시나리오 F: 5포맷 사내 제안 지식베이스(`PROPOSAL_KNOWLEDGE_BASE/`) 구축 및 유출 점검

**이렇게 말해보세요:**
```text
proposal-knowledge-base 스킬로 13폴더 구조의 PROPOSAL_KNOWLEDGE_BASE/를 초기화해 .pdf, .hwpx, .docx, .xlsx, .pptx와 .meta.json을 인덱싱하고, .gitignore 보호 설정과 kb-audit 검사를 실행해 만료된 인증서, 과거 단가, 개인정보(PII) 유출 위험이 없는지 확인해줘.
```

---

### 시나리오 G: 폐쇄망 오프라인 웹 발표자료 및 옵트인 무매크로 라이브 오피스

**이렇게 말해보세요:**
```text
현재 폴더의 자료를 바탕으로 인터넷 연결이 전혀 없는 PC에서도 열리는 D3 v7.9.2 오프라인 웹 발표자료(out/conference-deck.html)와, VBA 매크로 없이 M365 WebExtension으로 3D 스택 및 What-If 시뮬레이터가 동작하는 인터랙티브 PPTX(out/conference-interactive.pptx)를 만들어줘.
- 외부 인터넷 주소(CDN)와 <iframe>을 절대 넣지 말고, Playwright 3뷰포트 QA까지 검증해줘.
```

---

### 시나리오 H: NIA 공공 정보화사업 전문 엔진 (`V7.1.0-NIA`)

공공 ISP/ISMP, 전자정부 36개 프로세스 생애주기, 공식 28종 서식, 8포맷 오프라인 검사 증적, 순수 `Decimal` 대가 및 감리대가 산정, 감리 5역할 트랙 및 LAW-01 운영/SLA/공공 AI 점검을 CLI 또는 자연어로 바로 실행합니다.

```bash
# 1. NIA 공식 게시판 및 현행 법령 확인
python apex_cli.py standards discover --board 99852 --board 99860
python apex_cli.py standards status --source-id LAW-01 --as-of 2026-12-07

# 2. ISP/ISMP 방법론 분류 및 2025.12 제9판 최종검토 (20억 미만 자동 면제 차단)
python apex_cli.py public-plan classify --project ./project.json --out ./out_nia/classify.json
python apex_cli.py public-plan final-review --bundle ./isp_bundle.json --project ./project.json

# 3. 36개 전자정부 프로세스(PM.A01..PM.F03), RACI, 불변 기준선 및 변경영향 STALE 전파
python apex_cli.py public-lifecycle select --project-type SI_BUILD --out ./out_nia/processes.json
python apex_cli.py public-lifecycle raci --project-type SI_BUILD --out ./out_nia/raci.json
python apex_cli.py public-lifecycle freeze --plan ./out_nia/processes.json --baseline-id BL-2026-01 --approver "PM_승인자"

# 4. 공식 28종 서식 렌더링(PII 마스킹 + 서명 위조 차단) 및 8포맷 오프라인 검사 증적
python apex_cli.py public-form list
python apex_cli.py public-form render --form-id FORM-2018-14 --data ./form_data.json --out-dir ./out_nia/forms --formats docx,hwpx,xlsx
python apex_cli.py public-audit inspect --rfp ./rfp_criteria.json --candidates ./out_nia/forms/FORM-2018-14.hwpx

# 5. 순수 Decimal FP/MM/HW, 감리대가 및 NIA 공식 XLSX Excel COM 오라클 대사
python apex_cli.py public-cost audit-fee --project-cost 1500000000 --audit-type THREE_STAGE --ratebook-version 2026.1
python apex_cli.py public-cost compare-xlsx --workbook ./audit_calc_2026.1.xlsx --use-excel-com

# 6. LAW-01 운영/SLA(실측 미입력 시 BASELINE_ONLY), 공공 AI, N13 시각화 및 NI01..NI48 게이트
python apex_cli.py public-ops playbook --system ./system.json --sla-contract ./sla.json
python apex_cli.py public-ops ai-check --spec ./ai_spec.json
python apex_cli.py public-ops visualize --bundle ./nia_bundle.json --profiles D73 D90 --out-dir ./out_nia/visuals
python apex_cli.py public-gate acceptance --out ./out_nia/nia_acceptance.json
python apex_cli.py public-gate verify --run-dir ./out_nia --out ./out_nia/gate_verify.json
```

---

## 4단계: 완성된 결과물 확인 & 추가 수정 요청하기 (5분 체크리스트)

1. **파워포인트, 워드, 한글, 엑셀 직접 열어보기**: 슬라이드 글자 및 차트가 직접 수정되는지, `.docx`/`.hwpx`가 깨짐 없이 열리는지, 엑셀 수식이 정적 AST 및 재계산 검증(`#DIV/0!`, `#REF!` 0건)을 통과했는지 확인하세요.
2. **`[제안사 확인 필요]` 및 `PLAN_BASELINE_ONLY` 분리 확인하기**: `08_vendor_required_evidence.md`/`.docx`의 미확인 증빙을 보완하고, PM 기준선 문서에 허위 SPI/CPI나 `[PASS]`가 없는지 확인하세요.
3. **요구사항과 배점 추적표 및 사전질의서 확인하기**: `06_requirement_traceability_matrix.xlsx`, `07_evaluation_mapping_table.xlsx`, `11_prebid_inquiry_sheet.xlsx`를 RFP 원문과 대조하세요.
4. **오프라인 `.html` 파일 테스트하기**: 인터넷이 꺼진 상태에서도 `04_offline_motion_deck.html` 또는 `pm_dashboard.html`이 정상 동작하는지 확인하세요.
5. **원본 템플릿과 사내 KB 보호 확인하기**: 회사 원본 `.pptx`가 변경되지 않았는지, `PROPOSAL_KNOWLEDGE_BASE/`가 Git 추적 대상에서 제외되어 있는지 확인하세요.

---

## 5단계: 자주 묻는 질문 (FAQ)

**Q1. 파이썬(Python)이나 개발 지식이 전혀 없어도 쓸 수 있나요?**
- **네, 가능합니다.** 한 번만 설치해 두시면 Claude Code, Codex, Antigravity, Gemini CLI, Cursor 같은 AI 채팅창에 1문장 한국어 프롬프트만 입력해 다중 RFP 제안서, 공식 `.docx`/`.hwpx`, 3트랙 PM 산출물까지 생성하실 수 있습니다.

**Q2. 유료 API 키(OpenAI / Gemini)가 꼭 있어야 하나요?**
- **아니요.** 다중 파일 RFP 분석, 12종 제안 산출물 패키지, 공식 `.docx`/`.hwpx` 생성, 144프로파일 Visual DNA 페어링, 3트랙 PM 산출물, 무매크로 M365 임베드, D3 `7.9.2` 오프라인 HTML 생성, NIA 7대 엔진, 58개 스위트(`904`개 테스트) 전체 검증까지 유료 API 키 없이 100% 오프라인으로 동작합니다.

**Q3. 사내 실적, 인력 경력서, 단가표가 GitHub 공개 저장소로 유출될 위험은 없나요?**
- **없습니다.** `PROPOSAL_KNOWLEDGE_BASE/`는 `.gitignore`에 기본 차단되어 있으며 `kb-audit`와 V7.0.0 `G10`이 모든 최종 파일을 기록한 뒤 **OOXML ZIP 내부 XML 파트(`.pptx`/`.docx`/`.hwpx`/`.xlsx`)까지** 개인정보와 단가표 유출을 자동 검사합니다.

**Q4. AI가 가짜 실적, 임의 배점, 가짜 공정 진척률을 지어내지는 않나요?**
- **지어내지 못하도록 차단됩니다.** 배점이 없으면 `UNSPECIFIED_IN_RFP`로 고정하고, 미확인 제안사 증빙은 `[제안사 확인 필요]`로 분리하며, 레드팀은 `CRITICAL`뿐 아니라 `HIGH` 결함도 차단합니다. PM 산출물은 기본 `PLAN_BASELINE_ONLY` 모드(`ev=0.0`, `ac=0.0`)와 미수행 점검 `[PENDING_AUDIT]`를 강제합니다.

**Q5. 라이브 오피스 인터랙티브 파일에 악성 매크로(VBA)나 외부 접속 코드가 들어가나요?**
- **전혀 들어가지 않습니다.** `--interactive-office`는 M365 `we:webextension`(`fa000000210`) + 고해상도 PNG 폴백 방식을 사용하여 `vbaProject.bin` 0건, `<iframe>` 0건, 외부 URL 0건으로 동작합니다. (LTSC 매크로 도구체인 연동용 `pphtml-job.json` / `xlhtml-job.json`은 별도 외부 환경에서 사용자가 명시적으로 실행할 때만 사용합니다.)

**Q6. 맥(Mac)이나 리눅스에서도 사용할 수 있나요?**
- **네.** 다중 파일 RFP 제안서, 순수 파이썬 `.docx`/`.hwpx` 생성 및 왕복 검증, 72프로파일 Visual DNA 검증, 3트랙 PM 엑셀(정적 수식 AST 포함)/PPTX/HTML 생성, LibreOffice PDF 변환, Playwright 브라우저 QA 모두 Windows, macOS, Linux에서 동일하게 동작합니다. 내 PC의 준비 상태는 `python apex_cli.py doctor`로 바로 확인할 수 있습니다.

---

<a id="부록-개발자-및-고급-사용자-참고서"></a>

## 부록: 개발자 및 고급 사용자 참고서

<details>
<summary><b>1) <code>apex_cli.py</code> 전체 29개 하위 명령어 레퍼런스 (기존 21개 + NIA 8개, 펼쳐보기)</b></summary>

| 명령어 | 실행 예시 | 설명 |
|---|---|---|
| `doctor` | `python apex_cli.py doctor` | Python, 13개 핵심 패키지, 벤더 JS, Pretendard, LibreOffice, Playwright Chromium, Windows COM 환경 진단 |
| `proposal` | `python apex_cli.py proposal run --rfp a.pdf --rfp b.hwpx --out out_prop --render-qa --interactive-office`<br>`python apex_cli.py proposal gate out_prop --rfp b.hwpx`<br>`python apex_cli.py proposal kb-init PROPOSAL_KNOWLEDGE_BASE`<br>`python apex_cli.py proposal kb-audit PROPOSAL_KNOWLEDGE_BASE` | 다중 파일 RFP-to-Proposal 통합 패키지(`.docx`/`.hwpx`, 9아키타입 PPTX, D3 v7.9.2 HTML, 1:1 스크립트, 사전질의서, PM 부록, 레드팀 및 `B1`~`B10` + `G1`~`G10`) |
| `profiles` | `python apex_cli.py profiles categories`<br>`python apex_cli.py profiles list --category CAT-02`<br>`python apex_cli.py profiles recommend public_cloud --top-k 5`<br>`python apex_cli.py profiles pair-for-proposal public_cloud`<br>`python apex_cli.py profiles validate`<br>`python apex_cli.py profiles showcase --out-dir out_prof`<br>`python apex_cli.py profiles export-design-md D11 --output DESIGN.md` | 12카테고리 72프로파일 Visual DNA(`design-profiles-catalog.json`, 8쌍 WCAG AA + CVD `Delta-E >= 15.0`) 조회, 페어링, 쇼케이스 및 검증 |
| `pm` | `python apex_cli.py pm catalog`<br>`python apex_cli.py pm run --type SI_BUILD --out out_si --rfp rfp.hwpx --excel-recalc --render-qa`<br>`python apex_cli.py pm run --type ISP_ISMP --out out_isp`<br>`python apex_cli.py pm run --type MAINTENANCE_ITO --out out_ito`<br>`python apex_cli.py pm validate out_si` | 3트랙 기준선 안전 및 실적 추적 PM 산출물(정적 AST + Excel COM, `.docx`/`.hwpx`, PPTX, HTML 및 `PM1`~`PM8`) |
| `doc` | `python apex_cli.py doc build --demo --out-dir out_doc --stem report --formats md,docx,hwpx`<br>`python apex_cli.py doc validate-hwpx out_doc/report.hwpx`<br>`python apex_cli.py doc validate-docx out_doc/report.docx` | 순수 파이썬 KS X 6101 `.hwpx`(`apex58_hancom` 왕복 검증), 제출용 `.docx`, LibreOffice `.pdf` 및 `apply_content_envelope` |
| `visual` | `python apex_cli.py visual compose-pptx specs.json --out-pptx out.pptx`<br>`python apex_cli.py visual audit-pptx out.pptx --out-dir qa_out`<br>`python apex_cli.py visual build-html payload.json --out-html out.html --mode proposal`<br>`python apex_cli.py visual verify-html out.html --out-dir vp_out` | 9대 아키타입 PPTX(`13`종 `chrome_style`, `--template` 잠금), D3 `7.9.2` HTML 및 LibreOffice/Playwright QA |
| `live-office` | `python apex_cli.py live-office showcase-widgets --out-dir out_live`<br>`python apex_cli.py live-office embed-pptx --spec deck.json --out-pptx out.pptx`<br>`python apex_cli.py live-office embed-xlsx --base-xlsx model.xlsx --widget-html w.html --out-xlsx out.xlsx`<br>`python apex_cli.py live-office validate --path out.pptx`<br>`python apex_cli.py live-office emit-ltsc-job --slides-dir html --out-dir ltsc --mode pphtml` | 옵트인 무매크로 M365 `we:webextension`(`fa000000210`) 임베드, 3D 스택 및 GoalSeek 위젯, LTSC 매니페스트 |
| `selftest` | `python apex_cli.py selftest --out .verify/selftest` | **58**개 모듈 / **904**개 전수 회귀 테스트 실행 |
| `accept` | `python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json` | **237 / 237** V7.0.0 수용 원장 SHA-256 검증 (`apex-v7-acceptance-register-v1`) |
| `runtime-v6` | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa`<br>`python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | D3 v7.9.2 + Three.js r187 오프라인 HTML 빌드 및 3뷰포트 `file://` QA |
| `prepare` | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | 사전 점검 및 인포그래픽 작업지시서 생성 |
| `build` | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | 슬라이드별 레이아웃 후보군 생성 |
| `select` | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | 최적 후보를 선정해 최종 `.pptx` 조립 |
| `audit` | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | PPTX, HTML, 원문 간 정합성 감사 |
| `orchestrate` | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com --offline`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM / 퍼징 시험 / 이그레스 차단 점검 / 해시 감사 원장 검증 |
| `live-e2e` | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | 전체 골든 E2E 파이프라인 실행 |
| `forensic` / `runtime` / `release` / `motion` / `critic` | `python apex_cli.py forensic rfp.pdf --out out_f`<br>`python apex_cli.py motion --out out_m`<br>`python apex_cli.py critic --pptx out.pptx` | V7.1 RFP 포렌식, 런타임 어댑터, 릴리스 보안 게이트, M01~M32 모션 및 렌더 비평 (`apex88`~`apex95`) |
| `standards` | `python apex_cli.py standards discover --board 99852 --board 99860`<br>`python apex_cli.py standards status --source-id LAW-01 --as-of 2026-12-07` | NIA 표준 게시판 탐색/동기화, 로컬 PDF OCR 복원 및 법령 현행성 검증 (`apex96`) |
| `public-plan` | `python apex_cli.py public-plan classify --project proj.json`<br>`python apex_cli.py public-plan final-review --bundle b.json` | `ISP-01`~`17`, `ISMP-01`~`20`, `ISP-R01`~`12` 검토 및 20억 미만 자동면제 차단 (`apex97`) |
| `public-lifecycle` | `python apex_cli.py public-lifecycle select --project-type SI_BUILD`<br>`python apex_cli.py public-lifecycle freeze --plan p.json --baseline-id BL-1` | `PM.A01`~`PM.F03` 36개 프로세스, RACI, 불변 기준선 및 `STALE` 변경 전파 (`apex98`) |
| `public-form` | `python apex_cli.py public-form list`<br>`python apex_cli.py public-form render --form-id FORM-2018-14 --data d.json --out-dir out_f` | 공식 28종 서식 + 52종 첨부 생성, PII 마스킹 및 서명 위조 차단 (`apex99`) |
| `public-audit` | `python apex_cli.py public-audit inspect --rfp rfp.json --candidates a.hwpx`<br>`python apex_cli.py public-audit audit --artifacts a.json --role-track VENDOR_PREP` | 8포맷 오프라인 검사 증적, 감리 5역할 트랙 및 `STALE` 재시험 (`apex100`/`102`) |
| `public-cost` | `python apex_cli.py public-cost audit-fee --project-cost 1500000000 --ratebook-version 2026.1`<br>`python apex_cli.py public-cost compare-xlsx --workbook calc.xlsx --use-excel-com` | 순수 `Decimal` 대가산정, 6대 버킷 분리 및 NIA 감리대가 XLSX COM 대사 (`apex101`) |
| `public-ops` | `python apex_cli.py public-ops playbook --system sys.json --sla-contract sla.json`<br>`python apex_cli.py public-ops visualize --bundle b.json --out-dir out_vis` | `LAW-01` 운영/SOP/SLA(`BASELINE_ONLY`), 공공 AI 및 N13 `D73`~`D138` 시각화 (`apex102`) |
| `public-gate` | `python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json`<br>`python apex_cli.py public-gate verify --run-dir runs/nia --out .verify/nia_gate.json` | **333 / 333** NIA 수용 원장 및 `NI01`~`NI48` Fail-Closed 게이트 (`apex64`/`102`) |

</details>

<details>
<summary><b>2) 품질 게이트 전체 요약: G1~G10, Bid Gates B1~B10, PM Gates PM1~PM8 (펼쳐보기)</b></summary>

### 코어 교차 게이트 (`G1`~`G10`, V7.0.0 Fail-Closed 강화 포함)
- **G1**: 소스 및 ZIP 무결성, 잠금 템플릿 마스터/로고 보존, 양방향 요구사항 추적 100%
- **G2**: 원문 추적성(`SRC-ID`, SHA-256) 및 가운뎃점 0건 텍스트 무결성
- **G3**: PPTX 네이티브 편집성, Excel 워크북 차트 정합성 및 평가항목 실배점 무결성
- **G4**: RFP 수치 앵커 교차 대조, 한국어 카피라이팅 품질 및 1:1 슬라이드 동기화 발표 스크립트
- **G5**: Pretendard OOXML 폰트 바인딩(`a:latin`/`a:ea`/`a:cs`), 잘림/겹침 및 8쌍 WCAG 대비 검증
- **G6**: 60종 레이아웃 다양성(`PASS_ZERO_SIMILARITY`), 9대 아키타입 PPTX 구조 및 정량 Visual DNA 다양성
- **G7**: 실생성 이미지 출처(`model`, SHA-256) 및 `external_refs_audit` Fail-Closed 검증(`korean-law-node` 분리)
- **G8**: 배경/전경 레이어 분리 및 D3 v7.9.2 오프라인 HTML 외부 링크 0건(`connect-src 'none'`)
- **G9**: 구도 안전영역 및 독립 레드팀 검토(`CRITICAL > 0`뿐 아니라 **`HIGH > 0`도 차단**)
- **G10**: 보안/SBOM, `file://` 3뷰포트 QA, Vision Critic 및 **기록 완료 후 OOXML ZIP 내부 포함 유출 스캔 후 SHA-256 결속**

### V7.0.0 입찰 제안 게이트 (`B1`~`B10`)
- **B1**: 다중 파일 및 `.docx` RFP 전수 파싱(`analyze_rfp_bundle`, 스캔 PDF 경고, 22종 이상 접두어, 요약/상세 대사)
- **B2**: 전 요구사항 10항목 대응 청사진 및 동어반복(`detect_rfp_parrot`) 차단
- **B3**: 엄격 평가표 경계 차단, 병합 계층 복원, `is_subtotal` 제외 및 원점수/환산 대사(`UNSPECIFIED_IN_RFP`)
- **B4**: RFP 지정 목차 최우선, 분량/발표시간 제한(`max_pages`, `max_presentation_minutes`) 준수 및 산출물 역할 분리
- **B5**: 한국어 전문 카피라이팅 및 신규 한국어 가운뎃점 0건
- **B6**: Zero-Fabrication (`[제안사 확인 필요]`) 7대 영역 분리 및 5포맷 KB 보안/BM25 통과
- **B7**: 12카테고리 72프로파일 Visual DNA WCAG AA(`on_accent`/`on_highlight`/`accent`) 및 CVD 페어링
- **B8**: 전체 산출물 일관성, 독립 레드팀(`CRITICAL=0`, `HIGH=0`) 및 정직한 `render_qa.status` 보고
- **B9**: 공식 `.docx`/`.hwpx` 왕복 검증(`apex58_hancom.extract`), 1:1 스크립트 정합성 및 `11_prebid_inquiry_sheet` 검증
- **B10**: `12_pm_plan_annex/`(`PLAN_BASELINE_ONLY`), 정적 Excel 수식 AST 검사 및 선택적 `apex87` 무매크로 M365 검증
- **판정 상태**: `SUBMISSION_READY` | `DRAFT_PENDING_VENDOR_EVIDENCE` | `BLOCKED`

### V7.0.0 사업관리(PM) 게이트 (`PM1`~`PM8`)
- **PM1**: 사업유형(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`)별 필수 산출물 완결성(심화 워크북 및 `.docx`/`.hwpx` 포함)
- **PM2**: WBS 선후행 DAG 비순환(Cycle 0건) 및 주공정(Critical Path) 산출
- **PM3**: 정적 Excel 수식 AST 감사(`_EXCEL_FUNC_WHITELIST`, 범위/0나눗셈 차단) 및 `--excel-recalc` 오류 셀 0건
- **PM4**: RAID 완화/검증 연결 및 변경요청(CR/CCB/CAB) 추적
- **PM5**: RFP 요구사항 및 SLA 지표의 RTM/WBS/평가표 양방향 추적성
- **PM6**: `PLAN_BASELINE_ONLY` 허위 SPI/CPI/진척률 0건 + 미수행 감리 `[PENDING_AUDIT]` 강제(하드코딩 `[PASS]` 차단) + `[제안사 확인 필요]`
- **PM7**: 신규 한국어 텍스트 가운뎃점 0건 및 UTF-8 무BOM, LF 개행 준수
- **PM8**: 편집형 Pretendard `pm_report_deck.pptx`, `.xlsx`(선택적 무매크로 `_interactive.xlsx` 포함), 외부링크 0건 `pm_dashboard.html` 구조 검증
- **판정 상태**: `DELIVERY_READY` | `DRAFT_PENDING_VENDOR_CONFIRMATION` | `BLOCKED`

</details>

<details>
<summary><b>3) 트러블슈팅 및 멀티 LLM 호스트 설정 파일 위치 (펼쳐보기)</b></summary>

- **환경 사전 진단**: `python apex_cli.py doctor` 실행
- **Windows 체크아웃 시 SHA-256 불일치**: `git add --renormalize .` 후 `python ci/check_source.py --require-original` 실행 (`* text=auto eol=lf` 적용)
- **PDF 표 추출 및 엑셀 수식 생성**: `requirements.txt`의 `PyMuPDF>=1.24,<2.0`, `openpyxl>=3.1.2,<4.0`, `python-docx`, `defusedxml` 준수 및 `pip check` 통과
- **호스트 연동 파일**: Antigravity (`~/.agents/skills/`), Claude Code ([CLAUDE.md](../CLAUDE.md)), Codex ([AGENTS.md](../AGENTS.md), [.codex-plugin/plugin.json](../.codex-plugin/plugin.json)), Gemini CLI ([GEMINI.md](../GEMINI.md)), Cursor ([.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc)), Windsurf ([.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md))

</details>

---

### 관련 문서
- [한국어 README](../README.ko.md) | [English README](../README.md) | [English User Guide](USER_GUIDE.md) | [설치 안내](INSTALL.md)
- [V7.0.0 계약서](../skills/consulting-ppt-master/references/v70-contract.md) | [공식 V7.0.0 감사 리포트](../skills/consulting-ppt-master/references/v70-official-release-audit.md) | [외부 참조 레지스터](../skills/consulting-ppt-master/references/external-reference-register.md) | [멀티 호스트 연동 요약](../adapters/README.md)
