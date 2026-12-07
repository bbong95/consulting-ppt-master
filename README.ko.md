# Consulting PPT Master V7.0.0 + V7.1.0-NIA (Sovereign Proposal, PM, Public IT & Visual Studio)

> **공개 개발 프리뷰 — 2026년 12월.** main 매니페스트는 7.0.0이며 NIA 개발 후보 코드가 포함되어 있습니다. 개인용 7.1.1 패키지와 동일하지 않으며 전체 인증 완료 상태가 아닙니다. [안정화 PR](https://github.com/bbong95/consulting-ppt-master/pull/3) | [실제 회귀시험](https://github.com/bbong95/consulting-ppt-master/actions/runs/47717889667): 최신 이식형 CI 59개 중 58개 통과, Windows 호스트 제한 1개, 실패 0개. [최신 CI](https://github.com/bbong95/consulting-ppt-master/actions/runs/47721696643). 안정화 PR #3은 main에 병합됐습니다. 아래 기존 배지와 기록은 과거 범위를 나타냅니다.
>
> **빠른 시작:** 저장소를 복제하고 Python 3.12 가상환경에서 `requirements.txt`를 설치한 후 `python apex_cli.py --help`, `python apex_cli.py doctor`를 실행합니다. 확장 디자인 카탈로그는 `python apex_cli.py profiles list --v71`로 조회합니다. [상세 사용법](docs/USER_GUIDE.ko.md). 실제 Office, 한컴, 글꼴 및 브라우저 검증은 환경별로 필요합니다. 공개 이슈에 실제 고객 문서를 첨부하지 마십시오.
>
> **권리:** 저장소 공개는 오픈소스 라이선스 부여와 다릅니다. 권리가 확인된 자체 코드의 라이선스는 MIT로 선택했으며, 프로젝트 전체 및 외부 자산의 권리 검토는 미완료입니다. [라이선스 및 공개 패키지 정책](docs/LICENSING.md). [보안 정책](SECURITY.md)을 확인하십시오.


[English](README.md) | **한국어** | [日本語](README.ja.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Español](README.es.md)

[![Release v7.0.0](https://img.shields.io/badge/Release-v7.0.0%20Official-0A66C2)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
[![EC v7.1.0-nia](https://img.shields.io/badge/Engineering%20Candidate-v7.1.0--nia--ec-8250DF)](skills/consulting-ppt-master/references/v71-nia-contract.md)
[![Skills 52](https://img.shields.io/badge/Skills-52%20Unified-1F883D)](#전체-52개-통합-스킬-생태계)
[![Selftest 58 Suites](https://img.shields.io/badge/Selftest-58%20Suites%20Registered-1F883D)](skills/consulting-ppt-master/scripts/apex60_selftest.py)
[![Acceptance 333 IDs](https://img.shields.io/badge/Acceptance-333%20Managed%20IDs-0A66C2)](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json)
[![Design Matrix 144 Visual DNA](https://img.shields.io/badge/Visual%20DNA-24%20Cat%20%2F%20144%20Profiles%20WCAG%20AA-6E40C9)](#24-카테고리-144-프로파일-visual-dna-매트릭스)

> **공식 릴리즈 `v7.0.0` 기반 + `v7.1.0-nia-ec` NIA 공공 정보화사업 전문 엔진 (Engineering Candidate)** — 인증된 `v7.0.0` 기준선(`plugin.json` `"7.0.0"` 고정, 기본 42개 스킬, 237개 V7.0 수용 기준, 7종 핵심 에셋)을 100% 보존하면서 **통합 52개 스킬(기본 42개 + NIA 10개)**, **58개 회귀 스위트(`apex01`~`apex102`, 904개 테스트 PASS)**, **333개 수용 기준(V7.0 237 + V7.1 48 + NIA 48 `NI01`~`NI48`)**, **24카테고리 144프로파일 Visual DNA**, **29개 통합 CLI 하위 명령(신규 NIA 8종 포함)**으로 확장했습니다.
>
> 📖 **상세 사용 가이드**: [한국어 상세 사용 가이드](docs/USER_GUIDE.ko.md) | [English User Guide](docs/USER_GUIDE.md) | [V7.1.0-NIA 계약서](skills/consulting-ppt-master/references/v71-nia-contract.md) — 5분 빠른 시작, 1문장 RFP 및 PM 프롬프트, `apex_cli.py` 전체 29개 명령어, NIA 공공 표준 엔진 사용법, `G1`~`G10` / `B1`~`B10` / `PM1`~`PM8` / `NI01`~`NI48` 게이트 및 FAQ 수록.

---

## V7.1.0-NIA 핵심 업그레이드 (`apex88`~`apex102`)

1. **NIA 공공 표준 KB 및 법령 현행성 검증 (`apex96_public_standard_kb.py`, `apex_cli.py standards`)**:
   - NIA 공식 게시판(`cbIdx=99852`, `99860`, `99953`) 예의 바른 크롤링 및 동기화, 콘텐츠 해시 기반 첨부 수집, CID 손상 PDF 페이지 PNG 렌더링 및 OCR 복원(`LOC-01`~`LOC-03` SHA-256 검증), 6단계 검증 상태 분리(`listed`, `post_opened`, `attachment_acquired`, `full_pages_parsed`, `review_approved`, `currency_verified`)와 과거 지침 및 입안예고 강제 적용 차단을 수행합니다.
2. **ISP/ISMP 방법론 및 2025.12 제9판 클라우드 우선 검토 (`apex97_isp_ismp_methodology.py`, `apex_cli.py public-plan`)**:
   - `ISP-01`~`17`(4단계), `ISMP-01`~`20`(4단계), `ISP-R01`~`12`(2025.12 제9판 일부개정 클라우드 네이티브 전환 및 DR 연계)를 체계화하며, 20억 원 미만 사업 자동 면제를 금지(`CONDITIONAL_REVIEW_REQUIRED`)합니다.
3. **공공 SW 36개 프로세스 생애주기 및 불변 기준선 변경 영향 (`apex98_public_lifecycle.py`, `apex_cli.py public-lifecycle`)**:
   - 디자인 프로파일(`D01`~`D144`)과 충돌하지 않는 `PM.A01`~`PM.F03`(`F00` 상시관리 포함) 36개 프로세스, RACI 충돌 점검, SHA-256 불변 동결 기준선(`freeze_baseline`), 변경 요청 시 WBS/산출물/검수/원가/일정 `STALE` 연쇄 전파를 지원합니다.
4. **공식 28종 서식 및 오프라인 8포맷 검사 증적 (`apex99`, `apex100`, `public-form`, `public-audit`)**:
   - `FORM-2018-01`~`28` 및 첨부 52종을 4가지 출처 모드(`CUSTOMER_LOCKED`, `OFFICIAL_NATIVE`, `RECONSTRUCTED_REFERENCE`, `INTERNAL_DRAFT`)로 관리하며, PII 자동 마스킹과 서명 위조 차단(`[서명 필요 / HUMAN_APPROVAL_REQUIRED]`), 편집형 `.docx`/`.hwpx`/`.xlsx` 생성 및 보호 레이아웃 비교를 수행합니다.
   - `apex100`은 LLM 호출 없는 오프라인 결정론적 8포맷(`.hwp`/`.hwpx`/`.pdf`/`.pptx`/`.docx`/`.xlsx`/`.xlsm`/`.txt`) 검사, 원본/캡처 SHA-256 결속, 모수 분리(`MISSING`/`NEEDS_HUMAN_REVIEW`를 `PASS`로 치환 금지), 해시 변경 시 `STALE` 재시험을 수행합니다.
5. **순수 `Decimal` 대가산정 및 감리대가 Excel 오라클 대사 (`apex101_government_cost_engine.py`, `apex_cli.py public-cost`)**:
   - 부동소수점 오차 없는 `decimal.Decimal` 연산과 법정 원 단위 절사, 6개 금액 버킷(`build_cost`, `ops_cost`, `tco`, `audit_fee`, `proposal_price`, `contract_price`) 분리, 단가표 버전 관리(`2024.5`, `2025.1`, `2026.1`), 정적 Excel AST 검사 및 실물 NIA 감리대가 XLSX(`AUD-01`~`03`) 40벡터 COM 재계산 대사(불일치 `0`건)를 입증했습니다.
6. **5역할 감리, LAW-01 운영/SLA, 공공 AI, N13 시각화 및 릴리스 게이트 (`apex102`, `public-audit`, `public-ops`, `public-gate`)**:
   - 감리 5개 역할 트랙과 인간 승인 종결(`VERIFIED_CLOSED`), LAW-01 안정성/SOP/DR 플레이북(실측 미입력 시 `BASELINE_ONLY`), 공공 AI(`REG-12`/`AI-02` vs `DRAFT_NOT_ENFORCED`), N13 `D73`~`D138` PPTX/HTML 바인딩, `NI01`~`NI48` Fail-Closed 검증을 제공합니다.
7. **V7.1 코어 포렌식, 보안 게이트, 144종 Visual DNA, M01~M32 모션, Excel AST (`apex88`~`apex95`)**:
   - `forensic`, `runtime`, `release`, `motion`, `critic` 명령과 24카테고리 144프로파일 Visual DNA(`design-profiles-catalog-v71.json`)를 통합했습니다.

---

## V7.0.0 핵심 업그레이드 (보존된 공식 인증 기준선)

1. **다중 파일 RFP-to-Proposal 통합 엔진 (`apex80`, `apex81`, `apex82`)**:
   - **다중 파일 및 `.docx` RFP 번들 (`analyze_rfp_bundle`)**: `.pdf`, `.hwp`, `.hwpx`, `.docx`, `.xlsx`, `.md`, `.txt`를 통합 파싱하고 PDF 연속 표를 병합하며, 스캔 PDF 탐지(`ocr_required` 경고) 및 문서 간 충돌(`cross_doc_conflicts`)을 검출합니다.
   - **22종 이상 전자정부 접두어, 평가표 계층 대사 및 분량/시간 제한 (`P0-1`~`P0-3`)**: `CNR`/`ACR`/`PSR` 등 22종 이상 접두어와 요약표/상세표 대사(`requirement_reconciliation`), 선택 문구(`mandatory=False`) 분기를 지원합니다. 평가표 경계를 엄격 차단해 병합 부모/자식 계층과 `is_subtotal`, 원점수/환산점수를 대사하며 분량 및 발표시간(`max_pages`, `max_presentation_minutes`, `max_qa_minutes`) 초과를 차단합니다.
   - **발주기관 사전질의서 및 5포맷 바이너리 KB**: `11_prebid_inquiry_sheet.{xlsx,md,json}`을 자동 생성하고, `.pdf`, `.hwp`/`.hwpx`, `.docx`, `.xlsx`/`.xlsm`, `.pptx` 실본문과 `.meta.json`을 한국어 IT 동의어 확장 BM25 및 `korean-law-node` 법령 검증 훅(`attach_law_verification`)과 함께 검색합니다.
   - **1:1 슬라이드 동기화 스크립트, PM 부록 및 Fail-Closed 게이트 (`B1`~`B10` + `G1`~`G10`)**: `05_presenter_script`를 `03_bid_presentation.pptx` 전 장표와 1:1 동기화하고 `12_pm_plan_annex/`(`PLAN_BASELINE_ONLY`)를 연계하며, 레드팀 `CRITICAL`과 `HIGH` 모두 차단(`G9`), `G4` 수치 앵커 대조, `.pptx`/`.docx`/`.hwpx`/`.xlsx` OOXML ZIP 내부 포함 기록 후 유출 스캔(`G10`) 및 SHA-256 결속을 수행합니다.
2. **12카테고리 / 72프로파일 True Visual DNA (`apex83_design_profiles.py`)**:
   - `design-profiles-catalog.json`(`apex-design-profiles-v70`)은 `72`개 프로파일(`CAT-01`~`CAT-12`, `D01`~`D72`) 전수에 `visual_dna`(`72`개 고유 배경색, `67`개 고유 강조색, `13`종 `chrome_style` 기하 구조, `8`종 `grid_system`, `6`종 `grid_columns`, `14`종 `elevation`, `13`종 Pretendard 서체 페어링, 중복 `0`건)를 부여합니다.
   - 프로파일당 **8쌍 WCAG 2.1 AA 4.5:1 이상**(`accent_on_bg`, `accent_on_surface`, `on_accent`, `on_highlight` 포함) 및 **CVD 색각이상 분리(`Delta-E >= 15.0`)**를 전수 통과(`0` 실패)하고 72프로파일 인터랙티브 HTML/PPTX 쇼케이스를 제공합니다.
3. **공식 문서(`.docx` / KS X 6101 `.hwpx` / PDF) 발행 엔진 (`apex85_formal_doc_engine.py`, `formal-document-publisher`)**:
   - 순수 파이썬 **KS X 6101 OWPML `.hwpx`**(`apex58_hancom.extract` 왕복 검증)와 제출용 **`.docx`**(Pretendard 4슬롯 바인딩, WCAG 안전 강조색 표, `PAGE`/`NUMPAGES` 바닥글), LibreOffice **`.pdf`** 정직 상태 반환(`RENDERED` / `LIBREOFFICE_UNAVAILABLE` / `RENDER_FAILED`), LLM **`apply_content_envelope`** 슬롯 병합(가운뎃점 0건 및 `[제안사 확인 필요]` 강제)을 제공합니다.
4. **9대 아키타입 시각 렌더링 브리지 (`apex86_visual_bridge.py`, `visual-render-bridge`)**:
   - 9종 네이티브 PPTX 아키타입과 `13`종 `chrome_style` 기하 구조를 자동 페이지네이션(문구 잘림 0건)과 고객 템플릿 잠금(`--template`)으로 렌더링합니다.
   - 벤더 내장 **D3 `7.9.2`** 오프라인 HTML(`connect-src 'none'`)에 슬라이드별 동적 `palette`/`visual_dna` CSS 변수와 9종 아키타입별 모션 안무(`motion-*`)를 적용하며, LibreOffice PDF 실렌더와 Playwright 3뷰포트(`1440x900`, `1024x768`, `390x844`)를 검증합니다(`--render-qa` 미실행 시 `render_qa.status = "UNVERIFIED"` 정직 보고).
5. **3트랙 기준선 안전 PM 산출물 및 정적 Excel 수식 AST (`apex84_pm_deliverables.py`)**:
   - `PLAN_BASELINE_ONLY`(기본: `ev=0.0`, `ac=0.0`, `spi="BASELINE_ONLY [실적 입력 필요]"`, 미수행 감리 `[PENDING_AUDIT]` 강제 및 하드코딩 `[PASS]` 차단)와 `EXECUTION_TRACKING`(`--actuals` 필수)을 엄격 분리합니다.
   - `SI_BUILD`(ICD/ERD, 이관/컷오버 런북, 월별 MM), `ISP_ISMP`(SW FP + 5년 TCO/ROI), `MAINTENANCE_ITO`(EOSL/용량, MTBF/MTTR) 심화 `.docx`/`.hwpx`/수식 `.xlsx`를 생성하고 정적 Excel 수식 AST 감사(`_EXCEL_FUNC_WHITELIST`, 범위 초과 셀 차단, `/0` 및 미보호 분모 차단)와 `--excel-recalc`(Excel COM / LibreOffice)로 검증합니다.
6. **옵트인 무매크로 라이브 오피스 인터랙티브 임베드 (`apex87_live_office_embed.py`, `live-office-interactive-embed`)**:
   - `--interactive-office` 선택 시 `.pptx`와 `.xlsx`에 M365 `we:webextension`(`fa000000210`, `sdxcatalog`) + `mc:AlternateContent` + 고해상도 PNG `mc:Fallback`을 임베드합니다(`vbaProject.bin` 0건, `<iframe>` 0건, 외부 URL 0건, Excel `+ > 8000`자 청크 가드, `defusedxml` 검증).
   - 3D 원근 스택 및 What-If GoalSeek 위젯, Shadow DOM 독립 HTML 덱, LTSC 외부 옵트인 매니페스트(`MACRO_OPT_IN_EXTERNAL_ONLY`)를 지원하며 `Krocean/PPHTML-BD`, `Krocean/XLHTML-BD`, `Krocean/ppt-html-examples`의 MIT 출처를 [external-reference-register.md](skills/consulting-ppt-master/references/external-reference-register.md)에 명확히 관리합니다.
7. **통합 16개 하위 명령어 CLI 및 환경 진단 (`apex_cli.py doctor`)**:
   - `doc`, `visual`, `live-office`, `doctor` 명령어를 추가해 Python, 필수 패키지, 벤더 JS, Pretendard, LibreOffice, Playwright Chromium, Windows Office/한컴 COM 준비 상태를 한 번에 진단합니다.

---

## 아키텍처 및 엔드투엔드 파이프라인

```mermaid
flowchart LR
    A["다중 파일 RFP 번들 (.pdf/.hwpx/.docx/.xlsx) + 5포맷 KB"] --> B["RFP 포렌식/사전질의서 (apex80/81/88) + NIA 표준 KB (apex96)"]
    B --> C["24카테고리 144프로파일 Visual DNA (apex83/91) 및 52개 스킬"]
    C --> D["9아키타입 PPTX + M01~M32 모션 (apex86/90/92) + 공식 .docx/.hwpx (apex85/99)"]
    D --> E["제안서/스크립트 (apex82) + 3트랙 PM / 36프로세스 생애주기 (apex84/97/98)"]
    E --> F["무매크로 M365 임베드 (apex87) + 순수 Decimal 대가산정 오라클 (apex101)"]
    E --> G["Fail-Closed 게이트: G1-G10 + B1-B10 + PM1-PM8 + NI01-NI48 + OOXML ZIP 스캔"]
    F --> G
    G --> H["검증 산출물 + 333항목 수용 원장 + SBOM"]
```

---

## 공식 V7.0.0 인증 요약 (보존 기준선)

| 검증 영역 | 범위 및 실측 결과 | 증적 문서 |
|---|---|---|
| **Pillar A — 43개 스위트 전체 회귀** (`apex60_selftest.py`) | **`43 / 43` 스위트, `817 / 817` 테스트 PASS** (`0` 실패, `0` 스킵; V6.0.0 `586` + 신규 `231`: `test_apex80` 36, `test_apex81` 34, `test_apex82` 34, `test_apex83` 30, `test_apex84` 31, `test_apex85` 20, `test_apex86` 23, `test_apex87` 23) | [v70-official-selftest.json](skills/consulting-ppt-master/references/v70-official-selftest.json) |
| **Pillar B — 12카테고리 72프로파일 Visual DNA** (`apex83_design_profiles.py`) | **`12 / 12` 카테고리, `72 / 72` 프로파일**: 고유 배경 `72`, 고유 강조색 `67`, `chrome_style` `13`, `grid_system` `8`, `elevation` `14`, 서체 페어링 `13`, 중복 `0`, 8쌍 WCAG AA 실패 `0`, CVD 실패 `0`; HTML(`178,157`B) 및 13장 PPTX(`91,079`B) 쇼케이스 | [v70-design-profiles-audit.json](skills/consulting-ppt-master/references/v70-design-profiles-audit.json) |
| **Pillar C — 다중 파일 제안서 풀스택 E2E** (`apex82` / `apex85` / `apex86` / `apex87`) | **4포맷 번들**(`.pdf`+`.hwpx`+`.docx`+`.xlsx`), `34`개 요구사항/`11`개 접두어, 평가항목 `7`건, 사전질의 `3`건, 산출물 `30`개 파일 + `12_pm_plan_annex/`(`13`파일), `01_detailed`(`42`장) 및 `03_bid`(`44`장 <-> `44`장 스크립트) `VISUAL_RENDER_VERIFIED`, D3 `7.9.2` HTML `PLAYWRIGHT_3VP_PASS`(외부요청 `0`), `.docx` `5/5`, `.hwpx` `3/3`, 인터랙티브 PPTX(`macro_free: true`), 레드팀 `critical 0 / high 0`, `failed_or_unverified_gates: []` | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar D — 3트랙 PM 풀스택 E2E** (`apex84_pm_deliverables.py`) | **`all_6_runs_passed: true`** (`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO` x `PLAN_BASELINE_ONLY` 및 `EXECUTION_TRACKING`), **실수식 엑셀 `1,478`개** (6회 모두 `EXCEL_RECALC_PASS`), `INTERACTIVE_XLSX_VALID`(`macro_free: true`), `VISUAL_RENDER_VERIFIED` PPTX, `PLAYWRIGHT_3VP_PASS` HTML(외부요청 `0`), `.docx`/`.hwpx` 100% PASS | [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar E — V6.0.0 기준선 및 `doctor` 진단** (`apex76` / `apex79` / `apex_cli.py`) | **60장 다양성** `PASS_ZERO_SIMILARITY`(`min_distance = 11`) + **골든 E2E** `FULL_LIVE_E2E_PASS` + **Doctor** `CORE_READY`(`Python 3.13.2`, Pretendard `14`종, LibreOffice `26.2.2.2`, Playwright Chromium, Windows Excel/PowerPoint/한컴 COM) + 원본 데모 PPTX 4종 무손상 | [v60-official-live-e2e.json](skills/consulting-ppt-master/references/v60-official-live-e2e.json) \| [v70-live-fullstack-e2e.json](skills/consulting-ppt-master/references/v70-live-fullstack-e2e.json) |
| **Pillar F — 237항목 수용 원장** (`apex64_acceptance.py`) | **`237 / 237` 전항목 해소** (V6.0.0 `182` + V6.1.0 `25` + V7.0.0 `30` `V70-001`~`V70-030`; `VERIFIED_SCOPE: 221`, `RESOLVED_SCREEN: 16`, `formal_release_eligible: true`, `errors: []`, 스키마 `apex-v7-acceptance-register-v1`) | [v70-acceptance-checklist.md](skills/consulting-ppt-master/references/v70-acceptance-checklist.md) \| [v70-official-release-audit.md](skills/consulting-ppt-master/references/v70-official-release-audit.md) |

### V7.1.0 + NIA 통합 검증 요약

| 검증 영역 | 범위 및 실측 결과 | 증적 문서 |
|---|---|---|
| **58개 스위트 통합 회귀** (`apex60_selftest.py`) | **`58 / 58` 스위트, `904 / 904` 테스트 PASS** (`0` 실패, `0` 스킵, `apex01`~`apex102` 전수 통과; GitHub Actions CI `40`개 모듈 자동 실행) | [apex60_selftest.py](skills/consulting-ppt-master/scripts/apex60_selftest.py) |
| **24카테고리 144프로파일 Visual DNA 아틀라스** (`apex83` / `apex91`) | **`24 / 24` 카테고리, `144 / 144` 프로파일 (`D01`~`D144`)**, `432`건 출처 바인딩, `M01`~`M32` 모션, CLI `--v71` / `--all` 아틀라스 지원 | [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json) |
| **52개 스킬, 333개 수용 ID 및 Excel COM 오라클** (`apex96`~`102`) | **`52`개 스킬**(기존 42 + NIA 10), **`333`개 수용 ID**(`NI01`~`NI48` 포함), NIA `AUD-01`~`03` 실물 XLSX 40벡터 Excel COM 대사 **불일치 `0 / 120`건(`max_abs_diff_krw = 0`)**, 게시판 `235 + 108`건 실수집 | [v71-nia-contract.md](skills/consulting-ppt-master/references/v71-nia-contract.md) \| [v71-nia-acceptance-checklist.json](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) |

---

<a id="24-카테고리-144-프로파일-visual-dna-매트릭스"></a>

## 24카테고리 / 144프로파일 Visual DNA 매트릭스 (`D01`~`D144`)

[design-profiles-catalog.json](skills/consulting-ppt-master/references/design-profiles-catalog.json)(`V7.0.0` 기본 72종 `CAT-01`~`CAT-12`)과 [design-profiles-catalog-v71.json](skills/consulting-ppt-master/references/design-profiles-catalog-v71.json)(`V7.1.0-NIA` 확장 72종 포함 전체 144종 `CAT-01`~`CAT-24`, 출처 432건 바인딩)을 `python apex_cli.py profiles categories --v71` 및 `python apex_cli.py profiles list --v71`로 바로 조회하고 페어링할 수 있습니다.

| 카테고리 ID | 주제 영역 (한국어) | 영문 주제명 | 프로파일 범위 | 개수 | 주요 활용 분야 |
|---|---|---|---|---|---|
| `CAT-01` | 핵심 컨설팅 및 임원 전략 | Core Consulting & Executive Strategy | `D01` ~ `D10` | 10 | 이사회 보고, ISP 전략, 거버넌스 (`elite-design-profiles.json` 호환) |
| `CAT-02` | 공공 부문 거브테크 및 RFP 입찰 | Public Sector, Gov-Tech & RFP Bidding | `D11` ~ `D16` | 6 | 공공 RFP 입찰, 준거성 매트릭스, 디지털 정부, 스마트시티 |
| `CAT-03` | 엔터프라이즈 클라우드 및 개발 인프라 | Enterprise Cloud, DevTools & Infrastructure | `D17` ~ `D22` | 6 | 클라우드 네이티브 아키텍처, DevOps 플랫폼, 분산 인프라 |
| `CAT-04` | 인공지능 딥테크 및 사이버네틱스 | AI, Deep-Tech & Cybernetic Systems | `D23` ~ `D28` | 6 | 파운데이션 모델, GPU 클러스터, 에이전틱 AI 워크플로우 |
| `CAT-05` | 금융 은행 핀테크 및 투자자 IR | Finance, Banking, Fintech & IR | `D29` ~ `D34` | 6 | 결제, 기관 금융, 디지털 자산, 투자자 IR |
| `CAT-06` | 에디토리얼 출판 미디어 및 연구 | Editorial, Publishing, Media & Research | `D35` ~ `D40` | 6 | 연구 보고서, 정책 브리프, 스위스 타이포그래피 그리드 |
| `CAT-07` | SaaS 프로덕트 및 워크스페이스 | SaaS, Product & Workspace Design | `D41` ~ `D46` | 6 | B2B SaaS 로드맵, 협업 워크스페이스, 텔레메트리 UI |
| `CAT-08` | 헬스케어 바이오 제약 및 생명과학 | Healthcare, Bio-Pharma & Life Sciences | `D47` ~ `D51` | 5 | 임상시험, 제약 R&D, 병원 EMR, 유전체 분석 |
| `CAT-09` | 제조 모빌리티 에너지 및 산업 | Manufacturing, Mobility, Energy & Industrial | `D52` ~ `D57` | 6 | 스마트 팩토리, 모빌리티, 항공우주, 청정에너지 ESG |
| `CAT-10` | 커머스 리테일 브랜드 및 에이전시 | Commerce, Retail, Brand & Agency | `D58` ~ `D62` | 5 | 커머스 플랫폼, 호스피탈리티, 브랜드 에이전시 |
| `CAT-11` | 데이터 시각화 BI 및 임원 대시보드 | Data Visualization, BI & Executive Dashboards | `D63` ~ `D67` | 5 | 실시간 OLAP 대시보드, BI 리포트, 관측성 운영 |
| `CAT-12` | 아트 디렉션 시그니처 및 감성 연출 | Atmospheric, Tactile & Signature Art Direction | `D68` ~ `D72` | 5 | 시그니처 표지, 다크 글래스, 촉감형 키노트 |
| `CAT-13` | 공공 ISP 및 정보화 기획 | Public ISP & Information Planning | `D73` ~ `D78` | 6 | NIA ISP/ISMP 마스터플랜, 현황 목표 설계, 클라우드 전환 로드맵 |
| `CAT-14` | 재난안전 및 업무연속성 | Disaster Safety & Business Continuity | `D79` ~ `D84` | 6 | 국가재난관리, DR 아키텍처 토폴로지, RTO/RPO 복구 훈련 |
| `CAT-15` | 사이버보안 및 개인정보 | Cybersecurity & Privacy Governance | `D85` ~ `D90` | 6 | 제로트러스트, ISMS-P 및 개인정보 보호, SOC 보안 관제 |
| `CAT-16` | 데이터 거버넌스 및 분석 | Data Governance & Analytics | `D91` ~ `D96` | 6 | 데이터 리니지, 품질 카탈로그, 공공 데이터 개방 체계 |
| `CAT-17` | 법률 정책 및 규제 | Legal, Policy & Regulatory Compliance | `D97` ~ `D102` | 6 | 전자정부 법령 감사, 조달 규정, 공공 AI 규제 준수 |
| `CAT-18` | 교육 연구 및 학술 발표 | Education, Research & Academic | `D103` ~ `D108` | 6 | 에듀테크 플랫폼, 학술 연구 과제, 방법론 아키텍처 |
| `CAT-19` | 보건의료 고령친화 및 복지 | Healthcare, Senior Care & Welfare | `D109` ~ `D114` | 6 | 공공 복지 연계망, 지역 의료, 고령친화 접근성 UI |
| `CAT-20` | 산업 에너지 및 환경 | Industrial, Energy & Environment | `D115` ~ `D120` | 6 | 스마트 그리드 텔레메트리, ESG 탄소중립, 환경 모니터링 |
| `CAT-21` | 금융 예산 및 투자 의사결정 | Finance, Budget & Investment | `D121` ~ `D126` | 6 | 공공 예산 배분, FP/MM 및 감리대가 TCO 분석, 투자 심의 |
| `CAT-22` | 제품 UX 및 서비스 혁신 | Product, UX & Service Innovation | `D127` ~ `D132` | 6 | 대국민 여정 청사진, 디지털 행정 서비스 혁신, UX 벤치마크 |
| `CAT-23` | 사업관리 운영 및 PMO | Program Management & PMO Operations | `D133` ~ `D138` | 6 | 36프로세스 전자정부 PMO 상황실, SLA/EVM 통제판, 감리 이행점검 |
| `CAT-24` | 시그니처 디자인 문화 및 스토리텔링 | Signature Design, Culture & Storytelling | `D139` ~ `D144` | 6 | 다큐멘터리 키노트, 건축 모노크롬 도면, WebGL 코스모스 |

---

## 상세 설치 가이드

### 사전 요구사항

- **Python**: `3.10`~`3.13` (GitHub Actions CI 기준 `3.12`, 25개 스위트 + `doctor` + `profiles validate` + `pm catalog` 자동 실행)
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

# 저장소 무결성, 52개 스킬, 144 Visual DNA 출처, 237/285/333 수용 원장 및 환경 진단
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py doctor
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
python apex_cli.py doctor
python apex_cli.py --help
```

### 방법 2 — 공식 릴리즈 ZIP (`v7.0.0`) 설치

1. [GitHub Releases (`v7.0.0`)](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)에서 `consulting-ppt-master-v7.0.0-official.zip`을 다운로드합니다.
2. 압축을 해제한 뒤 의존성과 무결성, 환경 진단을 확인합니다.

```bash
unzip consulting-ppt-master-v7.0.0-official.zip -d consulting-ppt-master
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
python ci/check_source.py --require-original
python apex_cli.py doctor
```

### 방법 3 — 통합 전역 멀티 LLM 스킬 설치 (`~/.agents/skills/` SSOT)

**52개 스킬**을 단일 진실 공급원(`~/.agents/skills/`)에 한 번 설치하고, 사용 중인 모든 AI 에이전트와 자동 연결합니다.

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

### 예시 1 — 다중 파일 RFP-to-Proposal 통합 패키지 (`proposal`)

```bash
# 13폴더 5포맷 사내 PROPOSAL_KNOWLEDGE_BASE 초기화 및 유출/신선도 감사 (.gitignore 보호)
python apex_cli.py proposal kb-init ./PROPOSAL_KNOWLEDGE_BASE
python apex_cli.py proposal kb-audit ./PROPOSAL_KNOWLEDGE_BASE

# 다중 파일 RFP 번들 -> 공식 .docx/.hwpx, 9아키타입 PPTX, D3 v7.9.2 HTML, 1:1 스크립트, 사전질의서, PM 부록, 인터랙티브 PPTX 및 실렌더 QA
python apex_cli.py proposal run --rfp ./notice.pdf --rfp ./rfp.hwpx --rfp ./sow.docx --rfp ./sla.xlsx --out ./out_proposal --render-qa --interactive-office
python apex_cli.py proposal gate ./out_proposal --rfp ./rfp.hwpx
```

### 예시 2 — 24카테고리 144프로파일 Visual DNA 매트릭스 (`profiles`)

```bash
python apex_cli.py profiles categories --v71
python apex_cli.py profiles list --v71
python apex_cli.py profiles list --v71 --category CAT-13
python apex_cli.py profiles recommend public_cloud --v71 --top-k 5
python apex_cli.py profiles pair-for-proposal public_cloud --v71 --rfp-title "공공 클라우드 DR 전환"
python apex_cli.py profiles validate
python apex_cli.py profiles showcase --all --out-dir ./out_atlas
python apex_cli.py profiles export-design-md D73 --v71 --output DESIGN.md
```

### 예시 3 — 3트랙 기준선 안전 및 실적 추적 PM 산출물 (`pm`)

```bash
python apex_cli.py pm catalog

# 기본 기준선 안전 모드 (PLAN_BASELINE_ONLY: 허위 SPI/CPI/진척률 0건)
python apex_cli.py pm run --type SI_BUILD --out ./out_pm_si --rfp ./rfp.hwpx --excel-recalc --render-qa --interactive-office
python apex_cli.py pm run --type ISP_ISMP --out ./out_pm_isp --excel-recalc --render-qa
python apex_cli.py pm run --type MAINTENANCE_ITO --out ./out_pm_ito --excel-recalc --render-qa

# 실적 추적 모드 (실측 JSON 필수)
python apex_cli.py pm run --type SI_BUILD --mode EXECUTION_TRACKING --actuals ./actuals.json --out ./out_pm_si_exec
python apex_cli.py pm validate ./out_pm_si
```

### 예시 4 — 공식 문서 발행, 시각 브리지, 라이브 오피스 임베드 및 진단 (`doc`, `visual`, `live-office`, `doctor`)

```bash
# 실행 환경 사전 진단
python apex_cli.py doctor

# 순수 파이썬 KS X 6101 .hwpx, 제출용 .docx 및 LibreOffice PDF
python apex_cli.py doc build --demo --out-dir ./out_doc --stem formal_report --formats md,docx,hwpx
python apex_cli.py doc validate-hwpx ./out_doc/formal_report.hwpx
python apex_cli.py doc validate-docx ./out_doc/formal_report.docx

# 9아키타입 PPTX, D3 v7.9.2 HTML 및 LibreOffice + Playwright 3뷰포트 QA
python apex_cli.py visual compose-pptx ./specs.json --out-pptx ./out_visual.pptx --deck-title "임원 보고서"
python apex_cli.py visual audit-pptx ./out_visual.pptx --out-dir ./out_visual_qa
python apex_cli.py visual build-html ./payload.json --out-html ./out_visual.html --mode proposal
python apex_cli.py visual verify-html ./out_visual.html --out-dir ./out_vp_qa

# 옵트인 무매크로 M365 WebExtension 임베드 및 LTSC 매니페스트
python apex_cli.py live-office showcase-widgets --out-dir ./out_live
python apex_cli.py live-office embed-pptx --spec ./deck_spec.json --out-pptx ./out_interactive.pptx
python apex_cli.py live-office embed-xlsx --base-xlsx ./model.xlsx --widget-html ./out_live/whatif_goalseek.html --out-xlsx ./out_interactive.xlsx
python apex_cli.py live-office validate --path ./out_interactive.pptx
python apex_cli.py live-office emit-ltsc-job --slides-dir ./html_slides --out-dir ./ltsc_out --mode pphtml
```

### 예시 5 — 소스 무결성, 수용 원장(`237`/`285`/`333`) 및 58스위트 전체 회귀 검증

```bash
# 표준 라이브러리 기반 SHA-256 원장(237 + 285 + 333) + 52개 스킬 + 72 Visual DNA + NIA 카탈로그 검증
python ci/check_source.py --require-original --require-nia-catalogs

# 237개 V7.0.0 수용 항목 전체 검증 리포트 생성
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance.json

# NIA 333개 V7.1.0-nia-ec 수용 원장 검증
python apex_cli.py public-gate acceptance --out .verify/nia_acceptance.json

# 58개 테스트 스위트(apex01..apex102, 904개 테스트) 전체 실행
python apex_cli.py selftest --out .verify/selftest
```

### 예시 6 — NIA 공공 정보화사업 전문 CLI (`standards`, `public-plan`, `public-lifecycle`, `public-form`, `public-audit`, `public-cost`, `public-ops`, `public-gate`)

```bash
python apex_cli.py standards discover --board 99852 --board 99860
python apex_cli.py public-plan classify --project ./project.json
python apex_cli.py public-lifecycle select --project-type SI_BUILD
python apex_cli.py public-form list
python apex_cli.py public-audit inspect --rfp ./rfp_criteria.json --candidates ./out/report.docx
python apex_cli.py public-cost audit-fee --project-cost 1500000000 --ratebook-version 2026.1
python apex_cli.py public-ops playbook --system ./system.json --sla-contract ./sla.json
python apex_cli.py public-gate verify --run-dir ./out_nia
```

### 예시 7 — AI 에이전트 자연어 프롬프트 활용 예시 (1문장 즉시 실행)

1. **1문장 다중 파일 RFP 입찰 제안서 패키지**:
   > *"`@consulting-ppt-master` 첨부한 RFP를 분석하여 입찰 제출용 제안서(`.docx`/`.hwpx`, 9아키타입 PPTX, D3 v7.9.2 HTML, 1:1 발표 스크립트, 사전질의서, PM 부록)와 `B1`~`B10` / `G1`~`G10` 게이트 검증을 완료해."*
2. **1문장 기준선 안전 3트랙 사업관리(PM) 산출물**:
   > *"`@project-management-deliverables` 첨부한 RFP 또는 사업 정보를 기반으로 사업유형별(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`) 기준선 안전 PM 산출물(정적 AST 검증 `.xlsx`, 제출용 `.docx`/`.hwpx`, Pretendard PPTX, 오프라인 HTML)과 `PM1`~`PM8` 게이트를 검증해."*
3. **Visual DNA 페어링 + 기업 템플릿 잠금 + 옵트인 라이브 오피스 임베드**:
   > *"잠금 처리된 `corp-template.pptx`에 `design-profile-director`(`CAT-02`/`CAT-03` Visual DNA), `visual-render-bridge`, `live-office-interactive-embed`를 적용해 WCAG AA 기반 덱과 무매크로 M365 인터랙티브 위젯을 생성하고 LibreOffice 및 Playwright QA를 완료해줘."*

---

<a id="전체-52개-통합-스킬-생태계"></a>

## 전체 52개 통합 스킬 생태계 (기존 42개 + NIA 10개)

| 분류 | 포함 스킬 (`skills/*/SKILL.md`) |
|---|---|
| **오케스트레이션 및 코어** (3) | `consulting-ppt-master`, `apex-execution-core`, `source-storyboard` |
| **RFP 제안, KB, Visual DNA, PM, 공식문서, 시각 브리지, 라이브 오피스 (V6.1~V7.0)** (7) | `rfp-proposal-engine`, `proposal-knowledge-base`, `design-profile-director`, `project-management-deliverables`, `formal-document-publisher`, `visual-render-bridge`, `live-office-interactive-embed` |
| **NIA 공공 표준, 방법론, 생애주기, 서식, 검사증적, 대가, 감리 및 준수 (V7.1-NIA)** (10) | `public-isp-methodology`, `public-ismp-methodology`, `public-project-lifecycle`, `official-form-registry`, `deliverable-orchestrator`, `inspection-evidence-engine`, `government-cost-estimator`, `regulatory-compliance-engine`, `isp-final-review-auditor`, `contract-change-impact-engine` |
| **스토리라인 및 카피라이팅** (3) | `presentation-narrative`, `apex-korean-copywriting`, `source-style-adapter` |
| **아트 디렉션 및 시각 체계** (9) | `creative-director`, `apex-art-director`, `apex-art-direction-studio`, `studio-art-direction`, `apex-composition-director`, `apex-editorial-refinement`, `design-diversity-engine`, `visual-pattern-engine`, `apex-visual-engineering` |
| **인포그래픽, 다이어그램 및 차트** (8) | `apex-infographic-first`, `apex-layered-infographic`, `apex-image-art-director`, `architecture-visualizer`, `chart-craft-director`, `data-storytelling`, `diagram-design`, `native-vector-engine` |
| **모션, 웹 런타임 및 듀얼 렌더** (6) | `apex-data-motion`, `apex-semantic-director`, `apex-lucian-uxui`, `dual-render-studio`, `motion-engine`, `semantic-motion-director` |
| **프로덕션 및 릴리즈 품질 게이트** (6) | `pptx-production`, `pptx-quality-audit`, `visual-qa-engine`, `apex-regression-certification`, `apex-release-audit`, `studio-release-gate` |

*(총 `52`개 스킬이 `skills/` 하위에 정식 탑재되어 있습니다.)*

---

## 핵심 V6.0.0~V7.1.0-NIA 엔진 모듈 (`skills/consulting-ppt-master/scripts/`)

| 모듈 | 주요 역할 |
|---|---|
| `apex74_workbook_binding.py` | RC16 Excel 워크북/차트 실데이터 바인딩, Pretendard OOXML 폰트 주입, `chart1.xml` 정합성 보장 |
| `apex75_consulting_intel.py` | 원문 정밀 분석(RFP, PDF, XLSX, HWP/HWPX) 및 한컴오피스 2024 연동 검증 |
| `apex76_layout_diversity.py` | 제약 기반 레이아웃 솔버, 겹침/잘림 자율 복구 및 60장 유사도 제로 감사 |
| `apex77_runtime_v6.py` | 독립 `file://` HTML 런타임 컴파일러 및 Playwright 3종 뷰포트 QA (D3 `7.9.2`, Three.js `0.187.0`, Lucian UI) |
| `apex78_office_typo.py` | Pretendard 14종 웨이트 타이포그래피 메트릭 엔진 및 Windows PowerPoint/Excel 16.0 COM 자동화 |
| `apex79_live_ai_orchestrator.py` | DAG 오케스트레이터, 교차 제공자 Vision Critic, CycloneDX 1.5 SBOM, 퍼징, 이그레스 정책 및 해시 체인 감사 원장 |
| `apex80_rfp_proposal_intel.py` | 다중 파일 및 `.docx` RFP 번들 파서, 스캔 PDF 경고, 22종 이상 접두어(`CNR`/`ACR`/`PSR` 등), 평가표 계층 대사, 분량/시간 가드 및 사전질의서 `.xlsx` |
| `apex81_proposal_kb_builder.py` | 13폴더 `PROPOSAL_KNOWLEDGE_BASE/`, 5포맷 바이너리 추출 + `.meta.json`, 한국어 IT 동의어 BM25, `korean-law-node` 법령 검증 훅 및 `scan_public_repo_leak` |
| `apex82_proposal_deliverables_gate.py` | 제안 통합 오케스트레이터: `--content-json`, 1:1 발표 스크립트, `11_prebid_inquiry_sheet`, `12_pm_plan_annex/`, `--render-qa`, `--interactive-office`, 레드팀 `HIGH` 차단, 기록 후 OOXML ZIP 유출 스캔 및 `B1`~`B10` + `G1`~`G10` |
| `apex83_design_profiles.py` | 12카테고리 72프로파일 True Visual DNA (`design-profiles-catalog.json`), 8쌍 WCAG AA + CVD `Delta-E >= 15.0`, 정량 다양성 게이트 및 HTML/PPTX 쇼케이스 |
| `apex84_pm_deliverables.py` | 3트랙 PM 엔진(`SI_BUILD`, `ISP_ISMP`, `MAINTENANCE_ITO`): `PLAN_BASELINE_ONLY` vs `EXECUTION_TRACKING`, `[PENDING_AUDIT]`, `.docx`/`.hwpx`/수식 `.xlsx`, 정적 Excel AST 감사 및 `PM1`~`PM8` |
| `apex85_formal_doc_engine.py` | 공식 문서 발행기: 순수 파이썬 KS X 6101 `.hwpx` (`apex58_hancom` 왕복 검증), 제출용 `.docx`, 정직 상태 LibreOffice `.pdf` 및 `apply_content_envelope` |
| `apex86_visual_bridge.py` | 9대 아키타입 PPTX(`13`종 `chrome_style`, 자동 페이지 분할, `--template` 잠금), D3 `7.9.2` HTML(슬라이드별 동적 테마 및 9종 모션 안무) 및 LibreOffice/Playwright QA |
| `apex87_live_office_embed.py` | 옵트인 무매크로 M365 `we:webextension`(`fa000000210`) + `mc:AlternateContent` + PNG 폴백 `.pptx`/`.xlsx`, 3D 스택 및 GoalSeek 위젯, LTSC 매니페스트 (`Krocean/*` MIT 출처 준수) |
| `apex88_source_forensics.py` ~ `apex95_runtime_adapters.py` | V7.1 RFP 포렌식(`apex88`), 실패 차단 ZIP/보안 게이트(`apex89`), SceneIR(`apex90`), 144종 Visual Atlas(`apex91`), M01~M32 모션(`apex92`), 렌더 비평(`apex93`), Excel AST/COM 재계산(`apex94`), 런타임 어댑터(`apex95`) |
| `apex96_public_standard_kb.py` | NIA 게시판 탐색/동기화(`99852`, `99860`, `99953`), 6단계 상태 플래그, `LOC-01`~`03` 검증 및 CID 손상 PDF OCR 복원(`nia-standards-registry.json`) |
| `apex97_isp_ismp_methodology.py` | `ISP-01`~`17`, `ISMP-01`~`20`, `ISP-R01`~`12`(2025.12 제9판 클라우드 우선 및 DR 개정), 20억 미만 자동 면제 차단(`nia-methodology-catalog.json`) |
| `apex98_public_lifecycle.py` | `PM.A01`~`PM.F03` 36개 전자정부 프로세스(`F00` 상시관리), RACI, 불변 동결 기준선 및 `STALE` 연쇄 전파(`nia-lifecycle-processes.json`) |
| `apex99_official_form_engine.py` | `FORM-2018-01`~`28` + 첨부 52종, 4종 출처 모드, PII 마스킹, 서명 위조 차단 및 보호 레이아웃 비교(`nia-official-forms-registry.json`) |
| `apex100_inspection_evidence.py` | 오프라인 결정론적 8포맷(`.hwp`/`.hwpx`/`.pdf`/`.pptx`/`.docx`/`.xlsx`/`.xlsm`/`.txt`) 검사, SHA-256 캡처 결속, 모수 분리 및 `STALE` 재시험 |
| `apex101_government_cost_engine.py` | 순수 `Decimal` 대가산정 및 감리대가, 6대 버킷 분리, 단가표 버전(`2024.5`/`2025.1`/`2026.1`), AST 검사 및 실물 Excel COM 대사(`nia-ratebooks-catalog.json`) |
| `apex102_compliance_audit.py` | 감리 5역할 트랙, LAW-01 운영/SOP/SLA(`BASELINE_ONLY`), 공공 AI `REG-12`/`AI-02`, N13 `D73`~`D138` 시각화 결합 및 `NI01`~`NI48` 게이트(`nia-compliance-controls.json`) |

---

## 문제 해결 및 추가 문서

- **사전 환경 점검 (`doctor`)**: `python apex_cli.py doctor`로 Python, 13개 핵심 패키지, 벤더 JS, Pretendard 폰트, LibreOffice, Playwright Chromium, Windows Office/한컴 COM 상태를 즉시 확인하세요.
- **Windows 체크아웃 시 SHA-256 불일치 발생**: `.gitattributes` (`* text=auto eol=lf`)가 적용된 상태에서 `git add --renormalize .`로 LF 줄바꿈을 유지하세요.
- **PDF 표 추출 및 엑셀 수식 생성**: `requirements.txt`의 `PyMuPDF>=1.24,<2.0`, `openpyxl>=3.1.2,<4.0`, `python-docx`, `defusedxml` 등 보수적 범위 고정을 `pip check`로 검증합니다.
- **사내 제안 지식베이스 보호**: `PROPOSAL_KNOWLEDGE_BASE/`는 `.gitignore`에 기본 등록되어 있으며 `apex_cli.py proposal kb-audit` 및 `G10` OOXML ZIP 내부 포함 후행 스캔으로 기밀 유출을 차단합니다.
- **참고 문서**: [상세 사용 가이드 (KO)](docs/USER_GUIDE.ko.md) | [User Guide (EN)](docs/USER_GUIDE.md) | [V7.0.0 계약서](skills/consulting-ppt-master/references/v70-contract.md) | [V7.1.0-NIA 계약서](skills/consulting-ppt-master/references/v71-nia-contract.md) | [V7.1.0-NIA 333항목 원장](skills/consulting-ppt-master/references/v71-nia-acceptance-checklist.json) | [V7.0.0 감사 리포트](skills/consulting-ppt-master/references/v70-official-release-audit.md) | [외부 참조 레지스터](skills/consulting-ppt-master/references/external-reference-register.md) | [docs/INSTALL.md](docs/INSTALL.md) | [DEPLOYMENT_STATUS.md](DEPLOYMENT_STATUS.md) | [AGENTS.md](AGENTS.md) | [CLAUDE.md](CLAUDE.md) | [GEMINI.md](GEMINI.md) | [공식 `v7.0.0` 릴리즈](https://github.com/bbong95/consulting-ppt-master/releases/tag/v7.0.0)
