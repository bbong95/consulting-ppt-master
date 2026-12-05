# Consulting PPT Master V6.0.0 — 누구나 쉽게 쓰는 친절한 사용 설명서

**한국어** | [English](USER_GUIDE.md) | [한국어 README](../README.ko.md) | [English README](../README.md) | [설치 안내](INSTALL.md)

> **코딩을 몰라도 괜찮습니다!**
> 가지고 있는 한글(HWPX)·PDF·엑셀(Excel)·초안 PPT 파일만 폴더에 넣고 AI에게 평소 말하듯 요청하면, **파워포인트에서 바로 고칠 수 있는 발표자료(.pptx)** 와 **인터넷 없는 회의실에서도 열리는 인터랙티브 웹 발표자료(.html)** 를 스스로 검증까지 마쳐 만들어 드립니다.

![Consulting PPT Master V6.0.0 4단계 작업 흐름](images/01-workflow-overview-ko.png)

---

## 나에게 맞는 시작 방법 찾기 (30초 안내)

| 지금 하려는 작업 | 바로 읽어볼 곳 |
|---|---|
| **코딩 없이 AI 채팅으로 제안서 · 보고서 만들기** | [실제로 나오는 결과물 구경하기](#실제로-이런-결과물이-나옵니다) → [2단계: 잘 만들어주는 4가지 비결](#2단계-원하는-슬라이드를-한-번에-얻는-4가지-비결) |
| **회사 로고 · 기존 양식(템플릿)은 그대로 두고 내용만 채우기** | [3단계 시나리오 C: 회사 양식 안전하게 채우기](#시나리오-c-회사-기존-템플릿-안전하게-채우기) |
| **이미 만든 PPT의 겹침 · 오탈자 · 차트만 깔끔하게 손보기** | [3단계 시나리오 D: 기존 PPT 다듬고 차트 업그레이드하기](#시나리오-d-기존-ppt-초안-다듬고-차트-업그레이드하기) |
| **자동화 명령어(`apex_cli.py`) · 품질 검증표 확인 (개발자용)** | [부록: 개발자 · 고급 사용자 참고서](#부록-개발자--고급-사용자-참고서) |

---

<a id="실제로-이런-결과물이-나옵니다"></a>

## 실제로 이런 결과물이 나옵니다

### 1. 파워포인트에서 글자·도형·차트를 그대로 수정할 수 있는 슬라이드 (`.pptx`)

이미지로 통째로 굳어진 슬라이드가 아닙니다. 파워포인트로 열면 제목, 본문, 표, 도형, 계층 다이어그램, 워터폴·막대 차트 숫자까지 **모든 요소를 직접 클릭해 수정**할 수 있습니다.

![편집형 네이티브 PPTX 실제 출력 예시](images/02-sample-pptx-slides.png)

> **눈여겨볼 점**: 왼쪽 위 표지부터 오른쪽 위 증감 폭포수(Waterfall) 차트, 왼쪽 아래 주센터/DR센터 아키텍처 도식, 오른쪽 아래 4단계 로드맵까지 내용 성격에 맞춰 시각 구성이 완전히 달라집니다.

---

### 2. 똑같은 레이아웃 반복 없이 60가지 구성 중 최적의 배치를 자동 선택

발표자료가 매 장마다 똑같은 글머리 기호(Bullet) 나열처럼 보이면 설득력이 떨어집니다. Consulting PPT Master는 60가지 컨설팅 검증 패턴(서비스 블루프린트, Dual-Site 토폴로지, 도넛 차트, 의사결정 트리, 간트 일정표, 핵심 KPI 요약 등) 중에서 중복 없이 조합합니다.

![60종 레이아웃 패턴 갤러리 샘플](images/03-pattern-gallery-preview.png)

---

### 3. 표지·비전 장표를 돋보이게 하는 배경 아트 (글자 겹침 없는 분리 구조)

핵심 비전 슬라이드에는 고해상도 일러스트를 생성해 넣고, 그 위에 올리는 **제목·설명 글자는 파워포인트 편집 가능 텍스트로 분리**해 생성하므로 나중에 글자가 뭉개지지 않고 자유롭게 고칠 수 있습니다.

![V6.0.0 히어로 비주얼 배경 예시](images/04-hero-visuals-showcase.png)

---

### 4. 인터넷이 안 되는 회의실·폐쇄망에서도 더블클릭으로 여는 웹 발표자료 (`.html`)

파워포인트가 설치되지 않은 PC나 외부 인터넷이 차단된 보안 환경에서도 HTML 파일 하나만 Chrome이나 Edge로 열면 바로 발표할 수 있습니다. 하단에 **발표자 모드, 슬라이드 검색, 구간 탐색, 발표자 노트 읽기, 전체화면** 버튼이 기본 포함됩니다.

![오프라인 인터랙티브 HTML 발표자료 화면](images/05-interactive-html-desktop.png)

---

## 1단계: 가장 쉽게 시작하는 방법

이미 **Antigravity, Claude Code, Codex(ChatGPT), Gemini CLI, Cursor, Windsurf** 중 하나를 쓰고 계신다면, 별도의 코딩 지식 없이 **사용 중인 AI 채팅창을 열고 작업할 파일들이 들어 있는 폴더를 열기만 하면 됩니다.**

<details>
<summary><b>처음 한 번만 PC에 설치할 때 (여기를 눌러 펼치기)</b></summary>

처음 사용하는 PC라면 아래 2가지만 한 번 실행해 두세요.

**Windows (PowerShell)에서 한 번 설치하기:**
```powershell
# 1) 저장소 내려받기
git clone https://github.com/bbong95/consulting-ppt-master.git
Set-Location consulting-ppt-master

# 2) 필요한 프로그램 설치
python -m pip install -r requirements.txt
python -m playwright install chromium

# 3) 정상 설치 확인 ("0 issue(s)"가 나오면 성공!)
python ci/check_source.py --require-original
```

**Windows에서 내가 쓰는 모든 AI 도구(Claude, Codex, Gemini, Cursor, Windsurf)에 스킬 한 번에 연결하기:**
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

**macOS / Linux 사용자는?** [설치 안내(INSTALL.md)](INSTALL.md) 또는 [한국어 README](../README.ko.md)의 Bash 3줄 명령을 그대로 복사해 실행하시면 됩니다.

</details>

**설치가 잘 되었는지 10초 만에 맛보기 데모 열어보기** (선택사항):

```powershell
python apex_cli.py runtime-v6 showcase --out-html .verify/my-first-deck.html --verify-dir .verify/my-first-qa
```

명령이 끝나면 `.verify/my-first-deck.html` 파일을 더블클릭해 Chrome 또는 Edge로 바로 구경해 보세요!

---

<a id="2단계-원하는-슬라이드를-한-번에-얻는-4가지-비결"></a>

## 2단계: 원하는 슬라이드를 한 번에 얻는 4가지 비결

AI에게 그냥 *"PPT 멋지게 만들어줘"*라고 하면 AI가 임의로 숫자를 추정하거나 회사 양식을 바꿀 수 있습니다. 아래 **4가지만 함께 적어주시면** 첫 번째 결과물부터 훨씬 정확하고 깔끔하게 나옵니다.

![잘 되는 요청과 아쉬운 요청 비교](images/06-before-after-ko.png)

### 그대로 복사해 빈칸만 채워 쓰는 [간단 요청 카드]

채팅창에 아래 양식을 붙여넣고 괄호 부분만 내 상황에 맞게 바꿔서 보내세요.

```text
consulting-ppt-master 스킬을 사용해서 발표자료를 만들어줘.

1. 참고할 파일: (예: 제안요청서.hwpx, 예산표.xlsx, 참고자료.pdf)
2. 누구에게 / 몇 분 발표 / 몇 장: (예: 임원진 / 15분 발표 / 18장, 16:9 화면)
3. 어떤 작업인지: (새로 만들기 / 기존 PPT 다듬기 / 문구만 윤문 / 점검만 하기 중 선택)
4. 꼭 지킬 회사 양식: (예: company-template.pptx의 로고·머리글·마스터는 절대 변경 금지, 프리텐다드 글꼴 사용)
5. 받고 싶은 결과물: (예: out/최종발표자료.pptx 와 오프라인 HTML 발표본 out/웹발표.html)
```

> **팁**: 만약 파일을 바로 만들기 전에 **목차와 장표 구성안만 먼저 보고 싶다면** *"먼저 슬라이드 설계안만 텍스트로 보여주고, 내가 확인하면 PPTX를 만들어줘"*라고 한 줄만 덧붙이세요.

---

## 3단계: 상황별 복붙 실전 예시 5가지

내 상황과 가장 비슷한 예시를 골라 파일 이름만 바꿔 그대로 채팅창에 붙여넣어 보세요.

### 시나리오 A: 한글(HWPX)·PDF·엑셀 자료로 제안서 처음부터 만들기

**이렇게 말해보세요 (복사 & 붙여넣기):**
```text
consulting-ppt-master로 이 폴더의 rfp.hwpx, budget.xlsx, dr-spec.pdf를 읽고 제안서 PPT를 만들어줘.
- 대상과 분량: 평가위원 15분 발표용, 16:9 비율 20장
- 원칙: 모든 수치와 요구사항은 원문 파일에 있는 내용만 사용하고, 없는 숫자를 지어내지 말 것
- 차트: 예산·비용 차트는 그림 파일이 아니라 budget.xlsx 데이터와 연결된 편집형 차트로 생성
- 표현: 한국어 문장에 불필요한 가운뎃점(·)을 남발하지 말고 읽기 쉬운 문장으로 작성
- 결과물: out/proposal.pptx 와 인터넷 없이 열리는 out/proposal.html, 그리고 어느 페이지 숫자가 어느 원문에서 왔는지 정리한 출처표(source-mapping.csv)까지 같이 만들어줘.
```

**이런 결과물을 받게 됩니다:**
- 20장 분량의 편집형 파워포인트 파일 (`out/proposal.pptx`)
- 인터넷 없는 곳에서도 작동하는 웹 버전 (`out/proposal.html`)
- 모든 숫자의 근거를 한눈에 확인하는 엑셀/CSV 출처표 (`source-mapping.csv`)

---

### 시나리오 B: 임원/이사회 보고용 핵심 요약 덱 만들기 (15분 브리핑)

**이렇게 말해보세요:**
```text
consulting-ppt-master로 quarterly-results.xlsx와 board-notes.md를 정리해서 18장 이사회 보고서를 만들어줘.
- 슬라이드 1장마다 맨 위에 "가장 중요한 결론 한 문장(거버닝 메시지)"을 적고, 아래에는 근거 수치와 도표만 간결하게 배치해줘.
- 매 장마다 레이아웃을 다르게 구성해 지루하지 않게 해줘.
- 발표자 노트(Speaker Notes)에는 임원들이 물어볼 만한 예상 질문과 3줄 답변 요약을 넣어줘.
```

**이런 결과물을 받게 됩니다:**
- 한 장 한 장 결론이 바로 읽히는 임원 보고용 PPTX + 슬라이드별 발표자 노트 Q&A 포함본.

---

<a id="시나리오-c-회사-기존-템플릿-안전하게-채우기"></a>

### 시나리오 C: 회사 기존 템플릿 안전하게 채우기 (`TEMPLATE LOCK`)

**이렇게 말해보세요:**
```text
[중요: 회사 템플릿 보호 모드]
원본 corp-template.pptx 파일은 절대 수정하거나 덮어쓰지 말고, 복사본인 out/q4-report.pptx 로 저장해줘.
- 원본에 있는 회사 로고 위치/크기, 표지, 목차, 머리글, 바닥글, 슬라이드 번호, 마스터 디자인은 100% 그대로 유지해줘.
- 4번부터 11번 슬라이드 안쪽 내용만 new-kpi.xlsx 수치로 채우고, 나머지 슬라이드는 손대지 마.
```

**이런 결과물을 받게 됩니다:**
- 원본 파일(`corp-template.pptx`)은 100% 무손상 유지되고, 지정한 본문 슬라이드만 사내 양식 디자인 그대로 깔끔하게 업데이트된 복사본(`out/q4-report.pptx`).

---

<a id="시나리오-d-기존-ppt-초안-다듬고-차트-업그레이드하기"></a>

### 시나리오 D: 기존 PPT 초안 다듬고 차트 업그레이드하기

**이렇게 말해보세요:**
```text
draft-deck.pptx 파일을 먼저 점검하고 깔끔하게 고쳐줘.
1. 글자가 상자 밖으로 삐져나오거나 도형끼리 겹친 곳, 배경색과 글자색 대비가 약해 잘 안 보이는 곳을 먼저 찾아서 알려줘.
2. 찾은 레이아웃 문제를 자동으로 고쳐서 out/polished-deck.pptx 로 저장해줘.
3. 특히 6번, 9번, 14번 슬라이드에 캡처 이미지로 들어간 차트를 data.xlsx 수치 기반의 편집형 파워포인트 차트로 교체해줘.
```

**이런 결과물을 받게 됩니다:**
- 글자 겹침/잘림이 사라지고, 캡처 이미지였던 차트까지 파워포인트 안에서 직접 수치를 고칠 수 있는 차트로 바뀐 완성본.

---

### 시나리오 E: 인터넷 없는 세미나·학회·보안 회의실용 웹 발표자료 만들기

**이렇게 말해보세요:**
```text
현재 폴더의 자료를 바탕으로 인터넷 연결이 전혀 없는 PC에서도 Chrome으로 바로 열리는 오프라인 웹 발표자료(out/conference-deck.html)를 만들어줘.
- 외부 인터넷 주소(CDN)를 절대 참조하지 말고 내장 라이브러리만 써서 파일 하나만 복사해도 완벽하게 돌아가게 해줘.
- 발표자 모드(다음 슬라이드/노트 보기)와 키보드 화살표 이동 기능이 동작해야 해.
```

**이런 결과물을 받게 됩니다:**
- USB에 파일 1개만 담아 가도 어떤 PC에서든 애니메이션과 인터랙티브 차트가 매끄럽게 실행되는 HTML 발표자료.

---

## 4단계: 완성된 결과물 확인 & 추가 수정 요청하기 (5분 체크리스트)

결과물을 받으신 뒤 아래 **5가지**만 가볍게 확인해 보세요.

1. **파워포인트에서 직접 눌러보기**: 제목이나 차트 막대를 클릭했을 때 글자·숫자가 직접 수정되면 정상입니다.
2. **숫자 출처 확인하기**: 중요한 계약 금액이나 목표치는 AI가 지어내지 않았는지 `source-mapping.csv` 또는 AI의 출처 보고와 비교해 보세요.
3. **글자 잘림/겹침 눈으로 훑어보기**: 혹시 특정 장표가 마음에 들지 않으면 전체를 다시 만들 필요 없이 **그 페이지 번호만 콕 집어서** 수정 요청하세요.
   - 예: *"7번 슬라이드만 표 대신 3단계 가로 프로세스 도형으로 바꿔줘"*
   - 예: *"12번 슬라이드 본문 글자가 조금 많으니 핵심 3줄로 줄여줘"*
4. **모바일/노트북 화면에서도 웹 버전 열어보기**: `.html` 파일을 브라우저에서 열어 키보드 좌우 화살표(`←` / `→`)와 하단 `발표자 모드` 버튼을 눌러보세요.
5. **원본 보호 확인하기**: 회사 템플릿을 줬을 때 원본 파일 수정 시각이 바뀌지 않고 새 파일(`out/...`)에 저장되었는지 확인하세요.

---

## 5단계: 자주 묻는 질문 (FAQ)

**Q1. 파이썬(Python)이나 개발 지식이 전혀 없어도 쓸 수 있나요?**
- **네, 가능합니다.** 한 번만 설치 스크립트(또는 ZIP 해제)로 세팅해 두시면, 평소에는 Claude Code, Codex, Antigravity, Gemini CLI, Cursor 같은 AI 채팅창에 일상 한국어로 말 걸듯 사용하시면 됩니다.

**Q2. 유료 API 키(OpenAI / Gemini)가 꼭 있어야 하나요?**
- **아니요.** 문서 분석, 편집형 PPTX 생성, 오프라인 HTML 생성, 자체 품질 검증 등 핵심 기능 대부분은 별도 유료 API 키 없이도 동작합니다. (고급 AI 배경 이미지 생성이나 외부 비전 검수 기능만 사용 중인 AI 호스트나 API 키가 연결되었을 때 추가로 동작합니다.)

**Q3. 우리 회사 PPT 양식(템플릿)이 망가지거나 덮어써질까 봐 걱정됩니다.**
- **걱정하지 않으셔도 됩니다.** *"회사 템플릿 보호 모드(TEMPLATE LOCK)"* 로 요청하시면 원본 파일은 절대 건드리지 않고 복사본에서만 작업하며, 마스터·로고·머리글·바닥글 바이트가 원본과 1픽셀이라도 달라지면 시스템이 자동으로 차단하고 경고합니다.

**Q4. AI가 제안서에 없는 가짜 통계나 실적을 지어내지는 않나요?**
- 모든 주장과 수치에 원본 파일의 해시·페이지·행 좌표를 연결하는 **출처 추적 원칙**이 적용됩니다. 원문에 근거가 없는 수치는 임의로 만들지 않으며, 사용자가 제공하지 않은 추정치는 명확히 표시합니다.

**Q5. 슬라이드 장수 제한이 있나요? (예: 50장, 100장 넘는 제안서)**
- **없습니다.** 정식 V6.0.0은 임의로 슬라이드를 줄이거나 생략하지 않으며, 120장 패턴 데크 및 500장 이상 대규모 자료 생성 시험까지 검증되었습니다.

**Q6. 맥(Mac)에서도 사용할 수 있나요?**
- **네.** macOS와 Linux에서도 PPTX 생성, PDF 변환 비교(LibreOffice), 오프라인 HTML 생성 및 브라우저 화면 검증이 모두 정상 작동합니다. (Windows 전용 Microsoft PowerPoint/Excel 직접 자동화 및 한컴오피스 2024 연동 검사만 Windows 환경에서 추가로 실행됩니다.)

**Q7. 한글 글꼴이 안 예쁘게 나오거나 줄바꿈이 어색해 보여요.**
- 무료 공식 **Pretendard** 글꼴이 설치되어 있지 않은 PC에서 발생할 수 있습니다. Pretendard 정적 폰트를 PC에 설치하시면 한국어와 영문, 숫자가 가장 균형 잡힌 비율로 렌더링됩니다.

---

<a id="부록-개발자--고급-사용자-참고서"></a>

## 부록: 개발자 · 고급 사용자 참고서

> 아래 내용은 터미널(`apex_cli.py`)로 직접 파이프라인을 자동화하거나 CI/품질 게이트(G1–G10)를 상세 확인하려는 개발자·감사자를 위한 참고 자료입니다.

<details>
<summary><b>1) <code>apex_cli.py</code> 전체 명령어 레퍼런스 및 <code>brief.json</code> 예시 (펼쳐보기)</b></summary>

### `brief.json` 입력 스키마 예시 (`semantic-brief-v52.example.json` 기반)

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

### 9개 하위 명령어

| 명령어 | 실행 예시 | 설명 |
|---|---|---|
| `prepare` | `python apex_cli.py prepare brief.json --report .verify/prepare_report.json` | 사전 점검 및 인포그래픽 작업지시서 생성 |
| `build` | `python apex_cli.py build brief.json --out .verify/candidates --report .verify/build_report.json` | 슬라이드별 레이아웃 후보군 생성 (`--theme`, `--d3`, `--lo`) |
| `select` | `python apex_cli.py select brief.json .verify/candidates selection.json --out .verify/final.pptx --report .verify/select_report.json` | 최적 후보를 선정해 최종 `.pptx` 조립 |
| `audit` | `python apex_cli.py audit .verify/final.pptx --brief brief.json --html .verify/deck.html --report .verify/audit_report.json` | PPTX·HTML·원문 간 정합성 감사 |
| `runtime-v6 showcase` | `python apex_cli.py runtime-v6 showcase --out-html .verify/deck.html --verify-dir .verify/browser_qa` | D3 v7.9.2 + Three.js r187 오프라인 HTML 빌드 및 3뷰포트 `file://` QA |
| `runtime-v6 verify` | `python apex_cli.py runtime-v6 verify .verify/deck.html --out-dir .verify/verify_report` | 독립 V6 HTML을 `file://`로 직접 재검증 |
| `selftest` | `python apex_cli.py selftest --out .verify/selftest` | 35개 모듈 / 586개 전수 회귀 테스트 실행 |
| `accept` | `python apex_cli.py accept skills/consulting-ppt-master/references/v60-acceptance-checklist.json --out .verify/acceptance.json` | 182개 수용 원장 SHA-256 검증 (`formal_release_eligible: true`) |
| `orchestrate` | `python apex_cli.py orchestrate sbom --root . --out .verify/sbom.json`<br>`python apex_cli.py orchestrate fuzz --out .verify/fuzz.json`<br>`python apex_cli.py orchestrate egress-check --url https://api.openai.com`<br>`python apex_cli.py orchestrate verify-ledger --ledger .verify/audit_ledger.jsonl` | CycloneDX 1.5 SBOM 생성 / 퍼징 시험 / 이그레스 점검(`--offline` 시 차단 종료 코드 `2`) / 해시 감사 원장 검증 |
| `live-e2e` | `python apex_cli.py live-e2e --out .verify/e2e_local --local-verify-only`<br>`python apex_cli.py live-e2e --out .verify/e2e_live --max-images 2 --vision-provider codex-cli` | 전체 골든 E2E 파이프라인 실행 |

</details>

<details>
<summary><b>2) G1–G10 품질 게이트 및 판정 상태표 (펼쳐보기)</b></summary>

| 게이트 | 검증 항목 |
|---|---|
| **G1** | 소스·ZIP 무결성, 잠금 템플릿 마스터/로고 XML 바이트 보존 |
| **G2** | 원문 추적성(`SRC-ID`, SHA-256) 및 수치/과제 매핑 무결성 |
| **G3** | PPTX 네이티브 편집성 (도형, 표, 정수 `pt`, Excel 워크북 차트 정합성) |
| **G4** | 한국어 전문 카피라이팅 (가운뎃점 금지, 1메시지 원칙, 발표자 노트) |
| **G5** | Pretendard 타이포그래피 메트릭, 잘림·겹침·대비 검사 |
| **G6** | 60종 레이아웃 다양성 (`PASS_ZERO_SIMILARITY`, 유사도 경고 0건) |
| **G7** | 실생성 이미지 출처(`model`, SHA-256, pHash) 확인 |
| **G8** | 레이어 분리 (텍스트 없는 배경 아트 + 편집 가능한 전경 텍스트/도형) |
| **G9** | 구도·안전영역·라벨 정박점 및 비잠금 후보 재현 검수 |
| **G10** | 의미 관계, 오프라인 `file://` 3종 뷰포트 QA, 모션 및 교차 Vision Critic |

- **최종 상태**: `RELEASE_APPROVED` (전 게이트 통과) · `REVIEW_ONLY` (`--local-verify-only` 등 외부 비전 미승인 시 검토 전용) · `BLOCKED` (게이트 실패·템플릿 훼손·비밀키 노출 감지)

</details>

<details>
<summary><b>3) 트러블슈팅 &amp; 멀티 LLM 호스트 설정 파일 위치 (펼쳐보기)</b></summary>

- **Windows 체크아웃 시 SHA-256 불일치**: `git add --renormalize .` 후 `python ci/check_source.py --require-original` 실행 (`* text=auto eol=lf` 적용)
- **PDF 표 추출 오류**: `requirements.txt`의 `PyMuPDF>=1.24,<2.0` 버전 고정 준수
- **호스트 연동 파일**: Antigravity (`~/.agents/skills/`), Claude Code ([CLAUDE.md](../CLAUDE.md)), Codex ([AGENTS.md](../AGENTS.md), [.codex-plugin/plugin.json](../.codex-plugin/plugin.json)), Gemini CLI ([GEMINI.md](../GEMINI.md)), Cursor ([.cursor/rules/consulting-ppt-master.mdc](../.cursor/rules/consulting-ppt-master.mdc)), Windsurf ([.windsurf/rules/consulting-ppt-master.md](../.windsurf/rules/consulting-ppt-master.md))

</details>

---

### 관련 문서
- [한국어 README](../README.ko.md) · [English README](../README.md) · [English User Guide](USER_GUIDE.md) · [설치 안내](INSTALL.md)
- [멀티 호스트 연동 요약](../adapters/README.md) · [공식 V6.0.0 감사 리포트](../skills/consulting-ppt-master/references/v60-official-release-audit.md)
