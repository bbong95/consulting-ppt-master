---
name: visual-render-bridge
description: "9대 네이티브 시각 아키타입 기반 다중 패턴 편집형 PPTX 생성, 고객 템플릿 잠금 복제, WCAG AA 명도 대비 보장, LibreOffice PDF 실렌더 및 Hamming 다양성 검수, 벤더 내장 D3 v7.9.2 오프라인 HTML 및 3뷰포트 Playwright 검증 통합 브리지."
---

# 시각 렌더링 및 다양성 통합 브리지 (`visual-render-bridge`)

## 1. 개요 및 자산 파일
`apex86_visual_bridge.py`는 APEX V6.0의 시각 검수(`apex56_visual_qa.py`), PDF 변환(`apex57_pipeline.py`), 다양성 거리 측정(`apex62_diversity.py`), D3 v7.9.2 벤더 런타임(`apex77_runtime_v6.py`), 72종 디자인 프로파일(`apex83_design_profiles.py`), 60종 패턴 카탈로그(`references/visual-patterns.json`)를 단일 V7.0.0 파이프라인으로 연결한다.

- 핵심 모듈: `../consulting-ppt-master/scripts/apex86_visual_bridge.py`
- 테스트 스위트: `../consulting-ppt-master/scripts/test_apex86.py`
- 패턴 카탈로그: `../consulting-ppt-master/references/visual-patterns.json` (`P01`~`P60`)
- 벤더 D3 번들: `../consulting-ppt-master/assets/apex/d3.v7.min.js` (`v7.9.2`, SHA-256 무결성 검증)

---

## 2. 9대 네이티브 시각 슬라이드 아키텍처 (`compose_diverse_deck_pptx`)
단일 표 도배 및 문구 잘림을 금지하고, 장표 목적에 따라 서로 다른 기하 구조와 `visual-patterns.json` 매핑을 적용한다.

| 아키텍처 | 패턴 매핑 | 핵심 시각 구조 및 자동 페이지 분할 |
|---|---|---|
| `cover_executive` | `P59` Hero Metric | 좌측 액센트 스파인, 우측 쇼케이스 패널, 하단 핵심 KPI 카드 |
| `strategy_pillars` | `P03` 전략 필러 | 상단 CSF 배너 + 병렬 전략 필러 카드(4개 초과 시 자동 분할) + 공통 기반 바 |
| `architecture_layered` | `P21` 레이어 아키텍처 | 좌측 4계층 스택(L1~L4) + 우측 보안 경계 및 DR 통제 레일 |
| `requirement_bento` | `P60` Editorial Bento | 좌측 4영역(이해, 전략, 방법론, 절차) + 우측 4영역(산출물, R&R, 검증, 근거), 잘림 없이 자동 분할 |
| `evaluation_split_chart` | `P47` 평가 스코어카드 | 좌측 평가항목 대응표 + 우측 네이티브 OOXML 가로 막대차트(`BAR_CLUSTERED`) |
| `wbs_gantt_timeline` | `P53` Gantt Chart | 네이티브 Gantt 막대 및 주공정(`[CP]`) 강조, 8개 초과 작업 시 `(1/2)`, `(2/2)` 자동 분할 |
| `evm_sla_scorecard` | `P58` KPI Dashboard | 상단 KPI 요약 카드 + 하단 OOXML 세로 막대차트(`COLUMN_CLUSTERED`) + 지표 데이터 표 |
| `raid_matrix_2x2` | `P46` 위험 매트릭스 | 좌측 발생가능성 x 영향도 2x2 히트맵 격자 + 우측 완화조치 및 검증수단 표(자동 분할) |
| `evidence_guard_split` | `P42` Gap Matrix | 좌측 원문 근거 확인 패널 vs 우측 `[제안사 확인 필요]` 분리 패널 |

### 필수 불변 계약
- **WCAG 2.1 AA 대비 강제**: 모든 배경 채움색(`accent`, `highlight`, `surface`, `bg`) 위 텍스트 색상은 `on_accent`, `on_highlight` 또는 `>= 4.5:1` 계산 색상을 사용한다. 밝은 색이나 노랑, 청록 위에 `#FFFFFF`를 하드코딩하지 않는다.
- **고객 템플릿 잠금 (`template_pptx`)**: 원본 파일의 안전한 임시 복사본만 열어 마스터, 테마, 레이아웃, 로고를 보존하며, 빈 화면 레이아웃으로 슬라이드를 추가한다. 원본 `.pptx`는 절대 변경하지 않는다.
- **Pretendard 슬롯 바인딩**: 모든 본문 및 차트 텍스트 실행 요소의 `a:latin`, `a:ea`, `a:cs` 슬롯에 `Pretendard`를 명시적으로 바인딩한다.
- **한국어 텍스트 규칙**: 신규 작성 한국어 문구 내 가운뎃점 0건, UTF-8(BOM 없음), LF(`\n`) 개행을 유지한다.

---

## 3. 실렌더 시각 및 다양성 검수 브리지 (`audit_deck_visual_and_diversity`)
- `run_render=True`이고 LibreOffice가 존재할 때: `apex57_pipeline.render_pdf`로 PDF를 렌더링하고 `apex56_visual_qa.scan()`으로 캔버스 이탈, 텍스트 겹침, 가림, 폰트, 대비를 점검한 뒤 `apex62_diversity`로 페이지 간 Hamming 시각 거리를 계산한다.
- **Fail-Closed 상태 판정**:
  - `VISUAL_RENDER_VERIFIED`: 실제 PDF 렌더링 및 시각 스캔에서 치명 결함 및 겹침, 가림이 0건인 경우
  - `VISUAL_RENDER_FAILED`: 렌더링 실패, 치명 결함(`outside_canvas`), 텍스트 겹침(`span_overlap`), 가림(`possible_occlusion`)이 발견된 경우
  - `STATIC_ONLY_UNVERIFIED`: `run_render=False`이거나 LibreOffice가 미설치되어 실렌더링을 수행하지 못한 경우(절대 `VERIFIED`로 위장하지 않는다)

---

## 4. 벤더 내장 D3 v7.9.2 오프라인 HTML 및 3뷰포트 검증
- **`build_v7_interactive_html`**: `apex77_runtime_v6.load_verified_vendor_bundles()`로 SHA-256 검증된 `d3.v7.min.js`(v7.9.2)를 HTML 내부에 인라인 삽입한다. 외부 네트워크 URL(`http://`, `https://`) 0건, 엄격한 CSP(`connect-src 'none'`), 인터랙티브 슬라이드 탐색, 요구사항 검색 및 `[제안사 확인 필요]` 필터, 실시간 D3 SVG 차트(막대, Gantt, RAID 2x2)를 제공한다.
- **`verify_html_3viewports`**: Playwright Chromium으로 `1440x900`, `1024x768`, `390x844` 3개 뷰포트를 오프라인(`file://`) 검증하여 JS 콘솔 오류 0건, 외부 네트워크 요청 0건, 가로 스크롤 넘침 0건, `<svg>` 렌더링을 확인하고 `PLAYWRIGHT_3VP_PASS`, `PLAYWRIGHT_3VP_FAIL`, 또는 `PLAYWRIGHT_UNAVAILABLE`을 반환한다.

---

## 5. CLI 사용법
```bash
python skills/consulting-ppt-master/scripts/apex86_visual_bridge.py compose-pptx specs.json --out-pptx out.pptx --deck-title "제안서"
python skills/consulting-ppt-master/scripts/apex86_visual_bridge.py audit-pptx out.pptx --out-dir audit_out
python skills/consulting-ppt-master/scripts/apex86_visual_bridge.py build-html payload.json --out-html out.html --mode proposal
python skills/consulting-ppt-master/scripts/apex86_visual_bridge.py verify-html out.html --out-dir vp_out
```
