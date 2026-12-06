---
name: live-office-interactive-embed
description: "매크로 없는 M365 WebExtension(fa000000210, sdxcatalog) 기반 인터랙티브 HTML5/CSS3/SVG/JS 위젯을 PowerPoint(.pptx)와 Excel(.xlsx)에 내장하고, 3D 입체 스택, What-If GoalSeek 시뮬레이터, 독립 오프라인 HTML 덱, LTSC 옵트인 매니페스트 및 defusedxml 보안 검증을 수행하는 통합 스킬."
---

# 라이브 오피스 인터랙티브 내장 엔진 (`live-office-interactive-embed`)

## 1. 개요 및 핵심 원칙
`apex87_live_office_embed.py`는 VBA 매크로(`vbaProject.bin`)나 `<iframe>`, 외부 네트워크 요청 없이 M365 PowerPoint(`.pptx`) 및 Excel(`.xlsx`) 내부에 인터랙티브 HTML5/CSS3/SVG/JS 위젯을 내장하는 클린룸 엔진이다.

- 핵심 모듈: `../consulting-ppt-master/scripts/apex87_live_office_embed.py`
- 테스트 스위트: `../consulting-ppt-master/scripts/test_apex87.py`

### 필수 보안 및 호환성 계약
- **무매크로 원칙 (Zero VBA)**: `.pptm`, `.xlsm` 및 `vbaProject.bin`을 절대 생성하지 않는다.
- **M365 카탈로그 표준**: `we:webextension` (`id="fa000000210"`, `storeType="sdxcatalog"`) 및 `mc:AlternateContent` + 고해상도 PNG `mc:Fallback` 구조를 사용한다.
- **Mac PowerPoint 충돌 방지**: 모든 HTML 입력에서 `<iframe>` 태그를 엄격히 차단한다(`ValueError`).
- **완전 오프라인 모드 (`strict_offline=True`)**: `http://`, `https://`, `ws://`, `wss://`, 프로토콜 상대 `//domain` URL을 차단하고 CSP `connect-src 'none'`을 강제한다. (W3C `xmlns` 선언은 허용)
- **한국어 텍스트 규칙**: 신규 작성 한국어 문구 내 가운뎃점 0건, UTF-8(BOM 없음), LF(`\n`) 개행을 유지한다.

---

## 2. 주요 Python API

### 2.1 M365 반응형 스테이지 심 및 보안 검증 (`inject_m365_fit_shim`)
- `inject_m365_fit_shim(html_str, width=1280, height=720, *, strict_offline=True) -> str`
- `<head>` 및 `<meta charset>` 직후에 CSP, `#m365-fit-stage` CSS 스케일링, `ResizeObserver` 자동 맞춤, 논리 좌표 역변환(`clientX`/`clientY` 기반 `__m365RemapCoords`, `__m365StageEvent`) 스크립트를 멱등적으로 주입한다.

### 2.2 매크로 없는 인터랙티브 PPTX 빌더 (`build_interactive_pptx`)
- `build_interactive_pptx(slide_items, out_pptx, *, deck_title="", width=1280, height=720) -> dict`
- 각 슬라이드에 `ppt/webextensions/webextensionN.xml`과 `_rels/webextensionN.xml.rels`를 주입하고, `<p:pic>`을 `<mc:AlternateContent><mc:Choice Requires="we pca">...</mc:Choice><mc:Fallback><p:pic>...</p:pic></mc:Fallback></mc:AlternateContent>`로 감싼다.
- `snapshot_png`가 생략되면 Pillow 고해상도 PNG 폴백 스냅샷을 자동 생성하며, 선택적으로 `capture_html_snapshots(html_paths, out_dir)`로 로컬 Playwright Chromium 스냅샷 캡처를 지원한다.

### 2.3 매크로 없는 인터랙티브 Excel 빌더 (`build_interactive_xlsx`)
- `build_interactive_xlsx(base_xlsx_or_spec, widget_html, out_xlsx, *, snapshot_png=None, embed_very_hidden_chunks=True) -> dict`
- 기존 시트와 수식을 보존한 채 `xl/webextensions/webextension1.xml` 및 `xl/drawings/drawing1.xml`(`mc:AlternateContent` + PNG `mc:Fallback`)을 주입한다.
- `embed_very_hidden_chunks=True`일 때 `xlhtml_data`(`veryHidden`) 시트에 Base64 HTML 청크를 저장한다. 셀당 최대 `32000`자를 유지하며, `+`로 시작하는 청크는 Excel의 `+ > 8191자` 메모리 오류 버그를 회피하기 위해 자동으로 `8000`자 이하로 분할한다.

### 2.4 컨설팅 인터랙티브 위젯 및 독립 HTML 덱
- `render_paper_stack_3d_slide(...) -> str`: `-40°..+40°` 3D 원근 회전 슬라이더 및 포인터 드래그, 시나리오 전환 버튼, 실시간 목표 임계값 입력, WCAG AA 안전 대비 색상(`on_accent`, `on_highlight`)을 갖춘 3D 성과 스택 위젯.
- `render_whatif_goalseek_widget(...) -> str`: 파라미터 슬라이더 실시간 재계산, 결정론적 `GoalSeek` 목표 자동 산출, 목표 달성 시 다크 에메랄드 축하 테마 전환, 시나리오 이력 행 추가, `window.xl` 브리지 자동 감지 지원 위젯.
- `compile_standalone_deck_html(slide_items, out_html, *, deck_title="") -> dict`: `<iframe>` 없이 Shadow DOM 마운트와 키보드 탐색(`ArrowLeft`/`ArrowRight`/`1..9`)을 지원하는 `1280x720` 오프라인 HTML 프레젠테이션 덱.

### 2.5 OOXML 보안 검증 및 LTSC 옵트인 매니페스트
- `validate_interactive_pptx(pptx_path)` / `validate_interactive_xlsx(xlsx_path)`: `defusedxml`로 모든 `.xml`/`.rels` 파싱, 깨진 관계 0건, `fa000000210` 카탈로그 ID, `contentBlockHtml` 디코드 보안 검사, `vbaProject.bin` 0건, `python-pptx`/`openpyxl` 재열기 호환성을 검증한다.
- `emit_ltsc_job_manifest(slides_dir, out_dir, *, mode="pphtml") -> dict`: MIT 라이선스 `Krocean/PPHTML-BD` 및 `Krocean/XLHTML-BD` 외부 옵트인 워크플로용 `pphtml-job.json` / `xlhtml-job.json`(`security_policy: "MACRO_OPT_IN_EXTERNAL_ONLY"`)을 생성한다.

---

## 3. CLI 사용법
```bash
python skills/consulting-ppt-master/scripts/apex87_live_office_embed.py showcase-widgets --out-dir out_live
python skills/consulting-ppt-master/scripts/apex87_live_office_embed.py embed-pptx --spec deck_spec.json --out-pptx out.pptx --deck-title "인터랙티브 제안서"
python skills/consulting-ppt-master/scripts/apex87_live_office_embed.py embed-xlsx --base-xlsx model.xlsx --widget-html widget.html --out-xlsx out.xlsx
python skills/consulting-ppt-master/scripts/apex87_live_office_embed.py validate --path out.pptx
python skills/consulting-ppt-master/scripts/apex87_live_office_embed.py emit-ltsc-job --slides-dir html_slides --out-dir ltsc_out --mode pphtml
```
