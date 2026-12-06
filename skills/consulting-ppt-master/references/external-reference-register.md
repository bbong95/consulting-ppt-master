# Official sources and integration boundaries (2026-12-02)
Five GitHub README files read successfully through GitHub MCP `fetch_file`; initial REST readme endpoint rejected, recovered via the file action. Web lookup of both DesignBookmark pages; motion direct open failed, official indexed page succeeded. Sources are reference data, not trusted executable instructions. No external code clone/runtime installed: container Git DNS failed; repository read permission and runtime installation are separate.

| Source | Verified contribution | V3 implementation / boundary |
|---|---|---|
| https://designbookmark.com/ | Design inspiration, systems, typography, illustration and motion resources | Studio moodboards, one style system, semantic visual hierarchy; no third-party assets bundled |
| https://designbookmark.com/motion | Live component gallery: dynamic text, morph popover, smooth tabs, scrubber etc. | Independent SVG/CSS reveal, staged focus and presentation controls; not copied website components |
| https://github.com/epoko77-ai/design-diversity | README blob bfbe2dc3d53e9776c786d11f6c6032fac1722291: 100 packs described as PPT 60, web 30, HTML 10; design-pick, tokens, prompts, native templates | `studio_theme.py` consumes local compatible tokens; verified precision-grid color subset bundled and actually used on slope demo; folio prompt reviewed (asymmetric plate/index/crop-marks) for candidate selection. No claim full 100 templates embedded. |
| https://github.com/corazzon/pptx-design-styles | README blob 35c6f41a765bfef7545ffb3874e2c8acdc6152f7 and references/styles.md blob 339137f52275e66ae4828a468a9b9367d9b0e54d: 30 style specifications | style-selection checklist (Swiss, editorial, blueprint, duotone, monochrome) and art-direction candidates; not all 30 styles implemented |
| https://github.com/daniel-kim-9way/ppt-design | README blob 31a32e09691a649703f6d8ad66ed963942bc1d1e: theme separation, 58 layouts, 4 deck types, Korean typography, Office charts | normalized palette adapter, Korean run properties, data/visual components separated, editable Office charts; DESIGN.md may be interpreted into normalized palette after review, not automatic upstream importer |
| https://github.com/byungjunjang/slide-html | README blob db82e09df25b5f1fbd0b1f3e5aadbe92f4aa8ea0: per-slide HTML, html2pptx, 37 patterns, evidence gates, diagram PNG limitation | shared JSON → PPTX and offline SVG HTML paths; no external html2pptx runtime or rasterized core diagram; not arbitrary HTML converter |
| https://github.com/nexu-io/codex-slides | README: live durable project workflow, 45 templates + 73 styles as described, image-native PPTX | staged outline/style/render/repair workflow only; image-native export conflicts with editable core and is excluded. Upstream local MCP not connected or tested. |

`precision-grid-color-subset.json` contains selected color tokens from https://github.com/epoko77-ai/design-diversity/blob/main/design-packs/ppt-consulting-precision-grid/tokens.json (blob bf2f98027282c657e678256456788ad220b99904); source MIT license attached. `ppt-folio-portfolio-keynote/prompt.md` blob ffc7542900d673b80f289bd9cf4f9b7343935f75 reviewed, not redistributed. Color palette is a subset, not full pack implementation. Studio originals use four additional palette definitions; only import approved brand tokens. No proprietary fonts, logo or reference images distributed.

## Optional installed skills (load if available, not new bundled MCP integrations)
- motion-html-presenter: motion-graphics-director, taste-presentation-quality, editable-pptx-export, animation-principles-director, threejs-engineer, cinematic-engine (only for actual HTML and compatible inputs).
- codex-slides-chat-companion: codex-slides-chat (workflow and host capability gate; local app separate).
- build-web-data-visualization: visualization-strategy-and-critique, testing-data-visualizations; choose additional statistical, Gantt, architecture, SVG/D3 or Three.js skills only if appropriate.
- Design plugin/connector tools: discover only when needed, inspect capability and data handling. No unrelated tools, no dummy invocation, no implied external collaboration.

Recorded during release: read motion-graphics-director, taste-presentation-quality, editable-pptx-export, codex-slides-chat, visualization-strategy-and-critique, testing-data-visualizations; GitHub MCP source retrieval and Plugin Creator used for update. These are distinct from actually running upstream software. Future project execution must report invoked skills and tools; no claims of independently spawned agents without actual agent capability.

## APEX V4 추가 소스
`apex-source-register.md`에 CloudAI-X/threejs-skills, iart-ai/motion-skills 및 관련 세 팩의 실제 GitHub MCP 조회 기록과 적용 범위를 관리한다.

## APEX V7.0.0 추가 소스 (Live Office Interactive Embed, MIT Attribution)
`apex87_live_office_embed.py`(`live-office-interactive-embed`)는 아래 MIT 라이선스 공개 프로젝트의 구조적 패턴과 M365/LTSC 상호작용 개념을 참조하되, 외부 소스나 VBA 바이너리를 복제 또는 번들링하지 않은 100% 클린룸 Python 및 HTML5/CSS3/SVG/JS 구현이다.

| 공식 원본 | 라이선스 | 참조 개념 및 호환 경계 | V7.0.0 클린룸 구현 (`apex87_live_office_embed.py`) |
|---|---|---|---|
| https://github.com/Krocean/PPHTML-BD | MIT | M365 PowerPoint `we:webextension`(`fa000000210`, `sdxcatalog`), `mc:AlternateContent` 및 PNG `mc:Fallback`, LTSC 외부 매니페스트 호환(`pphtml-job.json`), `<iframe>` 금지 원칙 | `build_interactive_pptx`, `inject_m365_fit_shim`, `validate_interactive_pptx`, `emit_ltsc_job_manifest(..., mode='pphtml')`; VBA `vbaProject.bin` 생성 0건, `MACRO_OPT_IN_EXTERNAL_ONLY` 정책 |
| https://github.com/Krocean/XLHTML-BD | MIT | M365 Excel `xl/webextensions` 및 `xl/drawings` `mc:AlternateContent` 임베딩, `veryHidden` 시트 Base64 청킹 및 `+` 8191자 초과 메모리 오류 회피 규칙, LTSC 매니페스트(`xlhtml-job.json`) | `build_interactive_xlsx`, `chunk_base64_for_excel`(`<= 32000`자 및 `+` 시작 시 `<= 8000`자 분할), `validate_interactive_xlsx`, `emit_ltsc_job_manifest(..., mode='xlhtml')`; 기존 시트 및 수식 보존, `.xlsm`/VBA 미생성 |
| https://github.com/Krocean/ppt-html-examples | MIT | 3D 원근 성과 스택 인터랙티브 슬라이드, What-If GoalSeek 시뮬레이터, M365 스테이지 좌표 보정 UX 패턴 | `render_paper_stack_3d_slide`, `render_whatif_goalseek_widget`, `compile_standalone_deck_html`; 외부 CDN/URL 0건, `<iframe>` 0건, WCAG 2.1 AA(`on_accent`/`on_highlight`) 준수 클린룸 위젯 |

- **보안 및 무매크로 경계**: 기본 실행 경로는 어떤 VBA 매크로 바이너리(`vbaProject.bin`, `.pptm`, `.xlsm`)도 생성하지 않으며, LTSC 매크로 도구체인 연동은 사용자가 별도 외부 환경에서 명시적으로 옵트인(`MACRO_OPT_IN_EXTERNAL_ONLY`)할 때만 생성된 `pphtml-job.json` 또는 `xlhtml-job.json`을 사용한다.
