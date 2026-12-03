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
