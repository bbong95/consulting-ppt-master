# APEX 추가 레퍼런스 (2026-12-02)
기존 V3 `external-reference-register.md` 보존. 이전 7개 외부 디자인 소스 및 DesignBookmark 모션은 레퍼런스/원리 적용으로 한정. 다음 GitHub MCP 조회 결과를 반영했다.

| 공식 원본 | 확인한 내용 | 적용 | 실행 범위 |
|---|---|---|---|
| https://github.com/CloudAI-X/threejs-skills | README a20a35bbb9c4d2cff145b55df2f8fc15d0d550c9; fundamentals SKILL 85c223750c222dc91edd2c08383a6b3f7e7b85fe; upstream README r186 기준 | 버전 일치, renderer/camera resize, GPU 실패 fallback, disposal 원리 | Three.js 미설치·미검증; 기본 3D 제외 |
| https://github.com/iart-ai/motion-skills | README eb4179796a45778e4d21369bd75718b05ced47e2; 56 skills / 19 packs라고 원본 명시 | motion brief, render-and-verify, easing 및 의미 기반 애니메이션 | 허브/전체 19팩 설치 또는 MCP 동작 주장 금지 |
| https://github.com/iart-ai/data-animation-skills | README 824b2e9f96b7dfd6e802c72227ec83eefe9ea4a2 | 수치 보존, 차트 공개, 도넛·흐름 hover | 독립 D3 구현 |
| https://github.com/iart-ai/web-animation-skills | README 0f7725c4d929044ca05ca93b4b0747fae2e85c26 | SVG 모션, micro-interaction, reduced-motion | 독립 D3/CSS 구현; GSAP/Lottie 미번들 |
| https://github.com/iart-ai/motion-design-skills | README 006b7f64881cf78c0a224424a06a8f9047c678cb | 목적 있는 pacing, shot composition, easing, hierarchy | 독립 구현; AE/Remotion 미실행 |
| https://d3js.org/ | 로컬 내장 D3.js 3.5.6 (runtime 확인), D3-LICENSE.txt 동봉 | actual D3 DOM/data binding/scales/transition | browser QA 확인; 최신 D3 미번들 |

관련 자료를 참고하되 외부 제품의 코드/로고/유료 콘텐츠를 임의 복제하지 않는다. 별도 연결·설치가 필요한 원본 MCP는 실제 연결 후 사용한다. 이 릴리스는 2D 디자인 우선이며 실제 Three.js 소스와 라이브러리를 설치한 릴리스가 아니다.
