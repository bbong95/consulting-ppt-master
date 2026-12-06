---
name: design-profile-director
description: "12개 주제 카테고리(CAT-01~CAT-12) 및 72개 디자인 프로파일(D01~D72) Visual DNA 매트릭스 기반 멀티 프로파일 페어링, 8종 WCAG 2.1 AA 대비 및 CVD 색각이상 분리 검증, 72프로파일 쇼케이스(HTML/PPTX), DESIGN.md 및 studio_theme 내보내기."
---

# 12카테고리 72프로파일 Visual DNA 디자인 디렉터 (`design-profile-director`, APEX V7.0.0)

## 1. 개요 및 자산 파일
`apex83_design_profiles.py`, `references/design-profiles-catalog.json`(`schema: "apex-design-profiles-v70"`, `version: "7.0.0"`), `references/elite-design-profiles.json`은 제안서, 컨설팅 보고서, 사업관리(PM) 산출물, 산업 도메인별 발표 덱을 위한 12개 주제 카테고리 및 72개 Visual DNA 프로파일(`D01`~`D72`) 체계를 제공한다.
- 기존 `D01`~`D10` 프로파일의 ID, 명칭, 의도, 구도, 테마 및 `elite-design-profiles.json` 상위 키(`status`, `palette`, `canvas`, `fonts`, `profiles`)는 100% 하위 호환을 유지하여 `build_gallery.py`, `check_design_plan.py`, `test_apex58`이 그대로 동작한다.
- 고객사 승인 마스터 PPTX 또는 지정 CI가 있는 경우 고객 템플릿 보호 계약(`template_pptx`)이 기본 프로파일보다 최우선한다.

---

## 2. 12개 주제 카테고리 (`CAT-01` ~ `CAT-12`) 및 Visual DNA 차별화

| 카테고리 ID | 영문 주제명 | 한국어 주제 영역 | 프로파일 범위 | 대표 `chrome_style` |
|---|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | 핵심 컨설팅 및 임원 전략 | `D01` ~ `D10` | `editorial_bar` |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | 공공 부문 거브테크 및 RFP 입찰 | `D11` ~ `D16` | `institutional_band` |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | 엔터프라이즈 클라우드 및 개발 인프라 | `D17` ~ `D22` | `blueprint_grid` |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | 인공지능 딥테크 및 사이버네틱스 | `D23` ~ `D28` | `corner_laser` |
| `CAT-05` | Finance, Banking, Fintech & IR | 금융 은행 핀테크 및 투자자 IR | `D29` ~ `D34` | `financial_ledger` |
| `CAT-06` | Editorial, Publishing, Media & Research | 에디토리얼 출판 미디어 및 연구 | `D35` ~ `D40` | `editorial_masthead` |
| `CAT-07` | SaaS, Product & Workspace Design | SaaS 프로덕트 및 워크스페이스 | `D41` ~ `D46` | `bento_rounded` |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | 헬스케어 바이오 제약 및 생명과학 | `D47` ~ `D51` | `clinical_capsule` |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | 제조 모빌리티 에너지 및 산업 | `D52` ~ `D57` | `brutalist_frame` |
| `CAT-10` | Commerce, Retail, Brand & Agency | 커머스 리테일 브랜드 및 에이전시 | `D58` ~ `D62` | `agency_split` |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | 데이터 시각화 BI 및 임원 대시보드 | `D63` ~ `D67` | `cockpit_hud` |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | 아트 디렉션 시그니처 및 감성 연출 | `D68` ~ `D72` | `aurora_ribbon` / `mondrian_signature` |

### Visual DNA (`visual_dna`) 및 다양성 정량 기준 (`DIVERSITY_THRESHOLDS`)
모든 72개 프로파일은 고유한 색상, 크롬 기하 구조, 그리드, 서체 조합을 갖도록 강제한다.
- **`visual_dna` 필수 키**: `chrome_style`, `header_layout`, `card_style`, `corner_radius_pt`, `border_width_pt`, `accent_motif`, `grid_system`, `bg_motif`
- **`typography` 필수 키**: `heading_font`, `body_font`, `mono_font`, `title_weight`, `tracking` (전 프로파일 Pretendard CJK 지원)
- **`recommended_patterns`**: `references/visual-patterns.json` (`P01`~`P60`) 중 프로파일당 3~6개 패턴을 결합하여 60종 전체 패턴을 커버한다.
- **정량 다양성 검증 (`validate_catalog`)**: 고유 배경색 `>= 55`, 고유 강조색 `>= 55`, 고유 `chrome_style >= 12`, 고유 `grid_system >= 6`, 고유 `elevation >= 8`, 고유 폰트 페어링 `>= 8`, 중복 `(bg, accent, chrome_style)` 0건.

---

## 3. 멀티 프로파일 덱 페어링 (`pair-for-proposal`) 및 렌더 명세
단일 프로파일로 전체 덱을 획일화하지 않고, 입찰 제안서의 장표 역할에 따라 조화로운 프로파일 조합을 자동 추천한다.
- **표지 및 간지 (Cover / Divider)**: 임팩트 있는 다크 또는 시그니처 프로파일(`D03`, `D10`, `D11` 등 도메인 맞춤형)
- **수주 전략 및 경영진 요약 (Strategy)**: 명확한 여백과 타이포그래피 위계(`D01`, `D07`, `D12` 등)
- **기술 아키텍처 및 보안 (Technical Architecture)**: 정밀 그리드와 구조화된 다크/블루프린트(`D04`, `D06`, `D17`~`D28`)
- **데이터 분석 및 비용 (Data / Cost)**: 고가독성 수치 및 표 중심 테마(`D02`, `D05`, `D63`~`D67`)
- **사업관리 및 일정 (Program Management)**: WBS, R&R, 마일스톤 명확화 프로파일(`D09`, `D13` 등)
- **`resolve_profile_render_spec(profile_id)`**: `palette`(`on_accent`, `on_highlight` 포함), `typography`, `visual_grammar`, `visual_dna`, `recommended_patterns`, `chart_series_colors`, `contrast`를 반환해 `apex85` 및 `apex86`에 전달한다.

---

## 4. WCAG 2.1 AA 8종 대비, CVD 분리 및 프로파일 계약
모든 72개 프로파일(`D01`~`D72`)은 `check_profile_contrast()` 및 `validate` 명령으로 아래 기준을 전수 검증한다.
- **필수 10개 HEX 색상 토큰**: `bg`, `surface`, `ink`, `muted`, `line`, `accent`, `accent_secondary`, `highlight`, `on_accent`, `on_highlight` (유효한 6자리 `#RRGGBB`)
- **WCAG 2.1 AA 8종 대비 `>= 4.5:1` 필수**: `ink_on_bg`, `ink_on_surface`, `muted_on_bg`, `muted_on_surface`, `on_accent_on_accent`, `on_highlight_on_highlight`, `accent_on_bg`, `accent_on_surface` (실패 0건)
- **색각이상(CVD) 분리 검증 (`check_profile_cvd`)**: Deuteranopia 및 Protanopia 시뮬레이션 기준 `accent`, `accent_secondary`, `highlight` 간 CIELAB Delta-E `>= 15.0` 보장
- **안전 전경색 헬퍼**: `safe_text_color(bg_hex, preferred_fg=None, min_ratio=4.5)`
- **`studio_theme.py` 연동**: `load_profile_palette(profile_id)`로 8개 `ROLES`(`bg`, `ink`, `muted`, `line`, `accent`, `alt`, `soft`, `hot`)를 즉시 로드한다.

---

## 5. 72프로파일 쇼케이스, CLI 실행 및 내보내기
- `build_profile_showcase_html(out_html)`은 외부 네트워크 요청 0건의 오프라인 인터랙티브 갤러리(카테고리/테마/검색 필터, 실시간 WCAG 대비 표시, 프로파일별 미니 와이어프레임 미리보기)를 생성한다.
- `build_profile_showcase_pptx(out_pptx)`는 12개 카테고리별 미니 슬라이드 기하(`chrome_style`, `corner_radius_pt`, `border_width_pt`, `grid_system`, 폰트, 색상)를 비교할 수 있는 편집형 쇼케이스 PPTX를 생성한다.

```bash
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py list --category CAT-02
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py categories
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py show D11
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py recommend public_cloud --top-k 5
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py pair-for-proposal public_cloud --rfp-title "공공 클라우드 전환"
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py validate
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py showcase --out-dir ./out_showcase
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py export-design-md D11 --output DESIGN.md
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py export-studio-theme D11 --output studio_theme.json
```
