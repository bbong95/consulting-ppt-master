---
name: design-profile-director
description: "12개 주제 카테고리(CAT-01~CAT-12) 및 72개 디자인 프로파일(D01~D72) 매트릭스 기반 제안서 멀티 프로파일 페어링, WCAG AA 명도 대비 검증, DESIGN.md 및 studio_theme 내보내기."
---

# 12카테고리 72프로파일 디자인 디렉터 (`design-profile-director`)

## 1. 개요 및 자산 파일
`apex83_design_profiles.py`와 `references/design-profiles-catalog.json`(`schema: "apex-design-profiles-v61"`, `version: "6.1.0"`)은 제안서, 컨설팅 보고서, 산업 도메인별 발표 덱을 위한 12개 주제 카테고리 및 72개 디자인 프로파일(`D01`~`D72`) 체계를 제공한다.
- 기존 `D01`~`D10` 프로파일의 ID, 명칭, 의도, 구도, 테마 및 `elite-design-profiles.json` 상위 구조는 100% 하위 호환을 유지하여 `build_gallery.py` 및 `check_design_plan.py`가 그대로 동작한다.
- 고객사 승인 마스터 PPTX 또는 명시된 고객 CI가 있는 경우 고객 템플릿 보호 규칙이 기본 프로파일보다 최우선한다.

---

## 2. 12개 주제 카테고리 (`CAT-01` ~ `CAT-12`) 및 72개 프로파일 (`D01` ~ `D72`)

| 카테고리 ID | 영문 주제명 | 한국어 주제 영역 | 프로파일 범위 |
|---|---|---|---|
| `CAT-01` | Core Consulting & Executive Strategy | 핵심 컨설팅 및 임원 전략 | `D01` ~ `D10` |
| `CAT-02` | Public Sector, Gov-Tech & RFP Bidding | 공공 부문 거브테크 및 RFP 입찰 | `D11` ~ `D16` |
| `CAT-03` | Enterprise Cloud, DevTools & Infrastructure | 엔터프라이즈 클라우드 및 개발 인프라 | `D17` ~ `D22` |
| `CAT-04` | AI, Deep-Tech & Cybernetic Systems | 인공지능 딥테크 및 사이버네틱스 | `D23` ~ `D28` |
| `CAT-05` | Finance, Banking, Fintech & IR | 금융 은행 핀테크 및 투자자 IR | `D29` ~ `D34` |
| `CAT-06` | Editorial, Publishing, Media & Research | 에디토리얼 출판 미디어 및 연구 | `D35` ~ `D40` |
| `CAT-07` | SaaS, Product & Workspace Design | SaaS 프로덕트 및 워크스페이스 | `D41` ~ `D46` |
| `CAT-08` | Healthcare, Bio-Pharma & Life Sciences | 헬스케어 바이오 제약 및 생명과학 | `D47` ~ `D51` |
| `CAT-09` | Manufacturing, Mobility, Energy & Industrial | 제조 모빌리티 에너지 및 산업 | `D52` ~ `D57` |
| `CAT-10` | Commerce, Retail, Brand & Agency | 커머스 리테일 브랜드 및 에이전시 | `D58` ~ `D62` |
| `CAT-11` | Data Visualization, BI & Executive Dashboards | 데이터 시각화 BI 및 임원 대시보드 | `D63` ~ `D67` |
| `CAT-12` | Atmospheric, Tactile & Signature Art Direction | 아트 디렉션 시그니처 및 감성 연출 | `D68` ~ `D72` |

---

## 3. 멀티 프로파일 덱 페어링 (`pair-for-proposal`)
단일 프로파일로 전체 덱을 획일화하지 않고, 입찰 제안서의 장표 역할에 따라 조화로운 프로파일 조합을 자동 추천한다.
- **표지 및 간지 (Cover / Divider)**: 임팩트 있는 다크 또는 시그니처 프로파일(`D03`, `D10`, `D11` 등 도메인 맞춤형)
- **수주 전략 및 경영진 요약 (Strategy)**: 명확한 여백과 타이포그래피 위계(`D01`, `D07`, `D12` 등)
- **기술 아키텍처 및 보안 (Technical Architecture)**: 정밀 그리드와 구조화된 다크/블루프린트(`D04`, `D06`, `D17`~`D28`)
- **데이터 분석 및 비용 (Data / Cost)**: 고가독성 수치 및 표 중심 라이트 테마(`D02`, `D05`, `D63`~`D67`)
- **사업관리 및 일정 (Program Management)**: WBS, R&R, 마일스톤 명확화 프로파일(`D09`, `D13` 등)

---

## 4. WCAG AA 명도 대비 및 프로파일 계약
모든 72개 프로파일(`D01`~`D72`)은 다음 구조를 충족해야 하며 `validate` 명령으로 자동 검증된다.
- 유효한 6자리 HEX 색상 코드(`#RRGGBB`): `bg`, `surface`, `ink`, `muted`, `line`, `accent`, `accent_secondary`, `highlight`
- **WCAG 2.1 AA 명도 대비 필수**: `ink` on `bg` 대비 `>= 4.5:1`, `ink` on `surface` 대비 `>= 4.5:1` (실패 0건)
- `typography`, `visual_grammar`(`grid_columns`, `elevation`, `border_style`, `chart_style`, `dos`, `donts`), `target_domains`, `recommended_slide_roles`, `proposal_sections`, `source_lineage` 필수 보유.

---

## 5. CLI 실행 및 내보내기 (`DESIGN.md` / `studio_theme`)
```bash
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py list --category CAT-02
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py categories
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py show D11
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py recommend public_cloud --top-k 5
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py pair-for-proposal public_cloud --rfp-title "공공 클라우드 전환"
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py validate
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py export-design-md D11 --output DESIGN.md
python skills/consulting-ppt-master/scripts/apex83_design_profiles.py export-studio-theme D11 --output studio_theme.json
```
