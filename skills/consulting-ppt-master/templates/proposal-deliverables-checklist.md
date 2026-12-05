# V6.1.0 제안서 10대 산출물 및 게이트 점검 체크리스트

- **적용 버전**: APEX V6.1.0 (`apex80`, `apex81`, `apex82`, `apex83`)
- **최종 판정 상태**: `SUBMISSION_READY` / `DRAFT_PENDING_VENDOR_EVIDENCE` / `BLOCKED`
- **원칙**: 미확인 또는 미검증 항목을 `PASS`로 표기하지 않는다 (Fail-Closed).

---

## 1. 10대 필수 산출물 확인표

| 번호 | 산출물 파일명 | 필수 확인 항목 | 상태 | 비고 |
|---|---|---|---|---|
| 01 | `01_detailed_technical_proposal.pptx` (및 `.md`) | 요구사항 10항목 청사진 반영, 동어반복(Parrot) 0건, 편집형 PPTX | [ ] | |
| 02 | `02_executive_summary.md` | Win Theme, 발주처 CSF, 핵심 아키텍처 및 수행방안 요약 | [ ] | |
| 03 | `03_bid_presentation.pptx` | RFP 목차 준수, Pretendard 서체, 네이티브 도형/표, 멀티 프로파일 적용 | [ ] | |
| 04 | `04_offline_motion_deck.html` | 외부 HTTP/CDN 요청 0건, 키보드 내비게이션, 요구사항 추적 뷰 동작 | [ ] | |
| 05 | `05_presenter_script.md` | 장표별 발표 시간 배분, 핵심 강조 포인트 및 근거 수치 일치 | [ ] | |
| 06 | `06_requirement_traceability_matrix.csv` (+ `.json`) | 모든 REQ-ID 및 `SUB-001` 이상 원자적 세부조건 100% 양방향 매핑 | [ ] | |
| 07 | `07_evaluation_mapping_table.csv` (+ `.json`) | 평가항목, 실제 RFP 배점(`UNSPECIFIED_IN_RFP` 구분), 대응 장표 연결 | [ ] | |
| 08 | `08_vendor_required_evidence.md` (+ `.json`) | 모든 미확인 제안사 항목에 `[제안사 확인 필요]` 및 필수 증빙서류 명시 | [ ] | |
| 09 | `09_evaluator_predicted_qa.md` (+ `.json`) | 고배점 항목, 누락/모호성, 기술 타당성 기반 예상 질의 및 방어 답변 | [ ] | |
| 10 | `10_proposal_quality_gate_report.json` (+ `.md`) | Red Team, Bid Gates B1~B8, Cross-Gates G1~G10 실측 판정 기록 | [ ] | |

---

## 2. Bid Gates (B1 ~ B8) 및 V6.0.0 Cross-Gates (G1 ~ G10) 점검표

### Bid Gates (B1 ~ B8)
- [ ] **B1 (RFP 전수 파싱 및 추적성)**: 9개 도메인 추출 완료, 본문/표/각주/붙임 원문 `source_id` 및 `SUB-*` 세부조건 100% 추적 확인
- [ ] **B2 (평가기준 실측 및 전략 정합성)**: 가짜/임의 배점 생성 0건, 평가위원 질문과 장표 비중 일치
- [ ] **B3 (10항목 상세 제안 및 동어반복 차단)**: 요구사항별 10항목 청사진 완비, `detect_rfp_parrot` 동어반복 차단 0건
- [ ] **B4 (지침 및 역할 분리 준수)**: RFP 지정 목차 우선 적용, 임의 슬라이드 수 상한 금지, 상세/발표/증빙 역할 분리
- [ ] **B5 (Zero-Fabrication 및 `[제안사 확인 필요]`)**: 허구 실적/인력/인증/솔루션/견적/협력사/법적확약 0건, 미증빙 항목 전원 태깅
- [ ] **B6 (지식베이스 보안 및 재사용 신선도)**: 과거 제안서 만료/불일치 차단, `.gitignore` 및 `scan_public_repo_leak` PII/비밀정보 유출 0건
- [ ] **B7 (한국어 전문 카피 및 디자인 대비)**: 신규 한국어 텍스트 가운뎃점(U+00B7, U+318D, U+30FB) 0건, 선택 프로파일(`D01`~`D72`) WCAG AA 4.5:1 이상 준수
- [ ] **B8 (레드팀 및 산출물 교차 일관성)**: 10대 산출물 간 수치, 일정, REQ-ID, 장표 번호 불일치 0건

### V6.0.0 Cross-Gates (G1 ~ G10) 연동
- [ ] **G1~G3**: 원문 인벤토리 및 양방향 추적성(G1), 출력 텍스트 일치(G2), 평가기준 매핑(G3)
- [ ] **G4~G6**: Excel 수식/단위 무결성(G4), Pretendard 폰트 및 Office 조판(G5), 렌더 가림/WCAG 대비(G6)
- [ ] **G7~G10**: 생성 이미지 provenance(G7), 오프라인 HTML `file://` 검증(G8), 비전 검수 및 PPT COM(G9), 보안 퍼징/SBOM/해시 감사원장(G10)
