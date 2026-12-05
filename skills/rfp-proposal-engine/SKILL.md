---
name: rfp-proposal-engine
description: "15대 엔진 기반 RFP 전수 분석, 요구사항 분해, 수주 전략, 10항목 상세 제안, 레드팀 검수, Bid Gates B1~B8 및 G1~G10 통합 입찰 제안서 제작 워크플로."
---

# RFP-to-Proposal 15대 통합 엔진 (`rfp-proposal-engine`)

## 1. 개요 및 모듈 구성
V6.1.0 RFP 제안 통합 엔진은 기존 V6.0.0 시각, 편집, 게이트 무결성(`apex56`~`apex79`) 위에 입찰 제안 전 과정을 15개 전문 엔진으로 통합한다.
- **`../consulting-ppt-master/scripts/apex80_rfp_proposal_intel.py`** (Engines 1~5): RFP 전수 분석, 원자적 요구사항 분해 및 10항목 대응 설계, 평가기준 실측, 입찰 컴플라이언스 및 무창작 분류, 수주 전략 수립.
- **`../consulting-ppt-master/scripts/apex81_proposal_kb_builder.py`** (Engines 6~10): 13폴더 `PROPOSAL_KNOWLEDGE_BASE/` 구축 및 보안 감사, 6대 도메인 기술 제안, 방법론 계획, 제안사 증빙 검증, 공수 및 비용 산정 계획.
- **`../consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py`** (Engines 11~15 + 통합 CLI): 상세 제안서 및 요약서 작성, 양방향 추적표 및 평가매핑표 생성, 편집형 PPTX 및 오프라인 모션 HTML 제작, 독립 레드팀 검수, Fail-Closed 품질 게이트 및 10대 산출물 패키지 생성.
- **`../consulting-ppt-master/scripts/apex83_design_profiles.py`**: 12개 주제 카테고리(`CAT-01`~`CAT-12`) 및 72개 디자인 프로파일(`D01`~`D72`) 멀티 프로파일 페어링 지원.

---

## 2. 7단계 RFP-to-Proposal 표준 워크플로
1. **1단계 RFP 전수 파싱 (`analyze_rfp_full`)**: PDF, HWP, HWPX, XLSX, MD, TXT 원문의 본문, 표, 중첩 목록, 각주, 붙임/별첨을 파싱하여 9개 구조화 도메인과 누락, 충돌, 모호성을 추출한다.
2. **2단계 원자적 요구사항 분해 및 10항목 설계 (`decompose_requirements_deep`)**: 모든 요구사항을 `SUB-001` 이상 원자적 세부조건으로 분해해 원문 `source_id`, `section`, `origin_type`에 결합하고, 10항목 대응 청사진을 생성한다.
3. **3단계 평가기준 실측 및 수주 전략 (`analyze_evaluation_criteria`, `build_proposal_strategy`)**: RFP 원문의 실제 배점만을 사용해 평가위원 판단 질문, 대응 방안, Win Theme, 발주처 CSF를 도출한다.
4. **4단계 지식베이스 검색 및 증빙 검증 (`query_proposal_kb`, `verify_vendor_evidence`)**: `PROPOSAL_KNOWLEDGE_BASE/`에서 유효한 과거 자산만 조회하고, 미확인 제안사 증빙은 `[제안사 확인 필요]` 목록으로 자동 분리한다.
5. **5단계 기술, 방법론, 공수 설계 (`build_technical_proposal`, `build_methodology_plan`, `build_cost_resource_plan`)**: 사업 유형별 도메인 아키텍처, WBS, 역할 분담, 테스트 및 인수인계 계획을 수립하며 외부 공식 출처를 `ExternalReferenceRegistry`에 분리 기록한다.
6. **6단계 멀티 프로파일 결합 및 10대 산출물 생성 (`generate_proposal_package`)**: 역할별 디자인 프로파일 페어링과 한국어 카피라이팅 규칙(가운뎃점 금지, 원문 수치 보존)을 적용해 10대 산출물을 생성한다.
7. **7단계 레드팀 검수 및 Fail-Closed 게이트 (`run_proposal_red_team`, `evaluate_proposal_release_gate`)**: Bid Gates `B1`~`B8`과 Cross-Gates `G1`~`G10`을 평가하여 `SUBMISSION_READY`, `DRAFT_PENDING_VENDOR_EVIDENCE`, `BLOCKED` 중 하나로 엄격 판정한다.

---

## 3. 9개 RFP 전수 분석 도메인
`analyze_rfp_full`은 다음 9개 도메인과 함께 `omissions`(누락), `conflicts`(충돌), `ambiguities`(모호성)를 반드시 추출한다.
1. `project_overview`: 사업명, 목적, 기간, 예산, 범위
2. `as_is_status`: 현행 시스템, 업무 현황, 문제점
3. `requirements`: 요구사항 ID, 명칭, 정의, 세부조건, `source_id`, 위치(`section`)
4. `deliverables`: 제출 대상 산출물, 작성 기준, 제출 일정
5. `technical_conditions`: 아키텍처, 기술 표준, 성능 지표, 보안 요구
6. `contract_conditions`: 검사 기준, 인수인계, 하자보수 조건
7. `evaluation_criteria`: 평가항목, 실제 배점, 평가방법 (`demo_mode=False`에서 배점 미기재 시 `UNSPECIFIED_IN_RFP` 처리 및 임의 가중치 차단)
8. `writing_guidelines`: RFP 지정 목차, 규격, 분량, 제출방법
9. `constraints`: 필수 준수조건, 제한 및 예외사항

---

## 4. 요구사항 10항목 대응 청사진 및 동어반복(Parrot) 금지
모든 요구사항 응답은 단순 RFP 복붙을 금지(`detect_rfp_parrot` 검출)하며, 다음 10항목을 반드시 포함한다.
1. 요구사항 이해
2. 제안 전략
3. 세부 수행방안
4. 적용 기술 및 방법론
5. 단계별 수행절차
6. 담당 역할 및 책임
7. 산출물
8. 검증 및 완료 기준
9. 기대효과
10. 원문 요구사항 대응 근거

---

## 5. Zero-Fabrication 및 `[제안사 확인 필요]` 원칙
`classify_proposal_claims`는 모든 제안 문장을 `RFP_FACT`, `PROPOSAL_APPROACH`, `ASSUMPTION`, `UNCONFIRMED`, `VENDOR_EVIDENCE_REQUIRED` 5종으로 분류한다. 아래 7개 영역에서 검증된 KB 증빙이 없는 항목은 절대 창작하지 않고 `[제안사 확인 필요]`와 필요 증빙서류를 명시한다.
- 수행실적 (실적증명서)
- 투입인력 및 경력 (경력증명서, 자격증 사본)
- 보유 특허 및 인증 (특허등록증, 인증서 사본)
- 보유 제품 및 솔루션 (제품 규격서, 저작권/총판 증명)
- 확정 사업비 및 견적 (공식 견적서, 단가 산출내역)
- 협력사 및 공급사 (협력사 확약서, 공급 확약서)
- 법적 확약 및 계약상 보증사항 (확약서, 이행보증 조건)

또한 RFP 지정 목차가 최우선이며 임의의 슬라이드 수 상한을 두지 않는다. 상세 제안서, 발표자료, 증빙자료의 역할은 엄격히 분리한다.

---

## 6. Bid Gates (B1 ~ B8) 및 V6.0.0 Cross-Gates (G1 ~ G10)
- **B1 (전수 파싱 및 추적성)**: 9개 도메인 및 본문, 표, 각주, 붙임 원문 위치와 `SUB-*` 세부조건 100% 연결.
- **B2 (평가기준 실측 정합성)**: 가짜/임의 배점 생성 0건, 실제 배점 기반 장표 비중 및 전략 연결.
- **B3 (10항목 대응 및 동어반복 차단)**: 요구사항별 10항목 구비, `detect_rfp_parrot` 동어반복 차단.
- **B4 (지침 및 역할 분리)**: RFP 지정 목차 우선, 무제한 장표 허용, 상세 제안서/발표자료/증빙 분리.
- **B5 (Zero-Fabrication 준수)**: 7대 제안사 사실 영역 미증빙 항목 전원 `[제안사 확인 필요]` 표기.
- **B6 (KB 보안 및 신선도)**: 만료/도메인 불일치 재사용 차단, `.gitignore` 및 `scan_public_repo_leak` 유출 0건.
- **B7 (카피 및 대비)**: 신규 한국어 텍스트 가운뎃점 0건, 선택 디자인 프로파일 WCAG AA 대비(4.5:1 이상) 준수.
- **B8 (레드팀 및 산출물 정합성)**: 10대 산출물 간 수치, 일정, REQ-ID 일관성 및 독립 레드팀 통과.
- **G1 ~ G10**: V6.0.0 원문 추적(G1), 텍스트 일치(G2), 평가기준(G3), 수식(G4), 폰트/COM(G5), 렌더 가림/WCAG(G6), 생성 이미지(G7), 오프라인 HTML(G8), 비전 검수(G9), 보안/SBOM/감사원장(G10) 통합 적용.

---

## 7. 10대 필수 산출물 및 CLI 명령
`apex82_proposal_deliverables_gate.py run` 실행 시 출력 디렉터리에 아래 10대 산출물을 생성한다.
1. `01_detailed_technical_proposal.pptx` (및 `.md`)
2. `02_executive_summary.md`
3. `03_bid_presentation.pptx`
4. `04_offline_motion_deck.html`
5. `05_presenter_script.md`
6. `06_requirement_traceability_matrix.csv` (및 `.json`)
7. `07_evaluation_mapping_table.csv` (및 `.json`)
8. `08_vendor_required_evidence.md` (및 `.json`)
9. `09_evaluator_predicted_qa.md` (및 `.json`)
10. `10_proposal_quality_gate_report.json` (및 `.md`)

```bash
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py analyze <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py decompose <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py evaluate <rfp_path>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-init <kb_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-audit <kb_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py run <rfp_path> --out <out_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py gate <out_dir>
```

상세 계약은 `../consulting-ppt-master/references/v61-contract.md` 및 `../consulting-ppt-master/templates/rfp-master-prompt-v61.md`를 참조한다.
