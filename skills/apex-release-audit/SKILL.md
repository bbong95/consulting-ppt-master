---
name: apex-release-audit
description: "APEX 결과의 실제 렌더링, 데이터 차트, 브라우저 기능 및 증적 기반 최종 배포 QA를 담당한다."
---

## V6.1.0 제안서 레드팀 및 Bid Gates (B1~B8) 통합 검수 계약
V6.1.0 RFP 제안서 패키지 검수 시 기존 V6.0.0 `G1`~`G10` 게이트와 함께 `../consulting-ppt-master/references/v61-contract.md` 및 `../consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py`의 `run_proposal_red_team`과 `evaluate_proposal_release_gate`를 필수로 실행한다.
- **Bid Gates (B1~B8) 및 10대 산출물 검수**: `01_detailed_technical_proposal.pptx`~`10_proposal_quality_gate_report.json` 10대 산출물 일관성, 동어반복 0건, 가운뎃점 0건, 오프라인 HTML 외부 요청 0건, `[제안사 확인 필요]` 누락 0건, `PROPOSAL_KNOWLEDGE_BASE` 유출 0건을 확인한다.
- **Fail-Closed 판정**: 미증빙 제안사 항목이나 미검증 게이트가 존재하면 `SUBMISSION_READY`를 금지하고 `DRAFT_PENDING_VENDOR_EVIDENCE` 또는 `BLOCKED`로만 판정한다.

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

## RC6 최우선 실행 및 수락 계약
`../consulting-ppt-master/references/v60-rc6-contract.md`를 먼저 읽고 기존 모든 보호 계약을 유지한다. 정확한 원문 단위/위치/인용/문구 추적, 실제 PPTX-PDF 재생성, 프리미엄 선정본 PPTX/HTML 전체 재생성 대조 및 발표자 노트 검수를 적용한다. 이전 회귀 기록은 역사적 기록으로 유지하되 최신 전체 시험을 실행한다. 외부 환경 및 독립 리뷰 미검증은 최종판 승인 금지.
# APEX V4.1 Release Audit
`../consulting-ppt-master/references/apex-4.1-contract.md` 및 `release-evidence-v41-guide.md`를 읽는다. 실제 최종 PPTX/HTML/PDF 해시를 기록. `scripts/audit_pptx.py` 정적 검사 및 실제 PDF 렌더. 전 슬라이드 원본 크기·축소 이미지, 한글, 겹침, 잘림, 라벨 대비, 축, 보호 객체, 페이지 순서, 직접 편집 가능성을 검토한다. 모든 객체를 실제 이동해 본 시험 및 Microsoft PowerPoint 실행은 별도 검증. 템플릿 보호 대상과 위치/종횡비/원본 그림 해시 및 크롭·회전 검증. `scripts/template_snapshot_v41.py` 사용; 상속과 그룹·CI·텍스트 보호는 별도 실제 비교. 7장 데모의 `scripts/apex_browser_qa.py`는 데모 전용이며 실제 사용자 프로젝트의 별도 브라우저 테스트를 작성해 오프라인 네트워크 0, D3 실제 데이터 마크, 툴팁, 흐름, 모션 on/off, reduced-motion, 키보드, 화면 크기, overflow, 종료 프레임을 시험. content-load 시험을 file:// 직접 실행으로 부르지 않는다. 결함 수정 후 전수 재렌더 및 최종 파일 재검증. `release-evidence-v41.json` 작성 후 `python scripts/release_gate_v41.py evidence.json --output gate-result.json` 필수. 종료코드 2 또는 증적 미검증이면 최종 배포 차단하고 DRAFT로만 제공. 종료코드 0도 심미성·수주 보증 아님. 실제 검증하지 않은 PASS, 데모 QA 재사용 금지.

## V4.2 필수 연계
`../consulting-ppt-master/references/apex-4.2-image-contract.md` 및 `apex-image-art-director` 적용. 생성 hero asset 실제 사용, 개별 이미지/편집형 정보 분리, 모델·출처·해시 및 시각 검수. G7과 기존 V4.1 검사 둘 다 실제 실행.

## V4.3 연계
`../consulting-ppt-master/references/apex-4.3-layer-contract.md` 및 `apex-layered-infographic` 적용. L1/L2/L3 분리와 실제 G8 구조 검사 추가. 기존 G1~G7 검증은 유지.


## V5.0 구성 우선 연계
`../consulting-ppt-master/references/apex-5.0-composition-contract.md` 및 `apex-composition-director` 적용. 이미지와 텍스트의 시각적 결합을 실제 렌더에서 검토하고, G9를 G1~G8과 함께 실행한다. 미검증은 DRAFT.
