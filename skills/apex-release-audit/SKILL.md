---
name: apex-release-audit
description: "APEX 결과의 실제 렌더링, 데이터 차트, 브라우저 기능 및 증적 기반 최종 배포 QA를 담당한다."
---
# APEX V4.1 Release Audit
`../consulting-ppt-master/references/apex-4.1-contract.md` 및 `release-evidence-v41-guide.md`를 읽는다. 실제 최종 PPTX/HTML/PDF 해시를 기록. `scripts/audit_pptx.py` 정적 검사 및 실제 PDF 렌더. 전 슬라이드 원본 크기·축소 이미지, 한글, 겹침, 잘림, 라벨 대비, 축, 보호 객체, 페이지 순서, 직접 편집 가능성을 검토한다. 모든 객체를 실제 이동해 본 시험 및 Microsoft PowerPoint 실행은 별도 검증. 템플릿 보호 대상과 위치/종횡비/원본 그림 해시 및 크롭·회전 검증. `scripts/template_snapshot_v41.py` 사용; 상속과 그룹·CI·텍스트 보호는 별도 실제 비교. 7장 데모의 `scripts/apex_browser_qa.py`는 데모 전용이며 실제 사용자 프로젝트의 별도 브라우저 테스트를 작성해 오프라인 네트워크 0, D3 실제 데이터 마크, 툴팁, 흐름, 모션 on/off, reduced-motion, 키보드, 화면 크기, overflow, 종료 프레임을 시험. content-load 시험을 file:// 직접 실행으로 부르지 않는다. 결함 수정 후 전수 재렌더 및 최종 파일 재검증. `release-evidence-v41.json` 작성 후 `python scripts/release_gate_v41.py evidence.json --output gate-result.json` 필수. 종료코드 2 또는 증적 미검증이면 최종 배포 차단하고 DRAFT로만 제공. 종료코드 0도 심미성·수주 보증 아님. 실제 검증하지 않은 PASS, 데모 QA 재사용 금지.

## V4.2 필수 연계
`../consulting-ppt-master/references/apex-4.2-image-contract.md` 및 `apex-image-art-director` 적용. 생성 hero asset 실제 사용, 개별 이미지/편집형 정보 분리, 모델·출처·해시 및 시각 검수. G7과 기존 V4.1 검사 둘 다 실제 실행.

## V4.3 연계
`../consulting-ppt-master/references/apex-4.3-layer-contract.md` 및 `apex-layered-infographic` 적용. L1/L2/L3 분리와 실제 G8 구조 검사 추가. 기존 G1~G7 검증은 유지.


## V5.0 구성 우선 연계
`../consulting-ppt-master/references/apex-5.0-composition-contract.md` 및 `apex-composition-director` 적용. 이미지와 텍스트의 시각적 결합을 실제 렌더에서 검토하고, G9를 G1~G8과 함께 실행한다. 미검증은 DRAFT.
