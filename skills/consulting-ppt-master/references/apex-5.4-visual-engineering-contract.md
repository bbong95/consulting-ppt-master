# APEX V5.4.0 — SEMANTIC VISUAL ENGINEERING / 실제 구도·상태·이미지 정박
기존 V5.3.0, 29개 전문 스킬, 12종 기본 구조, 60종 패턴, G1~G10 및 원문·CI 보호를 보존한다. 본 버전은 독립적인 콘텐츠 분석, 이미지 모델 실행, 미학 평가를 자동 완료로 간주하지 않는다. 지원되는 비잠금 9종 레이아웃에서 실제 3개 후보 제작 및 렌더링을 수행하는 경로를 확대한다. 나머지 복잡한 장표는 기존 12종·60종 및 자유 좌표 경로를 사용한다.

## 1. 콘텐츠 엔지니어링
원문 유형과 의사결정 목적을 먼저 분류하고 사용자의 실제 파일, 원문 인용, 페이지/셀/절, 예외, 핵심 수치의 단위와 분모를 검증한다. RFP: 평가항목→판단질문→수행방법→입증/검수→산출물 및 위험. 경영전략: 판단→대안→경제성·전제→의사결정. 교육: 학습목표→개념→사례→확인. 연구·재무: 방법→실제 데이터→결과→한계. 임의 실적·우위·효과·수치 금지. 판단과 주장은 연결하되 사실·제안·예시·추론을 구분. 원문에 없는 관계는 추가 금지. 인용 일치는 전문 해석의 충분성 검증이 아니며 실제 근거 검토를 별도 수행한다.

## 2. 실제 신규 제작 경로
`refine_v54.py`는 V5.2 근거형 brief를 검증하고 V5.3 formula/pipeline/trace/timeline의 후보에 comparison/network/hierarchy/cycle/feature를 추가한다. 각 그룹 최소 3개 구도. comparison: columns/paired-rows/decision-ledger(2~4개 병렬 대안, 임의 순위 금지). network/hierarchy/cycle: ring/two-tier/stagger(3~5개 명시 노드, 2~5개 명시 연결선, 관계 방향·라벨·근거 필수; 트리/폐루프 구조 검증). 임의 연결, 무근거 방향, 평행/상호 중복 연결, 분리된 그래프는 거부. 5개보다 많거나 교차·밀집이 해결되지 않는 복합 그래프는 기존 맞춤 경로로 재설계. 후보는 도형·연결선·텍스트를 실제 native 객체로 제작, 이미지 원본 비율 보존. 그래프 노드 detail은 발표자 노트에 보관. 의미 없는 카드/3D/이미지를 강제하지 않는다. 배열 위치만 바뀐 후보의 우위·동등성·시간 인상에 대해 실제 시각 비평을 수행하며 미학적 독립성이 부족하면 별도 맞춤 후보를 제작한다.

feature: art-left/art-right/art-center(2~4개 검토된 시각 요소). 이미지 실제 파일과 SHA-256·role·source·caption 필요. 항목별 정박점 `[x,y]`는 0~1 좌표, 원문 근거 및 실제 시각 검토 필수. 좌우형은 이미지의 물리적 위치에서 설명으로 이어지는 리더선과 번호, 중앙형은 대응 번호로 표시. 정박점의 의미와 실제 그림이 불일치하면 다시 생성/재배치. 그림 속 글자·수치·정확한 기술 관계를 증거로 쓰지 않는다.

## 3. 동적 연결 관계
그래프의 `states`는 명시적인 name/description/evidence_ids/active_edges 배열. 등록되지 않은 edge ID 거부. HTML은 동일한 `edgeId`가 지정된 경로 및 관계 설명을 활성/비활성화하고 활성 main line에 실제 SVG 흐름 효과를 적용한다. 모션 OFF면 흐름 중단. 기본 전체 연결, 복귀, 키보드 및 오프라인 런타임. PPTX는 정적인 전체 관계와 시나리오 설명을 노트에 보존; HTML과 동일한 웹 인터랙션을 제공한다고 주장 금지. 개념 시나리오는 실제 시스템 동작/성능/가용성 보장이 아니다. 복잡한 실제 시뮬레이션은 별도 근거와 구현 필요.

## 4. 생성 이미지 워크오더 및 실제 제작 도구 선택
`art_workorder_v54.py`는 출처 검증 후 주제·시각적 역할·정박 좌표·텍스트 제외·개념/실사 구분을 포함한 호스트 이미지 생성 작업지시서를 출력한다. 기존 G7 지정 모델 우선 정책 유지. 실제 접근 가능한 이미지 생성 도구를 호스트에서 호출하고 generation ID, 실제 모델 ID/확인 근거, 이미지 해시 및 실제 시각적 결함 기록. 도구가 모델 ID를 반환하지 않으면 UNKNOWN으로 기록하고 G7에 따라 DRAFT. intake는 이미지 SHA, 실제 크기 및 포맷, 모델/앵커 기록을 검사하며 실패 원인이 포함된 재생성 요청을 산출(최대 3회 기본). 실패한 자산은 다시 생성하거나 의미 정확성이 필요한 경우 native 도식으로 교체. 이 스크립트는 모델을 직접 실행하거나 사용자 비밀/외부 API를 호출하지 않는다. 모델 호출 가능한 호스트 도구가 없으면 생성 작업지시 상태에 머무른다. 사용자 승인 없는 외부 문서·민감 데이터 전송 금지.

## 5. 실제 렌더·비평·후보 선택
실제 PDF 변환, PNG 렌더, PDF 텍스트 추출 및 `visual_screen_v54.py`의 보수적 paint-order 검사. 늦게 그린 불투명 단일 사각형이 앞서 출력된 텍스트 span의 96% 이상을 덮는 위험을 차단. 부분 가림·그라데이션·이미지·곡선·색 대비·글자 뭉개짐·미학·의미까지 보증하지 않는다. 모든 후보를 실제 눈으로 검토하고 탈락/채택 이유를 기록, 문제는 원문 유지하면서 재설계 후 다시 전체 렌더. `select_v54.py`는 실제 원문/브리프 재검증, 후보 PPTX·HTML·PDF 및 모든 후보 PNG 해시와 전체 비평 기록을 결속하고 선택 파일을 생성한다. 선택본도 실제 PDF/브라우저/내용/CI 검증을 반복. G1~G10 및 G7 등 기존 조건 완화 금지. 최종 파일은 검증 전 DRAFT. 자동화 성공과 세계 최고 수준의 미학은 별개다.

## 실행 (기존 스크립트 의존성 및 내장 D3 사용)
```
python scripts/refine_v54.py brief.json --out candidates --theme blueprint
python scripts/art_workorder_v54.py brief.json --output image-workorder.json
python scripts/select_v54.py candidates selection.json --brief brief.json --pptx selected_DRAFT.pptx --html selected_DRAFT.html
python scripts/test_refine_v54.py
python scripts/test_art_workorder_v54.py
```
selection.json에는 reviews(모든 렌더 후보의 slide/variant/render_sha256/reviewer/critique/verdict ACCEPT 또는 REJECT)와 selections(장표별 slide/variant/render_sha256/reviewer/reason)가 필요. 기존 템플릿 잠금 시 신규 무잠금 생성기는 실행하지 않고 기존 원본 복제/보호 매핑 경로를 사용한다. 실제 실행에 필요한 환경(Python/LibreOffice/PyMuPDF/Pillow/python-pptx/기존 글꼴/Chromium 및 내장 D3)을 확인한다. 브라우저 직접 file:// 실행과 content-load 검증은 구분한다.
