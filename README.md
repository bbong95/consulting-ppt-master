# APEX V5.5.0 — Premium Infographic First

APEX V5.5.0: 인포그래픽 필수 실행 경로, 이미지 미생성 제작 차단, 실제 이미지 삽입 검증, Pretendard 7단계 다국어 타이포그래피, 의미 중심 독립 모션 및 렌더 비평.

기본 실행: `skills/consulting-ppt-master/references/apex-5.5-infographic-first-contract.md`. 실제 이미지와 Pretendard/JP 7굵기 설치가 없으면 정상 덱 제작을 차단한다. 기존 결과를 DRAFT로 우회하지 않는다.

# APEX V5.4.0 — Semantic Visual Engineering

APEX V5.4.0: 9종 실제 디자인 후보·관계 그래프·이미지 정박 리더, 근거 결속 상태 전환 SVG/D3, PDF 가려짐 검사, 이미지 생성·재생성 작업지시 및 전체 후보 비평.

`skills/consulting-ppt-master/references/apex-5.4-visual-engineering-contract.md` 참조.

# APEX V5.3.0 — Render-driven Art Direction

APEX V5.3.0: 의미 관계 기반 실제 복수 디자인 후보 자동 제작·PDF 렌더·텍스트 검증, 시각 비평과 해시 결속 선택, 편집형 PPTX·독립 D3 HTML 및 기존 품질 게이트.

`skills/consulting-ppt-master/references/apex-5.3-refinement-contract.md` 참조. 실제 후보 렌더 및 비평 후 증적 결속 선택, 선택본은 DRAFT.

# APEX V5.2.0 — Evidence-Bound Editorial Refinement

APEX V5.2.0: 실물 원문 인용·해시 결속, 12종 의미 기반 편집형 인포그래픽, 복수 실제 디자인 후보 검사, 정보 과밀·이미지 왜곡 차단 및 독립 D3 HTML.

`skills/consulting-ppt-master/references/apex-5.2-editorial-contract.md` 참조.

# V5.1.0 Semantic Composition
APEX V5.1.0: 주제 독립 원문 근거 기반 콘텐츠·인포그래픽 정합, 범용 의미 구조 컴파일러, 편집형 PPTX·내장 D3 HTML, 템플릿 보호 및 10대 검증 게이트.

새 실행 경로: `python scripts/universal_render_v51.py brief.json --pptx output.pptx --html output.html --audit fit-audit.json`

# Consulting PPT Master V4.3.0 — Layered Infographic

실제 배경 이미지/편집형 객체/독립 SVG·D3 3층 제작기와 G8 검증 추가. 기존 V4.2/4.1 검사 모두 적용. `skills/consulting-ppt-master/references/apex-4.3-layer-contract.md` 참조.

# Consulting PPT Master V4.2.0 — APEX BID WIN

기존 23개 전문 스킬 및 APEX/STUDIO/ELITE/CLASSIC/EDUCATION 제작 자산을 보존하고, 수주 발표 및 템플릿 보호를 위한 6대 강제 워크플로 게이트를 추가했다. 기존 제작기는 초안 생성 엔진으로 호환 유지.

## 기본 실행
```
@consulting-ppt-master
APEX V4.1.0 BID WIN 모드로 첨부 RFP와 템플릿을 사용해 제안 발표용 편집형 PPTX와 오프라인 D3 HTML을 제작해.
TEMPLATE LOCK, BID WIN, ART DIRECTION GATE, CONTENT SEPARATION, DUAL NATIVE ENGINE, RELEASE BLOCKER를 적용해.
평가 배점과 발표시간 기준으로 본문을 구성하고 상세 요구사항 원문은 별도 추적표에 보관해.
실제 후보 렌더·전수 렌더·크리틱·수정·재렌더·브라우저 검증을 실행해.
실제 합격하지 않은 파일을 최종본으로 표시하지 마.
```

## 로컬 실행
압축을 풀고 `skills/consulting-ppt-master`로 이동. Python, python-pptx, Pillow, PyMuPDF 필요.
```
python scripts/apex.py --plan assets/apex/custom-plan-example.json --pptx draft.pptx --html draft.html
python scripts/template_snapshot_v41.py template.pptx --output snapshot.json
python scripts/audit_pptx.py draft.pptx --output static-qa.json
python scripts/test_release_gate_v41.py
python scripts/release_gate_v41.py release-evidence.json --output gate-result.json
```
`release-evidence.json`은 `templates/release-evidence-v41.json`을 복제하여 실제 증적을 채운다. `references/apex-4.1-contract.md`, `references/release-evidence-v41-guide.md` 참조. 반환 0=RELEASE_ELIGIBLE, 2=BLOCKED. 배포 검사는 실물 파일/해시, 일부 구조 및 증거 계약 확인이며 인간/전문 도구의 의미·디자인 검토를 대체하지 않는다. 기존 생성기 직접 실행 자체를 차단하는 OS 보안 기능은 아님. 최종 산출물의 판정 경로를 의무화한다.

## 기존 기능
STUDIO: Office native chart 및 14종 차트 컴포넌트. ELITE: 60종 패턴, 10개 프로파일. CLASSIC: 정독용 컨설팅. EDUCATION: 교육 장표. APEX의 7장 demo는 가상 데이터(`--data assets/apex/demo.json`), custom plan은 1600×900 자유 좌표형 text/rect/circle/poly/line 지원. D3 3.5.6 내장, 외부 네트워크 없는 실행 목표. PPTX 웹 모션 없음; Three.js 기본 제외. 실제 실행은 프로젝트별 검증. 4.0의 기존 QA 증적은 데모에 한정.

4.1 테스트 결과: `references/apex-v41-test-log.txt` (합성 테스트이며 실제 프로젝트/Windows PowerPoint 검증은 아님).

## V4.2 — 이미지 기반 아트디렉션
`APEX V4.2.0 BID WIN IMAGE FIRST`를 요청. GPT Image 2.5 Sunburst 우선, 실제 모델 확인, 이미지 자산 증적, 편집형 핵심 관계 및 D3 오프라인 모션. 기존 23개 스킬 유지 및 신규 1개. `python scripts/image_gate_v42.py image-evidence.json --output image-gate.json`과 기존 release gate 모두 실행.


## V5.0 Composition First
레퍼런스의 디자인 문법을 분석한 뒤 그래픽 중심점과 텍스트 안전영역을 함께 설계한다. `compose_v50.py`, `composition_gate_v50.py`를 이용해 실제 이미지 합성 및 대비·영역 검토를 수행한다. 기존 3층 구조 및 G1~G8 유지. G9 포함 최종 검증 미충족 시 DRAFT.
