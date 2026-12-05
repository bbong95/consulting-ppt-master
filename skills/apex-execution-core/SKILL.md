---
name: apex-execution-core
description: APEX V6.0 RC1 실제 회귀검수 및 패키지 무결성 및 무결성 강화 경로. 원문 전체 인벤토리, 카피 검증, 통합 제작 제어, 실제 PPTX와 HTML 검사, 7-Layer 참조 제작기, 20종 차트, Lucian UI 적용. V5.5 배포 게이트 유지.
---
# APEX 6.0.0-rc.1 Integrity and Regression Certification

## V6.0.0-rc.1 필수 수락 계약
`references/v60-rc1-contract.md` (전문 스킬에서는 `../consulting-ppt-master/references/v60-rc1-contract.md`) 및 `apex-regression-certification`을 먼저 읽고 실제 `apex60_selftest.py`를 실행한다. 16개 기존/신규 시험 모듈의 실행 여부와 실제 실패 및 미검증 항목을 분리한다. 새 참조 제작기는 전체 PPTX 패키지 및 실행 HTML의 재생성 일치 검사, 강화된 소스/ZIP 보호, 의미 기반 7개 레이아웃 및 기존 원문 및 한국어 정책을 적용한다. `apex57_pipeline.py` 재개에는 로컬에 안전하게 관리하는 256-bit `APEX_CHECKPOINT_KEY`가 필요하다. 키는 공유하거나 패키지에 포함하지 않는다. 기존 G1~G10 계약과 실제 이미지/템플릿/원문/Office 검증을 완화하지 않는다. 6.0.0-rc.1은 검증 후보이며 최종 배포 금지 상태이다. 현재 115개 로컬 시험 통과, 미실행 구형 모듈 10개, 60종 참조 렌더 유사도 경고 43건. 실제 업무 산출물의 완전성이나 모든 미래 문서의 무오류를 주장하지 않는다.

## V5.9 기존 실행 계약 (역사적 결과)
먼저 `references/v59-contract.md` 및 `scripts/apex59_preflight.py` 실행. 기존 원문, 카피, 이미지, 잠금 템플릿 및 G1~G10 요구 유지. 참조 Scene은 `apex59_scene_contract.py` 실제 구조 대조를 수행하며, 60종 렌더는 동일 검수에서 가림/대비 경고 0건, 유사 구도 경고 91건이 남아 있다. HWP/HWPX는 일괄 인용 검증에서 실제 7,692건 일치. 신규 Lucian #042 및 WAAPI 의미 모션 적용. 실제 외부 API, Windows Office, D3 v7, 전체 프리미엄 E2E 및 직접 file:// 검증은 미완료. V6.0 최종 수락으로 보고하지 않는다.

## V5.8 기존 실행 계약 (역사적 검수 결과)
`references/v58-contract.md`를 먼저 읽고 기존 V5.5~V5.7 실행 및 배포 계약을 유지한다. HWP/HWPX는 `scripts/apex58_hancom.py`의 공통 구조 추출과 `apex56_integrity.py inventory`, `evidence_v52.py`의 `hancom_unit` 근거를 사용한다. 기존 HWPX 위치 ID는 변경되므로 추적표를 다시 생성한다. 표/셀 구조가 완전해도 시각 및 의미 검토는 별도다. `apex58_patterns.py`의 60종 입력 기반 참조 제작, `apex58_fonts.py` 실제 PDF/Chromium 서체 검증, `apex58_provider.py` 및 명시 동의 후 실제 외부 API 어댑터, Windows COM 애니메이션은 신규 추가 경로다. 정확한 API 응답/모델과 Windows 실행 증적 없이는 검증을 주장하지 않는다. 60종 참조 렌더 경고 120건이 남아 있으므로 자동 FINAL 배포 금지. 신규 D3 및 Lucian 미이식 요소는 기존 구현으로 대체했다고 주장하지 않는다. 모든 신규 경로도 원본 보호, 한국어 전문 카피, 의미/수치 보호, 가운뎃점 금지 및 G1~G10 요구를 유지한다.


최우선 신규 경로는 `../consulting-ppt-master/references/v57-contract.md` 및 `scripts/apex57_pipeline.py project.json --run run-dir --report progress.json`이다. 실제 후보 리뷰 이후 `--selection`과 실제 출력 해시 기반 `--gate-bundle`을 사용하며 기존 G1~G10 스크립트를 직접 호출한다. 원문 또는 브리프 변경 시 새로운 실행 디렉터리 사용. 모든 실제 페이지와 위험 경고에 대한 검토 기록을 요구한다. `apex57_repair.py`는 수정이 명시된 참조 Scene에서만 보정 및 재렌더한다. 미검증 경로는 차단하며 자동 FINAL을 발급하지 않는다.

새로운 제작 기본은 기존 V5.5 Premium 계약을 보존하면서 V5.6의 실제 입력/카피/검수 코드를 추가 실행하는 것이다. 최종 배포 기준을 완화하지 않는다. 이 버전은 V6.0 완성판이 아니며 Windows PowerPoint, 실제 생성 모델 확인, 전체 이전 엔진 통합 회귀 및 file:// 직접 시험은 아직 미확인.

## 작업 순서
1. 원문 파일과 사용자 요청의 대상/범위를 식별. `scripts/apex56.py inventory <root> <source files...> --report inventory.json`을 실행. 누락된 형식 또는 시각/수식/내장 객체는 확인 불가로 분리. 원본과 추출물 유지. HWP 5 일반 문서 본문 레코드는 신규 파서로 직접 추출하며 압축/비압축 합성 CFB 시험을 통과했다. 암호화/DRM/배포용 문서, 시각 객체 및 실제 실무 HWP 호환성은 별도 검토. 본 제품은 한글과컴퓨터의 한글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다. 미지원 원문을 몰래 제외하지 않는다.
2. 양방향 추적표를 작성. 원문 인벤토리 전체의 각 ID에 direct/partial/appendix/reference/excluded를 기록. 제외 사유, 잔여 항목, 실제 검토 근거를 작성. 구조적 커버리지와 의미적 정확성은 구분. 기존 V5.5 evidence_ids와 원문 근거 연결도 유지.
3. 실제 `apex-korean-copywriting` 적용. 모든 신규 한국어 문구에 사용자 스타일 정책, 내용 보호, 금지 가운뎃점, 전문 카피라이팅. source_fact는 사실을 유지하고 proposal/inference/example 상태를 구분. 변경 전후 비교와 실제 독립 검수 기록.
4. 기존 V5.5 장표 브리프, 원문, trace 및 copy records를 `templates/project-v56.example.json` 형태로 구성. `apex56.py prepare project.json --report prepare.json` 호출. V5.5 preflight 작업지시를 실제 이미지 도구로 수행하고 원본 이미지/모델 기록/폰트 준비. 모델 미확인 및 이미지 부재 시 기존 차단. 생성 이미지 도구는 호스트 capability 확인 후 실제 사용, 이 스킬은 외부 생성 API를 자체 호스팅하지 않는다.
5. `apex56.py build project.json --out internal-candidates --report build.json`, `apex56.py select project.json --candidates internal-candidates --selection selection.json --out internal-selected --report select.json`. 후보 실제 렌더와 각 후보 비평, 근거 결속은 기존 V5.5 유지. Lucian #447 및 #368과 신규 발표 chrome 자동 적용. 실제 파일 형식과 스크립트 동작을 먼저 확인한다. 기존 잠긴 템플릿이나 명시 CLASSIC/ELITE/STUDIO/EDUCATION/부분수정은 기존 보호 경로 사용, 변경 후 V5.6 공통 검수 적용 가능 범위와 차단을 공개. 사용자 요청 출력 형식의 차이를 고려하고 PPTX only에 HTML 검증을 거짓 적용하지 않는다.
6. 새 `apex56_scene.py`는 7-Layer scene schema를 지원하는 참조 제작기. 실제 생성 배경은 별도 자산, 편집형 정보 및 기술 관계는 native. `apex56_scene.py scene.json --out internal-scene` 실행 시 REVIEW_ONLY. 20종 차트(10종 native workbook, 나머지 editable vector), 실제 연결점, 장면별 SVG 및 순차 WAAPI 모션. 실무 프리미엄 기본 경로를 대체하지 않으며 모든 60종 패턴 자동 제작, 실제 고객 템플릿 import, D3 최신 이식, 진정한 레이아웃 최적화를 완료했다고 주장 금지. 단일 scene에서 각 출력 구조/데이터 검사 `apex56_scene_audit.py`. 생성 이미지/근거/폰트/원본 보호 및 기존 G1~G10 모두 별도 통과 필요.
7. `apex56.py verify project.json --pptx <file> --html <file> --report verification.json` 실행. 정확한 PPTX에서 실제 PDF 생성, 내용 및 가운데 점 검사, 실제 렌더 스크린(가림, 명도, 겹침, 유사도), 브라우저 file:// 검사, V5.5 actual audit. 보고서 자체는 REVIEW_ONLY 또는 BLOCKED. 해당 프로젝트의 검수 결과를 바탕으로 직접 이전 G1~G10을 실행, 기존 release gate 및 필요한 image/layer/composition/semantic gate와 각각 실제 출력 해시 결속. 재렌더 PDF 메타데이터 차이 가능하므로 이전 PDF와 동일 해시를 가정하지 않는다. 별도 새 증적 파일을 생성하여 정확한 최종 PDF를 사용. 실제 검증하지 않은 모든 항목은 확인 불가. 비전/전문 크리틱 및 수정/재렌더 필수. 미해결 사항이 남아 있으면 완성본 제공 금지.
8. 최종 답변에는 실제 실행한 명령/툴, 원문·장표 수, 생성 및 렌더 상태, 모델/폰트/Office/오프라인 확인 여부, 미해결 결함, 원본 보호 상태를 기록. 미학/수주/인간 저작을 보증하지 않는다.

## 기존 계약
`../consulting-ppt-master/references/apex-5.5-infographic-first-contract.md`와 V4.1~V5.4 계약 전체 적용. `references/v56-upgrade-audit.md`는 이번 개발의 실제 검증 범위. 새 검사기가 이전 G1~G10과 독립 의미/시각 전문가 판단을 대체하지 않는다. 실행 환경에서 스크립트를 사용할 수 없으면 미실행/차단으로 기록하고 제작 성공을 주장하지 않는다.
