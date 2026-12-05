---
name: pptx-production
description: "컨설팅 스타일의 실제 편집 가능한 PowerPoint 파일 신규 생성, 원본 마스터 유지, 문구·본문 도식·목표 이미지의 범위 제한 수정이 필요할 때 사용한다."
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

## RC14 최우선 원문 객체 및 차트 검수 계약
`../consulting-ppt-master/references/v60-rc14-contract.md` 적용. PDF/OOXML object ledger, 신규 source unit 검토/추적, 지원 내장 Workbook 명시 셀과 chart cache 대조. 외부 관계 및 수식 실행 금지. 이전 장표 수 상한 금지, 고객 템플릿, 모델 선택 및 최종 수락 기준 유지. 28개 모듈 457개 시험, 182개 관리 ID. 정식 수락 미완료.

## RC13 최우선 실행 및 검수 계약
`../consulting-ppt-master/references/v60-rc13-contract.md` 적용. 전체 제작 및 후보 선택의 장표 수 고정 상한 금지. OOXML/Workbook 객체 파서 전 사전 package 검사. 27개 모듈 440개 실제 회귀시험, 182개 관리 ID 유지. RC12 고객 템플릿 보호와 RC11 최신 가용 모델 선택 및 모든 최종 수락 기준 유지. 정식 수락 미완료.

## RC12 최우선 장표 수 및 템플릿 보호 계약
`../consulting-ppt-master/references/v60-rc12-contract.md` 적용. 전체 장표 수 고정 상한 금지. 사용자 지정 장표 수와 원문 보존, 단일 PPTX 기본, 임의 축소/누락/분할 금지. 실제 RAM/디스크/ZIP 보안 및 렌더링 자원 한계 유지. 텍스트 전용 잠금 템플릿은 승인 run 외 패키지 보호. 27개 모듈 최종 436개, 182개 등록부, 120장 반복 패턴 및 501장 단순 텍스트 실제 제작 시험. RC11 공급자 독립 모델 및 기존 G1~G10/독립 검수 유지. 정식 수락 미완료.

# 실제 PPTX 제작 및 수정
`../consulting-ppt-master/references/master-v1.0-clean.md` PART 3~7, 10, 12~14 및 `../consulting-ppt-master/references/implementation-policy.md`를 읽는다.

- 실행 환경에서 이용 가능한 프레젠테이션 생성/편집 도구와 해당 제작 지침을 먼저 확인하고 실제로 호출한다. 예: 지원되는 네이티브 PPTX 제작 도구, Python python-pptx, PptxGenJS, OOXML 또는 PowerPoint 자동화. 설치/실행을 확인하지 않은 기술을 사용했다고 주장하지 않는다. 이 플러그인 자체는 독립 PowerPoint 엔진을 제공하지 않는다.
- 전체 신규는 확정 스토리보드·설계 데이터·마스터 기준 제작. 기존 수정은 원본 복사, 대상 페이지/객체 식별, 보호 영역 스냅샷(위치, 텍스트, 형식, 마스터, 순서) 후 범위 안에서만 편집한다. 마스터/테마를 보존할 수 없는 경우 먼저 가능한 보존 경로를 검토하고, 실제 한계를 기록한다.
- 문구만 수정: 기존 도형/좌표/색상/마스터 유지, 텍스트 넘침 검사. 본문 도식 수정: 제목·거버닝·설명·페이지·로고 보존. 목표 이미지 수정: 목표 이미지 영역만 변경. 전체 재구성: 전후 원문 매핑 및 마스터 보존.
- 도형에 문구를 직접 삽입한다. 도형 위 텍스트 상자를 겹치지 않는다. 네이티브 표, 차트, 연결선, 개별 도형을 유지한다. 사진/화면 캡처 예외는 편집형 설명을 별도 유지한다. 실제 연결점을 부착 가능한 방식으로 구현하고 객체 이동 후 검증한다. 모든 명시 글자 크기는 정수 pt, 선 두께와 좌표는 소수 허용.
- 실제 파일 저장 후 열기/파싱 가능한지 검사하고, 가능한 환경에서 모든 슬라이드를 렌더링한다. 원본을 덮어쓰지 않는다. 생성 파일 경로를 확인하고 제공한다. 도구가 미지원일 경우 실행 가능한 설계/코드 등 대체 결과와 미실행을 명시하고 완료로 표시하지 않는다.
- 최종 전 반드시 pptx-quality-audit로 넘겨 내용, 논리, 시각, 편집 및 보호 영역을 확인한다. 확인된 오류는 수정 후 동일 검수 반복.

## V2.0.0 연계
ELITE 모드에서 카탈로그 예제와 `../consulting-ppt-master/scripts/render_plan.py`의 제한된 기본 신규 제작 컴포넌트를 활용할 수 있다. 기존 덱/복잡한 미지원 도식은 호스트 도구 사용. 시각 QA로 전달한다.
