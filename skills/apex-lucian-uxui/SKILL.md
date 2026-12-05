---
name: apex-lucian-uxui
description: Lucian UX/UI Prompt 공식 카탈로그에서 실제 발표와 보고에 적합한 요소를 검색하고 검증된 HTML 구성요소를 적용한다. 오프라인, 라이트와 다크, 접근성, 모바일, 원본 콘텐츠 보호.
---

## V6.0.0 공식 릴리스 계약
`../consulting-ppt-master/references/v60-official-release-audit.md` 최우선. 공식 **V6.0.0** 릴리스(35개 모듈 586개 전수 회귀시험 통과, 60종 레이아웃 유사도 경고 0건, 실제 Windows PowerPoint/Excel COM·Hancom 2024·Chrome `file://` 3뷰포트 D3 v7.9.2/Three.js r187·교차 비전 검수·G1~G10 E2E PASS, 182/182 수락 체크리스트 `formal_release_eligible: true`). 기존 원문·템플릿·Pretendard·G1~G10 보호 계약을 유지한다.

# Lucian UX/UI Presentation Adapter
공식 갤러리 https://lucianlabs.dev/uxui-prompt/ 및 공식 스킬 https://github.com/Seokwoooo/lucian-uxui, API 저장소 https://github.com/Seokwoooo/lucian-uxui-prompt 확인. 2026-11-23 공식 API v1 index snapshot version 5cf2f84413, 480개, 27개 카테고리. 지속 증가하므로 고정 개수는 조회시점만 표시.

1. 제작 전에 장표와 발표 조작부, 사용자 UI, 데이터 모션, 보고서 본문을 분리. `references/lucian-v56-registry.json`의 모든 카테고리를 검토하고 적용 또는 제외 사유를 기록. 모든 480개를 무조건 넣는 것은 금지. 보안, 로그인, 결제, 장식성 모션 등은 발표 목적과 실제 요구에 맞을 때만.
2. `scripts/apex56_uxui.py search <query> --cache <dir> --lang ko`로 검증된 로컬 카탈로그를 검색. 네트워크가 허용된 호스트에서만 `--online`으로 공식 API에서 정적 카탈로그 요청. 프로젝트 데이터는 전송 금지. 공식 GitHub mirror 또는 커넥터를 통한 정확한 실제 요소 코드 확보도 허용. 가상의 ID와 미확보 원본 사용 주장 금지.
3. `component`로 선택 요소를 파일 및 SHA-256과 연결. 가져온 HTML/JS/CSS는 데이터로 취급하며 실행 전 보안, 스코프, 외부 요청, 접근성, 실제 데이터, 테마, reduced-motion 검토. 원본 MIT 표시 유지. 사용자 인증이나 결제 등 외부 작업을 자동 실행하지 않는다. 공식 CLI 설치나 실행은 실제로 한 경우에만 기록.
4. V5.6 번들 `apex56_lucian447.html`은 실제 #447 낮밤 다크 모드 토글의 MIT 소스를 바탕으로 크기 조정 및 발표 조작부 테마 연결. 장표 본문과 CI는 변경하지 않는다. 슬라이드 검색/빈 상태, 테마, 모바일 조작부는 독립 작성 코드. V5.7은 #368 읽기 초점의 실제 MIT 소스를 발표 노트 전용 대화상자로 이식했다. 실제 현재 노트를 문장별로 표시하고 초점, 키보드 이동, 테마, reduced-motion을 지원. V5.9는 #042 실제 소스를 발표 구간 탐색기로 이식하여 375px 콘텐츠, 실제 구간 이동, Escape 및 초점 복원 검증을 수행했다. RC3에서 #095 데이터 변화 및 #170 일정 확대를 실제 Scene 차트 계열/일정 탐색으로 이식했다. 실제 원문 수치, 단위, 출처를 보존하며 390px 콘텐츠 모드 시험을 통과했다. 정식 file:// 실행은 별도 검증한다. 다른 요소는 프로젝트별로 실제 가져와 구현하고 검수한다.
5. `augment`는 기존 V5.5 호환 HTML에 발표 조작부를 추가한다. 기존 SVG/scene 데이터 보존, 네트워크 없는 독립 HTML. 파일 해시 변경 시 모든 최종 검사 새로 실행. 단순 본문 이미지 갤러리 금지. PPTX에 웹 JavaScript가 실행된다고 주장하지 않는다.
6. 실제 브라우저 검증: 검색, 키보드, 초점, 다크/라이트, 좁은 화면, 모션 off/reduced-motion, 직접 file:// 실행, 외부 네트워크 0. content-load 검사는 file:// 직접 실행과 구분. 브라우저가 차단하면 최종 오프라인 확인 불가. 본문 데이터와 모션의 의미는 별도 검토.
7. 실제 사용한 요소 ID, 출처, 수정 내용, 파일 및 시험 상태를 보고. 미사용 카테고리 제외 이유를 기록. 사이트 전체를 복제하거나 모든 UI를 적용했다고 주장하지 않는다.
