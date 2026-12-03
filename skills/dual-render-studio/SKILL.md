---
name: dual-render-studio
description: "동일한 설계 데이터에서 편집형 PPTX와 오프라인 모션 HTML을 생성하거나 별도 HTML 미리보기를 제작할 때 사용한다."
---
# dual-render-studio
`../consulting-ppt-master/references/studio-policy.md` 및 `motion-score.md` 읽기. `scripts/studio.py`와 `templates/studio-demo.json`에 맞는 설계 데이터를 생성. 지원되는 17개 장면 kind에서 선택. 명시 경로로 실행해 PPTX와 HTML 생성. `--tokens`는 theme=imported 페이지의 로컬 색상 명세. 신규 16:9만 지원; 기존 마스터 보존/임의 HTML 변환은 별도 제작 경로. 브라우저 재생과 PPTX 최종 프레임을 구별하고 `scripts/studio_qa.py`로 검사. 결과의 실제 파일 존재 확인.
