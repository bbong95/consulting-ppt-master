# APEX V6.0.0 RC7 - Unlocked Premium Gate Adapter

RC7은 정식 V6.0.0 실무 수락이 아니다. RC1~RC6의 원문/이미지/한국어/잠금 템플릿/안전 렌더/실제 게이트 계약을 유지한다. 본 계약이 최신 실행 경로다. 이전 버전의 기능 설명과 수치는 역사적 기록이다.

## 비잠금 프리미엄 검수
1. 실제 `apex57_pipeline.py`의 PREPARED, CANDIDATES, SELECTED, SCREENED 단계에서 승인된 원문/브리프/선택 자료를 사용. 신규 실행 코드의 HMAC 체크포인트를 다시 생성한다. 기존 파일이나 선택 기록을 임의로 바꾸지 않는다.
2. 실제 최종 선정본과 후보 디렉터리로 별도 review manifest 생성: `python scripts/apex66_premium_gate.py --brief brief.json --candidates run/candidates --selection run/selected/selection-bound.json --pptx run/selected/selected_REVIEW_ONLY.pptx --html run/selected/selected_REVIEW_ONLY_ux.html --raw-html run/selected/selected_REVIEW_ONLY.html --pdf run/actual.pdf --out new-gate-manifests`. 이 명령은 승인 없는 작업지시서만 생성한다. `g8.json`과 `g9.json`을 기존 `templates/gate-bundle-v57.example.json`의 g8/g9 역할에 배치하고 정확한 SHA-256으로 결속한다. 복사한 증적은 실제 산출물 및 bundle의 허용된 상대 경로 안에 저장. 기존 전문 검토와 기타 증적도 실제로 작성해야 한다.
3. 신규 G8/G9는 비잠금 프리미엄 선정본의 전체 재생성, 후보 원본 PPTX와 PDF 실제 재렌더, 후보 이미지의 정확한 픽셀, 장표별 후보 3개, 선택된 모든 native 객체 순서/좌표/텍스트/차트/이미지 바이트를 대조한다. G9의 최종 픽셀 위험 목록/독립 전문 검토/후보 비평 및 재렌더는 기존 엄격 검수에 결속한다. 정확한 이미지 모델 확인, 실제 direct file:// Chromium, G1~G6/G7/G10 실제 실행은 생략하지 않는다. 합성/UNKNOWN 또는 content-only는 최종 승인 불가. 검토 완료 상태도 RELEASE_REVIEW_REQUIRED이지 자동 FINAL이 아니다.
4. 잠금 템플릿이나 기존 레이어 산출물은 신규 비잠금 어댑터로 우회하지 않는다. 기존 `layer_gate_v43.py`와 `composition_gate_v50.py` 및 RC4 교차 결속 유지. 새 스키마와 기존 스키마 혼용은 차단.
5. 인증 상태 SCREENED에서 실패한 게이트 실행의 증적은 `gate-attempts` 아래 별도 보존한다. 검수 근거 수정 후 동일한 산출물로 재시험 가능. 원문/브리프/선정본 변경 시 새 실행으로 전체 재검증. 실패 증적은 성공 증적이 아니며 신규 시도에서 다시 평가한다.

## 실제 전체 시험
`python scripts/apex60_selftest.py --out new-regression` (22개 모듈 필수), `--reference-only`로 60종 실제 렌더. 공식 Pretendard 정적 서체 설치 및 `APEX_PRETENDARD_DIR` 필요. `apex64_acceptance.py`의 v3 등록부는 163개 필수 ID를 유지하고 이전 RC6 v2를 RC7 합격에 사용하지 않는다. 해당 범위의 합격만 기록. 사용자 원본과 서체 바이너리를 번들하지 않는다.

## 제한
실제 공급자, 독립 비전/전문 리뷰, 실운영 전체 게이트, 범용 자율 수정, 최신 D3/Three.js, 실제 Windows Office/한컴 조판, 직접 파일/물리적 폐쇄망, 8개 유사 구도 검토가 미완료다. 구체적인 제작 기능 검증과 정식 수락을 구분한다.
