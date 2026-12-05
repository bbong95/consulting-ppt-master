# APEX V6.0.0 RC11 — Adaptive Multi-Provider Image & Vision Routing

## 최우선 모델 선택 규칙
이 계약은 이전 계약에서 특정 생성 모델을 영구 고정한 조항에 우선한다. 이미지 생성 의무, 편집형 텍스트 오버레이, 인포그래픽 우선 설계, 원문, 템플릿, 서체, 실제 렌더, G1~G10 및 독립 전문 검수는 유지한다. 새 이미지가 필요할 때 `premium_v55.prepare`가 `ROUTING_REQUIRED`를 반환하면 2.5를 임의 호출하지 말고 아래 순서로 모델을 결정한다.

1. 호스트가 공식 모델 문서의 최신 상태 및 실제 사용할 수 있는 생성/비전 도구를 확인한다. `templates/model-routing-capabilities.example.json`은 2026-12-05의 참고 스냅샷이며 가용성 인증이나 영구 최신 목록이 아니다. 모든 예시 `available`은 false다. 실제로 접근할 수 있는 도구만 true로 지정하고 공식 문서 URL 및 확인 근거를 기록한다. 새 모델이 나오면 목록을 갱신한다. 모델명 숫자만 보고 최신/최고 성능이라고 추정하지 않는다. 순위는 품질/속도 목표에 따른 운영자 정책값이지 실측 벤치마크가 아니다.
2. 현재 실행 호스트의 공급자를 기본으로 선택한다. 승인된 공급자 목록 이외에는 요청하지 않는다. 다른 공급자 검수는 기밀 전송 및 비용 승인 범위 내에서만 허용한다. 동일 공급자라면 다른 생성/비전 모델과 별도 요청 ID를 사용한다. Claude는 이미지 이해 모델이며 네이티브 래스터 생성 모델로 분류하지 않는다. 연결된 생성 도구가 승인됐을 때만 사용한다.
3. `python scripts/apex70_models.py capabilities.json --active-provider openai --allow-provider openai --out routing.json`으로 정책을 계산한다. 허용 시 별도 `--allow-provider google` 또는 `--allow-provider anthropic`을 추가한다. `--purpose speed`는 승인된 시안 제작 등에 사용한다. CLI는 확인 날짜가 7일을 넘거나 미래이면 차단한다. 확정한 JSON 객체 전체를 제작 brief의 `model_routing`에 넣는다. 재현 검증에서는 기록된 정책과 카탈로그를 그대로 비교한다. 새 작업에서는 매번 호스트가 가용 모델을 확인한다.
4. `premium_v55.prepare`의 실제 이미지 작업지시를 사용해 호스트가 지정한 도구를 호출한다. 호스트 기본 이미지 도구를 우선 사용할 수 있으며 별도 API 키가 항상 필요한 것은 아니다. 실제 도구 호출의 반환값, 생성 ID, 모델 확인 근거, 원본 응답/이미지 해시를 확보한다. 모델 ID를 제공하지 않는 호스트는 `HOST_AUTO`를 라우팅 모드로 사용할 수 있다. 이는 실제 모델 ID가 아니다. 확인되지 않은 모델은 `UNKNOWN`으로 남기고 검토 전용 산출물로만 사용한다. `HOST_AUTO` 결과에 최신 모델 인증을 붙이지 않는다.
5. 기존 `apex-host-art-v1` 및 premium 생성 기록에 `provider`, `tool`, `requested_model`, `confirmed_model`, `generation_id`, `model_confirmation_basis`, `provider_response_sha256`, `model_policy_sha256`을 결속한다. 이미지 파일 해시와 기존 실제 이미지/앵커/무문자 검토도 필수다. 동일 호출 ID로 여러 생성 작업을 승인하지 않는다. 합성 시험 결과를 실제 모델 확인으로 사용하지 않는다.
6. 모델 정책이 없고 새 이미지가 필요한 경우 자동으로 2.5를 요청하지 않는다. 이미 바인딩된 기존 V5.5 자료는 명시된 구형 모델의 재현 호환 경로를 보존한다. 새로운 작업에서 구형 기록을 새 모델 검수 우회에 사용하지 않는다.

## 선택적 API 실행
기본 실행은 호스트 내장/연결 도구다. 직접 API는 사용자가 외부 전송과 비용을 승인한 개별 작업에 한해서만 사용한다. 설정된 환경변수 키는 기록에 쓰지 않는다. `apex70_provider.py`는 OpenAI Images/Responses, Google generateContent의 생성/비전, Claude Messages의 비전을 구현한다. 그 밖의 도구는 호스트가 직접 실행한다. `HOST_AUTO`는 API 모델 ID로 전달하지 않는다. 호스트 도구를 임의 API로 바꾸지 않는다. 연결 실패/모델 불일치/응답 누락 시 자동 유료 재시도나 다른 공급자 전송을 금지한다. 실제 모델 응답 필드가 없다면 미확인이다.

```
python scripts/apex70_provider.py generate --policy routing.json --job job.json --out new-image --allow-external
```

job에는 `job_id`, `prompt`, `external_api_consent: true` 및 필요시 해상도/비율을 명시한다. 이 플래그를 사용자의 실제 승인 없이 생성하지 않는다. 모델/도구는 정책에서 가져온다. 원본 문서 전체가 아니라 승인된 최소 데이터만 전달한다.

## 별도 Vision Critic 및 최종 게이트
인증 실행 경로의 `SCREENED` 단계는 모델 정책이 있으면 `vision-review-workorder.json`을 출력한다. 실제 렌더 페이지와 승인된 표시 문구, 인용 원문을 검수 입력으로 사용한다. 지정된 다른 비전 모델/별도 호출을 실행하고 실제 반환값을 다음 형식으로 결속한다. `apex70_provider.py critique --policy routing.json --order vision-review-workorder.json --slide 1 --out new-vision-page.json --allow-external`은 선택적인 직접 API 경로다. 호스트에서 실제 비전 결과를 받을 수 있으면 같은 필드 계약을 사용한다.

검수 JSON은 `schema: apex-vision-review-v1`, `model_policy_sha256`, `artifact_hashes`, 순서대로 모든 페이지의 `pages`를 포함한다. 각 행에 `slide`, `render_sha256`, `expected_sha256`, `provider`, `tool`, `requested_model`, `actual_model`, `provider_request_id`, `response_sha256`, `result`를 보관한다. `result`는 기존 `apex58_provider.SCHEMA`의 ACCEPT/REJECT/UNCERTAIN 및 결함 위치 계약을 따른다. 하나라도 REJECT/UNCERTAIN, 결과 재사용, 원문/이미지 변경, 미확인 모델이면 차단한다. 수정한 장표는 실제 재렌더 후 모든 관련 증적을 갱신하고 검토한다.

새 모델 정책을 사용하는 프리미엄 실행의 G7에는 동일 `model_routing`, `model_policy_sha256`, `provider_response_sha256`, `provider`, `tool` 및 실제 생성 기록을 넣는다. G7과 brief의 생성 ID, 장표, 파생 이미지 바이트 해시, 모델 및 공급자 기록을 직접 비교한다. Gate bundle은 `vision_review`와 그 파일의 `manifest_bindings` 해시를 추가로 결속한다. 기존 G1~G10 및 인간/전문 검수는 유지한다. 기록 일치가 공급자 서명 인증이나 독립 전문가 품질 보증을 의미하지 않는다.

## 실제 수락 범위
신규 공급자 경로는 실제 API 스키마를 참고해 구현했고 합성 응답 정상/실패 시험 및 실제 후보 PPTX/HTML/선정본 재렌더로 검증했다. 실제 외부 호출 비용 승인/키/호스트의 독립 모델 가용성이 없는 환경에서 실호출 수락은 하지 않았다. 모델 선택 코드가 존재한다는 이유만으로 P0-03/P0-04/E06을 완료 처리하지 않는다. Windows Office, 한컴, 직접 파일/물리적 폐쇄망, 나머지 구현 및 시각 위험은 기존 수락 조건을 유지한다.
