---
name: proposal-knowledge-base
description: "13폴더 PROPOSAL_KNOWLEDGE_BASE 스키마, 다중 포맷(.pdf, .hwpx, .hwp, .docx, .xlsx, .pptx) 실문서 및 사이드카 .meta.json 인덱싱, 한국어 동의어 확장 BM25 검색, korean-law-node 법령 검증 바인딩, 신선도 및 민감정보 유출 방지(.gitignore 및 scan_public_repo_leak) 관리."
---

# 제안 지식베이스 및 기술 설계 엔진 (`proposal-knowledge-base`, APEX V7.0.0)

## 1. 개요 및 담당 모듈
`apex81_proposal_kb_builder.py` (Engines 6~10)를 기반으로 제안사의 사내 역량 자산을 다양한 실문서 포맷에서 직접 인덱싱하고, 만료 정보나 잘못된 도메인 자료의 맹목적 재사용과 공개 저장소 유출을 원천 차단한다.

---

## 2. 13개 표준 폴더 구조 (`PROPOSAL_KNOWLEDGE_BASE/`)
`init_proposal_kb(base_dir)`는 아래 13개 폴더, 각 폴더 `README.md`, `kb_manifest.json`(`schema: "apex-proposal-kb-manifest-v1"`), 그리고 공개 GitHub 유출 방지를 위한 엄격한 `.gitignore`를 생성한다.

| 폴더명 | 관리 대상 자산 | 민감도 등급 | 재사용 정책 및 기본 유효기간 |
|---|---|---|---|
| `01_회사현황` | 회사 개요, 조직도, 재무 현황, 신용평가등급 | `CONFIDENTIAL_VENDOR` | `VERIFY_BEFORE_REUSE` (365일) |
| `02_수행실적` | 유사 사업 계약 실적, 실적증명서 메타데이터 | `CONFIDENTIAL_VENDOR` | `DOMAIN_AND_DATE_VERIFY` (365일) |
| `03_전문인력` | 투입 가능 인력 가용성, 등급, 자격 및 경력 요약 | `RESTRICTED_PII` | `AVAILABILITY_AND_DATE_VERIFY` (90일) |
| `04_기술역량` | 자사 보유 솔루션 규격, 특허, 기술 스택 | `CONFIDENTIAL_VENDOR` | `VERIFY_BEFORE_REUSE` (365일) |
| `05_수행방법론` | ISP, SI, DR, 클라우드 전환, AI 데이터, PMO 절차 | `INTERNAL_REUSABLE` | `DOMAIN_ADAPT_REQUIRED` (730일) |
| `06_사업관리` | 일정, 위험, 품질, 보안, 형상, 인수인계 관리 표준 | `INTERNAL_REUSABLE` | `DOMAIN_ADAPT_REQUIRED` (730일) |
| `07_표준아키텍처` | 클라우드, 재해복구, 제로 트러스트, 데이터 플랫폼 청사진 | `INTERNAL_REUSABLE` | `DOMAIN_ADAPT_REQUIRED` (365일) |
| `08_표준제안문구` | 현행 RFP 맞춤 재구성용 표준 제안 문구 및 논리 패턴 | `INTERNAL_REUSABLE` | `NO_BLIND_COPY` (365일) |
| `09_가격및산정기준` | 등급별 노임 단가, 솔루션 견적 기준, 산정 근거 | `CONFIDENTIAL_PRICING` | `STRICT_FRESHNESS_REQUIRED` (180일) |
| `10_인증및증빙` | ISMS-P, ISO, GS인증, 협력사 확약서 등 유효기간 대상 | `CONFIDENTIAL_VENDOR` | `STRICT_EXPIRY_REQUIRED` (365일) |
| `11_디자인템플릿` | 표지, 간지, 아키텍처 도식, 비교표 레이아웃 템플릿 | `INTERNAL_REUSABLE` | `STYLE_ONLY` (730일) |
| `12_과거제안서` | 과거 수행 제안서 참조본 (직접 복사 금지) | `CONFIDENTIAL_VENDOR` | `NO_BLIND_COPY` (365일) |
| `13_평가및수주분석` | 과거 입찰 평가 피드백, 감점 요인, 예상 질의응답 | `CONFIDENTIAL_STRATEGY` | `CONTEXT_VERIFY` (365일) |

메타데이터 스키마 규격은 `../consulting-ppt-master/templates/proposal-kb-manifest.schema.json`을 따른다.

---

## 3. 다중 포맷 실문서 인덱싱 및 한국어 동의어 BM25 검색 (`V7.0.0`)
1. **실문서 본문 및 표 추출 (`index_proposal_kb`, `_read_kb_entry`)**:
   - 단순 파일명(`stem`) 인덱싱을 금지하고 `.pdf`(`fitz`), `.hwp` 및 `.hwpx`(`apex58_hancom.extract`), `.docx`(`python-docx`), `.xlsx` 및 `.xlsm`(`openpyxl`), `.pptx`(`python-pptx`)의 실제 본문과 표(`tables`)를 추출해 인덱싱한다.
   - 바이너리 증빙 문서 옆의 사이드카 메타파일(`<filename>.meta.json` 또는 `<stem>.meta.json`)을 자동 로드하여 `verified`, `expiry_date`, `evidence_doc`, `domain`, `domains`, `tags`, `category`, `effective_date`를 반영하며 중복 엔트리로 집계하지 않는다.
2. **한국어 IT 동의어 확장 + BM25 검색 (`query_proposal_kb`)**:
   - `재해복구`/`DR`/`BCP`/`RTO`/`RPO`, `클라우드`/`Cloud`/`CSAP`/`IaaS`/`PaaS`, `유지보수`/`유지관리`/`ITO`/`SLA`/`ITSM`, `감리`/`전자정부`/`QA`, `인공지능`/`AI`/`LLM`/`MLOps` 동의어 확장 및 경계 안전 ASCII 매칭을 적용한다.
   - BM25 IDF 및 문서 길이 정규화 점수(`match_score`, `expanded_terms`, `matched_terms`)로 정밀 검색한다.

---

## 4. 신선도, 도메인 검증, 외부 출처 및 법령 검증 바인딩
- **신선도 및 도메인 일치 검사 (`validate_kb_reuse`)**: 만료된 인증서, 과거 기준 인력 단가 및 견적(`09_가격및산정기준`, `12_과거제안서`), 재직 및 투입 가능 여부가 미확인된 인력(`03_전문인력`), `target_domain` 불일치 자료는 자동 인용을 차단한다.
- **외부 출처 분리 및 법령 검증 (`ExternalReferenceRegistry`, `attach_law_verification`)**:
  - 외부 법령, 국가 및 국제 표준, 기술 규격은 공식 URL, 문서명, 시행일, 버전을 별도 등록부에 기록해 RFP 원문 사실 및 제안사 사내 실적과 엄격히 분리한다.
  - `korean-law-node` MCP 실조회 검증이 결합된 항목은 `attach_law_verification(..., law_name, effective_date, article, source_url, verified_at)`를 통해 `verification_status='VERIFIED_OFFICIAL_LAW'`(`verification_source='korean-law-node'`)로 기록하며, 미검증 법령은 `UNVERIFIED_NEEDS_CONFIRMATION`으로 유지한다.

---

## 5. 공개 저장소 유출 차단 (`scan_public_repo_leak`, `audit_kb_security`)
- `init_proposal_kb`가 생성하는 `.gitignore`는 `PROPOSAL_KNOWLEDGE_BASE/`, 실제 제안사 견적서, 실적증명서, 인력 경력서 등 민감 파일의 Git 추적 및 업로드를 차단한다.
- `scan_public_repo_leak(repo_root)`은 저장소 경로, 일반 파일 및 OOXML/ZIP 내부 파트(`.pptx`, `.docx`, `.hwpx`, `.xlsx`)까지 검사하여 `PROPOSAL_KNOWLEDGE_BASE/` 민감 아티팩트, 비식별화되지 않은 단가표, 한국 주민등록번호, 휴대전화 번호, 개인 이메일 등 PII 패턴과 시크릿 유출을 탐지한다.

---

## 6. 도메인 기술 제안, 방법론, 증빙, 비용 엔진 (Engines 7~10)
1. **Technical Proposal Engine (`build_technical_proposal`)**: `CLOUD_MIGRATION`, `DR_BCP`(BIA -> RTO/RPO -> 복제/페일오버/페일백 -> 모의훈련 검증), `ISP_ISMP`, `AI_DATA`, `SECURITY_ZERO_TRUST`, `SI_BUILD` 6개 도메인별 기술 아키텍처와 이행 방안을 생성한다.
2. **Methodology Engine (`build_methodology_plan`)**: `ISP`, `SI_BUILD`, `DR_BCP`, `PMO`, `CLOUD_MIGRATION`, `AI_DATA` 사업 유형별 단계, 과업, R&R, 산출물, WBS, 품질/보안/위험/시험/교육/인수인계 계획을 생성한다.
3. **Evidence Verification Engine (`verify_vendor_evidence`)**: RFP 요구사항과 KB 증빙을 대조하여 부족하거나 미확인된 제안사 증빙 항목마다 `[제안사 확인 필요]` 태그와 필수 제출 서류명(실적증명서, 경력증명서, 인증서 사본, 견적서, 확약서 등)을 `08_vendor_required_evidence`에 기록한다.
4. **Cost and Resource Engine (`build_cost_resource_plan`)**: WBS 및 공수(MM) 배분과 사업 예산 상한 정합성을 검증하되, 미확정 단가나 총액은 임의로 추정하지 않고 `[제안사 확인 필요]`로 고정한다.

---

## 7. CLI 실행 참조
```bash
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-init <kb_dir>
python skills/consulting-ppt-master/scripts/apex82_proposal_deliverables_gate.py kb-audit <kb_dir>
```
