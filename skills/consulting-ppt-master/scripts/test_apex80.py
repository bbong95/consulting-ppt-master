"""Offline deterministic unit tests for apex80_rfp_proposal_intel (Engines 1-5)."""
from __future__ import annotations

import json
import struct
import tempfile
import unittest
import zipfile
from pathlib import Path

import fitz
import openpyxl

from apex56_integrity import DOTS, inventory
from apex58_hancom import HP, HS
from apex80_rfp_proposal_intel import (
    BLUEPRINT_SECTIONS,
    CLAIM_CLASSES,
    VENDOR_EVIDENCE_CATEGORIES,
    analyze_evaluation_criteria,
    analyze_rfp_full,
    audit_bid_compliance,
    build_proposal_strategy,
    classify_proposal_claims,
    decompose_requirements_deep,
    detect_rfp_parrot,
)
from test_apex57 import fixture as hwp_fixture


SAMPLE_RFP_MD = """# 1. 사업개요
사업명: 차세대 공공 클라우드 재해복구(DR) 통합 구축 사업
사업목적: 노후 시스템의 클라우드 전환 및 무중단 재해복구 체계 확립
사업기간: 2026-04-01 ~ 2026-11-30 (8개월)
사업예산: 35억원 (부가세 포함)
사업범위: 클라우드 전환, Active-Standby DR 구축, 보안 통제 고도화

# 2. 현행 시스템 및 현황
현행 시스템: 레거시 물리 서버 42대 기반 단일 센터 운영 중
현행 업무: 수작업 백업 및 야간 배치 처리로 복구 지연 발생
문제점: 단일 장애점 존재 및 야간 작업 병목으로 서비스 가용성 미흡

# 3. 요구사항
| 요구사항 ID | 요구사항명 | 세부내용 |
| --- | --- | --- |
| REQ-001 | 클라우드 DR 목표복구 | Active-Standby 기반 DR 센터를 구축하고 RTO 2시간 이내 및 RPO 15분 이내를 준수하여야 한다. 모의훈련 결과서 제출 및 인수시험 검증을 수행한다. |
| SFR-001 | 다중 인증 및 접근통제 | 관리자 접속 시 MFA를 적용하고 접근통제 로그를 1년 이상 보관하여야 한다. 보안점검 체크리스트를 제출한다. |
| PER-001 | 대용량 성능 보장 | 동시 접속 5,000명 기준 응답시간 500ms 이하를 보장하여야 한다. BMT 테스트로 검증한다. |

- 단, 기존 Mainframe 연계 구간은 발주처와 별도 협의 후 2단계 이관 범위로 제외한다.
※ 각주1: 목표복구시간 RTO는 장애 선언 시점부터 서비스 재개 시점까지로 산정한다.
REQ-002 운영 모니터링 고도화: 통합 대시보드를 구축하여야 하며, 장애 발생 시 5분 이내 자동 경보를 발송한다.
  - 예외: 정기 점검 시간은 SLA 산정에서 제외한다.
  - 세부조건: 필요 시 적절한 수준의 예비 자원을 확보한다.

# 4. 기술 및 계약 조건
표준: 전자정부 표준프레임워크 및 KISA 클라우드 보안인증(CSAP) 기준을 준수하여야 한다.
검사: 단계별 완료검사 및 최종 인수시험을 거쳐 검수한다.
인수인계: 사업 종료 전 운영 매뉴얼 기반 인수인계 및 관리자 교육훈련을 수행한다.
하자보수: 검수 완료일로부터 12개월 무상 하자보수를 수행한다.

# 5. 제안서 작성요령 및 평가기준
제안서 목차: 1. 사업 이해, 2. 추진 전략, 3. 기술 및 기능 구현, 4. 사업관리, 5. 지원 및 이관
규격: A4 세로형 PDF 및 발표용 PPTX 제출
분량 제한 없음 (제안사 필요에 따라 충실히 작성)
제출방법: 나라장터 e-발주시스템 온라인 제출

| 평가항목 | 구분 | 배점 | 평가방법 |
| --- | --- | --- | --- |
| 클라우드 및 DR 아키텍처 | 정성 | 40점 | 서면 및 발표 평가 |
| 보안 및 성능 검증 | 정성 | 30점 | 서면 및 발표 평가 |
| 수행실적 및 경영상태 | 정량 | 20점 | 증빙서류 기반 정량 산정 |
| 입찰가격 평가 | 가격 | 10점 | 입찰가격 평점 산식 적용 |

[붙임 1] 산출물 제출 목록
착수 후 15일 이내 사업수행계획서를 제출하고 종료 전 최종 완료보고서를 제출한다.
"""


def _assert_no_middle_dots(testcase: unittest.TestCase, obj: object) -> None:
    if isinstance(obj, str):
        for d in DOTS:
            testcase.assertNotIn(d, obj, f'Prohibited middle dot found in generated text: {obj!r}')
    elif isinstance(obj, dict):
        for k, v in obj.items():
            _assert_no_middle_dots(testcase, k)
            _assert_no_middle_dots(testcase, v)
    elif isinstance(obj, (list, tuple)):
        for item in obj:
            _assert_no_middle_dots(testcase, item)


class TestApex80RfpProposalIntel(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_analyze_rfp_full_9_domains_and_diagnostics(self) -> None:
        rfp_path = self.root / 'sample_rfp.md'
        rfp_path.write_text(SAMPLE_RFP_MD, encoding='utf-8')
        res = analyze_rfp_full(rfp_path)

        self.assertEqual(res['schema'], 'apex-rfp-full-analysis-v1')
        self.assertEqual(res['source_name'], 'sample_rfp.md')
        self.assertIn('차세대 공공 클라우드', res['project_overview']['project_name'])
        self.assertIn('35억원', res['project_overview']['budget'])
        self.assertTrue(res['as_is_status']['current_systems'])
        self.assertTrue(res['as_is_status']['pain_points'])

        req_ids = [r['req_id'] for r in res['requirements']]
        self.assertEqual(req_ids, ['REQ-001', 'SFR-001', 'PER-001', 'REQ-002'])
        self.assertEqual(res['requirements'][0]['origin_type'], 'table')
        self.assertTrue(res['footnotes'])
        self.assertTrue(res['annexes'])
        self.assertTrue(res['deliverables'])
        self.assertTrue(res['technical_conditions']['security'])
        self.assertTrue(res['technical_conditions']['performance'])
        self.assertTrue(res['contract_conditions']['inspection'])
        self.assertTrue(res['contract_conditions']['handover'])
        self.assertTrue(res['contract_conditions']['warranty'])
        self.assertEqual(len(res['evaluation_criteria']), 4)
        self.assertEqual(len(res['writing_guidelines']['toc']), 5)
        self.assertFalse(res['writing_guidelines']['has_explicit_volume_limit'])
        self.assertTrue(res['constraints']['restrictions_and_exceptions'])
        self.assertTrue(res['ambiguities'])

    def test_02_analyze_rfp_detects_omissions_and_numeric_conflicts(self) -> None:
        conflict_rfp = '\n'.join([
            '사업명: 데이터센터 이관 사업',
            'REQ-001 재해복구 기준: RTO 2시간 이내를 준수하여야 한다.',
            'REQ-002 본문 요약: RTO 4시간 이내 복구 체계를 수립하여야 한다.',
            'REQ-003 상세 구현: 대시보드를 구축하여야 한다.',
        ])
        res = analyze_rfp_full(conflict_rfp)
        self.assertTrue(any(c['metric'] == 'RTO' for c in res['conflicts']))
        omission_fields = {o['field'] for o in res['omissions']}
        self.assertIn('budget', omission_fields)
        self.assertIn('period', omission_fields)
        self.assertIn('evaluation_criteria', omission_fields)
        self.assertIn('warranty', omission_fields)

    def test_03_analyze_rfp_pdf_with_table_and_annotation(self) -> None:
        pdf_path = self.root / 'rfp.pdf'
        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((50, 60), 'Project: Smart Gov Cloud RFP')
        page.insert_text((50, 85), 'REQ-010 Cloud DR architecture must meet RTO 1h.')
        page.add_text_annot((50, 120), 'Footnote: excludes scheduled maintenance.')
        doc.save(pdf_path)
        doc.close()

        res = analyze_rfp_full(pdf_path)
        self.assertTrue(any(r['req_id'] == 'REQ-010' for r in res['requirements']))
        self.assertTrue(any(u['origin_type'] == 'footnote' for u in res['footnotes']))

    def test_04_analyze_rfp_hwpx_with_table_and_footnote(self) -> None:
        hwpx_path = self.root / 'rfp.hwpx'
        body = (
            f'<hs:sec xmlns:hs="{HS}" xmlns:hp="{HP}">'
            '<hp:p><hp:run><hp:t>사업명: HWPX 공공 클라우드 전환</hp:t></hp:run></hp:p>'
            '<hp:p><hp:run><hp:tbl rowCnt="2" colCnt="2">'
            '<hp:tr>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>REQ-101</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="0"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>클라우드 이중화 구성을 반드시 준수하여야 한다.</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="1"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '</hp:tr>'
            '<hp:tr>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>SER-102</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="1" colAddr="0"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>보안점검 체크리스트를 제출해야 한다.</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="1" colAddr="1"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '</hp:tr>'
            '</hp:tbl></hp:run></hp:p>'
            '<hp:p><hp:run><hp:footNote><hp:subList><hp:p><hp:run><hp:t>각주: 기존 운영망은 이관 대상에서 제외한다.</hp:t></hp:run></hp:p></hp:subList></hp:footNote></hp:run></hp:p>'
            '</hs:sec>'
        )
        with zipfile.ZipFile(hwpx_path, 'w') as z:
            z.writestr('mimetype', 'application/hwp+zip')
            z.writestr('Contents/content.hpf', '<package><manifest><item id="s0" href="Contents/section0.xml"/></manifest><spine><itemref idref="s0"/></spine></package>')
            z.writestr('Contents/section0.xml', body)

        res = analyze_rfp_full(hwpx_path)
        self.assertEqual(res['project_overview']['project_name'], 'HWPX 공공 클라우드 전환')
        req_ids = [r['req_id'] for r in res['requirements']]
        self.assertIn('REQ-101', req_ids)
        self.assertIn('SER-102', req_ids)
        self.assertTrue(res['tables'])
        self.assertTrue(res['footnotes'])

    def test_05_analyze_rfp_hwp_binary(self) -> None:
        hwp_path = self.root / 'rfp.hwp'
        hwp_path.write_bytes(hwp_fixture('REQ-201 보안 준수 필수'))
        res = analyze_rfp_full(hwp_path)
        self.assertTrue(any(r['req_id'] == 'REQ-201' for r in res['requirements']))

    def test_06_analyze_rfp_xlsx_workbook(self) -> None:
        xlsx_path = self.root / 'rfp_reqs.xlsx'
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '요구사항목록'
        ws.append(['요구사항 ID', '요구사항명', '세부내용'])
        ws.append(['REQ-301', '통합 백업', '일일 증분 백업 및 주간 전체 백업을 수행하여야 한다.'])
        ws2 = wb.create_sheet('평가기준')
        ws2.append(['평가항목', '구분', '배점', '평가방법'])
        ws2.append(['기술성 평가', '정성', '70점', '서면 및 발표'])
        wb.save(xlsx_path)

        res = analyze_rfp_full(xlsx_path)
        self.assertTrue(any(r['req_id'] == 'REQ-301' for r in res['requirements']))
        self.assertEqual(res['requirements'][0]['origin_type'], 'table')
        self.assertEqual(res['evaluation_criteria'][0]['weight'], 70.0)

    def test_07_analyze_rfp_lines_and_inventory_dict_and_errors(self) -> None:
        txt_path = self.root / 'inv_rfp.txt'
        txt_path.write_text('사업명: 인벤토리 테스트\nREQ-401 응답시간 300ms 이하를 보장하여야 한다.\n', encoding='utf-8')
        inv = inventory(self.root, ['inv_rfp.txt'])
        res_inv = analyze_rfp_full(inv)
        self.assertEqual(res_inv['project_overview']['project_name'], '인벤토리 테스트')
        self.assertTrue(any(r['req_id'] == 'REQ-401' for r in res_inv['requirements']))

        res_lines = analyze_rfp_full(['사업명: 라인 리스트', 'REQ-402 무결성 검증을 수행하여야 한다.'])
        self.assertEqual(res_lines['requirements'][0]['req_id'], 'REQ-402')

        with self.assertRaises(FileNotFoundError):
            analyze_rfp_full(self.root / 'missing.md')
        with self.assertRaises(ValueError):
            analyze_rfp_full('   ')

    def test_08_decompose_requirements_deep_subconditions_and_10_sections(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)
        deep = decompose_requirements_deep(rfp)

        self.assertEqual(deep['schema'], 'apex-rfp-deep-decomposition-v1')
        self.assertEqual(deep['requirement_count'], 4)
        self.assertGreaterEqual(deep['sub_condition_count'], 6)
        self.assertEqual(tuple(deep['blueprint_section_titles']), BLUEPRINT_SECTIONS)
        self.assertEqual(len(BLUEPRINT_SECTIONS), 10)

        first_sub = deep['sub_conditions'][0]
        self.assertEqual(first_sub['sub_id'], 'SUB-001')
        self.assertIn(first_sub['origin_type'], ('body', 'table', 'footnote', 'annex'))
        self.assertTrue(first_sub['source_id'])
        self.assertTrue(first_sub['section'])

        for req in deep['requirements']:
            self.assertEqual(len(req['response_blueprint']), 10)
            titles = [sec['title'] for sec in req['response_blueprint']]
            self.assertEqual(tuple(titles), BLUEPRINT_SECTIONS)
            _assert_no_middle_dots(self, req)

    def test_09_detect_rfp_parrot_flags_restatement_and_accepts_concrete(self) -> None:
        req = 'Active-Standby 기반 DR 센터를 구축하고 RTO 2시간 이내 및 RPO 15분 이내를 준수하여야 한다.'
        shallow = 'Active-Standby 기반 DR 센터를 구축하고 RTO 2시간 이내 및 RPO 15분 이내를 성실히 수행하겠다.'
        res_bad = detect_rfp_parrot(req, shallow)
        self.assertTrue(res_bad['is_parrot'])
        self.assertGreater(len(res_bad['missing_elements']), 0)

        concrete = (
            '주센터와 DR센터 간 실시간 DB 로그 복제 아키텍처와 Kubernetes 자동 페일오버 파이프라인을 설계하여 '
            '단계별 절체 절차를 수립하고, DR 전환 설계서 및 모의훈련 결과서를 산출물로 제출하며 '
            '분기별 모의훈련 검증 시험으로 RTO 90분 이내 달성 여부를 점검한다.'
        )
        res_good = detect_rfp_parrot(req, concrete)
        self.assertFalse(res_good['is_parrot'])
        self.assertEqual(res_good['missing_elements'], [])

    def test_10_evaluate_criteria_verified_weights_and_proportional_depth(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)
        ev = analyze_evaluation_criteria(rfp, demo_mode=False)

        self.assertEqual(ev['status'], 'VERIFIED_RFP_WEIGHTS')
        self.assertTrue(ev['source_verified'])
        self.assertFalse(ev['hypothetical_weights_used'])
        self.assertEqual(ev['total_weight'], 100.0)
        self.assertEqual(ev['criteria'][0]['depth_allocation']['recommended_depth_level'], 'HIGH')
        self.assertEqual(ev['criteria'][0]['depth_allocation']['weight_share_pct'], 40.0)
        self.assertTrue(all(c['evaluator_questions'] for c in ev['criteria']))
        self.assertTrue(all(c['response_plan'] for c in ev['criteria']))

    def test_11_evaluate_criteria_blocks_dummy_weights_in_production(self) -> None:
        no_weight_rfp = analyze_rfp_full('\n'.join([
            '사업명: 배점 미명시 사업',
            '# 평가기준',
            '| 평가항목 | 구분 | 평가방법 |',
            '| 기술 아키텍처 | 정성 | 서면 평가 |',
            '| 사업관리 역량 | 정성 | 발표 평가 |',
        ]))
        ev = analyze_evaluation_criteria(no_weight_rfp, demo_mode=False)
        self.assertEqual(ev['status'], 'UNSPECIFIED_IN_RFP')
        self.assertFalse(ev['source_verified'])
        self.assertFalse(ev['hypothetical_weights_used'])
        self.assertEqual(ev['total_weight'], 'UNSPECIFIED_IN_RFP')
        for c in ev['criteria']:
            self.assertEqual(c['weight'], 'UNSPECIFIED_IN_RFP')
            self.assertEqual(c['depth_allocation'], 'UNSPECIFIED_IN_RFP')

        with self.assertRaises(ValueError):
            analyze_evaluation_criteria(no_weight_rfp, demo_mode=False, allow_hypothetical=True)

    def test_12_evaluate_criteria_demo_mode_tags_placeholders(self) -> None:
        no_weight_rfp = analyze_rfp_full('사업명: 데모 사업\n# 평가기준\n평가항목: 기술 역량')
        ev_demo = analyze_evaluation_criteria(no_weight_rfp, demo_mode=True)
        self.assertEqual(ev_demo['status'], 'DEMO_ONLY_HYPOTHETICAL_WEIGHTS')
        self.assertFalse(ev_demo['source_verified'])
        self.assertTrue(ev_demo['hypothetical_weights_used'])
        self.assertTrue(ev_demo['criteria'][0]['demo_placeholder'])

    def test_13_audit_bid_compliance_toc_no_slide_cap_and_role_separation(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)

        good_audit = audit_bid_compliance(rfp, {
            'chapters': [
                {'title': '1. 사업 이해'},
                {'title': '2. 추진 전략'},
                {'title': '3. 기술 및 기능 구현'},
                {'title': '4. 사업관리'},
                {'title': '5. 지원 및 이관'},
            ],
            'artifacts': {
                'presentation_duplicates_detailed_text': False,
                'evidence_mixed_into_narrative_without_tag': False,
            },
        })
        self.assertTrue(good_audit['compliant'])
        self.assertTrue(good_audit['rfp_toc_enforced'])
        self.assertFalse(good_audit['arbitrary_slide_cap_enforced'])
        self.assertEqual(good_audit['slide_cap_policy'], 'NO_ARBITRARY_CAP')
        self.assertIn('상세 제안서', good_audit['role_separation'])
        self.assertIn('발표자료', good_audit['role_separation'])
        self.assertIn('증빙자료', good_audit['role_separation'])

        bad_audit = audit_bid_compliance(rfp, {
            'chapters': [{'title': '2. 추진 전략'}, {'title': '1. 사업 이해'}],
            'arbitrary_slide_cap': 25,
            'artifacts': {'presentation_duplicates_detailed_text': True},
        })
        self.assertFalse(bad_audit['compliant'])
        codes = {v['code'] for v in bad_audit['violations']}
        self.assertIn('RFP_TOC_ORDER_VIOLATION', codes)
        self.assertIn('RFP_TOC_CHAPTER_MISSING', codes)
        self.assertIn('ARBITRARY_SLIDE_CAP_PROHIBITED', codes)
        self.assertIn('ROLE_SEPARATION_VIOLATION', codes)

    def test_14_classify_proposal_claims_5_classes_and_7_vendor_categories(self) -> None:
        claims = [
            {'text': '목표복구시간 RTO 2시간 이내 준수 필수', 'source_id': 'SRC-001', 'from_rfp': True},
            {'text': '이중화 기반 자동 페일오버 아키텍처 적용 방안 제시'},
            {'text': '단, 기존 레거시 연동 시 발주처 협의 후 일정 확정 가정'},
            {'text': '응답 속도 99.9% 향상 달성'},
            # All 7 mandatory vendor evidence categories without verification
            {'text': '공공 클라우드 유사 사업 수행실적 5건 보유'},
            {'text': '특급 기술등급 PM 경력 15년 전문인력 투입'},
            {'text': 'ISMS-P 및 ISO 27001 보유 인증 적용'},
            {'text': '자사 솔루션 기반 자동화 모니터링 모듈 공급'},
            {'text': '총 확정 사업비 및 투입 단가 견적 반영'},
            {'text': '협력사 및 제조사 기술지원 확약 확보'},
            {'text': '하자보증 확약 및 지체상금 법적 확약 이행'},
            # Verified vendor evidence should not require tag
            {'text': 'GS인증 1등급 보유 제품 적용', 'vendor_verified': True, 'evidence_ref': 'KB-CERT-001'},
        ]
        res = classify_proposal_claims(claims)
        self.assertEqual(res['total_claims'], 12)
        self.assertEqual(res['counts']['RFP_FACT'], 1)
        self.assertEqual(res['counts']['PROPOSAL_APPROACH'], 2)  # 1 approach + 1 verified vendor cert
        self.assertEqual(res['counts']['ASSUMPTION'], 1)
        self.assertEqual(res['counts']['UNCONFIRMED'], 1)
        self.assertEqual(res['counts']['VENDOR_EVIDENCE_REQUIRED'], 7)
        self.assertTrue(res['has_unverified_vendor_facts'])

        vendor_claims = [c for c in res['claims'] if c['classification'] == 'VENDOR_EVIDENCE_REQUIRED']
        self.assertEqual(len(vendor_claims), 7)
        self.assertTrue(all(c['tag'] == '[제안사 확인 필요]' for c in vendor_claims))
        seen_cats = {c['vendor_evidence_category'] for c in vendor_claims}
        self.assertEqual(seen_cats, set(VENDOR_EVIDENCE_CATEGORIES.keys()))
        self.assertEqual(set(CLAIM_CLASSES), {'RFP_FACT', 'PROPOSAL_APPROACH', 'ASSUMPTION', 'UNCONFIRMED', 'VENDOR_EVIDENCE_REQUIRED'})

    def test_15_build_proposal_strategy_without_kb_prevents_fabrication(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)
        ev = analyze_evaluation_criteria(rfp, demo_mode=False)
        strat = build_proposal_strategy(rfp, ev, kb_summary=None)

        self.assertEqual(strat['schema'], 'apex-proposal-strategy-v1')
        self.assertTrue(strat['win_themes'])
        self.assertTrue(strat['client_csfs'])
        self.assertTrue(strat['technical_feasibility_proofs'])
        self.assertEqual(strat['capability_separation']['verified_kb_capabilities'], [])
        self.assertTrue(strat['capability_separation']['unverified_competitive_advantages_blocked'])
        self.assertTrue(strat['capability_separation']['vendor_verification_gaps'])
        self.assertTrue(all('[제안사 확인 필요]' in g for g in strat['capability_separation']['vendor_verification_gaps']))

    def test_16_build_proposal_strategy_with_verified_kb(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)
        ev = analyze_evaluation_criteria(rfp, demo_mode=False)
        kb = {
            'verified_capabilities': [
                {'id': 'KB-001', 'title': '공공 클라우드 DR 전환 실적 3건 (실적증명서 확인)', 'evidence_ref': '02_수행실적/case1.pdf', 'verified': True},
                {'id': 'KB-002', 'title': 'CSAP 보안통제 검증 절차서 보유', 'evidence_ref': '04_기술역량/sec.md', 'verified': True},
            ]
        }
        strat = build_proposal_strategy(rfp, ev, kb_summary=kb)
        self.assertEqual(len(strat['capability_separation']['verified_kb_capabilities']), 2)
        self.assertEqual(strat['capability_separation']['vendor_verification_gaps'], [])
        self.assertNotIn('[제안사 확인 필요]', strat['win_themes'][0]['verified_kb_proof'])

    def test_17_zero_middle_dots_and_lf_no_bom_hygiene(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD)
        deep = decompose_requirements_deep(rfp)
        ev = analyze_evaluation_criteria(rfp)
        comp = audit_bid_compliance(rfp)
        strat = build_proposal_strategy(rfp, ev)

        _assert_no_middle_dots(self, deep)
        _assert_no_middle_dots(self, ev)
        _assert_no_middle_dots(self, comp)
        _assert_no_middle_dots(self, strat)

        scripts_dir = Path(__file__).resolve().parent
        for fname in ('apex80_rfp_proposal_intel.py', 'test_apex80.py'):
            raw = (scripts_dir / fname).read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'{fname} must not have UTF-8 BOM')
            self.assertNotIn(b'\r\n', raw, f'{fname} must use LF line endings only')

    def test_18_full_engines_1_to_5_pipeline_integration(self) -> None:
        rfp = analyze_rfp_full(SAMPLE_RFP_MD, source_name='cloud_dr_rfp.md')
        deep = decompose_requirements_deep(rfp)
        ev = analyze_evaluation_criteria(rfp, demo_mode=False)
        comp = audit_bid_compliance(rfp, {'chapters': [{'title': t} for t in rfp['writing_guidelines']['toc']]})
        strat = build_proposal_strategy(rfp, ev)
        claims = classify_proposal_claims([
            {'text': rfp['requirements'][0]['definition'], 'source_id': rfp['requirements'][0]['source_id'], 'from_rfp': True},
            {'text': strat['win_themes'][0]['proposed_approach']},
            {'text': '수행실적 증빙 제출 필요'},
        ])

        self.assertGreaterEqual(deep['sub_condition_count'], len(rfp['requirements']))
        self.assertTrue(ev['source_verified'])
        self.assertTrue(comp['compliant'])
        self.assertGreaterEqual(len(strat['win_themes']), 3)
        self.assertEqual(claims['counts']['VENDOR_EVIDENCE_REQUIRED'], 1)

    def test_19_eval_table_bare_numbers_and_tab_separated_and_non_eval_section(self) -> None:
        pipe_rfp = analyze_rfp_full(
            'SFR-001 x\n3. 제안서 평가기준\n'
            '| 평가항목 | 배점 | 평가방법 |\n'
            '|---|---|---|\n'
            '| 기술능력 | 80 | 정성 |\n'
            '| 입찰가격 | 20 | 정량 |\n'
            '| 합계 | 100 | |\n'
        )
        ev = analyze_evaluation_criteria(pipe_rfp, demo_mode=False)
        self.assertEqual(ev['status'], 'VERIFIED_RFP_WEIGHTS')
        self.assertTrue(ev['source_verified'])
        self.assertEqual(ev['total_weight'], 100.0)
        self.assertEqual([c['name'] for c in ev['criteria']], ['기술능력', '입찰가격'])
        self.assertEqual([c['weight'] for c in ev['criteria']], [80.0, 20.0])

        tsv_rfp = analyze_rfp_full(
            '# 1. 일반사항\n'
            '평가항목\t구분\t가중치\t평가방식\n'
            '아키텍처 적정성\t정성\t60\t발표평가\n'
            '사업수행실적\t정량\t40\t증빙확인\n'
        )
        ev_tsv = analyze_evaluation_criteria(tsv_rfp, demo_mode=False)
        self.assertEqual(ev_tsv['status'], 'VERIFIED_RFP_WEIGHTS')
        self.assertEqual(ev_tsv['total_weight'], 100.0)
        self.assertEqual(len(ev_tsv['criteria']), 2)

    def test_20_vendor_fabrication_guard_regression(self) -> None:
        res = classify_proposal_claims([
            '당사는 공공기관 클라우드 전환 실적 15건을 보유하고 있다.',
            '총 사업비 11억원으로 제안한다',
            '하자보수 3년을 보증한다',
            '응답 속도가 45% 향상된다',
        ])
        c0, c1, c2, c3 = res['claims']
        self.assertEqual(c0['classification'], 'VENDOR_EVIDENCE_REQUIRED')
        self.assertEqual(c0['tag'], '[제안사 확인 필요]')
        self.assertEqual(c0['vendor_evidence_category'], '수행실적')

        self.assertEqual(c1['classification'], 'VENDOR_EVIDENCE_REQUIRED')
        self.assertEqual(c1['tag'], '[제안사 확인 필요]')
        self.assertEqual(c1['vendor_evidence_category'], '확정 사업비 및 견적')

        self.assertEqual(c2['classification'], 'VENDOR_EVIDENCE_REQUIRED')
        self.assertEqual(c2['tag'], '[제안사 확인 필요]')
        self.assertEqual(c2['vendor_evidence_category'], '법적 확약 및 계약상 보증사항')

        self.assertEqual(c3['classification'], 'UNCONFIRMED')
        self.assertEqual(c3['tag'], '[제안사 확인 필요]')

    def test_21_audit_bid_compliance_inline_toc_split_and_toc_key(self) -> None:
        rfp = analyze_rfp_full('제안서 목차: 1. 제안개요 2. 사업이해 3. 수행방안\nREQ-001 보안 준수 필수')
        self.assertEqual(rfp['writing_guidelines']['toc'], ['1. 제안개요', '2. 사업이해', '3. 수행방안'])

        bad = audit_bid_compliance(rfp, {'toc': ['z']})
        self.assertFalse(bad['compliant'])
        self.assertEqual(bad['expected_toc'], ['1. 제안개요', '2. 사업이해', '3. 수행방안'])
        self.assertEqual(len([v for v in bad['violations'] if v['code'] == 'RFP_TOC_CHAPTER_MISSING']), 3)

        reordered = audit_bid_compliance(rfp, {'toc': ['1. 제안개요', '3. 수행방안', '2. 사업이해']})
        self.assertFalse(reordered['compliant'])
        self.assertTrue(any(v['code'] == 'RFP_TOC_ORDER_VIOLATION' for v in reordered['violations']))

        good = audit_bid_compliance(rfp, {'toc': ['1. 제안개요', '2. 사업이해', '3. 수행방안']})
        self.assertTrue(good['compliant'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
