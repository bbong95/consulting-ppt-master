"""Comprehensive unit & E2E tests for APEX V7.0.0 Proposal Deliverables & Release Gate (apex82)."""
from __future__ import annotations

import csv
import datetime as _dt
import io
import json
import re
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl
from pptx import Presentation

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from apex56_integrity import DOTS
import apex80_rfp_proposal_intel as a80
import apex81_proposal_kb_builder as a81
import apex82_proposal_deliverables_gate as a82
import apex83_design_profiles as a83
import apex85_formal_doc_engine as a85
import apex87_live_office_embed as a87

SAMPLE_RFP = """사업명: 공공 클라우드 DR 전환 구축 사업
사업목적: 핵심 대민 시스템의 재해복구(DR) 목표 RPO 15분, RTO 1시간 이내 달성
사업기간: 계약일로부터 6개월
예산: 1,200,000,000원
현행 현황: 노후 온프레미스 서버 및 수동 백업으로 인해 장애 시 복구 지연 발생
작성지침 목차: 1. 사업 이해 및 전략 2. 요구사항 상세 대응 3. 목표 아키텍처 4. 사업관리 및 품질 5. 인력 및 증빙
제약조건: 개인정보보호법 및 국가정보원 보안 가이드라인을 반드시 준수하여야 한다.

요구사항:
REQ-001 클라우드 DR 아키텍처 구축: Active-Standby 이중화 구성 및 RPO 15분 이내, RTO 1시간 이내 달성하여야 한다. 또한 분기 1회 모의훈련을 실시해야 한다.
REQ-002 보안 및 접근통제: 암호화 통신(TLS 1.3) 및 접근통제 체계를 적용하고 취약점 점검을 통과해야 한다.
REQ-003 데이터 이관 및 정합성 검증: 기존 데이터 무결성 100% 검증 및 이관 리허설을 2회 이상 수행해야 한다.

평가항목:
| 평가항목 | 배점 | 평가방법 |
|---|---|---|
| 기술 및 아키텍처 | 50 | 정성 |
| 사업관리 및 품질 | 30 | 정성 |
| 가격평가 | 20 | 정량 |
"""


def _seed_verified_kb(kb_root: Path) -> Path:
    """Create a complete verified 13-folder KB covering all 7 evidence categories."""
    init_res = a81.init_proposal_kb(kb_root)
    base = Path(init_res['kb_root'])
    today_str = _dt.date.today().isoformat()
    next_year_str = (_dt.date.today() + _dt.timedelta(days=365)).isoformat()
    entries = [
        ('02_수행실적', 'perf_dr.md', {
            'title': '공공 클라우드 DR 구축 실적',
            'domain': 'DR_BCP',
            'category': '수행실적',
            'effective_date': today_str,
            'verified': True,
            'evidence_doc': '실적증명서_2025_001.pdf',
        }, '공공기관 클라우드 DR 전환 구축 수행실적 검증 완료.'),
        ('03_전문인력', 'staff_pm.md', {
            'title': '특급 PM 및 DR 아키텍트',
            'domain': 'DR_BCP',
            'category': '투입인력 및 경력',
            'effective_date': today_str,
            'expiry_date': next_year_str,
            'available': True,
            'verified': True,
            'evidence_doc': '경력증명서_홍길동.pdf',
        }, '클라우드 DR 및 정보시스템 구축 특급 기술자 투입 가능.'),
        ('10_인증및증빙', 'cert_iso.md', {
            'title': 'ISO 27001 및 ISO 22301 인증',
            'domain': 'DR_BCP',
            'category': '인증서 및 특허',
            'effective_date': today_str,
            'expiry_date': next_year_str,
            'verified': True,
            'evidence_doc': 'ISO22301_인증서.pdf',
        }, '정보보안 및 업무연속성 인증 보유.'),
        ('04_기술역량', 'tech_dr.md', {
            'title': 'DR 오케스트레이션 솔루션 규격',
            'domain': 'DR_BCP',
            'category': '보유 제품 및 솔루션',
            'effective_date': today_str,
            'verified': True,
            'evidence_doc': '솔루션규격서_DR_v2.pdf',
        }, '자동 전환 오케스트레이션 및 RPO 15분 복제 검증 솔루션.'),
        ('09_가격및산정기준', 'quote_dr.md', {
            'title': '확정 견적 및 노임단가 기준',
            'domain': 'DR_BCP',
            'category': '확정 사업비 및 견적',
            'effective_date': today_str,
            'expiry_date': next_year_str,
            'verified': True,
            'unit_rate_krw': 9000000,
            'evidence_doc': '공식견적서_2026.pdf',
        }, 'SW기술자 노임단가 및 시스템 구축 견적 근거.'),
        ('01_회사현황', 'partner_agreement.md', {
            'title': '클라우드 CSP 협력사 공급 확약',
            'domain': 'DR_BCP',
            'category': '협력사 및 공급사',
            'effective_date': today_str,
            'verified': True,
            'evidence_doc': '제조사기술지원확약서.pdf',
        }, '클라우드 인프라 협력사 기술지원 확약 확보.'),
        ('10_인증및증빙', 'pledge_security.md', {
            'title': '보안서약서 및 청렴계약이행서약서',
            'domain': 'DR_BCP',
            'category': '법적 확약',
            'effective_date': today_str,
            'verified': True,
            'evidence_doc': '보안및청렴확약서.pdf',
        }, '보안서약서 및 하자보수 이행 확약서 준비 완료.'),
    ]
    for folder, fname, meta, body in entries:
        fm_lines = ['---']
        for k, v in meta.items():
            if isinstance(v, bool):
                fm_lines.append(f'{k}: {"true" if v else "false"}')
            else:
                fm_lines.append(f'{k}: {v}')
        fm_lines.extend(['---', body, ''])
        (base / folder / fname).write_text('\n'.join(fm_lines), encoding='utf-8', newline='\n')
    return kb_root


class TestApex82ProposalDeliverablesGate(unittest.TestCase):
    """Test suite for V7.0.0 Engines 11-15 and Unified Orchestrator/CLI."""

    def test_01_enforce_korean_copy_removes_middle_dots_and_preserves_anchors(self) -> None:
        raw = 'REQ-001은 TLS 1.3과 RPO 15분\u00b7RTO 1시간 기준을 통하여 1,200,000,000원 예산 내 달성하는 것이 가능하다.'
        res = a82.enforce_korean_proposal_copy(raw, protected_tokens=['REQ-001', 'TLS 1.3'])
        self.assertEqual(res['status'], 'PASS')
        self.assertTrue(res['dots_clean'])
        self.assertTrue(res['numeric_preserved'])
        self.assertTrue(res['protected_preserved'])
        self.assertNotIn('\u00b7', res['after'])
        self.assertIn('REQ-001', res['after'])
        self.assertIn('TLS 1.3', res['after'])
        self.assertIn('1,200,000,000원', res['after'])

    def test_02_enforce_korean_copy_rejects_empty_text(self) -> None:
        with self.assertRaises(ValueError):
            a82.enforce_korean_proposal_copy('   ')

    def test_03_write_detailed_proposal_10_sections_and_script(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)

        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        self.assertEqual(len(doc['chapters']), 5)
        self.assertEqual(len(doc['requirement_responses']), len(dec['requirements']))
        self.assertGreaterEqual(len(doc['requirement_responses']), 3)
        for resp in doc['requirement_responses']:
            self.assertEqual(len(resp['sections_10']), 10)
            for title in a82.SECTION_TITLES_10:
                self.assertIn(title, resp['sections_10'])
                self.assertTrue(resp['sections_10'][title].strip())
        self.assertIn('제안요약서', doc['executive_summary_md'])
        self.assertIn('발표자 스크립트', doc['presenter_script_md'])
        self.assertFalse(any(c in doc['detailed_proposal_md'] for c in DOTS))

    def test_04_write_detailed_proposal_respects_rfp_toc_priority(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        rfp['writing_guidelines']['toc'] = ['1. 맞춤형 개요', '2. 맞춤형 요구사항', '3. 맞춤형 아키텍처', '4. 맞춤형 관리', '5. 맞춤형 비용']
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)

        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        self.assertEqual(doc['chapters'][0]['title'], '1. 맞춤형 개요')
        self.assertEqual(doc['chapters'][4]['title'], '5. 맞춤형 비용')

    def test_05_compliance_matrices_bidirectional_csv_and_json(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)

        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td)
            comp = a82.build_compliance_matrices(rfp, dec, ev, doc, out_dir=out_dir)
            self.assertEqual(comp['metrics']['req_coverage_pct'], 100.0)
            self.assertEqual(comp['metrics']['sub_coverage_pct'], 100.0)
            self.assertEqual(comp['metrics']['orphan_reqs'], [])
            self.assertEqual(comp['metrics']['orphan_subs'], [])

            rtm_csv = out_dir / '06_requirement_traceability_matrix.csv'
            eval_csv = out_dir / '07_evaluation_mapping_table.csv'
            self.assertTrue(rtm_csv.is_file() and eval_csv.is_file())
            self.assertNotIn(b'\r\n', rtm_csv.read_bytes())
            self.assertFalse(rtm_csv.read_bytes().startswith(b'\xef\xbb\xbf'))
            with rtm_csv.open('r', encoding='utf-8') as f:
                rows = list(csv.reader(f))
            self.assertGreater(len(rows), 1)
            self.assertEqual(rows[0][0], 'req_id')

    def test_06_compliance_matrices_preserves_unspecified_weights(self) -> None:
        no_weight_rfp = """사업명: 배점 미표기 사업
REQ-001 기본 기능: 시스템 기능을 구현해야 한다.
평가항목: 기술성 평가 및 가격 평가
"""
        rfp = a80.analyze_rfp_full(no_weight_rfp)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp, demo_mode=False)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('SI_BUILD', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)

        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)
        for row in comp['evaluation_mapping_table']:
            self.assertEqual(row['max_score'], 'UNSPECIFIED_IN_RFP')
            self.assertFalse(row['score_verified'])

    def test_07_build_proposal_pptx_editable_pretendard_uncapped(self) -> None:
        many_reqs = '\n'.join(
            f'REQ-{i:03d} 기능 요구사항 {i}: 업무 처리 및 감사 로깅을 반드시 제공하여야 한다.'
            for i in range(1, 15)
        )
        rfp = a80.analyze_rfp_full(f'사업명: 대규모 구축 사업\n{many_reqs}')
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('SI_BUILD', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        pairing = a83.pair_for_proposal('SI_BUILD', rfp_title='대규모 구축 사업')

        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / '01_detailed_technical_proposal.pptx'
            res = a82.build_proposal_pptx(doc, pairing, out_pptx, rfp_analysis=rfp)
            self.assertGreaterEqual(res['slide_count'], 18)
            prs = Presentation(out_pptx)
            self.assertEqual(len(prs.slides), res['slide_count'])
            self.assertTrue(any(sh.has_table for sl in prs.slides for sh in sl.shapes))
            self.assertIn('requirement_bento', res['archetypes_used'])
            with zipfile.ZipFile(out_pptx, 'r') as zf:
                s1_xml = zf.read('ppt/slides/slide1.xml').decode('utf-8')
                self.assertIn('Pretendard', s1_xml)

    def test_08_build_bid_presentation_pptx_multi_profile_and_native_chart(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)
        pairing = a83.pair_for_proposal('DR_BCP', rfp_title='공공 클라우드 DR 전환 구축 사업')

        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / '03_bid_presentation.pptx'
            res = a82.build_bid_presentation_pptx(
                rfp, strat, ev, doc, comp, pairing, out_pptx,
                tech_proposal=tech, methodology_plan=meth, cost_plan=cost, evidence_result=evid,
            )
            self.assertGreaterEqual(len(res['profiles_used']), 3)
            self.assertGreaterEqual(len(res['archetypes_used']), 6)
            prs = Presentation(out_pptx)
            self.assertTrue(any(sh.has_chart for sl in prs.slides for sh in sl.shapes))
            self.assertTrue(any(sh.has_table for sl in prs.slides for sh in sl.shapes))
            all_text = '\n'.join(
                sh.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame
            )
            self.assertFalse(any(c in all_text for c in DOTS))

    def test_09_build_offline_motion_html_zero_network_and_d3_v792(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)
        pairing = a83.pair_for_proposal('DR_BCP')

        with tempfile.TemporaryDirectory() as td:
            deck_meta = a82.build_bid_presentation_pptx(
                rfp, strat, ev, doc, comp, pairing, Path(td) / '03.pptx',
                tech_proposal=tech, methodology_plan=meth, cost_plan=cost, evidence_result=evid,
            )
            out_html = Path(td) / '04_offline_motion_deck.html'
            h_res = a82.build_offline_motion_html(deck_meta, comp, {'qa_items': []}, out_html, rfp_analysis=rfp)
            self.assertEqual(h_res['external_url_count'], 0)
            self.assertTrue(h_res['offline_verified_static'])
            self.assertEqual(h_res['d3_version'], '7.9.2')
            raw = out_html.read_text(encoding='utf-8')
            self.assertIn("connect-src 'none'", raw)
            self.assertIn('ArrowRight', raw)
            self.assertIn('v7-deck-payload', raw)
            self.assertIn('filter-guard', raw)
            self.assertIn('7.9.2', raw)
            self.assertEqual(a82._find_external_urls(raw), [])
            self.assertNotIn('https://cdn.', raw.lower())
            self.assertFalse(any(c in raw for c in DOTS))

    def test_10_generate_predicted_qa_outputs(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)
        rt = a82.run_proposal_red_team(rfp, dec, doc, comp, tech_proposal=tech, evidence_result=evid, eval_analysis=ev)
        qa = a82.generate_predicted_qa(rfp, ev, rt, evid)
        self.assertGreaterEqual(qa['total_questions'], 3)
        self.assertIn('평가위원 예상 질의응답', qa['qa_md'])
        self.assertFalse(any(c in qa['qa_md'] for c in DOTS))

    def test_11_red_team_passes_clean_package(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)

        rt = a82.run_proposal_red_team(rfp, dec, doc, comp, tech_proposal=tech, evidence_result=evid, eval_analysis=ev)
        self.assertEqual(rt['status'], 'PASS')
        self.assertEqual(rt['critical_count'], 0)
        self.assertEqual(rt['high_count'], 0)

    def test_12_red_team_flags_middle_dots_parrot_and_dummy_weights(self) -> None:
        rfp = a80.analyze_rfp_full(SAMPLE_RFP)
        dec = a80.decompose_requirements_deep(rfp)
        ev = a80.analyze_evaluation_criteria(rfp)
        ev['hypothetical_weights_used'] = True
        ev['demo_mode'] = False
        strat = a80.build_proposal_strategy(rfp, ev)
        tech = a81.build_technical_proposal(rfp)
        meth = a81.build_methodology_plan('DR_BCP', rfp)
        evid = a81.verify_vendor_evidence(rfp)
        cost = a81.build_cost_resource_plan(rfp, meth)
        doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
        doc['executive_summary_md'] += '\n가운뎃점\u00b7오류'
        doc['requirement_responses'][0]['sections_10'] = {'1. 요구사항 이해': '이중화 구성 및 달성하여야 한다'}
        comp = a82.build_compliance_matrices(rfp, dec, ev, doc)

        rt = a82.run_proposal_red_team(rfp, dec, doc, comp, tech_proposal=tech, evidence_result=evid, eval_analysis=ev)
        self.assertEqual(rt['status'], 'FAIL')
        cats = {f['category'] for f in rt['findings']}
        self.assertIn('middle_dot_violation', cats)
        self.assertIn('dummy_evaluation_weights', cats)
        self.assertIn('10_section_completeness', cats)

    def test_13_release_gate_fail_closed_on_unverified_inputs(self) -> None:
        report = a82.evaluate_proposal_release_gate({})
        self.assertEqual(report['overall_status'], 'BLOCKED')
        self.assertEqual(report['gates_g1_g10']['G1']['status'], 'UNVERIFIED')
        self.assertEqual(report['gates_g1_g10']['G7']['status'], 'UNVERIFIED')
        self.assertEqual(report['gates_g1_g10']['G9']['status'], 'UNVERIFIED')
        self.assertEqual(report['gates_g1_g10']['G10']['status'], 'UNVERIFIED')
        self.assertEqual(report['bid_gates_b1_b8']['B1']['status'], 'UNVERIFIED')
        self.assertEqual(report['bid_gates_b1_b10']['B9']['status'], 'UNVERIFIED')
        self.assertEqual(report['bid_gates_b1_b10']['B10']['status'], 'UNVERIFIED')
        self.assertEqual(report['render_qa']['status'], 'UNVERIFIED')

    def test_14_release_gate_blocks_middle_dots_and_external_urls(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            html_p = out_dir / '04_offline_motion_deck.html'
            html_p.write_text(html_p.read_text(encoding='utf-8') + '<script src="https://cdn.example.com/x.js"></script>', encoding='utf-8', newline='\n')
            md_p = out_dir / '02_executive_summary.md'
            md_p.write_text(md_p.read_text(encoding='utf-8') + '\n금지\u00b7문자\n', encoding='utf-8', newline='\n')

            rfp = a80.analyze_rfp_full(SAMPLE_RFP)
            ev = a80.analyze_evaluation_criteria(rfp)
            report = a82.evaluate_proposal_release_gate({
                'out_dir': out_dir,
                'rfp_analysis': rfp,
                'eval_analysis': ev,
                'kb_leak_scan': {'leaks': []},
            })
            self.assertEqual(report['overall_status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G8']['status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G2']['status'], 'BLOCKED')
            self.assertEqual(report['bid_gates_b1_b8']['B5']['status'], 'BLOCKED')

    def test_15_release_gate_blocks_missing_deliverable(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            (out_dir / '05_presenter_script.md').unlink()
            report = a82.evaluate_proposal_release_gate({'out_dir': out_dir})
            self.assertEqual(report['overall_status'], 'BLOCKED')
            self.assertIn('05_presenter_script.md', report['missing_deliverables'])
            self.assertEqual(report['bid_gates_b1_b8']['B8']['status'], 'BLOCKED')

    def test_16_e2e_deliverables_draft_pending_vendor_evidence(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'proposal_out'
            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_EVIDENCE')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])
            self.assertGreater(res['gate_report']['vendor_evidence_pending_count'], 0)
            for fname in a82.DELIVERABLE_FILENAMES:
                fp = out_dir / fname
                self.assertTrue(fp.is_file(), f'Missing deliverable: {fname}')
                self.assertGreater(fp.stat().st_size, 0, f'Empty deliverable: {fname}')
            self.assertTrue((out_dir / '12_pm_plan_annex').is_dir())

    def test_17_e2e_deliverables_submission_ready_with_verified_kb(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            kb_root = _seed_verified_kb(Path(td) / 'kb_root')
            out_dir = Path(td) / 'proposal_ready'
            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir, kb_dir=kb_root)
            self.assertEqual(res['overall_status'], 'SUBMISSION_READY')
            self.assertEqual(res['gate_report']['vendor_evidence_pending_count'], 0)
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])

    def test_18_cli_subcommands_end_to_end(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            rfp_file = td_p / 'rfp.txt'
            rfp_file.write_text(SAMPLE_RFP, encoding='utf-8', newline='\n')
            kb_dir = td_p / 'kb'
            out_dir = td_p / 'out'

            with redirect_stdout(io.StringIO()):
                self.assertEqual(a82.main(['analyze', str(rfp_file), '--out', str(td_p / 'an.json')]), 0)
                self.assertEqual(a82.main(['decompose', str(rfp_file), '--out', str(td_p / 'dec.json')]), 0)
                self.assertEqual(a82.main(['evaluate', str(rfp_file), '--out', str(td_p / 'ev.json')]), 0)
                self.assertEqual(a82.main(['kb-init', str(kb_dir)]), 0)
                self.assertEqual(a82.main(['kb-audit', str(kb_dir)]), 0)
                self.assertEqual(a82.main(['run', str(rfp_file), '--out', str(out_dir)]), 0)
                self.assertEqual(a82.main(['gate', str(out_dir)]), 2)
                self.assertEqual(a82.main(['gate', str(out_dir), '--rfp', str(rfp_file)]), 0)

    def test_19_all_generated_files_lf_no_bom_zero_middle_dots(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            for fname in a82.DELIVERABLE_FILENAMES:
                fp = out_dir / fname
                raw_bytes = fp.read_bytes()
                self.assertFalse(raw_bytes.startswith(b'\xef\xbb\xbf'), f'BOM found in {fname}')
                if fp.suffix.lower() in ('.md', '.csv', '.json', '.html'):
                    self.assertNotIn(b'\r\n', raw_bytes, f'CRLF found in {fname}')
                    txt = raw_bytes.decode('utf-8')
                    self.assertFalse(any(c in txt for c in DOTS), f'Middle dot found in {fname}')
                elif fp.suffix.lower() in ('.pptx', '.docx', '.hwpx', '.xlsx'):
                    with zipfile.ZipFile(fp, 'r') as zf:
                        for zname in zf.namelist():
                            if zname.endswith('.xml'):
                                xml_txt = zf.read(zname).decode('utf-8', errors='ignore')
                                self.assertFalse(any(c in xml_txt for c in DOTS), f'Middle dot in {fname}:{zname}')

    def test_20_zero_network_imports_offline_invariant(self) -> None:
        src = (SCRIPTS_DIR / 'apex82_proposal_deliverables_gate.py').read_text(encoding='utf-8')
        for forbidden in ('import requests', 'import httpx', 'import aiohttp', 'urllib.request'):
            self.assertNotIn(forbidden, src)

    def test_21_corrupt_pptx_fails_closed_without_crashing(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            (out_dir / '03_bid_presentation.pptx').write_bytes(b'not-a-valid-zip-or-pptx')
            report = a82.evaluate_proposal_release_gate({'out_dir': out_dir})
            self.assertEqual(report['overall_status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G5']['status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G6']['status'], 'BLOCKED')

    def test_22_cli_gate_rfp_blocks_truncated_proposal_md(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            rfp_file = td_p / 'rfp.txt'
            rfp_file.write_text(SAMPLE_RFP, encoding='utf-8', newline='\n')
            out_dir = td_p / 'out'
            a82.generate_proposal_package(rfp_file, out_dir)
            (out_dir / '01_detailed_technical_proposal.md').write_text('# 빈 문서\n[제안사 확인 필요]\n', encoding='utf-8', newline='\n')
            with redirect_stdout(io.StringIO()):
                rc = a82.main(['gate', str(out_dir), '--rfp', str(rfp_file)])
            self.assertEqual(rc, 2)
            rep = json.loads((out_dir / '10_proposal_quality_gate_report.json').read_text(encoding='utf-8'))
            self.assertEqual(rep['overall_status'], 'BLOCKED')
            self.assertEqual(rep['gates_g1_g10']['G4']['status'], 'BLOCKED')
            self.assertEqual(rep['bid_gates_b1_b8']['B2']['status'], 'BLOCKED')

    def test_23_vendor_evidence_md_contains_specific_proof_docs(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            ev_md = (out_dir / '08_vendor_required_evidence.md').read_text(encoding='utf-8')
            self.assertIn('실적증명서', ev_md)
            self.assertIn('경력증명서', ev_md)
            self.assertIn('인증서 사본', ev_md)
            self.assertIn('견적서', ev_md)

    # -----------------------------------------------------------------------
    # V7.0.0 Upgrades & Audit P0-4/P0-5 Regression Tests (test_24 .. test_34)
    # -----------------------------------------------------------------------

    def test_24_multi_file_rfp_bundle_and_prebid_inquiry_xlsx_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            f1 = td_p / '01_공고문.txt'
            f2 = td_p / '02_제안요청서.txt'
            f1.write_text(
                '사업명: 차세대 통합 재해복구 구축 사업\n예산: 1,500,000,000원\n사업기간: 계약일로부터 8개월\n',
                encoding='utf-8', newline='\n',
            )
            f2.write_text(
                '사업명: 차세대 통합 재해복구 구축 사업\n예산: 1,200,000,000원\n사업기간: 계약일로부터 6개월\n'
                'REQ-001 DR 아키텍처: RPO 15분 이내, RTO 1시간 이내로 구축하여야 한다.\n'
                '평가항목: 기술성 평가 및 가격 평가\n',
                encoding='utf-8', newline='\n',
            )
            out_dir = td_p / 'bundle_out'
            res = a82.generate_proposal_package([f1, f2], out_dir)
            self.assertTrue(res['prebid_inquiry']['has_cross_doc_conflicts'])
            self.assertTrue((out_dir / '11_prebid_inquiry_sheet.xlsx').is_file())
            self.assertTrue((out_dir / '11_prebid_inquiry_sheet.md').is_file())
            self.assertTrue((out_dir / '11_prebid_inquiry_sheet.json').is_file())

            wb = openpyxl.load_workbook(out_dir / '11_prebid_inquiry_sheet.xlsx', data_only=False)
            ws = wb.active
            formulas = [
                str(cell.value) for row in ws.iter_rows() for cell in row
                if isinstance(cell.value, str) and cell.value.startswith('=')
            ]
            self.assertTrue(any('COUNTA(' in f for f in formulas))
            self.assertTrue(any('COUNTIF(' in f for f in formulas))

    def test_25_formal_docx_hwpx_roundtrip_and_content_envelope(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            out_dir = td_p / 'formal_out'
            env_file = td_p / 'content_envelope.json'
            env_file.write_text(json.dumps({
                'summary': '엔벨로프 주입 요약: RPO 15분\u00b7RTO 1시간 목표를 아키텍처로 보증한다.',
                'sections': {
                    'CH-01': {
                        'paragraphs': ['엔벨로프 보강 전략: Active-Standby 이중화 및 자동 전환 검증 체계를 적용한다.'],
                    },
                },
            }, ensure_ascii=False), encoding='utf-8', newline='\n')

            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir, content_json=env_file)
            self.assertTrue(res['formal_docs']['all_passed'])
            for hf in ('01_detailed_technical_proposal.hwpx', '02_executive_summary.hwpx', '05_presenter_script.hwpx'):
                rt = a85.verify_hwpx_roundtrip(out_dir / hf)
                self.assertTrue(rt['passed'], f'HWPX roundtrip failed: {hf}')
            for df in (
                '01_detailed_technical_proposal.docx',
                '02_executive_summary.docx',
                '05_presenter_script.docx',
                '08_vendor_required_evidence.docx',
                '09_evaluator_predicted_qa.docx',
            ):
                dv = a85.verify_docx_structure(out_dir / df)
                self.assertTrue(dv['passed'], f'DOCX check failed: {df}')

            prop_md = (out_dir / '01_detailed_technical_proposal.md').read_text(encoding='utf-8')
            self.assertIn('엔벨로프 보강 전략', prop_md)
            self.assertFalse(any(c in prop_md for c in DOTS))

            # Unverified vendor claim in content_json must fail closed
            bad_env = td_p / 'bad_env.json'
            bad_env.write_text(json.dumps({
                'sections': {'CH-01': {'paragraphs': ['당사는 유사사업 15건 수행 실적을 보유하고 있다.']}},
            }, ensure_ascii=False), encoding='utf-8', newline='\n')
            with self.assertRaises(ValueError):
                a82.generate_proposal_package(SAMPLE_RFP, td_p / 'bad_out', content_json=bad_env)

    def test_26_diverse_archetypes_no_truncation_and_template_lock(self) -> None:
        long_detail = (
            '이중화 복제 채널은 동기식 로그 전송과 비동기 체크포인트 검증을 결합하여 '
            '장애 발생 시 데이터 손실 없이 자동 전환되도록 설계하며 모든 전환 절차는 '
            'UNIQUE_LONG_MARKER_V7_END 토큰까지 누락 없이 제안서에 수록하여야 한다.'
        )
        rfp_txt = (
            '사업명: 무절단 템플릿 검증 사업\n'
            f'REQ-001 무절단 복구: {long_detail}\n'
            '평가항목:\n| 평가항목 | 배점 | 평가방법 |\n|---|---|---|\n| 기술성 | 80 | 정성 |\n| 가격 | 20 | 정량 |\n'
        )
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            tpl_path = td_p / 'corp_template.pptx'
            tpl_prs = Presentation()
            s0 = tpl_prs.slides.add_slide(tpl_prs.slide_layouts[6])
            tb = s0.shapes.add_textbox(100000, 100000, 1000000, 400000)
            tb.text_frame.text = 'CORP_MASTER_ANCHOR'
            tpl_prs.save(tpl_path)
            tpl_sha_before = a82.sha(tpl_path)

            out_dir = td_p / 'tpl_out'
            res = a82.generate_proposal_package(rfp_txt, out_dir, template_pptx=tpl_path)
            self.assertEqual(a82.sha(tpl_path), tpl_sha_before)
            self.assertTrue(res['prop_pptx']['template_locked'])
            self.assertTrue(res['bid_pptx']['template_locked'])

            prs = Presentation(out_dir / '01_detailed_technical_proposal.pptx')
            all_text = '\n'.join(sh.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame)
            self.assertIn('CORP_MASTER_ANCHOR', all_text)
            self.assertIn('UNIQUE_LONG_MARKER_V7_END', all_text)

    def test_27_synced_1to1_speaker_script_and_duration_distribution(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'script_out'
            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir, duration_min=20.0)
            prs = Presentation(out_dir / '03_bid_presentation.pptx')
            scr_md = (out_dir / '05_presenter_script.md').read_text(encoding='utf-8')
            slide_headers = re.findall(r'^##\s+Slide\s+\d+:', scr_md, flags=re.M)
            self.assertEqual(len(slide_headers), len(prs.slides))
            self.assertEqual(res['synced_script']['slide_count'], len(prs.slides))
            total_sum = round(sum(s['duration_min'] for s in res['synced_script']['slides']), 1)
            self.assertAlmostEqual(total_sum, 20.0, places=1)

    def test_28_compliance_xlsx_formula_workbooks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'xlsx_out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            for fname in ('06_requirement_traceability_matrix.xlsx', '07_evaluation_mapping_table.xlsx'):
                wb = openpyxl.load_workbook(out_dir / fname, data_only=False)
                ws = wb.active
                fmls = [str(c.value) for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('=')]
                self.assertTrue(any('COUNTA(' in f for f in fmls), f'Missing COUNTA in {fname}')
                self.assertTrue(any('COUNTIF(' in f for f in fmls), f'Missing COUNTIF in {fname}')
            wb_ev = openpyxl.load_workbook(out_dir / '07_evaluation_mapping_table.xlsx', data_only=False)
            ev_fmls = [str(c.value) for row in wb_ev.active.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('=')]
            self.assertTrue(any('SUM(' in f for f in ev_fmls))

    def test_29_pm_plan_annex_baseline_only_no_fake_actuals(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'pm_annex_out'
            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            annex_dir = out_dir / '12_pm_plan_annex'
            self.assertTrue(annex_dir.is_dir())
            self.assertTrue(any(annex_dir.iterdir()))
            self.assertEqual(res['pm_annex'].get('mode'), 'PLAN_BASELINE_ONLY')
            prop_md = (out_dir / '01_detailed_technical_proposal.md').read_text(encoding='utf-8')
            self.assertIn('12_pm_plan_annex', prop_md)

    def test_30_opt_in_interactive_office_pptx_macro_free(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'inter_out'
            res = a82.generate_proposal_package(SAMPLE_RFP, out_dir, interactive_office=True)
            inter_pptx = out_dir / '03_bid_presentation_interactive.pptx'
            self.assertTrue(inter_pptx.is_file())
            val = a87.validate_interactive_pptx(inter_pptx)
            self.assertTrue(val['valid'])
            self.assertTrue(val['macro_free'])
            self.assertTrue(val['reopen_ok'])
            self.assertEqual(val['errors'], [])
            self.assertGreaterEqual(val['webextension_count'], 2)
            with zipfile.ZipFile(inter_pptx, 'r') as zf:
                self.assertFalse(any('vbaproject.bin' in n.lower() for n in zf.namelist()))
            self.assertEqual(res['gate_report']['bid_gates_b1_b10']['B10']['status'], 'PASS')

    def test_31_red_team_high_finding_blocks_release_gate(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'rt_high'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            rfp = a80.analyze_rfp_full(SAMPLE_RFP)
            dec = a80.decompose_requirements_deep(rfp)
            ev = a80.analyze_evaluation_criteria(rfp)
            strat = a80.build_proposal_strategy(rfp, ev)
            tech = a81.build_technical_proposal(rfp)
            meth = a81.build_methodology_plan('DR_BCP', rfp)
            evid = a81.verify_vendor_evidence(rfp)
            cost = a81.build_cost_resource_plan(rfp, meth)
            doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
            comp = a82.build_compliance_matrices(rfp, dec, ev, doc)

            report = a82.evaluate_proposal_release_gate({
                'out_dir': out_dir,
                'rfp_analysis': rfp,
                'compliance': comp,
                'eval_analysis': ev,
                'proposal_doc': doc,
                'evidence_result': evid,
                'design_pairing': a83.pair_for_proposal('DR_BCP'),
                'kb_leak_scan': {'leaks': []},
                'external_refs_audit': {'audited': True, 'verified': True},
                'red_team': {
                    'status': 'FAIL',
                    'critical_count': 0,
                    'high_count': 1,
                    'checks_executed': ['anti_parrot_specificity'],
                },
            })
            self.assertEqual(report['overall_status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G9']['status'], 'BLOCKED')

    def test_32_post_write_ooxml_zip_leak_scan_blocks_secret_and_pii(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'leak_out'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            pptx_p = out_dir / '03_bid_presentation.pptx'
            with zipfile.ZipFile(pptx_p, 'a') as zf:
                zf.writestr('ppt/slides/slide_leak_test.xml', '<p:sld><a:t>sk-proj-TestSecretKey1234567890ABCDEF</a:t></p:sld>')
            report = a82.evaluate_proposal_release_gate({'out_dir': out_dir, 'kb_leak_scan': {'leaks': []}})
            self.assertEqual(report['overall_status'], 'BLOCKED')
            self.assertEqual(report['gates_g1_g10']['G10']['status'], 'BLOCKED')
            self.assertTrue(report['ooxml_leak_findings'])

    def test_33_g4_numeric_anchor_and_g7_external_ref_fail_closed(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'g4_g7'
            a82.generate_proposal_package(SAMPLE_RFP, out_dir)
            rfp = a80.analyze_rfp_full(SAMPLE_RFP)
            dec = a80.decompose_requirements_deep(rfp)
            ev = a80.analyze_evaluation_criteria(rfp)
            strat = a80.build_proposal_strategy(rfp, ev)
            tech = a81.build_technical_proposal(rfp)
            meth = a81.build_methodology_plan('DR_BCP', rfp)
            evid = a81.verify_vendor_evidence(rfp)
            cost = a81.build_cost_resource_plan(rfp, meth)
            doc = a82.write_detailed_proposal(rfp, dec, strat, tech, meth, cost, evid, eval_analysis=ev)
            comp = a82.build_compliance_matrices(rfp, dec, ev, doc)

            # Alter budget token in detailed_proposal_md so G4 fails
            doc['detailed_proposal_md'] = doc['detailed_proposal_md'].replace('1,200,000,000', '999,000,000')
            rep = a82.evaluate_proposal_release_gate({
                'out_dir': out_dir,
                'rfp_analysis': rfp,
                'compliance': comp,
                'eval_analysis': ev,
                'proposal_doc': doc,
                'evidence_result': evid,
                'design_pairing': a83.pair_for_proposal('DR_BCP'),
                'kb_leak_scan': {'leaks': []},
                'external_refs_audit': {'audited': True, 'verified': False, 'unverified_refs': ['LAW-01']},
            })
            self.assertEqual(rep['overall_status'], 'BLOCKED')
            self.assertEqual(rep['gates_g1_g10']['G4']['status'], 'BLOCKED')
            self.assertEqual(rep['gates_g1_g10']['G7']['status'], 'BLOCKED')

    def test_34_render_qa_false_unverified_and_cli_v7_flags(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            f1 = td_p / 'rfp1.txt'
            f2 = td_p / 'rfp2.txt'
            f1.write_text('사업명: CLI 통합 검증 사업\n예산: 500,000,000원\n', encoding='utf-8', newline='\n')
            f2.write_text('REQ-001 보안 인증: TLS 1.3 암호화 통신을 적용하여야 한다.\n평가항목:\n| 항목 | 배점 |\n|---|---|\n| 기술 | 100 |\n', encoding='utf-8', newline='\n')
            out_dir = td_p / 'cli_out'
            with redirect_stdout(io.StringIO()):
                rc = a82.main([
                    'run',
                    '--rfp', str(f1),
                    '--rfp', str(f2),
                    '--out', str(out_dir),
                    '--duration-min', '12',
                    '--theme', 'D11',
                    '--interactive-office',
                ])
            self.assertEqual(rc, 0)
            rep = json.loads((out_dir / '10_proposal_quality_gate_report.json').read_text(encoding='utf-8'))
            self.assertEqual(rep['render_qa']['status'], 'UNVERIFIED')
            self.assertFalse(rep['render_qa']['executed'])
            self.assertEqual(rep['render_qa']['render_visual_gate'], 'UNVERIFIED')
            self.assertEqual(rep['render_qa']['browser_3vp_gate'], 'UNVERIFIED')
            self.assertTrue((out_dir / '03_bid_presentation_interactive.pptx').is_file())


if __name__ == '__main__':
    unittest.main(verbosity=2)
