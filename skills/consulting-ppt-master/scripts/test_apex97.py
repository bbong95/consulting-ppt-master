"""Offline/CI-safe unit and negative-fixture tests for `apex97_isp_ismp_methodology.py`."""
from __future__ import annotations

import contextlib
import io
import json
import re
import sys
import unittest
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex80_rfp_proposal_intel as a80  # noqa: E402
import apex97_isp_ismp_methodology as a97  # noqa: E402
from apex56_integrity import DOTS  # noqa: E402


OWNED_FILES = [
    SCRIPTS_DIR / 'apex97_isp_ismp_methodology.py',
    SCRIPTS_DIR / 'test_apex97.py',
    SCRIPTS_DIR.parent / 'references' / 'nia-methodology-catalog.json',
]


class TestApex97Methodology(unittest.TestCase):
    def test_01_owned_files_lf_nobom_zero_middle_dots_no_network(self) -> None:
        for fp in OWNED_FILES:
            self.assertTrue(fp.is_file(), f'missing owned file: {fp}')
            raw = fp.read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'BOM found in {fp}')
            self.assertNotIn(b'\r\n', raw, f'CRLF found in {fp}')
            text = raw.decode('utf-8')
            if fp.suffix in ('.json', '.md'):
                for dot in DOTS:
                    self.assertNotIn(dot, text, f'middle dot {dot!r} found in {fp}')
        src = (SCRIPTS_DIR / 'apex97_isp_ismp_methodology.py').read_text(encoding='utf-8')
        for mod in ('urllib', 'requests', 'httpx', 'aiohttp', 'http.client', 'socket'):
            self.assertIsNone(re.search(rf'^\s*(?:import|from)\s+{re.escape(mod)}\b', src, re.M))

    def test_02_catalog_completeness_isp_17_ismp_20_review_12(self) -> None:
        cat = a97.load_methodology_catalog()
        self.assertEqual(cat['schema'], 'apex-nia-methodology-catalog-v1')
        self.assertEqual(len(cat['isp_phases']), 4)
        self.assertEqual(len(cat['isp_activities']), 17)
        self.assertEqual([a['id'] for a in cat['isp_activities']], [f'ISP-{i:02d}' for i in range(1, 18)])
        self.assertEqual(len(cat['ismp_phases']), 4)
        self.assertEqual(len(cat['ismp_activities']), 20)
        self.assertEqual([a['id'] for a in cat['ismp_activities']], [f'ISMP-{i:02d}' for i in range(1, 21)])
        self.assertEqual(len(cat['isp_review_checklist']), 12)
        self.assertEqual([r['id'] for r in cat['isp_review_checklist']], [f'ISP-R{i:02d}' for i in range(1, 13)])
        self.assertFalse(cat['statutory_exception_criteria']['auto_exempt_allowed'])
        self.assertTrue(cat['revision_2025_12']['dpg_committee_abolished'])

    def test_03_negative_under_20eok_never_auto_exempted_and_triggers_checked(self) -> None:
        # Negative fixture: <20억 KRW project explicitly requesting auto-exemption
        profile = {
            'project_name': '지방자치단체 재해복구 신규구축 소규모 정보시스템',
            'total_build_cost_krw': 1_500_000_000,
            'auto_exempt': True,
            'request_auto_exempt': True,
            'is_new_build': True,
            'has_disaster_recovery': True,
            'is_multi_ministry': True,
        }
        res = a97.classify_methodology(profile)
        self.assertFalse(res['auto_exempt'])
        self.assertFalse(res['exemption_allowed'])
        self.assertTrue(res['auto_exempt_rejected'])
        self.assertEqual(res['review_status'], 'CONDITIONAL_REVIEW_REQUIRED')
        self.assertTrue(res['small_scale_plan_required'])
        self.assertTrue(res['pre_consultation_required'])
        matched_labels = {t['label'] for t in res['statutory_triggers_matched']}
        self.assertTrue({'신규구축', '재해복구', '다부처 연계'}.issubset(matched_labels))
        # Even without statutory flags, <20억 must still require CONDITIONAL_REVIEW_REQUIRED
        plain_small = a97.classify_methodology({'project_name': '단순 기능 보완', 'budget_eok': 8.5})
        self.assertFalse(plain_small['auto_exempt'])
        self.assertEqual(plain_small['review_status'], 'CONDITIONAL_REVIEW_REQUIRED')
        self.assertTrue(plain_small['small_scale_plan_required'])

    def test_04_readiness_routes_ismp_vs_isp_and_agency_plan_budget_rule(self) -> None:
        ismp_prof = {
            'project_name': '차세대 민원포털 재구축',
            'total_build_cost_krw': 6_500_000_000,
            'readiness': {'Q1': True, 'Q2': True, 'Q3': True, 'Q4': True},
        }
        r_ismp = a97.classify_methodology(ismp_prof)
        self.assertEqual(r_ismp['recommended_methodology'], 'ISMP')
        self.assertEqual(r_ismp['review_status'], 'STANDARD_REVIEW_REQUIRED')
        self.assertTrue(r_ismp['procedure_separation']['combined_single_pass_prohibited'])

        isp_prof = {
            'project_name': '신규 AI 기반 공공서비스 전략 수립',
            'total_build_cost_krw': 4_000_000_000,
            'readiness': {'Q1': True, 'Q2': False, 'Q3': False, 'Q4': False},
        }
        r_isp = a97.classify_methodology(isp_prof)
        self.assertEqual(r_isp['recommended_methodology'], 'ISP')

        agency_prof = {
            'project_name': '기관 중장기 정보화 기본계획',
            'total_build_cost_krw': 3_000_000_000,
            'multi_year_agency_plan': True,
        }
        r_ag = a97.classify_methodology(agency_prof)
        self.assertEqual(r_ag['recommended_methodology'], 'AGENCY_LONG_TERM_PLAN')
        self.assertFalse(r_ag['budget_request_allowed_for_system_build'])

    def test_05_build_activity_graph_isp_ismp_and_cloud_first_revision(self) -> None:
        g_isp = a97.build_activity_graph('ISP', include_cloud_first=True)
        self.assertEqual(g_isp['phase_count'], 4)
        self.assertEqual(g_isp['activity_count'], 17)
        self.assertTrue(g_isp['acyclic'])
        self.assertEqual(len(g_isp['topological_order']), 17)
        isp12 = next(n for n in g_isp['nodes'] if n['id'] == 'ISP-12')
        self.assertEqual(
            isp12['cloud_first_revision']['cloud_priority_order'],
            ['민간클라우드', '공공클라우드', '자체클라우드', '장비도입'],
        )
        self.assertTrue(isp12['cloud_first_revision']['dr_integration_review'])

        g_ismp = a97.build_activity_graph('ISMP', include_cloud_first=True)
        self.assertEqual(g_ismp['phase_count'], 4)
        self.assertEqual(g_ismp['activity_count'], 20)
        self.assertTrue(g_ismp['acyclic'])
        ismp04 = next(n for n in g_ismp['nodes'] if n['id'] == 'ISMP-04')
        ismp05 = next(n for n in g_ismp['nodes'] if n['id'] == 'ISMP-05')
        self.assertTrue(ismp04['no_standalone_deliverable'])
        self.assertTrue(ismp05['optional'])

        g_no_cloud = a97.build_activity_graph('ISP', include_cloud_first=False)
        self.assertTrue(g_no_cloud['warnings'])

    def test_06_derive_isp_deliverables_15_groups_and_cost_separation(self) -> None:
        prof = {
            'project_name': '공공데이터 통합 플랫폼 ISP',
            'total_build_cost_krw': 5_200_000_000,
            'ops_cost_krw': 800_000_000,
        }
        res = a97.derive_isp_deliverables(prof)
        self.assertEqual(res['total_isp_activities'], 17)
        self.assertEqual(res['selected_activity_count'], 17)
        self.assertEqual(res['deliverable_group_count'], 15)
        self.assertEqual(res['omitted_activities'], [])
        self.assertTrue(res['cost_scope_separation']['ops_cost_excluded_from_build_cost'])
        self.assertFalse(res['cost_scope_separation']['tco_mixed_with_build_cost'])
        dg15 = next(d for d in res['deliverables'] if d['deliverable_id'] == 'ISP-DG-15')
        self.assertEqual(dg15['activity_ids'], ['ISP-15', 'ISP-16', 'ISP-17'])

        partial = a97.derive_isp_deliverables(prof, selected_activities=['ISP-01', 'ISP-02', 'ISP-15'])
        self.assertEqual(partial['selected_activity_count'], 3)
        self.assertEqual(len(partial['omitted_activities']), 14)

    def test_07_derive_ismp_requirements_with_apex80_rfp_integration(self) -> None:
        rfp_text = """
        1. 사업개요
        사업명: 차세대 재난안전 연계 시스템 ISMP 및 구축 준비
        예산: 35억원
        2. 상세 요구사항
        FNR-001 민원 접수 및 실시간 현황 대시보드 기능을 제공하여야 한다.
        SFR-002 대외 기관 API 연계 및 상용SW 패키지 분리발주 대상을 검토하여야 한다.
        SER-001 개인정보 암호화 및 접근통제 기준을 준수하여야 한다.
        PER-001 재해복구 RTO 2시간 이내, RPO 15분 이내를 충족하여야 한다.
        PMR-001 사업수행계획서 및 주간 진도보고를 제출하여야 한다.
        """
        rfp_analysis = a80.analyze_rfp_full(rfp_text, source_name='synthetic_ismp_rfp.txt')
        prof = {
            'project_name': '차세대 재난안전 연계 시스템',
            'total_build_cost_krw': 3_500_000_000,
            'readiness': {'Q1': True, 'Q2': True, 'Q3': True, 'Q4': True},
        }
        res = a97.derive_ismp_requirements(prof, rfp_analysis=rfp_analysis)
        self.assertEqual(res['requirement_count'], len(rfp_analysis['requirements']))
        self.assertGreaterEqual(res['requirement_count'], 5)
        req_ids_in_trace = {row['req_id'] for row in res['traceability_matrix']}
        self.assertTrue({'FNR-001', 'SFR-002', 'SER-001', 'PER-001', 'PMR-001'}.issubset(req_ids_in_trace))
        act04 = next(a for a in res['activities_plan'] if a['activity_id'] == 'ISMP-04')
        self.assertEqual(act04['execution_mode'], 'TRACE_RECORD_ONLY')
        self.assertFalse(act04['standalone_document_required'])
        act05 = next(a for a in res['activities_plan'] if a['activity_id'] == 'ISMP-05')
        self.assertEqual(act05['execution_mode'], 'OPTIONAL_OMITTED')
        self.assertTrue(act05['omit_reason'])
        self.assertTrue(res['split_procurement_candidates'])
        self.assertTrue(res['cloud_and_dr_checkpoints']['dr_transition_included'])

    def test_08_audit_review_2025_12_cloud_dr_and_negative_fixtures_nia_f05_f07(self) -> None:
        # Negative fixture: legacy DPG-only review + orphan initiative + mixed ops cost
        bad_bundle = {
            'dpg_only_review': True,
            'business_goals': ['G-01'],
            'initiatives': [
                {'id': 'INIT-01', 'goal_id': 'G-01', 'build_cost_krw': 1_000_000_000},
                {'id': 'INIT-ORPHAN', 'build_cost_krw': 500_000_000},
            ],
            'total_build_cost_krw': 2_000_000_000,
            'ops_cost_krw': 500_000_000,
            'ops_cost_included_in_build_cost': True,
            'review_evidence': {
                f'ISP-R{i:02d}': {'verified': True, 'evidence': '증빙 확인'}
                for i in range(1, 13)
            },
        }
        bad_audit = a97.audit_review(bad_bundle, {'project_name': '소규모', 'budget_krw': 1_500_000_000})
        by_id = {x['id']: x for x in bad_audit['items']}
        self.assertEqual(bad_audit['overall_verdict'], 'CORRECTION_REQUIRED')
        self.assertTrue(bad_audit['conditional_review_required'])
        self.assertEqual(by_id['ISP-R02']['status'], 'FAIL')
        self.assertEqual(by_id['ISP-R10']['status'], 'FAIL')
        self.assertEqual(by_id['ISP-R11']['status'], 'FAIL')
        self.assertIn('INIT-ORPHAN', bad_audit['orphan_initiatives'])

        # Passing fixture with 2025.12 cloud-first + DR + reconciled build cost + TTA sizing
        good_bundle = {
            'business_goals': ['G-01', 'G-02'],
            'initiatives': [
                {'id': 'INIT-01', 'goal_id': 'G-01', 'build_cost_krw': 2_500_000_000},
                {'id': 'INIT-02', 'goal_id': 'G-02', 'build_cost_krw': 1_500_000_000},
            ],
            'total_build_cost_krw': 4_000_000_000,
            'ops_cost_krw': 600_000_000,
            'ops_cost_included_in_build_cost': False,
            'cloud_first_review': {
                'cloud_priority_evaluated': True,
                'cloud_native_reviewed': True,
                'dr_integration_reviewed': True,
            },
            'tta_hw_sizing': {'verified': True, 'tta_version': 'TTAK.KO-10.0292/R3'},
            'review_evidence': {
                f'ISP-R{i:02d}': {'verified': True, 'evidence': f'검토 증빙 {i:02d} 확인 완료'}
                for i in range(1, 13)
            },
        }
        good_audit = a97.audit_review(good_bundle, {'project_name': '표준 ISP', 'budget_krw': 4_000_000_000})
        self.assertEqual(good_audit['overall_verdict'], 'REVIEW_READY')
        self.assertEqual(good_audit['summary']['pass_count'], 12)
        self.assertEqual(good_audit['summary']['fail_count'], 0)

    def test_09_both_graph_cli_smoke_and_zero_middle_dots_in_outputs(self) -> None:
        both = a97.build_activity_graph('BOTH', include_cloud_first=True)
        self.assertEqual(both['graphs']['ISP']['activity_count'], 17)
        self.assertEqual(both['graphs']['ISMP']['activity_count'], 20)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = a97.main(['graph', '--type', 'ISP'])
        self.assertEqual(rc, 0)
        parsed = json.loads(buf.getvalue())
        self.assertEqual(parsed['activity_count'], 17)
        dumped = json.dumps(both, ensure_ascii=False)
        for dot in DOTS:
            self.assertNotIn(dot, dumped)


if __name__ == '__main__':
    unittest.main()
