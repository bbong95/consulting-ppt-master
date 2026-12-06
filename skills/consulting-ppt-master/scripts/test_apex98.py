"""Offline/CI-safe unit and negative-fixture tests for `apex98_public_lifecycle.py`."""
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

import apex98_public_lifecycle as a98  # noqa: E402
from apex56_integrity import DOTS  # noqa: E402


OWNED_FILES = [
    SCRIPTS_DIR / 'apex98_public_lifecycle.py',
    SCRIPTS_DIR / 'test_apex98.py',
    SCRIPTS_DIR.parent / 'references' / 'nia-lifecycle-processes.json',
]


class TestApex98PublicLifecycle(unittest.TestCase):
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
        src = (SCRIPTS_DIR / 'apex98_public_lifecycle.py').read_text(encoding='utf-8')
        for mod in ('urllib', 'requests', 'httpx', 'aiohttp', 'http.client', 'socket'):
            self.assertIsNone(re.search(rf'^\s*(?:import|from)\s+{re.escape(mod)}\b', src, re.M))

    def test_02_namespace_collision_guard_pm_a01_to_f03_36_processes(self) -> None:
        cat = a98.load_lifecycle_catalog()
        self.assertEqual(cat['schema'], 'apex-nia-lifecycle-processes-v1')
        self.assertEqual(len(cat['stages']), 6)
        procs = cat['processes']
        self.assertEqual(len(procs), 36)
        pids = [p['id'] for p in procs]
        # Negative check: ZERO bare D01..D12 IDs that collide with design profiles D01..D144
        design_profile_ids = {f'D{i:02d}' for i in range(1, 145)}
        self.assertEqual(set(pids).intersection(design_profile_ids), set())
        for pid in pids:
            self.assertRegex(pid, r'^PM\.[A-F]\d{2}$')
        self.assertIn('PM.D01', pids)
        f_stage = next(s for s in cat['stages'] if s['stage_code'] == 'F00')
        self.assertTrue(f_stage['continuous_track'])
        self.assertEqual(f_stage['process_ids'], ['PM.F01', 'PM.F02', 'PM.F03'])
        for fp in procs:
            if fp['stage_code'] == 'F00':
                self.assertTrue(fp['continuous_track'])
                self.assertEqual(fp['depends_on'], [])

    def test_03_select_processes_tailoring_appendix_1_4_and_non_nia_optout(self) -> None:
        si = a98.select_processes('SI_BUILD', contract_type='DELEGATED', scale=6_000_000_000)
        self.assertTrue(si['is_nia_public_mandate'])
        self.assertEqual(si['mode'], 'PLAN_BASELINE_ONLY')
        self.assertEqual(si['continuous_f00_processes'], ['PM.F01', 'PM.F02', 'PM.F03'])
        # Appendix 1-4 present and APP-2 has 18 items marked REQUIRES_CURRENT_LAW_CHECK
        apps = {a['appendix_id']: a for a in si['appendix_inventory']['appendices']}
        self.assertEqual(set(apps.keys()), {'APP-1', 'APP-2', 'APP-3', 'APP-4'})
        self.assertEqual(len(apps['APP-2']['items']), 18)
        self.assertTrue(all(it['currency_review_status'] == 'REQUIRES_CURRENT_LAW_CHECK' for it in apps['APP-2']['items']))
        self.assertGreaterEqual(len(si['standard_deliverables']), 15)
        for p in si['selected_processes']:
            self.assertEqual(p['state']['actual_pct'], 0.0)
            self.assertEqual(p['state']['mode'], 'PLAN_BASELINE_ONLY')

        # Non-NIA private project must not be forced into NIA mandate
        priv = a98.select_processes('NON_NIA')
        self.assertFalse(priv['is_nia_public_mandate'])
        self.assertTrue(all(p['selection_status'] == 'OPTIONAL_NON_NIA' for p in priv['selected_processes']))

    def test_04_build_raci_multi_role_and_conflict_detection(self) -> None:
        si = a98.select_processes('SI_BUILD', scale='LARGE')
        raci_ok = a98.build_raci(si)
        self.assertFalse(raci_ok['has_conflicts'])
        self.assertTrue(all(r['valid_accountability'] for r in raci_ok['matrix']))

        # Negative fixture: same organization assigned as CONTRACTOR and AUDIT_FIRM
        raci_bad = a98.build_raci(
            ['PM.D01', 'PM.E01', 'PM.F02'],
            stakeholders={
                'CONTRACTING_AGENCY': '정부부처A',
                'CONTRACTOR': '주식회사B',
                'AUDIT_FIRM': '주식회사B',
            },
        )
        self.assertTrue(raci_bad['has_conflicts'])
        self.assertEqual(raci_bad['role_conflicts'][0]['conflict_type'], 'AUDITOR_INDEPENDENCE_VIOLATION')

    def test_05_evidence_gated_transitions_and_role_guards(self) -> None:
        st0 = {'process_id': 'PM.E01', 'status': 'NOT_STARTED', 'evidence_ids': []}
        # Negative fixture: cannot transition to SUBMITTED/APPROVED without evidence
        with self.assertRaises(a98.LifecycleTransitionError):
            a98.transition(st0, 'APPROVED', actor='CONTRACTING_AGENCY', evidence_ids=['EV-1'])
        st1 = a98.transition(st0, 'DRAFT', actor='CONTRACTOR')
        self.assertEqual(st0['status'], 'NOT_STARTED')  # input not mutated
        with self.assertRaises(a98.LifecycleTransitionError):
            a98.transition(st1, 'SUBMITTED', actor='CONTRACTOR', evidence_ids=[])
        st2 = a98.transition(st1, 'SUBMITTED', actor='CONTRACTOR', evidence_ids=['EV-INSP-01'])
        st3 = a98.transition(st2, 'UNDER_REVIEW', actor='CONTRACTING_AGENCY', evidence_ids=['EV-REV-01'])
        # Negative fixture: contractor cannot self-approve PM.E01 inspection gate
        with self.assertRaises(a98.LifecycleTransitionError):
            a98.transition(st3, 'APPROVED', actor='CONTRACTOR_PM', evidence_ids=['EV-OK-01'])
        with self.assertRaises(a98.LifecycleTransitionError):
            a98.transition(st3, 'APPROVED', actor='', evidence_ids=['EV-OK-01'])
        st4 = a98.transition(st3, 'APPROVED', actor='CONTRACTING_AGENCY_DIRECTOR', evidence_ids=['EV-SIGN-01'])
        self.assertEqual(st4['status'], 'APPROVED')
        self.assertEqual(len(st4['transition_history']), 4)

    def test_06_negative_frozen_baseline_immutability_and_stale_cascade(self) -> None:
        plan = {
            'project_type': 'SI_BUILD',
            'wbs': [
                {'id': 'WBS-01', 'process_id': 'PM.D01', 'name': '요구분석', 'status': 'APPROVED'},
                {'id': 'WBS-02', 'process_id': 'PM.D08', 'depends_on': ['WBS-01'], 'name': '통합시험', 'status': 'APPROVED'},
            ],
            'deliverables': [
                {'id': 'DEL-01', 'wbs_id': 'WBS-01', 'title': '요구사항 정의서', 'status': 'APPROVED'},
                {'id': 'DEL-02', 'wbs_id': 'WBS-02', 'title': '통합시험 결과서', 'status': 'APPROVED'},
            ],
            'inspection': [
                {'id': 'INSP-01', 'deliverable_id': 'DEL-01', 'status': 'APPROVED'},
                {'id': 'INSP-02', 'deliverable_id': 'DEL-02', 'status': 'APPROVED'},
            ],
            'cost': [
                {'id': 'COST-01', 'wbs_id': 'WBS-01', 'amount': 500_000_000, 'status': 'APPROVED'},
                {'id': 'COST-02', 'inspection_id': 'INSP-02', 'amount': 300_000_000, 'status': 'APPROVED'},
            ],
            'schedule': [
                {'id': 'SCH-01', 'wbs_id': 'WBS-01', 'cost_id': 'COST-01', 'end_week': 6, 'status': 'APPROVED'},
                {'id': 'SCH-02', 'wbs_id': 'WBS-02', 'depends_on': ['SCH-01'], 'end_week': 18, 'status': 'APPROVED'},
            ],
        }
        # Negative fixture: missing approver rejected
        with self.assertRaises(ValueError):
            a98.freeze_baseline(plan, 'BL-2026-01', approver='')

        frozen = a98.freeze_baseline(plan, 'BL-2026-01', approver='발주기관 사업책임자')
        self.assertTrue(frozen['frozen'])
        self.assertTrue(a98.verify_baseline_integrity(frozen))
        # JSON serialization works cleanly on FrozenDict
        dumped = json.dumps(frozen, ensure_ascii=False)
        self.assertIn('BL-2026-01', dumped)

        # Negative fixture: in-place mutation rejected on frozen baseline and nested objects
        with self.assertRaises(a98.BaselineImmutableError):
            frozen['frozen'] = False  # type: ignore[index]
        with self.assertRaises(a98.BaselineImmutableError):
            frozen['wbs'][0]['status'] = 'MODIFIED'  # type: ignore[index]
        with self.assertRaises(a98.BaselineImmutableError):
            a98.freeze_baseline(frozen, 'BL-2026-01-DUP', approver='발주기관')

        # Negative fixture: tampered plain-dict copy fails SHA-256 baseline integrity check
        tampered = json.loads(dumped)
        tampered['cost'][0]['amount'] = 999_999_999
        with self.assertRaises(a98.BaselineImmutableError):
            a98.impact_change(tampered, {'change_id': 'CR-01', 'target_ids': ['WBS-01'], 'reason': '범위 변경'})

        # Change request propagates STALE strictly across WBS -> deliverables -> inspection -> cost -> schedule
        impacted = a98.impact_change(
            frozen,
            {'change_id': 'CR-2026-01', 'target_ids': ['WBS-01'], 'reason': '다기관 연계 범위 확대'},
        )
        self.assertEqual(impacted['version'], 2)
        self.assertEqual(impacted['parent_baseline_id'], 'BL-2026-01')
        self.assertEqual(impacted['parent_baseline_hash'], frozen['baseline_hash'])
        self.assertEqual(impacted['approval_status'], 'PENDING_APPROVAL')
        cascade = impacted['stale_cascade']
        self.assertEqual(list(cascade['order']), ['wbs', 'deliverables', 'inspection', 'cost', 'schedule'])
        self.assertTrue(cascade['reverification_required'])
        self.assertEqual(list(cascade['stale_ids']['wbs']), ['WBS-01', 'WBS-02'])
        self.assertEqual(list(cascade['stale_ids']['deliverables']), ['DEL-01', 'DEL-02'])
        self.assertEqual(list(cascade['stale_ids']['inspection']), ['INSP-01', 'INSP-02'])
        self.assertEqual(list(cascade['stale_ids']['cost']), ['COST-01', 'COST-02'])
        self.assertEqual(list(cascade['stale_ids']['schedule']), ['SCH-01', 'SCH-02'])
        # Original frozen baseline remains 100% intact
        self.assertEqual(frozen['wbs'][0]['status'], 'APPROVED')
        self.assertEqual(frozen['schedule'][1]['status'], 'APPROVED')

    def test_07_project_type_variants_cli_smoke_and_zero_middle_dots(self) -> None:
        isp = a98.select_processes('ISP_ISMP', scale='MEDIUM')
        ito = a98.select_processes('MAINTENANCE_ITO', contract_type='SUBCONTRACT_ALLOWED', scale='SMALL')
        self.assertGreater(isp['selected_count'], 0)
        self.assertGreater(ito['selected_count'], 0)
        self.assertTrue(any(p['process_id'] == 'PM.D05' and p['selection_status'] == 'REQUIRED' for p in ito['selected_processes']))

        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = a98.main(['select', '--project-type', 'SI_BUILD', '--scale', 'LARGE'])
        self.assertEqual(rc, 0)
        parsed = json.loads(buf.getvalue())
        self.assertEqual(parsed['project_type'], 'SI_BUILD')
        dumped = json.dumps(parsed, ensure_ascii=False)
        for dot in DOTS:
            self.assertNotIn(dot, dumped)


if __name__ == '__main__':
    unittest.main()
