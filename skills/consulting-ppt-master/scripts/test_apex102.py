"""Offline/CI-safe unit and negative-fixture tests for apex102_compliance_audit.py."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apex102_compliance_audit as a102
import apex89_evidence_gate as a89


class TestApex102AuditAndFindings(unittest.TestCase):
    def test_compile_catalog_filters_drafts_and_conditional_ai(self) -> None:
        kb = [
            {'source_id': 'LAW-01', 'status': 'VERIFIED', 'authority_class': 'MINISTERIAL_NOTICE'},
            {'source_id': 'REG-10', 'status': 'DRAFT_NOT_ENFORCED', 'authority_class': 'LEGISLATIVE_DRAFT'},
            {'source_id': 'LAW-03', 'status': 'HISTORICAL_REFERENCE', 'authority_class': 'HISTORICAL_REFERENCE'},
        ]
        cat_no_ai = a102.compile_control_catalog(standard_kb=kb, project_type='SI_BUILD', ai_enabled=False)
        ctl_ids = [c['control_id'] for c in cat_no_ai['controls']]
        self.assertNotIn('AUD-CTL-08', ctl_ids)
        self.assertEqual(len(cat_no_ai['blocked_kb_sources']), 2)

        cat_ai = a102.compile_control_catalog(standard_kb=kb, project_type='SI_BUILD', ai_enabled=True)
        self.assertIn('AUD-CTL-08', [c['control_id'] for c in cat_ai['controls']])

    def test_nia_f12_f14_role_separation_and_finding_signoff(self) -> None:
        # VENDOR_PREP cannot declare STATUTORY_AUDIT_PASS
        res_bad_role = a102.evaluate_controls(
            {'project_type': 'SI_BUILD', 'requested_declaration': 'STATUTORY_AUDIT_PASS', 'evidence': {}},
            role_track='VENDOR_PREP',
        )
        self.assertFalse(res_bad_role['passed'])
        self.assertTrue(any('NIA-F12' in e for e in res_bad_role['errors']))

        # NIA-F14: claiming custom checklist is official NIA without verified PDF SHA-256
        res_f14 = a102.evaluate_controls(
            {
                'project_type': 'SI_BUILD',
                'checklist_metadata': {'claimed_official_nia': True, 'source_pdf_sha256': ''},
                'evidence': {},
            },
            role_track='AUDITOR_WORKSPACE',
        )
        self.assertFalse(res_f14['passed'])
        self.assertTrue(any('NIA-F14' in e for e in res_f14['errors']))

        # Finding lifecycle: VERIFIED_CLOSED requires AUDITOR_WORKSPACE + human_signoff + retest PASS + artifacts
        fnd = {'finding_id': 'F-01', 'status': 'OPEN', 'evidence_ids': ['EV-1']}
        fnd = a102.advance_finding(fnd, 'RESPONSE_PROPOSED', actor='vendor')
        fnd = a102.advance_finding(fnd, 'CORRECTION_IN_PROGRESS', actor='vendor')
        fnd = a102.advance_finding(fnd, 'RETEST_PENDING', actor='vendor', correction_artifacts=['fix.pdf'])

        with self.assertRaises(PermissionError):
            a102.advance_finding(
                fnd, 'VERIFIED_CLOSED', role_track='VENDOR_PREP',
                human_signoff={'reviewer_id': 'aud1', 'signed_at': '2026-12-07T01:00:00+09:00', 'independent_decision': 'APPROVED'},
                retest_result='PASS',
            )

        closed = a102.advance_finding(
            fnd, 'VERIFIED_CLOSED', role_track='AUDITOR_WORKSPACE',
            human_signoff={'reviewer_id': 'aud1', 'signed_at': '2026-12-07T01:00:00+09:00', 'independent_decision': 'APPROVED'},
            retest_result='PASS',
        )
        self.assertEqual(closed['status'], 'VERIFIED_CLOSED')

    def test_nia_f13_staleness_propagation(self) -> None:
        ev = a102.evaluate_controls(
            {
                'project_type': 'SI_BUILD',
                'evidence': {'contract_baseline': {'path': 'cb.json', 'sha256': 'hash_v1'}},
            },
            role_track='VENDOR_PREP',
        )
        stale_ev = a102.propagate_artifact_staleness(ev, {'contract_baseline': 'hash_v2'})
        self.assertEqual(stale_ev['status'], 'STALE_REVALIDATION_REQUIRED')
        self.assertGreaterEqual(stale_ev['stale_count'], 1)
        self.assertEqual(stale_ev['evaluations'][0]['status'], 'STALE')


class TestApex102OpsSlaAndPublicAi(unittest.TestCase):
    def test_ops_baseline_only_when_no_actuals(self) -> None:
        pb = a102.build_ops_playbook({'system_id': 'SYS-A', 'name': '테스트시스템'}, actual_metrics=None)
        self.assertEqual(pb['sla_evaluation']['status'], 'BASELINE_ONLY')
        self.assertIsNone(pb['sla_evaluation']['achieved_availability_pct'])
        self.assertEqual(pb['backup_and_dr']['dr_exercise_status'], 'BASELINE_ONLY_UNVERIFIED_DRILL')
        # NIA-F15: SOP graph must have domain swimlanes, nodes, and conditional edges
        self.assertGreaterEqual(len(pb['sop_flows']), 2)
        self.assertGreaterEqual(len(pb['sop_flows'][0]['edges']), 4)

    def test_nia_f11_sla_zero_denominator_and_kst_overlap_dedup(self) -> None:
        # Zero denominator guard
        pb_zero = a102.build_ops_playbook(
            {'system_id': 'SYS-Z'},
            actual_metrics={
                'period_start': '2026-11-01T00:00:00+09:00',
                'period_end': '2026-11-01T01:00:00+09:00',
                'planned_maintenance': [{'start': '2026-11-01T00:00:00+09:00', 'end': '2026-11-01T01:00:00+09:00', 'approved': True}],
                'incidents': [],
            },
        )
        self.assertEqual(pb_zero['sla_evaluation']['status'], 'UNVERIFIED_ZERO_DENOMINATOR')
        self.assertFalse(pb_zero['sla_evaluation']['passed'])
        self.assertIsNone(pb_zero['sla_evaluation']['achieved_availability_pct'])

        # Overlapping outage dedup + KST normalization + planned maintenance exclusion
        # Period: 1000 minutes (2026-11-01 00:00..16:40 KST)
        # Incident 1: 01:00..01:30 KST (30m)
        # Incident 2: 16:20..16:50 UTC? Let's use 2026-10-31T16:20:00Z .. 16:50:00Z = 01:20..01:50 KST (overlaps 10m -> union is 50m!)
        # Planned maintenance: 01:40..02:00 KST (20m approved -> excluded from denominator -> valid=980m, net outage=01:00..01:40 = 40m)
        pb_ok = a102.build_ops_playbook(
            {'system_id': 'SYS-KST'},
            sla_contract={'target_availability_pct': '95.00'},
            actual_metrics={
                'period_start': '2026-11-01T00:00:00+09:00',
                'period_end': '2026-11-01T16:40:00+09:00',
                'planned_maintenance': [{'start': '2026-11-01T01:40:00+09:00', 'end': '2026-11-01T02:00:00+09:00', 'approved': True}],
                'incidents': [
                    {'start': '2026-11-01T01:00:00+09:00', 'end': '2026-11-01T01:30:00+09:00'},
                    {'start': '2026-10-31T16:20:00Z', 'end': '2026-10-31T16:50:00Z'},
                ],
            },
        )
        sla = pb_ok['sla_evaluation']
        self.assertTrue(sla['passed'])
        self.assertEqual(sla['valid_measurement_minutes'], '980')
        self.assertEqual(sla['effective_outage_minutes'], '40')
        self.assertEqual(sla['deduplicated_interval_count'], 1)

    def test_public_ai_governance_and_casebook_misuse_blocked(self) -> None:
        bad_ai = {
            'purpose': '민원 분류',
            'target_users': '공무원',
            'non_ai_alternative_review': '완료',
            'data_classification': 'PII',
            'deployment_boundary': 'CLOSED_NETWORK',
            'external_transfer_approved': False,
            'uses_remote_llm_api': True,
            'evaluation_dataset_hash': 'h1',
            'model_id': 'ext-model',
            'version': '1.0',
            'provider': 'openai_remote',
            'acceptance_metrics': {'f1': '0.9'},
            'fallback': 'manual',
            'risk_controls': 'masking',
            'human_approval': 'pending',
            'vendor_credentials': [{'case_id': 'AI02-CASE-11', 'from_ai02_casebook': True}],
        }
        res = a102.evaluate_public_ai_compliance(bad_ai)
        self.assertFalse(res['passed'])
        self.assertTrue(any('SECURITY_BOUNDARY_VIOLATION' in e for e in res['errors']))
        self.assertTrue(any('CASEBOOK_MISUSE_BLOCKED' in e for e in res['errors']))
        self.assertTrue(any(d['binding_status'] == 'DRAFT_NOT_ENFORCED' for d in res['draft_not_enforced_items']))


class TestApex102VisualBindingAndReleaseGate(unittest.TestCase):
    def test_bind_visual_deliverables_d73_to_d138_and_nia_f16(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            rdir = Path(tmp)
            res = a102.export_nia_domain_packages(rdir, run_render_qa=False)
            self.assertIn('D85', res['06_audit']['profiles_bound'])
            self.assertIn('D136', res['06_audit']['profiles_bound'])
            self.assertIn('D79', res['09_ops']['profiles_bound'])
            self.assertIn('D137', res['09_ops']['profiles_bound'])
            self.assertTrue(Path(res['09_ops']['pptx_path']).is_file())
            self.assertTrue(Path(res['09_ops']['html_path']).is_file())
            self.assertTrue((rdir / '09_ops' / 'sop.hwpx').is_file())
            self.assertEqual(res['09_ops']['geometry_audit']['middle_dot_hits'], 0)

            # NIA-F16: record acceptance hash, then tamper with file -> RELEASE_BLOCKED
            sop_html = Path(res['09_ops']['html_path'])
            orig_sha = a89.sha256_file(sop_html)
            val_dir = rdir / '11_validation'
            val_dir.mkdir(parents=True, exist_ok=True)
            manifest_p = val_dir / 'acceptance_manifest.json'
            manifest_p.write_text(
                json.dumps({'artifact_hashes': {str(sop_html): orig_sha}}, indent=2),
                encoding='utf-8',
            )
            rel_ok = a102.verify_release(rdir)
            self.assertEqual(rel_ok['total_gates'], 48)
            self.assertEqual(rel_ok['hash_mismatches'], [])

            # Tamper file
            sop_html.write_text(sop_html.read_text(encoding='utf-8') + '\n<!-- tampered -->\n', encoding='utf-8')
            rel_tampered = a102.verify_release(rdir)
            self.assertEqual(rel_tampered['release_status'], 'RELEASE_BLOCKED')
            self.assertTrue(rel_tampered['hash_mismatches'])


if __name__ == '__main__':
    unittest.main()
