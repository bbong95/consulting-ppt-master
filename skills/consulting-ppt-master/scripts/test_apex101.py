"""Offline/CI-safe unit and negative-fixture tests for apex101_government_cost_engine.py."""
from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apex101_government_cost_engine as a101


class TestApex101RatebooksAndMath(unittest.TestCase):
    def test_ratebook_versions_and_official_deltas(self) -> None:
        rb24 = a101.import_ratebook('2024.5')
        rb25 = a101.import_ratebook('2025.1')
        rb26 = a101.import_ratebook('2026.1')
        rb_latest = a101.import_ratebook('latest')

        self.assertEqual(rb24['prev_fp_unit_price_krw'], '553114')
        self.assertEqual(rb24['fp_unit_price_krw'], '605784')
        self.assertEqual(rb25['prev_audit_md_unit_price_krw'], '485624')
        self.assertEqual(rb25['audit_md_unit_price_krw'], '502494')
        self.assertEqual(rb26['prev_audit_md_unit_price_krw'], '502494')
        self.assertEqual(rb26['audit_md_unit_price_krw'], '572934')
        self.assertEqual(rb_latest['version'], '2026.1')

        with self.assertRaises(ValueError):
            a101.import_ratebook('2025.1', allow_historical=False)

    def test_pure_decimal_precision_no_float_drift(self) -> None:
        spec = {
            'fp_items': [
                {'task_id': 'T-1', 'system_id': 'S-1', 'year': 1, 'name': '기능1', 'fp_count': '10.1', 'adjustment_factor': '1.05'},
            ],
        }
        res = a101.compute_fp_mm_hw(spec, '2026.1')
        self.assertTrue(res['passed'], res.get('errors'))
        expected = (Decimal('10.1') * Decimal('1.05') * Decimal('605784')).quantize(Decimal('1'))
        self.assertEqual(Decimal(res['bucket_totals_krw']['build_cost']), expected)

    def test_nia_f08_bucket_mixing_and_shared_hw_duplication_blocked(self) -> None:
        # 1. Mixing build_cost and ops_cost into claimed_bucket='build_cost' without explicit mapping
        mixed_payload = {
            'claimed_bucket': 'build_cost',
            'items': [
                {'cost_line_id': 'L1', 'cost_bucket': 'build_cost', 'task_id': 'T1', 'system_id': 'S1', 'year': 1, 'category': 'SW_DEV_FP', 'amount': '500000000'},
                {'cost_line_id': 'L2', 'cost_bucket': 'ops_cost', 'task_id': 'T2', 'system_id': 'S1', 'year': 2, 'category': 'OPS_MAINTENANCE', 'amount': '100000000'},
            ],
        }
        rec1 = a101.reconcile_costs(mixed_payload)
        self.assertFalse(rec1['passed'])
        self.assertTrue(any('BUCKET_MIXING_REJECTED' in e for e in rec1['errors']))

        # 2. Shared HW double allocation > 100%
        dup_hw = [
            {'cost_line_id': 'H1', 'cost_bucket': 'build_cost', 'task_id': 'T1', 'system_id': 'S1', 'year': 1, 'category': 'HW_PURCHASE', 'shared_resource_id': 'SAN-01', 'allocation_ratio': '0.6', 'amount': '60000000'},
            {'cost_line_id': 'H2', 'cost_bucket': 'build_cost', 'task_id': 'T2', 'system_id': 'S2', 'year': 1, 'category': 'HW_PURCHASE', 'shared_resource_id': 'SAN-01', 'allocation_ratio': '0.6', 'amount': '60000000'},
        ]
        rec2 = a101.reconcile_costs(dup_hw)
        self.assertFalse(rec2['passed'])
        self.assertTrue(any('SHARED_RESOURCE_OVER_ALLOCATED' in e for e in rec2['errors']))

        # 3. FP + SW_DEV_MM overlap on same scope
        overlap_spec = {
            'fp_items': [{'task_id': 'T1', 'system_id': 'S1', 'fp_count': 100}],
            'mm_items': [{'task_id': 'T1', 'system_id': 'S1', 'months': 3, 'headcount': 2, 'role': 'SENIOR_DEV', 'exception_reason': '보조'}],
        }
        res_ov = a101.compute_fp_mm_hw(overlap_spec, '2026.1')
        self.assertFalse(res_ov['passed'])
        self.assertTrue(any('overlap' in e.lower() for e in res_ov['errors']))

    def test_pivot_reconciliation_and_budget_cap(self) -> None:
        items = [
            {'cost_line_id': 'C1', 'cost_bucket': 'build_cost', 'task_id': 'T1', 'system_id': 'S1', 'year': 1, 'category': 'SW_DEV_FP', 'amount': '300000000'},
            {'cost_line_id': 'C2', 'cost_bucket': 'build_cost', 'task_id': 'T2', 'system_id': 'S2', 'year': 2, 'category': 'HW_PURCHASE', 'amount': '200000000'},
            {'cost_line_id': 'C3', 'cost_bucket': 'ops_cost', 'task_id': 'T3', 'system_id': 'S1', 'year': 2, 'category': 'OPS_MAINTENANCE', 'amount': '50000000'},
        ]
        rec = a101.reconcile_costs(items, budget_cap={'build_cost': '500000000', 'ops_cost': '40000000'})
        self.assertTrue(rec['pivot_reconciled'])
        self.assertFalse(rec['passed'])  # ops_cost 50M > 40M cap
        self.assertEqual(rec['bucket_totals_krw']['build_cost'], '500000000')
        self.assertEqual(rec['bucket_totals_krw']['ops_cost'], '50000000')

    def test_nia_f10_ratebook_formula_version_mismatch_blocked(self) -> None:
        res = a101.compute_audit_fee(
            1_000_000_000,
            audit_type='THREE_STAGE',
            ratebook_version='2026.1',
            adjustments={'formula_version': '2025.1'},
        )
        self.assertFalse(res['passed'])
        self.assertEqual(res['status'], 'BLOCKED_VERSION_MISMATCH')
        self.assertIsNone(res['audit_fee_krw'])


class TestApex101WorkbookAstAndOracle(unittest.TestCase):
    def test_nia_f11_ast_catches_div_zero_circular_extlink_and_stale(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / 'bad_formulas.xlsx'
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Calc'
            ws['A1'] = 0
            ws['B1'] = '=1/(1-1)'
            ws['B2'] = '=C2+1'
            ws['C2'] = '=B2+1'
            ws['B3'] = "=[external.xlsx]Sheet1!A1+10"
            wb.save(str(p))

            res = a101.compare_audit_workbook(p, use_excel_com=False)
            self.assertFalse(res['passed'])
            joined = '\n'.join(res['errors'])
            self.assertIn('division by zero', joined)
            self.assertIn('circular reference', joined)
            self.assertIn('external workbook link', joined)

    def test_zip_macro_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / 'macro_wb.xlsx'
            with zipfile.ZipFile(p, 'w') as zf:
                zf.writestr('[Content_Types].xml', '<Types/>')
                zf.writestr('xl/vbaProject.bin', b'FAKEVBA')
            res = a101.compare_audit_workbook(p, use_excel_com=False)
            self.assertFalse(res['passed'])
            self.assertTrue(any('MACRO_OR_EXECUTABLE_MEMBER' in e for e in res['errors']))

    def test_synthetic_20_normal_and_20_boundary_parity_offline(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / '08_cost'
            exp = a101.export_cost_deliverables(out_dir, use_excel_com=False)
            oracle = exp['oracle_result']
            self.assertGreaterEqual(oracle['vector_count'], 40)
            self.assertEqual(oracle['mismatch_count'], 0)
            self.assertTrue((out_dir / 'ratebook.json').is_file())
            self.assertTrue((out_dir / 'audit_cost_parity.csv').is_file())
            self.assertTrue((out_dir / 'cost_estimate.xlsx').is_file())
            self.assertTrue((out_dir / 'rate_version_diff.md').is_file())


if __name__ == '__main__':
    unittest.main()
