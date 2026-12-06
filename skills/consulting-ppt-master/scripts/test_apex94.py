"""P0-05 Excel Formula Real AST & Recalculation Counterexample Tests (T-XLS-001 .. T-XLS-015)."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apex84_pm_deliverables as a84


class ExcelAstCounterexampleTests(unittest.TestCase):
    def _make_wb(self, formula: str, a1_val=0) -> tuple[openpyxl.Workbook, openpyxl.worksheet.worksheet.Worksheet]:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Sheet1'
        ws['A1'] = a1_val
        ws['B1'] = formula
        return wb, ws

    def test_counterexample_literal_div_zero(self) -> None:
        wb, ws = self._make_wb('=1/0')
        self.assertTrue(a84._audit_single_formula(wb, ws, 'B1', '=1/0'))

    def test_counterexample_unknown_function(self) -> None:
        wb, ws = self._make_wb('=DOESNOTEXIST(1)')
        self.assertTrue(a84._audit_single_formula(wb, ws, 'B1', '=DOESNOTEXIST(1)'))

    def test_counterexample_unguarded_cell_zero(self) -> None:
        wb, ws = self._make_wb('=1/A1', a1_val=0)
        self.assertTrue(a84._audit_single_formula(wb, ws, 'B1', '=1/A1'))

    def test_counterexample_iferror_guarded_valid(self) -> None:
        wb, ws = self._make_wb('=IFERROR(1/A1,0)', a1_val=0)
        self.assertEqual(a84._audit_single_formula(wb, ws, 'B1', '=IFERROR(1/A1,0)'), [])

    def test_counterexample_computed_zero_denominator_1_minus_1(self) -> None:
        """T-XLS-005: =1/(1-1) must FAIL static AST evaluation."""
        wb, ws = self._make_wb('=1/(1-1)')
        issues = a84._audit_single_formula(wb, ws, 'B1', '=1/(1-1)')
        self.assertTrue(issues, f'Expected failure for =1/(1-1), got {issues}')

    def test_counterexample_computed_zero_cell_expr_a1_plus_0(self) -> None:
        """T-XLS-006: =1/(A1+0) when A1=0 must FAIL static AST evaluation."""
        wb, ws = self._make_wb('=1/(A1+0)', a1_val=0)
        issues = a84._audit_single_formula(wb, ws, 'B1', '=1/(A1+0)')
        self.assertTrue(issues, f'Expected failure for =1/(A1+0), got {issues}')

    def test_counterexample_iferror_scope_bypass(self) -> None:
        """T-XLS-007: =IFERROR(1/A1,0)+1/A1 when A1=0 must FAIL because +1/A1 is outside IFERROR."""
        wb, ws = self._make_wb('=IFERROR(1/A1,0)+1/A1', a1_val=0)
        issues = a84._audit_single_formula(wb, ws, 'B1', '=IFERROR(1/A1,0)+1/A1')
        self.assertTrue(issues, f'Expected failure for =IFERROR(1/A1,0)+1/A1, got {issues}')

    def test_missing_sheet_reference_detected(self) -> None:
        """T-XLS-008: Reference to nonexistent sheet must FAIL."""
        wb, ws = self._make_wb("='NoSuchSheet'!A1+1")
        issues = a84._audit_single_formula(wb, ws, 'B1', "='NoSuchSheet'!A1+1")
        self.assertTrue(issues, f'Expected missing sheet error, got {issues}')

    def test_circular_reference_detected(self) -> None:
        """T-XLS-010: Circular formula B1->C1->B1 must FAIL."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Sheet1'
        ws['B1'] = '=C1+1'
        ws['C1'] = '=B1+1'
        issues = a84._audit_single_formula(wb, ws, 'B1', '=C1+1')
        self.assertTrue(issues, f'Expected circular reference error, got {issues}')


if __name__ == '__main__':
    unittest.main()
