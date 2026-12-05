"""Offline deterministic unit and render tests for apex74_workbook_binding."""
from __future__ import annotations

import copy
import math
import re
import tempfile
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path

from lxml import etree as E
from openpyxl import Workbook

from apex74_workbook_binding import (
    CHART_TYPES_8,
    ChartValidationError,
    UnitConversionError,
    WorkbookBindingError,
    bind_workbook_cells_to_chart,
    cell_source_id,
    choose_chart_for_relationship,
    convert_series_units,
    convert_unit,
    extract_workbook_cells,
    patch_pptx_charts_typography,
    render_8_chart_deck,
    validate_chart_data,
    verify_8_chart_pdf_pretendard,
    verify_pptx_chart_bindings,
    verify_unit_consistency,
    verify_workbook_chart_binding,
)


def _create_sample_workbook(path: Path, *, include_negative: bool = False) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = 'KPI'
    ws['A1'] = '항목'
    ws['B1'] = '현행'
    ws['C1'] = '목표'
    ws['A2'] = '클라우드 전환'
    ws['B2'] = 0
    ws['C2'] = 125
    ws['A3'] = '보안 고도화'
    ws['B3'] = -15 if include_negative else 50
    ws['C3'] = 200
    ws['A4'] = '운영 자동화'
    ws['B4'] = 30
    ws['C4'] = 175
    ws['D1'] = '합계'
    ws['D2'] = '=C2+C3+C4'
    wb.save(path)
    wb.close()
    return path


def _eight_charts() -> list[dict]:
    src = ['SRC-CELL-0001']
    return [
        {
            'type': 'bar',
            'title': '기관별 전환 비용',
            'unit': '억원',
            'source_ids': src,
            'categories': ['클라우드', '보안', '네트워크'],
            'series': [{'name': '투자액', 'values': [0, 45, -12]}],
        },
        {
            'type': 'line',
            'title': '분기별 장애 추이',
            'unit': '건',
            'source_ids': src,
            'categories': ['1분기', '2분기', '3분기', '4분기'],
            'series': [{'name': '장애 건수', 'values': [12, 8, 3, 0]}],
        },
        {
            'type': 'donut',
            'title': '예산 구성비',
            'unit': '%',
            'source_ids': src,
            'categories': ['인프라', '보안', '운영'],
            'series': [{'name': '비중', 'values': [50, 30, 20]}],
        },
        {
            'type': 'stacked_column',
            'title': '연도별 누적 투자',
            'unit': '억원',
            'source_ids': src,
            'categories': ['2025', '2026', '2027'],
            'series': [
                {'name': '구축비', 'values': [40, 60, 30]},
                {'name': '운영비', 'values': [10, 20, 35]},
            ],
        },
        {
            'type': 'waterfall',
            'title': '비용 증감 분해',
            'unit': '억원',
            'source_ids': src,
            'waterfall_start_is_total': True,
            'categories': ['기초예산', '라이선스 절감', '클라우드 증설', '기말예산'],
            'series': [{'name': '증감', 'values': [100, -35, 20, 0]}],
        },
        {
            'type': 'dumbbell',
            'title': '전환 전후 응답시간 격차',
            'unit': 'ms',
            'source_ids': src,
            'categories': ['민원포털', '내부행정', '통계분석'],
            'series': [
                {'name': '현행', 'values': [420, 310, 580]},
                {'name': '목표', 'values': [120, 95, 180]},
            ],
        },
        {
            'type': 'heatmap',
            'title': '시스템별 위험도 분포',
            'unit': '점',
            'source_ids': src,
            'categories': ['가용성', '보안성', '확장성'],
            'series': [
                {'name': '핵심업무', 'values': [90, 85, 70]},
                {'name': '지원업무', 'values': [60, 75, 80]},
            ],
        },
        {
            'type': 'bump',
            'title': '우선순위 변동 추이',
            'unit': '순위',
            'source_ids': src,
            'categories': ['1단계', '2단계', '3단계'],
            'series': [
                {'name': '클라우드', 'values': [1, 1, 2]},
                {'name': '보안', 'values': [2, 3, 1]},
                {'name': 'AI검색', 'values': [3, 2, 3]},
            ],
        },
    ]


class TestApex74WorkbookBinding(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_exact_decimal_krw_conversions(self) -> None:
        self.assertEqual(convert_unit('1.25', '억원', '백만원'), Decimal('125'))
        self.assertEqual(convert_unit(Decimal('2500'), '천원', '백만원'), Decimal('2.5'))
        self.assertEqual(convert_unit(1, '조원', '억원'), Decimal('10000'))
        self.assertEqual(convert_unit(0, '원', '억원'), Decimal('0'))
        self.assertEqual(convert_unit(-50, '백만원', '천원'), Decimal('-50000'))

    def test_exact_decimal_percent_bp_storage_time_count(self) -> None:
        self.assertEqual(convert_unit('1.5', '%', 'bp'), Decimal('150'))
        self.assertEqual(convert_unit(25, 'bp', '%p'), Decimal('0.25'))
        self.assertEqual(convert_unit(2, 'TB', 'GB'), Decimal('2000'))
        self.assertEqual(convert_unit(512, 'MB', 'KB'), Decimal('512000'))
        self.assertEqual(convert_unit(2, 'GiB', 'MiB'), Decimal('2048'))
        self.assertEqual(convert_unit(90, 's', 'min'), Decimal('1.5'))
        self.assertEqual(convert_unit(30, 'min', 'h'), Decimal('0.5'))
        self.assertEqual(convert_unit(1500, 'ms', 's'), Decimal('1.5'))
        self.assertEqual(convert_unit(3, '만건', '건'), Decimal('30000'))
        self.assertEqual(convert_unit(2500, '명', '천명'), Decimal('2.5'))

    def test_unsupported_unit_conversions_rejected(self) -> None:
        for val, fu, tu in [
            (10, '억원', 'GB'),
            (10, '억원', 'USD'),
            (10, '%', '%p'),
            (10, 'KB', 'KiB'),
            (10, '건', '명'),
            (10, 'ms', 'MB'),
            (10, '', '원'),
            (10, '원', 'unknown'),
        ]:
            with self.subTest(fu=fu, tu=tu):
                self.assertRaises(UnitConversionError, convert_unit, val, fu, tu)
        self.assertRaises(UnitConversionError, convert_unit, 1, 's', 'min', exact_only=True)

    def test_convert_series_and_consistency_check(self) -> None:
        res = convert_series_units([0, 100, -50], '백만원', '억원')
        self.assertEqual(res, [Decimal('0'), Decimal('1'), Decimal('-0.5')])
        self.assertRaises(ChartValidationError, convert_series_units, [10, None], '억원', '백만원')
        gap = convert_series_units([10, None], '억원', '백만원', allow_none=True)
        self.assertEqual(gap, [Decimal('1000'), None])

        ok = verify_unit_consistency([{'unit': '백만원', 'value': 200}, {'unit': '억원', 'value': 3}], '억원')
        self.assertEqual(ok['status'], 'UNIT_CONSISTENT')
        self.assertEqual([r['value'] for r in ok['records']], [Decimal('2'), Decimal('3')])

        bad = verify_unit_consistency([{'unit': '억원', 'value': 3}, {'unit': '건', 'value': 5}], '억원')
        self.assertEqual(bad['status'], 'BLOCKED_UNIT_MISMATCH')
        self.assertTrue(bad['errors'])

    def test_cell_binding_deterministic_source_ids_and_zero_preservation(self) -> None:
        wb_path = _create_sample_workbook(self.root / 'kpi.xlsx')
        extracted = extract_workbook_cells(wb_path)
        c_b2 = extracted['cells'][('KPI', 'B2')]
        self.assertTrue(c_b2['source_id'].startswith('SRC-CELL-'))
        self.assertEqual(c_b2['effective_value'], '0')
        self.assertEqual(
            c_b2['source_id'],
            cell_source_id(wb_path.name, extracted['workbook_sha256'], 'KPI', 'b2'),
        )

        binding = bind_workbook_cells_to_chart(
            wb_path,
            'bar',
            '과제별 투자 비교',
            '백만원',
            ['A2', 'A3', 'A4'],
            [
                {'name': '현행', 'cells': ['B2', 'B3', 'B4'], 'unit': '백만원'},
                {'name': '목표', 'cells': ['C2', 'C3', 'C4'], 'unit': '백만원'},
            ],
            sheet='KPI',
            target_unit='억원',
        )
        chart = binding['chart']
        self.assertEqual(chart['unit'], '억원')
        self.assertEqual(chart['series'][0]['values'], [0, 0.5, 0.3])
        self.assertEqual(chart['series'][1]['values'], [1.25, 2, 1.75])
        self.assertTrue(all(s.startswith('SRC-CELL-') for s in chart['source_ids']))
        self.assertEqual(verify_workbook_chart_binding(wb_path, binding)['status'], 'BINDING_VERIFIED')

    def test_detect_workbook_tamper_and_chart_cache_divergence(self) -> None:
        wb_path = _create_sample_workbook(self.root / 'source.xlsx')
        binding = bind_workbook_cells_to_chart(
            wb_path,
            'bar',
            '투자 비교',
            '억원',
            ['A2', 'A3', 'A4'],
            [{'name': '현행', 'cells': ['B2', 'B3', 'B4']}],
            sheet='KPI',
        )
        # 1. Chart cache divergence without changing workbook file
        diverged = copy.deepcopy(binding)
        diverged['chart']['series'][0]['values'][0] = 999
        res_div = verify_workbook_chart_binding(wb_path, diverged)
        self.assertEqual(res_div['status'], 'CACHE_DIVERGENCE')
        self.assertTrue(res_div['divergences'])

        # 2. Tamper workbook on disk -> SHA-256 mismatch
        from openpyxl import load_workbook

        wb = load_workbook(wb_path)
        wb['KPI']['B2'] = 888
        wb.save(wb_path)
        wb.close()
        res_tamper = verify_workbook_chart_binding(wb_path, binding)
        self.assertEqual(res_tamper['status'], 'WORKBOOK_TAMPERED')
        self.assertTrue(any('SHA-256' in e for e in res_tamper['errors']))

    def test_pptx_chart_cache_divergence_detection(self) -> None:
        wb_path = _create_sample_workbook(self.root / 'source2.xlsx')
        binding = bind_workbook_cells_to_chart(
            wb_path,
            'bar',
            '과제별 비교',
            '억원',
            ['A2', 'A3', 'A4'],
            [{'name': '현행', 'cells': ['B2', 'B3', 'B4']}],
            sheet='KPI',
        )
        deck = render_8_chart_deck([binding['chart']], self.root / 'deck_ok')
        ok_res = verify_pptx_chart_bindings(deck['pptx_path'], workbook_path=wb_path, bindings=[binding])
        self.assertEqual(ok_res['status'], 'CHART_BINDINGS_VERIFIED')

        # Tamper chart1.xml cached value inside PPTX without touching embedded xlsx
        tampered_pptx = self.root / 'tampered_cache.pptx'
        with zipfile.ZipFile(deck['pptx_path'], 'r') as zin, zipfile.ZipFile(tampered_pptx, 'w') as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if info.filename == 'ppt/charts/chart1.xml':
                    raw = raw.replace(b'<c:v>0</c:v>', b'<c:v>777</c:v>', 1)
                zout.writestr(info, raw)
        bad_res = verify_pptx_chart_bindings(tampered_pptx, workbook_path=wb_path, bindings=[binding])
        self.assertEqual(bad_res['status'], 'CACHE_DIVERGENCE')
        self.assertTrue(bad_res['errors'])

    def test_negative_and_missing_value_guards(self) -> None:
        # Negative preserved for bar, line, waterfall, dumbbell, heatmap
        for ct in ('bar', 'line', 'heatmap'):
            c = {
                'type': ct,
                'unit': '억원',
                'source_ids': ['SRC-CELL-1'],
                'categories': ['A', 'B'],
                'series': [{'name': 'S1', 'values': [0, -15]}],
            }
            v = validate_chart_data(c)
            self.assertEqual(v['series'][0]['values'], [0, -15])

        # Negative blocked for donut and stacked_column
        for ct in ('donut', 'stacked_column'):
            c = {
                'type': ct,
                'unit': '%',
                'source_ids': ['SRC-CELL-1'],
                'categories': ['A', 'B'],
                'series': [{'name': 'S1', 'values': [60, -10]}],
            }
            self.assertRaises(ChartValidationError, validate_chart_data, c)

        # Missing None / NaN / Inf rejected without fabricating 0
        for bad_val in (None, float('nan'), float('inf')):
            c = {
                'type': 'bar',
                'unit': '건',
                'source_ids': ['SRC-CELL-1'],
                'categories': ['A', 'B'],
                'series': [{'name': 'S1', 'values': [10, bad_val]}],
            }
            self.assertRaises(ChartValidationError, validate_chart_data, c)

    def test_choose_chart_for_all_8_relationships(self) -> None:
        cases = [
            ([{'category': 'A', 'value': 10}, {'category': 'B', 'value': 20}], '항목 비교 comparison', 'bar'),
            ([{'category': '2025', 'value': 10}, {'category': '2026', 'value': 25}], '시계열 추이 trend', 'line'),
            ([{'category': 'A', 'value': 60}, {'category': 'B', 'value': 40}], '구성비 share', 'donut'),
            (
                {
                    'categories': ['2025', '2026'],
                    'series': [{'name': 'A', 'values': [30, 40]}, {'name': 'B', 'values': [20, 30]}],
                },
                '연도별 누적 구성 stacked',
                'stacked_column',
            ),
            ([{'category': '기초', 'value': 100}, {'category': '절감', 'value': -20}], '증감 waterfall', 'waterfall'),
            ([{'category': 'A', 'before': 100, 'after': 40}, {'category': 'B', 'before': 80, 'after': 30}], '전후 격차 dumbbell', 'dumbbell'),
            (
                {
                    'categories': ['C1', 'C2', 'C3'],
                    'series': [
                        {'name': 'R1', 'values': [10, 20, 30]},
                        {'name': 'R2', 'values': [40, 50, 60]},
                        {'name': 'R3', 'values': [70, 80, 90]},
                    ],
                },
                '위험 밀도 matrix heatmap',
                'heatmap',
            ),
            (
                {
                    'categories': ['1차', '2차'],
                    'series': [{'name': 'A', 'values': [1, 2]}, {'name': 'B', 'values': [2, 1]}],
                },
                '순위 변동 ranking bump',
                'bump',
            ),
        ]
        seen = set()
        for data, hint, expected_type in cases:
            with self.subTest(expected=expected_type):
                pick = choose_chart_for_relationship(data, hint)
                self.assertEqual(pick['chart_type'], expected_type)
                seen.add(pick['chart_type'])
        self.assertEqual(seen, set(CHART_TYPES_8))

        # Negative values with donut hint must be rejected
        self.assertRaises(
            ChartValidationError,
            choose_chart_for_relationship,
            [{'category': 'A', 'value': 60}, {'category': 'B', 'value': -10}],
            'composition share donut',
        )

    def test_ooxml_pretendard_patch_and_real_pdf_render_all_8_types(self) -> None:
        charts = _eight_charts()
        out = self.root / 'render8'
        res = verify_8_chart_pdf_pretendard(charts, out, typeface='Pretendard')
        self.assertEqual(res['status'], 'PRETENDARD_8CHART_PDF_PASS', res)
        self.assertEqual(res['errors'], [])
        self.assertEqual(len(res['pages']), 8)
        for p in res['pages']:
            self.assertTrue(p['pass'], p)
            self.assertTrue(all(f.startswith('Pretendard') for f in p['trace_fonts']), p)
            self.assertFalse(any('NotoSansCJK' in f for f in p['embedded_fonts']), p)

        # Verify OOXML XML explicitly carries a:latin, a:ea, and a:cs typeface="Pretendard"
        A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
        with zipfile.ZipFile(res['pptx_path']) as z:
            chart_parts = [n for n in z.namelist() if re.fullmatch(r'ppt/charts/chart\d+\.xml', n)]
            self.assertEqual(len(chart_parts), 4)
            for cp in chart_parts:
                root = E.fromstring(z.read(cp))
                for scope in ('title', 'catAx', 'valAx', 'legend', 'dLbls'):
                    nodes = root.findall(f'.//{{{C}}}{scope}')
                    for node in nodes:
                        latins = node.findall(f'.//{{{A}}}latin[@typeface="Pretendard"]')
                        eas = node.findall(f'.//{{{A}}}ea[@typeface="Pretendard"]')
                        css = node.findall(f'.//{{{A}}}cs[@typeface="Pretendard"]')
                        self.assertTrue(latins and eas and css, f'{cp} {scope} missing Pretendard triad')

        # Also verify standalone patch_pptx_charts_typography works on an existing PPTX
        patched_copy = self.root / 'repatched.pptx'
        patch_res = patch_pptx_charts_typography(res['pptx_path'], patched_copy, typeface='Pretendard')
        self.assertEqual(len(patch_res['patched_charts']), 4)


if __name__ == '__main__':
    unittest.main(verbosity=2)
