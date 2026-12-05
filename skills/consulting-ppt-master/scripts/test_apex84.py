"""Offline unit and integration tests for APEX V6.1.0 PM Deliverables Engine (`apex84_pm_deliverables.py`)."""
from __future__ import annotations

import contextlib
import io
import json
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl
from pptx import Presentation

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex84_pm_deliverables as pm  # noqa: E402
from apex56_integrity import DOTS  # noqa: E402
from apex75_consulting_intel import CycleDetectedError  # noqa: E402


REPO_ROOT = SCRIPTS_DIR.parent.parent.parent
OWNED_FILES = [
    SCRIPTS_DIR / 'apex84_pm_deliverables.py',
    SCRIPTS_DIR / 'test_apex84.py',
    REPO_ROOT / 'skills' / 'project-management-deliverables' / 'SKILL.md',
    REPO_ROOT / 'skills' / 'consulting-ppt-master' / 'templates' / 'pm-deliverables-master-prompt-v61.md',
    REPO_ROOT / 'skills' / 'consulting-ppt-master' / 'templates' / 'pm-deliverables-catalog.json',
]


class TestApex84PMDeliverables(unittest.TestCase):
    def test_01_owned_files_lf_nobom_zero_middle_dots(self) -> None:
        for fp in OWNED_FILES:
            self.assertTrue(fp.is_file(), f'missing owned file: {fp}')
            raw = fp.read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'BOM found in {fp}')
            self.assertNotIn(b'\r\n', raw, f'CRLF found in {fp}')
            text = raw.decode('utf-8')
            if fp.name not in ('apex84_pm_deliverables.py', 'test_apex84.py'):
                for dot in DOTS:
                    self.assertNotIn(dot, text, f'middle dot {repr(dot)} found in {fp}')

    def test_02_skill_yaml_frontmatter_and_zero_network_imports(self) -> None:
        skill_md = (REPO_ROOT / 'skills' / 'project-management-deliverables' / 'SKILL.md').read_text(encoding='utf-8')
        self.assertTrue(skill_md.startswith('---\nname: project-management-deliverables\n'))
        src = (SCRIPTS_DIR / 'apex84_pm_deliverables.py').read_text(encoding='utf-8')
        for mod in ('urllib', 'requests', 'httpx', 'aiohttp', 'http.client', 'socket'):
            self.assertIsNone(re.search(rf'^\s*(?:import|from)\s+{re.escape(mod)}\b', src, re.M), f'network import {mod} prohibited')

    def test_03_catalog_covers_all_three_project_types(self) -> None:
        cat = pm.load_pm_catalog()
        self.assertEqual(cat['schema'], 'apex-pm-deliverables-catalog-v1')
        self.assertEqual(set(cat['project_types'].keys()), set(pm.PROJECT_TYPES))
        self.assertEqual(set(cat['gates'].keys()), set(pm.PM_GATES))
        for ptype in pm.PROJECT_TYPES:
            dels = cat['project_types'][ptype]['deliverables']
            self.assertGreaterEqual(len(dels), 10)
            fnames = {d['filename'] for d in dels}
            self.assertIn('pm_report_deck.pptx', fnames)
            self.assertIn('pm_dashboard.html', fnames)

    def test_04_detect_project_type_heuristic(self) -> None:
        self.assertEqual(pm.detect_project_type('차세대 재해복구 시스템 구축 및 통합시험 감리 사업'), 'SI_BUILD')
        self.assertEqual(pm.detect_project_type('전사 정보화전략계획 ISP 수립 및 As-Is To-Be EA 아키텍처'), 'ISP_ISMP')
        self.assertEqual(pm.detect_project_type('통합유지관리 ITO 상시운영 SLA 가동률 MTTR 예방점검'), 'MAINTENANCE_ITO')

    def test_05_wbs_dag_critical_path_and_evm_all_types(self) -> None:
        for ptype in pm.PROJECT_TYPES:
            wbs = pm.build_wbs_schedule(ptype)
            self.assertTrue(wbs['acyclic'])
            self.assertGreater(len(wbs['critical_path']), 0)
            self.assertGreater(wbs['total_duration_weeks'], 0)
            evm = wbs['evm']
            self.assertGreater(evm['bac'], 0)
            self.assertGreater(evm['spi'], 0)
            self.assertGreater(evm['cpi'], 0)
            crit_tasks = [t for t in wbs['tasks'] if t['is_critical']]
            self.assertTrue(all(abs(t['total_float']) < 1e-6 for t in crit_tasks))

    def test_06_wbs_rejects_cyclic_dependency(self) -> None:
        cyclic = [
            {'id': 'T1', 'name': '작업 1', 'depends_on': ['T2'], 'duration_weeks': 2},
            {'id': 'T2', 'name': '작업 2', 'depends_on': ['T1'], 'duration_weeks': 3},
        ]
        with self.assertRaises(CycleDetectedError):
            pm.build_wbs_schedule('SI_BUILD', custom_tasks=cyclic)

    def test_07_sla_framework_weights_and_unverified_separation(self) -> None:
        sla = pm.build_sla_framework()
        self.assertAlmostEqual(sla['weight_sum'], 1.0, places=4)
        self.assertFalse(sla['measurement_verified_all'])
        self.assertTrue(all(pm.VENDOR_CONFIRM_TAG in m['status_mode'] for m in sla['metrics']))
        self.assertEqual(len(sla['metrics']), 6)

    def test_08_si_build_full_package_and_excel_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('SI_BUILD', td, project_name='차세대 클라우드 재해복구 구축사업')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            gate = res['gate_report']
            self.assertEqual(gate['failed_or_unverified_gates'], [])
            for g in pm.PM_GATES:
                self.assertEqual(gate['gates'][g]['status'], 'PASS', f'{g} failed: {gate["gates"][g]}')

            wb = openpyxl.load_workbook(Path(td) / '02_wbs_master_schedule.xlsx', data_only=False)
            try:
                ws = wb['WBS_Schedule']
                formulas = [str(c.value) for row in ws.iter_rows() for c in row if str(c.value or '').startswith('=')]
                self.assertGreaterEqual(len(formulas), 40)
                self.assertTrue(any('=SUM(' in f for f in formulas))
                self.assertTrue(any('=AVERAGE(' in f for f in formulas))
                self.assertTrue(any('=IF(' in f for f in formulas))
            finally:
                wb.close()

    def test_09_isp_ismp_full_package_and_weighted_priority_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('ISP_ISMP', td, project_name='공공기관 차세대 ISP 수립')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])

            out = Path(td)
            tco_md = (out / '06_investment_tco_roi_next_rfp.md').read_text(encoding='utf-8')
            self.assertIn(pm.VENDOR_CONFIRM_TAG, tco_md)
            self.assertIn('TCO', tco_md)

            wb = openpyxl.load_workbook(out / '05_initiative_portfolio_priority_matrix.xlsx', data_only=False)
            try:
                ws_w = wb['Weights']
                self.assertEqual(ws_w['B7'].value, '=SUM(B2:B6)')
                ws_m = wb['Initiative_Matrix']
                self.assertIn('Weights!$B$2', str(ws_m['K2'].value))
                self.assertIn('=IF(', str(ws_m['L2'].value))
            finally:
                wb.close()

    def test_10_maintenance_ito_full_package_sla_and_itsm_workbooks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td, project_name='통합 정보시스템 운영유지관리')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])

            out = Path(td)
            wb_sla = openpyxl.load_workbook(out / '02_sla_definition_monthly_eval.xlsx', data_only=False)
            try:
                ws = wb_sla['SLA_Monthly_Eval']
                formulas = [str(c.value) for row in ws.iter_rows() for c in row if str(c.value or '').startswith('=')]
                self.assertTrue(any('ROUND(MIN(' in f for f in formulas))
                self.assertTrue(any('SUM(F2:F7)' in f for f in formulas))
            finally:
                wb_sla.close()

            wb_itsm = openpyxl.load_workbook(out / '03_itsm_operations_register.xlsx', data_only=False)
            try:
                self.assertEqual(
                    set(wb_itsm.sheetnames),
                    {'SR_Requests', 'Incident_RCA', 'Problem_Mgmt', 'Change_CAB', 'CMDB_Assets', 'ITSM_Dashboard'},
                )
                ws_d = wb_itsm['ITSM_Dashboard']
                self.assertIn('COUNTA(SR_Requests!', str(ws_d['B2'].value))
                self.assertIn('AVERAGE(Incident_RCA!', str(ws_d['B6'].value))
            finally:
                wb_itsm.close()

    def test_11_rfp_traceability_pm5_pass_and_tamper_fail(self) -> None:
        rfp_text = (
            '사업명: 차세대 행정포털 구축\n'
            'SFR-101 민원 처리 워크플로우를 구축하여야 한다.\n'
            'PER-102 동시접속 5000명 응답시간 2초 이내를 보장하여야 한다.\n'
            'SER-103 전 구간 암호화 및 접근통제를 적용하여야 한다.\n'
        )
        with tempfile.TemporaryDirectory() as td:
            rfp_file = Path(td) / 'rfp.md'
            rfp_file.write_text(rfp_text, encoding='utf-8')
            out = Path(td) / 'out_si'
            res = pm.generate_pm_deliverables_package('SI_BUILD', out, rfp_source=rfp_file)
            self.assertEqual(res['gate_report']['gates']['PM5']['status'], 'PASS')

            # Tamper RTM workbook by removing SER-103
            wb = openpyxl.load_workbook(out / '03_requirements_traceability_matrix.xlsx')
            ws = wb['RTM']
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == 'SER-103':
                    ws.cell(r, 1).value = 'TAMPERED'
            wb.save(out / '03_requirements_traceability_matrix.xlsx')
            wb.close()

            gate2 = pm.evaluate_pm_deliverables_gate(out, rfp_source=rfp_file)
            self.assertEqual(gate2['gates']['PM5']['status'], 'FAIL')
            self.assertEqual(gate2['overall_status'], 'BLOCKED')

    def test_12_pptx_editability_pretendard_and_native_chart(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            pptx_path = Path(td) / 'pm_report_deck.pptx'
            prs = Presentation(pptx_path)
            self.assertEqual(len(prs.slides), 5)
            has_chart = any(sh.has_chart for sl in prs.slides for sh in sl.shapes)
            has_table = any(sh.has_table for sl in prs.slides for sh in sl.shapes)
            self.assertTrue(has_chart)
            self.assertTrue(has_table)
            with zipfile.ZipFile(pptx_path) as z:
                slide1_xml = z.read('ppt/slides/slide1.xml').decode('utf-8')
                self.assertIn('Pretendard', slide1_xml)

    def test_13_offline_html_zero_external_urls_and_csp(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td)
            html_txt = (Path(td) / 'pm_dashboard.html').read_text(encoding='utf-8')
            self.assertIn("connect-src 'none'", html_txt)
            self.assertEqual(pm._EXTERNAL_URL_RE.findall(html_txt), [])
            self.assertIn('tab-wbs', html_txt)
            self.assertIn('tab-raid', html_txt)
            self.assertIn('tab-sla', html_txt)

    def test_14_zero_middle_dots_in_all_generated_outputs(self) -> None:
        for ptype in pm.PROJECT_TYPES:
            with tempfile.TemporaryDirectory() as td:
                pm.generate_pm_deliverables_package(ptype, td)
                for fp in Path(td).iterdir():
                    if fp.suffix.lower() in ('.md', '.json', '.html'):
                        txt = fp.read_text(encoding='utf-8')
                        for dot in DOTS:
                            self.assertNotIn(dot, txt, f'{ptype}/{fp.name} contains middle dot')

    def test_15_gate_pm1_missing_deliverable_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            (Path(td) / '07_qa_audit_checklist.md').unlink()
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM1']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_16_gate_pm2_wbs_cycle_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('ISP_ISMP', td)
            mpath = Path(td) / 'pm_package_manifest.json'
            m = json.loads(mpath.read_text(encoding='utf-8'))
            m['wbs']['tasks'][0]['depends_on'] = [m['wbs']['tasks'][1]['id']]
            mpath.write_text(json.dumps(m, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM2']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_17_gate_pm3_broken_excel_formula_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            wb_path = Path(td) / '05_raid_risk_issue_register.xlsx'
            wb = openpyxl.load_workbook(wb_path)
            ws = wb['RAID_Register']
            ws['F2'] = '#DIV/0!'
            wb.save(wb_path)
            wb.close()
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM3']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_18_gate_pm4_orphan_raid_risk_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td)
            mpath = Path(td) / 'pm_package_manifest.json'
            m = json.loads(mpath.read_text(encoding='utf-8'))
            m['raid_risks'][0]['verification'] = ''
            mpath.write_text(json.dumps(m, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM4']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_19_gate_pm6_unverified_fabrication_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            pmp = Path(td) / '01_project_management_plan.md'
            pmp.write_text(
                pmp.read_text(encoding='utf-8') + '\n특급기술자 홍길동 투입 확정 및 당사는 15건 구축 실적을 보유한다.\n',
                encoding='utf-8',
            )
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM6']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_20_gate_pm7_middle_dot_or_crlf_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            rep = Path(td) / '04_weekly_monthly_progress_report.md'
            rep.write_text(rep.read_text(encoding='utf-8') + '\n점검·보고 테스트\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM7']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_21_gate_pm8_external_url_in_html_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('ISP_ISMP', td)
            html_p = Path(td) / 'pm_dashboard.html'
            html_p.write_text(
                html_p.read_text(encoding='utf-8').replace('</footer>', '<script src="https://cdn.example.com/x.js"></script></footer>'),
                encoding='utf-8',
            )
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM8']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_22_gate_never_marks_missing_dir_pass(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            empty_dir = Path(td) / 'nonexistent'
            gate = pm.evaluate_pm_deliverables_gate(empty_dir)
            self.assertEqual(gate['overall_status'], 'BLOCKED')
            for g in pm.PM_GATES:
                self.assertNotEqual(gate['gates'][g]['status'], 'PASS')

    def test_23_phase_filtering_works_and_passes_gates(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td, phase='MONTHLY')
            self.assertEqual(res['phase'], 'MONTHLY')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])
            self.assertTrue((Path(td) / '06_periodic_operations_report.md').is_file())
            self.assertTrue((Path(td) / '02_sla_definition_monthly_eval.xlsx').is_file())

    def test_24_cli_subcommands_catalog_run_validate_wbs_sla(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'cli_si'
            wbs_xlsx = Path(td) / 'cli_wbs.xlsx'
            sla_xlsx = Path(td) / 'cli_sla.xlsx'

            for argv in (
                ['catalog', '--type', 'SI_BUILD'],
                ['run', '--type', 'SI_BUILD', '--phase', 'ALL', '--out', str(out_dir)],
                ['validate', str(out_dir), '--type', 'SI_BUILD'],
                ['wbs', '--type', 'ISP_ISMP', '--out', str(wbs_xlsx)],
                ['sla', '--out', str(sla_xlsx)],
            ):
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    rc = pm.main(argv)
                self.assertEqual(rc, 0, f'CLI failed for {argv}: {buf.getvalue()}')
                parsed = json.loads(buf.getvalue())
                self.assertIsInstance(parsed, dict)

            self.assertTrue(wbs_xlsx.is_file())
            self.assertTrue(sla_xlsx.is_file())

    def test_25_gate_pm8_corrupt_pptx_fails_closed(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            (Path(td) / 'pm_report_deck.pptx').write_bytes(b'NOT_A_VALID_PPTX_ARCHIVE')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM8']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')
            self.assertFalse(gate['pptx_audit'].get('valid', True))


if __name__ == '__main__':
    unittest.main(verbosity=2)
