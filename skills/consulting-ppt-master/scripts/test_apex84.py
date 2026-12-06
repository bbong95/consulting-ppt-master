"""Offline unit and integration tests for APEX V7.0.0 PM Deliverables Engine (`apex84_pm_deliverables.py`)."""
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
import apex85_formal_doc_engine as a85  # noqa: E402
import apex87_live_office_embed as a87  # noqa: E402
from apex56_integrity import DOTS, sha  # noqa: E402
from apex75_consulting_intel import CycleDetectedError  # noqa: E402


REPO_ROOT = SCRIPTS_DIR.parent.parent.parent
OWNED_FILES = [
    SCRIPTS_DIR / 'apex84_pm_deliverables.py',
    SCRIPTS_DIR / 'test_apex84.py',
    REPO_ROOT / 'skills' / 'project-management-deliverables' / 'SKILL.md',
    REPO_ROOT / 'skills' / 'consulting-ppt-master' / 'templates' / 'pm-deliverables-master-prompt-v70.md',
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

    def test_03_catalog_covers_all_three_project_types_and_v7_artifacts(self) -> None:
        cat = pm.load_pm_catalog()
        self.assertEqual(cat['schema'], 'apex-pm-deliverables-catalog-v1')
        self.assertEqual(cat['version'], '7.0.0')
        self.assertEqual(set(cat['project_types'].keys()), set(pm.PROJECT_TYPES))
        self.assertEqual(set(cat['gates'].keys()), set(pm.PM_GATES))
        si_files = {d['filename'] for d in cat['project_types']['SI_BUILD']['deliverables']}
        isp_files = {d['filename'] for d in cat['project_types']['ISP_ISMP']['deliverables']}
        ito_files = {d['filename'] for d in cat['project_types']['MAINTENANCE_ITO']['deliverables']}
        self.assertTrue({'11_interface_icd_and_erd_spec.xlsx', '12_data_migration_cutover_runbook.md', '13_monthly_mm_staffing_plan.xlsx'}.issubset(si_files))
        self.assertIn('09_sw_fp_cost_estimation_framework.xlsx', isp_files)
        self.assertTrue({'10_eosl_license_capacity_register.xlsx', '11_monthly_mtbf_mttr_trend.xlsx'}.issubset(ito_files))
        for ptype in pm.PROJECT_TYPES:
            dels = cat['project_types'][ptype]['deliverables']
            self.assertGreaterEqual(len(dels), 12)
            fnames = {d['filename'] for d in dels}
            self.assertIn('pm_report_deck.pptx', fnames)
            self.assertIn('pm_dashboard.html', fnames)

    def test_04_detect_project_type_heuristic(self) -> None:
        self.assertEqual(pm.detect_project_type('차세대 재해복구 시스템 구축 및 통합시험 감리 사업'), 'SI_BUILD')
        self.assertEqual(pm.detect_project_type('전사 정보화전략계획 ISP 수립 및 As-Is To-Be EA 아키텍처'), 'ISP_ISMP')
        self.assertEqual(pm.detect_project_type('통합유지관리 ITO 상시운영 SLA 가동률 MTTR 예방점검'), 'MAINTENANCE_ITO')

    def test_05_wbs_dag_critical_path_and_plan_baseline_only_zero_fake_progress(self) -> None:
        for ptype in pm.PROJECT_TYPES:
            wbs = pm.build_wbs_schedule(ptype)
            self.assertEqual(wbs['mode'], 'PLAN_BASELINE_ONLY')
            self.assertTrue(wbs['acyclic'])
            self.assertGreater(len(wbs['critical_path']), 0)
            self.assertGreater(wbs['total_duration_weeks'], 0)
            for t in wbs['tasks']:
                self.assertEqual(t['actual_pct'], 0.0)
                self.assertEqual(t['ev'], 0.0)
                self.assertEqual(t['ac'], 0.0)
                self.assertIn('BASELINE_ONLY', str(t['spi']))
                self.assertIn('BASELINE_ONLY', str(t['cpi']))
            evm = wbs['evm']
            self.assertGreater(evm['bac'], 0)
            self.assertEqual(evm['ev'], 0.0)
            self.assertEqual(evm['ac'], 0.0)
            self.assertIn('BASELINE_ONLY', str(evm['spi']))
            self.assertIn('BASELINE_ONLY', str(evm['cpi']))
            crit_tasks = [t for t in wbs['tasks'] if t['is_critical']]
            self.assertTrue(all(abs(t['total_float']) < 1e-6 for t in crit_tasks))

    def test_06_wbs_rejects_cyclic_dependency(self) -> None:
        cyclic = [
            {'id': 'T1', 'name': '작업 1', 'depends_on': ['T2'], 'duration_weeks': 2},
            {'id': 'T2', 'name': '작업 2', 'depends_on': ['T1'], 'duration_weeks': 3},
        ]
        with self.assertRaises(CycleDetectedError):
            pm.build_wbs_schedule('SI_BUILD', custom_tasks=cyclic)

    def test_07_sla_framework_plan_baseline_only_no_fake_scores(self) -> None:
        sla = pm.build_sla_framework()
        self.assertEqual(sla['mode'], 'PLAN_BASELINE_ONLY')
        self.assertAlmostEqual(sla['weight_sum'], 1.0, places=4)
        self.assertFalse(sla['measurement_verified_all'])
        self.assertEqual(len(sla['metrics']), 6)
        self.assertIn('BASELINE_ONLY', str(sla['baseline_score_total']))
        for m in sla['metrics']:
            self.assertIsNone(m['actual_input'])
            self.assertFalse(m['actual_verified'])
            self.assertIn('BASELINE_ONLY', str(m['achievement_pct']))

    def test_08_execution_tracking_fails_closed_without_actuals_and_computes_real_metrics(self) -> None:
        with self.assertRaises(ValueError):
            pm.build_wbs_schedule('SI_BUILD', mode='EXECUTION_TRACKING')
        with self.assertRaises(ValueError):
            pm.build_sla_framework(mode='EXECUTION_TRACKING')
        with tempfile.TemporaryDirectory() as td:
            with self.assertRaises(ValueError):
                pm.generate_pm_deliverables_package('SI_BUILD', td, mode='EXECUTION_TRACKING')

            actuals = {
                'tasks': {
                    'ITO1.1': {'actual_pct': 1.0, 'ac': 11.5},
                    'ITO2.1': {'actual_pct': 0.5, 'ac': 18.0},
                },
                'sla': {
                    'SLA-01': 99.95, 'SLA-02': 12.0, 'SLA-03': 90.0,
                    'SLA-04': 97.0, 'SLA-05': 100.0, 'SLA-06': 100.0,
                },
                'mtbf': [{'incidents': 1, 'downtime_min': 45}],
            }
            actuals_fp = Path(td) / 'actuals.json'
            actuals_fp.write_text(json.dumps(actuals), encoding='utf-8')
            out_dir = Path(td) / 'out_exec'
            res = pm.generate_pm_deliverables_package(
                'MAINTENANCE_ITO', out_dir, mode='EXECUTION_TRACKING', actuals_source=actuals_fp,
            )
            self.assertEqual(res['mode'], 'EXECUTION_TRACKING')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])
            manifest = json.loads((out_dir / 'pm_package_manifest.json').read_text(encoding='utf-8'))
            self.assertIsInstance(manifest['wbs']['evm']['spi'], float)
            self.assertGreater(manifest['wbs']['evm']['spi'], 0.0)
            self.assertTrue(manifest['sla']['measurement_verified_all'])
            self.assertIsInstance(manifest['sla']['baseline_score_total'], float)

    def test_09_si_build_full_package_and_domain_workbooks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('SI_BUILD', td, project_name='차세대 클라우드 재해복구 구축사업')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            gate = res['gate_report']
            self.assertEqual(gate['failed_or_unverified_gates'], [])
            for g in pm.PM_GATES:
                self.assertEqual(gate['gates'][g]['status'], 'PASS', f'{g} failed: {gate["gates"][g]}')

            out = Path(td)
            wb = openpyxl.load_workbook(out / '02_wbs_master_schedule.xlsx', data_only=False)
            try:
                ws = wb['WBS_Schedule']
                formulas = [str(c.value) for row in ws.iter_rows() for c in row if str(c.value or '').startswith('=')]
                self.assertGreaterEqual(len(formulas), 40)
                self.assertTrue(any('실적 입력 필요' in f for f in formulas))
            finally:
                wb.close()

            wb_icd = openpyxl.load_workbook(out / '11_interface_icd_and_erd_spec.xlsx', data_only=False)
            try:
                self.assertEqual(set(wb_icd.sheetnames), {'ICD_Interfaces', 'ERD_Entities', 'ICD_ERD_Summary'})
                self.assertIn('POWER(', str(wb_icd['ERD_Entities']['I2'].value))
            finally:
                wb_icd.close()

            wb_mm = openpyxl.load_workbook(out / '13_monthly_mm_staffing_plan.xlsx', data_only=False)
            try:
                self.assertEqual(set(wb_mm.sheetnames), {'Monthly_MM_Plan', 'Cost_Estimation_Guard'})
                self.assertIn('SUM(', str(wb_mm['Monthly_MM_Plan']['M2'].value))
                self.assertIn(pm.VENDOR_CONFIRM_TAG, str(wb_mm['Cost_Estimation_Guard']['C2'].value))
            finally:
                wb_mm.close()

            self.assertTrue((out / '12_data_migration_cutover_runbook.md').is_file())
            self.assertTrue((out / '12_data_migration_cutover_runbook.docx').is_file())
            self.assertTrue((out / '12_data_migration_cutover_runbook.hwpx').is_file())

    def test_10_isp_ismp_full_package_and_fp_tco_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('ISP_ISMP', td, project_name='공공기관 차세대 ISP 수립')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])

            out = Path(td)
            wb = openpyxl.load_workbook(out / '05_initiative_portfolio_priority_matrix.xlsx', data_only=False)
            try:
                self.assertEqual(wb['Weights']['B7'].value, '=SUM(B2:B6)')
                self.assertIn('Weights!$B$2', str(wb['Initiative_Matrix']['K2'].value))
            finally:
                wb.close()

            wb_fp = openpyxl.load_workbook(out / '09_sw_fp_cost_estimation_framework.xlsx', data_only=False)
            try:
                self.assertEqual(set(wb_fp.sheetnames), {'FP_Estimation', 'TCO_ROI_5Y'})
                self.assertIn('ILF', str(wb_fp['FP_Estimation']['E2'].value))
                self.assertIn('POWER(1.045', str(wb_fp['TCO_ROI_5Y']['K2'].value))
            finally:
                wb_fp.close()

    def test_11_maintenance_ito_full_package_sla_itsm_eosl_mtbf(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td, project_name='통합 정보시스템 운영유지관리')
            self.assertEqual(res['overall_status'], 'DRAFT_PENDING_VENDOR_CONFIRMATION')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])

            out = Path(td)
            wb_sla = openpyxl.load_workbook(out / '02_sla_definition_monthly_eval.xlsx', data_only=False)
            try:
                formulas = [str(c.value) for row in wb_sla['SLA_Monthly_Eval'].iter_rows() for c in row if str(c.value or '').startswith('=')]
                self.assertTrue(any('ROUND(MIN(' in f for f in formulas))
                self.assertTrue(any('BASELINE_ONLY' in f for f in formulas))
            finally:
                wb_sla.close()

            wb_itsm = openpyxl.load_workbook(out / '03_itsm_operations_register.xlsx', data_only=False)
            try:
                self.assertEqual(
                    set(wb_itsm.sheetnames),
                    {'SR_Requests', 'Incident_RCA', 'Problem_Mgmt', 'Change_CAB', 'CMDB_Assets', 'ITSM_Dashboard'},
                )
            finally:
                wb_itsm.close()

            wb_eosl = openpyxl.load_workbook(out / '10_eosl_license_capacity_register.xlsx', data_only=False)
            try:
                self.assertEqual(set(wb_eosl.sheetnames), {'EOSL_License_Register', 'Capacity_Trend', 'EOSL_Summary'})
                self.assertIn('=IF(', str(wb_eosl['EOSL_License_Register']['I2'].value))
            finally:
                wb_eosl.close()

            wb_mtbf = openpyxl.load_workbook(out / '11_monthly_mtbf_mttr_trend.xlsx', data_only=False)
            try:
                self.assertIn('=IF(', str(wb_mtbf['Monthly_MTBF_MTTR']['H2'].value))
            finally:
                wb_mtbf.close()

    def test_12_rfp_traceability_extraction_and_tamper_fail(self) -> None:
        rfp_text = (
            '사업명: 차세대 행정포털 구축\n'
            'SFR-101 민원 처리 워크플로우 및 대외 연계 API를 구축하여야 한다.\n'
            'PER-102 동시접속 5000명 응답시간 2초 이내를 보장하여야 한다.\n'
            'SER-103 전 구간 암호화 및 접근통제를 적용하여야 한다.\n'
        )
        with tempfile.TemporaryDirectory() as td:
            rfp_file = Path(td) / 'rfp.md'
            rfp_file.write_text(rfp_text, encoding='utf-8')
            out = Path(td) / 'out_si'
            res = pm.generate_pm_deliverables_package('SI_BUILD', out, rfp_source=rfp_file)
            self.assertEqual(res['gate_report']['gates']['PM5']['status'], 'PASS')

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

    def test_13_diverse_pptx_pagination_template_lock_and_pretendard(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tpl_prs = Presentation()
            tpl_prs.slides.add_slide(tpl_prs.slide_layouts[6])
            tpl_path = Path(td) / 'corp_template.pptx'
            tpl_prs.save(tpl_path)
            tpl_sha_before = sha(tpl_path)

            out = Path(td) / 'out_si'
            pm.generate_pm_deliverables_package('SI_BUILD', out, template_pptx=tpl_path)
            self.assertEqual(sha(tpl_path), tpl_sha_before)

            pptx_path = out / 'pm_report_deck.pptx'
            prs = Presentation(pptx_path)
            # 1 template slide + >= 6 auto-paginated V7 slides (9 WBS tasks paginate >8!)
            self.assertGreaterEqual(len(prs.slides), 7)
            has_chart = any(sh.has_chart for sl in prs.slides for sh in sl.shapes)
            has_table = any(sh.has_table for sl in prs.slides for sh in sl.shapes)
            self.assertTrue(has_chart)
            self.assertTrue(has_table)
            with zipfile.ZipFile(pptx_path) as z:
                slide2_xml = z.read('ppt/slides/slide2.xml').decode('utf-8')
                self.assertIn('Pretendard', slide2_xml)

    def test_14_offline_d3_v792_html_zero_external_urls_and_csp(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td)
            html_txt = (Path(td) / 'pm_dashboard.html').read_text(encoding='utf-8')
            self.assertIn("connect-src 'none'", html_txt)
            self.assertIn('__APEX_V7__', html_txt)
            self.assertIn('slide-stage', html_txt)
            self.assertIn('7.9.2', html_txt)
            self.assertEqual(pm._find_external_urls_in_html(html_txt), [])

    def test_15_zero_middle_dots_in_all_generated_outputs(self) -> None:
        for ptype in pm.PROJECT_TYPES:
            with tempfile.TemporaryDirectory() as td:
                pm.generate_pm_deliverables_package(ptype, td)
                for fp in Path(td).iterdir():
                    if fp.suffix.lower() in ('.md', '.json', '.html'):
                        txt = fp.read_text(encoding='utf-8')
                        for dot in DOTS:
                            self.assertNotIn(dot, txt, f'{ptype}/{fp.name} contains middle dot')

    def test_16_no_hardcoded_pass_in_qa_checklists_and_pm6_blocks_pass(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            qa_path = Path(td) / '07_qa_audit_checklist.md'
            qa_txt = qa_path.read_text(encoding='utf-8')
            self.assertIn(pm.PENDING_AUDIT_TAG, qa_txt)
            self.assertNotIn('[PASS]', qa_txt)

            qa_path.write_text(qa_txt + '\n- [PASS] 임의 감리 통과 표기\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM6']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_17_deep_submission_docs_5kb_plus_and_docx_hwpx_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            out = Path(td)
            for md_fp in out.glob('*.md'):
                if md_fp.name == 'pm_quality_gate_report.md':
                    continue
                self.assertGreaterEqual(md_fp.stat().st_size, 5000, f'{md_fp.name} < 5KB ({md_fp.stat().st_size}B)')
                docx_fp = md_fp.with_suffix('.docx')
                hwpx_fp = md_fp.with_suffix('.hwpx')
                self.assertTrue(a85.verify_docx_structure(docx_fp)['passed'])
                self.assertTrue(a85.verify_hwpx_roundtrip(hwpx_fp)['passed'])

            # Corrupt one HWPX and confirm PM8 blocks
            (out / '01_project_management_plan.hwpx').write_bytes(b'CORRUPT_HWPX')
            gate = pm.evaluate_pm_deliverables_gate(out)
            self.assertEqual(gate['gates']['PM8']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_18_gate_pm1_missing_deliverable_or_docx_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            (Path(td) / '12_data_migration_cutover_runbook.docx').unlink()
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM1']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_19_gate_pm2_wbs_cycle_and_fake_baseline_progress_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('ISP_ISMP', td)
            mpath = Path(td) / 'pm_package_manifest.json'
            m = json.loads(mpath.read_text(encoding='utf-8'))
            m['wbs']['tasks'][0]['actual_pct'] = 0.82
            mpath.write_text(json.dumps(m, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM2']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

            # Also cycle test
            m['wbs']['tasks'][0]['actual_pct'] = 0.0
            m['wbs']['tasks'][0]['depends_on'] = [m['wbs']['tasks'][1]['id']]
            mpath.write_text(json.dumps(m, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
            gate2 = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate2['gates']['PM2']['status'], 'FAIL')

    def test_20_gate_pm3_broken_excel_formula_blocks(self) -> None:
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

    def test_21_gate_pm3_static_ast_catches_div0_unknown_func_and_oob_ref(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            wb_path = Path(td) / '13_monthly_mm_staffing_plan.xlsx'
            wb = openpyxl.load_workbook(wb_path)
            ws = wb['Cost_Estimation_Guard']
            ws['E5'] = '=1/0'
            ws['E6'] = '=DOESNOTEXIST(1)'
            ws['E7'] = '=ZZZ99999/0'
            wb.save(wb_path)
            wb.close()

            rep = pm._inspect_xlsx_formulas(wb_path)
            joined = '\n'.join(rep['bad_formulas'])
            self.assertGreaterEqual(len(rep['bad_formulas']), 4)
            self.assertIn('literal division by zero', joined)
            self.assertIn('DOESNOTEXIST', joined)
            self.assertIn('ZZZ99999', joined)

            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM3']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_22_gate_pm4_orphan_raid_risk_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td)
            mpath = Path(td) / 'pm_package_manifest.json'
            m = json.loads(mpath.read_text(encoding='utf-8'))
            m['raid_risks'][0]['verification'] = ''
            mpath.write_text(json.dumps(m, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM4']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_23_gate_pm6_unverified_fabrication_blocks(self) -> None:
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

    def test_24_gate_pm7_middle_dot_or_crlf_blocks(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            rep = Path(td) / '04_weekly_monthly_progress_report.md'
            rep.write_text(rep.read_text(encoding='utf-8') + '\n점검·보고 테스트\n', encoding='utf-8')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM7']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')

    def test_25_gate_pm8_external_url_in_html_blocks(self) -> None:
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

    def test_26_gate_never_marks_missing_dir_pass(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            empty_dir = Path(td) / 'nonexistent'
            gate = pm.evaluate_pm_deliverables_gate(empty_dir)
            self.assertEqual(gate['overall_status'], 'BLOCKED')
            for g in pm.PM_GATES:
                self.assertNotEqual(gate['gates'][g]['status'], 'PASS')

    def test_27_phase_filtering_works_and_passes_gates(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('MAINTENANCE_ITO', td, phase='MONTHLY')
            self.assertEqual(res['phase'], 'MONTHLY')
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])
            self.assertTrue((Path(td) / '06_periodic_operations_report.md').is_file())
            self.assertTrue((Path(td) / '06_periodic_operations_report.hwpx').is_file())
            self.assertTrue((Path(td) / '11_monthly_mtbf_mttr_trend.xlsx').is_file())

    def test_28_cli_subcommands_catalog_run_validate_wbs_sla_v7_flags(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / 'cli_si'
            wbs_xlsx = Path(td) / 'cli_wbs.xlsx'
            sla_xlsx = Path(td) / 'cli_sla.xlsx'

            for argv in (
                ['catalog', '--type', 'SI_BUILD'],
                ['run', '--type', 'SI_BUILD', '--mode', 'PLAN_BASELINE_ONLY', '--phase', 'ALL', '--out', str(out_dir)],
                ['validate', str(out_dir), '--type', 'SI_BUILD'],
                ['wbs', '--type', 'ISP_ISMP', '--mode', 'PLAN_BASELINE_ONLY', '--out', str(wbs_xlsx)],
                ['sla', '--mode', 'PLAN_BASELINE_ONLY', '--out', str(sla_xlsx)],
            ):
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    rc = pm.main(argv)
                self.assertEqual(rc, 0, f'CLI failed for {argv}: {buf.getvalue()}')
                parsed = json.loads(buf.getvalue())
                self.assertIsInstance(parsed, dict)

            self.assertTrue(wbs_xlsx.is_file())
            self.assertTrue(sla_xlsx.is_file())

    def test_29_gate_pm8_corrupt_pptx_fails_closed(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            pm.generate_pm_deliverables_package('SI_BUILD', td)
            (Path(td) / 'pm_report_deck.pptx').write_bytes(b'NOT_A_VALID_PPTX_ARCHIVE')
            gate = pm.evaluate_pm_deliverables_gate(td)
            self.assertEqual(gate['gates']['PM8']['status'], 'FAIL')
            self.assertEqual(gate['overall_status'], 'BLOCKED')
            self.assertFalse(gate['pptx_audit'].get('valid', True))

    def test_30_interactive_office_emits_macro_free_validated_xlsx(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('SI_BUILD', td, interactive_office=True)
            self.assertEqual(res['gate_report']['failed_or_unverified_gates'], [])
            inter = res['interactive_office']
            self.assertEqual(inter['status'], 'INTERACTIVE_XLSX_VALID')
            inter_path = Path(inter['path'])
            self.assertTrue(inter_path.is_file())
            val = a87.validate_interactive_xlsx(inter_path)
            self.assertTrue(val['ok'])
            self.assertTrue(val['macro_free'])
            with zipfile.ZipFile(inter_path) as zf:
                self.assertFalse(any('vbaproject' in n.lower() for n in zf.namelist()))

    def test_31_honest_render_qa_and_excel_recalc_never_fake_pass(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            res = pm.generate_pm_deliverables_package('ISP_ISMP', td, excel_recalc=False, run_render_qa=False)
            self.assertEqual(res['excel_recalc']['evaluation_mode'], 'STATIC_AST_AUDITED')
            self.assertEqual(res['excel_recalc']['status'], 'SKIPPED_NOT_REQUESTED')
            self.assertEqual(res['render_qa']['pptx_render']['status'], 'STATIC_ONLY_UNVERIFIED')
            self.assertEqual(res['render_qa']['html_3viewports']['status'], 'UNVERIFIED_NOT_RUN')
            gate = res['gate_report']
            self.assertEqual(gate['excel_evaluation_mode'], 'STATIC_AST_AUDITED')
            self.assertEqual(gate['render_qa_status']['pptx'], 'STATIC_ONLY_UNVERIFIED')


if __name__ == '__main__':
    unittest.main(verbosity=2)
