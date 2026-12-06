#!/usr/bin/env python3
"""Offline, CI-safe unit tests for `apex99_official_form_engine.py` & `nia-official-forms-registry.json`."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
import openpyxl

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from apex56_integrity import DOTS
from apex58_hancom import extract_hwpx
from apex_platform import symlink_or_simulated
import apex99_official_form_engine as eng


class TestApex99OfficialFormEngine(unittest.TestCase):
    def test_registry_has_28_forms_and_52_attachments(self) -> None:
        reg = eng.load_forms_registry()
        self.assertEqual(reg['counts']['total_forms'], 28)
        self.assertEqual(reg['counts']['total_attachments'], 52)
        self.assertEqual(len(reg['forms']), 28)
        self.assertEqual(len(reg['attachments']), 52)
        self.assertEqual(reg['source_document']['source_id'], 'LOC-02')
        form_ids = [f['form_id'] for f in reg['forms']]
        self.assertEqual(form_ids, [f'FORM-2018-{i:02d}' for i in range(1, 29)])
        for f in reg['forms']:
            self.assertGreater(f['source_ref']['physical_page_start'], 60)
            self.assertGreater(f['source_ref']['printed_page_start'], 60)
            self.assertEqual(
                f['current_binding_status'],
                'HISTORICAL_SEED_2018_NON_BINDING_UNTIL_CURRENT_VERIFIED',
            )

    def test_list_official_forms_and_filtering(self) -> None:
        all_forms = eng.list_official_forms()
        self.assertEqual(len(all_forms), 28)
        self.assertEqual(sum(f['attachment_count'] for f in all_forms), 52)

        payment_forms = eng.list_official_forms(category='PAYMENT')
        self.assertEqual([f['form_id'] for f in payment_forms], ['FORM-2018-09', 'FORM-2018-10', 'FORM-2018-11'])

        proc_d05 = eng.list_official_forms(category='PM.D05')
        self.assertEqual(len(proc_d05), 4)

    def test_provenance_modes_and_import(self) -> None:
        for mode in eng.PROVENANCE_MODES:
            imp = eng.import_form('FORM-2018-12', mode=mode)
            self.assertEqual(imp['provenance_mode'], mode)
            self.assertFalse(imp['official_binary_attached'])
        with self.assertRaises(ValueError):
            eng.import_form('FORM-2018-12', mode='INVALID_MODE')

    def test_compile_field_schema(self) -> None:
        schema = eng.compile_field_schema('FORM-2018-09')
        self.assertEqual(schema['form_id'], 'FORM-2018-09')
        fids = {f['field_id'] for f in schema['fields']}
        self.assertIn('account_number', fids)
        acct_field = next(f for f in schema['fields'] if f['field_id'] == 'account_number')
        self.assertTrue(acct_field['pii_mask_required'])
        self.assertEqual(acct_field['default_value'], eng.UNCONFIRMED_VALUE_TAG)

    def test_render_form_docx_hwpx_xlsx_and_pii_masking(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / 'rendered'
            payload = {
                'contract_number': 'CNT-2026-001',
                'contract_period': '2026-03-01 ~ 2026-12-31',
                'project_name': '공공 클라우드 전환 구축사업',
                'contract_amount_krw': '500,000,000',
                'prior_paid_krw': '150,000,000',
                'progress_claim_krw': '200,000,000',
                'remaining_krw': '150,000,000',
                'bank_name': '국민은행',
                'account_number': '123-456-7890123',
                'contact_phone': '010-1234-5678',
                'manager_email': 'pm@vendor-example.kr',
                'resident_id': '900101-1234567',
                'line_items': [
                    {'구분': '주사업자', '지분율': 70, '신청금액': 140000000},
                    {'구분': '공동수급체', '지분율': 30, '신청금액': 60000000},
                ],
            }
            res = eng.render_form('FORM-2018-10', payload, out_dir, formats=('docx', 'hwpx', 'xlsx'), mode='OFFICIAL_NATIVE')
            self.assertEqual(res['document_status'], 'DRAFT')
            self.assertTrue(res['pii_masking_applied'])
            pii_types = {a['pii_type'] for a in res['pii_audit']}
            self.assertEqual(pii_types, {'ACCOUNT', 'PHONE', 'EMAIL', 'RRN'})

            # Ensure raw PII never leaks into any output file
            raw_secrets = ('123-456-7890123', '010-1234-5678', 'pm@vendor-example.kr', '900101-1234567')

            docx_path = Path(res['outputs']['docx']['path'])
            self.assertTrue(docx_path.is_file())
            self.assertTrue(res['outputs']['docx']['verification']['passed'])
            doc = Document(str(docx_path))
            docx_text = '\n'.join(
                [p.text for p in doc.paragraphs]
                + [c.text for t in doc.tables for r in t.rows for c in r.cells]
            )
            for s in raw_secrets:
                self.assertNotIn(s, docx_text)
            self.assertIn(eng.HUMAN_APPROVAL_PLACEHOLDER, docx_text)
            self.assertFalse(any(dot in docx_text for dot in DOTS))

            hwpx_path = Path(res['outputs']['hwpx']['path'])
            self.assertTrue(hwpx_path.is_file())
            self.assertTrue(res['outputs']['hwpx']['verification']['passed'])
            hwpx_units = extract_hwpx(str(hwpx_path))
            hwpx_text = '\n'.join(u.get('text', '') for u in hwpx_units)
            for s in raw_secrets:
                self.assertNotIn(s, hwpx_text)
            self.assertIn(eng.HUMAN_APPROVAL_PLACEHOLDER, hwpx_text)

            xlsx_path = Path(res['outputs']['xlsx']['path'])
            self.assertTrue(xlsx_path.is_file())
            wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
            try:
                self.assertIn('Form_Summary', wb.sheetnames)
                self.assertIn('Form_Data', wb.sheetnames)
                self.assertIn('Line_Items', wb.sheetnames)
                ws_items = wb['Line_Items']
                self.assertEqual(ws_items['C4'].value, '=SUM(C2:C3)')
                xlsx_text = '\n'.join(
                    str(v) for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for v in row if v is not None
                )
                for s in raw_secrets:
                    self.assertNotIn(s, xlsx_text)
            finally:
                wb.close()

    def test_nia_f09_signature_forgery_guard_and_unconfirmed_values(self) -> None:
        """NIA-F09: Reject forged approval/signature/seal and mask injected PII, forcing DRAFT."""
        with tempfile.TemporaryDirectory() as tmp:
            forged_payload = {
                'project_name': '테스트 전자정부 구축사업',
                'approval_status': 'APPROVED',
                'signature': '대표이사 홍길동 (인)',
                'seal_image': 'fake_seal.png',
                'contact_phone': '010-9876-5432',
                # Omit required contract_number & lead_org to test [확인 필요]
            }
            res = eng.render_form('FORM-2018-12', forged_payload, tmp, formats=('docx', 'hwpx', 'xlsx'), mode='RECONSTRUCTED_REFERENCE')
            self.assertTrue(res['signature_guard']['rejected'])
            self.assertEqual(res['document_status'], 'DRAFT')
            self.assertEqual(res['status'], 'GUARDED_DRAFT_RENDERED')
            self.assertIn('contract_number', res['unconfirmed_fields'])
            self.assertIn(eng.HUMAN_APPROVAL_PLACEHOLDER, res['signature_guard']['signature_display'])

            docx_doc = Document(res['outputs']['docx']['path'])
            text = '\n'.join(
                [p.text for p in docx_doc.paragraphs]
                + [c.text for t in docx_doc.tables for r in t.rows for c in r.cells]
            )
            self.assertIn(eng.HUMAN_APPROVAL_PLACEHOLDER, text)
            self.assertIn(eng.UNCONFIRMED_VALUE_TAG, text)
            self.assertNotIn('010-9876-5432', text)
            self.assertNotIn('APPROVED_BY_HUMAN', text)

            with self.assertRaises(eng.SignatureForgeryError):
                eng.render_form(
                    'FORM-2018-12',
                    forged_payload,
                    tmp,
                    formats=('docx',),
                    strict_signature_forgery_raise=True,
                )

    def test_verified_human_approval_record_allows_approved_status(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            payload = {
                'project_name': '전자정부 준공 검증사업',
                'contract_number': 'CNT-2026-099',
                'contract_period': '2026-01-01 ~ 2026-12-01',
                'contract_amount_krw': '100,000,000',
                'inspection_date': '2026-12-01',
                'inspection_result': '합격',
                'human_approval_record': {
                    'verified_by_human': True,
                    'approved_by': '김담당',
                    'verifier_role': '발주기관 검사공무원',
                    'approved_at': '2026-12-06T15:00:00+09:00',
                    'approval_evidence_id': 'APPR-2026-0042',
                },
            }
            res = eng.render_form('FORM-2018-22', payload, tmp, formats=('docx',))
            self.assertFalse(res['signature_guard']['rejected'])
            self.assertEqual(res['document_status'], 'APPROVED_BY_HUMAN')
            self.assertEqual(res['status'], 'APPROVED_FORM_RENDERED')

    def test_customer_locked_prohibits_protected_zone_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(eng.LockedZoneViolationError):
                eng.render_form(
                    'FORM-2018-07',
                    {'form_title': '임의 변경된 서식 제목', 'project_name': '사업A'},
                    tmp,
                    formats=('docx',),
                    mode='CUSTOMER_LOCKED',
                )

    def test_compare_protected_layout_and_external_import(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)
            r1 = eng.render_form('FORM-2018-15', {'project_name': '테스트 사업'}, out / 'a', formats=('docx', 'hwpx', 'xlsx'))
            docx_a = Path(r1['outputs']['docx']['path'])
            imp = eng.import_form(docx_a, mode='CUSTOMER_LOCKED')
            self.assertEqual(imp['format'], '.docx')
            self.assertGreaterEqual(imp['layout_signature']['table_count'], 2)

            cmp_same = eng.compare_protected_layout(docx_a, docx_a)
            self.assertEqual(cmp_same['status'], 'LAYOUT_PRESERVED')
            self.assertEqual(cmp_same['fidelity_score'], 1.0)
            self.assertTrue(cmp_same['pii_leak_check']['clean'])

            # Create drifted DOCX with leaked PII and extra table
            drifted = out / 'drifted.docx'
            d = Document(str(docx_a))
            d.add_paragraph('유출 테스트 900101-1234567')
            d.add_table(rows=1, cols=2)
            d.save(str(drifted))
            cmp_bad = eng.compare_protected_layout(docx_a, drifted)
            self.assertEqual(cmp_bad['status'], 'BLOCKED')
            self.assertFalse(cmp_bad['pii_leak_check']['clean'])

    def test_symlink_rejected_on_import_and_compare(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            t = Path(tmp)
            real = t / 'real.docx'
            Document().save(str(real))
            link = t / 'link.docx'
            with symlink_or_simulated(link, real):
                with self.assertRaises(ValueError):
                    eng.import_form(link)
                with self.assertRaises(ValueError):
                    eng.compare_protected_layout(link, real)


if __name__ == '__main__':
    unittest.main()
