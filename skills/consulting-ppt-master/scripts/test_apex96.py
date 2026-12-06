"""Offline, CI-safe unit & negative-fixture tests for apex96_public_standard_kb (NI01-NI11, NIA-F01..F06)."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import fitz
import openpyxl

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from apex56_integrity import DOTS
import apex96_public_standard_kb as a96


def _collect_strings(obj) -> list[str]:
    out: list[str] = []
    if isinstance(obj, str):
        out.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            out.extend(_collect_strings(v))
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            out.extend(_collect_strings(v))
    return out


class TestApex96PublicStandardKb(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_discover_boards_offline_catalog_and_cache(self) -> None:
        """Offline discover_boards must make zero network calls and load cached snapshots cleanly."""
        res = a96.discover_boards(live=False)
        self.assertFalse(res['live'])
        self.assertEqual([b['board_id'] for b in res['boards']], ['99852', '99860'])
        self.assertEqual(res['boards'][0]['source_mode'], 'OFFLINE_CATALOG_ONLY')

        cache_dir = self.root / 'cache'
        bdir = cache_dir / 'boards'
        bdir.mkdir(parents=True, exist_ok=True)
        (bdir / 'board_99852.json').write_text(
            json.dumps({'declared_total_count': 235, 'total_pages': 24, 'status': 'ACQUIRED'}),
            encoding='utf-8',
        )
        res2 = a96.discover_boards(['99852'], live=False, cache_dir=cache_dir)
        self.assertEqual(res2['boards'][0]['source_mode'], 'CACHED_SNAPSHOT')
        self.assertEqual(res2['boards'][0]['declared_total_count'], 235)
        self.assertEqual(res2['boards'][0]['total_pages'], 24)

    def test_02_nia_f01_partial_board_sync_is_blocked_with_exact_coverage(self) -> None:
        """NIA-F01: 10 posts out of 235 declared must fail NI01 with BLOCKED and exact coverage ratio."""
        cache_dir = self.root / 'cache'
        sdir = cache_dir / 'snapshots'
        sdir.mkdir(parents=True, exist_ok=True)
        posts_10 = [
            {
                'board_id': '99852',
                'bc_idx': str(29990 - i),
                'unique_key': f'99852:{29990 - i}',
                'page_index': 1,
                'title': f'표준 가이드 {i}',
            }
            for i in range(10)
        ]
        (sdir / 'board_99852_latest.json').write_text(
            json.dumps({
                'snapshot_id': 'snap-partial',
                'declared_total_count': 235,
                'total_pages': 24,
                'posts': posts_10,
                'failures': [],
            }),
            encoding='utf-8',
        )
        sync_partial = a96.sync_posts('99852', live=False, cache_dir=cache_dir)
        recon = sync_partial['reconciliation']
        self.assertEqual(recon['status'], 'BLOCKED')
        self.assertFalse(recon['ni01_passed'])
        self.assertEqual(recon['declared_total_count'], 235)
        self.assertEqual(recon['collected_unique_count'], 10)
        self.assertAlmostEqual(recon['coverage_ratio'], round(10 / 235, 6), places=6)

        # Complete 235-post snapshot across 24 pages must pass NI01
        posts_235 = [
            {
                'board_id': '99852',
                'bc_idx': str(30000 - i),
                'unique_key': f'99852:{30000 - i}',
                'page_index': (i // 10) + 1,
                'title': f'공식 자료 {i}',
            }
            for i in range(235)
        ]
        (sdir / 'board_99852_latest.json').write_text(
            json.dumps({
                'snapshot_id': 'snap-full',
                'declared_total_count': 235,
                'total_pages': 24,
                'posts': posts_235,
                'failures': [],
            }),
            encoding='utf-8',
        )
        sync_full = a96.sync_posts('99852', live=False, cache_dir=cache_dir)
        self.assertEqual(sync_full['reconciliation']['status'], 'COMPLETE')
        self.assertTrue(sync_full['reconciliation']['ni01_passed'])
        self.assertEqual(sync_full['reconciliation']['coverage_ratio'], 1.0)

    def test_03_nia_f02_html_error_page_quarantined_and_blocked(self) -> None:
        """NIA-F02: HTML error payload masquerading as XLSX/PDF must be quarantined and blocked."""
        cache_dir = self.root / 'cache'
        fake_xlsx = self.root / 'bad_download.xlsx'
        fake_xlsx.write_text('<!DOCTYPE html><html><title>404 Error</title><body>Not Found</body></html>', encoding='utf-8')

        ing = a96.ingest_attachment(
            fake_xlsx,
            metadata={'source_id': 'AUD-FAKE', 'filename': '감리대가_산정_계산기.xlsx', 'expected_ext': '.xlsx'},
            cache_dir=cache_dir,
        )
        self.assertEqual(ing['status'], 'BLOCKED_SOURCE_ACCESS')
        self.assertFalse(ing['attachment_acquired'])
        self.assertTrue(ing['quarantined'])
        self.assertEqual(ing['error'], 'MIME_MAGIC_MISMATCH_HTML_ERROR_PAGE')
        self.assertTrue(Path(ing['quarantine_path']).is_file())

        # Also test mocked HTTP response returning HTML with text/html Content-Type
        class FakeResp:
            status_code = 200
            url = 'https://www.nia.or.kr/common/board/Download.do?bcIdx=999&cbIdx=99860&fileNo=1'
            history = []
            headers = {'Content-Type': 'text/html; charset=utf-8'}
            content = b'<html><body>Error Page</body></html>'

        with patch('requests.Session.get', return_value=FakeResp()):
            ing_http = a96.ingest_attachment(
                'https://www.nia.or.kr/common/board/Download.do?bcIdx=999&cbIdx=99860&fileNo=1',
                metadata={'source_id': 'AUD-HTTP-ERR', 'expected_ext': '.xlsx', 'min_delay': 0.0},
                cache_dir=cache_dir,
            )
        self.assertEqual(ing_http['status'], 'BLOCKED_SOURCE_ACCESS')
        self.assertTrue(ing_http['quarantined'])

    def test_04_nia_f03_hash_change_preserves_old_revision_and_creates_edge(self) -> None:
        """NIA-F03: Changed file hash on same source/URL creates a new revision and preserves prior revision."""
        cache_dir = self.root / 'cache'
        url = 'https://www.nia.or.kr/common/board/Download.do?bcIdx=25125&cbIdx=99860&fileNo=1'

        wb1 = openpyxl.Workbook()
        wb1.active['A1'] = 'ver 2.1'
        p1 = self.root / 'calc_v1.xlsx'
        wb1.save(p1)

        wb2 = openpyxl.Workbook()
        wb2.active['A1'] = 'ver 2.2 정정'
        p2 = self.root / 'calc_v2.xlsx'
        wb2.save(p2)

        r1 = a96.ingest_attachment(
            p1,
            metadata={
                'source_id': 'AUD-CALC-2023',
                'canonical_url': url,
                'title': '2023 감리대가 산정 계산기',
                'publication_date': '2023-01-02',
            },
            cache_dir=cache_dir,
        )
        r2 = a96.ingest_attachment(
            p2,
            metadata={
                'source_id': 'AUD-CALC-2023',
                'canonical_url': url,
                'title': '2023 감리대가 산정 계산기 정정',
                'publication_date': '2023-01-11',
            },
            cache_dir=cache_dir,
        )
        self.assertNotEqual(r1['sha256'], r2['sha256'])
        self.assertNotEqual(r1['revision_id'], r2['revision_id'])
        self.assertTrue(Path(r1['stored_path']).is_file())
        self.assertTrue(Path(r2['stored_path']).is_file())
        self.assertEqual(len(r2['version_edges']), 1)
        self.assertEqual(r2['version_edges'][0]['relation'], 'CORRECTS')
        self.assertEqual(r2['version_edges'][0]['to_revision'], r1['revision_id'])

        reg = a96.build_source_registry([r1, r2])
        self.assertTrue(reg['valid'])
        resolved = a96.resolve_revision('AUD-CALC-2023', as_of_date='2023-02-01', registry=reg)
        self.assertEqual(resolved['status'], 'RESOLVED')
        self.assertEqual(resolved['active_revision']['revision_id'], r2['revision_id'])
        self.assertEqual(len(resolved['superseded_revisions']), 1)

    def test_05_nia_f04_and_f05_conflict_draft_and_historical_blocking(self) -> None:
        """NIA-F04/F05: Block 2022 guide vs 2024 notice conflicts, legislative drafts, and historical 2018/2021 rules."""
        records = [
            {
                'source_id': 'LAW-02',
                'revision_id': 'REV-2024-53',
                'title': '정보시스템 감리기준 (행정안전부고시 제2024-53호)',
                'authority_class': 'ADMIN_RULE',
                'applicable_domains': ['AUDIT'],
                'effective_from': '2024-06-27',
                'status': 'VERIFIED',
                'lifecycle': {
                    'listed': False, 'post_opened': True, 'attachment_acquired': True,
                    'full_pages_parsed': True, 'review_approved': True, 'currency_verified': True,
                },
            },
            {
                'source_id': 'AUD-09',
                'revision_id': 'REV-2022-GUIDE',
                'title': '2022 정보시스템 감리 발주관리 및 수행 가이드',
                'authority_class': 'OFFICIAL_GUIDE',
                'applicable_domains': ['AUDIT'],
                'effective_from': '2022-04-11',
                'aligned_with_notice': False,
                'status': 'VERIFIED',
                'lifecycle': {
                    'listed': True, 'post_opened': True, 'attachment_acquired': True,
                    'full_pages_parsed': True, 'review_approved': True, 'currency_verified': True,
                },
            },
            {
                'source_id': 'REG-05',
                'revision_id': 'REV-DRAFT-2026',
                'title': '월드프렌즈코리아 IT봉사단 파견사업 관리지침 개정(안) 입안예고',
                'authority_class': 'LEGISLATIVE_DRAFT',
                'applicable_domains': ['AUDIT', 'SI_BUILD'],
                'effective_from': '2026-02-11',
                'status': 'DRAFT_NOT_ENFORCED',
                'lifecycle': {
                    'listed': True, 'post_opened': True, 'attachment_acquired': True,
                    'full_pages_parsed': False, 'review_approved': False, 'currency_verified': False,
                },
            },
            {
                'source_id': 'LOC-02',
                'revision_id': 'REV-2018-12',
                'title': '전자정부지원사업 사업관리방안(2018.12)',
                'authority_class': 'HISTORICAL_GUIDELINE',
                'applicable_domains': ['AUDIT', 'SI_BUILD'],
                'effective_from': '2018-12-01',
                'status': 'HISTORICAL_REFERENCE',
                'lifecycle': {
                    'listed': False, 'post_opened': False, 'attachment_acquired': True,
                    'full_pages_parsed': True, 'review_approved': False, 'currency_verified': False,
                },
            },
        ]
        reg = a96.build_source_registry(records)
        self.assertTrue(reg['valid'])

        app = a96.evaluate_applicability(
            {'org_type': 'CENTRAL_GOV', 'project_type': 'AUDIT', 'contract_as_of': '2026-12-01'},
            registry=reg,
        )
        self.assertEqual(app['verdict_status'], 'BLOCKED_CONFLICT_PENDING_REVIEW')
        self.assertTrue(any(c['decision'] == 'CONFLICT_PENDING_REVIEW' for c in app['conflicts']))
        self.assertTrue(any(d['source_id'] == 'REG-05' and d['decision'] == 'NOT_EFFECTIVE' for d in app['excluded_drafts']))
        self.assertTrue(any(h['source_id'] == 'LOC-02' and h['decision'] == 'HISTORICAL_REFERENCE_ONLY' for h in app['excluded_historical']))
        self.assertFalse(any(a['source_id'] in ('REG-05', 'LOC-02') for a in app['applicable_standards']))

        # Private sector must not auto-enforce NIA standards
        priv = a96.evaluate_applicability({'org_type': 'PRIVATE', 'project_type': 'SI_BUILD'}, registry=reg)
        self.assertEqual(priv['verdict_status'], 'NOT_APPLICABLE_PRIVATE_SECTOR')
        self.assertEqual(priv['applicable_standards'], [])

    def test_06_nia_f06_garbled_pdf_detection_png_render_and_page_reconciliation(self) -> None:
        """NIA-F06: Detect garbled PDF pages, render PNGs, reconcile trailing blank page, and block auto-approval."""
        pdf_path = self.root / 'garbled_sample.pdf'
        doc = fitz.open()
        p1 = doc.new_page()
        p1.insert_text((72, 72), 'Normal Cover Page 1')
        p2 = doc.new_page()
        p2.insert_text((72, 72), '\x02\x03\x04\x05\x06\x07\x08\x0b\x0b\x0b \ue001\ue002\ue003\ue004\ue005')
        doc.new_page()  # trailing blank page 3 -> content 2 vs physical 3
        doc.save(pdf_path)
        doc.close()

        rec = a96.recover_garbled_pdf_pages(pdf_path, out_dir=self.root / 'renders', dpi=120, ocr_enabled=False)
        self.assertEqual(rec['physical_pages'], 3)
        self.assertIn(2, rec['garbled_pages'])
        self.assertEqual(rec['rendered_page_count'], 1)
        self.assertTrue(Path(rec['pages'][1]['png_path']).is_file())
        self.assertTrue(rec['page_reconciliation']['trailing_blank_page'])
        self.assertEqual(rec['page_reconciliation']['effective_last_content_page'], 2)
        self.assertFalse(rec['review_approved'])
        self.assertEqual(rec['status'], 'REVIEW_ONLY')

        # index_spans must refuse full_pages_parsed/review_approved when garbled page exists
        doc_rec = {
            'source_id': 'LOC-SYNTH',
            'revision_id': 'REV-1',
            'status': 'ACQUIRED',
            'lifecycle': {
                'listed': False, 'post_opened': False, 'attachment_acquired': True,
                'full_pages_parsed': False, 'review_approved': False, 'currency_verified': False,
            },
        }
        indexed = a96.index_spans(doc_rec, [{'physical_page': 2, 'text': '\ue001\ue002\ue003\ue004\ue005', 'garbled': True}])
        self.assertEqual(indexed['status'], 'REVIEW_ONLY')
        self.assertFalse(indexed['lifecycle']['review_approved'])
        self.assertEqual(indexed['spans'][0]['review_status'], 'REVIEW_REQUIRED')

    def test_07_security_zip_slip_xxe_url_and_hwpml_local_verification(self) -> None:
        """NI05 + verify_local_standards: block zip-slip, XXE, non-allowlist URLs; parse safe HWPML 2.1."""
        # Zip-slip archive blocked
        bad_zip = self.root / 'zipslip.xlsx'
        with zipfile.ZipFile(bad_zip, 'w') as zf:
            zf.writestr('../../evil.txt', 'pwned')
        ing_zip = a96.ingest_attachment(bad_zip, metadata={'source_id': 'BAD-ZIP'}, cache_dir=self.root / 'cache')
        self.assertEqual(ing_zip['status'], 'BLOCKED_SOURCE_ACCESS')

        # Non-allowlisted URL blocked
        ing_url = a96.ingest_attachment('https://evil.example.com/payload.pdf', metadata={'source_id': 'BAD-URL'})
        self.assertEqual(ing_url['status'], 'BLOCKED_SOURCE_ACCESS')

        # XXE XML blocked
        bad_xml = self.root / 'xxe.xml'
        bad_xml.write_text('<?xml version="1.0"?><!DOCTYPE foo SYSTEM "http://evil.example.com/a.dtd"><foo/>', encoding='utf-8')
        ing_xxe = a96.ingest_attachment(bad_xml, metadata={'source_id': 'BAD-XXE'})
        self.assertEqual(ing_xxe['status'], 'BLOCKED_SOURCE_ACCESS')

        # Safe HWPML 2.1 + clean PDF verified via verify_local_standards
        safe_hwpml = self.root / 'sample_2021.hwp'
        safe_hwpml.write_text(
            '<?xml version="1.0" encoding="utf-8"?>\n'
            '<!DOCTYPE HWPML [\n\t<!ENTITY nbsp "&#160;">\n]>\n'
            '<HWPML Version="2.1"><HEAD SecCnt="1"><TITLE>전자정부지원사업 관리지침</TITLE></HEAD>'
            '<BODY><SECTION><P><TEXT><CHAR>제1조(목적)&nbsp;테스트</CHAR></TEXT></P></SECTION></BODY></HWPML>',
            encoding='utf-8',
        )
        clean_pdf = self.root / 'clean.pdf'
        d = fitz.open()
        p = d.new_page()
        p.insert_text((72, 72), '제1조 목적 표준 가이드')
        d.save(clean_pdf)
        d.close()

        ver = a96.verify_local_standards({'SYNTH-PDF': clean_pdf, 'SYNTH-HWPML': safe_hwpml})
        self.assertTrue(ver['all_files_accessible'])
        self.assertEqual(ver['documents']['SYNTH-PDF']['status'], 'PARSED')
        self.assertEqual(ver['documents']['SYNTH-HWPML']['format'], 'HWPML_2.1')
        self.assertEqual(ver['documents']['SYNTH-HWPML']['status'], 'PARSED')

    def test_08_strict_lifecycle_validation_and_zero_middle_dots(self) -> None:
        """Reject invalid lifecycle transitions and ensure zero decorative middle dots in generated prose."""
        bad_rec = {
            'source_id': 'BAD-LC',
            'status': 'VERIFIED',
            'authority_class': 'OFFICIAL_GUIDE',
            'lifecycle': {
                'listed': True, 'post_opened': True, 'attachment_acquired': True,
                'full_pages_parsed': True, 'review_approved': False, 'currency_verified': False,
            },
        }
        reg = a96.build_source_registry([bad_rec])
        self.assertFalse(reg['valid'])
        self.assertEqual(len(reg['validation_errors']), 1)

        # Draft cannot be VERIFIED
        bad_draft = {
            'source_id': 'BAD-DRAFT',
            'status': 'VERIFIED',
            'authority_class': 'LEGISLATIVE_DRAFT',
            'lifecycle': {
                'listed': True, 'post_opened': True, 'attachment_acquired': True,
                'full_pages_parsed': True, 'review_approved': True, 'currency_verified': True,
            },
        }
        reg2 = a96.build_source_registry([bad_draft])
        self.assertFalse(reg2['valid'])

        # Zero middle dots in generated rationale / reconciliation notes
        for s in _collect_strings(reg) + _collect_strings(a96.evaluate_applicability({'org_type': 'PRIVATE'}, reg)):
            for dot in DOTS:
                self.assertNotIn(dot, s)

    def test_09_tracked_nia_standards_registry_integrity_and_no_private_paths(self) -> None:
        """Tracked nia-standards-registry.json must validate cleanly with zero private G: paths or leaks."""
        reg_path = HERE.parent / 'references' / 'nia-standards-registry.json'
        self.assertTrue(reg_path.is_file())
        raw_text = reg_path.read_text(encoding='utf-8')
        self.assertNotIn('내 드라이브', raw_text)
        self.assertNotIn('g:/', raw_text.lower())
        self.assertNotIn('g:\\', raw_text.lower())

        data = json.loads(raw_text)
        built = a96.build_source_registry(data['records'])
        self.assertTrue(built['valid'], built['validation_errors'])
        self.assertGreaterEqual(built['record_count'], 70)

        by_id = {r['source_id']: r for r in data['records']}
        self.assertIn('AUD-01', by_id)
        self.assertIn('LAW-01', by_id)
        self.assertIn('LOC-03', by_id)
        self.assertEqual(by_id['LOC-03']['physical_pages'], 222)
        self.assertEqual(by_id['LOC-03']['effective_last_content_page'], 221)
        self.assertEqual(by_id['LOC-03']['status'], 'REVIEW_ONLY')
        self.assertEqual(by_id['LOC-02']['status'], 'HISTORICAL_REFERENCE')
        for dot in DOTS:
            self.assertNotIn(dot, data.get('local_page_reconciliation_note', ''))

    def test_10_verify_local_standards_missing_and_mismatched_blocked(self) -> None:
        """Missing files or magic-mismatched local files must report BLOCKED_SOURCE_ACCESS."""
        bad_pdf = self.root / 'not_really.pdf'
        bad_pdf.write_text('plain text disguised as pdf', encoding='utf-8')
        res = a96.verify_local_standards({
            'MISSING': self.root / 'does_not_exist.pdf',
            'MISMATCH': bad_pdf,
        })
        self.assertFalse(res['all_files_accessible'])
        self.assertEqual(res['documents']['MISSING']['status'], 'BLOCKED_SOURCE_ACCESS')
        self.assertEqual(res['documents']['MISMATCH']['status'], 'BLOCKED_SOURCE_ACCESS')

    def test_11_resolve_revision_as_of_date_and_conditional_review(self) -> None:
        """resolve_revision respects as_of_date and evaluate_applicability flags unverified currency."""
        reg = {
            'records': [
                {
                    'source_id': 'AUD-FEE',
                    'family_id': 'AUD-FEE',
                    'revision_id': 'REV-2025',
                    'title': '감리대가 2025',
                    'authority_class': 'OFFICIAL_CALCULATOR',
                    'applicable_domains': ['AUDIT'],
                    'effective_from': '2025-01-06',
                    'status': 'VERIFIED',
                    'lifecycle': {
                        'listed': True, 'post_opened': True, 'attachment_acquired': True,
                        'full_pages_parsed': True, 'review_approved': True, 'currency_verified': True,
                    },
                },
                {
                    'source_id': 'AUD-FEE',
                    'family_id': 'AUD-FEE',
                    'revision_id': 'REV-2026',
                    'title': '감리대가 2026',
                    'authority_class': 'OFFICIAL_CALCULATOR',
                    'applicable_domains': ['AUDIT'],
                    'effective_from': '2026-01-05',
                    'status': 'ACQUIRED',
                    'lifecycle': {
                        'listed': True, 'post_opened': True, 'attachment_acquired': True,
                        'full_pages_parsed': True, 'review_approved': False, 'currency_verified': False,
                    },
                    'version_edges': [
                        {'from_revision': 'REV-2026', 'to_revision': 'REV-2025', 'relation': 'SUPERSEDES'}
                    ],
                },
            ],
            'version_graph': {'edges': []},
        }
        r_2025 = a96.resolve_revision('AUD-FEE', as_of_date='2025-06-01', registry=reg)
        self.assertEqual(r_2025['active_revision']['revision_id'], 'REV-2025')
        r_2026 = a96.resolve_revision('AUD-FEE', as_of_date='2026-06-01', registry=reg)
        self.assertEqual(r_2026['active_revision']['revision_id'], 'REV-2026')

        app = a96.evaluate_applicability(
            {'org_type': 'CENTRAL_GOV', 'project_type': 'AUDIT', 'contract_as_of': '2026-06-01'},
            registry={'records': [reg['records'][1]]},
        )
        self.assertEqual(app['verdict_status'], 'CONDITIONAL_REVIEW_REQUIRED')
        self.assertEqual(len(app['conditional_review_required']), 1)


if __name__ == '__main__':
    unittest.main()
