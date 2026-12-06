#!/usr/bin/env python3
"""Offline, CI-safe unit tests for `apex100_inspection_evidence.py` across all 8 formats."""
from __future__ import annotations

import json
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import fitz
import openpyxl
from docx import Document
from pptx import Presentation

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from apex57_hwp import END, FAT, FREE
import apex85_formal_doc_engine as a85
from apex_platform import symlink_or_simulated
import apex100_inspection_evidence as eng


def _make_minimal_hwp(path: Path, text: str = 'CNR-001 DR 시스템 이중화 설계 요구사항') -> Path:
    """Create a genuine valid HWP 5.0 CFB binary offline without external dependencies."""
    s = text.encode('utf-16le')
    body = struct.pack('<I', (len(s) << 20) | 67) + s
    assert len(body) <= 64
    h = bytearray(512)
    h[:8] = bytes.fromhex('d0cf11e0a1b11ae1')
    struct.pack_into('<HHHHH', h, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into('<9I', h, 40, 0, 1, 0, 0, 4096, 1, 1, END, 0)
    struct.pack_into('<109I', h, 76, 3, *([FREE] * 108))

    def entry(name: str, t: int, l: int = FREE, r: int = FREE, c: int = FREE, start: int = END, size: int = 0) -> bytearray:
        e = bytearray(128)
        n = (name + '\0').encode('utf-16le')
        e[:len(n)] = n
        struct.pack_into('<HBBIII', e, 64, len(n), t, 1, l, r, c)
        struct.pack_into('<IQ', e, 116, start, size)
        return e

    directory = (
        entry('Root Entry', 5, c=1, start=2, size=320)
        + entry('FileHeader', 2, r=2, start=0, size=256)
        + entry('BodyText', 1, c=3)
        + entry('Section0', 2, start=4, size=len(body))
    )
    mini = struct.pack('<128I', 1, 2, 3, END, END, *([FREE] * 123))
    root = bytearray(512)
    root[:17] = b'HWP Document File'
    struct.pack_into('<II', root, 32, 0x05000300, 0)
    root[256:256 + len(body)] = body
    fat = struct.pack('<128I', END, END, END, FAT, *([FREE] * 124))
    path.write_bytes(bytes(h + directory + mini + root + fat))
    return path


def _make_8_format_fixtures(root: Path) -> dict[str, Path]:
    """Generate offline fixtures for all 8 supported formats (.hwp, .hwpx, .pdf, .pptx, .docx, .xlsx, .xlsm, .txt)."""
    root.mkdir(parents=True, exist_ok=True)
    files: dict[str, Path] = {}

    # 1. .txt
    p_txt = root / 'evidence_notes.txt'
    p_txt.write_text('CNR-001 재해복구(DR) 목표복구시간 15분 이하 검증 완료\n담당자 연락처: 010-2222-3333\n', encoding='utf-8')
    files['.txt'] = p_txt

    # 2. .pdf (with PII text for derived redaction testing)
    p_pdf = root / 'dr_architecture.pdf'
    pdf_doc = fitz.open()
    page = pdf_doc.new_page()
    page.insert_text((72, 72), 'CNR-001 DR System Architecture Spec')
    page.insert_text((72, 100), 'Target RTO: 15 minutes, RPO: 5 minutes')
    page.insert_text((72, 128), 'Contact: 010-1234-5678 / RRN: 900101-1234567')
    pdf_doc.save(str(p_pdf))
    pdf_doc.close()
    files['.pdf'] = p_pdf

    # 3. .docx
    p_docx = root / 'system_design.docx'
    ddoc = Document()
    ddoc.add_heading('시스템 설계서', level=1)
    ddoc.add_paragraph('DAR-002 데이터 표준화 및 품질관리 절차를 준수한다.')
    tbl = ddoc.add_table(rows=2, cols=2)
    tbl.rows[0].cells[0].text = '요구사항 ID'
    tbl.rows[0].cells[1].text = '검증 기준'
    tbl.rows[1].cells[0].text = 'DAR-002'
    tbl.rows[1].cells[1].text = '표준 용어사전 일치율 100%'
    ddoc.save(str(p_docx))
    files['.docx'] = p_docx

    # 4. .pptx
    p_pptx = root / 'architecture_deck.pptx'
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = 'SER-003 보안 및 암호화 아키텍처'
    slide.placeholders[1].text = '전 구간 TLS 1.3 및 국정원 검증필 암호모듈 적용'
    prs.save(str(p_pptx))
    files['.pptx'] = p_pptx

    # 5. .xlsx
    p_xlsx = root / 'rtm_matrix.xlsx'
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'RTM'
    ws.append(['요구사항ID', '요구사항명', '산출물', '검증상태'])
    ws.append(['QUR-004', '성능 및 부하시험 기준', '성능시험결과서', '시험계획 수립'])
    wb.save(str(p_xlsx))
    wb.close()
    files['.xlsx'] = p_xlsx

    # 6. .xlsm (valid OOXML workbook + benign dummy xl/vbaProject.bin to verify non-execution)
    base_xlsx = root / '_base_macro.xlsx'
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = 'Checklist'
    ws2.append(['항목', '내용'])
    ws2.append(['PMR-005', '사업관리 및 품질보증 계획서 점검'])
    wb2.save(str(base_xlsx))
    wb2.close()
    p_xlsm = root / 'audit_checklist.xlsm'
    with zipfile.ZipFile(base_xlsx, 'r') as zin, zipfile.ZipFile(p_xlsm, 'w') as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr('xl/vbaProject.bin', b'DUMMY_UNEXECUTED_VBA_BYTES')
    base_xlsx.unlink()
    files['.xlsm'] = p_xlsm

    # 7. .hwpx
    p_hwpx = root / 'formal_report.hwpx'
    a85.build_hwpx_document(
        {
            'title': '공공 클라우드 전환 설계서',
            'project_type': 'SI_BUILD',
            'organization': '한국정보화진흥원',
            'sections': [
                {
                    'id': 'sec1',
                    'title': '요구사항 대응',
                    'paragraphs': ['ACR-006 클라우드 네이티브 아키텍처 전환 요구사항을 충족함.'],
                }
            ],
        },
        p_hwpx,
    )
    files['.hwpx'] = p_hwpx

    # 8. .hwp
    p_hwp = _make_minimal_hwp(root / 'legacy_plan.hwp', 'PSR-007 성과관리 지표 정의 완료')
    files['.hwp'] = p_hwp

    return files


class TestApex100InspectionEvidence(unittest.TestCase):
    def test_derive_acceptance_criteria_separates_denominators(self) -> None:
        rfp_data = {
            'project_name': '2026 공공 클라우드 DR 전환',
            'baseline_id': 'BL-2026-01',
            'requirements': [
                {
                    'id': 'CNR-001',
                    'title': 'DR 시스템 설계 일반사항',
                    'definition': '목표복구시간 15분 이하 달성',
                    'subconditions': ['이중화 구성', '자동 장애절체'],
                    'deliverables': ['아키텍처 설계서'],
                },
                {
                    'id': 'DAR-002',
                    'title': '데이터 표준화',
                    'definition': '공공데이터 표준 적용',
                    'subconditions': ['표준 용어집', '도메인 정의서', '품질 검증'],
                },
            ],
        }
        res = eng.derive_acceptance_criteria(rfp_data)
        self.assertFalse(res['ai_used'])
        self.assertEqual(res['denominators']['total_criteria'], 2)
        self.assertEqual(res['denominators']['official_requirement_count'], 2)
        self.assertEqual(res['denominators']['subcondition_count'], 5)

    def test_all_8_formats_ranking_and_capture(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixtures = _make_8_format_fixtures(root / 'docs')
            rfp_data = {
                'requirements': [
                    {'id': 'CNR-001', 'title': 'DR 시스템 Architecture Spec', 'deliverables': ['DR Architecture']},
                    {'id': 'DAR-002', 'title': '데이터 표준화 및 품질관리'},
                    {'id': 'SER-003', 'title': '보안 및 암호화 아키텍처'},
                    {'id': 'QUR-004', 'title': '성능 및 부하시험 기준'},
                    {'id': 'PMR-005', 'title': '사업관리 및 품질보증 계획서'},
                    {'id': 'ACR-006', 'title': '클라우드 네이티브 아키텍처'},
                    {'id': 'PSR-007', 'title': '성과관리 지표 정의'},
                    {'id': 'MISSING-999', 'title': '존재하지 않는 미제출 요구사항'},
                ]
            }
            criteria = eng.derive_acceptance_criteria(rfp_data)
            ranked = eng.rank_evidence(criteria, list(fixtures.values()))
            self.assertFalse(ranked['ai_used'])
            self.assertEqual(ranked['summary']['total_source_files'], 8)
            for ext in eng.SUPPORTED_INSPECTION_FORMATS:
                self.assertIn(ext, [f['format'] for f in ranked['files_indexed']])

            xlsm_meta = next(f for f in ranked['files_indexed'] if f['format'] == '.xlsm')
            self.assertTrue(xlsm_meta['macro_present'])
            self.assertFalse(xlsm_meta['macro_executed'])

            for cid in ('CNR-001', 'DAR-002', 'SER-003', 'QUR-004', 'PMR-005', 'ACR-006', 'PSR-007'):
                self.assertEqual(ranked['rankings'][cid]['status'], 'CANDIDATE_FOUND', f'{cid} should match')
                self.assertGreaterEqual(ranked['rankings'][cid]['top_score'], 0.5)
            self.assertEqual(ranked['rankings']['MISSING-999']['status'], 'NEEDS_HUMAN_REVIEW')

            # Capture all 8 formats and verify source_sha256 + capture_sha256 + derived redaction
            cap_dir = root / 'captures'
            selectors = {
                '.pdf': 1,
                '.pptx': 1,
                '.docx': 'table:0',
                '.xlsx': 'RTM',
                '.xlsm': 'Checklist',
                '.hwpx': 'section0.xml',
                '.hwp': 'BodyText/Section0',
                '.txt': 'line:1',
            }
            captures = []
            for ext, fpath in fixtures.items():
                orig_hash = eng.sha256_file(fpath)
                cap = eng.capture_original(
                    fpath,
                    selectors[ext],
                    cap_dir,
                    redact_patterns=eng.DEFAULT_PII_REDACT_PATTERNS if ext in ('.pdf', '.txt') else None,
                )
                self.assertEqual(cap['source_sha256'], orig_hash)
                self.assertEqual(eng.sha256_file(fpath), orig_hash)  # original untouched
                self.assertTrue(Path(cap['capture_path']).is_file())
                self.assertTrue(Path(cap['capture_json_path']).is_file())
                captures.append(cap)

            pdf_cap = next(c for c in captures if c['format'] == '.pdf')
            self.assertTrue(pdf_cap['redaction_applied'])
            self.assertGreaterEqual(len(pdf_cap['redaction_audit_log']), 2)
            joined_pdf_cap = '\n'.join(pdf_cap['extracted_lines'])
            self.assertNotIn('010-1234-5678', joined_pdf_cap)
            self.assertNotIn('900101-1234567', joined_pdf_cap)
            self.assertIn('[REDACTED]', joined_pdf_cap)

    def test_strict_denominators_never_collapse_missing_or_review_into_pass(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p_txt = root / 'a.txt'
            p_txt.write_text('REQ-01 승인된 증적 본문\nREQ-02 검토 대기 본문\n', encoding='utf-8')
            cap1 = eng.capture_original(p_txt, 'line:1', root / 'cap', criterion_id='REQ-01')
            cap2 = eng.capture_original(p_txt, 'line:2', root / 'cap', criterion_id='REQ-02')

            criteria = eng.derive_acceptance_criteria({
                'requirements': [
                    {
                        'id': 'REQ-01',
                        'title': '승인된 항목',
                        'human_review': {'reviewer': '이감리', 'decision': 'PASS'},
                    },
                    {'id': 'REQ-02', 'title': '미승인 캡처 항목'},
                    {'id': 'REQ-03', 'title': '증적 미제출 항목'},
                    {
                        'id': 'REQ-04',
                        'title': '해당없음 항목',
                        'human_review': {'reviewer': '이감리', 'decision': 'NOT_APPLICABLE', 'reason': '단일기관 구축으로 제외'},
                    },
                    {'id': 'REQ-05', 'title': '결함 미종결 항목'},
                ]
            })
            findings = [
                {'finding_id': 'F-01', 'criterion_id': 'REQ-05', 'status': 'VERIFIED_CLOSED', 'human_verified_closure': False},
            ]
            report = eng.link_findings(criteria, [cap1, cap2], findings=findings)
            d = report['denominators']
            self.assertEqual(d['total_criteria'], 5)
            self.assertEqual(d['pass_count'], 1)
            self.assertEqual(d['fail_count'], 1)  # unverified closure stays FAIL
            self.assertEqual(d['evaluated_count'], 2)
            self.assertEqual(d['needs_human_review_count'], 1)
            self.assertEqual(d['missing_count'], 1)
            self.assertEqual(d['not_applicable_count'], 1)
            self.assertEqual(d['stale_count'], 0)
            self.assertEqual(d['pass_rate_over_total'], 0.2)
            self.assertEqual(d['pass_rate_over_evaluated'], 0.5)

    def test_nia_f08_f10_f13_stale_and_security_negative_fixtures(self) -> None:
        """NIA-F08/F10/F13: Cost/version conflict findings block PASS, and file mutation forces STALE."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p_doc = root / 'deliverable.txt'
            p_doc.write_text('REQ-COST 구축비 10억 원 및 5년 운영비 구분 산정\n', encoding='utf-8')
            cap = eng.capture_original(p_doc, 'line:1', root / 'cap', criterion_id='REQ-COST')

            # NIA-F08 & NIA-F10 negative finding: mixing build/ops cost or 2026/2025 rate mismatch
            criteria = eng.derive_acceptance_criteria({
                'requirements': [
                    {'id': 'REQ-COST', 'title': '구축비/운영비 분리 및 2026 단가 적용', 'human_review': {'reviewer': '김검토', 'decision': 'PASS'}},
                ]
            })
            f08_f10_findings = [
                {'finding_id': 'NIA-F08', 'criterion_id': 'REQ-COST', 'status': 'OPEN', 'severity': 'HIGH', 'detail': '구축비와 5년 운영비 혼합'},
                {'finding_id': 'NIA-F10', 'criterion_id': 'REQ-COST', 'status': 'OPEN', 'severity': 'HIGH', 'detail': '2026 MD 단가와 2025 산식 혼합'},
            ]
            blocked_report = eng.link_findings(criteria, [cap], findings=f08_f10_findings)
            self.assertEqual(blocked_report['denominators']['fail_count'], 1)
            self.assertEqual(blocked_report['denominators']['pass_count'], 0)

            # Now clean report (PASS), then mutate source file -> NIA-F13 automatic STALE
            clean_report = eng.link_findings(criteria, [cap], findings=[])
            self.assertEqual(clean_report['denominators']['pass_count'], 1)

            p_doc.write_text('REQ-COST 구축비 변경된 내용\n', encoding='utf-8')
            retest_report = eng.retest(clean_report, [p_doc])
            self.assertEqual(retest_report['overall_status'], 'STALE_RETEST_REQUIRED')
            self.assertEqual(retest_report['denominators']['stale_count'], 1)
            self.assertEqual(retest_report['denominators']['pass_count'], 0)
            self.assertEqual(retest_report['judgments'][0]['previous_status'], 'PASS')
            self.assertEqual(retest_report['judgments'][0]['status'], 'STALE')

    def test_security_rejects_symlink_and_zip_slip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            real = root / 'real.txt'
            real.write_text('safe content', encoding='utf-8')
            link = root / 'link.txt'
            with symlink_or_simulated(link, real):
                with self.assertRaises(ValueError):
                    eng.extract_document_units(link)

            bad_zip = root / 'evil.docx'
            with zipfile.ZipFile(bad_zip, 'w') as zf:
                zf.writestr('../../evil.txt', 'zip slip')
            with self.assertRaises(ValueError):
                eng.extract_document_units(bad_zip)


if __name__ == '__main__':
    unittest.main()
