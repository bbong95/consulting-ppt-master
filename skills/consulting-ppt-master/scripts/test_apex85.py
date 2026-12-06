"""Offline deterministic unit tests for `apex85_formal_doc_engine.py`."""
from __future__ import annotations

from contextlib import redirect_stdout
import io
import json
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx import Document

from apex56_integrity import DOTS
from apex58_hancom import extract as hancom_extract
import apex85_formal_doc_engine as eng


def _sample_doc_spec() -> dict:
    return {
        'title': '차세대 공공 클라우드 재해복구 ISP 결과보고서',
        'subtitle': '목표복구시간(RTO) 15분 이하 무중단 전환 전략 및 이행계획',
        'project_type': 'ISP_ISMP',
        'organization': '한국디지털정부추진원',
        'author': '컨설팅 PMO',
        'date': '2026-12-06',
        'version': 'v1.0',
        'document_id': 'DOC-DR-2026-001',
        'confidentiality': '대외비',
        'summary': '본 문서는 핵심 업무시스템 120억원 규모 클라우드 DR 전환 방안을 정의한다.',
        'numeric_anchors': ['120억원', '15분'],
        'revision_history': [
            {'version': 'v0.1', 'date': '2026-12-01', 'author': '수행 PMO', 'summary': '초안 작성'},
            {'version': 'v1.0', 'date': '2026-12-06', 'author': '컨설팅 PMO', 'summary': '최종 검수본 발행'},
        ],
        'sections': [
            {
                'id': 'sec-overview',
                'level': 1,
                'title': '사업 개요 및 목표 지표',
                'numeric_anchors': ['15분'],
                'paragraphs': [
                    '본 사업은 3개 핵심 행정서비스의 목표복구시간(RTO) 15분 이하 달성을 목표로 한다.',
                    '현황 분석 및 목표 모델 설계는 전자정부 표준 프레임워크 지침을 준수한다.',
                ],
                'bullets': [
                    '대상 서비스: 민원포털, 전자결재, 통합데이터허브',
                    '이중화 방식: Active-Active 다중 리전 구성',
                ],
                'tables': [
                    {
                        'caption': '표 1. 핵심 성능 목표(SLA) 비교',
                        'headers': ['지표', '현행(As-Is)', '목표(To-Be)', '검증 수단'],
                        'rows': [
                            ['RTO (목표복구시간)', '4시간', '15분 이하', '모의훈련 실측'],
                            ['RPO (목표복구시점)', '24시간', '5분 이하', '복제 지연 로그'],
                        ],
                        'col_widths': [25, 20, 20, 35],
                    }
                ],
                'callouts': [
                    {
                        'kind': 'confirm',
                        'title': '확인 필요 사항',
                        'text': '[제안사 확인 필요] 전용회선 대역폭 증설 월 과금 단가 확인 필요',
                    }
                ],
                'subsections': [
                    {
                        'id': 'sec-scope',
                        'title': '구축 범위 상세',
                        'paragraphs': ['표준 API 게이트웨이 및 무중단 데이터베이스 동기화를 포함한다.'],
                        'subsections': [
                            {
                                'id': 'sec-scope-detail',
                                'title': '보안 및 접근통제 기준',
                                'paragraphs': ['전 구간 암호화 및 다중인증 체계를 적용한다.'],
                            }
                        ],
                    }
                ],
            },
        ],
        'sign_off': [
            {'role': '작성', 'department': '수행 PMO', 'name': '홍PM', 'date': '2026-12-06', 'signature': '서명'},
            {'role': '검토', 'department': '품질보증팀', 'name': '[제안사 확인 필요]', 'date': '2026-12-06', 'signature': '서명'},
            {'role': '승인', 'department': '발주기관', 'name': '[제안사 확인 필요]', 'date': '2026-12-06', 'signature': '서명'},
        ],
    }


class TestApex85FormalDocEngine(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_hwpx_build_and_zip_contract(self) -> None:
        out_hwpx = self.root / 'sample.hwpx'
        res = eng.build_hwpx_document(_sample_doc_spec(), out_hwpx)
        self.assertTrue(out_hwpx.is_file())
        self.assertEqual(res['format'], 'hwpx')
        self.assertTrue(res['verification']['passed'])

        with zipfile.ZipFile(out_hwpx, 'r') as zf:
            infos = zf.infolist()
            self.assertEqual(infos[0].filename, 'mimetype')
            self.assertEqual(infos[0].compress_type, zipfile.ZIP_STORED)
            self.assertEqual(zf.read('mimetype'), b'application/hwp+zip')
            names = set(zf.namelist())
            for req in eng.HWPX_REQUIRED_MEMBERS:
                self.assertIn(req, names)

    def test_02_hwpx_hancom_extract_roundtrip_text_and_tables(self) -> None:
        out_hwpx = self.root / 'roundtrip.hwpx'
        res = eng.build_hwpx_document(_sample_doc_spec(), out_hwpx)
        v = res['verification']
        self.assertEqual(v['status'], 'PASS')
        self.assertTrue(v['all_tables_full_grid'])
        self.assertGreaterEqual(v['table_count'], 4)  # meta + revision + SLA + callouts + signoff
        self.assertEqual(v['middle_dot_count'], 0)

        units = hancom_extract(out_hwpx)
        texts = [u['text'] for u in units if u['kind'] == 'text']
        joined = '\n'.join(texts)
        self.assertIn('차세대 공공 클라우드 재해복구 ISP 결과보고서', joined)
        self.assertIn('RTO (목표복구시간)', joined)
        self.assertIn('[제안사 확인 필요]', joined)
        self.assertIn('보안 및 접근통제 기준', joined)

    def test_03_hwpx_xml_escaping_and_empty_table_rows(self) -> None:
        spec = {
            'title': '특수문자 <테스트> & 검증 "문서"',
            'sections': [
                {
                    'title': 'XML & 이스케이프 <절>',
                    'paragraphs': ['A < B & C > D "quoted" \'single\''],
                    'tables': [{'headers': ['구분', '설명'], 'rows': []}],
                }
            ],
        }
        out_hwpx = self.root / 'escaped.hwpx'
        res = eng.build_hwpx_document(spec, out_hwpx)
        self.assertTrue(res['verification']['passed'])
        self.assertEqual(res['verification']['xml_errors'], [])
        units = hancom_extract(out_hwpx)
        joined = ' '.join(u['text'] for u in units if u['kind'] == 'text')
        self.assertIn('A < B & C > D', joined)

    def test_04_hwpx_verifier_detects_corrupt_mimetype_order(self) -> None:
        bad_hwpx = self.root / 'bad_order.hwpx'
        good_hwpx = self.root / 'good.hwpx'
        eng.build_hwpx_document(_sample_doc_spec(), good_hwpx)
        with zipfile.ZipFile(good_hwpx, 'r') as zin, zipfile.ZipFile(bad_hwpx, 'w') as zout:
            for item in reversed(zin.infolist()):
                zout.writestr(item.filename, zin.read(item.filename), compress_type=zipfile.ZIP_DEFLATED)
        v = eng.verify_hwpx_roundtrip(bad_hwpx)
        self.assertFalse(v['passed'])
        self.assertEqual(v['status'], 'FAIL')
        self.assertFalse(v['mimetype_first_stored'])

    def test_05_hwpx_verifier_detects_missing_file_and_dots(self) -> None:
        missing_v = eng.verify_hwpx_roundtrip(self.root / 'nonexistent.hwpx')
        self.assertFalse(missing_v['passed'])

        good_hwpx = self.root / 'good.hwpx'
        dirty_hwpx = self.root / 'dirty.hwpx'
        eng.build_hwpx_document(_sample_doc_spec(), good_hwpx)
        with zipfile.ZipFile(good_hwpx, 'r') as zin, zipfile.ZipFile(dirty_hwpx, 'w') as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'Contents/section0.xml':
                    data = data.replace(b'</hp:t>', ('\u00b7금지문자</hp:t>').encode('utf-8'), 1)
                zout.writestr(item.filename, data, compress_type=item.compress_type)
        v = eng.verify_hwpx_roundtrip(dirty_hwpx)
        self.assertFalse(v['passed'])
        self.assertGreater(v['middle_dot_count'], 0)

    def test_06_docx_build_and_structure_verification(self) -> None:
        out_docx = self.root / 'executive.docx'
        res = eng.build_docx_document(_sample_doc_spec(), out_docx)
        self.assertTrue(out_docx.is_file())
        v = res['verification']
        self.assertTrue(v['passed'])
        self.assertEqual(v['status'], 'PASS')
        self.assertGreaterEqual(v['heading_count'], 5)
        self.assertGreaterEqual(v['table_count'], 5)
        self.assertTrue(v['has_page_number_field'])
        self.assertEqual(v['middle_dot_count'], 0)

    def test_07_docx_profile_contrast_safety(self) -> None:
        bright_profile = {
            'id': 'CUSTOM-BRIGHT',
            'palette': {
                'bg': '#FFFFFF',
                'surface': '#F8FAFC',
                'ink': '#0F172A',
                'muted': '#475569',
                'line': '#CBD5E1',
                'accent': '#38BDF8',  # Bright cyan: white text has poor contrast!
                'accent_secondary': '#2DD4BF',
                'highlight': '#FACC15',
            },
            'typography': {'heading_font': 'Pretendard', 'body_font': 'Pretendard'},
        }
        resolved = eng._resolve_profile(bright_profile)
        self.assertEqual(resolved['palette']['on_accent'], '#0F172A')
        self.assertGreaterEqual(eng._contrast_ratio(resolved['palette']['on_accent'], '#38BDF8'), 4.5)

        out_docx = self.root / 'bright_profile.docx'
        res = eng.build_docx_document(_sample_doc_spec(), out_docx, profile_spec=bright_profile)
        self.assertTrue(res['verification']['passed'])
        doc = Document(str(out_docx))
        # Check SLA table header cell text color is dark (#0F172A), not #FFFFFF
        header_run = doc.tables[0].rows[0].cells[0].paragraphs[0].runs[0]
        self.assertEqual(str(header_run.font.color.rgb), '0F172A')

    def test_08_docx_pretendard_font_binding(self) -> None:
        out_docx = self.root / 'fonts.docx'
        eng.build_docx_document(_sample_doc_spec(), out_docx)
        with zipfile.ZipFile(out_docx, 'r') as zf:
            doc_xml = zf.read('word/document.xml').decode('utf-8')
        self.assertIn('w:eastAsia="Pretendard"', doc_xml)
        self.assertIn('w:ascii="Pretendard"', doc_xml)

    def test_09_docx_verifier_detects_middle_dots(self) -> None:
        dirty_docx = self.root / 'dirty.docx'
        d = Document()
        d.add_paragraph('구축\u00b7운영 통합 관리 및 점검\u318d확인')
        d.save(str(dirty_docx))
        v = eng.verify_docx_structure(dirty_docx)
        self.assertFalse(v['passed'])
        self.assertEqual(v['status'], 'FAIL')
        self.assertEqual(v['middle_dot_count'], 2)

    def test_10_apply_content_envelope_merges_slots_and_strips_dots(self) -> None:
        spec = _sample_doc_spec()
        spec['summary'] = '요약 슬롯: {{exec_note}} (120억원)'
        env_path = self.root / 'envelope.json'
        env_payload = {
            'slots': {
                'exec_note': '클라우드\u00b7DR 전환\u318d검증 완료',
            },
            'sections': {
                'sec-overview': {
                    'paragraphs': [
                        '목표복구시간(RTO) 15분 이하\u30fb고가용성 아키텍처를 적용한다.',
                    ],
                    'tables': [
                        {
                            'caption': '표 1. 개정 SLA',
                            'headers': ['항목', '목표'],
                            'rows': [['가용성\u2219복구', '15분 이하']],
                        }
                    ],
                }
            },
        }
        env_path.write_text(json.dumps(env_payload, ensure_ascii=False), encoding='utf-8')
        merged = eng.apply_content_envelope(spec, env_path)
        self.assertGreater(merged['_envelope_audit']['middle_dots_stripped'], 0)
        self.assertNotIn('\u00b7', merged['summary'])
        self.assertNotIn('\u318d', merged['summary'])
        self.assertIn('120억원', merged['summary'])
        sec0_txt = merged['sections'][0]['paragraphs'][0]
        self.assertNotIn('\u30fb', sec0_txt)
        self.assertIn('15분 이하', sec0_txt)

    def test_11_apply_content_envelope_numeric_anchor_pass_and_fail(self) -> None:
        spec = _sample_doc_spec()
        bad_env = {
            'sections': {
                'sec-overview': {
                    'paragraphs': ['목표복구시간을 추후 협의한다.'],
                    'tables': [],
                }
            }
        }
        with self.assertRaises(ValueError) as ctx:
            eng.apply_content_envelope(spec, bad_env)
        self.assertIn('15분', str(ctx.exception))

        # Top-level missing anchor also raises ValueError
        spec_top = _sample_doc_spec()
        spec_top['numeric_anchors'] = ['999억원']
        with self.assertRaises(ValueError) as ctx2:
            eng.apply_content_envelope(spec_top, {'slots': {'note': '정상 병합'}})
        self.assertIn('999억원', str(ctx2.exception))

    def test_12_apply_content_envelope_zero_fabrication_strict_and_tag(self) -> None:
        spec = _sample_doc_spec()
        unverified_env = {
            'sections': {
                'sec-overview': {
                    'paragraphs': ['목표복구시간 15분 준수 및 확정 계약금액 50억원으로 계약을 체결한다.'],
                }
            }
        }
        with self.assertRaises(ValueError) as ctx:
            eng.apply_content_envelope(spec, unverified_env, strict=True, on_unverified='raise')
        self.assertIn(eng.VENDOR_CONFIRM_TAG, str(ctx.exception))

        # Auto-tag mode prefixes [제안사 확인 필요]
        tagged = eng.apply_content_envelope(spec, unverified_env, strict=True, on_unverified='tag')
        self.assertTrue(tagged['sections'][0]['paragraphs'][0].startswith(eng.VENDOR_CONFIRM_TAG))

        # Explicit [제안사 확인 필요] passes strict mode
        explicit_env = {
            'sections': {
                'sec-overview': {
                    'paragraphs': ['목표복구시간 15분 준수 및 [제안사 확인 필요] 확정 계약금액 50억원 확인 필요.'],
                }
            }
        }
        ok = eng.apply_content_envelope(spec, explicit_env, strict=True)
        self.assertGreaterEqual(ok['_envelope_audit']['confirm_tag_mentions'], 1)

    def test_13_export_document_pdf_libreoffice_unavailable(self) -> None:
        src = self.root / 'sample.docx'
        eng.build_docx_document(_sample_doc_spec(), src)
        with patch.object(eng, 'find_libreoffice', return_value=None):
            res = eng.export_document_pdf(src, self.root / 'out.pdf')
        self.assertEqual(res['status'], 'LIBREOFFICE_UNAVAILABLE')
        self.assertIsNone(res['pdf_path'])
        self.assertIsNone(res['sha256'])

    def test_14_export_document_pdf_render_failed(self) -> None:
        src = self.root / 'sample.docx'
        eng.build_docx_document(_sample_doc_spec(), src)
        fake_proc = subprocess.CompletedProcess(args=['soffice'], returncode=1, stdout='', stderr='conversion error')
        with patch.object(eng, 'find_libreoffice', return_value='/usr/bin/soffice'), \
             patch.object(eng.subprocess, 'run', return_value=fake_proc):
            res = eng.export_document_pdf(src, self.root / 'out.pdf')
        self.assertEqual(res['status'], 'RENDER_FAILED')
        self.assertIsNone(res['pdf_path'])

    def test_15_export_document_pdf_rendered_success(self) -> None:
        src = self.root / 'sample.docx'
        eng.build_docx_document(_sample_doc_spec(), src)
        out_pdf = self.root / 'rendered.pdf'

        def fake_run(cmd, capture_output=True, text=True, timeout=180):
            outdir_idx = cmd.index('--outdir') + 1
            produced = Path(cmd[outdir_idx]) / f'{src.stem}.pdf'
            produced.write_bytes(b'%PDF-1.4\n%fake-pdf\n')
            return subprocess.CompletedProcess(args=cmd, returncode=0, stdout='', stderr='')

        with patch.object(eng, 'find_libreoffice', return_value='/usr/bin/soffice'), \
             patch.object(eng.subprocess, 'run', side_effect=fake_run):
            res = eng.export_document_pdf(src, out_pdf)
        self.assertEqual(res['status'], 'RENDERED')
        self.assertEqual(res['pdf_path'], str(out_pdf))
        self.assertTrue(out_pdf.is_file())
        self.assertEqual(len(res['sha256']), 64)

    def test_16_export_document_pdf_missing_source(self) -> None:
        with self.assertRaises(FileNotFoundError):
            eng.export_document_pdf(self.root / 'missing.docx', self.root / 'out.pdf')

    def test_17_publish_formal_bundle_all_formats(self) -> None:
        out_dir = self.root / 'bundle'
        res = eng.publish_formal_bundle(_sample_doc_spec(), out_dir, 'dr_isp_report')
        self.assertEqual(res['status'], 'PUBLISHED')
        self.assertEqual(set(res['artifacts'].keys()), {'md', 'docx', 'hwpx'})

        md_path = Path(res['artifacts']['md']['path'])
        raw_md = md_path.read_bytes()
        self.assertFalse(raw_md.startswith(b'\xef\xbb\xbf'))
        self.assertNotIn(b'\r\n', raw_md)
        md_text = raw_md.decode('utf-8')
        for ch in DOTS:
            self.assertNotIn(ch, md_text)

        self.assertTrue(res['artifacts']['docx']['verification']['passed'])
        self.assertTrue(res['artifacts']['hwpx']['verification']['passed'])

    def test_18_publish_formal_bundle_with_pdf_flag_and_invalid_formats(self) -> None:
        with self.assertRaises(ValueError):
            eng.publish_formal_bundle(_sample_doc_spec(), self.root / 'bad', 'x', formats=('pptx',))

        with patch.object(eng, 'find_libreoffice', return_value=None):
            res = eng.publish_formal_bundle(
                _sample_doc_spec(),
                self.root / 'bundle_pdf',
                'dr_pdf',
                formats=('docx', 'hwpx'),
                export_pdf=True,
            )
        self.assertEqual(res['status'], 'PUBLISHED')
        self.assertEqual(res['pdf']['status'], 'LIBREOFFICE_UNAVAILABLE')

    def test_19_cli_build_and_validate_subcommands(self) -> None:
        spec_path = self.root / 'spec.json'
        env_path = self.root / 'env.json'
        spec_path.write_text(json.dumps(_sample_doc_spec(), ensure_ascii=False), encoding='utf-8')
        env_path.write_text(json.dumps({'slots': {'extra': '추가 내용'}}, ensure_ascii=False), encoding='utf-8')
        out_dir = self.root / 'cli_out'

        with redirect_stdout(io.StringIO()):
            rc = eng.main([
                'build',
                '--spec', str(spec_path),
                '--envelope', str(env_path),
                '--out-dir', str(out_dir),
                '--stem', 'cli_doc',
                '--formats', 'md,docx,hwpx',
            ])
            self.assertEqual(rc, 0)
            self.assertEqual(eng.main(['validate-hwpx', str(out_dir / 'cli_doc.hwpx')]), 0)
            self.assertEqual(eng.main(['validate-docx', str(out_dir / 'cli_doc.docx')]), 0)
            self.assertEqual(eng.main(['validate-hwpx', str(out_dir / 'missing.hwpx')]), 1)

    def test_20_repo_files_lf_nobom_zero_middle_dots(self) -> None:
        scripts_dir = Path(__file__).resolve().parent
        repo_root = scripts_dir.parent.parent
        owned = [
            scripts_dir / 'apex85_formal_doc_engine.py',
            scripts_dir / 'test_apex85.py',
            repo_root / 'formal-document-publisher' / 'SKILL.md',
        ]
        for fp in owned:
            self.assertTrue(fp.is_file(), f'Missing owned file: {fp}')
            raw = fp.read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'UTF-8 BOM prohibited: {fp}')
            self.assertNotIn(b'\r\n', raw, f'CRLF prohibited: {fp}')
            txt = raw.decode('utf-8')
            for ch in DOTS:
                self.assertNotIn(ch, txt, f'Middle dot {ch!r} found in {fp}')

        skill_txt = owned[2].read_text(encoding='utf-8')
        self.assertTrue(skill_txt.startswith('---\nname: formal-document-publisher\n'))


if __name__ == '__main__':
    unittest.main(verbosity=2)
