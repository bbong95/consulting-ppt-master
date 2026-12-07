"""Tests for apex78_office_typo.py: multilingual typography, CI font policy, and real Windows Office COM."""
from __future__ import annotations

import shutil
import sys
import tempfile
import unittest
from pathlib import Path

import fitz
import openpyxl
from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from apex56_integrity import sha
from apex57_pipeline import render_pdf
from apex71_locked_text import inventory as locked_inventory
from apex78_office_typo import (
    NS_A,
    apply_and_verify_powerpoint_com,
    apply_multilingual_runs,
    detect_deck_languages,
    get_pretendard_font_path,
    inspect_pdf_fonts,
    list_office_pids,
    measure_text_metrics,
    resolve_pretendard_dependencies,
    split_multilingual_runs,
    validate_ci_font_manifest,
    verify_ci_template_protection,
    verify_excel_workbook_com,
    wrap_korean_text,
)
from apex_platform import find_pretendard_dir


def _copy_pretendard_subset(dst: Path, include_jp: bool = False) -> Path:
    src_dir = Path(find_pretendard_dir() or '')
    if not src_dir.is_dir():
        raise RuntimeError('Local Pretendard directory required for typography tests')
    dst.mkdir(parents=True, exist_ok=True)
    for f in src_dir.glob('Pretendard-*.otf'):
        shutil.copy2(f, dst / f.name)
    if include_jp:
        for f in src_dir.glob('PretendardJP-*.otf'):
            shutil.copy2(f, dst / f.name)
    return dst


def _build_ci_template_fixture(root: Path) -> tuple[Path, dict]:
    """Build a complex customer CI template PPTX with master logo, locked group, editable text, and chart."""
    prs = Presentation()
    prs.slide_width = Inches(13.3333)
    prs.slide_height = Inches(7.5)

    # Inherited logo on slide master
    logo = root / 'ci_logo.png'
    Image.new('RGB', (180, 48), '#0E4A67').save(logo)
    master = prs.slide_masters[0]
    part, rid = master.part.get_or_add_image_part(str(logo))
    master.shapes._spTree.add_pic(
        901,
        'MASTER_CI_LOGO',
        part.desc,
        rid,
        Inches(11.1),
        Inches(0.25),
        Inches(1.8),
        Inches(0.48),
    )

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Locked header group
    locked_grp = slide.shapes.add_group_shape()
    locked_grp.name = 'LOCKED_HEADER_GROUP'
    hdr = locked_grp.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(8.0), Inches(0.6))
    hdr.name = 'LOCKED_HEADER_TEXT'
    apply_multilingual_runs(hdr.text_frame.paragraphs[0], '공공 클라우드 DR 구축 전략', size_pt=20, bold=True)

    # Editable approved text slot
    ed_box = slide.shapes.add_textbox(Inches(0.6), Inches(1.2), Inches(5.2), Inches(0.8))
    ed_box.name = 'EDITABLE_SUMMARY'
    apply_multilingual_runs(ed_box.text_frame.paragraphs[0], 'Approved draft', size_pt=16)

    # Locked footer
    ftr = slide.shapes.add_textbox(Inches(0.6), Inches(6.7), Inches(6.0), Inches(0.4))
    ftr.name = 'LOCKED_FOOTER'
    apply_multilingual_runs(ftr.text_frame.paragraphs[0], 'CONFIDENTIAL CI TEMPLATE', size_pt=11)

    # Native column chart with embedded xlsx
    cdata = CategoryChartData()
    cdata.categories = ['1분기', '2분기']
    cdata.add_series('전환율', (40, 60))
    ch_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.2),
        Inches(1.5),
        Inches(6.3),
        Inches(4.5),
        cdata,
    )
    ch_shape.name = 'EDITABLE_CHART'
    chart = ch_shape.chart
    chart.has_legend = True
    chart.legend.font.name = 'Pretendard'
    chart.legend.font.size = Pt(10)
    chart.category_axis.tick_labels.font.name = 'Pretendard'
    chart.category_axis.tick_labels.font.size = Pt(10)
    chart.value_axis.tick_labels.font.name = 'Pretendard'
    chart.value_axis.tick_labels.font.size = Pt(10)
    # Set explicit Pretendard a:latin/a:ea/a:cs on chart txPr / defRPr so PowerPoint never falls back to Calibri/Malgun
    chart_root = chart._chartSpace
    for rpr_tag in (f'{{{NS_A}}}defRPr', f'{{{NS_A}}}rPr'):
        for rpr in chart_root.iter(rpr_tag):
            for ftag in ('latin', 'ea', 'cs'):
                el = rpr.find(f'{{{NS_A}}}{ftag}')
                if el is None:
                    el = ET.SubElement(rpr, f'{{{NS_A}}}{ftag}')
                el.set('typeface', 'Pretendard')
    for ax_tag in ('catAx', 'valAx', 'legend'):
        for ax in chart_root.iter(f'{{http://schemas.openxmlformats.org/drawingml/2006/chart}}{ax_tag}'):
            txpr = ax.find('{http://schemas.openxmlformats.org/drawingml/2006/chart}txPr')
            if txpr is None:
                txpr = ET.SubElement(ax, '{http://schemas.openxmlformats.org/drawingml/2006/chart}txPr')
                ET.SubElement(txpr, f'{{{NS_A}}}bodyPr')
                ET.SubElement(txpr, f'{{{NS_A}}}lstStyle')
                p_el = ET.SubElement(txpr, f'{{{NS_A}}}p')
                ppr = ET.SubElement(p_el, f'{{{NS_A}}}pPr')
                def_rpr = ET.SubElement(ppr, f'{{{NS_A}}}defRPr', sz='1000')
                for ftag in ('latin', 'ea', 'cs'):
                    el = ET.SubElement(def_rpr, f'{{{NS_A}}}{ftag}')
                    el.set('typeface', 'Pretendard')
                ET.SubElement(p_el, f'{{{NS_A}}}endParaRPr', lang='ko-KR')

    tmpl_path = root / 'ci_template.pptx'
    prs.save(tmpl_path)

    inv = locked_inventory(tmpl_path)
    slot = next(x for x in inv['slots'] if x['old'] == 'Approved draft')
    text_plan = {
        'schema': 'apex-locked-text-plan-v1',
        'source_sha256': inv['source_sha256'],
        'template_lock': True,
        'replacements': [{**slot, 'new': 'Approved final KPI 100억원'}],
    }
    return tmpl_path, text_plan


class TypographyUnitTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_ko_only_requires_7_weights_not_jp(self) -> None:
        ko_dir = _copy_pretendard_subset(self.root / 'ko_only', include_jp=False)
        res = resolve_pretendard_dependencies(
            {'slides': [{'message': '클라우드 전환 비용 100억원 절감', 'notes': 'DR 목표 RPO 5분'}]},
            font_dir=ko_dir,
        )
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertEqual(res['language_mode'], 'ko')
        self.assertEqual(res['required_families'], ['Pretendard'])
        self.assertEqual(res['required_count'], 7)
        self.assertEqual(res['found_count'], 7)

    def test_02_ko_only_blocks_missing_weight(self) -> None:
        ko_dir = _copy_pretendard_subset(self.root / 'ko_missing', include_jp=False)
        (ko_dir / 'Pretendard-Black.otf').unlink()
        res = resolve_pretendard_dependencies('한국어 보고서 제목', font_dir=ko_dir)
        self.assertEqual(res['status'], 'BLOCKED')
        self.assertTrue(any('900' in m for m in res['missing']))

    def test_03_japanese_or_mixed_blocks_without_jp_weights(self) -> None:
        ko_dir = _copy_pretendard_subset(self.root / 'ko_only', include_jp=False)
        res = resolve_pretendard_dependencies('한글과 日本語 ひらがな 혼합 문서', font_dir=ko_dir)
        self.assertEqual(res['status'], 'BLOCKED')
        self.assertEqual(res['language_mode'], 'ko+ja')
        self.assertEqual(res['required_count'], 14)
        self.assertEqual(len(res['missing']), 7)

    def test_04_mixed_ko_ja_passes_with_14_weights(self) -> None:
        res = resolve_pretendard_dependencies('한국어와 日本語 카타카나 カタカナ 혼합')
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertEqual(res['language_mode'], 'ko+ja')
        self.assertEqual(res['required_count'], 14)
        self.assertEqual(res['found_count'], 14)

    def test_05_kanji_forces_jp_even_with_ko_hint(self) -> None:
        lang_info = detect_deck_languages('クラウド障害復旧 日次報告', lang='ko')
        self.assertEqual(lang_info['language_mode'], 'ko+ja')
        self.assertIn('Pretendard JP', lang_info['required_families'])

    def test_06_split_multilingual_runs_lossless_and_classified(self) -> None:
        text = '클라우드 DR 100% 및 障害復旧テスト 완료'
        runs = split_multilingual_runs(text)
        self.assertEqual(''.join(r['text'] for r in runs), text)
        scripts = [r['script'] for r in runs]
        self.assertIn('ko', scripts)
        self.assertIn('latin', scripts)
        self.assertIn('ja', scripts)
        ja_run = next(r for r in runs if r['script'] == 'ja')
        self.assertEqual(ja_run['ea_font'], 'Pretendard JP')
        self.assertEqual(ja_run['latin_font'], 'Pretendard JP')

    def test_07_split_multilingual_empty_and_ascii(self) -> None:
        self.assertEqual(split_multilingual_runs(''), [])
        ascii_runs = split_multilingual_runs('Cloud DR v6.0')
        self.assertEqual(len(ascii_runs), 1)
        self.assertEqual(ascii_runs[0]['script'], 'latin')
        self.assertEqual(ascii_runs[0]['latin_font'], 'Pretendard')

    def test_08_ooxml_run_emits_explicit_latin_ea_cs_without_duplicates(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        para = tb.text_frame.paragraphs[0]
        runs = apply_multilingual_runs(para, '클라우드 DR 障害復旧', size_pt=18, bold=True, color_hex='#173447')
        self.assertGreaterEqual(len(runs), 3)
        for run in para.runs:
            rpr = run._r.find(f'{{{NS_A}}}rPr')
            self.assertIsNotNone(rpr)
            self.assertEqual(len(rpr.findall(f'{{{NS_A}}}latin')), 1)
            self.assertEqual(len(rpr.findall(f'{{{NS_A}}}ea')), 1)
            self.assertEqual(len(rpr.findall(f'{{{NS_A}}}cs')), 1)
        # Ensure PPTX roundtrips cleanly through lxml
        out = self.root / 'multilingual.pptx'
        prs.save(out)
        reloaded = Presentation(out)
        self.assertEqual(''.join(r.text for r in reloaded.slides[0].shapes[0].text_frame.paragraphs[0].runs), '클라우드 DR 障害復旧')

    def test_09_exact_glyph_advance_width_measurement(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        bold = get_pretendard_font_path(700, 'Pretendard')
        m_reg = measure_text_metrics('클라우드 DR 100억원 24%', reg, 14)
        m_bold = measure_text_metrics('클라우드 DR 100억원 24%', bold, 14)
        self.assertGreater(m_reg['fonttools_advance_px'], 100.0)
        self.assertGreater(m_reg['pil_advance_px'], 100.0)
        self.assertLess(abs(m_reg['fonttools_advance_px'] - m_reg['pil_advance_px']), 5.0)
        self.assertGreater(m_bold['advance_px'], m_reg['advance_px'])
        self.assertEqual(m_reg['missing_glyphs'], [])

    def test_10_missing_kanji_detected_in_pretendard_vs_jp(self) -> None:
        ko_reg = get_pretendard_font_path(400, 'Pretendard')
        jp_reg = get_pretendard_font_path(400, 'Pretendard JP')
        m_ko = measure_text_metrics('日本語', ko_reg, 14)
        m_jp = measure_text_metrics('日本語', jp_reg, 14)
        self.assertIn('日', m_ko['missing_glyphs'])
        self.assertEqual(m_jp['missing_glyphs'], [])

    def test_11_wrap_korean_prevents_orphan_particles(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        # Width tuned so "시스템 전환" + "을" would split right before "을" without orphan protection
        sample = '차세대 공공 클라우드 시스템 전환 을 신속하게 추진한다'
        w_prefix = measure_text_metrics('차세대 공공 클라우드 시스템 전환', reg, 14)['advance_px']
        wrapped = wrap_korean_text(sample, w_prefix + 2, reg, 14)
        self.assertTrue(wrapped['fits'])
        for line in wrapped['lines']:
            first_tok = line.split(' ')[0].rstrip('.,')
            self.assertNotIn(first_tok, {'을', '를', '이', '가', '은', '는'}, f'orphan particle on line: {line!r}')

    def test_12_wrap_korean_prevents_number_unit_split(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        sample = '예산 절감 규모는 총 100 억원 이며 가용성은 24 % 향상된다'
        w_prefix = measure_text_metrics('예산 절감 규모는 총 100', reg, 14)['advance_px']
        wrapped = wrap_korean_text(sample, w_prefix + 4, reg, 14)
        joined = '\n'.join(wrapped['lines'])
        self.assertIn('100 억원', joined)
        self.assertIn('24 %', joined)

    def test_13_wrap_korean_respects_minimum_legibility_floor(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        self.assertRaises(ValueError, wrap_korean_text, '테스트', 200, reg, 8.0)
        long_text = ' '.join(['클라우드 아키텍처 전환 검증'] * 12)
        res = wrap_korean_text(long_text, 220, reg, 14.0, min_size_pt=10.0, max_height_px=40.0)
        self.assertGreaterEqual(res['size_pt'], 10.0)
        self.assertTrue(res['overflow'])
        self.assertFalse(res['fits'])

    def test_14_ci_manifest_validates_custom_and_blocks_fallbacks(self) -> None:
        good = {
            'schema': 'apex-ci-font-manifest-v1',
            'customer_id': 'KOREA-PUBLIC-01',
            'approved_ci_fonts': [
                {
                    'family': 'KBFGText',
                    'postscript_prefixes': ['KBFGText'],
                    'weights': [400, 700],
                    'reason': 'Customer CI brand standard',
                    'approved_by': 'PM',
                }
            ],
        }
        v = validate_ci_font_manifest(good)
        self.assertEqual(v['status'], 'VALID')
        self.assertIn('kbfgtext', v['approved_keys'])

        for bad_font in ('NotoSansCJK', 'Batang', 'Arial'):
            bad = {
                'schema': 'apex-ci-font-manifest-v1',
                'customer_id': 'CUST-BAD',
                'approved_ci_fonts': [{'family': bad_font, 'reason': 'bad', 'approved_by': 'none'}],
            }
            self.assertRaises(ValueError, validate_ci_font_manifest, bad)

    def test_15_pdf_font_detector_passes_pretendard_and_blocks_fallbacks(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        good_pdf = self.root / 'good.pdf'
        doc = fitz.open()
        page = doc.new_page()
        page.insert_font(fontname='PretendardCustom', fontfile=reg)
        page.insert_text((72, 72), '클라우드 DR 전환', fontname='PretendardCustom', fontsize=16)
        doc.save(good_pdf)
        doc.close()

        # Verify LibreOffice PPTX->PDF with Pretendard passes cleanly
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        apply_multilingual_runs(tb.text_frame.paragraphs[0], '클라우드 전환 100억원', size_pt=20)
        pptx_p = self.root / 'lo_check.pptx'
        lo_pdf = self.root / 'lo_check.pdf'
        prs.save(pptx_p)
        render_pdf(pptx_p, lo_pdf)
        audit_ok = inspect_pdf_fonts(lo_pdf)
        self.assertEqual(audit_ok['status'], 'PASS', audit_ok['errors'])
        self.assertTrue(any('Pretendard' in f for f in audit_ok['embedded_fonts']))

        # Verify accidental Helvetica/Arial/NotoSansCJK fallback is blocked
        bad_pdf = self.root / 'bad_fallback.pdf'
        doc2 = fitz.open()
        p2 = doc2.new_page()
        p2.insert_text((72, 72), 'Fallback Arial', fontname='helv', fontsize=14)
        doc2.save(bad_pdf)
        doc2.close()
        audit_bad = inspect_pdf_fonts(bad_pdf)
        self.assertEqual(audit_bad['status'], 'BLOCKED')
        self.assertTrue(audit_bad['errors'])

    def test_16_pdf_font_detector_allows_declared_ci_font_blocks_undeclared(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        # Embed Pretendard bytes under a synthetic customer CI font alias in PDF
        ci_pdf = self.root / 'ci.pdf'
        doc = fitz.open()
        p = doc.new_page()
        # Note: fitz uses actual internal font name from fontfile unless built-in, so test manifest prefix matching
        p.insert_font(fontname='F0', fontfile=reg)
        p.insert_text((72, 72), 'CI Header', fontname='F0', fontsize=14)
        doc.save(ci_pdf)
        doc.close()

        # With allow_pretendard=False and no CI entry, Pretendard is undeclared -> BLOCKED
        manifest_block = {
            'schema': 'apex-ci-font-manifest-v1',
            'customer_id': 'CUST-STRICT',
            'allow_pretendard': False,
            'approved_ci_fonts': [
                {'family': 'OtherCorpFont', 'postscript_prefixes': ['OtherCorp'], 'reason': 'CI', 'approved_by': 'PM'}
            ],
        }
        res_blocked = inspect_pdf_fonts(ci_pdf, ci_manifest=manifest_block)
        self.assertEqual(res_blocked['status'], 'BLOCKED')
        self.assertTrue(res_blocked['undeclared_fonts'])

        # Declaring Pretendard in CI manifest allows it even when allow_pretendard=False
        manifest_allow = {
            'schema': 'apex-ci-font-manifest-v1',
            'customer_id': 'CUST-CI',
            'allow_pretendard': False,
            'approved_ci_fonts': [
                {'family': 'Pretendard', 'postscript_prefixes': ['Pretendard'], 'reason': 'Approved CI', 'approved_by': 'PM'}
            ],
        }
        res_pass = inspect_pdf_fonts(ci_pdf, ci_manifest=manifest_allow)
        self.assertEqual(res_pass['status'], 'PASS', res_pass['errors'])
        self.assertTrue(res_pass['ci_approved_fonts'])


class WindowsOfficeComTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_17_powerpoint_com_refuses_locked_shape_target(self) -> None:
        src = self.root / 'src.pptx'
        Presentation().save(src)
        bad_anims = [{'slide': 1, 'shape_name': 'LOCKED_FOOTER', 'effect': 'Fade', 'trigger': 'AfterPrevious'}]
        self.assertRaisesRegex(
            ValueError,
            'locked/non-editable',
            apply_and_verify_powerpoint_com,
            src,
            self.root / 'out.pptx',
            self.root / 'out.pdf',
            bad_anims,
        )

    @unittest.skipUnless(sys.platform == 'win32', 'native Windows Office host required')
    def test_18_real_powerpoint_com_animations_pdf_and_lo_parity(self) -> None:
        before_pids = set(list_office_pids(('POWERPNT.EXE',)).keys())
        src = self.root / 'anim_in.pptx'
        out = self.root / 'anim_out.pptx'
        pdf = self.root / 'anim_out.pdf'

        prs = Presentation()
        prs.slide_width = Inches(13.3333)
        prs.slide_height = Inches(7.5)

        logo = self.root / 'master_logo.png'
        Image.new('RGB', (120, 40), '#145D78').save(logo)
        m = prs.slide_masters[0]
        part, rid = m.part.get_or_add_image_part(str(logo))
        m.shapes._spTree.add_pic(
            901, 'MASTER_LOGO', part.desc, rid, Inches(11.3), Inches(0.2), Inches(1.5), Inches(0.4)
        )

        s = prs.slides.add_slide(prs.slide_layouts[6])
        t1 = s.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(7.5), Inches(0.9))
        t1.name = 'EDITABLE_TITLE'
        apply_multilingual_runs(t1.text_frame.paragraphs[0], '클라우드 DR 전환 전략 100억원', size_pt=24, bold=True)

        grp = s.shapes.add_group_shape()
        grp.name = 'EDITABLE_GROUP'
        gtb = grp.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(5.0), Inches(0.8))
        gtb.name = 'EDITABLE_GROUP_ITEM'
        apply_multilingual_runs(gtb.text_frame.paragraphs[0], '목표 복구시간 15분 및 24% 개선', size_pt=16)

        card = s.shapes.add_textbox(Inches(0.8), Inches(3.2), Inches(5.0), Inches(0.8))
        card.name = 'EDITABLE_CARD'
        apply_multilingual_runs(card.text_frame.paragraphs[0], '다중 가용영역 이중화 검증', size_pt=16)

        locked = s.shapes.add_textbox(Inches(0.8), Inches(6.5), Inches(5.0), Inches(0.5))
        locked.name = 'LOCKED_FOOTER'
        apply_multilingual_runs(locked.text_frame.paragraphs[0], 'LOCKED FOOTER INVARIANT', size_pt=11)

        prs.save(src)
        src_sha = sha(src)

        anims = [
            {'slide': 1, 'shape_name': 'EDITABLE_TITLE', 'effect': 'Fade', 'trigger': 'AfterPrevious', 'duration': 0.5, 'delay': 0.0},
            {'slide': 1, 'shape_name': 'EDITABLE_GROUP', 'effect': 'Wipe', 'trigger': 'WithPrevious', 'duration': 0.6, 'delay': 0.1},
            {'slide': 1, 'shape_name': 'EDITABLE_CARD', 'effect': 'Fly', 'trigger': 'OnClick', 'duration': 0.5, 'delay': 0.0},
        ]
        res = apply_and_verify_powerpoint_com(src, out, pdf, animations=anims, timeout=60)
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertEqual(res['animation_count'], 3)
        self.assertEqual([a['effect'] for a in res['animations_verified']], ['Fade', 'Wipe', 'Fly'])
        self.assertEqual([a['trigger'] for a in res['animations_verified']], ['AfterPrevious', 'WithPrevious', 'OnClick'])
        self.assertTrue(res['lock_invariants_preserved'])
        self.assertTrue(res['master_media_preserved'])
        self.assertTrue(res['locked_shapes_preserved'])
        self.assertEqual(sha(src), src_sha)
        self.assertTrue(res['libreoffice_comparison']['page_count_match'])
        self.assertLess(res['libreoffice_comparison']['max_mae_0_255'], 15.0)
        self.assertEqual(res['pdf_font_audit']['forbidden_fallbacks'], [])
        self.assertEqual(res['office_pids_remaining'], [])
        self.assertEqual(set(list_office_pids(('POWERPNT.EXE',)).keys()) - before_pids, set())

    @unittest.skipUnless(sys.platform == 'win32', 'native Windows Office host required')
    def test_19_real_excel_com_recalculation_and_formula_error_detection(self) -> None:
        before_pids = set(list_office_pids(('EXCEL.EXE',)).keys())
        good_xlsx = self.root / 'calc_ok.xlsx'
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'KPI'
        ws['A1'] = '항목'
        ws['B1'] = '금액'
        ws['A2'] = '구축비'
        ws['B2'] = 120
        ws['A3'] = '운영비'
        ws['B3'] = 80
        ws['A4'] = '합계'
        ws['B4'] = '=SUM(B2:B3)'
        ws['B5'] = '=AVERAGE(B2:B3)'
        wb.save(good_xlsx)
        wb.close()

        res = verify_excel_workbook_com(good_xlsx, timeout=60)
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertEqual(res['formula_count'], 2)
        self.assertEqual(res['formula_errors'], [])
        self.assertEqual(res['computed_values']['KPI']['B4'], 200.0)
        self.assertEqual(res['computed_values']['KPI']['B5'], 100.0)
        self.assertEqual(res['office_pids_remaining'], [])

        # Negative test: broken division-by-zero formula caught by Excel COM
        bad_xlsx = self.root / 'calc_err.xlsx'
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2['A1'] = '=1/0'
        wb2.save(bad_xlsx)
        wb2.close()

        res_err = verify_excel_workbook_com(bad_xlsx, timeout=60)
        self.assertEqual(res_err['status'], 'BLOCKED')
        self.assertTrue(res_err['formula_errors'])
        self.assertEqual(res_err['office_pids_remaining'], [])
        self.assertEqual(set(list_office_pids(('EXCEL.EXE',)).keys()) - before_pids, set())

    @unittest.skipUnless(sys.platform == 'win32', 'native Windows Office host required')
    def test_20_real_ci_template_protection_end_to_end(self) -> None:
        before_pids = set(list_office_pids().keys())
        tmpl_path, text_plan = _build_ci_template_fixture(self.root)
        tmpl_sha = sha(tmpl_path)

        import zipfile
        with zipfile.ZipFile(tmpl_path) as z:
            wb_part = next(n for n in z.namelist() if n.startswith('ppt/embeddings/') and n.endswith('.xlsx'))
            chart_part = next(n for n in z.namelist() if n.startswith('ppt/charts/chart') and n.endswith('.xml'))

        plan = {
            'ci_manifest': {
                'schema': 'apex-ci-font-manifest-v1',
                'customer_id': 'GOV-CLOUD-CI',
                'allow_pretendard': True,
                'approved_ci_fonts': [
                    {'family': 'GovSansCI', 'postscript_prefixes': ['GovSans'], 'reason': 'Agency CI', 'approved_by': 'PM'}
                ],
            },
            'text_plan': text_plan,
            'locked_group_names': ['LOCKED_HEADER_GROUP'],
            'chart_updates': [
                {
                    'workbook_part': wb_part,
                    'chart_part': chart_part,
                    'sheet': 'Sheet1',
                    'cell': 'B2',
                    'value': 85,
                },
            ],
            'animations': [
                {'slide': 1, 'shape_name': 'EDITABLE_SUMMARY', 'effect': 'Fade', 'trigger': 'AfterPrevious', 'duration': 0.5, 'delay': 0.0},
            ],
        }
        out_dir = self.root / 'ci_out'
        res = verify_ci_template_protection(tmpl_path, plan, out_dir, timeout=60)
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertTrue(res['master_logos_preserved'])
        self.assertTrue(res['locked_groups_preserved'])
        self.assertEqual(sha(tmpl_path), tmpl_sha)
        self.assertEqual(len(res['excel_com']), 1)
        self.assertEqual(res['excel_com'][0]['status'], 'PASS')
        self.assertEqual(res['excel_com'][0]['computed_values']['Sheet1']['B2'], 85.0)
        self.assertEqual(res['powerpoint_com']['animation_count'], 1)
        self.assertEqual(res['font_audit']['status'], 'PASS')
        self.assertEqual(set(list_office_pids().keys()) - before_pids, set())

    @unittest.skipUnless(sys.platform == 'win32', 'native Windows Office host required')
    def test_21_powerpoint_com_auto_discovery_editable_only(self) -> None:
        before_pids = set(list_office_pids(('POWERPNT.EXE',)).keys())
        src = self.root / 'auto_in.pptx'
        out = self.root / 'auto_out.pptx'
        pdf = self.root / 'auto_out.pdf'

        prs = Presentation()
        prs.slide_width = Inches(13.3333)
        prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        t1 = s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        t1.name = 'EDITABLE_HEADLINE'
        apply_multilingual_runs(t1.text_frame.paragraphs[0], '자동 탐지 애니메이션 검증', size_pt=22)
        t2 = s.shapes.add_textbox(Inches(1), Inches(3), Inches(6), Inches(1))
        t2.name = 'LOCKED_NOTE'
        apply_multilingual_runs(t2.text_frame.paragraphs[0], '보존 대상 고정 텍스트', size_pt=14)
        prs.save(src)

        res = apply_and_verify_powerpoint_com(src, out, pdf, animations=None, timeout=60, compare_libreoffice=False)
        self.assertEqual(res['status'], 'PASS', res['errors'])
        self.assertEqual(res['animation_count'], 1)
        self.assertEqual(res['animations_verified'][0]['shape_name'], 'EDITABLE_HEADLINE')
        self.assertTrue(res['locked_shapes_preserved'])
        self.assertEqual(set(list_office_pids(('POWERPNT.EXE',)).keys()) - before_pids, set())

    def test_22_wrap_korean_attached_number_unit_and_overlong(self) -> None:
        reg = get_pretendard_font_path(400, 'Pretendard')
        res = wrap_korean_text('총예산100억원및절감률24%를달성한다', 110.0, reg, 14.0)
        joined = '\n'.join(res['lines'])
        self.assertIn('100억원', joined)
        self.assertIn('24%', joined)
        for line in res['lines']:
            self.assertNotIn(line.strip()[:1], {'을', '를', '이', '가', '은', '는'})


if __name__ == '__main__':
    unittest.main(verbosity=2)
