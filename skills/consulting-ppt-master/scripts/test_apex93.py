"""Unit tests for APEX V7.1.0 Render Critic & QA Invalidation (`apex93_render_critic.py`)."""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

from apex_platform import find_libreoffice
import apex93_render_critic as a93


class Apex93RenderCriticTests(unittest.TestCase):
    def test_detects_out_of_bounds_overlap_middle_dot_and_empty_slide(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            ppt_p = Path(td) / 'bad.pptx'
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(4.0), Inches(1.0))
            tb1.text_frame.text = '제목\u00b7가운뎃점 테스트'
            tb2 = s1.shapes.add_textbox(Inches(1.1), Inches(1.05), Inches(4.0), Inches(1.0))
            tb2.text_frame.text = '겹치는 텍스트 박스'
            tb3 = s1.shapes.add_textbox(Inches(12.5), Inches(1.0), Inches(2.0), Inches(1.0))
            tb3.text_frame.text = '범위 초과 텍스트'
            prs.slides.add_slide(prs.slide_layouts[6])  # empty slide
            prs.save(str(ppt_p))

            geom = a93.inspect_pptx_geometry_and_fonts(ppt_p)
            self.assertGreaterEqual(geom['out_of_bounds_count'], 1)
            self.assertGreaterEqual(geom['text_overlap_count'], 1)
            self.assertEqual(geom['empty_slide_count'], 1)
            self.assertGreaterEqual(geom['middle_dot_hits'], 1)

    def test_invalidation_log_triggered_on_hash_change(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            ppt_p = td_p / 'clean.pptx'
            inv_log = td_p / 'QA_INVALIDATION.jsonl'
            prs = Presentation()
            s = prs.slides.add_slide(prs.slide_layouts[6])
            r = s.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(5.0), Inches(1.0)).text_frame.paragraphs[0].add_run()
            r.text = '깨끗한 슬라이드'
            r.font.name = 'Pretendard'
            prs.save(str(ppt_p))

            res = a93.render_and_critique_pptx(
                ppt_p,
                td_p / 'qa_out',
                invalidation_log=inv_log,
                prior_qa_sha256='0' * 64,
            )
            expected_status = 'VISUAL_RENDER_VERIFIED' if find_libreoffice() else 'STATIC_ONLY_UNVERIFIED'
            self.assertEqual(res['status'], expected_status, res)
            self.assertTrue(inv_log.is_file())
            self.assertIn('Source PPTX hash changed', inv_log.read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main()
