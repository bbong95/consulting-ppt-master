"""Unit tests for APEX V7.1.0 Semantic Motion Runtime (`apex92_motion_runtime.py`)."""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import apex92_motion_runtime as a92


class Apex92MotionRuntimeTests(unittest.TestCase):
    def test_manifest_has_32_recipes_m01_to_m32(self) -> None:
        m = a92.get_motion_runtime_manifest()
        self.assertEqual(m['recipe_count'], 32)
        ids = [r['id'] for r in m['recipes']]
        self.assertEqual(ids[0], 'M01')
        self.assertEqual(ids[-1], 'M32')
        self.assertEqual(len(set(ids)), 32)

    def test_build_offline_gallery_html_has_zero_cdn_and_all_controls(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_html = Path(td) / 'motion_gallery.html'
            res = a92.build_motion_recipe_gallery_html(out_html, title='Test Motion Gallery')
            self.assertTrue(out_html.is_file())
            self.assertEqual(res['recipe_count'], 32)
            txt = out_html.read_text(encoding='utf-8')
            self.assertIn('Content-Security-Policy', txt)
            self.assertNotIn('<script src=', txt)
            self.assertNotIn('<link rel="stylesheet" href=', txt)
            self.assertNotIn('cdnjs.', txt)
            self.assertNotIn('cdn.jsdelivr.', txt)
            for ctrl in ('btn-prev', 'btn-next', 'btn-play', 'btn-replay', 'btn-motion-toggle', 'btn-webgl-fallback', 'seek-slider'):
                self.assertIn(ctrl, txt)


if __name__ == '__main__':
    unittest.main()
