"""Regression checks for fail-closed selectors and actual runtime probes."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from types import SimpleNamespace
import fitz
import apex95_runtime_adapters as runtime
import apex100_inspection_evidence as evidence

class StabilityTests(unittest.TestCase):
    def test_browser_launch_failure(self):
        with patch('subprocess.run', return_value=SimpleNamespace(returncode=1)):
            self.assertEqual(runtime.probe_runtime_capabilities()['providers']['playwright_chromium']['status'], 'UNAVAILABLE')

    def test_txt_selector_exact_and_missing(self):
        with tempfile.TemporaryDirectory() as t:
            root=Path(t); source=root/'input.txt'
            source.write_text('\n'.join(f'Line {i}' for i in range(1,12)),encoding='utf-8')
            with self.assertRaises(ValueError): evidence.capture_original(source,'line:99',root/'out')
            cap=evidence.capture_original(source,'line:1',root/'out')
            self.assertEqual(len(cap['extracted_lines']),1)
            self.assertEqual(cap['capture_kind'],'EXTRACTED_TEXT_PREVIEW')
            self.assertFalse(cap['native_visual_capture'])
            self.assertFalse(cap['redaction_visual_verified'])

    def test_pdf_selector_must_be_valid(self):
        with tempfile.TemporaryDirectory() as t:
            root=Path(t); source=root/'input.pdf'
            with fitz.open() as d:
                d.new_page().insert_text((20,30),'fixture');d.save(source)
            for invalid in ('garbage','notpage1','page:2'):
                with self.subTest(invalid=invalid),self.assertRaises(ValueError):
                    evidence.capture_original(source,invalid,root/'out')
            cap=evidence.capture_original(source,'page:1',root/'out')
            self.assertTrue(cap['native_visual_capture'])
            self.assertFalse(cap['redaction_visual_verified'])

    def test_missing_capture_file_or_hash_is_stale(self):
        with tempfile.TemporaryDirectory() as t:
            root=Path(t); source=root/'input.txt'; source.write_text('evidence',encoding='utf-8')
            cap=evidence.capture_original(source,'line:1',root/'out',criterion_id='REQ-01')
            self.assertTrue(evidence._check_capture_integrity(cap)[0])
            self.assertFalse(evidence._check_capture_integrity({**cap,'capture_sha256':''})[0])
            Path(cap['capture_path']).unlink()
            self.assertFalse(evidence._check_capture_integrity(cap)[0])
