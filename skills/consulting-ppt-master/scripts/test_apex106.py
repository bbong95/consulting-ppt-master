import tempfile
import unittest
from pathlib import Path
import fitz
import apex100_inspection_evidence as eng

class EvidenceSelectorTests(unittest.TestCase):
    def test_invalid_text_selector_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'source.txt'; p.write_text('one\ntwo',encoding='utf-8')
            with self.assertRaises(ValueError): eng.capture_original(p,'line:99',Path(d)/'out')
            cap=eng.capture_original(p,'line:1',Path(d)/'out')
            self.assertEqual(cap['capture_kind'],'DERIVED_TEXT_CARD')
            self.assertFalse(cap['original_visual_evidence'])
    def test_invalid_pdf_selector_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/'source.pdf'
            with fitz.open() as doc:
                doc.new_page(); doc.save(p)
            with self.assertRaises(ValueError): eng.capture_original(p,'invalid',Path(d)/'out')
            cap=eng.capture_original(p,'page:1',Path(d)/'out')
            self.assertEqual(cap['capture_kind'],'ORIGINAL_PDF_PIXELS')
            self.assertTrue(cap['original_visual_evidence'])
if __name__=='__main__': unittest.main()
