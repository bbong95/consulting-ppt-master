"""P0-04 / P0-07 Fail-Closed Gates, Template Lock & ZIP Security Tests (T-GATE-001..018, T-SEC-001..015)."""
from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apex82_proposal_deliverables_gate as a82
import apex86_visual_bridge as a86


def _minimal_gate_inputs(out_dir: Path) -> dict:
    """Create minimal valid artifacts on disk to test individual fail-closed gate overrides."""
    out_dir.mkdir(parents=True, exist_ok=True)
    # Minimal valid PPTX with Pretendard
    for name in ('01_detailed_technical_proposal.pptx', '03_bid_presentation.pptx'):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = '제안 내용'
        r.font.name = 'Pretendard'
        prs.save(str(out_dir / name))

    (out_dir / '04_offline_motion_deck.html').write_text(
        '<!doctype html><html><head><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; connect-src \'none\'"></head>'
        '<body><div id="slide-stage"></div><script>/* trace keyboard */</script></body></html>',
        encoding='utf-8',
    )
    (out_dir / '05_presenter_script.md').write_text('### Slide 1\n발표 대본\n', encoding='utf-8')
    return {
        'out_dir': str(out_dir),
        'rfp_analysis': {
            'project_overview': {'project_name': '테스트'},
            'as_is_status': {},
            'requirements': [{'req_id': 'REQ-001', 'name': '요구1'}],
            'deliverables': [],
            'technical_conditions': {},
            'contract_conditions': {},
            'evaluation_criteria': [{'id': 'EVAL-001', 'name': '항목1', 'weight': 100.0}],
            'writing_guidelines': {'has_explicit_volume_limit': True, 'max_pages': 30, 'max_presentation_minutes': 15},
            'constraints': {},
            'requirement_reconciliation': {'has_summary_table': True, 'summary_count': 1, 'detail_count': 1, 'reconciled': True},
            'ocr_required': False,
        },
        'proposal_doc': {
            'requirement_responses': [{'req_id': 'REQ-001', 'sections_10': {f's{i}': f'내용 {i}' for i in range(10)}}],
            'detailed_proposal_md': '상세 제안 내용',
        },
        'compliance': {
            'metrics': {'sub_coverage_pct': 100.0, 'orphan_reqs': []},
            'evaluation_mapping_table': [{'id': 'EVAL-001'}],
        },
        'eval_analysis': {'dummy_weights_used': False, 'hypothetical_weights_used': False},
        'red_team': {'checks_executed': True, 'critical_count': 0, 'high_count': 0, 'reviewer_type': 'INDEPENDENT_REVIEWER'},
        'external_refs_audit': {'verified': True},
        'kb_leak_scan': {'leaks': []},
        'design_pairing': {'primary_profile': 'D01'},
        'bid_audit': None,
        'render_qa_requested': True,
        'render_qa_result': {
            'bid_pptx_audit': {'status': 'STATIC_ONLY_UNVERIFIED'},
            'prop_pptx_audit': {'status': 'STATIC_ONLY_UNVERIFIED'},
            'html_3vp': {'status': 'PLAYWRIGHT_UNAVAILABLE'},
        },
    }


class FailClosedGateAndLockTests(unittest.TestCase):
    def test_p0_04_b4_none_bid_audit_must_not_pass(self) -> None:
        """T-GATE-001: Missing bid_audit (None) must NOT mark B4 as PASS."""
        with tempfile.TemporaryDirectory() as td:
            gi = _minimal_gate_inputs(Path(td))
            gi['bid_audit'] = None
            rep = a82.evaluate_proposal_release_gate(gi)
            self.assertNotEqual(rep['bid_gates_b1_b10']['B4']['status'], 'PASS')

    def test_p0_04_b7_none_wcag_must_not_pass(self) -> None:
        """T-GATE-002: Design pairing without verified WCAG result (None) must NOT mark B7 as PASS."""
        with tempfile.TemporaryDirectory() as td:
            gi = _minimal_gate_inputs(Path(td))
            gi['design_pairing'] = {'unknown_key': 'no_wcag_fields'}
            rep = a82.evaluate_proposal_release_gate(gi)
            self.assertNotEqual(rep['bid_gates_b1_b10']['B7']['status'], 'PASS')

    def test_p0_04_b10_partial_render_qa_must_not_pass(self) -> None:
        """T-GATE-004: Unverified/partial render QA must NOT mark B10 as PASS."""
        with tempfile.TemporaryDirectory() as td:
            gi = _minimal_gate_inputs(Path(td))
            rep = a82.evaluate_proposal_release_gate(gi)
            self.assertNotEqual(rep['bid_gates_b1_b10']['B10']['status'], 'PASS')

    def test_p0_04_g10_corrupt_zip_must_fail(self) -> None:
        """T-GATE-007 / T-SEC-013: Corrupt OOXML ZIP during post-write scan must FAIL G10, never pass silently."""
        with tempfile.TemporaryDirectory() as td:
            out = Path(td)
            gi = _minimal_gate_inputs(out)
            (out / 'corrupt_extra.xlsx').write_bytes(b'NOT_A_ZIP_CORRUPT_DATA')
            rep = a82.evaluate_proposal_release_gate(gi)
            self.assertIn(rep['gates_g1_g10']['G10']['status'], ('FAIL', 'BLOCKED'))
            self.assertFalse(rep['gates_g1_g10']['G10']['passed'])

    def test_p0_04_namespaced_gates_present(self) -> None:
        """T-GATE-010: Separate namespaces legacy.visual.*, proposal.*, security.* must exist."""
        with tempfile.TemporaryDirectory() as td:
            gi = _minimal_gate_inputs(Path(td))
            rep = a82.evaluate_proposal_release_gate(gi)
            self.assertIn('gates_namespaced', rep)
            ns = rep['gates_namespaced']
            self.assertIn('proposal.G1', ns)
            self.assertIn('proposal.B1', ns)
            self.assertIn('security.S1', ns)

    def test_p0_07_locked_run_only_template_rejects_append(self) -> None:
        """T-SEC-010: LOCKED_RUN_ONLY customer template must reject appending new slides in compose_diverse_deck_pptx."""
        with tempfile.TemporaryDirectory() as td:
            tpl = Path(td) / 'customer_locked.pptx'
            prs = Presentation()
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.save(str(tpl))
            out = Path(td) / 'out.pptx'
            specs = [{'slide_id': 'S1', 'archetype': 'cover_executive', 'title': '테스트'}]
            with self.assertRaises(ValueError):
                a86.compose_diverse_deck_pptx(
                    specs,
                    out,
                    template_pptx=tpl,
                    template_mode='LOCKED_RUN_ONLY',
                )


if __name__ == '__main__':
    unittest.main()
