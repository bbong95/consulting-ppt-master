"""Unit tests for APEX V7.1.0 Scene IR (`apex90_scene_ir.py`)."""
from __future__ import annotations

import unittest

import apex90_scene_ir as a90


class Apex90SceneIRTests(unittest.TestCase):
    def test_valid_scene_ir_and_hash(self) -> None:
        scene = a90.build_scene_ir(
            project_id='PRJ-01',
            source_manifest_sha256='a' * 64,
            scene_id='SC-001',
            governing_claim_id='CLM-001',
            claim_status='EXAMPLE',
            source_ids=['S01', 'S02'],
            requirement_ids=['REQ-01'],
            evaluation_ids=['EVAL-01'],
            profile_id='D73',
            pattern_id='P21',
            archetype='architecture_layered',
            entities=[
                {'id': 'E1', 'layer': 'L1', 'contains_text': False},
                {'id': 'E2', 'layer': 'L2', 'editable': True},
                {'id': 'E3', 'layer': 'L4', 'editable': True},
            ],
            edges=[{'source': 'E2', 'target': 'E3', 'relation': 'supports'}],
            data_sets=[{'id': 'DS1', 'unit': '%', 'example_data': True, 'values': [99.9]}],
        )
        res = a90.validate_scene_ir(scene)
        self.assertTrue(res['valid'], res['errors'])
        self.assertEqual(len(scene['scene_sha256']), 64)

    def test_rejects_text_in_l1_and_non_editable_l4(self) -> None:
        bad = a90.build_scene_ir(
            project_id='PRJ-01',
            source_manifest_sha256='b' * 64,
            scene_id='SC-BAD',
            governing_claim_id='CLM-BAD',
            claim_status='EXAMPLE',
            entities=[
                {'id': 'E1', 'layer': 'L1', 'contains_text': True},
                {'id': 'E2', 'layer': 'L4', 'editable': False},
            ],
            edges=[{'source': 'E2', 'target': 'MISSING'}],
            data_sets=[{'id': 'DS1', 'example_data': False}],
        )
        res = a90.validate_scene_ir(bad)
        self.assertFalse(res['valid'])
        errs = ' | '.join(res['errors'])
        self.assertIn('text-free', errs)
        self.assertIn('must remain editable', errs)
        self.assertIn('unknown entity', errs)
        self.assertIn('missing explicit unit', errs)
        self.assertIn('example_data=True', errs)

    def test_rejects_invalid_enums_and_duplicate_entities(self) -> None:
        bad = a90.build_scene_ir(
            project_id='PRJ-01',
            source_manifest_sha256='c' * 64,
            scene_id='SC-ENUM',
            governing_claim_id='CLM-ENUM',
            claim_status='INVALID_STATUS',
            review_state='INVALID_REVIEW',
            constraints={'template_mode': 'INVALID_MODE'},
            entities=[{'id': 'DUP', 'layer': 'L9'}, {'id': 'DUP', 'layer': 'L2'}],
        )
        res = a90.validate_scene_ir(bad)
        self.assertFalse(res['valid'])
        self.assertGreaterEqual(len(res['errors']), 5)


if __name__ == '__main__':
    unittest.main()
