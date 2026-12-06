"""Unit tests for APEX V7.1.0 Profile Compiler & Visual Catalog (`apex91_profile_compiler.py`, `apex83_design_profiles.py`)."""
from __future__ import annotations

import json
import unittest
from pathlib import Path

import apex83_design_profiles as a83

REFS_DIR = Path(__file__).resolve().parent.parent / 'references'


class Apex91ProfileCompilerTests(unittest.TestCase):
    def test_v71_catalog_preserves_72_and_adds_72_to_144(self) -> None:
        v70 = a83.load_catalog(include_v71=False)
        v71 = a83.load_catalog(include_v71=True)
        self.assertEqual(len(v70['categories']), 12)
        self.assertEqual(len(v70['profiles']), 72)
        self.assertEqual(len(v71['categories']), 24)
        self.assertEqual(len(v71['profiles']), 144)

        v70_ids = {p['id'] for p in v70['profiles']}
        v71_ids = {p['id'] for p in v71['profiles']}
        self.assertTrue(v70_ids.issubset(v71_ids))
        self.assertEqual(len({p['id'] for p in v71['profiles']}), 144)

    def test_432_source_bindings_and_registry(self) -> None:
        reg_path = REFS_DIR / 'design-sources' / 'registry.json'
        self.assertTrue(reg_path.is_file())
        reg = json.loads(reg_path.read_text(encoding='utf-8'))
        self.assertEqual(reg.get('source_count'), 38)
        self.assertEqual(len(reg.get('sources', [])), 38)

        prof_dir = REFS_DIR / 'design-sources' / 'profiles'
        prof_files = sorted(prof_dir.glob('D*.json'))
        self.assertEqual(len(prof_files), 144)
        total_bindings = 0
        for fp in prof_files:
            data = json.loads(fp.read_text(encoding='utf-8'))
            bindings = data.get('bindings', [])
            self.assertGreaterEqual(len(bindings), 3, fp.name)
            total_bindings += len(bindings)
        self.assertGreaterEqual(total_bindings, 432)


if __name__ == '__main__':
    unittest.main()
