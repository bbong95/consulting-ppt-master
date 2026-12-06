"""Unit tests for APEX V7.1.0 Capability & Runtime Adapters (`apex95_runtime_adapters.py`)."""
from __future__ import annotations

import unittest

import apex95_runtime_adapters as a95


class Apex95RuntimeAdaptersTests(unittest.TestCase):
    def test_probe_runtime_capabilities_structure(self) -> None:
        caps = a95.probe_runtime_capabilities()
        self.assertEqual(caps['schema'], 'apex-runtime-capabilities-v71')
        for key in ('libreoffice', 'playwright_chromium', 'pymupdf', 'node_cli'):
            self.assertIn(key, caps['providers'])
            self.assertIn(caps['providers'][key]['status'], ('LOCAL_EXECUTABLE_READY', 'UNAVAILABLE'))
        for adapter in ('MotionHTMLPresenter', 'DesignProfileDirector', 'RenderCritic', 'OfficeRecalc', 'M365LiveStoreHost'):
            self.assertIn(adapter, caps['adapters'])
        # Live M365 Store host runtime must never be falsely marked passed locally
        self.assertEqual(caps['adapters']['M365LiveStoreHost']['mode'], 'UNVERIFIED_EXTERNAL_HOST')


if __name__ == '__main__':
    unittest.main()
