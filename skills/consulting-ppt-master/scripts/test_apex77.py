"""Comprehensive offline & real file:// browser tests for APEX V6.0.0 HTML Runtime."""
from __future__ import annotations

import json
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path

from PIL import Image
from playwright.sync_api import sync_playwright

from apex_platform import find_chromium
from apex77_runtime_v6 import (
    ASSETS_APEX_DIR,
    LUCIAN_V60_PATH,
    SUPPORTED_D3_CHARTS,
    build_showcase_deck,
    compile_runtime_v6,
    compute_motion_score,
    infer_semantic_role,
    load_lucian_v60_registry,
    load_verified_vendor_bundles,
    verify_animation_completion_and_parity,
    verify_runtime_file_uri,
)


class VendorAndRegistryTests(unittest.TestCase):
    def test_vendor_manifest_and_sha256_verified(self) -> None:
        v = load_verified_vendor_bundles()
        self.assertEqual(v['d3_version'], '7.9.2')
        self.assertEqual(v['three_version'], '0.187.0')
        self.assertGreater(len(v['d3_code']), 200_000)
        self.assertGreater(len(v['three_code']), 500_000)

    def test_tampered_vendor_bundle_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tp = Path(td)
            for fn in ('vendor-v6-manifest.json', 'd3.v7.min.js', 'three.min.js'):
                (tp / fn).write_bytes((ASSETS_APEX_DIR / fn).read_bytes())
            (tp / 'd3.v7.min.js').write_text('// tampered', encoding='utf-8')
            with self.assertRaisesRegex(ValueError, 'SHA-256 mismatch'):
                load_verified_vendor_bundles(tp)

    def test_lucian_v60_registry_expanded_10_plus_mit(self) -> None:
        reg = load_lucian_v60_registry(LUCIAN_V60_PATH)
        comps = reg['components']
        self.assertGreaterEqual(len(comps), 10)
        ids = {c['id'] for c in comps}
        for req_id in ('447', '368', '042', '095', '170', '118', '204', '256', '312', '389', '415', '463'):
            self.assertIn(req_id, ids)
        for c in comps:
            self.assertEqual(c['license'], 'MIT')
            self.assertTrue(c['rationale'].strip())
            self.assertTrue(c['interactive_test'].strip())

    def test_lucian_non_mit_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            bad = Path(td) / 'reg.json'
            reg = json.loads(LUCIAN_V60_PATH.read_text(encoding='utf-8'))
            reg['components'][0]['license'] = 'GPL-3.0'
            bad.write_text(json.dumps(reg), encoding='utf-8')
            with self.assertRaisesRegex(ValueError, 'MIT'):
                load_lucian_v60_registry(bad)


class CompilerAndMotionGraphTests(unittest.TestCase):
    def test_compile_rejects_external_urls_and_prohibited_dots(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / 'bad.html'
            deck = build_showcase_deck()
            deck['assets']['ext'] = 'https://example.com/a.png'
            with self.assertRaisesRegex(ValueError, 'External network URL'):
                compile_runtime_v6(deck, out)

            deck2 = build_showcase_deck()
            deck2['slides'][0]['title'] = '금지된\u00b7가운뎃점'
            with self.assertRaisesRegex(ValueError, 'middle dot'):
                compile_runtime_v6(deck2, out)

    def test_compile_rejects_unsupported_chart_type(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            deck = build_showcase_deck()
            deck['slides'][1]['elements'][1]['chart']['type'] = 'unknown_3d_pie'
            with self.assertRaisesRegex(ValueError, 'Unsupported D3 v7 chart type'):
                compile_runtime_v6(deck, Path(td) / 'bad.html')

    def test_compile_embeds_strict_csp_and_escapes_script_tags(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / 'deck.html'
            deck = build_showcase_deck()
            deck['slides'][0]['notes'] = '테스트 </script><script>alert(1)</script>'
            res = compile_runtime_v6(deck, out)
            self.assertEqual(res['status'], 'COMPILED_OFFLINE_V6')
            html = out.read_text(encoding='utf-8')
            self.assertIn("connect-src 'none'", html)
            self.assertIn('\\u003c/script\\u003e', html)
            self.assertNotIn('<script src=', html)
            self.assertNotIn('<link rel="stylesheet" href="http', html)
            head_part = html.split('</head>', 1)[0]
            self.assertNotIn('https://', head_part)
            self.assertNotIn('http://', head_part)

    def test_semantic_motion_graph_unique_scores_per_slide(self) -> None:
        deck = build_showcase_deck()
        scores = [compute_motion_score(sl, i) for i, sl in enumerate(deck['slides'])]
        keys = [s['score']['uniqueness_key'] for s in scores]
        hashes = [s['score']['choreography_hash'] for s in scores]
        self.assertEqual(len(set(keys)), len(deck['slides']))
        self.assertEqual(len(set(hashes)), len(deck['slides']))
        for sc in scores:
            self.assertGreater(sc['score']['total_duration_ms'], 0)
            for tr in sc['tracks']:
                self.assertEqual(tr['final_opacity'], 1.0)

    def test_motion_role_inference_variants(self) -> None:
        self.assertEqual(infer_semantic_role({'requires_3d': True, 'elements': []}), '3d_topology')
        self.assertEqual(infer_semantic_role({'dr': True, 'elements': []}), 'failover_scenario')
        self.assertEqual(infer_semantic_role({'elements': [{'type': 'chart', 'chart': {'type': 'donut'}}]}), 'composition')
        self.assertEqual(infer_semantic_role({'elements': [{'type': 'chart', 'chart': {'type': 'line'}}]}), 'timeline')
        self.assertEqual(infer_semantic_role({'elements': [{'type': 'chart', 'chart': {'type': 'bar'}}]}), 'quantitative')
        self.assertEqual(infer_semantic_role({'elements': [{'type': 'connector'}]}), 'architecture')
        self.assertEqual(infer_semantic_role({'index': 0, 'elements': []}), 'opening')
        self.assertEqual(infer_semantic_role({'index': 3, 'elements': []}), 'decision')

    def test_apex_scene_v1_compatibility_with_local_image_asset(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tp = Path(td)
            img = tp / 'hero.png'
            Image.new('RGB', (120, 80), (16, 64, 96)).save(img)
            scene = {
                'schema': 'apex-scene-v1',
                'canvas': [1280, 720],
                'font': 'Pretendard',
                'assets': {'hero': {'path': 'hero.png'}},
                'slides': [
                    {
                        'id': 'S1',
                        'message': '로컬 PNG 자산 통합 검증',
                        'notes': '로컬 이미지 데이터 URI 인라인 확인',
                        'source_ids': ['SRC-1'],
                        'elements': [
                            {'id': 'e-img', 'layer': 'art', 'type': 'image', 'asset': 'hero', 'box': [40, 120, 400, 260], 'fit': 'cover', 'stage': 0},
                            {'id': 'e-msg', 'layer': 'information', 'type': 'text', 'box': [40, 40, 1100, 60], 'text': '로컬 PNG 자산 통합 검증', 'size': 22, 'bold': True, 'color': '#FFFFFF', 'source_ids': ['SRC-1'], 'stage': 1},
                        ],
                    }
                ],
            }
            out_html = tp / 'scene_v6.html'
            res = compile_runtime_v6(scene, out_html, asset_root=tp)
            self.assertEqual(res['slide_count'], 1)
            self.assertIn('data:image/png;base64,', out_html.read_text(encoding='utf-8'))


class RealBrowserFileUriTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp = tempfile.TemporaryDirectory()
        cls.tmp_path = Path(cls._tmp.name)
        cls.html_path = cls.tmp_path / 'showcase_v6.html'
        compile_runtime_v6(build_showcase_deck(), cls.html_path)
        cls.uri = cls.html_path.as_uri()

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp.cleanup()

    def test_real_file_uri_3_viewports_and_presenter_sync(self) -> None:
        vdir = self.tmp_path / 'verify_report'
        report = verify_runtime_file_uri(self.html_path, vdir)
        self.assertEqual(report['status'], 'PASS_FILE_URI_OFFLINE', msg=report['errors'])
        self.assertTrue(report['checks']['file_direct_open'])
        self.assertTrue(report['checks']['d3_version_7_9_2'])
        self.assertTrue(report['checks']['three_revision_187'])
        self.assertTrue(report['checks']['lucian_10_plus'])
        self.assertTrue(report['checks']['viewport_1440x900'])
        self.assertTrue(report['checks']['viewport_1024x768'])
        self.assertTrue(report['checks']['viewport_390x844'])
        self.assertTrue(report['checks']['presenter_broadcast_sync'])
        self.assertTrue(report['checks']['animation_completion_parity'])
        self.assertEqual(report['external_requests'], [])
        self.assertEqual(report['console_errors'], [])
        self.assertEqual(report['page_errors'], [])
        for vp in ('1440x900', '1024x768', '390x844', 'presenter'):
            self.assertTrue(Path(report['screenshots'][vp]).is_file())
        self.assertTrue((vdir / 'file_uri_verification_report.json').is_file())

    def test_all_8_d3_chart_types_rendered_and_tooltips(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                rendered_types: set[str] = set()
                for idx in range(6):
                    page.evaluate(f'window.__APEX_V6__.go({idx})')
                    page.wait_for_timeout(40)
                    charts = page.evaluate('window.__APEX_V6__.getChartStates()')
                    for c in charts:
                        self.assertGreater(c['marks'], 0, f'Chart {c["type"]} has 0 marks')
                        rendered_types.add(c['type'])
                for expected_type in SUPPORTED_D3_CHARTS:
                    self.assertIn(expected_type, rendered_types)

                # Verify hover/focus tooltip visibility on S02 bar mark
                page.evaluate('window.__APEX_V6__.go(1)')
                page.wait_for_timeout(40)
                page.locator('.a77-d3-chart .d3-mark').first.focus()
                page.wait_for_timeout(30)
                self.assertTrue(page.locator('#a77-chart-tooltip').is_visible())
                self.assertIn('ms', page.locator('#a77-chart-tooltip').text_content() or '')
            finally:
                ctx.close()
                b.close()

    def test_d3_animated_data_state_morphing(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='no-preference')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                page.evaluate('window.__APEX_V6__.go(1)')
                page.wait_for_timeout(60)
                before = page.evaluate('window.__APEX_V6__.getChartStates()[0]')
                self.assertEqual(before['state'], 'baseline')
                page.locator('#a77-morph-btn').click()
                page.wait_for_timeout(120)
                after = page.evaluate('window.__APEX_V6__.getChartStates()[0]')
                self.assertEqual(after['state'], 'peak')
                self.assertEqual(after['marks'], before['marks'])
            finally:
                ctx.close()
                b.close()

    def test_threejs_only_initialized_on_requires_3d_slides(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                # Non-3D slides should NOT initialize WebGL/Canvas 3D overlay
                for idx in range(5):
                    page.evaluate(f'window.__APEX_V6__.go({idx})')
                    self.assertTrue(page.locator('#a77-3d-overlay').is_hidden())
                    self.assertEqual(page.locator('#a77-3d-stage canvas').count(), 0)

                # Slide 6 (index 5) requires_3d=True
                page.evaluate('window.__APEX_V6__.go(5)')
                page.wait_for_timeout(60)
                self.assertTrue(page.locator('#a77-3d-overlay').is_visible())
                self.assertEqual(page.locator('#a77-3d-stage canvas').count(), 1)
                yaw0 = page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw')
                zoom0 = page.locator('#a77-3d-stage').get_attribute('data-orbit-zoom')
                page.locator('#a77-3d-stage').focus()
                page.keyboard.press('ArrowRight')
                page.keyboard.press('=')
                page.wait_for_timeout(40)
                self.assertNotEqual(page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw'), yaw0)
                self.assertNotEqual(page.locator('#a77-3d-stage').get_attribute('data-orbit-zoom'), zoom0)
                page.keyboard.press('0')
                self.assertEqual(page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw'), '0.480')
            finally:
                ctx.close()
                b.close()

    def test_threejs_2d_canvas_fallback_and_reduced_motion(self) -> None:
        deck = build_showcase_deck()
        deck['slides'][5]['force_2d_fallback'] = True
        fb_html = self.tmp_path / 'fallback_v6.html'
        compile_runtime_v6(deck, fb_html)
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(fb_html.as_uri(), wait_until='load')
                page.evaluate('window.__APEX_V6__.go(5)')
                page.wait_for_timeout(60)
                self.assertEqual(page.locator('#a77-3d-stage').get_attribute('data-three-backend'), 'canvas2d')
                # Verify auto-rotate stays paused under reduced-motion
                yaw_a = page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw')
                page.wait_for_timeout(120)
                yaw_b = page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw')
                self.assertEqual(yaw_a, yaw_b)
                # Explicit keyboard orbit still functions
                page.locator('#a77-3d-stage').focus()
                page.keyboard.press('ArrowLeft')
                self.assertNotEqual(page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw'), yaw_a)
            finally:
                ctx.close()
                b.close()

    def test_failover_and_before_after_scenario_simulation(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                page.evaluate('window.__APEX_V6__.go(5)')
                page.wait_for_timeout(40)
                tabs = page.locator('#a77-scenario-tabs .u204-tab')
                self.assertGreaterEqual(tabs.count(), 4)
                tabs.nth(2).click()  # Failover
                page.wait_for_timeout(40)
                self.assertEqual(tabs.nth(2).get_attribute('aria-selected'), 'true')
                self.assertIn('시나리오 전환', page.locator('#a77-live-announce').text_content() or '')
                # Primary node dimmed
                op = page.locator('g[data-id="s6-main"]').evaluate('e => Number(getComputedStyle(e).opacity)')
                self.assertLess(op, 0.5)

                # DR toggle button
                page.locator('#state').click()
                page.wait_for_timeout(40)
                self.assertIn('DR센터 단독 전환', page.locator('#dr-dynamic').text_content() or '')
            finally:
                ctx.close()
                b.close()

    def test_mobile_390x844_reflow_cards_and_zero_overflow(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 390, 'height': 844}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                for idx in range(6):
                    page.evaluate(f'window.__APEX_V6__.go({idx})')
                    page.wait_for_timeout(40)
                    overflow = page.evaluate('document.documentElement.scrollWidth <= window.innerWidth + 1')
                    self.assertTrue(overflow, f'Mobile overflow on slide {idx + 1}')
                    self.assertTrue(page.locator('#a77-reflow-cards').is_visible())
                    self.assertGreaterEqual(page.locator('#a77-reflow-cards .u256-card').count(), 1)
            finally:
                ctx.close()
                b.close()

    def test_wcag_aa_landmarks_skip_link_and_all_modals_focus_trap(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                self.assertEqual(page.locator('a.skip-link[href="#main-stage"]').count(), 1)
                self.assertEqual(page.locator('header[role="banner"]').count(), 1)
                self.assertEqual(page.locator('main[role="main"]').count(), 1)
                self.assertEqual(page.locator('#a77-live-announce[aria-live="polite"]').count(), 1)

                # Test all 4 dialogs: Search (#118), Sections (#042), Reading Notes (#368), Data Explorer (#095/#170)
                for trigger_id, dlg_id in (
                    ('a77-open', 'a77-search-dialog'),
                    ('a59-section-open', 'a59-sections'),
                    ('a57-reading-open', 'a57-reading'),
                ):
                    page.locator('#' + trigger_id).focus()
                    page.locator('#' + trigger_id).click()
                    page.wait_for_timeout(40)
                    self.assertTrue(page.locator('#' + dlg_id).evaluate('d => d.open'))
                    # Shift+Tab / Tab must stay inside dialog
                    for _ in range(4):
                        page.keyboard.press('Tab')
                        inside = page.evaluate(f'document.getElementById("{dlg_id}").contains(document.activeElement)')
                        self.assertTrue(inside, f'Focus escaped modal {dlg_id}')
                    page.keyboard.press('Escape')
                    page.wait_for_timeout(30)
                    self.assertFalse(page.locator('#' + dlg_id).evaluate('d => d.open'))
                    self.assertEqual(page.evaluate('document.activeElement?.id'), trigger_id)

                # Data explorer (#095) on slide 2 (index 1)
                page.evaluate('window.__APEX_V6__.go(1)')
                page.wait_for_timeout(40)
                page.locator('#a62-chart-open').focus()
                page.locator('#a62-chart-open').click()
                page.wait_for_timeout(40)
                self.assertTrue(page.locator('#a62-chart').evaluate('d => d.open'))
                page.locator('#a62-body .u095-b').first.click()
                self.assertIn('ms', page.locator('#a62-detail').text_content() or '')
                page.keyboard.press('Escape')
                self.assertEqual(page.evaluate('document.activeElement?.id'), 'a62-chart-open')
            finally:
                ctx.close()
                b.close()

    def test_motion_scrubber_pause_resume_seek_replay_and_parity(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='no-preference')
            page = ctx.new_page()
            try:
                page.goto(self.uri, wait_until='load')
                page.wait_for_timeout(50)
                st = page.evaluate('window.__APEX_V6__.getMotionState()')
                self.assertGreater(st['count'], 0)
                page.locator('#pause-motion').click()
                self.assertEqual(page.locator('#pause-motion').text_content(), '재생')
                page.locator('#motion-seek').evaluate("e => { e.value = 50; e.dispatchEvent(new Event('input', {bubbles: true})); }")
                page.wait_for_timeout(30)
                self.assertNotEqual(page.locator('#motion-time').text_content(), '0.0s')
                page.locator('#replay').click()
                page.wait_for_timeout(30)
                self.assertGreater(page.evaluate('window.__APEX_V6__.getMotionState().count'), 0)
            finally:
                ctx.close()
                b.close()

        parity = verify_animation_completion_and_parity(self.html_path)
        self.assertEqual(parity['status'], 'PASS', msg=parity['errors'])

    def test_localstorage_presenter_fallback_sync(self) -> None:
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=find_chromium(), args=['--no-sandbox'])
            ctx = b.new_context(offline=True, viewport={'width': 1280, 'height': 800})
            # Disable BroadcastChannel via init script to prove localStorage fallback works independently
            ctx.add_init_script('delete window.BroadcastChannel;')
            p1 = ctx.new_page()
            p2 = ctx.new_page()
            try:
                p1.goto(self.uri, wait_until='load')
                p2.goto(self.uri + '?mode=presenter', wait_until='load')
                p1.locator('#next').click()
                p2.wait_for_timeout(120)
                self.assertTrue((p2.locator('#presenter-slide-num').text_content() or '').startswith('2 /'))
            finally:
                ctx.close()
                b.close()


if __name__ == '__main__':
    unittest.main()
