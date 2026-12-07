"""Tests for apex76_layout_diversity: free layout solver, safe-zone synthesis,
alpha occlusion, glyph contrast, autonomous multi-step repair, 20+ node graphs,
orthogonal/parallel routing, security zones, DR failover, and real 60-slide diversity audit.
"""
from __future__ import annotations

import copy
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw

from apex56_integrity import save, sha
from apex56_scene import render, validate_scene
from apex76_layout_diversity import (
    analyze_deck_rhythm,
    analyze_glyph_contrast,
    audit_60_pattern_diversity,
    autonomous_repair_loop,
    block_layout_repetition,
    box_overlap,
    build_dr_failover_diagram,
    build_nested_security_zones,
    detect_alpha_occlusion,
    detect_image_label_anchors,
    generate_adaptive_grid,
    place_large_layered_graph,
    route_orthogonal_elbows,
    route_parallel_bidirectional_edges,
    solve_free_layout,
    synthesize_text_safe_zones,
)
from apex_platform import find_korean_font_file

SRC = ['SRC-76']


class TestGridAndFreeLayout(unittest.TestCase):
    def test_adaptive_grid_uniform_and_bento(self):
        uniform = generate_adaptive_grid([80, 180, 1120, 460], [f'Item {i}' for i in range(6)])
        self.assertEqual(len(uniform['cells']), 6)
        for i, a in enumerate(uniform['cells']):
            for b in uniform['cells'][i + 1:]:
                self.assertFalse(box_overlap(a['box'], b['box']))
        bento = generate_adaptive_grid(
            [80, 180, 1120, 460],
            [{'id': 'hero', 'weight': 3}, {'id': 's1', 'weight': 1}, {'id': 's2', 'weight': 1}, {'id': 's3', 'weight': 1}],
        )
        self.assertEqual(len(bento['cells']), 4)
        self.assertGreater(bento['cells'][0]['box'][2] * bento['cells'][0]['box'][3], bento['cells'][1]['box'][2] * bento['cells'][1]['box'][3])

    def test_adaptive_grid_rejects_impossible_min_size(self):
        with self.assertRaises(ValueError):
            generate_adaptive_grid([0, 0, 200, 100], [{'id': str(i)} for i in range(10)], min_cell_w=120, min_cell_h=70)

    def test_free_layout_solver_preserves_protected_and_resolves_overlap(self):
        elements = [
            {'id': 'fixed', 'box': [100, 200, 300, 140], 'protected': True},
            {'id': 'movable1', 'box': [150, 220, 260, 110], 'protected': False},
            {'id': 'movable2', 'box': [180, 240, 240, 100], 'protected': False},
        ]
        res = solve_free_layout(
            elements,
            region=[80, 180, 1120, 460],
            constraints={'avoid_boxes': [[800, 200, 300, 300]], 'relative_order': [('left_of', 'fixed', 'movable1')], 'min_gap': 12.0},
        )
        self.assertEqual(res['status'], 'SOLVED')
        self.assertEqual(res['residual_overlaps'], [])
        by_id = {e['id']: e['box'] for e in res['elements']}
        self.assertEqual(by_id['fixed'], [100, 200, 300, 140])
        self.assertGreaterEqual(by_id['movable1'][0], by_id['fixed'][0] + by_id['fixed'][2])
        self.assertFalse(box_overlap(by_id['movable1'], [800, 200, 300, 300]))
        self.assertFalse(box_overlap(by_id['movable1'], by_id['movable2']))

    def test_free_layout_reports_unsolvable(self):
        elements = [
            {'id': 'p1', 'box': [0, 0, 300, 200], 'protected': True},
            {'id': 'm1', 'box': [10, 10, 280, 180], 'min_size': [280, 180]},
        ]
        res = solve_free_layout(elements, region=[0, 0, 300, 200], constraints={'allow_resize': False})
        self.assertEqual(res['status'], 'UNSOLVABLE')


class TestRasterSafeZoneAndAnchors(unittest.TestCase):
    def _make_split_art(self) -> Image.Image:
        im = Image.new('RGB', (1280, 720), '#102A3B')
        dr = ImageDraw.Draw(im)
        # Busy high-contrast focal object on left-center.
        for x in range(180, 560, 14):
            for y in range(160, 560, 14):
                dr.rectangle([x, y, x + 7, y + 7], fill='#F5A623' if (x + y) % 28 == 0 else '#FFFFFF')
        return im

    def test_safe_zone_synthesis_picks_calm_region(self):
        im = self._make_split_art()
        rep = synthesize_text_safe_zones(im, min_zone_size=(260, 120))
        self.assertEqual(rep['status'], 'SAFE_ZONES_SYNTHESIZED')
        self.assertTrue(rep['safe_zones'])
        top = rep['safe_zones'][0]
        self.assertTrue(top['calm'])
        self.assertEqual(top['recommended_text_color'], '#FFFFFF')
        self.assertGreaterEqual(top['worst_case_contrast'], 4.5)
        # Ensure top safe zone avoids the busy textured patch [180..560, 160..560].
        self.assertFalse(box_overlap(top['box'], [200, 180, 320, 340]))

    def test_semantic_image_label_anchors_avoid_subject_and_each_other(self):
        im = self._make_split_art()
        rep = detect_image_label_anchors(
            im,
            labels=[
                {'id': 'L1', 'text': 'Primary Core Node', 'target_norm': (0.28, 0.42), 'source_ids': SRC},
                {'id': 'L2', 'text': 'Secondary Bus', 'target_norm': (0.30, 0.58), 'source_ids': SRC},
            ],
        )
        self.assertEqual(rep['status'], 'ANCHORS_DETECTED')
        self.assertEqual(len(rep['anchors']), 2)
        a, b = rep['anchors'][0], rep['anchors'][1]
        self.assertFalse(box_overlap(a['label_box'], b['label_box']))
        self.assertEqual(a['source_ids'], SRC)
        self.assertGreaterEqual(a['worst_case_contrast'], 4.5)


class TestRhythmAndRepetitionBlocker(unittest.TestCase):
    def test_rhythm_analyzer_flags_consecutive_repeat_and_monotony(self):
        fp_a = '1' * 200 + '0' * 56
        fp_b = '0' * 200 + '1' * 56
        rep_bad = analyze_deck_rhythm([
            {'layout': 'two-col', 'fingerprint': fp_a, 'span_count': 6},
            {'layout': 'two-col', 'fingerprint': fp_a, 'span_count': 6},
            {'layout': 'two-col', 'fingerprint': fp_a, 'span_count': 6},
        ])
        self.assertFalse(rep_bad['balanced'])
        self.assertTrue(rep_bad['consecutive_repeats'])
        self.assertTrue(rep_bad['monotony_runs'])

        fp_c = '01' * 128
        rep_ok = analyze_deck_rhythm([
            {'layout': 'hero', 'fingerprint': fp_a, 'span_count': 3},
            {'layout': 'matrix', 'fingerprint': fp_b, 'span_count': 12},
            {'layout': 'chart', 'fingerprint': fp_c, 'span_count': 7},
        ])
        self.assertTrue(rep_ok['balanced'])
        self.assertEqual(rep_ok['rhythm_score'], 100)

    def test_repetition_blocker_enforces_no_consecutive_or_similar(self):
        fp1 = '1' * 256
        fp2 = '0' * 256
        fp3 = '01' * 128
        cands = [
            [{'layout': 'A', 'fingerprint': fp1}, {'layout': 'B', 'fingerprint': fp2}],
            [{'layout': 'A', 'fingerprint': fp1}, {'layout': 'B', 'fingerprint': fp2}, {'layout': 'C', 'fingerprint': fp3}],
            [{'layout': 'A', 'fingerprint': fp1}, {'layout': 'C', 'fingerprint': fp3}],
        ]
        sel = block_layout_repetition(cands)
        self.assertEqual(sel['status'], 'PASS_NO_REPETITION')
        self.assertEqual(len(set(sel['selected_layouts'])), 3)

        blocked = block_layout_repetition([
            [{'layout': 'A', 'fingerprint': fp1}],
            [{'layout': 'A', 'fingerprint': fp1}],
        ])
        self.assertEqual(blocked['status'], 'BLOCKED_REPETITION_UNAVOIDABLE')


class TestAlphaOcclusionAndGlyphContrast(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory()
        self.r = Path(self.t.name)
        self.font = find_korean_font_file()

    def tearDown(self):
        self.t.cleanup()

    def test_alpha_occlusion_clears_nonrectangular_and_transparent_and_catches_real(self):
        # Diagonal polygon whose bbox covers text [100,100,200,50], while vertices sit at bottom-right.
        # Transparent PNG covering [80,80,300,120] with alpha=0 over text.
        png_path = self.r / 'overlay.png'
        im = Image.new('RGBA', (300, 120), (0, 0, 0, 0))
        im.save(png_path)
        els_clean = [
            {'id': 'txt1', 'type': 'text', 'layer': 'information', 'box': [100, 100, 200, 50], 'text': 'Clean Text', 'size': 22, 'color': '#14374D'},
            {'id': 'poly1', 'type': 'polygon', 'layer': 'information', 'points': [(90, 260), (350, 90), (350, 260)], 'fill': '#167E8B'},
            {'id': 'img1', 'type': 'image', 'layer': 'information', 'box': [80, 80, 300, 120], 'image_path': str(png_path)},
        ]
        #Wait: check polygon doesn't cross text at [100..300, 100..150]: line (90,260)-(350,90) at x=300 is y = 260 - (210/260)*170 = 122.7! Let's put polygon strictly below y=160 at x<=300, e.g. (90, 260), (380, 95), (380, 260) -> at x=300: y = 260 - (210/290)*165 = 140.5; better: (90, 280), (380, 280), (380, 95) -> at x=300: y = 280 - (210/290)*185 = 146; even cleaner: (90, 300), (420, 300), (420, 95) -> at x=300, y=160.6!
        els_clean[1]['points'] = [(90, 300), (420, 300), (420, 95)]
        rep_clean = detect_alpha_occlusion(els_clean, font_path=self.font)
        self.assertEqual(rep_clean['status'], 'PASS')
        self.assertEqual(rep_clean['occlusions'], [])
        self.assertTrue(rep_clean['bbox_false_positives_cleared'])

        els_occluded = [
            {'id': 'txt1', 'type': 'text', 'layer': 'semantic', 'box': [100, 100, 200, 50], 'text': 'Blocked Text', 'size': 22, 'color': '#14374D'},
            {'id': 'cover', 'type': 'rect', 'layer': 'information', 'box': [90, 90, 220, 70], 'fill': '#14374D', 'opacity': 0.9},
        ]
        rep_occ = detect_alpha_occlusion(els_occluded, font_path=self.font)
        self.assertEqual(rep_occ['status'], 'BLOCKED')
        self.assertEqual(rep_occ['occlusions'][0]['id'], 'txt1')
        self.assertGreater(rep_occ['occlusions'][0]['occluded_fraction'], 0.8)

    def test_glyph_contrast_passes_good_and_catches_low_contrast(self):
        im = Image.new('RGB', (1280, 720), '#FFFFFF')
        dr = ImageDraw.Draw(im)
        dr.rectangle([80, 300, 500, 420], fill='#D8E1E6')
        els = [
            {'id': 'good', 'type': 'text', 'box': [80, 80, 400, 60], 'text': 'High Contrast Title', 'size': 24, 'bold': True, 'color': '#14374D'},
            {'id': 'bad', 'type': 'text', 'box': [90, 320, 380, 50], 'text': 'Faint Low Contrast Body', 'size': 14, 'color': '#C5D0D6'},
        ]
        from apex76_layout_diversity import _load_pil_font
        for el in els:
            f = _load_pil_font(self.font, el['size'])
            dr.text((el['box'][0] + 2, el['box'][1] + 10), el['text'], fill=el['color'], font=f)
        rep = analyze_glyph_contrast(im, els, font_path=self.font)
        self.assertEqual(rep['status'], 'CONTRAST_FAIL')
        self.assertEqual([x['id'] for x in rep['failures']], ['bad'])
        self.assertGreaterEqual(rep['results'][0]['effective_contrast'], 4.5)

    def test_blank_render_does_not_certify_declared_contrast(self):
        im = Image.new('RGB', (1280, 720), '#FFFFFF')
        el = {'id': 'missing', 'type': 'text', 'box': [80, 80, 400, 60], 'text': 'Missing ink', 'size': 24, 'color': '#000000'}
        rep = analyze_glyph_contrast(im, [el], font_path=self.font)
        self.assertEqual(rep['status'], 'CONTRAST_FAIL')
        self.assertFalse(rep['results'][0]['raster_evidence_present'])


class TestAutonomousRepairLoop(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory()
        self.r = Path(self.t.name)
        self.font = find_korean_font_file()

    def tearDown(self):
        self.t.cleanup()

    def _base_scene(self, elements):
        return {
            'schema': 'apex-scene-v1',
            'canvas': [1280, 720],
            'font': 'Pretendard',
            'assets': {},
            'slides': [{'id': 's1', 'message': '가상 수리 시험 장표', 'source_ids': SRC, 'elements': [
                {'id': 'bg', 'type': 'rect', 'layer': 'master', 'box': [0, 0, 1280, 720], 'fill': '#FFFFFF'},
                {'id': 'title', 'type': 'text', 'layer': 'information', 'box': [80, 32, 1120, 72], 'text': '가상 수리 시험 장표', 'size': 28, 'bold': True, 'color': '#14374D', 'source_ids': SRC},
                *elements,
            ]}],
        }

    def test_repair_relayout_contrast_and_real_rerender(self):
        sc = self._base_scene([
            {'id': 'card1', 'type': 'rect', 'layer': 'semantic', 'box': [100, 200, 300, 120], 'fill': '#EDF4F6', 'color': '#14374D', 'text': '카드 A', 'size': 16, 'source_ids': SRC},
            {'id': 'card2', 'type': 'rect', 'layer': 'semantic', 'box': [140, 220, 300, 120], 'fill': '#EDF4F6', 'color': '#14374D', 'text': '카드 B', 'size': 16, 'source_ids': SRC},
            {'id': 'lowc', 'type': 'text', 'layer': 'information', 'box': [100, 420, 420, 60], 'text': '대비 불량 문구 검증', 'size': 15, 'color': '#EEF2F4', 'source_ids': SRC},
        ])
        rep = autonomous_repair_loop(sc, self.r / 'rep1', font_path=self.font, render_verify=True)
        self.assertEqual(rep['status'], 'REPAIRED_VERIFIED_REVIEW_ONLY', rep)
        self.assertEqual(rep['after_defect_count'], 0)
        self.assertTrue(rep['verification']['rendered'])
        self.assertEqual(rep['verification']['critical'], [])
        self.assertEqual(rep['verification']['text_errors'], [])
        self.assertEqual(rep['verification']['glyph_contrast_failures'], [])

    def test_repair_lossless_slide_split_preserves_all_text(self):
        # 8 dense cards at size 22 that overflow a single-slide grid until split across 2 slides.
        cards = [
            {'id': f'c{i}', 'type': 'text', 'layer': 'information', 'box': [80 + (i % 4) * 280, 190 + (i // 4) * 180, 220, 60],
             'text': f'단락 {i+1} 핵심 수치 42건 보존 및 상세 설명 문구 손실 없는 연속 분할 검증을 위한 다중 행 본문 데이터와 세부 근거 항목 전체 목록입니다 추가 상세 문구 포함', 'size': 22, 'color': '#14374D', 'source_ids': SRC, 'repair': {'allow': True, 'min_size': 22}}
            for i in range(8)
        ]
        sc = self._base_scene(cards)
        rep = autonomous_repair_loop(sc, self.r / 'rep_split', font_path=self.font, render_verify=False)
        self.assertEqual(rep['status'], 'REPAIRED_STATIC_REVIEW_ONLY', rep)
        self.assertFalse(rep['verification']['rendered'])
        self.assertTrue(any(a['step'] == 'slide_split' for a in rep['actions']))
        from apex56_integrity import load
        repaired = load(rep['repaired_scene_path'])
        self.assertEqual(len(repaired['slides']), 2)
        all_texts = {e['text'] for s in repaired['slides'] for e in s['elements'] if e.get('text')}
        for c in cards:
            self.assertIn(c['text'], all_texts)

    def test_repair_compression_and_bounded_size_adjust(self):
        sc = self._base_scene([
            {'id': 'sidebar', 'type': 'rect', 'layer': 'semantic', 'box': [80, 190, 120, 400], 'fill': '#14374D', 'color': '#FFFFFF', 'text': '고정', 'size': 16, 'protected': True, 'source_ids': SRC},
            {'id': 'comp', 'type': 'text', 'layer': 'information', 'box': [230, 210, 360, 44],
             'text': '매출 120억원 달성 및 비용 30% 절감 효과에 대한 상세한 연도별 분석 보고 문구입니다', 'size': 20, 'color': '#14374D', 'source_ids': SRC, 'repair': {'allow': True, 'min_size': 20}},
            {'id': 'sz', 'type': 'text', 'layer': 'information', 'box': [230, 340, 240, 44],
             'text': 'Bounded size adjust text', 'size': 24, 'color': '#14374D', 'source_ids': SRC, 'repair': {'allow': True, 'min_size': 12}},
        ])
        def _compress(el, limit):
            return '매출 120억원 비용 30% 절감'
        rep = autonomous_repair_loop(sc, self.r / 'rep_comp', font_path=self.font, render_verify=False, allow_compression=True, compression_fn=_compress)
        self.assertEqual(rep['status'], 'REPAIRED_CONTENT_REVIEW_REQUIRED', rep)
        self.assertTrue(rep['content_review_required'])
        self.assertTrue(any(a['step'] == 'compress' for a in rep['actions']))
        self.assertTrue(any(a['step'] == 'bounded_size_adjust' for a in rep['actions']))

    def test_repair_protected_element_fails_closed(self):
        sc = self._base_scene([
            {'id': 'prot', 'type': 'text', 'layer': 'information', 'box': [100, 220, 80, 26], 'text': 'Very long protected text that cannot fit', 'size': 22, 'color': '#14374D', 'protected': True, 'source_ids': SRC},
        ])
        rep = autonomous_repair_loop(sc, self.r / 'rep_prot', font_path=self.font, render_verify=False)
        self.assertEqual(rep['status'], 'BLOCKED')
        self.assertGreater(rep['after_defect_count'], 0)


class TestEnterpriseArchitectureEngines(unittest.TestCase):
    def test_24_node_layered_graph_no_overlap(self):
        nodes = [{'id': f'N{i:02d}', 'level': i // 6, 'label': f'Node {i}'} for i in range(24)]
        edges = [{'from': f'N{i:02d}', 'to': f'N{(i + 6):02d}'} for i in range(18)]
        # Add crossing edges to trigger barycenter crossing reduction.
        edges.append({'from': 'N00', 'to': 'N11'})
        edges.append({'from': 'N05', 'to': 'N06'})
        placed = place_large_layered_graph(nodes, edges)
        self.assertEqual(placed['node_count'], 24)
        self.assertGreater(placed['min_gap'], 0.0)
        boxes = list(placed['boxes'].values())
        for i, a in enumerate(boxes):
            for b in boxes[i + 1:]:
                self.assertFalse(box_overlap(a, b))

    def test_orthogonal_elbow_and_parallel_bidirectional_routing(self):
        boxes = {
            'A': [80, 260, 160, 80],
            'MID': [460, 230, 180, 140],
            'B': [900, 260, 160, 80],
        }
        edges = [
            {'from': 'A', 'to': 'B', 'directed': True},
            {'from': 'B', 'to': 'A', 'directed': True},
            {'from': 'A', 'to': 'B', 'directed': True},
        ]
        routed = route_parallel_bidirectional_edges(boxes, edges, lane_spacing=12.0)
        self.assertEqual(len(routed), 3)
        self.assertEqual(len({e['lane_offset'] for e in routed}), 3)
        for e in routed:
            self.assertEqual(e['obstructions'], 0, e)
            wps = e['waypoints']
            for p, q in zip(wps, wps[1:]):
                self.assertTrue(abs(p[0] - q[0]) < 0.05 or abs(p[1] - q[1]) < 0.05)
        # Also verify direct route_orthogonal_elbows avoids obstacle box MID.
        direct = route_orthogonal_elbows(boxes, [{'from': 'A', 'to': 'B', 'directed': True}])
        self.assertEqual(direct[0]['obstructions'], 0)

    def test_nested_security_zones_and_dr_failover_validate_and_render(self):
        zones = [
            {'id': 'ext', 'label': 'External Zone', 'trust': 'untrusted'},
            {'id': 'corp', 'label': 'Corporate Boundary', 'trust': 'internal'},
            {'id': 'dmz', 'label': 'DMZ Segment', 'trust': 'dmz', 'parent': 'corp'},
            {'id': 'dbz', 'label': 'Restricted Data Zone', 'trust': 'restricted', 'parent': 'corp'},
        ]
        znodes = [
            {'id': 'usr', 'zone': 'ext', 'label': 'Client Browser'},
            {'id': 'waf', 'zone': 'dmz', 'label': 'WAF / Proxy'},
            {'id': 'db', 'zone': 'dbz', 'label': 'Primary DB'},
        ]
        zedges = [
            {'from': 'usr', 'to': 'waf', 'directed': True},
            {'from': 'waf', 'to': 'db', 'directed': True},
            {'from': 'db', 'to': 'waf', 'directed': True},
        ]
        s_sec = build_nested_security_zones(zones, znodes, zedges, SRC)

        dr_states = [
            {'id': 'NORM', 'label': 'Primary Active', 'phase': 'primary', 'stage': 0},
            {'id': 'FAIL', 'label': 'DR Failover Active', 'phase': 'failover', 'stage': 1, 'critical': True},
            {'id': 'REC', 'label': 'Failback Sync Ready', 'phase': 'recovery', 'stage': 2},
        ]
        dr_trans = [
            {'from': 'NORM', 'to': 'FAIL', 'directed': True, 'label': 'RTO 15m Trigger'},
            {'from': 'FAIL', 'to': 'REC', 'directed': True, 'label': 'Replication Verified'},
            {'from': 'REC', 'to': 'NORM', 'directed': True, 'kind': 'failback', 'label': 'Planned Failback'},
        ]
        s_dr = build_dr_failover_diagram(dr_states, dr_trans, SRC)

        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            scene = {'schema': 'apex-scene-v1', 'canvas': [1280, 720], 'font': 'Pretendard', 'assets': {}, 'slides': [s_sec, s_dr]}
            validate_scene(scene, root)
            spec = root / 'arch.json'
            save(spec, scene)
            rr = render(spec, root / 'out')
            self.assertEqual(rr['status'], 'REVIEW_ONLY')


class TestSixtyPatternDiversityRealRender(unittest.TestCase):
    def test_60_pattern_diversity_zero_similarity_warnings(self):
        with tempfile.TemporaryDirectory() as td:
            rep = audit_60_pattern_diversity(Path(td) / 'audit60')
            self.assertEqual(rep['status'], 'PASS_ZERO_SIMILARITY', rep)
            self.assertEqual(rep['actual_render_pages'], 60)
            self.assertEqual(rep['pairs_checked'], 1770)
            self.assertEqual(rep['threshold'], 8)
            self.assertEqual(rep['similarity_warnings'], 0)
            self.assertEqual(rep['critical'], [])
            self.assertEqual(rep['text_errors'], [])
            self.assertGreater(rep['min_distance'], 8)


if __name__ == '__main__':
    unittest.main(verbosity=2)
