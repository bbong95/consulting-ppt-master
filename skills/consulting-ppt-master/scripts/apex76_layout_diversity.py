"""V6.0 Layout Diversity, Free Constraint Solver, Pixel Occlusion/Contrast QA,
Autonomous Multi-Step Repair, Enterprise Graph Routing & 60-Pattern Audit.
"""
from __future__ import annotations

import collections
import copy
import heapq
import math
import tempfile
from pathlib import Path
from typing import Any, Callable

import numpy as np
from PIL import Image, ImageDraw, ImageFont

from apex56_charts import contrast as wcag_contrast, label_color, luminance
from apex56_integrity import numeric_tokens, output_text_check, save, sha
from apex56_scene import H as CANVAS_H, LAYERS, W as CANVAS_W, box_ok, render, validate_scene
from apex56_visual_qa import scan as visual_scan
from apex57_pipeline import render_pdf
from apex57_repair import measure as measure_text_fit
from apex58_patterns import CATALOG, compile_deck
from apex62_diversity import THRESHOLD as SIMILARITY_THRESHOLD, distance as fp_distance
from apex_platform import find_korean_font_file, find_libreoffice
from test_apex58 import pattern_fixture

NAVY = '#14374D'
INK = '#233D50'
TEAL = '#167E8B'
LIGHT = '#EDF4F6'
SLATE = '#5D7788'
WHITE = '#FFFFFF'
RULE = '#CAD9E0'


def _req(cond: bool, msg: str) -> None:
    if not cond:
        raise ValueError(msg)


def _rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    c = hex_color.lstrip('#')
    return (int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


def _rgb_to_hex(rgb: tuple[float, float, float] | np.ndarray) -> str:
    r, g, b = (max(0, min(255, int(round(v)))) for v in rgb[:3])
    return f'#{r:02X}{g:02X}{b:02X}'


def _wcag_lum_arr(rgb: np.ndarray) -> np.ndarray:
    v = np.asarray(rgb, dtype=np.float64) / 255.0
    lin = np.where(v <= 0.04045, v / 12.92, ((v + 0.055) / 1.055) ** 2.4)
    return lin[..., 0] * 0.2126 + lin[..., 1] * 0.7152 + lin[..., 2] * 0.0722


def _contrast_from_lums(l1: float, l2: float) -> float:
    lo, hi = (l1, l2) if l1 <= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def box_overlap(a: list[float], b: list[float], pad: float = 0.0) -> bool:
    """Return True if two [x, y, w, h] boxes overlap (expanded by pad)."""
    return (
        min(a[0] + a[2], b[0] + b[2]) + pad > max(a[0], b[0])
        and min(a[1] + a[3], b[1] + b[3]) + pad > max(a[1], b[1])
    )


def intersection_area(a: list[float], b: list[float]) -> float:
    """Return intersection area in square pixels between two [x, y, w, h] boxes."""
    w = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    h = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return w * h


def box_inside(inner: list[float], outer: list[float], tol: float = 0.01) -> bool:
    """Return True if inner box lies completely within outer box."""
    return (
        inner[0] >= outer[0] - tol
        and inner[1] >= outer[1] - tol
        and inner[0] + inner[2] <= outer[0] + outer[2] + tol
        and inner[1] + inner[3] <= outer[1] + outer[3] + tol
    )


def clamp_box(box: list[float], bounds: list[float]) -> list[float]:
    """Clamp [x, y, w, h] inside bounds [bx, by, bw, bh]."""
    bx, by, bw, bh = bounds
    x, y, w, h = box
    w = min(float(w), float(bw))
    h = min(float(h), float(bh))
    x = max(float(bx), min(float(x), float(bx + bw - w)))
    y = max(float(by), min(float(y), float(by + bh - h)))
    return [round(x, 2), round(y, 2), round(w, 2), round(h, 2)]


# ---------------------------------------------------------------------------
# 1. Adaptive Grid Generator & Constraint-Based Free Layout Solver (UPG-041..043)
# ---------------------------------------------------------------------------

def generate_adaptive_grid(
    bounds: list[float],
    items: list[dict[str, Any] | str],
    preferred_cols: int | None = None,
    min_cell_w: float = 120.0,
    min_cell_h: float = 70.0,
    gap_x: float = 20.0,
    gap_y: float = 18.0,
) -> dict[str, Any]:
    """Generate a non-overlapping adaptive grid (uniform or weighted bento) inside bounds."""
    _req(isinstance(bounds, list) and len(bounds) == 4 and bounds[2] > 0 and bounds[3] > 0, 'invalid grid bounds')
    _req(isinstance(items, list) and len(items) > 0, 'at least one grid item required')
    bx, by, bw, bh = [float(v) for v in bounds]
    norm_items: list[dict[str, Any]] = []
    for idx, it in enumerate(items):
        if isinstance(it, str):
            norm_items.append({'id': f'cell-{idx+1}', 'label': it, 'weight': 1})
        elif isinstance(it, dict):
            norm_items.append({'id': it.get('id', f'cell-{idx+1}'), 'weight': float(it.get('weight', 1)), **it})
        else:
            raise ValueError('invalid grid item')

    n = len(norm_items)
    has_spans = any(
        it.get('weight', 1) >= 2 or it.get('span_cols', 1) > 1 or it.get('span_rows', 1) > 1
        for it in norm_items
    )

    if has_spans:
        return _place_weighted_bento_grid(
            bx, by, bw, bh, norm_items, preferred_cols, min_cell_w, min_cell_h, gap_x, gap_y
        )

    candidates: list[tuple[float, int, int, float, float]] = []
    col_range = [preferred_cols] if preferred_cols is not None else list(range(1, min(n, 8) + 1))
    for cols in col_range:
        if cols < 1:
            continue
        rows = math.ceil(n / cols)
        cw = (bw - gap_x * (cols - 1)) / cols
        ch = (bh - gap_y * (rows - 1)) / rows
        if cw < min_cell_w or ch < min_cell_h:
            continue
        aspect = cw / max(1.0, ch)
        empty_slots = cols * rows - n
        # Prefer balanced aspect ratio (~2.0) and minimal orphan slots.
        score = abs(math.log(max(0.1, aspect) / 2.0)) + empty_slots * 0.45
        candidates.append((score, cols, rows, cw, ch))

    _req(bool(candidates), 'no adaptive grid satisfies minimum cell dimensions')
    _, cols, rows, cw, ch = min(candidates, key=lambda t: (t[0], t[1]))
    cells = []
    for idx, it in enumerate(norm_items):
        r, c = divmod(idx, cols)
        x = round(bx + c * (cw + gap_x), 2)
        y = round(by + r * (ch + gap_y), 2)
        cells.append({
            'id': it['id'],
            'box': [x, y, round(cw, 2), round(ch, 2)],
            'row': r,
            'col': c,
            'row_span': 1,
            'col_span': 1,
        })
    used_area = sum(c['box'][2] * c['box'][3] for c in cells)
    return {
        'cols': cols,
        'rows': rows,
        'cells': cells,
        'gutter': [gap_x, gap_y],
        'utilization': round(used_area / (bw * bh), 4),
    }


def _place_weighted_bento_grid(
    bx: float, by: float, bw: float, bh: float,
    items: list[dict[str, Any]],
    preferred_cols: int | None,
    min_cell_w: float, min_cell_h: float,
    gap_x: float, gap_y: float,
) -> dict[str, Any]:
    total_units = sum(
        int(it.get('span_cols', 2 if it.get('weight', 1) >= 3 else 1))
        * int(it.get('span_rows', 2 if it.get('weight', 1) >= 2 else 1))
        for it in items
    )
    col_choices = [preferred_cols] if preferred_cols else [2, 3, 4]
    best = None
    for cols in col_choices:
        if cols < 1:
            continue
        max_rows = max(2, math.ceil(total_units / cols) + 2)
        cw = (bw - gap_x * (cols - 1)) / cols
        if cw < min_cell_w:
            continue
        occ = [[False] * cols for _ in range(max_rows)]
        placed = []
        ok = True
        ordered = sorted(range(len(items)), key=lambda i: -float(items[i].get('weight', 1)))
        for idx in ordered:
            it = items[idx]
            cs = min(cols, int(it.get('span_cols', 2 if it.get('weight', 1) >= 3 else 1)))
            rs = int(it.get('span_rows', 2 if it.get('weight', 1) >= 2 else 1))
            spot = None
            for r in range(max_rows - rs + 1):
                for c in range(cols - cs + 1):
                    if all(not occ[rr][cc] for rr in range(r, r + rs) for cc in range(c, c + cs)):
                        spot = (r, c)
                        break
                if spot is not None:
                    break
            if spot is None:
                ok = False
                break
            r, c = spot
            for rr in range(r, r + rs):
                for cc in range(c, c + cs):
                    occ[rr][cc] = True
            placed.append((idx, r, c, rs, cs))
        if not ok:
            continue
        used_rows = max(r + rs for _, r, _, rs, _ in placed)
        ch = (bh - gap_y * (used_rows - 1)) / used_rows
        if ch < min_cell_h:
            continue
        empty = sum(1 for r in range(used_rows) for c in range(cols) if not occ[r][c])
        score = (empty, abs(cols - 3), used_rows)
        if best is None or score < best[0]:
            best = (score, cols, used_rows, cw, ch, placed)

    _req(best is not None, 'no bento grid satisfies minimum cell dimensions')
    _, cols, used_rows, cw, ch, placed = best
    by_idx = {}
    for idx, r, c, rs, cs in placed:
        x = round(bx + c * (cw + gap_x), 2)
        y = round(by + r * (ch + gap_y), 2)
        w = round(cs * cw + (cs - 1) * gap_x, 2)
        h = round(rs * ch + (rs - 1) * gap_y, 2)
        by_idx[idx] = {
            'id': items[idx]['id'],
            'box': [x, y, w, h],
            'row': r,
            'col': c,
            'row_span': rs,
            'col_span': cs,
        }
    cells = [by_idx[i] for i in range(len(items))]
    used_area = sum(c['box'][2] * c['box'][3] for c in cells)
    return {
        'cols': cols,
        'rows': used_rows,
        'cells': cells,
        'gutter': [gap_x, gap_y],
        'utilization': round(used_area / (bw * bh), 4),
    }


def solve_free_layout(
    elements: list[dict[str, Any]],
    canvas: tuple[float, float] = (CANVAS_W, CANVAS_H),
    region: list[float] | None = None,
    constraints: dict[str, Any] | None = None,
    max_iters: int = 80,
) -> dict[str, Any]:
    """Resolve collisions and enforce spatial constraints for free-form elements.

    Protected elements (protected=True) are never moved or resized.
    """
    constraints = constraints or {}
    min_gap = float(constraints.get('min_gap', 12.0))
    avoid_boxes = [list(b) for b in constraints.get('avoid_boxes', [])]
    relative = list(constraints.get('relative_order', []))
    allow_resize = bool(constraints.get('allow_resize', True))
    default_zone = list(region) if region is not None else [0.0, 0.0, float(canvas[0]), float(canvas[1])]

    out = copy.deepcopy(elements)
    by_id: dict[str, dict[str, Any]] = {}
    fixed_boxes: list[tuple[str, list[float]]] = [(f'avoid-{i}', b) for i, b in enumerate(avoid_boxes)]

    for idx, el in enumerate(out):
        eid = el.setdefault('id', f'el-{idx+1}')
        by_id[eid] = el
        if 'box' not in el:
            sh = el.get('size_hint', [220.0, 90.0])
            zx, zy, zw, zh = el.get('keep_in_zone', default_zone)
            el['box'] = [round(zx + (idx % 3) * 20, 2), round(zy + (idx // 3) * 20, 2), float(sh[0]), float(sh[1])]
        if el.get('protected'):
            fixed_boxes.append((eid, list(el['box'])))

    movable = [el for el in out if not el.get('protected')]
    for el in movable:
        zone = el.get('keep_in_zone', default_zone)
        el['box'] = clamp_box(el['box'], zone)

    orig_boxes = {el['id']: list(el['box']) for el in movable}
    placed_boxes: list[tuple[str, list[float]]] = list(fixed_boxes)
    iters = 0

    for el in movable:
        eid = el['id']
        zone = el.get('keep_in_zone', default_zone)
        cur = list(el['box'])
        min_w, min_h = el.get('min_size', [max(60.0, cur[2] * 0.65), max(32.0, cur[3] * 0.65)])

        def _conflicts(cand: list[float]) -> tuple[float, int]:
            ov_area = 0.0
            hits = 0
            for oid, ob in placed_boxes:
                if oid == eid:
                    continue
                if box_overlap(cand, ob, pad=min_gap - 0.5):
                    hits += 1
                    ex_ob = [ob[0] - min_gap, ob[1] - min_gap, ob[2] + 2 * min_gap, ob[3] + 2 * min_gap]
                    ov_area += intersection_area(cand, ex_ob)
            return ov_area, hits

        if _conflicts(cur)[1] > 0:
            best_cand = None
            best_score = None
            ox, oy, ow, oh = orig_boxes[eid]
            scales = (1.0, 0.9, 0.8, 0.72) if allow_resize else (1.0,)

            for sc in scales:
                w = max(min_w, ow * sc)
                h = max(min_h, oh * sc)
                if w > zone[2] or h > zone[3]:
                    continue
                cands: list[list[float]] = [clamp_box([cur[0], cur[1], w, h], zone)]
                # Push around every obstacle.
                for _, ob in placed_boxes:
                    cands.extend([
                        [ob[0] + ob[2] + min_gap, cur[1], w, h],
                        [ob[0] - w - min_gap, cur[1], w, h],
                        [cur[0], ob[1] + ob[3] + min_gap, w, h],
                        [cur[0], ob[1] - h - min_gap, w, h],
                    ])
                # Radial search inside zone.
                step_x = max(24.0, min(80.0, zone[2] / 12.0))
                step_y = max(20.0, min(70.0, zone[3] / 10.0))
                for ring in range(1, 8):
                    for ang_i in range(8):
                        ang = ang_i * math.pi / 4.0
                        cx = ox + ring * step_x * math.cos(ang)
                        cy = oy + ring * step_y * math.sin(ang)
                        cands.append([cx, cy, w, h])
                # Deterministic grid scan fallback inside zone.
                gx = zone[0]
                while gx + w <= zone[0] + zone[2] + 0.1:
                    gy = zone[1]
                    while gy + h <= zone[1] + zone[3] + 0.1:
                        cands.append([gx, gy, w, h])
                        gy += step_y
                    gx += step_x

                for raw in cands:
                    iters += 1
                    cand = clamp_box(raw, zone)
                    if not box_inside(cand, zone):
                        continue
                    ov_area, hits = _conflicts(cand)
                    rel_pen = _relative_penalty(eid, cand, by_id, relative, min_gap)
                    disp = math.hypot(cand[0] - ox, cand[1] - oy)
                    shrink_pen = (1.0 - sc) * 1000.0
                    score = (hits, round(ov_area, 2), rel_pen, round(shrink_pen + disp, 2))
                    if best_score is None or score < best_score:
                        best_score = score
                        best_cand = cand
                    if hits == 0 and rel_pen == 0 and sc == 1.0 and iters >= max_iters:
                        break
                if best_score is not None and best_score[0] == 0 and best_score[2] == 0:
                    break
            if best_cand is not None:
                el['box'] = [round(v, 2) for v in best_cand]
        placed_boxes.append((eid, list(el['box'])))

    residual = []
    for i, a in enumerate(out):
        for b in out[i + 1:]:
            if intersection_area(a['box'], b['box']) > 0.5:
                residual.append({'first': a['id'], 'second': b['id'], 'area': round(intersection_area(a['box'], b['box']), 2)})
        for j, av in enumerate(avoid_boxes):
            if not a.get('protected') and intersection_area(a['box'], av) > 0.5:
                residual.append({'first': a['id'], 'second': f'avoid-{j}', 'area': round(intersection_area(a['box'], av), 2)})

    rel_violations = [
        rel for rel in relative
        if rel[1] in by_id and rel[2] in by_id and _relative_pair_violated(rel, by_id[rel[1]]['box'], by_id[rel[2]]['box'], min_gap)
    ]
    moved_ids = [el['id'] for el in movable if el['box'] != orig_boxes[el['id']]]
    status = 'SOLVED' if not residual and not rel_violations else 'UNSOLVABLE'
    return {
        'status': status,
        'elements': out,
        'moved_ids': moved_ids,
        'residual_overlaps': residual,
        'relative_violations': rel_violations,
        'iterations': iters,
    }


def _relative_pair_violated(rel: tuple[str, str, str], a: list[float], b: list[float], gap: float) -> bool:
    op = rel[0]
    if op == 'left_of':
        return a[0] + a[2] + gap > b[0] + 0.5
    if op == 'above':
        return a[1] + a[3] + gap > b[1] + 0.5
    return False


def _relative_penalty(eid: str, cand: list[float], by_id: dict[str, dict[str, Any]], relative: list[tuple[str, str, str]], gap: float) -> float:
    pen = 0.0
    for op, u, v in relative:
        if u not in by_id or v not in by_id:
            continue
        ba = cand if eid == u else by_id[u]['box']
        bb = cand if eid == v else by_id[v]['box']
        if _relative_pair_violated((op, u, v), ba, bb, gap):
            pen += 5000.0
    return pen


# ---------------------------------------------------------------------------
# 2. Automatic Text Safe-Zone Synthesis & Semantic Label Anchors (UPG-033..034)
# ---------------------------------------------------------------------------

def _load_rgb_array(image_or_path: Image.Image | str | Path) -> np.ndarray:
    if isinstance(image_or_path, Image.Image):
        im = image_or_path.convert('RGB')
    else:
        with Image.open(image_or_path) as opened:
            im = opened.convert('RGB')
    return np.asarray(im, dtype=np.uint8)


def _image_energy_grid(arr: np.ndarray, grid_cols: int, grid_rows: int) -> dict[str, Any]:
    h, w, _ = arr.shape
    lum = _wcag_lum_arr(arr)
    dx = np.abs(np.diff(lum, axis=1, prepend=lum[:, :1]))
    dy = np.abs(np.diff(lum, axis=0, prepend=lum[:1, :]))
    grad = dx + dy

    # Border background median for saliency deviation.
    border = np.concatenate([arr[0, :, :], arr[-1, :, :], arr[:, 0, :], arr[:, -1, :]], axis=0)
    bg_med = np.median(border.astype(np.float64), axis=0)
    col_dist = np.linalg.norm(arr.astype(np.float64) - bg_med, axis=2) / 442.0

    ys = np.linspace(0, h, grid_rows + 1, dtype=int)
    xs = np.linspace(0, w, grid_cols + 1, dtype=int)
    cells = np.empty((grid_rows, grid_cols), dtype=object)
    sal_map = np.zeros((grid_rows, grid_cols), dtype=np.float64)

    for r in range(grid_rows):
        for c in range(grid_cols):
            y0, y1 = int(ys[r]), int(ys[r + 1])
            x0, x1 = int(xs[c]), int(xs[c + 1])
            sub_lum = lum[y0:y1, x0:x1]
            sub_grad = grad[y0:y1, x0:x1]
            sub_rgb = arr[y0:y1, x0:x1]
            sub_sal = 0.65 * float(sub_grad.mean()) + 0.35 * float(col_dist[y0:y1, x0:x1].mean())
            sal_map[r, c] = sub_sal
            cells[r, c] = {
                'px': (x0, y0, x1, y1),
                'mean_lum': float(sub_lum.mean()),
                'std_lum': float(sub_lum.std()),
                'p10_lum': float(np.percentile(sub_lum, 10)),
                'p90_lum': float(np.percentile(sub_lum, 90)),
                'edge': float(sub_grad.mean()),
                'mean_rgb': sub_rgb.reshape(-1, 3).mean(axis=0),
                'saliency': sub_sal,
            }
    return {'cells': cells, 'saliency': sal_map, 'xs': xs, 'ys': ys, 'lum': lum, 'size': (w, h)}


def _zone_contrast_stats(lum_patch: np.ndarray, rgb_patch: np.ndarray) -> dict[str, Any]:
    p10 = float(np.percentile(lum_patch, 10))
    p90 = float(np.percentile(lum_patch, 90))
    med_lum = float(np.median(lum_patch))
    mean_rgb = rgb_patch.reshape(-1, 3).mean(axis=0)

    white_worst = _contrast_from_lums(1.0, p90)
    dark_lum = luminance(NAVY)
    dark_worst = _contrast_from_lums(dark_lum, p10)

    if white_worst >= dark_worst:
        fg_hex, fg_lum, worst_bg = WHITE, 1.0, p90
        scrim_col, scrim_lum = '#0B1E2B', luminance('#0B1E2B')
    else:
        fg_hex, fg_lum, worst_bg = NAVY, dark_lum, p10
        scrim_col, scrim_lum = WHITE, 1.0

    worst_c = _contrast_from_lums(fg_lum, worst_bg)
    mean_c = _contrast_from_lums(fg_lum, med_lum)
    scrim_needed = worst_c < 4.5
    scrim_opacity = 0.0
    if scrim_needed:
        for alpha in (0.35, 0.45, 0.55, 0.65, 0.75, 0.85):
            blended = worst_bg * (1.0 - alpha) + scrim_lum * alpha
            if _contrast_from_lums(fg_lum, blended) >= 4.5:
                scrim_opacity = alpha
                break
        else:
            scrim_opacity = 0.85

    return {
        'mean_rgb': [int(round(v)) for v in mean_rgb],
        'mean_hex': _rgb_to_hex(mean_rgb),
        'recommended_text_color': fg_hex,
        'worst_case_contrast': round(worst_c, 2),
        'mean_contrast': round(mean_c, 2),
        'overlay_scrim_needed': scrim_needed,
        'scrim_color': scrim_col if scrim_needed else None,
        'scrim_opacity': scrim_opacity,
    }


def synthesize_text_safe_zones(
    image_or_path: Image.Image | str | Path,
    image_box: list[float] | tuple[float, float, float, float] = (0, 0, CANVAS_W, CANVAS_H),
    min_zone_size: tuple[float, float] = (220.0, 90.0),
    grid_cols: int = 16,
    grid_rows: int = 9,
    max_zones: int = 4,
) -> dict[str, Any]:
    """Identify calm low-entropy raster regions and synthesize WCAG-safe text zones."""
    arr = _load_rgb_array(image_or_path)
    info = _image_energy_grid(arr, grid_cols, grid_rows)
    cells = info['cells']
    xs, ys, lum = info['xs'], info['ys'], info['lum']
    im_w, im_h = info['size']
    bx, by, bw, bh = [float(v) for v in image_box]
    sx, sy = bw / im_w, bh / im_h

    calm = np.zeros((grid_rows, grid_cols), dtype=bool)
    for r in range(grid_rows):
        for c in range(grid_cols):
            st = cells[r, c]
            calm[r, c] = st['std_lum'] <= 0.10 and st['edge'] <= 0.08

    # Enumerate candidate rectangles from grid cells.
    raw_rects: list[tuple[float, int, int, int, int, bool]] = []
    for r0 in range(grid_rows):
        for c0 in range(grid_cols):
            for r1 in range(r0 + 1, grid_rows + 1):
                for c1 in range(c0 + 1, grid_cols + 1):
                    px0, py0 = int(xs[c0]), int(ys[r0])
                    px1, py1 = int(xs[c1]), int(ys[r1])
                    sw, sh = (px1 - px0) * sx, (py1 - py0) * sy
                    if sw < min_zone_size[0] or sh < min_zone_size[1]:
                        continue
                    is_calm = bool(calm[r0:r1, c0:c1].all())
                    sub_edges = [cells[r, c]['edge'] for r in range(r0, r1) for c in range(c0, c1)]
                    sub_stds = [cells[r, c]['std_lum'] for r in range(r0, r1) for c in range(c0, c1)]
                    avg_edge = float(np.mean(sub_edges))
                    avg_std = float(np.mean(sub_stds))
                    area_frac = (sw * sh) / (bw * bh)
                    if not is_calm and avg_edge > 0.25:
                        continue
                    # Prefer calm, sizable, well-proportioned zones (penalize spanning > 65% of full canvas).
                    size_score = min(area_frac, 0.45)
                    score = (1.0 if is_calm else 0.2) * (size_score * 10.0) / (0.04 + avg_edge + avg_std)
                    raw_rects.append((score, r0, c0, r1, c1, is_calm))

    # Fallback if image is highly textured everywhere.
    if not raw_rects:
        for r0 in range(grid_rows):
            for c0 in range(grid_cols):
                for r1 in range(r0 + 1, grid_rows + 1):
                    for c1 in range(c0 + 1, grid_cols + 1):
                        sw = (int(xs[c1]) - int(xs[c0])) * sx
                        sh = (int(ys[r1]) - int(ys[r0])) * sy
                        if sw >= min_zone_size[0] and sh >= min_zone_size[1]:
                            avg_edge = float(np.mean([cells[r, c]['edge'] for r in range(r0, r1) for c in range(c0, c1)]))
                            raw_rects.append((1.0 / (0.05 + avg_edge), r0, c0, r1, c1, False))

    raw_rects.sort(key=lambda t: -t[0])
    chosen: list[dict[str, Any]] = []
    chosen_boxes: list[list[float]] = []

    for score, r0, c0, r1, c1, is_calm in raw_rects:
        px0, py0, px1, py1 = int(xs[c0]), int(ys[r0]), int(xs[c1]), int(ys[r1])
        sbox = [round(bx + px0 * sx, 2), round(by + py0 * sy, 2), round((px1 - px0) * sx, 2), round((py1 - py0) * sy, 2)]
        if any(box_overlap(sbox, ob, pad=8.0) for ob in chosen_boxes):
            continue
        cstats = _zone_contrast_stats(lum[py0:py1, px0:px1], arr[py0:py1, px0:px1])
        chosen.append({
            'zone_id': f'safe-zone-{len(chosen)+1}',
            'box': sbox,
            'pixel_box': [px0, py0, px1 - px0, py1 - py0],
            'calm': is_calm,
            'edge_energy': round(float(np.mean([cells[r, c]['edge'] for r in range(r0, r1) for c in range(c0, c1)])), 4),
            'score': round(score, 3),
            **cstats,
        })
        chosen_boxes.append(sbox)
        if len(chosen) >= max_zones:
            break

    return {
        'status': 'SAFE_ZONES_SYNTHESIZED' if chosen else 'NO_SAFE_ZONE',
        'image_size': [im_w, im_h],
        'calm_fraction': round(float(calm.mean()), 4),
        'safe_zones': chosen,
    }


def detect_image_label_anchors(
    image_or_path: Image.Image | str | Path,
    labels: list[dict[str, Any]],
    image_box: list[float] | tuple[float, float, float, float] = (0, 0, CANVAS_W, CANVAS_H),
    avoid_boxes: list[list[float]] | None = None,
) -> dict[str, Any]:
    """Detect semantic label anchors on calm raster regions avoiding salient subject areas."""
    _req(isinstance(labels, list) and len(labels) > 0, 'at least one label required')
    arr = _load_rgb_array(image_or_path)
    info = _image_energy_grid(arr, 16, 9)
    sal = info['saliency']
    im_w, im_h = info['size']
    bx, by, bw, bh = [float(v) for v in image_box]
    sx, sy = bw / im_w, bh / im_h
    xs, ys, lum = info['xs'], info['ys'], info['lum']

    # Identify focal subject region (top saliency cells above 75th percentile if non-uniform).
    sal_thresh = max(0.06, float(np.percentile(sal, 75)))
    focal_cells = [(r, c) for r in range(9) for c in range(16) if sal[r, c] >= sal_thresh]
    if focal_cells:
        fx0 = bx + int(xs[min(c for _, c in focal_cells)]) * sx
        fy0 = by + int(ys[min(r for r, _ in focal_cells)]) * sy
        fx1 = bx + int(xs[max(c for _, c in focal_cells) + 1]) * sx
        fy1 = by + int(ys[max(r for r, _ in focal_cells) + 1]) * sy
        focal_box = [round(fx0, 2), round(fy0, 2), round(fx1 - fx0, 2), round(fy1 - fy0, 2)]
    else:
        focal_box = [round(bx + bw * 0.35, 2), round(by + bh * 0.35, 2), round(bw * 0.3, 2), round(bh * 0.3, 2)]

    occupied: list[list[float]] = [list(b) for b in (avoid_boxes or [])]
    anchors: list[dict[str, Any]] = []

    for idx, lbl in enumerate(labels):
        lid = lbl.get('id', f'anchor-{idx+1}')
        text = str(lbl.get('text', '')).strip()
        _req(bool(text), f'empty label text for {lid}')
        w = float(lbl.get('width', max(180.0, min(320.0, len(text) * 13.0 + 36.0))))
        h = float(lbl.get('height', 56.0))
        tn = lbl.get('target_norm')
        if tn is not None:
            ax = bx + float(tn[0]) * bw
            ay = by + float(tn[1]) * bh
        else:
            ax = focal_box[0] + focal_box[2] / 2.0
            ay = focal_box[1] + focal_box[3] / 2.0

        best = None
        step_x = max(30.0, (bw - w) / 14.0)
        step_y = max(24.0, (bh - h) / 10.0)
        cx = bx + 16.0
        while cx + w <= bx + bw - 16.0 + 0.1:
            cy = by + 16.0
            while cy + h <= by + bh - 16.0 + 0.1:
                cand = [round(cx, 2), round(cy, 2), round(w, 2), round(h, 2)]
                if any(box_overlap(cand, ob, pad=10.0) for ob in occupied):
                    cy += step_y
                    continue
                px0 = max(0, min(im_w - 1, int((cx - bx) / sx)))
                px1 = max(px0 + 1, min(im_w, int((cx + w - bx) / sx)))
                py0 = max(0, min(im_h - 1, int((cy - by) / sy)))
                py1 = max(py0 + 1, min(im_h, int((cy + h - by) / sy)))
                patch_lum = lum[py0:py1, px0:px1]
                std_l = float(patch_lum.std())
                focal_ov = intersection_area(cand, focal_box) / (w * h)
                dist = math.hypot((cx + w / 2.0) - ax, (cy + h / 2.0) - ay)
                cstats = _zone_contrast_stats(patch_lum, arr[py0:py1, px0:px1])
                score = (focal_ov > 0.05, std_l * 100.0 + focal_ov * 200.0 + dist * 0.25 - cstats['worst_case_contrast'] * 2.0)
                if best is None or score < best[0]:
                    best = (score, cand, cstats, std_l)
                cy += step_y
            cx += step_x

        _req(best is not None, f'no non-overlapping anchor placement for {lid}')
        _, box, cstats, std_l = best
        occupied.append(box)
        item = {
            'id': lid,
            'text': text,
            'anchor_point': [round(ax, 2), round(ay, 2)],
            'label_box': box,
            'std_lum': round(std_l, 4),
            **cstats,
        }
        if 'source_ids' in lbl:
            item['source_ids'] = list(lbl['source_ids'])
        anchors.append(item)

    return {
        'status': 'ANCHORS_DETECTED',
        'focal_subject_box': focal_box,
        'anchors': anchors,
    }


# ---------------------------------------------------------------------------
# 3. Deck-Level Visual Rhythm Analyzer & Repetition Blocker (UPG-037, 039, 040)
# ---------------------------------------------------------------------------

def _scene_slide_fingerprint(slide: dict[str, Any]) -> str:
    """Synthesize a deterministic 16x16 structural occupancy fingerprint for unrendered scenes."""
    grid = np.full((90, 160), 255.0, dtype=np.float64)
    for el in sorted(slide.get('elements', []), key=lambda e: LAYERS.get(e.get('layer', 'semantic'), 4)):
        box = el.get('box')
        if not box:
            continue
        x0 = max(0, min(160, int(box[0] / CANVAS_W * 160)))
        x1 = max(x0 + 1, min(160, int((box[0] + box[2]) / CANVAS_W * 160)))
        y0 = max(0, min(90, int(box[1] / CANVAS_H * 90)))
        y1 = max(y0 + 1, min(90, int((box[1] + box[3]) / CANVAS_H * 90)))
        fill = el.get('fill')
        if fill:
            rgb = _rgb_tuple(fill)
            gray = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
            grid[y0:y1, x0:x1] = gray
        elif el.get('text'):
            grid[y0:y1, x0:x1] = np.minimum(grid[y0:y1, x0:x1], 170.0)
    im = Image.fromarray(grid.astype(np.uint8), mode='L').resize((16, 16))
    arr = np.asarray(im, dtype=np.float64)
    return ''.join('1' if v > arr.mean() else '0' for v in arr.flatten())


def analyze_deck_rhythm(slides: list[dict[str, Any]], threshold: int = SIMILARITY_THRESHOLD) -> dict[str, Any]:
    """Analyze consecutive repetition, pairwise similarity, and density/contrast rhythm."""
    _req(isinstance(slides, list) and len(slides) > 0, 'at least one slide required')
    fps: list[str] = []
    layouts: list[str | None] = []
    densities: list[int] = []
    dark_ratios: list[float] = []

    for s in slides:
        fp = s.get('fingerprint') or _scene_slide_fingerprint(s)
        fps.append(fp)
        layouts.append(s.get('layout') or s.get('pattern'))
        densities.append(int(s.get('span_count', len(s.get('elements', [])))))
        dark_ratios.append(round(fp.count('0') / 256.0, 4))

    consecutive_repeats = []
    similar_pairs = []
    for i in range(len(slides)):
        for j in range(i + 1, len(slides)):
            dist = fp_distance(fps[i], fps[j])
            same_layout = layouts[i] is not None and layouts[i] == layouts[j]
            if dist <= threshold:
                similar_pairs.append({'slides': [i + 1, j + 1], 'distance': dist})
            if j == i + 1 and (same_layout or dist <= threshold):
                consecutive_repeats.append({
                    'slides': [i + 1, j + 1],
                    'layout': layouts[i],
                    'distance': dist,
                    'reason': 'same_layout' if same_layout else 'low_perceptual_distance',
                })

    monotony_runs = []
    if len(slides) >= 3:
        run_start = 0
        for i in range(1, len(slides)):
            same_dark = abs(dark_ratios[i] - dark_ratios[i - 1]) < 0.04
            same_dens = abs(densities[i] - densities[i - 1]) <= 2
            if not (same_dark and same_dens):
                if i - run_start >= 3:
                    monotony_runs.append({'start_slide': run_start + 1, 'end_slide': i})
                run_start = i
        if len(slides) - run_start >= 3:
            monotony_runs.append({'start_slide': run_start + 1, 'end_slide': len(slides)})

    score = max(0, min(100, 100 - 15 * len(consecutive_repeats) - 10 * len(similar_pairs) - 8 * len(monotony_runs)))
    return {
        'slide_count': len(slides),
        'threshold': threshold,
        'rhythm_score': score,
        'consecutive_repeats': consecutive_repeats,
        'similar_pairs': similar_pairs,
        'monotony_runs': monotony_runs,
        'dark_ratios': dark_ratios,
        'densities': densities,
        'balanced': not consecutive_repeats and not similar_pairs and not monotony_runs,
    }


def block_layout_repetition(
    candidates_by_slide: list[list[dict[str, Any]]],
    threshold: int = SIMILARITY_THRESHOLD,
    max_consecutive_same: int = 1,
    beam_width: int = 48,
) -> dict[str, Any]:
    """Select per-slide layouts while hard-blocking consecutive repeats and similarity <= threshold."""
    _req(isinstance(candidates_by_slide, list) and len(candidates_by_slide) > 0, 'candidates_by_slide required')
    _req(max_consecutive_same >= 1, 'max_consecutive_same must be >= 1')

    beam: list[tuple[tuple[int, int, int], tuple[str, ...], tuple[str, ...], int]] = [
        ((0, 0, 0), (), (), 0)
    ]
    for s_idx, cands in enumerate(candidates_by_slide):
        _req(isinstance(cands, list) and len(cands) > 0, f'slide {s_idx+1} has no candidates')
        nxt = []
        for cost, chosen_layouts, chosen_fps, run_len in beam:
            for c in cands:
                lay = str(c['layout'])
                fp = str(c['fingerprint'])
                fp_distance(fp, fp)
                local_w = int(c.get('local_warnings', 0))
                new_run = (run_len + 1) if (chosen_layouts and chosen_layouts[-1] == lay) else 1
                if new_run > max_consecutive_same:
                    continue
                sim_hits = sum(1 for prev_fp in chosen_fps if fp_distance(prev_fp, fp) <= threshold)
                nxt.append((
                    (cost[0] + local_w, cost[1] + sim_hits, cost[2] + (1 if new_run > 1 else 0)),
                    chosen_layouts + (lay,),
                    chosen_fps + (fp,),
                    new_run,
                ))
        if not nxt:
            return {
                'status': 'BLOCKED_REPETITION_UNAVOIDABLE',
                'slide_index': s_idx + 1,
                'threshold': threshold,
                'selected_layouts': [],
            }
        nxt.sort(key=lambda t: (t[0], t[1]))
        beam = nxt[:beam_width]

    best_cost, best_layouts, best_fps, _ = beam[0]
    if best_cost[1] > 0:
        return {
            'status': 'BLOCKED_SIMILARITY_VIOLATION',
            'threshold': threshold,
            'similar_pairs': best_cost[1],
            'selected_layouts': list(best_layouts),
        }
    return {
        'status': 'PASS_NO_REPETITION',
        'threshold': threshold,
        'selected_layouts': list(best_layouts),
        'fingerprints': list(best_fps),
        'local_warnings': best_cost[0],
        'similar_pairs': best_cost[1],
    }


# ---------------------------------------------------------------------------
# 4. Alpha-Composited Pixel Occlusion & Glyph WCAG Contrast (UPG-081, UPG-083)
# ---------------------------------------------------------------------------

def _load_pil_font(font_path: str | None, pt_size: float) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    fp = font_path or find_korean_font_file()
    px_size = max(8, int(round(pt_size * 4.0 / 3.0)))
    return ImageFont.truetype(fp, px_size)


def _rasterize_element_alpha(
    el: dict[str, Any],
    w: int,
    h: int,
    font_path: str | None,
    base_dir: Path | None = None,
    assets: dict[str, Any] | None = None,
) -> tuple[np.ndarray, bool]:
    """Rasterize an element's true alpha mask (0..1) and whether it carries foreground content."""
    t = el.get('type')
    opacity = float(el.get('opacity', 1.0))
    mask = Image.new('L', (w, h), 0)
    draw = ImageDraw.Draw(mask)
    is_fg = False

    if t == 'rect':
        b = el['box']
        if el.get('fill'):
            draw.rectangle([b[0], b[1], b[0] + b[2], b[1] + b[3]], fill=int(round(255 * opacity)))
        elif el.get('stroke'):
            draw.rectangle([b[0], b[1], b[0] + b[2], b[1] + b[3]], outline=int(round(255 * opacity)), width=max(1, int(round(el.get('width', 1)))))
        if el.get('text'):
            _draw_text_mask(draw, el, font_path)
            is_fg = True
    elif t == 'ellipse':
        b = el['box']
        if el.get('fill'):
            draw.ellipse([b[0], b[1], b[0] + b[2], b[1] + b[3]], fill=int(round(255 * opacity)))
        elif el.get('stroke'):
            draw.ellipse([b[0], b[1], b[0] + b[2], b[1] + b[3]], outline=int(round(255 * opacity)), width=max(1, int(round(el.get('width', 1)))))
        if el.get('text'):
            _draw_text_mask(draw, el, font_path)
            is_fg = True
    elif t == 'polygon':
        pts = [tuple(p) for p in el['points']]
        if el.get('fill'):
            draw.polygon(pts, fill=int(round(255 * opacity)))
        elif el.get('stroke'):
            draw.polygon(pts, outline=int(round(255 * opacity)))
    elif t == 'text':
        _draw_text_mask(draw, el, font_path)
        is_fg = True
    elif t == 'image':
        b = el['box']
        img_path = el.get('image_path')
        if not img_path and assets and el.get('asset') in assets:
            ap = assets[el['asset']]['path']
            img_path = str((base_dir / ap) if base_dir else Path(ap))
        if img_path and Path(img_path).is_file():
            with Image.open(img_path) as im:
                rgba = im.convert('RGBA').resize((max(1, int(round(b[2]))), max(1, int(round(b[3])))))
                alpha_band = rgba.split()[3]
                if opacity < 1.0:
                    alpha_band = alpha_band.point(lambda p: int(round(p * opacity)))
                mask.paste(alpha_band, (int(round(b[0])), int(round(b[1]))))
        else:
            draw.rectangle([b[0], b[1], b[0] + b[2], b[1] + b[3]], fill=int(round(255 * opacity)))
    return np.asarray(mask, dtype=np.float32) / 255.0, is_fg


def _draw_text_mask(draw: ImageDraw.ImageDraw, el: dict[str, Any], font_path: str | None) -> None:
    txt = el.get('text', '')
    if not txt:
        return
    b = el['box']
    font = _load_pil_font(font_path, float(el.get('size', 14)))
    align = el.get('align', 'left')
    max_w = max(1.0, b[2] - 4.0)
    wrapped: list[str] = []
    for para in txt.split('\n'):
        line = ''
        for word in para.split(' '):
            cand = (line + ' ' + word).strip()
            if font.getlength(cand) <= max_w:
                line = cand
            elif not line:
                wrapped.append(word)
            else:
                wrapped.append(line)
                line = word
        if line or not para:
            wrapped.append(line)
    line_h = max(12.0, float(el.get('size', 14)) * 4.0 / 3.0 * 1.1)
    total_h = len(wrapped) * line_h
    start_y = b[1] + max(0.0, (b[3] - total_h) / 2.0)
    for li, line in enumerate(wrapped):
        tw = font.getlength(line)
        if align == 'center':
            tx = b[0] + max(0.0, (b[2] - tw) / 2.0)
        elif align == 'right':
            tx = b[0] + max(0.0, b[2] - tw - 2.0)
        else:
            tx = b[0] + 2.0
        ty = start_y + li * line_h
        if ty >= b[1] + b[3]:
            break
        draw.text((tx, ty), line, fill=255, font=font)


def detect_alpha_occlusion(
    elements: list[dict[str, Any]],
    canvas: tuple[int, int] = (CANVAS_W, CANVAS_H),
    base_dir: Path | str | None = None,
    assets: dict[str, Any] | None = None,
    font_path: str | None = None,
) -> dict[str, Any]:
    """Perform true pixel-level alpha-composited occlusion analysis across paint layers."""
    w, h = int(canvas[0]), int(canvas[1])
    bdir = Path(base_dir) if base_dir else None
    ordered = sorted(elements, key=lambda e: LAYERS.get(e.get('layer', 'semantic'), 4))
    masks: list[tuple[dict[str, Any], np.ndarray, bool]] = []
    for el in ordered:
        m, is_fg = _rasterize_element_alpha(el, w, h, font_path, bdir, assets)
        masks.append((el, m, is_fg))

    occlusions = []
    bbox_false_positives = []
    for idx, (el, fg_mask, is_fg) in enumerate(masks):
        if not is_fg:
            continue
        fg_pixels = fg_mask > 0.2
        fg_count = int(fg_pixels.sum())
        if fg_count == 0:
            continue
        # Composite upper-layer opacity only at fg_pixels.
        rem_trans = np.ones(fg_count, dtype=np.float32)
        occluders = []
        bbox_hits = []
        eb = el.get('box')
        for upper_el, up_mask, _ in masks[idx + 1:]:
            if eb and upper_el.get('box') and box_overlap(eb, upper_el['box']):
                bbox_hits.append(upper_el['id'])
            up_alpha = up_mask[fg_pixels]
            if float(up_alpha.max()) > 0.05:
                rem_trans *= (1.0 - up_alpha)
                occluders.append(upper_el['id'])
        cover_alpha = 1.0 - rem_trans
        occ_frac = float((cover_alpha > 0.15).mean())
        max_cov = float(cover_alpha.max())
        if occ_frac >= 0.01:
            occlusions.append({
                'id': el['id'],
                'text': el.get('text', ''),
                'occluded_fraction': round(occ_frac, 4),
                'max_cover_alpha': round(max_cov, 4),
                'occluding_ids': occluders,
                'severity': 'BLOCKER' if occ_frac >= 0.10 else 'WARNING',
            })
        elif bbox_hits:
            bbox_false_positives.append({'id': el['id'], 'bbox_overlapped_by': bbox_hits})

    return {
        'status': 'BLOCKED' if any(o['severity'] == 'BLOCKER' for o in occlusions) else 'PASS',
        'occlusions': occlusions,
        'bbox_false_positives_cleared': bbox_false_positives,
    }


def analyze_glyph_contrast(
    rendered_image: Image.Image | str | Path,
    text_elements: list[dict[str, Any]],
    font_path: str | None = None,
    canvas: tuple[float, float] = (CANVAS_W, CANVAS_H),
) -> dict[str, Any]:
    """Measure actual glyph/background pixel WCAG contrast on a rendered slide image."""
    arr = _load_rgb_array(rendered_image)
    im_h, im_w, _ = arr.shape
    sx, sy = im_w / float(canvas[0]), im_h / float(canvas[1])
    lum_img = _wcag_lum_arr(arr)

    results = []
    failures = []
    for el in text_elements:
        txt = el.get('text')
        b = el.get('box')
        if not txt or not b:
            continue
        size = float(el.get('size', 14))
        bold = bool(el.get('bold', False))
        limit = 3.0 if (size >= 18.0 or (bold and size >= 14.0)) else 4.5

        x0 = max(0, int(math.floor(b[0] * sx)))
        y0 = max(0, int(math.floor(b[1] * sy)))
        x1 = min(im_w, int(math.ceil((b[0] + b[2]) * sx)))
        y1 = min(im_h, int(math.ceil((b[1] + b[3]) * sy)))
        if x1 <= x0 + 2 or y1 <= y0 + 2:
            continue

        # Rasterize expected glyph mask at rendered image scale.
        pw, ph = x1 - x0, y1 - y0
        gmask_im = Image.new('L', (pw, ph), 0)
        gdraw = ImageDraw.Draw(gmask_im)
        scaled_el = {**el, 'box': [0.0, 0.0, float(pw), float(ph)], 'size': size * ((sx + sy) / 2.0)}
        _draw_text_mask(gdraw, scaled_el, font_path)
        gmask = np.asarray(gmask_im, dtype=np.uint8) > 80

        patch_lum = lum_img[y0:y1, x0:x1]
        patch_rgb = arr[y0:y1, x0:x1]
        fg_hex = el.get('color') or INK
        fg_lum = luminance(fg_hex)
        # Renderers can shift glyphs relative to a PIL mask (font metrics, hinting,
        # antialiasing). Locate observed near-foreground core pixels within the
        # text element's own box instead of certifying synthetic mask pixels.
        # This remains a raster screen; text identity is checked separately.
        target_rgb = np.asarray(_rgb_tuple(fg_hex), dtype=np.int16)
        core = np.max(np.abs(patch_rgb.astype(np.int16) - target_rgb), axis=2) <= 24
        expected_count = int(gmask.sum())
        core_count = int(core.sum())
        required_core = max(4, min(32, math.ceil(expected_count * 0.03)))
        # Exclude observed strokes and their immediate antialiasing fringe from
        # background samples. Do not substitute a declared color for missing ink.
        bg_mask = ~_dilate_bool(core, 3)
        bg_pixels = patch_lum[bg_mask]
        has_evidence = expected_count >= 4 and core_count >= required_core and bg_pixels.size >= 6
        if has_evidence:
            measured_fg_lum = float(np.median(patch_lum[core]))
            med_bg = float(np.median(bg_pixels))
            # Background nearest the foreground luminance is the adverse case.
            low_bg, high_bg = (float(np.percentile(bg_pixels, q)) for q in (10, 90))
            worst_bg = min(max(fg_lum, low_bg), high_bg)
            med_ratio = _contrast_from_lums(measured_fg_lum, med_bg)
            worst_ratio = _contrast_from_lums(fg_lum, worst_bg)
            effective_ratio = min(med_ratio, worst_ratio)
        else:
            med_bg = float(np.median(patch_lum))
            med_ratio = worst_ratio = effective_ratio = 1.0

        rec = {
            'id': el.get('id', ''),
            'text': txt,
            'size': size,
            'limit': limit,
            'median_contrast': round(med_ratio, 2),
            'worst_case_contrast': round(worst_ratio, 2),
            'effective_contrast': round(effective_ratio, 2),
            'fg_color': fg_hex,
            'observed_core_pixels': core_count,
            'required_core_pixels': required_core,
            'raster_evidence_present': bool(has_evidence),
            'bg_luminance_median': round(med_bg, 4),
            'pass': effective_ratio >= limit,
        }
        results.append(rec)
        if not rec['pass']:
            failures.append(rec)

    min_c = min((r['effective_contrast'] for r in results), default=21.0)
    return {
        'status': 'CONTRAST_FAIL' if failures else 'PASS',
        'results': results,
        'failures': failures,
        'min_contrast': round(min_c, 2),
    }


def _dilate_bool(mask: np.ndarray, radius: int) -> np.ndarray:
    out = mask.copy()
    h, w = mask.shape
    for dy in range(-radius, radius + 1):
        for dx in range(-radius, radius + 1):
            if dx == 0 and dy == 0:
                continue
            src_y0 = max(0, -dy)
            src_y1 = min(h, h - dy)
            dst_y0 = max(0, dy)
            dst_y1 = min(h, h + dy)
            src_x0 = max(0, -dx)
            src_x1 = min(w, w - dx)
            dst_x0 = max(0, dx)
            dst_x1 = min(w, w + dx)
            if src_y1 > src_y0 and src_x1 > src_x0:
                out[dst_y0:dst_y1, dst_x0:dst_x1] |= mask[src_y0:src_y1, src_x0:src_x1]
    return out


# ---------------------------------------------------------------------------
# 5. Autonomous Multi-Step Repair Controller (P0-05, E09, UPG-004, 043..045, 085)
# ---------------------------------------------------------------------------

def _underlying_fill_color(slide: dict[str, Any], el: dict[str, Any], base_dir: Path | None = None, assets: dict[str, Any] | None = None) -> str:
    eb = el.get('box')
    if not eb:
        return WHITE
    cx, cy = eb[0] + eb[2] / 2.0, eb[1] + eb[3] / 2.0
    bg = WHITE
    for other in sorted(slide.get('elements', []), key=lambda x: LAYERS.get(x.get('layer', 'semantic'), 4)):
        if other is el or other.get('id') == el.get('id'):
            break
        ob = other.get('box')
        if not ob or not (ob[0] <= cx <= ob[0] + ob[2] and ob[1] <= cy <= ob[1] + ob[3]):
            continue
        if other.get('fill'):
            bg = other['fill']
        elif other.get('type') == 'image':
            img_path = other.get('image_path')
            if not img_path and assets and other.get('asset') in assets:
                ap = assets[other['asset']]['path']
                img_path = str((base_dir / ap) if base_dir else Path(ap))
            if img_path and Path(img_path).is_file():
                with Image.open(img_path) as im:
                    rgb = np.asarray(im.convert('RGB'))
                    ih, iw, _ = rgb.shape
                    px0 = max(0, min(iw - 1, int((eb[0] - ob[0]) / max(1.0, ob[2]) * iw)))
                    px1 = max(px0 + 1, min(iw, int((eb[0] + eb[2] - ob[0]) / max(1.0, ob[2]) * iw)))
                    py0 = max(0, min(ih - 1, int((eb[1] - ob[1]) / max(1.0, ob[3]) * ih)))
                    py1 = max(py0 + 1, min(ih, int((eb[1] + eb[3] - ob[1]) / max(1.0, ob[3]) * ih)))
                    med = np.median(rgb[py0:py1, px0:px1].reshape(-1, 3), axis=0)
                    bg = _rgb_to_hex(med)
    return bg


def _audit_scene_defects(scene: dict[str, Any], font_path: str, base_dir: Path | None = None) -> list[dict[str, Any]]:
    defects: list[dict[str, Any]] = []
    assets = scene.get('assets') or {}
    for s in scene['slides']:
        els = s['elements']
        fg = [e for e in els if e.get('box') and e.get('layer') in ('semantic', 'information')]
        for i, a in enumerate(fg):
            for b in fg[i + 1:]:
                if intersection_area(a['box'], b['box']) > 1.0:
                    defects.append({'slide': s['id'], 'type': 'collision', 'ids': [a['id'], b['id']]})
        for e in els:
            if e.get('type') == 'text' and e.get('text'):
                if not measure_text_fit(e['text'], font_path, e['size'], e['box']):
                    defects.append({'slide': s['id'], 'type': 'text_overflow', 'id': e['id']})
                bg = _underlying_fill_color(s, e, base_dir, assets)
                fg_c = e.get('color') or INK
                limit = 3.0 if (e['size'] >= 18 or (e.get('bold') and e['size'] >= 14)) else 4.5
                if wcag_contrast(fg_c, bg) < limit:
                    defects.append({'slide': s['id'], 'type': 'low_contrast', 'id': e['id'], 'bg': bg, 'fg': fg_c, 'limit': limit})
        alpha_rep = detect_alpha_occlusion(els, base_dir=base_dir, assets=assets, font_path=font_path)
        for occ in alpha_rep['occlusions']:
            defects.append({'slide': s['id'], 'type': 'alpha_occlusion', 'id': occ['id'], 'occluding_ids': occ['occluding_ids']})
    return defects


def _is_chrome(e: dict[str, Any]) -> bool:
    if e.get('layer') == 'master':
        return True
    b = e.get('box')
    if b:
        return b[1] < 165 or b[1] >= 660
    if e.get('type') == 'line':
        return e.get('y1', 999) < 165 and e.get('y2', 999) < 165
    return False


def _split_overflowing_slide(slide: dict[str, Any], font_path: str) -> list[dict[str, Any]] | None:
    """Losslessly split a multi-card slide into continuation slides when single-slide fit fails."""
    chrome = [e for e in slide['elements'] if _is_chrome(e)]
    chrome_ids = {e['id'] for e in chrome if 'id' in e}
    body = [e for e in slide['elements'] if e.get('id') not in chrome_ids]
    if len(body) < 2 or any(e.get('protected') for e in body):
        return None
    # Group overlapping boxes and connector-linked components so no connector breaks across slides.
    n = len(body)
    parent = list(range(n))

    def _find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def _union(i: int, j: int) -> None:
        ri, rj = _find(i), _find(j)
        if ri != rj:
            parent[rj] = ri

    id_to_idx = {e['id']: idx for idx, e in enumerate(body) if 'id' in e}
    for i, a in enumerate(body):
        if a.get('type') == 'connector':
            for ep in (a.get('from'), a.get('to')):
                if ep in id_to_idx:
                    _union(i, id_to_idx[ep])
        ab = a.get('box')
        if not ab:
            continue
        for j in range(i + 1, n):
            bb = body[j].get('box')
            if bb and box_overlap(ab, bb, pad=4.0):
                _union(i, j)

    grouped: dict[int, list[dict[str, Any]]] = collections.defaultdict(list)
    for idx, e in enumerate(body):
        grouped[_find(idx)].append(e)
    clusters = list(grouped.values())
    if len(clusters) < 2:
        return None

    mid = len(clusters) // 2
    parts = [clusters[:mid], clusters[mid:]]
    out_slides = []
    for pi, part in enumerate(parts, 1):
        ns = copy.deepcopy(slide)
        ns['id'] = slide['id'] if pi == 1 else f"{slide['id']}__part{pi:02d}"
        rebuilt = copy.deepcopy(chrome)
        # Re-grid the part's top-level cluster boxes cleanly inside [80, 180, 1120, 460].
        grid = generate_adaptive_grid([80.0, 180.0, 1120.0, 460.0], [{'id': f'g{k}'} for k in range(len(part))], min_cell_w=160, min_cell_h=80)
        for cl, cell in zip(part, grid['cells']):
            # Translate cluster relative to its bounding box into cell['box'].
            boxes = [x['box'] for x in cl if x.get('box')]
            if not boxes:
                # A standalone connector or other unpositioned object cannot be
                # safely moved. Abort this candidate instead of losing content.
                return None
            if boxes:
                ox = min(b[0] for b in boxes)
                oy = min(b[1] for b in boxes)
                ow = max(b[0] + b[2] for b in boxes) - ox
                oh = max(b[1] + b[3] for b in boxes) - oy
                cb = cell['box']
                for item in cl:
                    it_copy = copy.deepcopy(item)
                    if it_copy.get('box'):
                        bx0, by0, bw0, bh0 = it_copy['box']
                        rx = (bx0 - ox) / max(1.0, ow)
                        ry = (by0 - oy) / max(1.0, oh)
                        rw = bw0 / max(1.0, ow)
                        rh = bh0 / max(1.0, oh)
                        it_copy['box'] = [
                            round(cb[0] + rx * cb[2], 2),
                            round(cb[1] + ry * cb[3], 2),
                            round(max(20.0, rw * cb[2]), 2),
                            round(max(20.0, rh * cb[3]), 2),
                        ]
                    rebuilt.append(it_copy)
        ns['elements'] = rebuilt
        out_slides.append(ns)
    return out_slides


def autonomous_repair_loop(
    scene: dict[str, Any],
    out_dir: str | Path,
    font_path: str | None = None,
    max_rounds: int = 4,
    render_verify: bool = True,
    allow_compression: bool = False,
    compression_fn: Callable[[dict[str, Any], int], str] | None = None,
    base_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Execute autonomous multi-step defect repair with real re-render verification.

    Escalation order:
      1. relayout (collisions, safe-region text expansion, contrast optimization)
      2. compress (optional numeric-preserving compression on non-protected text)
      3. zone_redesign (adaptive grid over content region)
      4. slide_split (lossless continuation slide split)
      5. bounded_size_adjust (bounded font size reduction respecting min_size >= 10)
    """
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    bdir = Path(base_dir).resolve() if base_dir else out
    fp = font_path or find_korean_font_file()
    sc = copy.deepcopy(scene)
    assets = sc.get('assets') or {}
    before_defects = _audit_scene_defects(sc, fp, bdir)
    actions: list[dict[str, Any]] = []
    round_logs: list[dict[str, Any]] = []

    for rnd in range(1, max_rounds + 1):
        defects = _audit_scene_defects(sc, fp, bdir)
        if not defects:
            break

        # Step 1: Relayout (contrast fix + local box expansion + free-layout collision solver).
        for s in sc['slides']:
            for e in s['elements']:
                if e.get('type') == 'text' and e.get('text') and not e.get('protected'):
                    bg = _underlying_fill_color(s, e, bdir, assets)
                    limit = 3.0 if (e['size'] >= 18 or (e.get('bold') and e['size'] >= 14)) else 4.5
                    if wcag_contrast(e.get('color') or INK, bg) < limit:
                        new_col = label_color(bg)
                        actions.append({'round': rnd, 'step': 'relayout_contrast', 'slide': s['id'], 'id': e['id'], 'before': e.get('color'), 'after': new_col})
                        e['color'] = new_col
                    if not measure_text_fit(e['text'], fp, e['size'], e['box']):
                        rule = e.get('repair') or {}
                        region = rule.get('region')
                        if region and box_inside(e['box'], region):
                            expanded = [e['box'][0], e['box'][1], region[0] + region[2] - e['box'][0], region[1] + region[3] - e['box'][1]]
                            if measure_text_fit(e['text'], fp, e['size'], expanded):
                                fg_hit = any(
                                    q is not e and q.get('box') and q.get('layer') in ('semantic', 'information') and box_overlap(expanded, q['box'])
                                    for q in s['elements']
                                )
                                if not fg_hit:
                                    actions.append({'round': rnd, 'step': 'relayout_expand', 'slide': s['id'], 'id': e['id'], 'before': list(e['box']), 'after': expanded})
                                    e['box'] = expanded

            fg_els = [e for e in s['elements'] if e.get('box') and e.get('layer') in ('semantic', 'information') and e['box'][1] >= 165 and e['box'][1] < 660]
            if any(intersection_area(a['box'], b['box']) > 1.0 for i, a in enumerate(fg_els) for b in fg_els[i + 1:]):
                prot_bounds = [e['box'] for e in s['elements'] if e.get('box') and e.get('protected') and e not in fg_els]
                solved = solve_free_layout(fg_els, region=[60.0, 170.0, 1160.0, 485.0], constraints={'avoid_boxes': prot_bounds, 'min_gap': 10.0})
                if solved['moved_ids']:
                    by_id = {x['id']: x['box'] for x in solved['elements']}
                    for e in fg_els:
                        if e['id'] in by_id and e['box'] != by_id[e['id']]:
                            actions.append({'round': rnd, 'step': 'relayout_collision', 'slide': s['id'], 'id': e['id'], 'before': list(e['box']), 'after': by_id[e['id']]})
                            e['box'] = by_id[e['id']]

        # Step 2: Optional numeric-preserving sentence compression.
        if allow_compression and compression_fn is not None:
            for s in sc['slides']:
                for e in s['elements']:
                    if e.get('type') == 'text' and e.get('text') and not e.get('protected') and not measure_text_fit(e['text'], fp, e['size'], e['box']):
                        orig_text = e['text']
                        cand_text = compression_fn(copy.deepcopy(e), max(4, int(len(orig_text) * 0.7)))
                        if isinstance(cand_text, str) and cand_text.strip() and numeric_tokens(cand_text) == numeric_tokens(orig_text) and measure_text_fit(cand_text, fp, e['size'], e['box']):
                            e['text'] = cand_text
                            actions.append({'round': rnd, 'step': 'compress', 'slide': s['id'], 'id': e['id'], 'before': orig_text, 'after': cand_text})

        # Step 3: Zone redesign via adaptive grid if collisions/overflows persist on movable cards.
        defects = _audit_scene_defects(sc, fp, bdir)
        if defects:
            for s in sc['slides']:
                movable_cards = [
                    e for e in s['elements']
                    if e.get('box') and not e.get('protected') and e.get('layer') in ('semantic', 'information')
                    and 165 <= e['box'][1] < 660 and e['type'] in ('rect', 'ellipse', 'text')
                ]
                has_s_def = any(d['slide'] == s['id'] and d['type'] in ('collision', 'text_overflow') for d in defects)
                if has_s_def and len(movable_cards) >= 2 and not any(e.get('protected') for e in s['elements'] if e.get('layer') in ('semantic', 'information') and 165 <= (e.get('box') or [0, 0])[1] < 660):
                    try:
                        grid = generate_adaptive_grid([80.0, 180.0, 1120.0, 460.0], [{'id': e['id']} for e in movable_cards], min_cell_w=140.0, min_cell_h=65.0)
                        for e, cell in zip(movable_cards, grid['cells']):
                            if e['box'] != cell['box']:
                                actions.append({'round': rnd, 'step': 'zone_redesign', 'slide': s['id'], 'id': e['id'], 'before': list(e['box']), 'after': cell['box']})
                                e['box'] = cell['box']
                    except ValueError:
                        pass

        # Step 4: Lossless slide split if overflow/collision persists on multi-cluster slides.
        defects = _audit_scene_defects(sc, fp, bdir)
        if defects:
            new_slides = []
            for s in sc['slides']:
                s_def = [d for d in defects if d['slide'] == s['id'] and d['type'] in ('collision', 'text_overflow')]
                if s_def:
                    split = _split_overflowing_slide(s, fp)
                    if split is not None:
                        actions.append({'round': rnd, 'step': 'slide_split', 'slide': s['id'], 'parts': [p['id'] for p in split]})
                        new_slides.extend(split)
                        continue
                new_slides.append(s)
            sc['slides'] = new_slides

        # Step 5: Bounded font size adjust for remaining overflowing non-protected text.
        for s in sc['slides']:
            for e in s['elements']:
                if e.get('type') == 'text' and e.get('text') and not e.get('protected') and not measure_text_fit(e['text'], fp, e['size'], e['box']):
                    rule = e.get('repair') or {}
                    min_sz = max(12, int(math.ceil(float(rule.get('min_size', 12)))))
                    for sz in range(int(e['size']) - 1, min_sz - 1, -1):
                        if measure_text_fit(e['text'], fp, sz, e['box']):
                            actions.append({'round': rnd, 'step': 'bounded_size_adjust', 'slide': s['id'], 'id': e['id'], 'before_size': e['size'], 'after_size': sz})
                            e['size'] = sz
                            break

        round_logs.append({'round': rnd, 'remaining_defects': _audit_scene_defects(sc, fp, bdir)})

    after_defects = _audit_scene_defects(sc, fp, bdir)
    if sc.get('assets') and bdir != out:
        import shutil
        from apex56_integrity import local
        for a in sc['assets'].values():
            f = local(bdir, a['path'])
            dest = out / 'assets' / sha(f)
            dest = dest.with_suffix(f.suffix)
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(f, dest)
            a['path'] = dest.relative_to(out).as_posix()
    validate_scene(sc, out)
    repaired_path = out / 'repaired_scene.json'
    save(repaired_path, sc)

    verification: dict[str, Any] = {'rendered': False}
    if render_verify and not after_defects:
        lo = find_libreoffice()
        _req(bool(lo), 'LibreOffice required for render_verify')
        rdir = out / 'verify_render'
        rr = render(repaired_path, rdir)
        ppt = rdir / 'scene_REVIEW_ONLY.pptx'
        pdf = rdir / 'actual.pdf'
        render_pdf(ppt, pdf)
        vis = visual_scan(pdf, rdir / 'screens')
        exp = [[e['text'] for e in s['elements'] if e.get('text')] for s in sc['slides']]
        txt_chk = output_text_check(ppt, pdf, exp)
        contrast_checks = [
            analyze_glyph_contrast(
                vis['pages'][i]['image'],
                [e for e in s['elements'] if e.get('type') == 'text' and e.get('text')],
                font_path=fp,
            )
            for i, s in enumerate(sc['slides'])
        ]
        contrast_fails = [f for cc in contrast_checks for f in cc['failures']]
        verification = {
            'rendered': True,
            'render_status': rr['status'],
            'critical': vis['critical'],
            'text_errors': txt_chk['errors'],
            'visual_warnings': vis['warnings'],
            'glyph_contrast_failures': contrast_fails,
            'pdf_sha256': vis['pdf_sha256'],
        }
        if vis['critical'] or txt_chk['errors'] or contrast_fails:
            after_defects.extend([{'type': 'post_render_failure', 'detail': x} for x in (vis['critical'] + txt_chk['errors'] + contrast_fails)])

    content_changed = any(a['step'] == 'compress' for a in actions)
    if after_defects:
        status = 'BLOCKED'
    elif content_changed:
        status = 'REPAIRED_CONTENT_REVIEW_REQUIRED'
    elif verification.get('rendered'):
        status = 'REPAIRED_VERIFIED_REVIEW_ONLY'
    else:
        status = 'REPAIRED_STATIC_REVIEW_ONLY'
    result = {
        'status': status,
        'release_eligible': False,
        'content_review_required': content_changed,
        'before_defect_count': len(before_defects),
        'after_defect_count': len(after_defects),
        'before_defects': before_defects,
        'after_defects': after_defects,
        'actions': actions,
        'rounds': round_logs,
        'repaired_scene_path': str(repaired_path),
        'repaired_scene_sha256': sha(repaired_path),
        'verification': verification,
    }
    save(out / 'repair-loop-report.json', result)
    return result


# ---------------------------------------------------------------------------
# 6. Enterprise Architecture & Diagram Engines (UPG-056..060)
# ---------------------------------------------------------------------------

def place_large_layered_graph(
    nodes: list[dict[str, Any]],
    edges: list[dict[str, Any]],
    bounds: list[float] | tuple[float, float, float, float] = (80.0, 185.0, 1120.0, 460.0),
    orientation: str = 'horizontal',
) -> dict[str, Any]:
    """Place 20+ (up to 60+) layered architecture nodes with barycenter crossing minimization."""
    _req(isinstance(nodes, list) and len(nodes) >= 2, 'at least 2 nodes required')
    _req(orientation in ('horizontal', 'vertical'), 'orientation must be horizontal or vertical')
    by_layer: dict[int, list[dict[str, Any]]] = collections.defaultdict(list)
    ids = set()
    for n in nodes:
        nid = n['id']
        _req(isinstance(nid, str) and nid and nid not in ids, 'duplicate/missing node ID')
        ids.add(nid)
        lvl = n.get('level', n.get('layer_index'))
        _req(type(lvl) is int and lvl >= 0, 'integer layer/level >= 0 required')
        by_layer[lvl].append(n)
    levels = sorted(by_layer)
    _req(levels == list(range(len(levels))), 'layers must be contiguous 0..L-1')
    for e in edges:
        _req(e['from'] in ids and e['to'] in ids and e['from'] != e['to'], 'invalid graph edge')

    # Sugiyama-style barycenter sweeps (forward + backward).
    order = {lvl: [n['id'] for n in by_layer[lvl]] for lvl in levels}
    adj_out = collections.defaultdict(list)
    adj_in = collections.defaultdict(list)
    for e in edges:
        adj_out[e['from']].append(e['to'])
        adj_in[e['to']].append(e['from'])

    for _ in range(4):
        for lvl in levels[1:]:
            prev_pos = {nid: idx for idx, nid in enumerate(order[lvl - 1])}
            order[lvl].sort(key=lambda nid: (
                sum(prev_pos[p] for p in adj_in[nid] if p in prev_pos) / max(1, sum(1 for p in adj_in[nid] if p in prev_pos))
                if any(p in prev_pos for p in adj_in[nid]) else order[lvl].index(nid)
            ))
        for lvl in reversed(levels[:-1]):
            next_pos = {nid: idx for idx, nid in enumerate(order[lvl + 1])}
            order[lvl].sort(key=lambda nid: (
                sum(next_pos[c] for c in adj_out[nid] if c in next_pos) / max(1, sum(1 for c in adj_out[nid] if c in next_pos))
                if any(c in next_pos for c in adj_out[nid]) else order[lvl].index(nid)
            ))

    bx, by, bw, bh = [float(v) for v in bounds]
    nl = len(levels)
    max_per_layer = max(len(v) for v in order.values())
    boxes: dict[str, list[float]] = {}

    if orientation == 'horizontal':
        gap_x = max(24.0, min(64.0, bw * 0.22 / max(1, nl - 1)))
        node_w = min(210.0, (bw - gap_x * max(0, nl - 1)) / nl)
        _req(node_w >= 55.0, 'too many layers to fit horizontally')
        gap_y = max(10.0, min(22.0, bh * 0.20 / max(1, max_per_layer)))
        for k, lvl in enumerate(levels):
            col_nodes = order[lvl]
            m = len(col_nodes)
            node_h = min(72.0, (bh - gap_y * max(0, m - 1)) / m)
            _req(node_h >= 24.0, f'layer {lvl} too dense to fit without overlap')
            x = bx + k * ((bw - node_w) / max(1, nl - 1))
            total_h = m * node_h + max(0, m - 1) * gap_y
            y0 = by + (bh - total_h) / 2.0
            for j, nid in enumerate(col_nodes):
                boxes[nid] = [round(x, 2), round(y0 + j * (node_h + gap_y), 2), round(node_w, 2), round(node_h, 2)]
    else:
        gap_y = max(24.0, min(60.0, bh * 0.22 / max(1, nl - 1)))
        node_h = min(76.0, (bh - gap_y * max(0, nl - 1)) / nl)
        _req(node_h >= 26.0, 'too many layers to fit vertically')
        gap_x = max(10.0, min(22.0, bw * 0.18 / max(1, max_per_layer)))
        for k, lvl in enumerate(levels):
            row_nodes = order[lvl]
            m = len(row_nodes)
            node_w = min(210.0, (bw - gap_x * max(0, m - 1)) / m)
            _req(node_w >= 55.0, f'layer {lvl} too dense to fit without overlap')
            y = by + k * ((bh - node_h) / max(1, nl - 1))
            total_w = m * node_w + max(0, m - 1) * gap_x
            x0 = bx + (bw - total_w) / 2.0
            for j, nid in enumerate(row_nodes):
                boxes[nid] = [round(x0 + j * (node_w + gap_x), 2), round(y, 2), round(node_w, 2), round(node_h, 2)]

    # Count crossings across adjacent layers.
    crossings = 0
    for lvl in levels[:-1]:
        p1 = {nid: idx for idx, nid in enumerate(order[lvl])}
        p2 = {nid: idx for idx, nid in enumerate(order[lvl + 1])}
        pairs = [(p1[e['from']], p2[e['to']]) for e in edges if e['from'] in p1 and e['to'] in p2]
        for i, (a1, b1) in enumerate(pairs):
            for a2, b2 in pairs[i + 1:]:
                if (a1 < a2 and b1 > b2) or (a1 > a2 and b1 < b2):
                    crossings += 1

    min_gap = min(
        (
            max(max(0.0, max(a[0], b[0]) - min(a[0] + a[2], b[0] + b[2])),
                max(0.0, max(a[1], b[1]) - min(a[1] + a[3], b[1] + b[3])))
            for i, a in enumerate(boxes.values())
            for j, b in enumerate(boxes.values())
            if j > i
        ),
        default=0.0,
    )
    return {
        'boxes': boxes,
        'layers': order,
        'node_count': len(boxes),
        'layer_count': nl,
        'crossings': crossings,
        'orientation': orientation,
        'min_gap': round(min_gap, 2),
    }


def _port_xy(box: list[float], port: int, offset: float = 0.0) -> tuple[float, float]:
    x, y, w, h = box
    if port == 0:
        return (x + w / 2.0 + offset, y)
    if port == 1:
        return (x, y + h / 2.0 + offset)
    if port == 2:
        return (x + w / 2.0 + offset, y + h)
    return (x + w, y + h / 2.0 + offset)


def _segment_hits_box(p1: tuple[float, float], p2: tuple[float, float], box: list[float], clearance: float = 4.0) -> bool:
    x0, y0, x1, y1 = box[0] - clearance, box[1] - clearance, box[0] + box[2] + clearance, box[1] + box[3] + clearance
    sx0, sx1 = min(p1[0], p2[0]), max(p1[0], p2[0])
    sy0, sy1 = min(p1[1], p2[1]), max(p1[1], p2[1])
    return sx1 > x0 and sx0 < x1 and sy1 > y0 and sy0 < y1


def route_orthogonal_elbows(
    boxes: dict[str, list[float]],
    edges: list[dict[str, Any]],
    canvas: tuple[float, float] = (CANVAS_W, CANVAS_H),
    clearance: float = 8.0,
) -> list[dict[str, Any]]:
    """Route orthogonal Manhattan elbow paths avoiding intermediate node boxes."""
    routed: list[dict[str, Any]] = []
    used_tracks: collections.Counter[tuple[str, int]] = collections.Counter()

    for idx, e in enumerate(edges):
        u, v = e['from'], e['to']
        bu, bv = boxes[u], boxes[v]
        dx = (bv[0] + bv[2] / 2.0) - (bu[0] + bu[2] / 2.0)
        dy = (bv[1] + bv[3] / 2.0) - (bu[1] + bu[3] / 2.0)
        if abs(dx) >= abs(dy):
            fp, tp = (3, 1) if dx >= 0 else (1, 3)
        else:
            fp, tp = (2, 0) if dy >= 0 else (0, 2)

        off = float(e.get('lane_offset', 0.0))
        start = _port_xy(bu, fp, off if fp in (0, 2) else 0.0)
        if fp in (1, 3):
            start = (start[0], start[1] + off)
        end = _port_xy(bv, tp, off if tp in (0, 2) else 0.0)
        if tp in (1, 3):
            end = (end[0], end[1] + off)

        obstacles = [b for k, b in boxes.items() if k not in (u, v)]
        waypoints = _find_orthogonal_waypoints(start, end, fp, tp, obstacles, canvas, clearance, used_tracks)
        routed.append({
            **e,
            'from_port': fp,
            'to_port': tp,
            'route': 'elbow',
            'waypoints': [[round(px, 2), round(py, 2)] for px, py in waypoints],
            'obstructions': sum(
                1 for ob in obstacles
                if any(_segment_hits_box(a, b, ob, clearance=2.0) for a, b in zip(waypoints, waypoints[1:]))
            ),
        })
    return routed


def _find_orthogonal_waypoints(
    start: tuple[float, float],
    end: tuple[float, float],
    fp: int,
    tp: int,
    obstacles: list[list[float]],
    canvas: tuple[float, float],
    clearance: float,
    used_tracks: collections.Counter[tuple[str, int]],
) -> list[tuple[float, float]]:
    # Build sparse Hanan visibility grid from endpoints + obstacle margins.
    stub = clearance + 6.0
    s_out = (
        start[0] + (stub if fp == 3 else -stub if fp == 1 else 0.0),
        start[1] + (stub if fp == 2 else -stub if fp == 0 else 0.0),
    )
    e_out = (
        end[0] + (stub if tp == 3 else -stub if tp == 1 else 0.0),
        end[1] + (stub if tp == 2 else -stub if tp == 0 else 0.0),
    )
    xs_set = {s_out[0], e_out[0], (s_out[0] + e_out[0]) / 2.0}
    ys_set = {s_out[1], e_out[1], (s_out[1] + e_out[1]) / 2.0}
    for ob in obstacles:
        xs_set.update([max(10.0, ob[0] - clearance), min(canvas[0] - 10.0, ob[0] + ob[2] + clearance)])
        ys_set.update([max(10.0, ob[1] - clearance), min(canvas[1] - 10.0, ob[1] + ob[3] + clearance)])
    xs = sorted(round(x, 2) for x in xs_set if 4.0 <= x <= canvas[0] - 4.0)
    ys = sorted(round(y, 2) for y in ys_set if 4.0 <= y <= canvas[1] - 4.0)

    def _closest_idx(vals: list[float], target: float) -> int:
        return min(range(len(vals)), key=lambda i: abs(vals[i] - target))

    si = (_closest_idx(xs, s_out[0]), _closest_idx(ys, s_out[1]))
    ei = (_closest_idx(xs, e_out[0]), _closest_idx(ys, e_out[1]))

    # A* on orthogonal Hanan grid with bend penalty and obstacle avoidance.
    pq: list[tuple[float, float, int, int, int, int]] = [(0.0, 0.0, si[0], si[1], -1, 0)]
    dist_map: dict[tuple[int, int, int], float] = {(si[0], si[1], -1): 0.0}
    parent: dict[tuple[int, int, int], tuple[int, int, int]] = {}
    goal_state = None

    while pq:
        _, cost, ix, iy, prev_dir, bends = heapq.heappop(pq)
        if (ix, iy) == ei:
            goal_state = (ix, iy, prev_dir)
            break
        if cost > dist_map.get((ix, iy, prev_dir), math.inf) + 1e-6:
            continue
        p1 = (xs[ix], ys[iy])
        for d_idx, (dx, dy) in enumerate(((1, 0), (-1, 0), (0, 1), (0, -1))):
            nx, ny = ix + dx, iy + dy
            if not (0 <= nx < len(xs) and 0 <= ny < len(ys)):
                continue
            p2 = (xs[nx], ys[ny])
            if any(_segment_hits_box(p1, p2, ob, clearance=clearance * 0.6) for ob in obstacles):
                continue
            seg_len = abs(p2[0] - p1[0]) + abs(p2[1] - p1[1])
            bend_pen = 40.0 if (prev_dir != -1 and prev_dir != d_idx) else 0.0
            track_key = ('h', int(round(p1[1] / 6))) if dy == 0 else ('v', int(round(p1[0] / 6)))
            track_pen = used_tracks[track_key] * 25.0
            heur = abs(xs[ei[0]] - p2[0]) + abs(ys[ei[1]] - p2[1])
            ncost = cost + seg_len + bend_pen + track_pen
            st = (nx, ny, d_idx)
            if ncost < dist_map.get(st, math.inf):
                dist_map[st] = ncost
                parent[st] = (ix, iy, prev_dir)
                heapq.heappush(pq, (ncost + heur, ncost, nx, ny, d_idx, bends + (1 if bend_pen > 0 else 0)))

    if goal_state is None:
        mid_x = (start[0] + end[0]) / 2.0
        return _simplify_orthogonal([start, (mid_x, start[1]), (mid_x, end[1]), end])

    pts = []
    cur = goal_state
    while cur in parent:
        pts.append((xs[cur[0]], ys[cur[1]]))
        cur = parent[cur]
    pts.append((xs[si[0]], ys[si[1]]))
    pts.reverse()
    full = [start, s_out, *pts, e_out, end]
    simplified = _simplify_orthogonal(full)
    for a, b in zip(simplified, simplified[1:]):
        if abs(a[1] - b[1]) < 0.5:
            used_tracks[('h', int(round(a[1] / 6)))] += 1
        elif abs(a[0] - b[0]) < 0.5:
            used_tracks[('v', int(round(a[0] / 6)))] += 1
    return simplified


def _simplify_orthogonal(pts: list[tuple[float, float]]) -> list[tuple[float, float]]:
    # Ensure consecutive points differ on at most one axis; insert corner if diagonal.
    ortho: list[tuple[float, float]] = [pts[0]]
    for p in pts[1:]:
        prev = ortho[-1]
        if abs(p[0] - prev[0]) < 0.01 and abs(p[1] - prev[1]) < 0.01:
            continue
        if abs(p[0] - prev[0]) >= 0.01 and abs(p[1] - prev[1]) >= 0.01:
            ortho.append((p[0], prev[1]))
        ortho.append(p)
    # Remove collinear midpoints.
    cleaned: list[tuple[float, float]] = []
    for p in ortho:
        cleaned.append(p)
        while len(cleaned) >= 3:
            a, b, c = cleaned[-3], cleaned[-2], cleaned[-1]
            same_x = abs(a[0] - b[0]) < 0.01 and abs(b[0] - c[0]) < 0.01
            same_y = abs(a[1] - b[1]) < 0.01 and abs(b[1] - c[1]) < 0.01
            if same_x or same_y:
                cleaned.pop(-2)
            else:
                break
    return cleaned


def route_parallel_bidirectional_edges(
    boxes: dict[str, list[float]],
    edges: list[dict[str, Any]],
    lane_spacing: float = 12.0,
) -> list[dict[str, Any]]:
    """Separate bidirectional (A->B & B->A) and parallel multi-edges into distinct lanes."""
    groups: dict[tuple[str, str], list[int]] = collections.defaultdict(list)
    for idx, e in enumerate(edges):
        key = tuple(sorted((e['from'], e['to'])))
        groups[(key[0], key[1])].append(idx)

    annotated = [copy.deepcopy(e) for e in edges]
    for _, idxs in groups.items():
        m = len(idxs)
        for rank, ei in enumerate(idxs):
            offset = (rank - (m - 1) / 2.0) * lane_spacing if m > 1 else 0.0
            annotated[ei]['lane_offset'] = round(offset, 2)
            annotated[ei]['lane_index'] = rank
            annotated[ei]['group_size'] = m
    return route_orthogonal_elbows(boxes, annotated)


def build_nested_security_zones(
    zones_spec: list[dict[str, Any]],
    nodes_spec: list[dict[str, Any]],
    edges_spec: list[dict[str, Any]],
    source_ids: list[str],
    bounds: list[float] = (80.0, 185.0, 1120.0, 460.0),
    title: str = '네트워크 보안 경계 아키텍처',
) -> dict[str, Any]:
    """Build nested DMZ/security trust zone slide compatible with apex-scene-v1."""
    _req(isinstance(zones_spec, list) and len(zones_spec) >= 1, 'at least 1 zone required')
    _req(bool(source_ids), 'source_ids required')
    by_id = {z['id']: z for z in zones_spec}
    children: dict[str | None, list[str]] = collections.defaultdict(list)
    for z in zones_spec:
        children[z.get('parent')].append(z['id'])

    zone_boxes: dict[str, list[float]] = {}
    elements: list[dict[str, Any]] = [
        {'id': 'bg', 'type': 'rect', 'layer': 'master', 'box': [0, 0, CANVAS_W, CANVAS_H], 'fill': WHITE},
        {'id': 'bar', 'type': 'rect', 'layer': 'composition', 'box': [55, 42, 10, 54], 'fill': TEAL},
        {'id': 'title', 'type': 'text', 'layer': 'information', 'box': [80, 32, 1135, 80], 'text': title, 'size': 28, 'bold': True, 'color': INK, 'source_ids': source_ids},
    ]

    tier_colors = {'untrusted': '#F9ECEB', 'dmz': '#FFF7E8', 'internal': '#EDF4F6', 'restricted': '#E3EFEA'}
    tier_strokes = {'untrusted': '#C0564B', 'dmz': '#B17A37', 'internal': TEAL, 'restricted': NAVY}

    def _layout_zone(zid: str, zbox: list[float], depth: int) -> None:
        z = by_id[zid]
        zone_boxes[zid] = zbox
        trust = z.get('trust', 'internal')
        elements.append({
            'id': f'zone-{zid}',
            'type': 'rect',
            'layer': 'composition',
            'box': zbox,
            'fill': tier_colors.get(trust, '#F3F7F9'),
            'stroke': tier_strokes.get(trust, TEAL),
            'width': 2.0,
        })
        elements.append({
            'id': f'zone-lbl-{zid}',
            'type': 'rect',
            'layer': 'semantic',
            'box': [zbox[0] + 8, zbox[1] + 6, min(220.0, zbox[2] - 16), 28],
            'fill': tier_strokes.get(trust, NAVY),
            'color': WHITE,
            'text': z['label'],
            'size': 12,
            'bold': True,
            'align': 'center',
            'source_ids': z.get('source_ids', source_ids),
        })
        sub_ids = children.get(zid, [])
        inner = [zbox[0] + 16, zbox[1] + 42, zbox[2] - 32, zbox[3] - 54]
        if sub_ids:
            sub_grid = generate_adaptive_grid(inner, [{'id': s} for s in sub_ids], min_cell_w=120, min_cell_h=70, gap_x=16, gap_y=14)
            for s, cell in zip(sub_ids, sub_grid['cells']):
                _layout_zone(s, cell['box'], depth + 1)

    roots = children.get(None, [])
    root_grid = generate_adaptive_grid(list(bounds), [{'id': r} for r in roots], min_cell_w=160, min_cell_h=120, gap_x=18, gap_y=16)
    for r_id, cell in zip(roots, root_grid['cells']):
        _layout_zone(r_id, cell['box'], 0)

    node_boxes: dict[str, list[float]] = {}
    nodes_by_zone: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for n in nodes_spec:
        nodes_by_zone[n['zone']].append(n)

    for zid, znodes in nodes_by_zone.items():
        zb = zone_boxes[zid]
        # Reserve space clear of child zones if any.
        sub_ids = children.get(zid, [])
        avail_y = zb[1] + 42
        avail_h = zb[3] - 54
        if sub_ids:
            max_sub_y = max(zone_boxes[s][1] + zone_boxes[s][3] for s in sub_ids)
            avail_y = max_sub_y + 10
            avail_h = zb[1] + zb[3] - avail_y - 10
        inner = [zb[0] + 18, avail_y, zb[2] - 36, max(44.0, avail_h)]
        ngrid = generate_adaptive_grid(inner, [{'id': n['id']} for n in znodes], min_cell_w=90, min_cell_h=38, gap_x=12, gap_y=10)
        for n, cell in zip(znodes, ngrid['cells']):
            node_boxes[n['id']] = cell['box']
            elements.append({
                'id': n['id'],
                'type': 'rect',
                'layer': 'semantic',
                'box': cell['box'],
                'fill': WHITE,
                'stroke': NAVY,
                'color': INK,
                'text': n['label'],
                'size': 13,
                'align': 'center',
                'source_ids': n.get('source_ids', source_ids),
            })

    routed_edges = route_parallel_bidirectional_edges(node_boxes, edges_spec)
    for ei, re_edge in enumerate(routed_edges):
        elements.append({
            'id': f'edge-{ei+1}',
            'type': 'connector',
            'layer': 'semantic',
            'from': re_edge['from'],
            'to': re_edge['to'],
            'from_port': re_edge['from_port'],
            'to_port': re_edge['to_port'],
            'directed': bool(re_edge.get('directed', True)),
            'route': 'elbow',
            'waypoints': re_edge['waypoints'],
            'color': TEAL,
            'width': 1.5,
            'source_ids': re_edge.get('source_ids', source_ids),
        })

    return {
        'id': 'security-zones',
        'message': title,
        'source_ids': source_ids,
        'elements': elements,
        'zone_boxes': zone_boxes,
        'node_boxes': node_boxes,
    }


def build_dr_failover_diagram(
    states: list[dict[str, Any]],
    transitions: list[dict[str, Any]],
    source_ids: list[str],
    bounds: list[float] = (80.0, 195.0, 1120.0, 440.0),
    title: str = '다중 상태 DR 장애전환 및 복구 시나리오',
) -> dict[str, Any]:
    """Generate a multi-state DR failover / failback transition scene slide."""
    _req(isinstance(states, list) and len(states) >= 2, 'at least 2 DR states required')
    _req(isinstance(transitions, list) and len(transitions) >= 1, 'at least 1 DR transition required')
    _req(bool(source_ids), 'source_ids required')

    bx, by, bw, bh = [float(v) for v in bounds]
    by_phase: dict[str, list[dict[str, Any]]] = {'primary': [], 'failover': [], 'recovery': []}
    for s in states:
        by_phase.setdefault(s.get('phase', 'primary'), []).append(s)

    phase_order = [p for p in ('primary', 'failover', 'recovery') if by_phase[p]]
    # Place states across phase columns, supporting multiple states per phase.
    col_w = (bw - 40.0 * max(0, len(phase_order) - 1)) / max(1, len(phase_order))
    state_boxes: dict[str, list[float]] = {}
    elements: list[dict[str, Any]] = [
        {'id': 'bg', 'type': 'rect', 'layer': 'master', 'box': [0, 0, CANVAS_W, CANVAS_H], 'fill': WHITE},
        {'id': 'bar', 'type': 'rect', 'layer': 'composition', 'box': [55, 42, 10, 54], 'fill': TEAL},
        {'id': 'title', 'type': 'text', 'layer': 'information', 'box': [80, 32, 1135, 80], 'text': title, 'size': 28, 'bold': True, 'color': INK, 'source_ids': source_ids},
    ]

    phase_fills = {'primary': LIGHT, 'failover': '#FCECE9', 'recovery': '#E7F3EE'}
    phase_strokes = {'primary': NAVY, 'failover': '#B54B3E', 'recovery': TEAL}

    for pi, phase in enumerate(phase_order):
        px = bx + pi * (col_w + 40.0)
        pstates = by_phase[phase]
        grid = generate_adaptive_grid([px, by, col_w, bh - 70.0], [{'id': s['id']} for s in pstates], preferred_cols=1, min_cell_w=140.0, min_cell_h=64.0, gap_y=18.0)
        for st, cell in zip(pstates, grid['cells']):
            state_boxes[st['id']] = cell['box']
            is_crit = st.get('critical', False)
            fill = NAVY if is_crit else phase_fills.get(phase, LIGHT)
            tcol = WHITE if fill == NAVY else INK
            elements.append({
                'id': st['id'],
                'type': 'ellipse' if st.get('kind') == 'terminal' else 'rect',
                'layer': 'semantic',
                'stage': int(st.get('stage', pi)),
                'box': cell['box'],
                'fill': fill,
                'stroke': phase_strokes.get(phase, TEAL),
                'color': tcol,
                'text': st['label'],
                'size': 15,
                'bold': True,
                'align': 'center',
                'source_ids': st.get('source_ids', source_ids),
            })

    routed = route_parallel_bidirectional_edges(state_boxes, transitions, lane_spacing=14.0)
    for ti, tr in enumerate(routed):
        is_failback = tr.get('kind') == 'failback'
        elements.append({
            'id': f'tr-{ti+1}',
            'type': 'connector',
            'layer': 'semantic',
            'from': tr['from'],
            'to': tr['to'],
            'from_port': tr['from_port'],
            'to_port': tr['to_port'],
            'directed': bool(tr.get('directed', True)),
            'route': 'elbow',
            'waypoints': tr['waypoints'],
            'color': '#B17A37' if is_failback else TEAL,
            'width': 1.8,
            'source_ids': tr.get('source_ids', source_ids),
        })
        if tr.get('label'):
            ly = by + bh - 56.0 + (ti // 2) * 26.0
            lx = bx + (ti % 2) * 570.0
            elements.append({
                'id': f'tr-lbl-{ti+1}',
                'type': 'text',
                'layer': 'information',
                'box': [round(lx, 2), round(ly, 2), 540.0, 24.0],
                'text': f"{tr['from']} -> {tr['to']}: {tr['label']}",
                'size': 12,
                'color': INK,
                'source_ids': tr.get('source_ids', source_ids),
            })

    return {
        'id': 'dr-failover',
        'message': title,
        'source_ids': source_ids,
        'elements': elements,
        'state_boxes': state_boxes,
        'transitions': routed,
    }


# ---------------------------------------------------------------------------
# 7. 60-Pattern Real LibreOffice Diversity Audit (ALL 7 VIS-* & P06-55)
# ---------------------------------------------------------------------------

def audit_60_pattern_diversity(out_dir: str | Path) -> dict[str, Any]:
    """Compile all 60 patterns (P01..P60), render via LibreOffice, and verify 0 similarity warnings."""
    lo = find_libreoffice()
    _req(bool(lo), 'LibreOffice is required for 60-pattern diversity audit')
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    spec_path = out / 'patterns60_scene.json'
    brief = {'schema': 'apex-pattern-brief-v1', 'slides': [pattern_fixture(k) for k in CATALOG]}
    scene = compile_deck(brief, out)
    save(spec_path, scene)

    rdir = out / 'render'
    render_info = render(spec_path, rdir)
    ppt = rdir / 'scene_REVIEW_ONLY.pptx'
    pdf = rdir / 'actual.pdf'
    render_pdf(ppt, pdf)
    vis = visual_scan(pdf, rdir / 'visual')
    exp = [[e['text'] for e in s['elements'] if e.get('text')] for s in scene['slides']]
    txt = output_text_check(ppt, pdf, exp)

    pages = vis['pages']
    pairs = []
    for i, p in enumerate(pages):
        for q in pages[i + 1:]:
            d = fp_distance(p['fingerprint'], q['fingerprint'])
            pairs.append((d, p['slide'], q['slide']))
    pairs.sort()

    sim_warnings = [w for w in vis['warnings'] if w.get('type') == 'similar_layout_or_content']
    other_warnings = [w for w in vis['warnings'] if w.get('type') != 'similar_layout_or_content']
    passed = (
        len(pages) == 60
        and len(sim_warnings) == 0
        and len(vis['critical']) == 0
        and len(txt['errors']) == 0
        and (pairs[0][0] > SIMILARITY_THRESHOLD if pairs else False)
    )
    report = {
        'status': 'PASS_ZERO_SIMILARITY' if passed else 'FAIL',
        'pattern_count': len(scene['slides']),
        'actual_render_pages': len(pages),
        'pairs_checked': len(pairs),
        'threshold': SIMILARITY_THRESHOLD,
        'min_distance': pairs[0][0] if pairs else None,
        'closest_pairs': [{'distance': d, 'slides': [a, b]} for d, a, b in pairs[:15]],
        'similarity_warnings': len(sim_warnings),
        'similarity_warning_details': sim_warnings,
        'other_warnings': other_warnings,
        'critical': vis['critical'],
        'text_errors': txt['errors'],
        'render_status': render_info['status'],
        'pdf_sha256': vis['pdf_sha256'],
        'pptx_sha256': render_info['pptx_sha256'],
    }
    save(out / 'diversity-audit.json', report)
    return report
