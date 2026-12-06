#!/usr/bin/env python3
"""APEX V7.0.0 Visual Render Bridge (`apex86_visual_bridge.py`).

Unifies V6.0 visual, diversity, design-profile, and vendored D3 v7.9.2 runtime engines
into a fail-closed multi-pattern PPTX + offline interactive HTML visual bridge:

1. Multi-Pattern Diverse PPTX Composer (`compose_diverse_deck_pptx`)
   - 9 distinct native visual slide archetypes mapped to `visual-patterns.json` (P01..P60)
   - WCAG 2.1 AA (>= 4.5:1) computed/verified text contrast on every fill
   - Automatic pagination for dense requirements, WBS (>8 tasks), RAID, and tables
   - Customer Template Lock (`template_pptx`) cloning without mutating source
   - Pretendard OOXML font binding across `a:latin`, `a:ea`, `a:cs`
2. Real Visual & Diversity Verification Bridge (`audit_deck_visual_and_diversity`)
   - LibreOffice -> PDF -> `apex56_visual_qa.scan()` + `apex62_diversity` Hamming distance
   - Fail-closed status: VISUAL_RENDER_VERIFIED / VISUAL_RENDER_FAILED / STATIC_ONLY_UNVERIFIED
3. Vendored D3 v7.9.2 Offline Interactive HTML Engine (`build_v7_interactive_html` & `verify_html_3viewports`)
   - Zero-network standalone HTML with inline D3 v7.9.2 and strict CSP (`connect-src 'none'`)
   - Interactive navigation, search/traceability filter, D3 SVG charts, 3-viewport responsive layout
   - Playwright Chromium verification across 1440x900, 1024x768, 390x844

100% offline, deterministic, LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import html as _html
import json
import math
import re
import shutil
import sys
import tempfile
import zipfile
from copy import deepcopy
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from apex56_integrity import DOTS, save, sha
from apex62_diversity import THRESHOLD as DIVERSITY_THRESHOLD, distance as hamming_distance
from apex77_runtime_v6 import load_verified_vendor_bundles
import apex83_design_profiles as a83
from apex_platform import find_chromium, find_libreoffice, is_reparse_link

__all__ = [
    'ARCHETYPES',
    'ARCHETYPE_PATTERN_MAP',
    'VENDOR_CONFIRM_TAG',
    'resolve_wcag_text_color',
    'normalize_palette',
    'resolve_slide_profile',
    'paginate_slide_specs',
    'compose_diverse_deck_pptx',
    'audit_deck_visual_and_diversity',
    'build_v7_interactive_html',
    'verify_html_3viewports',
    'main',
]

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent
REFERENCES_DIR = SKILL_ROOT / 'references'
VISUAL_PATTERNS_PATH = REFERENCES_DIR / 'visual-patterns.json'

VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'
BASE_W_IN = 13.333333
BASE_H_IN = 7.5
PRETENDARD_FONT = 'Pretendard'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

_EXTERNAL_URL_RE = re.compile(r'(?:https?://|wss?://|(?<![a-zA-Z0-9:])//[a-zA-Z0-9.-]+)', re.I)

ARCHETYPE_PATTERN_MAP: dict[str, dict[str, str]] = {
    'cover_executive': {
        'pattern_id': 'P59',
        'pattern_name': 'Hero Metric',
        'role': 'cover_divider',
        'default_profile': 'D10',
    },
    'strategy_pillars': {
        'pattern_id': 'P03',
        'pattern_name': '전략 필러',
        'role': 'executive_strategy',
        'default_profile': 'D01',
    },
    'architecture_layered': {
        'pattern_id': 'P21',
        'pattern_name': '레이어 아키텍처',
        'role': 'technical_architecture',
        'default_profile': 'D04',
    },
    'requirement_bento': {
        'pattern_id': 'P60',
        'pattern_name': 'Editorial Bento',
        'role': 'executive_strategy',
        'default_profile': 'D08',
    },
    'evaluation_split_chart': {
        'pattern_id': 'P47',
        'pattern_name': '평가 스코어카드',
        'role': 'data_cost',
        'default_profile': 'D05',
    },
    'wbs_gantt_timeline': {
        'pattern_id': 'P53',
        'pattern_name': 'Gantt Chart',
        'role': 'program_management',
        'default_profile': 'D09',
    },
    'evm_sla_scorecard': {
        'pattern_id': 'P58',
        'pattern_name': 'KPI Dashboard',
        'role': 'data_cost',
        'default_profile': 'D64',
    },
    'raid_matrix_2x2': {
        'pattern_id': 'P46',
        'pattern_name': '위험 매트릭스',
        'role': 'program_management',
        'default_profile': 'D09',
    },
    'evidence_guard_split': {
        'pattern_id': 'P42',
        'pattern_name': 'Gap Matrix',
        'role': 'program_management',
        'default_profile': 'D02',
    },
}
ARCHETYPES: tuple[str, ...] = tuple(ARCHETYPE_PATTERN_MAP.keys())

_DEFAULT_PALETTES: dict[str, dict[str, str]] = {
    'dark': {
        'bg': '#0F172A',
        'surface': '#1E293B',
        'ink': '#F8FAFC',
        'muted': '#CBD5E1',
        'line': '#334155',
        'accent': '#38BDF8',
        'accent_secondary': '#2DD4BF',
        'highlight': '#F59E0B',
    },
    'light': {
        'bg': '#F8FAFC',
        'surface': '#FFFFFF',
        'ink': '#0F172A',
        'muted': '#475569',
        'line': '#CBD5E1',
        'accent': '#0369A1',
        'accent_secondary': '#0F766E',
        'highlight': '#D97706',
    },
}


# ---------------------------------------------------------------------------
# Text Hygiene, Visual Patterns & WCAG Contrast Helpers
# ---------------------------------------------------------------------------

def _strip_dots(text: Any) -> str:
    """Remove prohibited middle dots from Korean copy without altering meaning."""
    s = str(text if text is not None else '').replace('\u00ad', ' ').replace('\u200b', '')
    for ch in DOTS:
        s = s.replace(ch, ', ')
    s = re.sub(r'\s*,\s*,\s*', ', ', s)
    s = re.sub(r'\s{2,}', ' ', s)
    return s.strip()


def _clip_box_text(text: Any, max_chars: int) -> str:
    cleaned = re.sub(r'\s+', ' ', _strip_dots(text)).strip()
    if len(cleaned) <= max_chars:
        return cleaned
    return cleaned[:max(4, max_chars - 3)].rstrip() + '...'


def _clean_nested(obj: Any) -> Any:
    if isinstance(obj, str):
        return _strip_dots(obj)
    if isinstance(obj, list):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, tuple):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _clean_nested(v) for k, v in obj.items()}
    return obj


def _load_visual_patterns() -> dict[str, dict[str, Any]]:
    if VISUAL_PATTERNS_PATH.is_file():
        data = json.loads(VISUAL_PATTERNS_PATH.read_text(encoding='utf-8'))
        return {p['id']: p for p in data.get('patterns', []) if isinstance(p, dict) and p.get('id')}
    return {}


def _rgb(hex_color: str) -> RGBColor:
    norm = a83.normalize_hex(hex_color).lstrip('#')
    return RGBColor.from_string(norm)


def _safe_hex(val: Any, fallback: str) -> str:
    if a83.is_valid_hex(val):
        return a83.normalize_hex(str(val))
    return a83.normalize_hex(fallback)


def resolve_wcag_text_color(
    bg_hex: str,
    preferred: str | None = None,
    *,
    palette: dict[str, Any] | None = None,
    role: str | None = None,
    min_ratio: float = 4.5,
) -> str:
    """Return a #RRGGBB foreground color guaranteed to achieve >= min_ratio on bg_hex."""
    bg_norm = _safe_hex(bg_hex, '#FFFFFF')
    candidates: list[str] = []

    if palette:
        if role == 'accent' and a83.is_valid_hex(palette.get('on_accent')):
            candidates.append(a83.normalize_hex(palette['on_accent']))
        if role == 'highlight' and a83.is_valid_hex(palette.get('on_highlight')):
            candidates.append(a83.normalize_hex(palette['on_highlight']))
        if role == 'accent_secondary' and a83.is_valid_hex(palette.get('on_accent_secondary')):
            candidates.append(a83.normalize_hex(palette['on_accent_secondary']))

    if a83.is_valid_hex(preferred):
        candidates.append(a83.normalize_hex(str(preferred)))

    if palette:
        for key in ('ink', 'bg'):
            if a83.is_valid_hex(palette.get(key)):
                candidates.append(a83.normalize_hex(palette[key]))

    for cand in candidates:
        if a83.contrast_ratio(cand, bg_norm) >= min_ratio:
            return cand

    fallbacks = ('#0F172A', '#FFFFFF', '#000000')
    return max(fallbacks, key=lambda c: a83.contrast_ratio(c, bg_norm))


def normalize_palette(raw_palette: dict[str, Any] | None, *, theme: str = 'light') -> dict[str, str]:
    """Normalize a 6/8-token palette and attach WCAG-safe on_* contrast colors."""
    base = dict(_DEFAULT_PALETTES['dark' if theme == 'dark' else 'light'])
    src = raw_palette or {}
    for key in a83.PALETTE_KEYS:
        if a83.is_valid_hex(src.get(key)):
            base[key] = a83.normalize_hex(src[key])
    for opt_key in ('on_accent', 'on_highlight', 'on_accent_secondary'):
        if a83.is_valid_hex(src.get(opt_key)):
            base[opt_key] = a83.normalize_hex(src[opt_key])

    base['ink'] = resolve_wcag_text_color(base['bg'], base['ink'], palette=base)
    if a83.contrast_ratio(base['muted'], base['bg']) < 4.5 or a83.contrast_ratio(base['muted'], base['surface']) < 4.5:
        base['muted'] = resolve_wcag_text_color(base['surface'], base['ink'], palette=base)

    base['on_surface'] = resolve_wcag_text_color(base['surface'], base['ink'], palette=base)
    base['on_bg'] = resolve_wcag_text_color(base['bg'], base['ink'], palette=base)
    base['on_accent'] = resolve_wcag_text_color(base['accent'], base.get('on_accent'), palette=base, role='accent')
    base['on_accent_secondary'] = resolve_wcag_text_color(
        base['accent_secondary'], base.get('on_accent_secondary'), palette=base, role='accent_secondary'
    )
    base['on_highlight'] = resolve_wcag_text_color(base['highlight'], base.get('on_highlight'), palette=base, role='highlight')
    base['accent_on_bg'] = resolve_wcag_text_color(base['bg'], base['accent'], palette=base)
    base['accent_on_surface'] = resolve_wcag_text_color(base['surface'], base['accent'], palette=base)
    return base


def _soft_tint(fg_hex: str, bg_hex: str, weight: float = 0.14) -> str:
    fr, fg, fb = a83.hex_to_rgb(_safe_hex(fg_hex, '#2563EB'))
    br, bg, bb = a83.hex_to_rgb(_safe_hex(bg_hex, '#FFFFFF'))
    r = int(round(fr * weight + br * (1.0 - weight)))
    g = int(round(fg * weight + bg * (1.0 - weight)))
    b = int(round(fb * weight + bb * (1.0 - weight)))
    return f'#{r:02X}{g:02X}{b:02X}'


_CATEGORY_DEFAULT_CHROME: dict[str, str] = {
    'CAT-01': 'editorial_bar',
    'CAT-02': 'institutional_band',
    'CAT-03': 'blueprint_grid',
    'CAT-04': 'corner_laser',
    'CAT-05': 'financial_ledger',
    'CAT-06': 'editorial_masthead',
    'CAT-07': 'bento_rounded',
    'CAT-08': 'clinical_capsule',
    'CAT-09': 'brutalist_frame',
    'CAT-10': 'agency_split',
    'CAT-11': 'cockpit_hud',
    'CAT-12': 'mondrian_signature',
}

_CHROME_DEFAULTS: dict[str, dict[str, Any]] = {
    'editorial_bar': {
        'header_layout': 'left-accent-bar',
        'card_style': 'clean-hairline',
        'corner_radius_pt': 4,
        'border_width_pt': 0.75,
        'accent_motif': 'vertical-rule',
        'grid_system': 'asymmetric-8-4',
        'bg_motif': 'clean-canvas',
    },
    'institutional_band': {
        'header_layout': 'top-full-banner',
        'card_style': 'bordered-official',
        'corner_radius_pt': 2,
        'border_width_pt': 1.0,
        'accent_motif': 'dual-band',
        'grid_system': '12-col',
        'bg_motif': 'subtle-ruled',
    },
    'blueprint_grid': {
        'header_layout': 'tech-coordinate-bar',
        'card_style': 'wireframe-node',
        'corner_radius_pt': 0,
        'border_width_pt': 1.0,
        'accent_motif': 'crosshair-grid',
        'grid_system': '12-col',
        'bg_motif': 'technical-dotgrid',
    },
    'corner_laser': {
        'header_layout': 'laser-corner-header',
        'card_style': 'glow-glass-card',
        'corner_radius_pt': 6,
        'border_width_pt': 1.25,
        'accent_motif': 'diagonal-beam',
        'grid_system': 'asymmetric-8-4',
        'bg_motif': 'radial-glow',
    },
    'financial_ledger': {
        'header_layout': 'double-rule-ledger',
        'card_style': 'ledger-ruled',
        'corner_radius_pt': 0,
        'border_width_pt': 0.75,
        'accent_motif': 'double-ledger-line',
        'grid_system': '12-col',
        'bg_motif': 'ledger-tint',
    },
    'editorial_masthead': {
        'header_layout': 'newspaper-masthead',
        'card_style': 'pullquote-frame',
        'corner_radius_pt': 2,
        'border_width_pt': 0.75,
        'accent_motif': 'serif-drop-rule',
        'grid_system': 'swiss-3col',
        'bg_motif': 'paper-grain',
    },
    'bento_rounded': {
        'header_layout': 'pill-badge-header',
        'card_style': 'soft-bento-pill',
        'corner_radius_pt': 10,
        'border_width_pt': 1.0,
        'accent_motif': 'floating-pill',
        'grid_system': 'bento-modular',
        'bg_motif': 'soft-mesh',
    },
    'clinical_capsule': {
        'header_layout': 'capsule-status-header',
        'card_style': 'rounded-capsule',
        'corner_radius_pt': 12,
        'border_width_pt': 1.0,
        'accent_motif': 'status-dot',
        'grid_system': 'capsule-flow',
        'bg_motif': 'clinical-wash',
    },
    'brutalist_frame': {
        'header_layout': 'heavy-block-header',
        'card_style': 'brutalist-hard-box',
        'corner_radius_pt': 0,
        'border_width_pt': 2.25,
        'accent_motif': 'hazard-stripe',
        'grid_system': 'split-50-50',
        'bg_motif': 'concrete-matte',
    },
    'agency_split': {
        'header_layout': 'split-editorial-header',
        'card_style': 'asymmetric-float',
        'corner_radius_pt': 6,
        'border_width_pt': 0.5,
        'accent_motif': 'split-divider',
        'grid_system': 'asymmetric-8-4',
        'bg_motif': 'editorial-split',
    },
    'cockpit_hud': {
        'header_layout': 'hud-telemetry-bar',
        'card_style': 'hud-tile',
        'corner_radius_pt': 4,
        'border_width_pt': 1.5,
        'accent_motif': 'tick-gauge',
        'grid_system': 'cockpit-4tile',
        'bg_motif': 'dark-hud',
    },
    'mondrian_signature': {
        'header_layout': 'asymmetric-art-block',
        'card_style': 'geometric-block',
        'corner_radius_pt': 0,
        'border_width_pt': 2.0,
        'accent_motif': 'primary-color-block',
        'grid_system': 'mondrian-grid',
        'bg_motif': 'art-canvas',
    },
    'aurora_ribbon': {
        'header_layout': 'asymmetric-art-block',
        'card_style': 'soft-bento-pill',
        'corner_radius_pt': 12,
        'border_width_pt': 1.0,
        'accent_motif': 'primary-color-block',
        'grid_system': 'bento-modular',
        'bg_motif': 'soft-mesh',
    },
}

_ARCHETYPE_MOTION_MAP: dict[str, str] = {
    'cover_executive': 'motion-cover',
    'strategy_pillars': 'motion-pillars',
    'architecture_layered': 'motion-architecture',
    'requirement_bento': 'motion-bento',
    'evaluation_split_chart': 'motion-evaluation',
    'wbs_gantt_timeline': 'motion-gantt',
    'evm_sla_scorecard': 'motion-scorecard',
    'raid_matrix_2x2': 'motion-raid',
    'evidence_guard_split': 'motion-evidence',
}


def _primary_font_name(font_spec: Any, fallback: str = PRETENDARD_FONT) -> str:
    raw = str(font_spec or '').strip()
    if not raw:
        return fallback
    first = raw.split(',')[0].strip().strip('"').strip("'")
    return first or fallback


def _css_font_stack(font_spec: Any, *, mono: bool = False) -> str:
    primary = _primary_font_name(font_spec, PRETENDARD_FONT)
    if mono:
        if primary.lower() == PRETENDARD_FONT.lower():
            return "'JetBrains Mono', 'Consolas', 'Pretendard', monospace"
        return f"'{primary}', 'JetBrains Mono', 'Pretendard', monospace"
    if primary.lower() == PRETENDARD_FONT.lower():
        return "'Pretendard', 'Malgun Gothic', system-ui, -apple-system, sans-serif"
    return f"'{primary}', 'Pretendard', 'Malgun Gothic', system-ui, -apple-system, sans-serif"


def _resolve_visual_dna(
    prof: dict[str, Any],
    visual_grammar: dict[str, Any],
    slide_spec: dict[str, Any] | None = None,
) -> dict[str, Any]:
    raw_dna = dict(prof.get('visual_dna') or {})
    if slide_spec and isinstance(slide_spec.get('visual_dna'), dict):
        raw_dna.update(slide_spec['visual_dna'])

    cat_id = str(prof.get('category_id') or '').strip().upper()
    chrome = str(raw_dna.get('chrome_style') or _CATEGORY_DEFAULT_CHROME.get(cat_id) or 'editorial_bar').strip().lower()
    if chrome not in _CHROME_DEFAULTS:
        chrome = _CATEGORY_DEFAULT_CHROME.get(cat_id, 'editorial_bar')

    defaults = _CHROME_DEFAULTS[chrome]
    border_style = str(visual_grammar.get('border_style') or '').lower()
    if 'corner_radius_pt' in raw_dna and raw_dna['corner_radius_pt'] is not None:
        radius_pt = int(round(float(raw_dna['corner_radius_pt'])))
    elif 'round' in border_style:
        m = re.search(r'(\d+)', border_style)
        radius_pt = int(m.group(1)) if m else 10
    else:
        radius_pt = int(defaults['corner_radius_pt'])

    if 'border_width_pt' in raw_dna and raw_dna['border_width_pt'] is not None:
        border_w = float(raw_dna['border_width_pt'])
    else:
        border_w = float(defaults['border_width_pt'])

    return {
        'chrome_style': chrome,
        'header_layout': str(raw_dna.get('header_layout') or defaults['header_layout']),
        'card_style': str(raw_dna.get('card_style') or defaults['card_style']),
        'corner_radius_pt': max(0, radius_pt),
        'border_width_pt': max(0.25, border_w),
        'accent_motif': str(raw_dna.get('accent_motif') or defaults['accent_motif']),
        'grid_system': str(raw_dna.get('grid_system') or defaults['grid_system']),
        'bg_motif': str(raw_dna.get('bg_motif') or defaults['bg_motif']),
    }


def _parse_heading_weight(val: Any) -> int:
    if isinstance(val, int):
        return val
    s = str(val or 'bold').strip().lower()
    mapping = {'thin': 100, 'light': 300, 'regular': 400, 'normal': 400, 'medium': 500, 'semibold': 600, 'bold': 700, 'extrabold': 800, 'black': 900}
    if s in mapping:
        return mapping[s]
    try:
        return int(s)
    except ValueError:
        return 700


def resolve_slide_profile(
    slide_spec: dict[str, Any],
    profile_specs: dict[str, dict[str, Any]] | None = None,
    catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Resolve palette, typography, visual_grammar, and pattern mapping for a slide."""
    archetype = str(slide_spec.get('archetype') or '').strip()
    if archetype not in ARCHETYPE_PATTERN_MAP:
        raise ValueError(f'Unsupported archetype {archetype!r}; expected one of {ARCHETYPES}')

    amap = ARCHETYPE_PATTERN_MAP[archetype]
    role = str(slide_spec.get('profile_role') or amap['role'])
    prof: dict[str, Any] | None = None

    spec_prof = slide_spec.get('profile')
    if isinstance(spec_prof, dict):
        prof = deepcopy(spec_prof)
    elif isinstance(spec_prof, str) and spec_prof.strip():
        pid = spec_prof.strip().upper()
        if profile_specs and pid in profile_specs:
            prof = deepcopy(profile_specs[pid])
        else:
            try:
                if hasattr(a83, 'resolve_profile_render_spec'):
                    prof = deepcopy(a83.resolve_profile_render_spec(pid, catalog))
                else:
                    prof = deepcopy(a83.get_profile(pid, catalog))
            except KeyError:
                prof = None

    if prof is None and profile_specs:
        for key in (archetype, role, amap['default_profile']):
            cand = profile_specs.get(key)
            if isinstance(cand, dict):
                prof = deepcopy(cand)
                break

    if prof is None:
        try:
            if hasattr(a83, 'resolve_profile_render_spec'):
                prof = deepcopy(a83.resolve_profile_render_spec(amap['default_profile'], catalog))
            else:
                prof = deepcopy(a83.get_profile(amap['default_profile'], catalog))
        except Exception:
            prof = {}

    theme = str(prof.get('theme') or ('dark' if archetype == 'cover_executive' else 'light')).lower()
    if theme not in ('light', 'dark'):
        theme = 'light'

    raw_palette = dict(prof.get('palette') or {})
    if isinstance(slide_spec.get('palette'), dict):
        raw_palette.update(slide_spec['palette'])
    palette = normalize_palette(raw_palette, theme=theme)

    raw_typo = dict(prof.get('typography') or {})
    if isinstance(slide_spec.get('typography'), dict):
        raw_typo.update(slide_spec['typography'])
    heading_font = str(raw_typo.get('heading_font') or PRETENDARD_FONT).strip() or PRETENDARD_FONT
    body_font = str(raw_typo.get('body_font') or PRETENDARD_FONT).strip() or PRETENDARD_FONT
    mono_font = str(raw_typo.get('mono_font') or PRETENDARD_FONT).strip() or PRETENDARD_FONT
    typography = {
        'heading_font': heading_font,
        'body_font': body_font,
        'mono_font': mono_font,
        'title_pt': float(raw_typo.get('title_pt') or (32 if archetype == 'cover_executive' else 22)),
        'body_pt': float(raw_typo.get('body_pt') or 11),
        'caption_pt': float(raw_typo.get('caption_pt') or 9.5),
        'heading_weight': _parse_heading_weight(raw_typo.get('heading_weight')),
        'tracking': str(raw_typo.get('tracking') or '-0.01em'),
    }

    raw_vg = dict(prof.get('visual_grammar') or {})
    if isinstance(slide_spec.get('visual_grammar'), dict):
        raw_vg.update(slide_spec['visual_grammar'])
    visual_grammar = {
        'grid_columns': int(raw_vg.get('grid_columns') or 12),
        'elevation': str(raw_vg.get('elevation') or 'flat'),
        'border_style': str(raw_vg.get('border_style') or 'hairline'),
        'chart_style': str(raw_vg.get('chart_style') or 'mckinsey'),
    }

    visual_dna = _resolve_visual_dna(prof, visual_grammar, slide_spec)

    patterns = _load_visual_patterns()
    pid = str(slide_spec.get('pattern_id') or amap['pattern_id']).upper()
    if patterns and pid not in patterns:
        raise ValueError(f'Unknown pattern_id {pid!r} not in visual-patterns.json')
    pinfo = patterns.get(pid, {})

    return {
        'profile_id': str(prof.get('id') or prof.get('profile_id') or amap['default_profile']),
        'profile_name': str(prof.get('name') or archetype),
        'category_id': str(prof.get('category_id') or ''),
        'theme': theme,
        'role': role,
        'archetype': archetype,
        'pattern_id': pid,
        'pattern_name': str(pinfo.get('name') or amap['pattern_name']),
        'palette': palette,
        'typography': typography,
        'visual_grammar': visual_grammar,
        'visual_dna': visual_dna,
    }


# ---------------------------------------------------------------------------
# Auto-Pagination Engine (Zero Truncation, Clean Split Across Slides)
# ---------------------------------------------------------------------------

def _with_page_suffix(title: str, idx: int, total: int) -> str:
    cleaned = _strip_dots(title)
    if total <= 1:
        return cleaned
    cleaned = re.sub(r'\s*\(\d+/\d+\)\s*$', '', cleaned).strip()
    return f'{cleaned} ({idx}/{total})'


def _estimate_wrapped_lines(text: str, box_w_in: float, font_pt: float) -> int:
    if not text:
        return 1
    usable_w_pt = max(24.0, (box_w_in - 0.16) * 72.0)
    avg_char_pt = font_pt * 0.88
    cpl = max(8, int(usable_w_pt / avg_char_pt))
    lines = 0
    for para in str(text).split('\n'):
        p = para.strip()
        lines += max(1, math.ceil(len(p) / cpl)) if p else 1
    return lines


def _split_text_by_budget(text: str, max_chars: int) -> list[str]:
    clean = _strip_dots(text)
    if len(clean) <= max_chars:
        return [clean] if clean else ['']
    segments: list[str] = []
    # Prefer splitting at newlines or sentence boundaries without losing any token
    tokens = re.split(r'(\n|(?<=[.!?])\s+|(?<=다\.)\s+|,\s+)', clean)
    buf = ''
    for tok in tokens:
        if not tok:
            continue
        if len(buf) + len(tok) <= max_chars:
            buf += tok
        else:
            if buf.strip():
                segments.append(buf.strip())
                buf = tok.lstrip()
            else:
                # Single long token fallback
                for i in range(0, len(tok), max_chars):
                    chunk = tok[i:i + max_chars].strip()
                    if chunk:
                        segments.append(chunk)
                buf = ''
    if buf.strip():
        segments.append(buf.strip())
    return segments or [clean]


def _paginate_requirement_bento(spec: dict[str, Any]) -> list[dict[str, Any]]:
    reqs = spec.get('requirements')
    if not isinstance(reqs, list) or not reqs:
        reqs = [spec.get('requirement') if isinstance(spec.get('requirement'), dict) else spec]

    raw_pages: list[dict[str, Any]] = []
    zone_keys = (
        'understanding',
        'strategy',
        'methodology',
        'process',
        'deliverables',
        'rnr',
        'verification',
        'evidence',
    )
    char_budget = int(spec.get('zone_char_budget') or 240)

    for req in reqs:
        if not isinstance(req, dict):
            continue
        split_zones: dict[str, list[str]] = {}
        max_parts = 1
        for k in zone_keys:
            val = req.get(k, '')
            if isinstance(val, list):
                joined = '\n'.join(_strip_dots(v) for v in val if str(v).strip())
            else:
                joined = _strip_dots(val)
            parts = _split_text_by_budget(joined, char_budget)
            split_zones[k] = parts
            if len(parts) > max_parts:
                max_parts = len(parts)

        for part_idx in range(max_parts):
            page_req = deepcopy(req)
            for k in zone_keys:
                parts = split_zones[k]
                if part_idx < len(parts):
                    page_req[k] = parts[part_idx]
                else:
                    page_req[k] = '(앞 장 계속)' if max_parts > 1 else ''
            page_spec = deepcopy(spec)
            page_spec.pop('requirements', None)
            page_spec['requirement'] = page_req
            req_id = _strip_dots(req.get('req_id') or '')
            req_title = _strip_dots(req.get('title') or req.get('name') or spec.get('title') or '요구사항 상세 대응')
            base_title = f'{req_id} {req_title}'.strip() if req_id and req_id not in req_title else req_title
            page_spec['_base_title'] = base_title
            raw_pages.append(page_spec)

    if not raw_pages:
        return [deepcopy(spec)]
    total = len(raw_pages)
    for i, pg in enumerate(raw_pages, 1):
        pg['title'] = _with_page_suffix(pg.pop('_base_title', pg.get('title', '요구사항 대응')), i, total)
        pg['_page_index'] = i
        pg['_page_total'] = total
    return raw_pages


def _paginate_list_field(
    spec: dict[str, Any],
    field_keys: tuple[str, ...],
    max_items: int,
    *,
    parallel_key: str | None = None,
) -> list[dict[str, Any]]:
    chosen_key = next((k for k in field_keys if isinstance(spec.get(k), list)), field_keys[0])
    items = list(spec.get(chosen_key) or [])
    secondary = list(spec.get(parallel_key) or []) if parallel_key else []
    total_len = max(len(items), len(secondary))
    if total_len <= max_items:
        out = deepcopy(spec)
        out['_page_index'] = 1
        out['_page_total'] = 1
        return [out]

    n_pages = math.ceil(total_len / max_items)
    pages: list[dict[str, Any]] = []
    base_title = str(spec.get('title') or '')
    for p_idx in range(n_pages):
        lo = p_idx * max_items
        hi = lo + max_items
        pg = deepcopy(spec)
        pg[chosen_key] = items[lo:hi]
        if parallel_key:
            pg[parallel_key] = secondary[lo:hi]
        pg['title'] = _with_page_suffix(base_title, p_idx + 1, n_pages)
        pg['_page_index'] = p_idx + 1
        pg['_page_total'] = n_pages
        pages.append(pg)
    return pages


def paginate_slide_specs(slide_specs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Expand dense slide specs cleanly into paginated pages with (1/N), (2/N) titles."""
    expanded: list[dict[str, Any]] = []
    for raw in slide_specs:
        spec = deepcopy(raw)
        arch = str(spec.get('archetype') or '').strip()
        if arch not in ARCHETYPE_PATTERN_MAP:
            raise ValueError(f'Unsupported archetype {arch!r}; expected one of {ARCHETYPES}')

        if arch == 'requirement_bento':
            expanded.extend(_paginate_requirement_bento(spec))
        elif arch == 'wbs_gantt_timeline':
            max_rows = min(8, max(1, int(spec.get('max_rows') or 8)))
            expanded.extend(_paginate_list_field(spec, ('tasks',), max_rows))
        elif arch == 'raid_matrix_2x2':
            max_rows = min(6, max(1, int(spec.get('max_rows') or 6)))
            expanded.extend(_paginate_list_field(spec, ('items', 'risks'), max_rows))
        elif arch == 'evaluation_split_chart':
            max_rows = min(7, max(1, int(spec.get('max_rows') or 7)))
            expanded.extend(_paginate_list_field(spec, ('criteria', 'rows'), max_rows))
        elif arch == 'evm_sla_scorecard':
            max_rows = min(7, max(1, int(spec.get('max_rows') or 7)))
            expanded.extend(_paginate_list_field(spec, ('rows', 'metrics'), max_rows))
        elif arch == 'strategy_pillars':
            max_cols = min(4, max(1, int(spec.get('max_pillars') or 4)))
            expanded.extend(_paginate_list_field(spec, ('pillars',), max_cols))
        elif arch == 'evidence_guard_split':
            max_items = min(5, max(1, int(spec.get('max_rows') or 5)))
            expanded.extend(_paginate_list_field(spec, ('verified_items', 'verified'), max_items, parallel_key='unconfirmed_items' if 'unconfirmed_items' in spec else 'unconfirmed'))
        else:
            spec['_page_index'] = 1
            spec['_page_total'] = 1
            expanded.append(spec)
    return expanded


# ---------------------------------------------------------------------------
# OOXML / python-pptx Drawing Primitives (Typography + Visual DNA + WCAG Safe)
# ---------------------------------------------------------------------------

def _set_run_font(
    run: Any,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
    latin_font: str = PRETENDARD_FONT,
) -> None:
    primary_latin = _primary_font_name(latin_font, PRETENDARD_FONT)
    run.font.name = primary_latin
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)
    rpr = run._r.get_or_add_rPr()
    for tag, typeface in (
        ('a:latin', primary_latin),
        ('a:ea', PRETENDARD_FONT),
        ('a:cs', PRETENDARD_FONT),
    ):
        ns_tag = f'{{{NS_A}}}' + tag.split(':', 1)[1]
        for existing in rpr.findall(ns_tag):
            rpr.remove(existing)
        el = OxmlElement(tag)
        el.set('typeface', typeface)
        rpr.append(el)


def _set_run_pretendard(
    run: Any,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
) -> None:
    _set_run_font(run, size_pt, color_hex, bold=bold, latin_font=PRETENDARD_FONT)


def _bind_chart_pretendard(
    chart_part_elem: Any,
    color_hex: str,
    size_pt: float = 9.5,
    *,
    latin_font: str = PRETENDARD_FONT,
) -> None:
    """Bind typography (latin_font + Pretendard a:ea/a:cs) inside chart XML text elements."""
    sz_hundredths = str(int(round(size_pt * 100)))
    hex_val = _safe_hex(color_hex, '#0F172A').lstrip('#')
    primary_latin = _primary_font_name(latin_font, PRETENDARD_FONT)
    for def_rpr in chart_part_elem.iter(f'{{{NS_A}}}defRPr'):
        def_rpr.set('sz', sz_hundredths)
        for tag, typeface in (
            ('latin', primary_latin),
            ('ea', PRETENDARD_FONT),
            ('cs', PRETENDARD_FONT),
        ):
            for existing in def_rpr.findall(f'{{{NS_A}}}{tag}'):
                def_rpr.remove(existing)
            el = OxmlElement(f'a:{tag}')
            el.set('typeface', typeface)
            def_rpr.append(el)
        if def_rpr.find(f'{{{NS_A}}}solidFill') is None:
            sf = OxmlElement('a:solidFill')
            srgb = OxmlElement('a:srgbClr')
            srgb.set('val', hex_val)
            sf.append(srgb)
            def_rpr.insert(0, sf)


def _style_tf(
    tf: Any,
    text: str,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    pad_x: float = 0.08,
    pad_y: float = 0.04,
    font_name: str = PRETENDARD_FONT,
) -> None:
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(pad_x)
    tf.margin_right = Inches(pad_x)
    tf.margin_top = Inches(pad_y)
    tf.margin_bottom = Inches(pad_y)
    tf.vertical_anchor = anchor
    lines = _strip_dots(text).split('\n') or ['']
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(2)
        run = p.add_run()
        run.text = line
        _set_run_font(run, size_pt, color_hex, bold=bold, latin_font=font_name)


def _set_cell_border(
    cell: Any,
    side: str,
    color_hex: str | None,
    width_pt: float = 0.75,
    dash: str | None = None,
) -> None:
    """Set OOXML table cell border (L/R/T/B) in valid CT_TableCellProperties child order."""
    tcPr = cell._tc.get_or_add_tcPr()
    tag = f'a:ln{side}'
    ns_tag = f'{{{NS_A}}}ln{side}'
    for existing in tcPr.findall(ns_tag):
        tcPr.remove(existing)
    ln = OxmlElement(tag)
    if color_hex is None or width_pt <= 0:
        ln.append(OxmlElement('a:noFill'))
    else:
        ln.set('w', str(int(round(width_pt * 12700))))
        ln.set('cap', 'flat')
        ln.set('cmpd', 'sng')
        ln.set('algn', 'ctr')
        sf = OxmlElement('a:solidFill')
        srgb = OxmlElement('a:srgbClr')
        srgb.set('val', _safe_hex(color_hex, '#CBD5E1').lstrip('#'))
        sf.append(srgb)
        ln.append(sf)
        if dash:
            prst = OxmlElement('a:prstDash')
            prst.set('val', dash)
            ln.append(prst)
    # Place lnL/lnR/lnT/lnB before fillProperties so OOXML schema order is preserved
    side_order = ('lnL', 'lnR', 'lnT', 'lnB')
    insert_pos = 0
    target_rank = side_order.index(f'ln{side}')
    for child in tcPr:
        local = child.tag.split('}')[-1]
        if local in side_order and side_order.index(local) < target_rank:
            insert_pos += 1
        elif local in side_order:
            break
    tcPr.insert(insert_pos, ln)


class _CanvasCtx:
    """Coordinate-scaled slide helper ensuring zero out-of-bounds shapes, visual_dna geometry, and WCAG safety."""

    def __init__(self, slide: Any, sx: float, sy: float, resolved: dict[str, Any], *, canvas_bg_override: str | None = None):
        self.slide = slide
        self.sx = sx
        self.sy = sy
        self.smin = min(sx, sy)
        self.resolved = resolved
        self.palette = resolved['palette']
        self.typography = resolved['typography']
        self.vg = resolved['visual_grammar']
        self.visual_dna = dict(resolved.get('visual_dna') or _resolve_visual_dna({}, self.vg))
        self.chrome_style = str(self.visual_dna.get('chrome_style') or 'editorial_bar')
        self.corner_radius_pt = float(
            self.visual_dna['corner_radius_pt'] if self.visual_dna.get('corner_radius_pt') is not None else 4
        )
        self.border_width_pt = float(self.visual_dna.get('border_width_pt') or 1.0)
        self.heading_font = str(self.typography.get('heading_font') or PRETENDARD_FONT)
        self.body_font = str(self.typography.get('body_font') or PRETENDARD_FONT)
        raw_mono = str(self.typography.get('mono_font') or PRETENDARD_FONT)
        self.mono_font = PRETENDARD_FONT if _primary_font_name(raw_mono, PRETENDARD_FONT).lower() == 'd2coding' else raw_mono
        self.canvas_bg = canvas_bg_override or self.palette['bg']
        self.canvas_fg = resolve_wcag_text_color(self.canvas_bg, self.palette['ink'], palette=self.palette)
        self.canvas_muted = resolve_wcag_text_color(self.canvas_bg, self.palette['muted'], palette=self.palette)
        self.canvas_accent_fg = resolve_wcag_text_color(self.canvas_bg, self.palette['accent'], palette=self.palette)
        self.rounded = self.corner_radius_pt > 0

    def rect(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        text: str = '',
        *,
        fill: str | None = None,
        stroke: str | None = None,
        stroke_pt: float | None = None,
        size_pt: float = 11.0,
        fg: str | None = None,
        bold: bool = False,
        align: PP_ALIGN = PP_ALIGN.LEFT,
        anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
        rounded: bool | None = None,
        radius_pt: float | None = None,
        pill: bool = False,
        dash: str | None = None,
        pad_x: float = 0.08,
        pad_y: float = 0.04,
        font_name: str | None = None,
        name: str | None = None,
    ) -> Any:
        if pill:
            eff_radius = 999.0
        elif rounded is False:
            eff_radius = 0.0
        elif radius_pt is not None:
            eff_radius = max(0.0, float(radius_pt))
        elif rounded is True:
            eff_radius = float(self.corner_radius_pt) if self.corner_radius_pt > 0 else 0.0
        else:
            eff_radius = float(self.corner_radius_pt)

        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if eff_radius > 0 else MSO_SHAPE.RECTANGLE
        sh = self.slide.shapes.add_shape(
            shape_type,
            Inches(x * self.sx),
            Inches(y * self.sy),
            Inches(max(0.02, w * self.sx)),
            Inches(max(0.02, h * self.sy)),
        )
        if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
            try:
                min_dim_pt = max(1.0, min(max(0.02, w * self.sx), max(0.02, h * self.sy)) * 72.0)
                adj = 0.5 if eff_radius >= 900.0 else min(0.5, max(0.01, eff_radius / min_dim_pt))
                sh.adjustments[0] = adj
            except Exception:
                pass
        if fill:
            sh.fill.solid()
            sh.fill.fore_color.rgb = _rgb(fill)
        else:
            sh.fill.background()
        eff_stroke_pt = self.border_width_pt if stroke_pt is None else float(stroke_pt)
        if stroke and eff_stroke_pt > 0:
            sh.line.color.rgb = _rgb(stroke)
            sh.line.width = Pt(eff_stroke_pt)
            if dash:
                ln = sh.line._get_or_add_ln()
                for ex in ln.findall(f'{{{NS_A}}}prstDash'):
                    ln.remove(ex)
                pd = OxmlElement('a:prstDash')
                pd.set('val', dash)
                ln.append(pd)
        else:
            sh.line.fill.background()

        bg_for_text = fill if fill else self.canvas_bg
        safe_fg = resolve_wcag_text_color(bg_for_text, fg, palette=self.palette)
        chosen_font = font_name or (self.heading_font if (bold or size_pt >= 14.0) else self.body_font)
        if text:
            _style_tf(
                sh.text_frame,
                text,
                size_pt * self.smin,
                safe_fg,
                bold=bold,
                align=align,
                anchor=anchor,
                pad_x=pad_x * self.sx,
                pad_y=pad_y * self.sy,
                font_name=chosen_font,
            )
        if name:
            sh.name = name
        return sh

    def oval(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        fill: str | None = None,
        stroke: str | None = None,
        stroke_pt: float = 0.75,
        name: str | None = None,
    ) -> Any:
        sh = self.slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(x * self.sx),
            Inches(y * self.sy),
            Inches(max(0.04, w * self.sx)),
            Inches(max(0.04, h * self.sy)),
        )
        if fill:
            sh.fill.solid()
            sh.fill.fore_color.rgb = _rgb(fill)
        else:
            sh.fill.background()
        if stroke and stroke_pt > 0:
            sh.line.color.rgb = _rgb(stroke)
            sh.line.width = Pt(stroke_pt)
        else:
            sh.line.fill.background()
        if name:
            sh.name = name
        return sh

    def textbox(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        text: str,
        *,
        size_pt: float = 11.0,
        fg: str | None = None,
        bg_hint: str | None = None,
        bold: bool = False,
        align: PP_ALIGN = PP_ALIGN.LEFT,
        anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
        pad_x: float = 0.06,
        pad_y: float = 0.04,
        font_name: str | None = None,
        name: str | None = None,
    ) -> Any:
        tb = self.slide.shapes.add_textbox(
            Inches(x * self.sx),
            Inches(y * self.sy),
            Inches(max(0.05, w * self.sx)),
            Inches(max(0.05, h * self.sy)),
        )
        bg_ref = bg_hint or self.canvas_bg
        safe_fg = resolve_wcag_text_color(bg_ref, fg, palette=self.palette)
        chosen_font = font_name or (self.heading_font if (bold or size_pt >= 14.0) else self.body_font)
        _style_tf(
            tb.text_frame,
            text,
            size_pt * self.smin,
            safe_fg,
            bold=bold,
            align=align,
            anchor=anchor,
            pad_x=pad_x * self.sx,
            pad_y=pad_y * self.sy,
            font_name=chosen_font,
        )
        if name:
            tb.name = name
        return tb

    def card(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        fill: str | None = None,
        stroke: str | None = None,
        stroke_pt: float | None = None,
        accent_color: str | None = None,
        name: str | None = None,
    ) -> Any:
        return _draw_card(
            self,
            x,
            y,
            w,
            h,
            fill=fill,
            stroke=stroke,
            stroke_pt=stroke_pt,
            accent_color=accent_color,
            name=name,
        )

    def table(
        self,
        headers: list[str],
        rows: list[list[str]],
        *,
        x: float,
        y: float,
        w: float,
        h: float,
        col_weights: list[float] | None = None,
        font_size: float = 9.5,
        name: str = 'V7_NATIVE_TABLE',
    ) -> Any:
        return _draw_table(
            self,
            headers,
            rows,
            x=x,
            y=y,
            w=w,
            h=h,
            col_weights=col_weights,
            font_size=font_size,
            name=name,
        )


def _draw_card(
    ctx: _CanvasCtx,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str | None = None,
    stroke: str | None = None,
    stroke_pt: float | None = None,
    accent_color: str | None = None,
    name: str | None = None,
) -> Any:
    """Render a structural card container tailored to the active visual_dna.chrome_style."""
    pal = ctx.palette
    cs = ctx.chrome_style
    acc = accent_color or pal['accent']
    card_fill = fill or pal['surface']
    bw = ctx.border_width_pt if stroke_pt is None else float(stroke_pt)

    if cs == 'brutalist_frame':
        # Hard offset block backing drawn BEFORE foreground card (0pt sharp, thick border)
        ctx.rect(x + 0.05, y + 0.05, w, h, fill=pal['ink'], rounded=False)
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['ink'],
            stroke_pt=max(2.0, bw),
            rounded=False,
            name=name,
        )
        return card

    if cs == 'blueprint_grid':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['line'],
            stroke_pt=bw,
            rounded=False,
            dash='dash',
            name=name,
        )
        tick = min(0.14, w * 0.12, h * 0.12)
        ctx.rect(x, y, tick, 0.025, fill=acc, rounded=False)
        ctx.rect(x, y, 0.025, tick, fill=acc, rounded=False)
        ctx.rect(x + w - tick, y + h - 0.025, tick, 0.025, fill=acc, rounded=False)
        ctx.rect(x + w - 0.025, y + h - tick, 0.025, tick, fill=acc, rounded=False)
        return card

    if cs == 'corner_laser':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or acc,
            stroke_pt=max(1.0, bw),
            name=name,
        )
        beam = min(0.32, w * 0.18)
        ctx.rect(x, y, beam, 0.04, fill=pal['highlight'], rounded=False)
        ctx.rect(x, y, 0.04, min(0.28, h * 0.20), fill=pal['highlight'], rounded=False)
        ctx.oval(x + w - 0.15, y + 0.06, 0.09, 0.09, fill=acc)
        return card

    if cs == 'financial_ledger':
        card = ctx.rect(x, y, w, h, fill=card_fill, stroke=None, rounded=False, name=name)
        ctx.rect(x, y, w, 0.035, fill=acc, rounded=False)
        ctx.rect(x, y + h - 0.02, w, 0.02, fill=stroke or pal['line'], rounded=False)
        return card

    if cs == 'editorial_masthead':
        card = ctx.rect(x, y, w, h, fill=card_fill, stroke=None, rounded=False, name=name)
        ctx.rect(x, y, w, 0.04, fill=pal['ink'], rounded=False)
        ctx.rect(x, y + h - 0.015, w, 0.015, fill=stroke or pal['line'], rounded=False)
        return card

    if cs == 'bento_rounded':
        rad = max(8.0, ctx.corner_radius_pt)
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['line'],
            stroke_pt=bw,
            radius_pt=rad,
            name=name,
        )
        ctx.rect(x + 0.14, y + 0.06, min(0.60, w * 0.28), 0.05, fill=acc, pill=True)
        return card

    if cs == 'clinical_capsule':
        rad = max(10.0, ctx.corner_radius_pt)
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or acc,
            stroke_pt=bw,
            radius_pt=rad,
            name=name,
        )
        ctx.oval(x + w - 0.18, y + 0.09, 0.09, 0.09, fill=pal['accent_secondary'])
        return card

    if cs == 'agency_split':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=None,
            name=name,
        )
        ctx.rect(x, y, 0.08, h, fill=acc, rounded=False)
        return card

    if cs == 'cockpit_hud':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or acc,
            stroke_pt=max(1.25, bw),
            name=name,
        )
        ctx.rect(x, y, min(0.75, w * 0.35), 0.045, fill=pal['accent_secondary'], rounded=False)
        ctx.oval(x + w - 0.17, y + 0.06, 0.08, 0.08, fill=pal['highlight'])
        return card

    if cs == 'mondrian_signature':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['ink'],
            stroke_pt=max(1.8, bw),
            rounded=False,
            name=name,
        )
        b1 = min(0.42, w * 0.22)
        b2 = min(0.24, w * 0.14)
        ctx.rect(x, y, b1, 0.06, fill=acc, rounded=False)
        ctx.rect(x + b1, y, b2, 0.06, fill=pal['highlight'], rounded=False)
        return card

    if cs == 'aurora_ribbon':
        rad = max(10.0, ctx.corner_radius_pt)
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['line'],
            stroke_pt=bw,
            radius_pt=rad,
            name=name,
        )
        half = min(0.65, w * 0.28)
        ctx.rect(x + 0.14, y + 0.05, half, 0.04, fill=acc, pill=True)
        ctx.rect(x + 0.18 + half, y + 0.05, half * 0.65, 0.04, fill=pal['accent_secondary'], pill=True)
        return card

    if cs == 'institutional_band':
        card = ctx.rect(
            x, y, w, h,
            fill=card_fill,
            stroke=stroke or pal['line'],
            stroke_pt=bw,
            name=name,
        )
        ctx.rect(x, y, w, 0.045, fill=acc, rounded=False)
        return card

    # Default: editorial_bar
    card = ctx.rect(
        x, y, w, h,
        fill=card_fill,
        stroke=stroke or pal['line'],
        stroke_pt=bw,
        name=name,
    )
    ctx.rect(x, y, 0.05, h, fill=acc, rounded=False)
    return card


def _draw_table(
    ctx: _CanvasCtx,
    headers: list[str],
    rows: list[list[str]],
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    col_weights: list[float] | None = None,
    font_size: float = 9.5,
    name: str = 'V7_NATIVE_TABLE',
) -> Any:
    """Render an OOXML native table styled by visual_dna (borders, headers, typography)."""
    pal = ctx.palette
    cs = ctx.chrome_style
    n_cols = max(1, len(headers))
    safe_rows = rows if rows else [['항목 없음'] + [''] * (n_cols - 1)]

    # Chrome-specific outer frame drawn BEFORE table so no occlusion occurs
    if cs == 'brutalist_frame':
        ctx.rect(x - 0.02, y - 0.02, w + 0.04, h + 0.04, fill=None, stroke=pal['ink'], stroke_pt=max(2.0, ctx.border_width_pt), rounded=False)
    elif cs in ('financial_ledger', 'editorial_masthead'):
        ctx.rect(x, max(1.50, y - 0.05), w, 0.03, fill=pal['accent'], rounded=False)
    elif cs == 'cockpit_hud':
        ctx.rect(x - 0.02, y - 0.02, w + 0.04, h + 0.04, fill=None, stroke=pal['accent'], stroke_pt=1.25, rounded=False)

    tbl_shape = ctx.slide.shapes.add_table(
        len(safe_rows) + 1,
        n_cols,
        Inches(x * ctx.sx),
        Inches(y * ctx.sy),
        Inches(w * ctx.sx),
        Inches(h * ctx.sy),
    )
    tbl = tbl_shape.table
    if col_weights and len(col_weights) == n_cols:
        tot = sum(col_weights) or 1.0
        for col, wt in zip(tbl.columns, col_weights):
            col.width = Inches(w * ctx.sx * (wt / tot))

    hdr_fill = pal['ink'] if cs in ('brutalist_frame', 'editorial_masthead', 'mondrian_signature') else pal['accent']
    hdr_fg = resolve_wcag_text_color(hdr_fill, pal['bg'] if hdr_fill == pal['ink'] else pal['on_accent'], palette=pal)
    bw = max(0.5, ctx.border_width_pt)

    for r_idx, row_vals in enumerate([headers] + safe_rows):
        is_hdr = r_idx == 0
        bg = hdr_fill if is_hdr else (pal['surface'] if r_idx % 2 == 1 else pal['bg'])
        if not is_hdr and bg == pal['bg'] and ctx.canvas_bg != pal['bg']:
            bg = pal['surface']
        fg = hdr_fg if is_hdr else resolve_wcag_text_color(bg, pal['ink'], palette=pal)
        row_font = ctx.heading_font if is_hdr else ctx.body_font
        for c_idx in range(n_cols):
            cell = tbl.cell(r_idx, c_idx)
            # Apply chrome-specific OOXML cell borders BEFORE fill
            if cs in ('financial_ledger', 'editorial_masthead'):
                _set_cell_border(cell, 'L', None, 0)
                _set_cell_border(cell, 'R', None, 0)
                _set_cell_border(cell, 'T', pal['accent'] if is_hdr else pal['line'], 1.25 if is_hdr else 0.5)
                _set_cell_border(cell, 'B', pal['accent'] if is_hdr else pal['line'], 1.5 if is_hdr else 0.5)
            elif cs in ('brutalist_frame', 'mondrian_signature'):
                b_col = pal['ink']
                b_w = max(1.75, bw)
                for side in ('L', 'R', 'T', 'B'):
                    _set_cell_border(cell, side, b_col, b_w)
            elif cs == 'blueprint_grid':
                for side in ('L', 'R', 'T', 'B'):
                    _set_cell_border(cell, side, pal['line'], 0.75, dash='dash')
            elif cs == 'cockpit_hud':
                for side in ('L', 'R', 'T', 'B'):
                    _set_cell_border(cell, side, pal['accent'] if is_hdr else pal['line'], 0.85)
            else:
                _set_cell_border(cell, 'L', None if cs == 'agency_split' else pal['line'], 0 if cs == 'agency_split' else 0.5)
                _set_cell_border(cell, 'R', None if cs == 'agency_split' else pal['line'], 0 if cs == 'agency_split' else 0.5)
                _set_cell_border(cell, 'T', pal['line'], 0.5)
                _set_cell_border(cell, 'B', pal['line'], 0.75 if is_hdr else 0.5)

            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg)
            cell_txt = str(row_vals[c_idx] if c_idx < len(row_vals) else '')
            _style_tf(
                cell.text_frame,
                cell_txt,
                font_size * ctx.smin,
                fg,
                bold=is_hdr,
                align=PP_ALIGN.LEFT,
                pad_x=0.05 * ctx.sx,
                pad_y=0.03 * ctx.sy,
                font_name=row_font,
            )
    tbl_shape.name = name
    return tbl_shape


def _fit_chrome_governing(text: str) -> tuple[str, float]:
    """Ensure governing banner text fits cleanly within 0.38-0.42in chrome height without occlusion."""
    clean = re.sub(r'\s+', ' ', _strip_dots(text or '')).strip()
    if not clean:
        return '원문 근거 기반 핵심 제안 구조', 10.5
    if len(clean) <= 68:
        return clean, 10.5
    if len(clean) <= 92:
        return clean, 9.0
    cut = clean[:88].rsplit(' ', 1)[0].strip() or clean[:88]
    return cut.rstrip('.,;') + '...', 9.0


def _init_slide_chrome(
    ctx: _CanvasCtx,
    spec: dict[str, Any],
    slide_no: int,
    total_slides: int,
    deck_title: str,
) -> None:
    """Render slide header/governing/footer chrome across all 12+ visual_dna chrome_styles."""
    pal = ctx.palette
    res = ctx.resolved
    cs = ctx.chrome_style
    eyebrow = _strip_dots(spec.get('eyebrow') or res['pattern_name'])
    title = re.sub(r'\s+', ' ', _strip_dots(spec.get('title') or f'Slide {slide_no}')).strip()
    governing, gov_pt = _fit_chrome_governing(spec.get('governing') or spec.get('subtitle') or '원문 근거 기반 핵심 제안 구조')
    footer = _strip_dots(spec.get('footer') or deck_title or 'APEX V7.0.0 Visual Render Bridge')
    title_pt = min(22.5, max(17.0, ctx.typography['title_pt'] * 0.90))
    if cs in ('agency_split', 'mondrian_signature') and len(title) > 32:
        title_pt = min(title_pt, 16.5)
    elif len(title) > 46:
        title_pt = min(title_pt, 18.0)
    prof_tag = f'PROFILE {res["profile_id"]} / {res["archetype"]}'
    meta_eyebrow = f'{eyebrow} / {res["pattern_id"]} {res["pattern_name"]}'
    page_tag = f'{slide_no:02d} / {total_slides:02d}'

    if cs == 'institutional_band':
        # Full-width top header band with on_accent title + dual bottom official rule
        ctx.rect(0.0, 0.0, 13.333, 0.94, fill=pal['accent'], rounded=False, name=f'S{slide_no}_INST_BAND')
        ctx.textbox(0.48, 0.08, 8.20, 0.24, meta_eyebrow, size_pt=9.0, fg=pal['on_accent'], bg_hint=pal['accent'], bold=False, pad_y=0.01, font_name=ctx.body_font)
        ctx.rect(8.88, 0.08, 3.94, 0.26, prof_tag, fill=pal['surface'], stroke=pal['highlight'], stroke_pt=1.0, size_pt=8.2, fg=pal['on_surface'], bold=False, align=PP_ALIGN.CENTER, font_name=ctx.body_font)
        ctx.textbox(0.48, 0.36, 12.34, 0.52, title, size_pt=title_pt, fg=pal['on_accent'], bg_hint=pal['accent'], bold=True, pad_y=0.02, font_name=ctx.heading_font)
        ctx.rect(0.0, 0.94, 13.333, 0.04, fill=pal['highlight'], rounded=False)
        ctx.rect(0.0, 0.99, 13.333, 0.02, fill=pal['accent_secondary'], rounded=False)
        ctx.rect(0.48, 1.05, 12.34, 0.40, governing, fill=pal['surface'], stroke=pal['line'], size_pt=gov_pt, fg=pal['on_surface'], bold=True, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.0, 6.95, 13.333, 0.55, fill=pal['surface'], rounded=False)
        ctx.rect(0.0, 6.95, 13.333, 0.025, fill=pal['accent'], rounded=False)
        ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=9.0, fg=pal['muted'], bg_hint=pal['surface'], pad_y=0.02)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.5, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02)
        return

    if cs == 'blueprint_grid':
        # Technical coordinate frame + engineering crosshair ticks + monospace eyebrow
        ctx.rect(0.24, 0.14, 12.85, 7.22, fill=None, stroke=pal['line'], stroke_pt=ctx.border_width_pt, rounded=False, name=f'S{slide_no}_BLUEPRINT_FRAME')
        for cx, cy in ((0.24, 0.14), (12.89, 0.14), (0.24, 7.33), (12.89, 7.33)):
            ctx.rect(cx, cy, 0.20, 0.025, fill=pal['accent'], rounded=False)
        for tx in (2.2, 4.4, 6.6, 8.8, 11.0):
            ctx.rect(tx, 0.14, 0.02, 0.07, fill=pal['accent'], rounded=False)
            ctx.rect(tx, 7.29, 0.02, 0.07, fill=pal['accent'], rounded=False)
        ctx.textbox(0.48, 0.20, 8.00, 0.24, f'[GRID] {meta_eyebrow}', size_pt=9.0, fg=ctx.canvas_accent_fg, bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.rect(8.62, 0.19, 4.20, 0.26, prof_tag, fill=pal['surface'], stroke=pal['accent'], stroke_pt=1.0, size_pt=8.2, fg=pal['on_surface'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.mono_font)
        ctx.textbox(0.48, 0.46, 12.34, 0.46, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.02, font_name=ctx.heading_font)
        ctx.rect(0.48, 0.96, 12.34, 0.02, fill=pal['line'], dash='dash', rounded=False)
        ctx.rect(0.48, 1.02, 12.34, 0.42, fill=pal['surface'], stroke=pal['line'], rounded=False, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 1.02, 0.08, 0.42, fill=pal['accent'], rounded=False)
        ctx.textbox(0.64, 1.04, 12.06, 0.38, governing, size_pt=gov_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(0.48, 6.96, 12.34, 0.02, fill=pal['line'], rounded=False)
        ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=8.8, fg=ctx.canvas_muted, pad_y=0.02, font_name=ctx.mono_font)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.0, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02, font_name=ctx.mono_font)
        return

    if cs == 'corner_laser':
        # Corner bright emitter accent lines + high-contrast framed header
        ctx.oval(0.24, 0.14, 0.12, 0.12, fill=pal['highlight'])
        ctx.rect(0.38, 0.18, 4.10, 0.03, fill=pal['accent'], rounded=False)
        ctx.rect(0.28, 0.28, 0.03, 1.15, fill=pal['accent_secondary'], rounded=False)
        ctx.rect(8.95, 7.32, 4.10, 0.03, fill=pal['highlight'], rounded=False)
        ctx.rect(13.02, 6.00, 0.03, 1.35, fill=pal['accent'], rounded=False)
        ctx.rect(0.48, 0.24, 12.34, 0.72, fill=pal['surface'], stroke=pal['accent'], stroke_pt=max(1.25, ctx.border_width_pt), name=f'S{slide_no}_LASER_HDR')
        ctx.textbox(0.64, 0.28, 7.90, 0.24, meta_eyebrow, size_pt=9.0, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.rect(8.72, 0.28, 3.94, 0.25, prof_tag, fill=pal['highlight'], size_pt=8.2, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER)
        ctx.textbox(0.64, 0.52, 12.02, 0.42, title, size_pt=title_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.02, 12.34, 0.42, governing, fill=_soft_tint(pal['accent'], pal['surface'], 0.12), stroke=pal['line'], size_pt=gov_pt, fg=pal['on_surface'], bold=True, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 6.96, 12.34, 0.02, fill=pal['accent'], rounded=False)
        ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.02)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02)
        return

    if cs == 'financial_ledger':
        # Classic double horizontal rules top & bottom + crisp tabular alignment
        ctx.rect(0.48, 0.16, 12.34, 0.045, fill=pal['accent'], rounded=False, name=f'S{slide_no}_LEDGER_TOP1')
        ctx.rect(0.48, 0.23, 12.34, 0.015, fill=pal['line'], rounded=False, name=f'S{slide_no}_LEDGER_TOP2')
        ctx.textbox(0.48, 0.27, 8.00, 0.22, meta_eyebrow, size_pt=9.0, fg=ctx.canvas_muted, bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.textbox(8.60, 0.27, 4.22, 0.22, prof_tag, size_pt=8.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01, font_name=ctx.mono_font)
        ctx.textbox(0.48, 0.50, 12.34, 0.44, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 0.96, 12.34, 0.03, fill=pal['accent'], rounded=False)
        ctx.rect(0.48, 1.01, 12.34, 0.015, fill=pal['line'], rounded=False)
        ctx.rect(0.48, 1.06, 12.34, 0.38, governing, fill=pal['surface'], stroke=None, size_pt=gov_pt, fg=pal['on_surface'], bold=True, rounded=False, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 1.44, 12.34, 0.015, fill=pal['line'], rounded=False)
        ctx.rect(0.48, 6.95, 12.34, 0.015, fill=pal['line'], rounded=False)
        ctx.rect(0.48, 6.99, 12.34, 0.035, fill=pal['accent'], rounded=False)
        ctx.textbox(0.48, 7.05, 10.60, 0.28, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.01)
        ctx.textbox(11.30, 7.05, 1.52, 0.28, page_tag, size_pt=9.5, fg=ctx.canvas_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01)
        return

    if cs == 'editorial_masthead':
        # Thick top masthead rule + serif heading style + drop rule
        ctx.rect(0.48, 0.16, 12.34, 0.065, fill=pal['ink'], rounded=False, name=f'S{slide_no}_MASTHEAD_TOP')
        ctx.textbox(0.48, 0.25, 8.00, 0.22, meta_eyebrow.upper(), size_pt=8.8, fg=ctx.canvas_muted, bold=True, pad_y=0.01)
        ctx.textbox(8.60, 0.25, 4.22, 0.22, prof_tag, size_pt=8.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01)
        ctx.rect(0.48, 0.48, 12.34, 0.015, fill=pal['line'], rounded=False)
        ctx.textbox(0.48, 0.51, 12.34, 0.46, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 0.99, 2.30, 0.04, fill=pal['accent'], rounded=False)
        ctx.rect(2.84, 1.00, 9.98, 0.015, fill=pal['line'], rounded=False)
        ctx.rect(0.48, 1.07, 12.34, 0.38, fill=pal['surface'], stroke=None, rounded=False, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 1.07, 0.06, 0.38, fill=pal['accent'], rounded=False)
        ctx.textbox(0.62, 1.09, 12.08, 0.34, governing, size_pt=gov_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(0.48, 6.96, 12.34, 0.02, fill=pal['ink'], rounded=False)
        ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.02)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.5, fg=ctx.canvas_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02)
        return

    if cs == 'bento_rounded':
        # ROUNDED_RECTANGLE soft pill badges + rounded bento containers (>= 8pt radius)
        rad = max(8.0, ctx.corner_radius_pt)
        ctx.rect(0.48, 0.18, 12.34, 0.78, fill=pal['surface'], stroke=pal['line'], radius_pt=rad, name=f'S{slide_no}_BENTO_HDR')
        ctx.rect(0.64, 0.25, 4.60, 0.25, meta_eyebrow, fill=_soft_tint(pal['accent'], pal['bg'], 0.16), stroke=pal['accent'], size_pt=8.5, fg=pal['accent_on_bg'], bold=True, align=PP_ALIGN.CENTER, pill=True)
        ctx.rect(8.72, 0.25, 3.94, 0.25, prof_tag, fill=pal['accent'], size_pt=8.2, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, pill=True)
        ctx.textbox(0.64, 0.53, 12.02, 0.40, title, size_pt=title_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.03, 12.34, 0.42, governing, fill=pal['surface'], stroke=pal['accent_secondary'], size_pt=gov_pt, fg=pal['on_surface'], bold=True, radius_pt=rad, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 6.96, 12.34, 0.36, fill=pal['surface'], stroke=pal['line'], radius_pt=rad)
        ctx.textbox(0.64, 6.99, 10.40, 0.30, footer, size_pt=9.0, fg=pal['muted'], bg_hint=pal['surface'], pad_y=0.01)
        ctx.textbox(11.20, 6.99, 1.46, 0.30, page_tag, size_pt=9.2, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01)
        return

    if cs == 'clinical_capsule':
        # Pill-capsule header badges + clean status indicator dots
        rad = max(10.0, ctx.corner_radius_pt)
        ctx.rect(0.48, 0.19, 5.20, 0.30, fill=pal['surface'], stroke=pal['accent'], pill=True, name=f'S{slide_no}_CLINICAL_PILL')
        ctx.oval(0.62, 0.28, 0.12, 0.12, fill=pal['accent_secondary'])
        ctx.textbox(0.80, 0.21, 4.76, 0.26, meta_eyebrow, size_pt=8.8, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(8.72, 0.19, 4.10, 0.30, prof_tag, fill=pal['accent'], size_pt=8.3, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, pill=True)
        ctx.textbox(0.48, 0.53, 12.34, 0.44, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.02, 12.34, 0.42, fill=_soft_tint(pal['accent'], pal['surface'], 0.12), stroke=pal['accent'], radius_pt=rad, name=f'S{slide_no}_GOVERNING')
        ctx.oval(0.66, 1.17, 0.12, 0.12, fill=pal['highlight'])
        ctx.textbox(0.86, 1.05, 11.84, 0.36, governing, size_pt=gov_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(0.48, 6.96, 12.34, 0.02, fill=pal['line'], rounded=False)
        ctx.oval(0.48, 7.10, 0.10, 0.10, fill=pal['accent_secondary'])
        ctx.textbox(0.66, 7.01, 10.42, 0.30, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.02)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02)
        return

    if cs == 'brutalist_frame':
        # 0pt sharp corners, thick 2.0-2.5pt high-contrast borders, bold block tag
        bw = max(2.0, ctx.border_width_pt)
        ctx.rect(0.36, 0.12, 12.60, 7.24, fill=None, stroke=pal['ink'], stroke_pt=bw, rounded=False, name=f'S{slide_no}_BRUTAL_OUTER')
        ctx.rect(0.48, 0.20, 4.90, 0.30, meta_eyebrow, fill=pal['highlight'], stroke=pal['ink'], stroke_pt=bw, size_pt=8.8, fg=pal['on_highlight'], bold=True, rounded=False, font_name=ctx.mono_font)
        ctx.rect(8.72, 0.20, 4.10, 0.30, prof_tag, fill=pal['ink'], stroke=pal['ink'], stroke_pt=bw, size_pt=8.3, fg=pal['bg'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.mono_font)
        ctx.textbox(0.48, 0.54, 12.34, 0.42, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.53, 1.06, 12.34, 0.40, fill=pal['ink'], rounded=False)
        ctx.rect(0.48, 1.01, 12.34, 0.40, governing, fill=pal['surface'], stroke=pal['ink'], stroke_pt=bw, size_pt=gov_pt, fg=pal['on_surface'], bold=True, rounded=False, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 6.94, 12.34, 0.04, fill=pal['ink'], rounded=False)
        ctx.textbox(0.48, 7.01, 10.60, 0.28, footer, size_pt=9.0, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.textbox(11.30, 7.01, 1.52, 0.28, page_tag, size_pt=9.5, fg=ctx.canvas_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01, font_name=ctx.mono_font)
        return

    if cs == 'agency_split':
        # Asymmetric left color-block accent rail + floating borderless surface header/governing
        ctx.rect(0.0, 0.0, 0.30, 7.50, fill=pal['accent'], rounded=False, name=f'S{slide_no}_AGENCY_RAIL')
        ctx.rect(0.0, 0.0, 0.30, 1.48, fill=pal['highlight'], rounded=False)
        ctx.rect(8.62, 0.18, 4.20, 0.76, fill=pal['surface'], stroke=None, name=f'S{slide_no}_AGENCY_SPLIT_BOX')
        ctx.rect(8.62, 0.18, 0.10, 0.76, fill=pal['accent_secondary'], rounded=False)
        ctx.textbox(8.80, 0.24, 3.92, 0.64, f'PROFILE {res["profile_id"]}\n{res["archetype"]}', size_pt=9.0, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.LEFT)
        ctx.textbox(0.48, 0.18, 7.95, 0.24, meta_eyebrow, size_pt=9.2, fg=ctx.canvas_accent_fg, bold=True, pad_y=0.01)
        ctx.textbox(0.48, 0.44, 7.95, 0.52, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.02, 12.34, 0.42, fill=pal['surface'], stroke=None, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 1.02, 0.08, 0.42, fill=pal['accent'], rounded=False)
        ctx.textbox(0.64, 1.04, 12.06, 0.38, governing, size_pt=gov_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.02)
        ctx.textbox(11.30, 7.01, 1.52, 0.30, page_tag, size_pt=9.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02)
        return

    if cs == 'cockpit_hud':
        # Top HUD telemetry bar with 3 mini KPI status ticks + dark/framed instrument borders
        ctx.rect(0.48, 0.16, 12.34, 0.34, fill=pal['surface'], stroke=pal['accent'], stroke_pt=max(1.25, ctx.border_width_pt), name=f'S{slide_no}_HUD_BAR')
        ctx.textbox(0.60, 0.19, 6.40, 0.28, f'HUD // {meta_eyebrow}', size_pt=8.8, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.rect(7.14, 0.21, 1.76, 0.24, f'PAT {res["pattern_id"]}', fill=pal['bg'], stroke=pal['accent'], stroke_pt=1.0, size_pt=8.0, fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal), bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)
        ctx.rect(9.00, 0.21, 1.82, 0.24, f'{res["profile_id"]} ACTIVE', fill=pal['bg'], stroke=pal['accent_secondary'], stroke_pt=1.0, size_pt=8.0, fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal), bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)
        ctx.rect(10.92, 0.21, 1.78, 0.24, f'SLIDE {page_tag}', fill=pal['highlight'], size_pt=8.0, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)
        ctx.textbox(0.48, 0.54, 12.34, 0.43, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.01, 12.34, 0.42, fill=pal['surface'], stroke=pal['line'], stroke_pt=max(1.25, ctx.border_width_pt), name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 1.01, 0.08, 0.42, fill=pal['accent'], rounded=False)
        ctx.rect(12.74, 1.01, 0.08, 0.42, fill=pal['accent_secondary'], rounded=False)
        ctx.textbox(0.64, 1.03, 12.00, 0.38, governing, size_pt=gov_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(0.48, 6.96, 12.34, 0.34, fill=pal['surface'], stroke=pal['line'])
        ctx.textbox(0.60, 6.99, 10.48, 0.28, footer, size_pt=8.8, fg=pal['muted'], bg_hint=pal['surface'], pad_y=0.01, font_name=ctx.mono_font)
        ctx.textbox(11.20, 6.99, 1.50, 0.28, page_tag, size_pt=9.0, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01, font_name=ctx.mono_font)
        return

    if cs == 'mondrian_signature':
        # Primary color-block geometric header mosaic
        bw = max(1.8, ctx.border_width_pt)
        ctx.rect(8.90, 0.16, 1.58, 0.76, fill=pal['accent'], stroke=pal['ink'], stroke_pt=bw, rounded=False, name=f'S{slide_no}_MONDRIAN_A')
        ctx.rect(10.48, 0.16, 1.15, 0.38, fill=pal['highlight'], stroke=pal['ink'], stroke_pt=bw, rounded=False, name=f'S{slide_no}_MONDRIAN_B')
        ctx.rect(11.63, 0.16, 1.19, 0.38, res['profile_id'], fill=pal['surface'], stroke=pal['ink'], stroke_pt=bw, size_pt=9.5, fg=pal['on_surface'], bold=True, align=PP_ALIGN.CENTER, rounded=False, name=f'S{slide_no}_MONDRIAN_D')
        ctx.rect(10.48, 0.54, 2.34, 0.38, res['pattern_id'], fill=pal['accent_secondary'], stroke=pal['ink'], stroke_pt=bw, size_pt=9.5, fg=pal['on_accent_secondary'], bold=True, align=PP_ALIGN.CENTER, rounded=False, name=f'S{slide_no}_MONDRIAN_C')
        ctx.textbox(0.48, 0.18, 8.20, 0.24, meta_eyebrow, size_pt=9.0, fg=ctx.canvas_muted, bold=True, pad_y=0.01, font_name=ctx.mono_font)
        ctx.textbox(0.48, 0.44, 8.20, 0.48, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 0.95, 12.34, 0.04, fill=pal['ink'], rounded=False)
        ctx.rect(0.48, 1.03, 12.34, 0.41, governing, fill=pal['surface'], stroke=pal['ink'], stroke_pt=bw, size_pt=gov_pt, fg=pal['on_surface'], bold=True, rounded=False, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 6.96, 12.34, 0.035, fill=pal['ink'], rounded=False)
        ctx.textbox(0.48, 7.02, 10.60, 0.28, footer, size_pt=9.0, fg=ctx.canvas_fg, pad_y=0.01)
        ctx.textbox(11.30, 7.02, 1.52, 0.28, page_tag, size_pt=9.5, fg=ctx.canvas_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01)
        return

    if cs == 'aurora_ribbon':
        # Soft luminous multi-segment ribbon header
        rad = max(10.0, ctx.corner_radius_pt)
        ctx.rect(0.0, 0.0, 5.20, 0.13, fill=pal['accent'], rounded=False, name=f'S{slide_no}_AURORA_R1')
        ctx.rect(5.20, 0.0, 4.40, 0.13, fill=pal['accent_secondary'], rounded=False, name=f'S{slide_no}_AURORA_R2')
        ctx.rect(9.60, 0.0, 3.733, 0.13, fill=pal['highlight'], rounded=False, name=f'S{slide_no}_AURORA_R3')
        ctx.rect(0.48, 0.22, 12.34, 0.74, fill=pal['surface'], stroke=pal['accent'], radius_pt=rad, name=f'S{slide_no}_AURORA_HDR')
        ctx.textbox(0.64, 0.26, 7.80, 0.24, meta_eyebrow, size_pt=9.0, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01)
        ctx.rect(8.66, 0.26, 3.98, 0.26, prof_tag, fill=pal['accent'], size_pt=8.2, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, pill=True)
        ctx.textbox(0.64, 0.52, 12.02, 0.40, title, size_pt=title_pt, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.heading_font)
        ctx.rect(0.48, 1.03, 12.34, 0.41, governing, fill=_soft_tint(pal['accent_secondary'], pal['surface'], 0.14), stroke=pal['accent_secondary'], size_pt=gov_pt, fg=pal['on_surface'], bold=True, radius_pt=rad, name=f'S{slide_no}_GOVERNING')
        ctx.rect(0.48, 6.96, 12.34, 0.035, fill=pal['accent_secondary'], rounded=False)
        ctx.textbox(0.48, 7.02, 10.60, 0.28, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.01)
        ctx.textbox(11.30, 7.02, 1.52, 0.28, page_tag, size_pt=9.5, fg=ctx.canvas_accent_fg, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.01)
        return

    # Default: editorial_bar (vertical accent bar on left + fine hairline rule)
    ctx.rect(0.48, 0.24, 0.09, 0.62, fill=pal['accent'], rounded=False, name=f'S{slide_no}_ACCENT_BAR')
    ctx.rect(0.48, 0.88, 0.09, 0.08, fill=pal['accent_secondary'], rounded=False)
    ctx.rect(0.48, 0.98, 12.34, 0.015, fill=pal['line'], rounded=False)
    ctx.textbox(
        0.66, 0.21, 7.80, 0.24,
        meta_eyebrow,
        size_pt=9.5, fg=ctx.canvas_muted, bold=True, pad_y=0.01, font_name=ctx.mono_font,
    )
    ctx.rect(
        8.60, 0.20, 4.22, 0.28,
        prof_tag,
        fill=pal['surface'], stroke=pal['line'], size_pt=8.5,
        fg=pal['on_surface'], bold=True, align=PP_ALIGN.CENTER,
    )
    ctx.textbox(0.66, 0.47, 12.15, 0.46, title, size_pt=title_pt, fg=ctx.canvas_fg, bold=True, pad_y=0.01, font_name=ctx.heading_font)
    ctx.rect(
        0.48, 1.03, 12.34, 0.42,
        governing,
        fill=_soft_tint(pal['accent'], pal['surface'], 0.10),
        stroke=pal['line'],
        size_pt=gov_pt,
        fg=pal['accent_on_surface'],
        bold=True,
        name=f'S{slide_no}_GOVERNING',
    )
    ctx.rect(0.48, 6.96, 12.34, 0.02, fill=pal['line'], rounded=False)
    ctx.textbox(0.48, 7.01, 10.60, 0.30, footer, size_pt=9.0, fg=ctx.canvas_muted, pad_y=0.02)
    ctx.textbox(
        11.30, 7.01, 1.52, 0.30,
        page_tag,
        size_pt=9.5, fg=ctx.canvas_muted, bold=True, align=PP_ALIGN.RIGHT, pad_y=0.02,
    )


def _render_standard_chrome(
    ctx: _CanvasCtx,
    spec: dict[str, Any],
    slide_no: int,
    total_slides: int,
    deck_title: str,
) -> None:
    _init_slide_chrome(ctx, spec, slide_no, total_slides, deck_title)


# ---------------------------------------------------------------------------
# 9 Distinct Native Visual Slide Archetypes
# ---------------------------------------------------------------------------

def _render_cover_executive(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    pal = ctx.palette
    res = ctx.resolved
    cs = ctx.chrome_style
    title = _strip_dots(spec.get('title') or deck_title or '제안 발표 요약')
    subtitle = _strip_dots(spec.get('subtitle') or spec.get('governing') or '원문 근거 기반 전략 및 수행 프레임워크')
    eyebrow = _strip_dots(spec.get('eyebrow') or 'EXECUTIVE PROPOSAL BRIEF')
    meta_strip = _strip_dots(spec.get('meta') or spec.get('footer') or f'PROFILE {res["profile_id"]}   |   {res["pattern_id"]} {res["pattern_name"]}')

    # Chrome-specific cover framing drawn first
    if cs == 'institutional_band':
        ctx.rect(0.0, 0.0, 13.333, 0.42, fill=pal['accent'], rounded=False, name='COVER_INST_TOP')
        ctx.rect(0.0, 0.42, 13.333, 0.05, fill=pal['highlight'], rounded=False)
    elif cs == 'blueprint_grid':
        ctx.rect(0.24, 0.18, 12.85, 7.14, fill=None, stroke=pal['line'], dash='dash', rounded=False, name='COVER_BLUEPRINT_FRAME')
    elif cs == 'corner_laser':
        ctx.oval(0.24, 0.16, 0.14, 0.14, fill=pal['highlight'])
        ctx.rect(0.40, 0.21, 5.20, 0.04, fill=pal['accent'], rounded=False)
        ctx.rect(0.29, 0.32, 0.04, 2.20, fill=pal['accent_secondary'], rounded=False)
    elif cs == 'financial_ledger':
        ctx.rect(0.55, 0.34, 12.25, 0.05, fill=pal['accent'], rounded=False)
        ctx.rect(0.55, 0.42, 12.25, 0.02, fill=pal['line'], rounded=False)
    elif cs == 'editorial_masthead':
        ctx.rect(0.55, 0.32, 12.25, 0.08, fill=pal['ink'], rounded=False)
    elif cs == 'brutalist_frame':
        ctx.rect(0.30, 0.18, 12.73, 7.12, fill=None, stroke=pal['ink'], stroke_pt=max(2.2, ctx.border_width_pt), rounded=False, name='COVER_BRUTAL_FRAME')
    elif cs == 'agency_split':
        ctx.rect(0.0, 0.0, 0.34, 7.50, fill=pal['accent'], rounded=False, name='COVER_AGENCY_RAIL')
        ctx.rect(0.0, 0.0, 0.34, 1.85, fill=pal['highlight'], rounded=False)
    elif cs == 'cockpit_hud':
        ctx.rect(0.55, 0.24, 12.25, 0.28, fill=pal['surface'], stroke=pal['accent'], stroke_pt=1.25, name='COVER_HUD_BAR')
        ctx.textbox(0.68, 0.26, 7.80, 0.24, f'HUD TELEMETRY // PROFILE {res["profile_id"]} // {res["pattern_id"]}', size_pt=8.5, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.mono_font)
    elif cs == 'mondrian_signature':
        bw = max(2.0, ctx.border_width_pt)
        ctx.rect(0.55, 0.28, 3.60, 0.16, fill=pal['accent'], stroke=pal['ink'], stroke_pt=bw, rounded=False)
        ctx.rect(4.15, 0.28, 2.20, 0.16, fill=pal['highlight'], stroke=pal['ink'], stroke_pt=bw, rounded=False)
        ctx.rect(6.35, 0.28, 6.45, 0.16, fill=pal['accent_secondary'], stroke=pal['ink'], stroke_pt=bw, rounded=False)
    elif cs == 'aurora_ribbon':
        ctx.rect(0.0, 0.0, 5.20, 0.16, fill=pal['accent'], rounded=False)
        ctx.rect(5.20, 0.0, 4.40, 0.16, fill=pal['accent_secondary'], rounded=False)
        ctx.rect(9.60, 0.0, 3.733, 0.16, fill=pal['highlight'], rounded=False)

    # Left vertical spine + geometric right showcase panel
    ctx.rect(0.55, 0.65, 0.16, 3.20, fill=pal['accent'], rounded=False, name='COVER_SPINE')
    ctx.card(9.35, 0.65, 3.45, 3.20, fill=pal['surface'], stroke=pal['accent'], stroke_pt=max(1.25, ctx.border_width_pt), name='COVER_RIGHT_PANEL')
    ctx.rect(
        9.60, 0.88, 2.95, 0.42,
        f'{res["pattern_id"]}   |   PROFILE {res["profile_id"]}',
        fill=pal['accent'], size_pt=10.0, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER,
        pill=(cs in ('bento_rounded', 'clinical_capsule', 'aurora_ribbon')),
        font_name=ctx.mono_font,
    )
    badge_note = _strip_dots(spec.get('hero_callout') or spec.get('governing') or '원문 추적성 100% 및 검증된 제안 구성')
    ctx.textbox(9.60, 1.48, 2.95, 2.15, badge_note, size_pt=13.5, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, anchor=MSO_ANCHOR.TOP, font_name=ctx.body_font)

    ctx.rect(
        0.92, 0.65, 4.80, 0.36,
        eyebrow, fill=pal['accent'], size_pt=10.5, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER,
        pill=(cs in ('bento_rounded', 'clinical_capsule', 'aurora_ribbon')),
        font_name=ctx.mono_font,
    )
    ctx.textbox(0.92, 1.18, 8.15, 1.65, title, size_pt=min(34.0, max(24.0, ctx.typography['title_pt'])), fg=ctx.canvas_fg, bold=True, font_name=ctx.heading_font)
    ctx.textbox(0.92, 2.95, 8.15, 0.90, subtitle, size_pt=13.5, fg=ctx.canvas_muted, font_name=ctx.body_font)

    kpis = list(spec.get('kpis') or [])[:4]
    if not kpis:
        kpis = [
            {'label': '핵심 전략축', 'value': '4대 영역'},
            {'label': '아키텍처 계층', 'value': '4-Layer'},
            {'label': '요구사항 추적', 'value': '100%'},
            {'label': '품질 검증 게이트', 'value': 'Fail-Closed'},
        ]
    n_k = len(kpis)
    gap = 0.24
    card_w = (12.25 - gap * (n_k - 1)) / n_k
    for idx, k in enumerate(kpis):
        kx = 0.55 + idx * (card_w + gap)
        lbl = _strip_dots(k.get('label') or f'KPI {idx + 1}')
        val = _strip_dots(k.get('value') or '-')
        unit = _strip_dots(k.get('unit') or '')
        full_val = f'{val}{unit}' if unit and unit not in val else val
        ctx.card(kx, 4.45, card_w, 1.85, fill=pal['surface'], stroke=pal['line'], accent_color=pal['accent'] if idx % 2 == 0 else pal['accent_secondary'], name=f'COVER_KPI_{idx + 1}')
        ctx.textbox(kx + 0.14, 4.70, card_w - 0.28, 0.48, lbl, size_pt=11.0, fg=pal['muted'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.body_font)
        ctx.textbox(kx + 0.14, 5.22, card_w - 0.28, 0.85, full_val, size_pt=20.0, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.heading_font)

    ctx.rect(0.55, 6.72, 12.25, 0.02, fill=pal['line'], rounded=False)
    ctx.textbox(0.55, 6.82, 10.60, 0.36, meta_strip, size_pt=9.5, fg=ctx.canvas_muted, font_name=ctx.body_font)
    ctx.textbox(11.35, 6.82, 1.45, 0.36, f'{slide_no:02d} / {total_slides:02d}', size_pt=10.0, fg=ctx.canvas_muted, bold=True, align=PP_ALIGN.RIGHT, font_name=ctx.mono_font)


def _render_strategy_pillars(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette
    is_pill = ctx.chrome_style in ('bento_rounded', 'clinical_capsule', 'aurora_ribbon')

    # CSF top banner (bounded cleanly to prevent overflow on dense real RFPs)
    csf = _clip_box_text(
        spec.get('csf_banner') or spec.get('csf') or '핵심 성공요인(CSF): 원문 요구사항 기반 아키텍처 정합성 및 무중단 이행 통제',
        110,
    )
    ctx.rect(0.48, 1.58, 1.55, 0.56, 'CSF 핵심요인', fill=pal['highlight'], size_pt=11.0, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER, pill=is_pill)
    ctx.card(2.14, 1.58, 10.68, 0.56, fill=pal['surface'], stroke=pal['highlight'], stroke_pt=max(1.1, ctx.border_width_pt), accent_color=pal['highlight'], name='CSF_BANNER_CARD')
    ctx.textbox(2.26, 1.60, 10.44, 0.52, csf, size_pt=10.5 if len(csf) <= 75 else 9.5, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, font_name=ctx.heading_font)

    pillars = list(spec.get('pillars') or [])[:4]
    if not pillars:
        pillars = [
            {'title': '전략 축 01', 'summary': '표준 기반 업무 혁신', 'items': ['현황 분석 및 목표 모델 수립', '단계적 전환 로드맵']},
            {'title': '전략 축 02', 'summary': '고신뢰 아키텍처 구현', 'items': ['이중화 및 보안 경계 강화', '성능 목표 검증 체계']},
            {'title': '전략 축 03', 'summary': '체계적 사업관리 거버넌스', 'items': ['WBS 주공정 통제', '위험 및 변경 통제']},
        ]
    n_p = len(pillars)
    gap = 0.22
    col_w = (12.34 - gap * (n_p - 1)) / n_p
    item_char_lim = 36 if n_p >= 3 else 52
    sum_char_lim = 48 if n_p >= 4 else 62
    for idx, p in enumerate(pillars):
        px = 0.48 + idx * (col_w + gap)
        hdr_bg = pal['accent'] if idx % 2 == 0 else pal['accent_secondary']
        hdr_fg = pal['on_accent'] if idx % 2 == 0 else pal['on_accent_secondary']
        ctx.card(px, 2.30, col_w, 3.75, fill=pal['surface'], stroke=pal['line'], accent_color=hdr_bg, name=f'PILLAR_CARD_{idx + 1}')
        ctx.rect(px, 2.30, col_w, 0.62, f'0{idx + 1}  {_clip_box_text(p.get("title") or "전략 축", 24)}', fill=hdr_bg, size_pt=11.5, fg=hdr_fg, bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)
        summary = _clip_box_text(p.get('summary') or p.get('description') or '', sum_char_lim)
        ctx.textbox(px + 0.12, 3.00, col_w - 0.24, 0.72, summary, size_pt=10.0, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, anchor=MSO_ANCHOR.TOP, font_name=ctx.body_font)

        sub_items = [_clip_box_text(it, item_char_lim) for it in (p.get('items') or p.get('initiatives') or [])[:4] if str(it).strip()]
        for j, item_txt in enumerate(sub_items):
            iy = 3.80 + j * 0.52
            ctx.rect(
                px + 0.12, iy, col_w - 0.24, 0.44,
                item_txt, fill=pal['bg'], stroke=pal['line'], size_pt=9.0,
                fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal),
                font_name=ctx.body_font,
            )

    foundation = _clip_box_text(
        spec.get('foundation') or '공통 기반: 표준 프레임워크 준수, 보안 컴플라이언스 및 산출물 품질 게이트 상시 적용',
        108,
    )
    ctx.rect(0.48, 6.20, 12.34, 0.60, foundation, fill=pal['accent'], size_pt=10.0, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.heading_font)


def _render_architecture_layered(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette
    is_pill = ctx.chrome_style in ('bento_rounded', 'clinical_capsule', 'aurora_ribbon')

    layers = list(spec.get('layers') or [])[:4]
    if not layers:
        layers = [
            {'name': '채널 및 사용자 접점 계층', 'components': ['대민 포털 UI', '모바일 웹/앱', 'API 게이트웨이']},
            {'name': '응용 서비스 및 업무 처리 계층', 'components': ['핵심 업무 마이크로서비스', '워크플로우 엔진', '연계 허브']},
            {'name': '데이터 및 AI 분석 계층', 'components': ['운영 DBMS 이중화', '통합 데이터 레이크', 'RAG 검색 인덱스']},
            {'name': '클라우드 및 기반 인프라 계층', 'components': ['컨테이너 오케스트레이션', 'Active-Active DR', '통합 관제']},
        ]

    # Left 4-layer stack (x=0.48..8.98, y=1.58..6.80)
    stack_w = 8.48
    n_layers = len(layers)
    gap_y = 0.16
    layer_h = (5.22 - gap_y * (n_layers - 1)) / n_layers
    for idx, layer in enumerate(layers):
        ly = 1.58 + idx * (layer_h + gap_y)
        badge_bg = pal['accent'] if idx % 2 == 0 else pal['accent_secondary']
        badge_fg = pal['on_accent'] if idx % 2 == 0 else pal['on_accent_secondary']
        ctx.card(0.48, ly, stack_w, layer_h, fill=pal['surface'], stroke=pal['line'], accent_color=badge_bg, name=f'ARCH_LAYER_{idx + 1}')
        ctx.rect(0.58, ly + 0.12, 2.05, layer_h - 0.24, f'L{idx + 1}\n{_strip_dots(layer.get("name") or "계층")}', fill=badge_bg, size_pt=10.5, fg=badge_fg, bold=True, align=PP_ALIGN.CENTER, pill=is_pill, font_name=ctx.heading_font)

        comps = [str(_strip_dots(c)) for c in (layer.get('components') or layer.get('items') or [])[:4] if str(c).strip()]
        if comps:
            cw = (6.05 - 0.14 * (len(comps) - 1)) / len(comps)
            for c_idx, comp in enumerate(comps):
                cx = 2.75 + c_idx * (cw + 0.14)
                ctx.rect(
                    cx, ly + 0.16, cw, layer_h - 0.32,
                    comp, fill=pal['bg'], stroke=badge_bg, stroke_pt=max(1.0, ctx.border_width_pt), size_pt=9.5,
                    fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal),
                    bold=True, align=PP_ALIGN.CENTER, font_name=ctx.body_font,
                )

    # Right Security / DR Control Rail (x=9.14..12.82, y=1.58..6.80)
    rail_bg = pal['surface']
    ctx.card(9.14, 1.58, 3.68, 5.22, fill=rail_bg, stroke=pal['highlight'], stroke_pt=max(1.4, ctx.border_width_pt), accent_color=pal['highlight'], name='ARCH_SEC_DR_RAIL')
    ctx.rect(9.14, 1.58, 3.68, 0.58, '보안 경계 및 DR 통제 레일', fill=pal['highlight'], size_pt=11.5, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)

    controls = list(spec.get('control_rail') or spec.get('security_dr') or [])[:4]
    if not controls:
        controls = [
            {'title': 'Zero Trust 접근통제', 'detail': '다중인증(MFA) 및 망분리 구간 암호화'},
            {'title': 'Active-Active DR', 'detail': '실시간 동기 복제 및 자동 장애 전환'},
            {'title': '표준 보안 컴플라이언스', 'detail': '전 구간 감사 로그 및 취약점 상시 점검'},
            {'title': '통합 관제 및 복구 훈련', 'detail': '이상 징후 자동 탐지 및 정기 모의훈련'},
        ]
    c_gap = 0.14
    ctrl_h = (4.30 - c_gap * (len(controls) - 1)) / max(1, len(controls))
    for idx, ctrl in enumerate(controls):
        cy = 2.28 + idx * (ctrl_h + c_gap)
        if isinstance(ctrl, str):
            ctitle, cdetail = _strip_dots(ctrl), ''
        else:
            ctitle = _strip_dots(ctrl.get('title') or f'통제 {idx + 1}')
            cdetail = _strip_dots(ctrl.get('detail') or '')
        ctx.rect(9.30, cy, 3.36, ctrl_h, fill=pal['bg'], stroke=pal['line'])
        txt = f'{ctitle}\n{cdetail}' if cdetail else ctitle
        ctx.textbox(9.38, cy + 0.04, 3.20, ctrl_h - 0.08, txt, size_pt=9.5, fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal), bg_hint=pal['bg'], bold=False, font_name=ctx.body_font)


def _render_requirement_bento(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette
    req = spec.get('requirement') if isinstance(spec.get('requirement'), dict) else spec

    req_id = _strip_dots(req.get('req_id') or 'REQ-001')
    req_src = _strip_dots(req.get('source_ref') or req.get('source_quote') or '원문 요구사항 추적 연동')

    # Top requirement ID + source reference bar
    ctx.rect(0.48, 1.56, 1.80, 0.40, req_id, fill=pal['accent'], size_pt=10.5, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)
    ctx.rect(2.38, 1.56, 10.44, 0.40, f'원문 근거: {req_src}', fill=pal['surface'], stroke=pal['line'], size_pt=9.5, fg=pal['on_surface'], font_name=ctx.body_font)

    # Left Zone (x=0.48..7.10): 2x2 Bento (understanding, strategy, methodology, process)
    left_zones = [
        ('01 요구사항 이해', req.get('understanding') or '원문 요구사항 배경 및 목표 수준 분석', pal['accent'], pal['on_accent']),
        ('02 제안 전략', req.get('strategy') or '핵심 차별화 전략 및 이행 방향', pal['accent_secondary'], pal['on_accent_secondary']),
        ('03 적용 기술 및 방법론', req.get('methodology') or '표준 아키텍처 및 검증 기술 적용 방안', pal['accent'], pal['on_accent']),
        ('04 단계별 수행절차', req.get('process') or '분석, 설계, 구축, 시험, 이행 단계별 절차', pal['accent_secondary'], pal['on_accent_secondary']),
    ]
    lw = 3.22
    lh = 2.28
    for idx, (zlabel, zbody, hbg, hfg) in enumerate(left_zones):
        col = idx % 2
        row = idx // 2
        zx = 0.48 + col * (lw + 0.16)
        zy = 2.08 + row * (lh + 0.16)
        ctx.card(zx, zy, lw, lh, fill=pal['surface'], stroke=pal['line'], accent_color=hbg, name=f'REQ_LEFT_{idx + 1}')
        ctx.rect(zx, zy, lw, 0.36, zlabel, fill=hbg, size_pt=10.0, fg=hfg, bold=True, rounded=False, font_name=ctx.heading_font)
        body_txt = '\n'.join(_strip_dots(x) for x in zbody) if isinstance(zbody, list) else _strip_dots(zbody)
        ctx.textbox(zx + 0.08, zy + 0.42, lw - 0.16, lh - 0.48, body_txt, size_pt=9.2, fg=pal['on_surface'], bg_hint=pal['surface'], anchor=MSO_ANCHOR.TOP, font_name=ctx.body_font)

    # Right Zone (x=7.26..12.82): 4 stacked structured cards (deliverables, R&R, verification, evidence)
    right_zones = [
        ('05 핵심 산출물', req.get('deliverables') or '요구사항 정의서, 설계서, 시험결과서'),
        ('06 담당 역할 및 책임 (R&R)', req.get('rnr') or 'PM 총괄, 아키텍트 설계, 품질관리 독립 검증'),
        ('07 검증 및 완료 기준', req.get('verification') or '단위/통합/성능시험 및 인수기준 충족'),
        ('08 대응 근거 및 기대효과', req.get('evidence') or '원문 요구사항 1대1 추적 및 운영 안정성 확보'),
    ]
    rw = 5.56
    rh = 1.10
    for idx, (rlabel, rbody) in enumerate(right_zones):
        ry = 2.08 + idx * (rh + 0.10)
        acc_c = pal['highlight'] if idx == 2 else pal['accent']
        ctx.card(7.26, ry, rw, rh, fill=pal['surface'], stroke=pal['line'], accent_color=acc_c, name=f'REQ_RIGHT_{idx + 1}')
        ctx.rect(7.26, ry, 0.12, rh, fill=acc_c, rounded=False)
        ctx.textbox(7.44, ry + 0.05, rw - 0.24, 0.28, rlabel, size_pt=9.8, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, pad_y=0.01, font_name=ctx.heading_font)
        body_txt = '\n'.join(_strip_dots(x) for x in rbody) if isinstance(rbody, list) else _strip_dots(rbody)
        ctx.textbox(7.44, ry + 0.34, rw - 0.24, rh - 0.38, body_txt, size_pt=9.0, fg=pal['on_surface'], bg_hint=pal['surface'], anchor=MSO_ANCHOR.TOP, pad_y=0.01, font_name=ctx.body_font)


def _render_evaluation_split_chart(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette

    criteria = list(spec.get('criteria') or spec.get('rows') or [])
    if not criteria:
        criteria = [
            {'item': '전략 및 방법론', 'weight': 25, 'focus': '원문 요구사항 전수 대응 및 차별화', 'slide_ref': 'S02-S04'},
            {'item': '기술 및 기능 구현', 'weight': 30, 'focus': '4-Layer 아키텍처 및 무중단 전환', 'slide_ref': 'S05-S07'},
            {'item': '성능 및 품질 보증', 'weight': 20, 'focus': '정량 SLA 지표 및 시험 검증 기준', 'slide_ref': 'S08-S09'},
            {'item': '프로젝트 관리', 'weight': 15, 'focus': 'WBS 주공정 통제 및 RAID 대응', 'slide_ref': 'S10-S12'},
            {'item': '상호운영 및 보안', 'weight': 10, 'focus': 'Zero Trust 및 DR 모의훈련', 'slide_ref': 'S13'},
        ]

    # Left: Native Evaluation Table
    tbl_rows = [
        [
            _strip_dots(c.get('item') or c.get('name') or ''),
            f'{c.get("weight", 0)}점',
            _strip_dots(c.get('focus') or c.get('point') or ''),
            _strip_dots(c.get('slide_ref') or c.get('evidence') or '-'),
        ]
        for c in criteria
    ]
    ctx.table(
        ['평가 항목', '배점', '핵심 대응 전략', '대응 장표'],
        tbl_rows,
        x=0.48, y=1.62, w=6.85, h=5.15,
        col_weights=[0.26, 0.12, 0.44, 0.18],
        font_size=9.5,
        name='EVAL_CRITERIA_TABLE',
    )

    # Right: Native OOXML Clustered Bar Chart
    ctx.card(7.50, 1.62, 5.32, 5.15, fill=pal['surface'], stroke=pal['line'], name='EVAL_CHART_FRAME')
    cdata = CategoryChartData()
    cdata.categories = [_strip_dots(c.get('item') or c.get('name') or f'항목{i + 1}') for i, c in enumerate(criteria)]
    cdata.add_series(
        _strip_dots(spec.get('series_label') or '배점(점)'),
        [float(c.get('weight') or c.get('score') or 0) for c in criteria],
    )
    chart_shape = ctx.slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(7.65 * ctx.sx),
        Inches(1.75 * ctx.sy),
        Inches(5.02 * ctx.sx),
        Inches(4.88 * ctx.sy),
        cdata,
    )
    chart = chart_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = _strip_dots(spec.get('chart_title') or '평가 항목별 배점 비중')
    chart.has_legend = False
    for idx, sr in enumerate(chart.series):
        sr.format.fill.solid()
        sr.format.fill.fore_color.rgb = _rgb(pal['accent'] if idx == 0 else pal['accent_secondary'])
    _bind_chart_pretendard(chart_shape._element, pal['on_surface'], size_pt=9.5, latin_font=ctx.body_font)
    chart_shape.name = 'EVAL_OOXML_BAR_CHART'


def _render_wbs_gantt_timeline(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette
    tasks = list(spec.get('tasks') or [])
    if not tasks:
        tasks = [
            {'id': 'T1', 'name': '착수 및 현황 분석', 'start': 0, 'duration': 3, 'is_critical': True, 'progress': 1.0},
            {'id': 'T2', 'name': '목표 아키텍처 설계', 'start': 3, 'duration': 4, 'is_critical': True, 'progress': 0.8},
            {'id': 'T3', 'name': '보안 및 DR 기준 수립', 'start': 4, 'duration': 3, 'is_critical': False, 'progress': 0.6},
            {'id': 'T4', 'name': '핵심 모듈 구현', 'start': 7, 'duration': 6, 'is_critical': True, 'progress': 0.4},
            {'id': 'T5', 'name': '통합 시험 및 인수', 'start': 13, 'duration': 3, 'is_critical': True, 'progress': 0.0},
        ]

    # Normalize start & duration across es/duration_weeks or start/end
    norm_tasks: list[dict[str, Any]] = []
    max_end = float(spec.get('total_duration_weeks') or 0)
    for t in tasks:
        st = float(t.get('es', t.get('start', t.get('start_week', 0))))
        if 'duration_weeks' in t:
            dur = float(t['duration_weeks'])
        elif 'duration' in t:
            dur = float(t['duration'])
        elif 'end' in t:
            dur = max(1.0, float(t['end']) - st)
        else:
            dur = 2.0
        end_w = st + dur
        if end_w > max_end:
            max_end = end_w
        pct = t.get('actual_pct', t.get('progress', 0.0))
        pct_val = int(round(float(pct) * 100)) if float(pct) <= 1.0 else int(round(float(pct)))
        norm_tasks.append({
            'id': _strip_dots(t.get('id') or 'T'),
            'name': _strip_dots(t.get('name') or ''),
            'start': st,
            'duration': dur,
            'is_critical': bool(t.get('is_critical')),
            'pct': pct_val,
        })
    max_end = max(max_end, 1.0)

    # Top timeline header bar
    ctx.rect(0.48, 1.56, 3.62, 0.40, '작업 ID / 공정명 (진척률)', fill=pal['accent'], size_pt=10.0, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)
    bar_x = 4.22
    bar_w = 8.60
    n_ticks = 4
    tick_w = bar_w / n_ticks
    for ti in range(n_ticks):
        w_lo = int(round((max_end / n_ticks) * ti)) + 1
        w_hi = int(round((max_end / n_ticks) * (ti + 1)))
        ctx.rect(
            bar_x + ti * tick_w, 1.56, tick_w - 0.03, 0.40,
            f'W{w_lo} - W{max(w_lo, w_hi)}',
            fill=pal['surface'], stroke=pal['line'], size_pt=9.5, fg=pal['on_surface'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.mono_font,
        )

    row_h = 0.46
    row_step = 0.56
    for idx, t in enumerate(norm_tasks[:8]):
        ry = 2.04 + idx * row_step
        is_crit = t['is_critical']
        ctx.rect(
            0.48, ry, 3.62, row_h,
            f'{t["id"]}  {t["name"]} ({t["pct"]}%)',
            fill=pal['surface'], stroke=pal['highlight'] if is_crit else pal['line'],
            size_pt=9.5, fg=pal['on_surface'], bold=is_crit, font_name=ctx.body_font,
        )
        # Track background lane
        ctx.rect(bar_x, ry + 0.04, bar_w, row_h - 0.08, fill=pal['surface'], stroke=pal['line'], rounded=False)
        bx = bar_x + (t['start'] / max_end) * bar_w
        bw = max(0.55, (t['duration'] / max_end) * bar_w)
        bw = min(bw, bar_x + bar_w - bx)
        bar_fill = pal['highlight'] if is_crit else pal['accent']
        bar_fg = pal['on_highlight'] if is_crit else pal['on_accent']
        lbl = f'{int(round(t["duration"]))}주' + (' [CP]' if is_crit else '')
        ctx.rect(bx, ry + 0.06, bw, row_h - 0.12, lbl, fill=bar_fill, size_pt=9.0, fg=bar_fg, bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font, name=f'GANTT_BAR_{t["id"]}')

    # Legend strip at bottom
    cp_text = _strip_dots(' -> '.join(spec.get('critical_path') or [t['id'] for t in norm_tasks if t['is_critical']]) or '주공정 자동 산출')
    ctx.rect(0.48, 6.56, 2.20, 0.30, '주공정 (Critical Path)', fill=pal['highlight'], size_pt=9.0, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER)
    ctx.rect(2.78, 6.56, 2.00, 0.30, '일반 공정 (Normal)', fill=pal['accent'], size_pt=9.0, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER)
    ctx.textbox(4.92, 6.56, 7.90, 0.30, f'주공정 경로: {cp_text}   |   총 기간: {int(round(max_end))}주', size_pt=9.5, fg=ctx.canvas_muted, bold=True, font_name=ctx.body_font)


def _render_evm_sla_scorecard(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette

    kpis = list(spec.get('kpis') or [])[:4]
    if not kpis:
        kpis = [
            {'label': '일정성과지수 (SPI)', 'value': '1.020', 'status': '정상'},
            {'label': '비용성과지수 (CPI)', 'value': '1.015', 'status': '정상'},
            {'label': 'SLA 가중 달성률', 'value': '99.4%', 'status': '기준 충족'},
            {'label': '미확인 단가 항목', 'value': VENDOR_CONFIRM_TAG, 'status': '분리 관리'},
        ]
    n_k = len(kpis)
    gap = 0.20
    kw = (12.34 - gap * (n_k - 1)) / n_k
    for idx, k in enumerate(kpis):
        kx = 0.48 + idx * (kw + gap)
        is_warn = VENDOR_CONFIRM_TAG in str(k.get('value', '')) or '확인' in str(k.get('status', ''))
        top_fill = pal['highlight'] if is_warn else (pal['accent'] if idx % 2 == 0 else pal['accent_secondary'])
        ctx.card(kx, 1.58, kw, 1.24, fill=pal['surface'], stroke=pal['line'], accent_color=top_fill, name=f'SCORECARD_KPI_{idx + 1}')
        ctx.rect(kx, 1.58, kw, 0.10, fill=top_fill, rounded=False)
        ctx.textbox(kx + 0.10, 1.72, kw - 0.20, 0.32, _strip_dots(k.get('label') or ''), size_pt=9.5, fg=pal['muted'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.body_font)
        val_txt = _strip_dots(k.get('value') or '')
        ctx.textbox(kx + 0.10, 2.04, kw - 0.20, 0.48, val_txt, size_pt=14.0 if len(val_txt) > 10 else 18.0, fg=pal['on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.heading_font)
        ctx.textbox(kx + 0.10, 2.52, kw - 0.20, 0.24, _strip_dots(k.get('status') or ''), size_pt=8.5, fg=pal['accent_on_surface'], bg_hint=pal['surface'], bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)

    rows = list(spec.get('rows') or spec.get('metrics') or [])
    if not rows:
        rows = [
            {'name': '서비스 가용성', 'target': '99.95%', 'actual': '99.98%', 'status': '달성'},
            {'name': '평균 복구시간(MTTR)', 'target': '15분', 'actual': '11분', 'status': '달성'},
            {'name': '보안 취약점 조치율', 'target': '100%', 'actual': '100%', 'status': '달성'},
            {'name': '백업 복구 성공률', 'target': '100%', 'actual': VENDOR_CONFIRM_TAG, 'status': '실측 대기'},
        ]

    # Bottom-left: Native OOXML Column Chart
    ctx.card(0.48, 2.98, 5.75, 3.84, fill=pal['surface'], stroke=pal['line'], name='EVM_SLA_CHART_FRAME')
    chart_cats = list(spec.get('chart_categories') or [_strip_dots(r.get('name') or f'M{i + 1}') for i, r in enumerate(rows)])
    chart_vals = list(spec.get('chart_values') or [])
    if not chart_vals:
        for r in rows:
            num_m = re.search(r'\d+(?:\.\d+)?', str(r.get('numeric_value') or r.get('actual') or r.get('target') or '0'))
            chart_vals.append(float(num_m.group(0)) if num_m else 0.0)
    cdata = CategoryChartData()
    cdata.categories = chart_cats
    cdata.add_series(_strip_dots(spec.get('series_label') or '기준 지표'), chart_vals)
    ch_shape = ctx.slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.62 * ctx.sx),
        Inches(3.10 * ctx.sy),
        Inches(5.47 * ctx.sx),
        Inches(3.60 * ctx.sy),
        cdata,
    )
    ch = ch_shape.chart
    ch.has_title = True
    ch.chart_title.text_frame.text = _strip_dots(spec.get('chart_title') or 'EVM / SLA 정량 성과 추이')
    ch.has_legend = False
    for sr in ch.series:
        sr.format.fill.solid()
        sr.format.fill.fore_color.rgb = _rgb(pal['accent'])
    _bind_chart_pretendard(ch_shape._element, pal['on_surface'], size_pt=9.0, latin_font=ctx.body_font)
    ch_shape.name = 'EVM_SLA_OOXML_COLUMN_CHART'

    # Bottom-right: Native Metrics Data Table
    tbl_rows = [
        [
            _strip_dots(r.get('name') or r.get('metric') or ''),
            _strip_dots(r.get('target') or r.get('plan') or ''),
            _strip_dots(r.get('actual') or r.get('value') or ''),
            _strip_dots(r.get('status') or ''),
        ]
        for r in rows
    ]
    ctx.table(
        ['지표명', '목표/기준', '실적/산정', '상태'],
        tbl_rows,
        x=6.42, y=2.98, w=6.40, h=3.84,
        col_weights=[0.34, 0.22, 0.24, 0.20],
        font_size=9.2,
        name='EVM_SLA_DATA_TABLE',
    )


def _render_raid_matrix_2x2(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette
    items = list(spec.get('items') or spec.get('risks') or [])
    if not items:
        items = [
            {'id': 'R-01', 'type': '위험', 'title': '데이터 이관 지연', 'probability': 4, 'impact': 5, 'mitigation': '사전 모의이관 3회 실시', 'verification': '이관 리허설 결과서'},
            {'id': 'R-02', 'type': '위험', 'title': '연계 인터페이스 규격 불일치', 'probability': 4, 'impact': 3, 'mitigation': '초기 인터페이스 정의서 동결', 'verification': '통합 연계시험 확인'},
            {'id': 'I-01', 'type': '이슈', 'title': '테스트 환경 가용성 부족', 'probability': 2, 'impact': 4, 'mitigation': '컨테이너 기반 스테이징 자동화', 'verification': '부하시험 환경 점검표'},
            {'id': 'A-01', 'type': '가정', 'title': '외부 기관 협조 일정', 'probability': 2, 'impact': 2, 'mitigation': '주간 협의체 정례 운영', 'verification': '협의체 회의록'},
        ]

    # Left: 2x2 Probability x Impact Heat Map Grid (x=0.48..5.85, y=1.60..6.80)
    ctx.rect(0.48, 1.60, 5.36, 0.38, '위험도 2x2 매트릭스 (발생가능성 x 영향도)', fill=pal['accent'], size_pt=10.5, fg=pal['on_accent'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)
    ctx.textbox(0.48, 2.04, 0.42, 4.30, '발\n생\n가\n능\n성', size_pt=9.5, fg=ctx.canvas_muted, bold=True, align=PP_ALIGN.CENTER, font_name=ctx.body_font)

    # Quadrants: (row=0 high prob, row=1 low prob) x (col=0 low impact, col=1 high impact)
    qw = 2.40
    qh = 2.08
    q_defs = [
        (0, 0, '중위험 (고확률 / 저영향)', _soft_tint(pal['accent'], pal['surface'], 0.22), []),
        (0, 1, '핵심위험 (고확률 / 고영향)', _soft_tint(pal['highlight'], pal['surface'], 0.30), []),
        (1, 0, '저위험 (저확률 / 저영향)', _soft_tint(pal['accent_secondary'], pal['surface'], 0.16), []),
        (1, 1, '주의위험 (저확률 / 고영향)', _soft_tint(pal['highlight'], pal['surface'], 0.18), []),
    ]
    for it in items:
        prob = float(it.get('probability', 3))
        imp = float(it.get('impact', 3))
        high_p = prob >= 3.0
        high_i = imp >= 3.0
        q_idx = (0 if high_p else 2) + (1 if high_i else 0)
        q_defs[q_idx][4].append(_strip_dots(it.get('id') or 'R'))

    for row, col, qtitle, qbg, qids in q_defs:
        qx = 0.94 + col * (qw + 0.10)
        qy = 2.04 + row * (qh + 0.10)
        stroke_c = pal['highlight'] if (row == 0 and col == 1) else pal['line']
        ctx.card(qx, qy, qw, qh, fill=qbg, stroke=stroke_c, stroke_pt=max(1.4, ctx.border_width_pt) if (row == 0 and col == 1) else None, accent_color=stroke_c, name=f'RAID_QUAD_{row}_{col}')
        qfg = resolve_wcag_text_color(qbg, pal['ink'], palette=pal)
        ctx.textbox(qx + 0.08, qy + 0.08, qw - 0.16, 0.36, qtitle, size_pt=9.2, fg=qfg, bg_hint=qbg, bold=True, align=PP_ALIGN.CENTER, font_name=ctx.heading_font)
        badges_str = '   '.join(f'[{qid}]' for qid in qids) if qids else '(해당 없음)'
        ctx.textbox(qx + 0.10, qy + 0.56, qw - 0.20, qh - 0.68, badges_str, size_pt=10.5, fg=qfg, bg_hint=qbg, bold=True, align=PP_ALIGN.CENTER, font_name=ctx.mono_font)

    ctx.textbox(0.94, 6.46, 4.90, 0.32, '영향도 (좌: 낮음  ->  우: 높음)', size_pt=9.5, fg=ctx.canvas_muted, bold=True, align=PP_ALIGN.CENTER, font_name=ctx.body_font)

    # Right: Mitigation & Verification Native Table
    tbl_rows = [
        [
            _strip_dots(it.get('id') or ''),
            _strip_dots(it.get('type') or '위험'),
            _strip_dots(it.get('title') or ''),
            f'{int(float(it.get("probability", 3))) * int(float(it.get("impact", 3)))}점',
            _strip_dots(it.get('mitigation') or ''),
            _strip_dots(it.get('verification') or ''),
        ]
        for it in items
    ]
    ctx.table(
        ['ID', '구분', '위험 및 이슈 내용', '점수', '완화 조치', '검증 수단'],
        tbl_rows,
        x=6.02, y=1.60, w=6.80, h=5.18,
        col_weights=[0.10, 0.09, 0.25, 0.09, 0.25, 0.22],
        font_size=8.8,
        name='RAID_MITIGATION_TABLE',
    )


def _render_evidence_guard_split(ctx: _CanvasCtx, spec: dict[str, Any], slide_no: int, total_slides: int, deck_title: str) -> None:
    _render_standard_chrome(ctx, spec, slide_no, total_slides, deck_title)
    pal = ctx.palette

    verified = list(spec.get('verified_items') or spec.get('verified') or [])
    unconfirmed = list(spec.get('unconfirmed_items') or spec.get('unconfirmed') or [])
    if not verified:
        verified = [
            {'title': '목표 시스템 4계층 아키텍처 요구사항', 'source': 'RFP 제3장 3.2절', 'detail': '웹, 응용, 데이터, 인프라 분리 및 이중화 원칙 확인'},
            {'title': '표준 산출물 및 감리 점검 체계', 'source': 'RFP 제5장 5.1절', 'detail': '단계별 필수 산출물 및 검수 절차 원문 확인'},
        ]
    if not unconfirmed:
        unconfirmed = [
            {'item': '유사 사업 수행실적 및 레퍼런스 건수', 'reason': '제안사 자체 실적 증빙서류 미제출', 'required_doc': '실적증명서 및 계약서 사본'},
            {'item': '투입 핵심인력 등급 및 확정 사업비 단가', 'reason': '제안사 확정 견적 및 인력 투입 확약 필요', 'required_doc': '가격제안서 및 인력투입확인서'},
        ]

    # Left Panel: Verified Evidence
    ctx.card(0.48, 1.60, 6.02, 5.20, fill=pal['surface'], stroke=pal['accent_secondary'], stroke_pt=max(1.3, ctx.border_width_pt), accent_color=pal['accent_secondary'], name='EVIDENCE_VERIFIED_PANEL')
    ctx.rect(0.48, 1.60, 6.02, 0.52, 'VERIFIED   |   원문 및 지식베이스 근거 확인 완료', fill=pal['accent_secondary'], size_pt=11.5, fg=pal['on_accent_secondary'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)
    for idx, v in enumerate(verified[:5]):
        vy = 2.24 + idx * 0.88
        v_title = _strip_dots(v.get('title') or v.get('claim') or v) if isinstance(v, dict) else _strip_dots(v)
        v_src = _strip_dots(v.get('source') or v.get('source_id') or '원문 확인') if isinstance(v, dict) else '원문 확인'
        v_det = _strip_dots(v.get('detail') or '') if isinstance(v, dict) else ''
        ctx.rect(0.64, vy, 5.70, 0.78, fill=pal['bg'], stroke=pal['line'])
        ctx.rect(0.64, vy, 0.10, 0.78, fill=pal['accent_secondary'], rounded=False)
        txt = f'[{v_src}] {v_title}' + (f'\n{v_det}' if v_det else '')
        ctx.textbox(0.80, vy + 0.04, 5.46, 0.70, txt, size_pt=9.2, fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal), bg_hint=pal['bg'], font_name=ctx.body_font)

    # Right Panel: Unconfirmed [제안사 확인 필요]
    ctx.card(6.80, 1.60, 6.02, 5.20, fill=pal['surface'], stroke=pal['highlight'], stroke_pt=max(1.3, ctx.border_width_pt), accent_color=pal['highlight'], name='EVIDENCE_GUARD_PANEL')
    ctx.rect(6.80, 1.60, 6.02, 0.52, f'{VENDOR_CONFIRM_TAG}   |   미확인 인력, 단가, 실적 분리', fill=pal['highlight'], size_pt=11.5, fg=pal['on_highlight'], bold=True, align=PP_ALIGN.CENTER, rounded=False, font_name=ctx.heading_font)
    for idx, u in enumerate(unconfirmed[:5]):
        uy = 2.24 + idx * 0.88
        if isinstance(u, dict):
            u_item = _strip_dots(u.get('item') or u.get('title') or '')
            u_reason = _strip_dots(u.get('reason') or '')
            u_doc = _strip_dots(u.get('required_doc') or '제안사 증빙 제출')
        else:
            u_item, u_reason, u_doc = _strip_dots(u), '제안사 확인 필요', '증빙서류'
        ctx.rect(6.96, uy, 5.70, 0.78, fill=pal['bg'], stroke=pal['highlight'])
        ctx.rect(6.96, uy, 0.10, 0.78, fill=pal['highlight'], rounded=False)
        txt = f'{VENDOR_CONFIRM_TAG} {u_item}\n사유: {u_reason} | 요구 증빙: {u_doc}'
        ctx.textbox(7.12, uy + 0.04, 5.46, 0.70, txt, size_pt=9.2, fg=resolve_wcag_text_color(pal['bg'], pal['ink'], palette=pal), bg_hint=pal['bg'], font_name=ctx.body_font)


_ARCHETYPE_RENDERERS = {
    'cover_executive': _render_cover_executive,
    'strategy_pillars': _render_strategy_pillars,
    'architecture_layered': _render_architecture_layered,
    'requirement_bento': _render_requirement_bento,
    'evaluation_split_chart': _render_evaluation_split_chart,
    'wbs_gantt_timeline': _render_wbs_gantt_timeline,
    'evm_sla_scorecard': _render_evm_sla_scorecard,
    'raid_matrix_2x2': _render_raid_matrix_2x2,
    'evidence_guard_split': _render_evidence_guard_split,
}


# ---------------------------------------------------------------------------
# Template Lock Helpers & PPTX Composition Entry Point
# ---------------------------------------------------------------------------

def _pick_blank_layout(prs: Presentation) -> Any:
    for lay in prs.slide_layouts:
        low = str(getattr(lay, 'name', '') or '').strip().lower()
        if any(tok in low for tok in ('blank', '빈 화면', '빈화면')):
            return lay
    return min(prs.slide_layouts, key=lambda lay: len(lay.placeholders))


def _remove_empty_placeholders(slide: Any) -> None:
    for sh in list(slide.shapes):
        if getattr(sh, 'is_placeholder', False):
            sp = sh._element
            parent = sp.getparent()
            if parent is not None:
                parent.remove(sp)


def _detect_template_bg_hex(prs: Presentation) -> str | None:
    """Inspect slideMaster background color if solidly defined, else return None."""
    try:
        for master in prs.slide_masters:
            bg = master._element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}bg')
            if bg is not None:
                srgb = bg.find(f'.//{{{NS_A}}}srgbClr')
                if srgb is not None and srgb.get('val'):
                    return '#' + srgb.get('val').upper()
    except Exception:
        pass
    return None


TEMPLATE_MODES: tuple[str, ...] = (
    'LOCKED_RUN_ONLY',
    'MASTER_INHERIT_APPEND',
    'APPROVED_RECONSTRUCTION',
    'NEW_DECK',
)


def _snapshot_template_integrity(pptx_path: Path) -> dict[str, Any]:
    """Capture master, layout, theme XML and media image hashes from a PPTX package."""
    masters_layouts: dict[str, str] = {}
    media_hashes: dict[str, str] = {}
    with zipfile.ZipFile(pptx_path, 'r') as zf:
        for name in sorted(zf.namelist()):
            if name.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/', 'ppt/theme/')) and name.endswith('.xml'):
                masters_layouts[name] = __import__('hashlib').sha256(zf.read(name)).hexdigest()
            elif name.startswith('ppt/media/'):
                media_hashes[name] = __import__('hashlib').sha256(zf.read(name)).hexdigest()
    return {'xml_hashes': masters_layouts, 'media_hashes': media_hashes}


def compose_diverse_deck_pptx(
    slide_specs: list[dict[str, Any]],
    out_pptx: str | Path,
    *,
    template_pptx: str | Path | None = None,
    template_mode: str = 'MASTER_INHERIT_APPEND',
    profile_specs: dict[str, dict[str, Any]] | None = None,
    deck_title: str = '',
) -> dict[str, Any]:
    """Compose a multi-pattern diverse native PPTX deck across 9 archetypes."""
    if not isinstance(slide_specs, list) or not slide_specs:
        raise ValueError('slide_specs must be a non-empty list of slide specifications')
    if template_mode not in TEMPLATE_MODES:
        raise ValueError(f'Unsupported template_mode: {template_mode!r}')
    if template_mode == 'LOCKED_RUN_ONLY':
        if template_pptx is None:
            raise ValueError('TEMPLATE_LOCK_VIOLATION: LOCKED_RUN_ONLY requires template_pptx')
        raise ValueError(
            'TEMPLATE_LOCK_VIOLATION: LOCKED_RUN_ONLY disallows appending new slides to a locked customer template; '
            'use MASTER_INHERIT_APPEND or in-place slot fill'
        )

    try:
        catalog = a83.load_catalog()
    except Exception:
        catalog = None

    paginated = paginate_slide_specs(slide_specs)
    out_path = Path(out_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)

    template_bg_hint: str | None = None
    existing_count = 0
    tpl_snap_before: dict[str, Any] | None = None
    if template_pptx is not None and template_mode != 'NEW_DECK':
        raw_tpl = Path(template_pptx)
        if is_reparse_link(raw_tpl):
            raise FileNotFoundError(f'Missing or unsafe template_pptx: {raw_tpl}')
        tpl_path = raw_tpl.resolve()
        if is_reparse_link(tpl_path) or not tpl_path.is_file():
            raise FileNotFoundError(f'Missing or unsafe template_pptx: {tpl_path}')
        with zipfile.ZipFile(tpl_path, 'r'):
            pass
        tpl_snap_before = _snapshot_template_integrity(tpl_path)
        with tempfile.TemporaryDirectory(prefix='apex86-tpl-') as tmp_dir:
            tpl_copy = Path(tmp_dir) / 'template_copy.pptx'
            shutil.copyfile(tpl_path, tpl_copy)
            prs = Presentation(str(tpl_copy))
        existing_count = len(prs.slides)
        template_bg_hint = _detect_template_bg_hex(prs) or '#FFFFFF'
        blank_layout = _pick_blank_layout(prs)
    else:
        prs = Presentation()
        prs.slide_width = Inches(BASE_W_IN)
        prs.slide_height = Inches(BASE_H_IN)
        blank_layout = prs.slide_layouts[6]

    slide_w_in = float(prs.slide_width) / 914400.0
    slide_h_in = float(prs.slide_height) / 914400.0
    sx = slide_w_in / BASE_W_IN
    sy = slide_h_in / BASE_H_IN

    total_new = len(paginated)
    total_deck = existing_count + total_new
    archetypes_used: list[str] = []
    patterns_used: list[str] = []
    profiles_used: list[str] = []
    slides_meta: list[dict[str, Any]] = []

    for idx, spec in enumerate(paginated, 1):
        resolved = resolve_slide_profile(spec, profile_specs=profile_specs, catalog=catalog)
        slide = prs.slides.add_slide(blank_layout)
        if template_pptx is not None:
            _remove_empty_placeholders(slide)
            canvas_bg_override = None
            if spec.get('override_template_bg'):
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = _rgb(resolved['palette']['bg'])
            else:
                canvas_bg_override = template_bg_hint
        else:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = _rgb(resolved['palette']['bg'])
            canvas_bg_override = None

        ctx = _CanvasCtx(slide, sx, sy, resolved, canvas_bg_override=canvas_bg_override)
        renderer = _ARCHETYPE_RENDERERS[resolved['archetype']]
        renderer(ctx, spec, existing_count + idx, total_deck, _strip_dots(deck_title))

        notes_txt = _strip_dots(spec.get('notes') or f'{resolved["archetype"]} | {resolved["pattern_id"]} | {spec.get("title", "")}')
        slide.notes_slide.notes_text_frame.text = notes_txt

        archetypes_used.append(resolved['archetype'])
        patterns_used.append(resolved['pattern_id'])
        profiles_used.append(resolved['profile_id'])
        slides_meta.append({
            'slide_number': existing_count + idx,
            'archetype': resolved['archetype'],
            'pattern_id': resolved['pattern_id'],
            'profile_id': resolved['profile_id'],
            'title': _strip_dots(spec.get('title') or ''),
            'page_index': spec.get('_page_index', 1),
            'page_total': spec.get('_page_total', 1),
        })

    tmp_out = out_path.with_suffix(out_path.suffix + '.tmp')
    prs.save(str(tmp_out))
    tmp_out.replace(out_path)

    tpl_integrity: dict[str, Any] = {'template_mode': template_mode, 'preserved_masters_and_media': True}
    if tpl_snap_before is not None:
        tpl_snap_after = _snapshot_template_integrity(out_path)
        missing_xml = [k for k, v in tpl_snap_before['xml_hashes'].items() if tpl_snap_after['xml_hashes'].get(k) != v]
        missing_media = [k for k, v in tpl_snap_before['media_hashes'].items() if tpl_snap_after['media_hashes'].get(k) != v]
        tpl_integrity = {
            'template_mode': template_mode,
            'preserved_masters_and_media': (not missing_xml and not missing_media),
            'modified_master_or_layout_xml': missing_xml,
            'modified_media': missing_media,
        }

    return {
        'status': 'PPTX_COMPOSED',
        'pptx_path': str(out_path),
        'sha256': sha(out_path),
        'slide_count': len(prs.slides),
        'generated_slide_count': total_new,
        'template_locked': template_pptx is not None and template_mode != 'NEW_DECK',
        'template_mode': template_mode,
        'template_integrity': tpl_integrity,
        'template_preserved_slides': existing_count,
        'archetypes_used': sorted(set(archetypes_used)),
        'patterns_used': sorted(set(patterns_used)),
        'profiles_used': sorted(set(profiles_used)),
        'slides_meta': slides_meta,
    }


# ---------------------------------------------------------------------------
# Real Visual & Diversity Verification Bridge
# ---------------------------------------------------------------------------

def _static_ooxml_audit(pptx_path: Path) -> dict[str, Any]:
    """Inspect PPTX OOXML structure for slide count, typography/Pretendard CJK fallback, and middle dots."""
    slide_count = 0
    pretendard_missing_runs = 0
    total_runs = 0
    latin_fonts_used: set[str] = set()
    middle_dot_hits: list[str] = []

    with zipfile.ZipFile(pptx_path, 'r') as zf:
        slide_names = sorted(
            n for n in zf.namelist()
            if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)
        )
        slide_count = len(slide_names)
        from defusedxml.ElementTree import fromstring as safe_xml
        for sname in slide_names:
            root = safe_xml(zf.read(sname))
            for r_el in root.iter(f'{{{NS_A}}}r'):
                total_runs += 1
                t_el = r_el.find(f'{{{NS_A}}}t')
                txt = (t_el.text or '') if t_el is not None else ''
                for dot in DOTS:
                    if dot in txt:
                        middle_dot_hits.append(f'{sname}: {txt}')
                rpr = r_el.find(f'{{{NS_A}}}rPr')
                if rpr is None:
                    pretendard_missing_runs += 1
                    continue
                slots = {
                    tag: (rpr.find(f'{{{NS_A}}}{tag}').get('typeface') if rpr.find(f'{{{NS_A}}}{tag}') is not None else None)
                    for tag in ('latin', 'ea', 'cs')
                }
                if slots.get('latin'):
                    latin_fonts_used.add(str(slots['latin']))
                if not slots.get('latin') or slots.get('ea') != PRETENDARD_FONT or slots.get('cs') != PRETENDARD_FONT:
                    pretendard_missing_runs += 1

    return {
        'slide_count': slide_count,
        'total_runs': total_runs,
        'pretendard_missing_runs': pretendard_missing_runs,
        'latin_fonts_used': sorted(latin_fonts_used),
        'middle_dot_hits': middle_dot_hits,
    }


def audit_deck_visual_and_diversity(
    pptx_path: str | Path,
    out_dir: str | Path,
    *,
    run_render: bool = True,
) -> dict[str, Any]:
    """Run LibreOffice -> PDF -> visual QA scan + Hamming visual diversity audit.

    Strictly fail-closed:
    - Returns 'STATIC_ONLY_UNVERIFIED' when run_render=False or LibreOffice is unavailable.
    - Returns 'VISUAL_RENDER_FAILED' on render error or critical/overlap/occlusion defects.
    - Returns 'VISUAL_RENDER_VERIFIED' only after actual PDF render & scan pass cleanly.
    """
    raw_ppt = Path(pptx_path)
    if is_reparse_link(raw_ppt):
        raise FileNotFoundError(f'Missing or unsafe PPTX file: {raw_ppt}')
    ppt = raw_ppt.resolve()
    if is_reparse_link(ppt) or not ppt.is_file():
        raise FileNotFoundError(f'Missing or unsafe PPTX file: {ppt}')
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)

    static_info = _static_ooxml_audit(ppt)
    base_report: dict[str, Any] = {
        'pptx_path': str(ppt),
        'pptx_sha256': sha(ppt),
        'out_dir': str(out_p),
        'static_audit': static_info,
        'render_executed': False,
        'libreoffice_path': None,
        'pdf_path': None,
        'visual_qa': None,
        'diversity': None,
        'errors': [],
    }

    if not run_render:
        base_report['status'] = 'STATIC_ONLY_UNVERIFIED'
        base_report['reason'] = 'run_render=False; real LibreOffice visual verification skipped'
        save(out_p / 'visual_diversity_audit.json', base_report)
        return base_report

    lo = find_libreoffice()
    if not lo:
        base_report['status'] = 'STATIC_ONLY_UNVERIFIED'
        base_report['reason'] = 'LibreOffice binary unavailable; cannot perform real render audit'
        save(out_p / 'visual_diversity_audit.json', base_report)
        return base_report

    base_report['libreoffice_path'] = lo
    pdf_path = out_p / f'{ppt.stem}_render.pdf'
    if pdf_path.exists():
        pdf_path.unlink()
    screens_dir = out_p / 'screens'

    try:
        from apex57_pipeline import render_pdf
        from apex56_visual_qa import scan

        render_pdf(ppt, pdf_path)
        visual = scan(pdf_path, screens_dir)
    except Exception as exc:
        base_report['status'] = 'VISUAL_RENDER_FAILED'
        base_report['render_executed'] = True
        base_report['errors'].append(f'Render/scan failed: {exc}')
        save(out_p / 'visual_diversity_audit.json', base_report)
        return base_report

    base_report['render_executed'] = True
    base_report['pdf_path'] = str(pdf_path)
    base_report['visual_qa'] = {
        'status': visual['status'],
        'critical_count': len(visual.get('critical', [])),
        'warning_count': len(visual.get('warnings', [])),
        'critical': visual.get('critical', []),
        'warnings': visual.get('warnings', []),
        'page_count': len(visual.get('pages', [])),
        'pdf_sha256': visual.get('pdf_sha256'),
    }

    pages = visual.get('pages', [])
    pairwise: list[dict[str, Any]] = []
    similar_pairs: list[dict[str, Any]] = []
    adjacent_distances: list[int] = []

    for i in range(len(pages)):
        for j in range(i + 1, len(pages)):
            d = hamming_distance(pages[i]['fingerprint'], pages[j]['fingerprint'])
            pair_rec = {'slides': [pages[i]['slide'], pages[j]['slide']], 'hamming_distance': d}
            pairwise.append(pair_rec)
            if j == i + 1:
                adjacent_distances.append(d)
            if d <= DIVERSITY_THRESHOLD:
                similar_pairs.append(pair_rec)

    all_dists = [p['hamming_distance'] for p in pairwise]
    base_report['diversity'] = {
        'threshold': DIVERSITY_THRESHOLD,
        'pair_count': len(pairwise),
        'min_hamming_distance': min(all_dists) if all_dists else None,
        'mean_hamming_distance': round(sum(all_dists) / len(all_dists), 2) if all_dists else None,
        'adjacent_min_distance': min(adjacent_distances) if adjacent_distances else None,
        'similar_pairs': similar_pairs,
        'pairwise': pairwise,
    }

    blocking_types = {'outside_canvas', 'span_overlap', 'possible_occlusion', 'possible_missing_glyph'}
    blocking_warnings = [w for w in visual.get('warnings', []) if w.get('type') in blocking_types]
    errors: list[str] = []
    if not pages:
        errors.append('Rendered PDF contains 0 pages')
    for c in visual.get('critical', []):
        errors.append(f'Critical visual defect on slide {c.get("slide")}: {c.get("type")}')
    for w in blocking_warnings:
        errors.append(f'Blocking visual defect on slide {w.get("slide")}: {w.get("type")}')

    base_report['errors'] = errors
    base_report['status'] = 'VISUAL_RENDER_FAILED' if errors else 'VISUAL_RENDER_VERIFIED'
    save(out_p / 'visual_diversity_audit.json', base_report)
    return base_report


# ---------------------------------------------------------------------------
# Vendored D3 v7.9.2 Offline Interactive HTML Engine + 3-Viewport Verifier
# ---------------------------------------------------------------------------

def _safe_json_for_script(obj: Any) -> str:
    raw = json.dumps(obj, ensure_ascii=False, separators=(',', ':'))
    return raw.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')


def _scan_no_external_urls(text: str, context: str) -> None:
    hits = _EXTERNAL_URL_RE.findall(text)
    if hits:
        raise ValueError(f'External network URL prohibited in offline HTML ({context}): {hits[:3]}')


def _normalize_html_payload(deck_payload: dict[str, Any], mode: str) -> dict[str, Any]:
    cleaned = _clean_nested(deepcopy(deck_payload))
    slides_in = list(cleaned.get('slides') or [])
    if not slides_in:
        raise ValueError('deck_payload must include a non-empty slides list')

    try:
        catalog = a83.load_catalog()
    except Exception:
        catalog = None

    deck_profile_specs = cleaned.get('profile_specs') if isinstance(cleaned.get('profile_specs'), dict) else None
    deck_profile_ref = cleaned.get('profile') or cleaned.get('profile_id')

    normalized_slides: list[dict[str, Any]] = []
    for idx, sl in enumerate(slides_in, 1):
        s = deepcopy(sl)
        arch = str(s.get('archetype') or 'strategy_pillars')
        if arch not in ARCHETYPE_PATTERN_MAP:
            arch = 'strategy_pillars'
        s['archetype'] = arch
        if not s.get('profile') and not s.get('profile_id') and deck_profile_ref:
            s['profile'] = deck_profile_ref

        # Allow deck-level palette/typography/visual_dna overrides when slide omits them
        resolve_in = deepcopy(s)
        for ov_key in ('palette', 'typography', 'visual_dna', 'visual_grammar'):
            if not resolve_in.get(ov_key) and isinstance(cleaned.get(ov_key), dict):
                resolve_in[ov_key] = deepcopy(cleaned[ov_key])
        if 'profile_id' in resolve_in and not resolve_in.get('profile'):
            resolve_in['profile'] = resolve_in['profile_id']

        resolved = resolve_slide_profile(resolve_in, profile_specs=deck_profile_specs, catalog=catalog)
        amap = ARCHETYPE_PATTERN_MAP[arch]
        s['slide_no'] = idx
        s['profile_id'] = resolved['profile_id']
        s['theme'] = resolved['theme']
        s['pattern_id'] = str(s.get('pattern_id') or amap['pattern_id'])
        s['pattern_name'] = str(s.get('pattern_name') or amap['pattern_name'])
        s['title'] = str(s.get('title') or f'Slide {idx}')
        s['governing'] = str(s.get('governing') or s.get('subtitle') or '')
        s['palette'] = resolved['palette']
        s['typography'] = resolved['typography']
        s['visual_dna'] = resolved['visual_dna']
        s['motion_class'] = _ARCHETYPE_MOTION_MAP.get(arch, 'motion-pillars')
        s['font_heading_css'] = _css_font_stack(resolved['typography'].get('heading_font'))
        s['font_body_css'] = _css_font_stack(resolved['typography'].get('body_font'))
        s['font_mono_css'] = _css_font_stack(resolved['typography'].get('mono_font'), mono=True)

        # Build unified searchable text blob & traceability tag
        serialized = json.dumps(s, ensure_ascii=False)
        s['has_unconfirmed'] = VENDOR_CONFIRM_TAG in serialized
        s['search_blob'] = re.sub(r'\s+', ' ', serialized).lower()
        normalized_slides.append(s)

    title = str(cleaned.get('title') or cleaned.get('project_name') or 'APEX V7.0.0 Interactive Deck')
    first_slide = normalized_slides[0]
    if deck_profile_ref or isinstance(cleaned.get('palette'), dict) or isinstance(cleaned.get('visual_dna'), dict):
        deck_probe = {
            'archetype': first_slide['archetype'],
            'profile': deck_profile_ref or first_slide['profile_id'],
            'palette': cleaned.get('palette') if isinstance(cleaned.get('palette'), dict) else {},
            'typography': cleaned.get('typography') if isinstance(cleaned.get('typography'), dict) else {},
            'visual_dna': cleaned.get('visual_dna') if isinstance(cleaned.get('visual_dna'), dict) else {},
            'visual_grammar': cleaned.get('visual_grammar') if isinstance(cleaned.get('visual_grammar'), dict) else {},
        }
        deck_res = resolve_slide_profile(deck_probe, profile_specs=deck_profile_specs, catalog=catalog)
        deck_palette = deck_res['palette']
        deck_typo = deck_res['typography']
        deck_dna = deck_res['visual_dna']
        deck_profile_id = deck_res['profile_id']
    else:
        deck_palette = deepcopy(first_slide['palette'])
        deck_typo = deepcopy(first_slide['typography'])
        deck_dna = deepcopy(first_slide['visual_dna'])
        deck_profile_id = first_slide['profile_id']

    payload = {
        'schema': 'apex-v7-interactive-html-v1',
        'mode': str(mode or 'proposal'),
        'title': title,
        'profile_id': deck_profile_id,
        'palette': deck_palette,
        'typography': deck_typo,
        'visual_dna': deck_dna,
        'slides': normalized_slides,
    }
    _scan_no_external_urls(json.dumps(payload, ensure_ascii=False), 'deck_payload')
    return payload


def build_v7_interactive_html(
    deck_payload: dict[str, Any],
    out_html: str | Path,
    *,
    mode: str = 'proposal',
    assets_dir: Path | None = None,
) -> dict[str, Any]:
    """Build standalone zero-network interactive HTML with vendored D3 v7.9.2 SVG charts."""
    vendor = load_verified_vendor_bundles(assets_dir)
    d3_code = vendor['d3_code']
    if vendor['d3_version'] != '7.9.2':
        raise ValueError(f'Expected vendored D3 7.9.2, got {vendor["d3_version"]}')

    payload = _normalize_html_payload(deck_payload, mode)
    title_esc = _html.escape(payload['title'])
    safe_json = _safe_json_for_script(payload)
    _scan_no_external_urls(safe_json, 'serialized_payload')

    pal = payload['palette']
    typo = payload['typography']
    dna = payload['visual_dna']
    card_bg = _soft_tint(pal['surface'], pal['bg'], 0.65)
    radius_px = max(0, int(round(float(dna.get('corner_radius_pt') or 0) * 1.2)))
    border_w_px = round(max(0.5, float(dna.get('border_width_pt') or 1.0)), 2)
    chrome_style_esc = _html.escape(str(dna.get('chrome_style') or 'editorial_bar'))
    font_heading_css = _css_font_stack(typo.get('heading_font'))
    font_body_css = _css_font_stack(typo.get('body_font'))
    font_mono_css = _css_font_stack(typo.get('mono_font'), mono=True)

    html_doc = f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src 'none'; frame-src 'none'; base-uri 'none'; object-src 'none'; form-action 'none'">
<title>{title_esc} | APEX V7.0.0 Offline Interactive View</title>
<style>
:root {{
  --bg: {pal['bg']};
  --surface: {pal['surface']};
  --card: {card_bg};
  --ink: {pal['ink']};
  --muted: {pal['muted']};
  --line: {pal['line']};
  --accent: {pal['accent']};
  --accent-ink: {pal['on_accent']};
  --on-accent: {pal['on_accent']};
  --accent2: {pal['accent_secondary']};
  --warn: {pal['highlight']};
  --warn-ink: {pal['on_highlight']};
  --on-highlight: {pal['on_highlight']};
  --radius: {radius_px}px;
  --border-w: {border_w_px}px;
  --chrome-style: "{chrome_style_esc}";
  --font-heading: {font_heading_css};
  --font-body: {font_body_css};
  --font-mono: {font_mono_css};
}}
*, *::before, *::after {{ box-sizing: border-box; }}
html, body {{
  margin: 0;
  padding: 0;
  width: 100%;
  max-width: 100%;
  min-height: 100vh;
  overflow-x: hidden;
  background: var(--bg);
  color: var(--ink);
  font-family: var(--font-body);
}}
body {{ display: flex; flex-direction: column; transition: background-color 220ms ease, color 220ms ease; }}
h1, h2, h3, .stage-title, .brand {{ font-family: var(--font-heading); }}
code, .toc-meta, .mono-tag {{ font-family: var(--font-mono); }}
header {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 12px 20px;
  background: var(--surface);
  border-bottom: var(--border-w) solid var(--line);
}}
.brand {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  font-weight: 800;
  font-size: 15px;
  min-width: 0;
}}
.badge {{
  display: inline-flex;
  align-items: center;
  padding: 3px 9px;
  border-radius: calc(var(--radius) + 999px);
  font-size: 11px;
  font-weight: 700;
  background: var(--accent);
  color: var(--on-accent);
}}
.badge-outline {{
  background: transparent;
  color: var(--ink);
  border: var(--border-w) solid var(--line);
}}
.toolbar {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  padding: 10px 20px;
  background: var(--card);
  border-bottom: var(--border-w) solid var(--line);
}}
.toolbar input, .toolbar select, .toolbar button {{
  background: var(--bg);
  color: var(--ink);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 7px 11px;
  font-size: 13px;
  font-family: inherit;
}}
.toolbar button {{ cursor: pointer; font-weight: 700; }}
.toolbar button.primary {{ background: var(--accent); color: var(--on-accent); border-color: var(--accent); }}
.toolbar button:disabled {{ opacity: 0.45; cursor: not-allowed; }}
.search-box {{ flex: 1 1 200px; min-width: 140px; }}
.workspace {{
  display: grid;
  grid-template-columns: 270px minmax(0, 1fr);
  gap: 16px;
  padding: 16px 20px;
  width: 100%;
  max-width: 1440px;
  margin: 0 auto;
  flex: 1;
}}
.sidebar {{
  background: var(--surface);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 12px;
  max-height: 760px;
  overflow-y: auto;
}}
.toc-item {{
  display: block;
  width: 100%;
  text-align: left;
  background: var(--bg);
  color: var(--ink);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 9px 10px;
  margin-bottom: 8px;
  cursor: pointer;
  font-size: 12.5px;
}}
.toc-item.active {{
  border-color: var(--accent);
  box-shadow: inset 3px 0 0 var(--accent);
}}
.toc-meta {{ font-size: 11px; color: var(--muted); margin-bottom: 3px; }}
.stage {{
  background: var(--surface);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 20px;
  min-width: 0;
  position: relative;
}}
.stage-head {{
  display: flex;
  flex-wrap: wrap;
  justify-content: space-between;
  align-items: flex-start;
  gap: 10px;
  border-bottom: var(--border-w) solid var(--line);
  padding-bottom: 12px;
  margin-bottom: 14px;
}}
.stage-title {{ margin: 4px 0 6px; font-size: 22px; font-weight: 800; line-height: 1.3; word-break: keep-all; color: var(--ink); }}
.stage-gov {{ font-size: 14px; color: var(--accent); font-weight: 700; margin: 0; }}
.grid-2 {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }}
.grid-auto {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; }}
.card {{
  background: var(--bg);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 14px;
  min-width: 0;
}}
.card h3 {{ margin: 0 0 8px; font-size: 14px; color: var(--accent); }}
.card p, .card li {{ margin: 0 0 6px; font-size: 13px; line-height: 1.5; color: var(--ink); word-break: break-word; }}
.chart-wrap {{
  background: var(--bg);
  border: var(--border-w) solid var(--line);
  border-radius: var(--radius);
  padding: 12px;
  margin-top: 12px;
  width: 100%;
  overflow: hidden;
}}
.chart-wrap svg {{ width: 100%; height: auto; display: block; }}
table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; table-layout: fixed; }}
th, td {{ border: var(--border-w) solid var(--line); padding: 7px 8px; text-align: left; vertical-align: top; word-break: break-word; color: var(--ink); }}
th {{ background: var(--accent); color: var(--on-accent); }}
.warn-pill {{
  display: inline-block;
  padding: 2px 7px;
  border-radius: var(--radius);
  background: var(--warn);
  color: var(--on-highlight);
  font-size: 11px;
  font-weight: 800;
}}
.tooltip {{
  position: fixed;
  pointer-events: none;
  background: var(--ink);
  color: var(--bg);
  border: 1px solid var(--accent);
  border-radius: var(--radius);
  padding: 6px 9px;
  font-size: 12px;
  display: none;
  z-index: 99;
}}
footer {{
  padding: 10px 20px;
  font-size: 12px;
  color: var(--muted);
  border-top: var(--border-w) solid var(--line);
  background: var(--surface);
  display: flex;
  flex-wrap: wrap;
  justify-content: space-between;
  gap: 8px;
}}

/* 12+ Chrome Style Visual DNA Stage Treatments */
.stage[data-chrome-style="editorial_bar"] {{ border-left: 6px solid var(--accent); }}
.stage[data-chrome-style="institutional_band"] .stage-head {{
  background: var(--accent);
  color: var(--on-accent);
  padding: 14px 16px;
  border-bottom: 4px double var(--warn);
  margin: -20px -20px 16px -20px;
}}
.stage[data-chrome-style="institutional_band"] .stage-head .stage-title,
.stage[data-chrome-style="institutional_band"] .stage-head .stage-gov {{ color: var(--on-accent); }}
.stage[data-chrome-style="blueprint_grid"] {{
  background-image: linear-gradient(to right, rgba(148,163,184,0.12) 1px, transparent 1px), linear-gradient(to bottom, rgba(148,163,184,0.12) 1px, transparent 1px);
  background-size: 24px 24px;
  border-style: dashed;
}}
.stage[data-chrome-style="corner_laser"] {{
  border-color: var(--accent);
  box-shadow: inset 4px 0 0 var(--warn), inset 0 4px 0 var(--accent);
}}
.stage[data-chrome-style="financial_ledger"] .stage-head {{
  border-top: 4px solid var(--accent);
  border-bottom: 3px double var(--line);
  padding-top: 10px;
}}
.stage[data-chrome-style="financial_ledger"] td,
.stage[data-chrome-style="financial_ledger"] th {{ border-left: none; border-right: none; }}
.stage[data-chrome-style="editorial_masthead"] .stage-head {{
  border-top: 6px solid var(--ink);
  border-bottom: 2px solid var(--accent);
  padding-top: 12px;
}}
.stage[data-chrome-style="bento_rounded"] .card {{ border-radius: max(12px, var(--radius)); }}
.stage[data-chrome-style="clinical_capsule"] .badge,
.stage[data-chrome-style="clinical_capsule"] .warn-pill {{ border-radius: 999px; }}
.stage[data-chrome-style="brutalist_frame"] {{
  border: 3px solid var(--ink);
  border-radius: 0;
  box-shadow: 6px 6px 0 var(--ink);
}}
.stage[data-chrome-style="brutalist_frame"] .card {{
  border: 2.5px solid var(--ink);
  border-radius: 0;
  box-shadow: 4px 4px 0 var(--ink);
}}
.stage[data-chrome-style="agency_split"] {{ border-left: 14px solid var(--accent); }}
.stage[data-chrome-style="agency_split"] .card {{ border: none; border-left: 4px solid var(--accent); }}
.stage[data-chrome-style="cockpit_hud"] {{
  border: 2px solid var(--accent);
  box-shadow: inset 0 2px 0 var(--accent2);
}}
.stage[data-chrome-style="mondrian_signature"] {{
  border: 3px solid var(--ink);
  border-radius: 0;
  border-top: 10px solid var(--accent);
}}
.stage[data-chrome-style="aurora_ribbon"] {{ border-top: 8px solid var(--accent2); }}

/* Per-Archetype Motion Choreography */
@keyframes motionCoverReveal {{ from {{ opacity: 0; transform: scale(0.985) translateY(10px); }} to {{ opacity: 1; transform: scale(1) translateY(0); }} }}
@keyframes motionPillarsRise {{ from {{ opacity: 0; transform: translateY(18px); }} to {{ opacity: 1; transform: translateY(0); }} }}
@keyframes motionArchLayers {{ from {{ opacity: 0; transform: translateX(-14px); }} to {{ opacity: 1; transform: translateX(0); }} }}
@keyframes motionBentoCascade {{ from {{ opacity: 0; transform: translateY(10px) scale(0.99); }} to {{ opacity: 1; transform: translateY(0) scale(1); }} }}
@keyframes motionEvalSplit {{ from {{ opacity: 0; transform: translateX(14px); }} to {{ opacity: 1; transform: translateX(0); }} }}
@keyframes motionGanttSweep {{ from {{ opacity: 0; clip-path: inset(0 18% 0 0); }} to {{ opacity: 1; clip-path: inset(0 0 0 0); }} }}
@keyframes motionScorecardPop {{ from {{ opacity: 0; transform: scale(0.96); }} to {{ opacity: 1; transform: scale(1); }} }}
@keyframes motionRaidMatrix {{ from {{ opacity: 0; transform: translateY(-10px); }} to {{ opacity: 1; transform: translateY(0); }} }}
@keyframes motionEvidenceSlide {{ from {{ opacity: 0; transform: translateX(-10px); }} to {{ opacity: 1; transform: translateX(0); }} }}

.stage.motion-cover {{ animation: motionCoverReveal 420ms cubic-bezier(0.22, 1, 0.36, 1); }}
.stage.motion-pillars .card {{ animation: motionPillarsRise 360ms ease-out both; }}
.stage.motion-architecture .card {{ animation: motionArchLayers 340ms ease-out both; }}
.stage.motion-bento .card {{ animation: motionBentoCascade 320ms cubic-bezier(0.16, 1, 0.3, 1) both; }}
.stage.motion-evaluation .card, .stage.motion-evaluation .chart-wrap {{ animation: motionEvalSplit 340ms ease-out both; }}
.stage.motion-gantt .chart-wrap {{ animation: motionGanttSweep 420ms ease-out both; }}
.stage.motion-scorecard .card {{ animation: motionScorecardPop 300ms ease-out both; }}
.stage.motion-raid .card, .stage.motion-raid .chart-wrap {{ animation: motionRaidMatrix 340ms ease-out both; }}
.stage.motion-evidence .card {{ animation: motionEvidenceSlide 340ms ease-out both; }}

@media (prefers-reduced-motion: reduce) {{
  .stage, .stage .card, .stage .chart-wrap {{ animation: none !important; transition: none !important; }}
}}

@media (max-width: 1024px) {{
  .workspace {{ grid-template-columns: minmax(0, 1fr); padding: 12px; }}
  .sidebar {{ max-height: 210px; }}
  .grid-2 {{ grid-template-columns: minmax(0, 1fr); }}
}}
@media (max-width: 520px) {{
  header, .toolbar, footer {{ padding: 10px 12px; }}
  .stage {{ padding: 14px; }}
  .stage-title {{ font-size: 18px; }}
  .toolbar input, .toolbar select, .toolbar button {{ width: 100%; }}
}}
@media (max-width: 390px) {{
  .workspace {{ padding: 8px; gap: 10px; }}
  .card {{ padding: 10px; }}
}}
</style>
</head>
<body data-chrome-style="{chrome_style_esc}">
<header>
  <div class="brand">
    <span>{title_esc}</span>
    <span class="badge" id="v7-mode-badge">PROPOSAL</span>
    <span class="badge badge-outline" id="v7-profile-badge">PROFILE { _html.escape(payload['profile_id']) }</span>
    <span class="badge badge-outline" id="v7-d3-badge">D3 v7.9.2</span>
    <span class="badge badge-outline">OFFLINE ZERO-NETWORK</span>
  </div>
  <div id="v7-slide-counter" style="font-size:13px;font-weight:700;">1 / 1</div>
</header>
<div class="toolbar" role="region" aria-label="슬라이드 탐색 및 추적 필터">
  <button type="button" id="btn-prev">이전</button>
  <button type="button" id="btn-next" class="primary">다음</button>
  <select id="slide-jump" aria-label="슬라이드 선택"></select>
  <input type="search" id="search-input" class="search-box" placeholder="요구사항 ID, 키워드, 산출물 검색..." aria-label="검색">
  <select id="filter-guard" aria-label="검증 상태 필터">
    <option value="ALL">전체 상태</option>
    <option value="VERIFIED">근거 확인 항목</option>
    <option value="UNCONFIRMED">[제안사 확인 필요] 포함</option>
  </select>
</div>
<div class="workspace">
  <aside class="sidebar" aria-label="목차 및 추적성 필터 결과">
    <div style="font-size:12px;font-weight:700;color:var(--muted);margin-bottom:8px;" id="toc-summary">슬라이드 목록</div>
    <div id="toc-list"></div>
  </aside>
  <main class="stage" id="slide-stage" tabindex="0" aria-live="polite" data-chrome-style="{chrome_style_esc}"></main>
</div>
<div class="tooltip" id="v7-tooltip"></div>
<footer>
  <span>APEX V7.0.0 Visual Render Bridge | Zero-Network Standalone Runtime</span>
  <span id="v7-footer-meta">D3 SVG Engine Ready</span>
</footer>
<script id="v7-deck-payload" type="application/json">{safe_json}</script>
<script>
{d3_code}
</script>
<script>
(function() {{
  const payload = JSON.parse(document.getElementById('v7-deck-payload').textContent);
  const slides = payload.slides || [];
  let filtered = slides.slice();
  let currentIdx = 0;

  const modeBadge = document.getElementById('v7-mode-badge');
  const profileBadge = document.getElementById('v7-profile-badge');
  const d3Badge = document.getElementById('v7-d3-badge');
  const counterEl = document.getElementById('v7-slide-counter');
  const prevBtn = document.getElementById('btn-prev');
  const nextBtn = document.getElementById('btn-next');
  const jumpSel = document.getElementById('slide-jump');
  const searchInput = document.getElementById('search-input');
  const guardFilter = document.getElementById('filter-guard');
  const tocSummary = document.getElementById('toc-summary');
  const tocList = document.getElementById('toc-list');
  const stage = document.getElementById('slide-stage');
  const tip = document.getElementById('v7-tooltip');

  modeBadge.textContent = String(payload.mode || 'proposal').toUpperCase();
  d3Badge.textContent = 'D3 v' + (window.d3 ? window.d3.version : 'missing');

  function esc(v) {{
    return String(v == null ? '' : v).replace(/[&<>"']/g, function(m) {{
      return {{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[m];
    }});
  }}

  function showTip(ev, htmlText) {{
    tip.innerHTML = htmlText;
    tip.style.display = 'block';
    tip.style.left = Math.min(window.innerWidth - 220, ev.clientX + 12) + 'px';
    tip.style.top = Math.max(10, ev.clientY - 28) + 'px';
  }}
  function hideTip() {{ tip.style.display = 'none'; }}

  function applySlideTheme(s) {{
    const p = (s && s.palette) || payload.palette || {{}};
    const dna = (s && s.visual_dna) || payload.visual_dna || {{}};
    const radPx = Math.max(0, Math.round(Number(dna.corner_radius_pt != null ? dna.corner_radius_pt : 4) * 1.2)) + 'px';
    const bwPx = Math.max(0.5, Number(dna.border_width_pt || 1.0)) + 'px';
    const chrome = String(dna.chrome_style || 'editorial_bar');
    const fh = (s && s.font_heading_css) || getComputedStyle(document.documentElement).getPropertyValue('--font-heading');
    const fb = (s && s.font_body_css) || getComputedStyle(document.documentElement).getPropertyValue('--font-body');
    const fm = (s && s.font_mono_css) || getComputedStyle(document.documentElement).getPropertyValue('--font-mono');
    const vars = {{
      '--bg': p.bg || '#0F172A',
      '--surface': p.surface || '#1E293B',
      '--card': p.surface || '#1E293B',
      '--ink': p.ink || '#F8FAFC',
      '--muted': p.muted || '#CBD5E1',
      '--line': p.line || '#334155',
      '--accent': p.accent || '#38BDF8',
      '--accent-ink': p.on_accent || '#0F172A',
      '--on-accent': p.on_accent || '#0F172A',
      '--accent2': p.accent_secondary || p.accent || '#2DD4BF',
      '--warn': p.highlight || '#F59E0B',
      '--warn-ink': p.on_highlight || '#0F172A',
      '--on-highlight': p.on_highlight || '#0F172A',
      '--radius': radPx,
      '--border-w': bwPx,
      '--chrome-style': '"' + chrome + '"',
      '--font-heading': fh,
      '--font-body': fb,
      '--font-mono': fm,
    }};
    Object.keys(vars).forEach(function(k) {{
      document.documentElement.style.setProperty(k, vars[k]);
      stage.style.setProperty(k, vars[k]);
    }});
    document.body.setAttribute('data-chrome-style', chrome);
    stage.setAttribute('data-chrome-style', chrome);
    stage.setAttribute('data-profile', String((s && s.profile_id) || payload.profile_id || 'D01'));
    if (profileBadge) {{
      profileBadge.textContent = 'PROFILE ' + String((s && s.profile_id) || payload.profile_id || 'D01') + ' | ' + chrome;
    }}
  }}

  function applyFilter() {{
    const q = (searchInput.value || '').trim().toLowerCase();
    const g = guardFilter.value || 'ALL';
    filtered = slides.filter(function(s) {{
      if (g === 'UNCONFIRMED' && !s.has_unconfirmed) return false;
      if (g === 'VERIFIED' && s.has_unconfirmed) return false;
      if (q && !(s.search_blob || '').includes(q)) return false;
      return true;
    }});
    if (currentIdx >= filtered.length) currentIdx = 0;
    renderControls();
    renderCurrentSlide();
  }}

  function renderControls() {{
    jumpSel.innerHTML = '';
    tocList.innerHTML = '';
    tocSummary.textContent = '표시 슬라이드 (' + filtered.length + ' / ' + slides.length + ')';
    filtered.forEach(function(s, idx) {{
      const opt = document.createElement('option');
      opt.value = String(idx);
      opt.textContent = s.slide_no + '. ' + s.title;
      if (idx === currentIdx) opt.selected = true;
      jumpSel.appendChild(opt);

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'toc-item' + (idx === currentIdx ? ' active' : '');
      btn.innerHTML = '<div class="toc-meta">' + esc(s.pattern_id) + ' | ' + esc(s.archetype) + ' | ' + esc(s.profile_id || '') + '</div><div>' + esc(s.slide_no + '. ' + s.title) + '</div>';
      btn.addEventListener('click', function() {{ go(idx); }});
      tocList.appendChild(btn);
    }});
    counterEl.textContent = filtered.length ? ((currentIdx + 1) + ' / ' + filtered.length) : '0 / 0';
    prevBtn.disabled = currentIdx <= 0;
    nextBtn.disabled = currentIdx >= filtered.length - 1;
  }}

  function renderD3BarChart(container, title, rows, valueKey, labelKey, pal, colorHex) {{
    const p = pal || payload.palette || {{}};
    const ink = p.ink || '#F8FAFC';
    const muted = p.muted || '#CBD5E1';
    const lineC = p.line || '#475569';
    const barC = colorHex || p.accent || '#38BDF8';
    const wrap = document.createElement('div');
    wrap.className = 'chart-wrap';
    wrap.innerHTML = '<div style="font-size:13px;font-weight:700;margin-bottom:6px;color:' + esc(ink) + ';">' + esc(title) + '</div>';
    container.appendChild(wrap);
    if (!window.d3 || !rows.length) return;
    const W = 640, H = Math.max(220, rows.length * 42 + 44);
    const M = {{top: 14, right: 48, bottom: 28, left: 150}};
    const svg = d3.select(wrap).append('svg').attr('viewBox', '0 0 ' + W + ' ' + H).attr('role', 'img').attr('aria-label', title);
    const maxV = d3.max(rows, function(d) {{ return Number(d[valueKey]) || 0; }}) || 1;
    const x = d3.scaleLinear().domain([0, maxV * 1.12]).range([M.left, W - M.right]);
    const y = d3.scaleBand().domain(rows.map(function(d) {{ return String(d[labelKey]); }})).range([M.top, H - M.bottom]).padding(0.28);

    svg.append('g').attr('transform', 'translate(0,' + (H - M.bottom) + ')').call(d3.axisBottom(x).ticks(5)).selectAll('text').attr('fill', muted);
    svg.append('g').attr('transform', 'translate(' + M.left + ',0)').call(d3.axisLeft(y)).selectAll('text').attr('fill', ink).style('font-size', '11px');
    svg.selectAll('.domain, .tick line').attr('stroke', lineC);

    svg.selectAll('rect.d3-bar')
      .data(rows)
      .enter().append('rect')
      .attr('class', 'd3-bar')
      .attr('x', x(0))
      .attr('y', function(d) {{ return y(String(d[labelKey])); }})
      .attr('width', function(d) {{ return Math.max(4, x(Number(d[valueKey]) || 0) - x(0)); }})
      .attr('height', y.bandwidth())
      .attr('rx', 4)
      .attr('fill', barC)
      .on('mousemove', function(ev, d) {{ showTip(ev, '<b>' + esc(d[labelKey]) + '</b>: ' + esc(d[valueKey])); }})
      .on('mouseleave', hideTip);

    svg.selectAll('text.d3-val')
      .data(rows)
      .enter().append('text')
      .attr('class', 'd3-val')
      .attr('x', function(d) {{ return x(Number(d[valueKey]) || 0) + 6; }})
      .attr('y', function(d) {{ return y(String(d[labelKey])) + y.bandwidth() / 2 + 4; }})
      .attr('fill', ink)
      .style('font-size', '11px')
      .style('font-weight', '700')
      .text(function(d) {{ return String(d[valueKey]); }});
  }}

  function renderD3Gantt(container, tasks, pal) {{
    const p = pal || payload.palette || {{}};
    const ink = p.ink || '#F8FAFC';
    const muted = p.muted || '#CBD5E1';
    const lineC = p.line || '#475569';
    const acc = p.accent || '#38BDF8';
    const hi = p.highlight || '#F59E0B';
    const wrap = document.createElement('div');
    wrap.className = 'chart-wrap';
    wrap.innerHTML = '<div style="font-size:13px;font-weight:700;margin-bottom:6px;color:' + esc(ink) + ';">WBS 주공정(Critical Path) 인터랙티브 Gantt</div>';
    container.appendChild(wrap);
    if (!window.d3 || !tasks.length) return;
    const norm = tasks.map(function(t) {{
      const st = Number(t.es != null ? t.es : (t.start || 0));
      const dur = Number(t.duration_weeks != null ? t.duration_weeks : (t.duration || 2));
      return {{id: t.id || 'T', name: t.name || '', start: st, end: st + dur, dur: dur, crit: Boolean(t.is_critical)}};
    }});
    const maxW = d3.max(norm, function(d) {{ return d.end; }}) || 10;
    const W = 680, H = Math.max(220, norm.length * 36 + 50);
    const M = {{top: 16, right: 24, bottom: 28, left: 170}};
    const svg = d3.select(wrap).append('svg').attr('viewBox', '0 0 ' + W + ' ' + H).attr('role', 'img').attr('aria-label', 'WBS Gantt Chart');
    const x = d3.scaleLinear().domain([0, maxW]).range([M.left, W - M.right]);
    const y = d3.scaleBand().domain(norm.map(function(d) {{ return d.id + ' ' + d.name; }})).range([M.top, H - M.bottom]).padding(0.28);

    svg.append('g').attr('transform', 'translate(0,' + (H - M.bottom) + ')').call(d3.axisBottom(x).ticks(6).tickFormat(function(v) {{ return 'W' + v; }})).selectAll('text').attr('fill', muted);
    svg.append('g').attr('transform', 'translate(' + M.left + ',0)').call(d3.axisLeft(y)).selectAll('text').attr('fill', ink).style('font-size', '10.5px');
    svg.selectAll('.domain, .tick line').attr('stroke', lineC);

    svg.selectAll('rect.gantt-bar')
      .data(norm)
      .enter().append('rect')
      .attr('class', 'gantt-bar')
      .attr('x', function(d) {{ return x(d.start); }})
      .attr('y', function(d) {{ return y(d.id + ' ' + d.name); }})
      .attr('width', function(d) {{ return Math.max(8, x(d.end) - x(d.start)); }})
      .attr('height', y.bandwidth())
      .attr('rx', 4)
      .attr('fill', function(d) {{ return d.crit ? hi : acc; }})
      .on('mousemove', function(ev, d) {{ showTip(ev, '<b>' + esc(d.id + ' ' + d.name) + '</b><br>기간: W' + d.start + ' - W' + d.end + ' (' + d.dur + '주)' + (d.crit ? ' [Critical Path]' : '')); }})
      .on('mouseleave', hideTip);
  }}

  function renderD3RaidMatrix(container, items, pal) {{
    const p = pal || payload.palette || {{}};
    const ink = p.ink || '#F8FAFC';
    const muted = p.muted || '#CBD5E1';
    const lineC = p.line || '#334155';
    const acc2 = p.accent_secondary || '#2DD4BF';
    const hi = p.highlight || '#F59E0B';
    const wrap = document.createElement('div');
    wrap.className = 'chart-wrap';
    wrap.innerHTML = '<div style="font-size:13px;font-weight:700;margin-bottom:6px;color:' + esc(ink) + ';">RAID 위험도 2x2 분포 시각화 (D3 v7.9.2)</div>';
    container.appendChild(wrap);
    if (!window.d3) return;
    const W = 460, H = 260, M = {{top: 16, right: 16, bottom: 32, left: 48}};
    const svg = d3.select(wrap).append('svg').attr('viewBox', '0 0 ' + W + ' ' + H).attr('role', 'img').attr('aria-label', 'RAID 2x2 Matrix');
    const x = d3.scaleLinear().domain([0.5, 5.5]).range([M.left, W - M.right]);
    const y = d3.scaleLinear().domain([0.5, 5.5]).range([H - M.bottom, M.top]);
    const quads = [
      {{x1: 0.5, x2: 3.0, y1: 3.0, y2: 5.5, fill: 'rgba(56,189,248,0.14)'}},
      {{x1: 3.0, x2: 5.5, y1: 3.0, y2: 5.5, fill: 'rgba(245,158,11,0.24)'}},
      {{x1: 0.5, x2: 3.0, y1: 0.5, y2: 3.0, fill: 'rgba(45,212,191,0.12)'}},
      {{x1: 3.0, x2: 5.5, y1: 0.5, y2: 3.0, fill: 'rgba(245,158,11,0.12)'}},
    ];
    svg.selectAll('rect.quad').data(quads).enter().append('rect')
      .attr('x', function(q) {{ return x(q.x1); }})
      .attr('y', function(q) {{ return y(q.y2); }})
      .attr('width', function(q) {{ return x(q.x2) - x(q.x1); }})
      .attr('height', function(q) {{ return y(q.y1) - y(q.y2); }})
      .attr('fill', function(q) {{ return q.fill; }})
      .attr('stroke', lineC);

    svg.append('g').attr('transform', 'translate(0,' + (H - M.bottom) + ')').call(d3.axisBottom(x).ticks(5)).selectAll('text').attr('fill', muted);
    svg.append('g').attr('transform', 'translate(' + M.left + ',0)').call(d3.axisLeft(y).ticks(5)).selectAll('text').attr('fill', muted);

    svg.selectAll('circle.raid-pt').data(items).enter().append('circle')
      .attr('cx', function(d) {{ return x(Number(d.impact || 3)); }})
      .attr('cy', function(d) {{ return y(Number(d.probability || 3)); }})
      .attr('r', 9)
      .attr('fill', function(d) {{ return (Number(d.impact || 3) * Number(d.probability || 3)) >= 9 ? hi : acc2; }})
      .attr('stroke', ink).attr('stroke-width', 1.5)
      .on('mousemove', function(ev, d) {{ showTip(ev, '<b>' + esc(d.id + ' ' + (d.title || '')) + '</b><br>완화: ' + esc(d.mitigation || '')); }})
      .on('mouseleave', hideTip);
  }}

  function renderD3SummaryRing(container, slide) {{
    const p = slide.palette || payload.palette || {{}};
    const ink = p.ink || '#F8FAFC';
    const surf = p.surface || '#0F172A';
    const lineC = p.line || '#475569';
    const acc = p.accent || '#38BDF8';
    const acc2 = p.accent_secondary || '#2DD4BF';
    const hi = p.highlight || '#F59E0B';
    const wrap = document.createElement('div');
    wrap.className = 'chart-wrap';
    wrap.innerHTML = '<div style="font-size:13px;font-weight:700;margin-bottom:6px;color:' + esc(ink) + ';">슬라이드 구조 및 추적성 요약 (D3 v7.9.2)</div>';
    container.appendChild(wrap);
    if (!window.d3) return;
    const W = 520, H = 96;
    const svg = d3.select(wrap).append('svg').attr('viewBox', '0 0 ' + W + ' ' + H).attr('role', 'img').attr('aria-label', 'Slide Overview');
    const nodes = [
      {{label: '패턴 ' + slide.pattern_id, x: 75, c: acc}},
      {{label: slide.archetype, x: 255, c: acc2}},
      {{label: slide.has_unconfirmed ? '확인필요 분리' : '근거 검증 완료', x: 435, c: slide.has_unconfirmed ? hi : acc}},
    ];
    svg.append('line').attr('x1', 75).attr('y1', 44).attr('x2', 435).attr('y2', 44).attr('stroke', lineC).attr('stroke-width', 2);
    const g = svg.selectAll('g.nd').data(nodes).enter().append('g').attr('transform', function(d) {{ return 'translate(' + d.x + ',44)'; }});
    g.append('rect').attr('x', -68).attr('y', -20).attr('width', 136).attr('height', 40).attr('rx', 8).attr('fill', surf).attr('stroke', function(d) {{ return d.c; }}).attr('stroke-width', 1.5);
    g.append('text').attr('text-anchor', 'middle').attr('dy', 4).attr('fill', ink).style('font-size', '11px').style('font-weight', '700').text(function(d) {{ return d.label; }});
  }}

  function renderCurrentSlide() {{
    stage.innerHTML = '';
    if (!filtered.length) {{
      stage.innerHTML = '<div class="card"><h3>검색 결과 없음</h3><p>검색어 또는 상태 필터 조건을 조정하세요.</p></div>';
      return;
    }}
    const s = filtered[currentIdx];
    applySlideTheme(s);
    const mClass = String(s.motion_class || 'motion-pillars');
    stage.className = 'stage ' + mClass;
    const pal = s.palette || payload.palette || {{}};

    const head = document.createElement('div');
    head.className = 'stage-head';
    head.innerHTML = '<div><div class="mono-tag" style="font-size:12px;opacity:0.85;">' + esc(s.pattern_id + ' ' + s.pattern_name + ' | ' + s.archetype + ' | ' + (s.profile_id || '')) + '</div><h2 class="stage-title">' + esc(s.title) + '</h2><p class="stage-gov">' + esc(s.governing) + '</p></div>' +
      (s.has_unconfirmed ? '<span class="warn-pill">[제안사 확인 필요] 포함</span>' : '<span class="badge">VERIFIED</span>');
    stage.appendChild(head);

    const arch = s.archetype;
    if (arch === 'evaluation_split_chart') {{
      const srcRows = (s.criteria && s.criteria.length) ? s.criteria : ((s.rows && s.rows.length) ? s.rows : [
        {{item: '전략 및 방법론', weight: 25, focus: '원문 요구사항 전수 대응', slide_ref: 'S02-S04'}},
        {{item: '기술 및 기능 구현', weight: 30, focus: '4계층 이중화 설계', slide_ref: 'S05-S07'}},
        {{item: '성능 및 품질 보증', weight: 20, focus: '정량 SLA 검증 체계', slide_ref: 'S08-S09'}},
        {{item: '사업관리', weight: 15, focus: 'WBS 주공정 및 RAID 통제', slide_ref: 'S10-S12'}},
        {{item: '상호운영 및 보안', weight: 10, focus: 'Zero Trust 및 DR 훈련', slide_ref: 'S13'}}
      ]);
      const rows = srcRows.map(function(c) {{
        return {{item: c.item || c.name || '', weight: Number(c.weight || c.score || 0), focus: c.focus || c.point || '', slide_ref: c.slide_ref || '-'}};
      }});
      const tbl = document.createElement('div');
      tbl.className = 'card';
      tbl.innerHTML = '<h3>평가 항목별 대응표</h3><table><thead><tr><th>항목</th><th>배점</th><th>대응 전략</th><th>장표</th></tr></thead><tbody>' +
        rows.map(function(r) {{ return '<tr><td>' + esc(r.item) + '</td><td>' + esc(r.weight) + '점</td><td>' + esc(r.focus) + '</td><td>' + esc(r.slide_ref) + '</td></tr>'; }}).join('') +
        '</tbody></table>';
      stage.appendChild(tbl);
      renderD3BarChart(stage, s.chart_title || '평가 항목별 배점 비중', rows, 'weight', 'item', pal, pal.accent);
    }} else if (arch === 'wbs_gantt_timeline') {{
      const tasks = (s.tasks && s.tasks.length) ? s.tasks : [
        {{id: 'T1', name: '착수 및 현황 분석', start: 0, duration: 3, is_critical: true}},
        {{id: 'T2', name: '목표 아키텍처 설계', start: 3, duration: 4, is_critical: true}},
        {{id: 'T3', name: '보안 및 DR 기준 수립', start: 4, duration: 3, is_critical: false}},
        {{id: 'T4', name: '핵심 모듈 구현', start: 7, duration: 6, is_critical: true}},
        {{id: 'T5', name: '통합 시험 및 인수', start: 13, duration: 3, is_critical: true}}
      ];
      renderD3Gantt(stage, tasks, pal);
    }} else if (arch === 'evm_sla_scorecard') {{
      const kpis = (s.kpis && s.kpis.length) ? s.kpis : [
        {{label: '일정성과지수 (SPI)', value: '1.020', status: '정상'}},
        {{label: '비용성과지수 (CPI)', value: '1.015', status: '정상'}},
        {{label: 'SLA 가중 달성률', value: '99.4%', status: '기준 충족'}},
        {{label: '미확인 단가 항목', value: '[제안사 확인 필요]', status: '분리 관리'}}
      ];
      const kgrid = document.createElement('div');
      kgrid.className = 'grid-auto';
      kgrid.innerHTML = kpis.map(function(k) {{
        return '<div class="card"><h3>' + esc(k.label) + '</h3><p style="font-size:20px;font-weight:800;">' + esc(k.value) + '</p><p style="color:var(--muted);">' + esc(k.status || '') + '</p></div>';
      }}).join('');
      stage.appendChild(kgrid);
      const srcMetrics = (s.rows && s.rows.length) ? s.rows : ((s.metrics && s.metrics.length) ? s.metrics : [
        {{name: '서비스 가용성', target: '99.95%', actual: '99.98%', numeric_value: 99.98, status: '달성'}},
        {{name: '평균 복구시간(MTTR)', target: '15분', actual: '11분', numeric_value: 11, status: '달성'}},
        {{name: '보안 취약점 조치율', target: '100%', actual: '100%', numeric_value: 100, status: '달성'}},
        {{name: '백업 복구 성공률', target: '100%', actual: '[제안사 확인 필요]', numeric_value: 95, status: '실측 대기'}}
      ]);
      const rows = srcMetrics.map(function(r) {{
        const m = String(r.numeric_value != null ? r.numeric_value : (r.actual || r.target || '0')).match(/\\d+(?:\\.\\d+)?/);
        return {{name: r.name || r.metric || '', val: m ? Number(m[0]) : 0, target: r.target || '', actual: r.actual || '', status: r.status || ''}};
      }});
      renderD3BarChart(stage, s.chart_title || 'EVM / SLA 정량 지표', rows, 'val', 'name', pal, pal.accent_secondary || pal.accent);
    }} else if (arch === 'raid_matrix_2x2') {{
      const items = s.items || s.risks || [];
      const g2 = document.createElement('div');
      g2.className = 'grid-2';
      const left = document.createElement('div');
      const right = document.createElement('div');
      right.className = 'card';
      right.innerHTML = '<h3>위험 완화 및 검증 대장</h3><table><thead><tr><th>ID</th><th>내용</th><th>완화조치</th><th>검증</th></tr></thead><tbody>' +
        items.map(function(it) {{ return '<tr><td>' + esc(it.id) + '</td><td>' + esc(it.title) + '</td><td>' + esc(it.mitigation) + '</td><td>' + esc(it.verification) + '</td></tr>'; }}).join('') +
        '</tbody></table>';
      g2.appendChild(left);
      g2.appendChild(right);
      stage.appendChild(g2);
      renderD3RaidMatrix(left, items, pal);
    }} else if (arch === 'requirement_bento') {{
      const req = s.requirement || (s.requirements && s.requirements[0]) || s;
      const g2 = document.createElement('div');
      g2.className = 'grid-2';
      const zones = [
        ['01 요구사항 이해', req.understanding],
        ['02 제안 전략', req.strategy],
        ['03 적용 기술 및 방법론', req.methodology],
        ['04 단계별 수행절차', req.process],
        ['05 핵심 산출물', req.deliverables],
        ['06 담당 역할 및 책임', req.rnr],
        ['07 검증 및 완료 기준', req.verification],
        ['08 대응 근거 및 기대효과', req.evidence],
      ];
      g2.innerHTML = zones.map(function(z) {{
        return '<div class="card"><h3>' + esc(z[0]) + '</h3><p>' + esc(z[1] || '-') + '</p></div>';
      }}).join('');
      stage.appendChild(g2);
      renderD3SummaryRing(stage, s);
    }} else if (arch === 'evidence_guard_split') {{
      const ver = s.verified_items || s.verified || [];
      const unc = s.unconfirmed_items || s.unconfirmed || [];
      const g2 = document.createElement('div');
      g2.className = 'grid-2';
      g2.innerHTML = '<div class="card"><h3>근거 확인 완료 (VERIFIED)</h3><ul>' +
        ver.map(function(v) {{ return '<li><b>' + esc(v.source || v.source_id || '원문') + '</b>: ' + esc(v.title || v.claim || v) + '</li>'; }}).join('') +
        '</ul></div><div class="card"><h3>[제안사 확인 필요] 분리 항목</h3><ul>' +
        unc.map(function(u) {{ return '<li><b>' + esc(u.item || u.title || u) + '</b> (' + esc(u.required_doc || '증빙 필요') + ')</li>'; }}).join('') +
        '</ul></div>';
      stage.appendChild(g2);
      renderD3SummaryRing(stage, s);
    }} else {{
      const cards = s.pillars || s.layers || s.kpis || [];
      const grid = document.createElement('div');
      grid.className = 'grid-auto';
      grid.innerHTML = cards.map(function(c, i) {{
        const title = c.title || c.name || c.label || ('항목 ' + (i + 1));
        const body = c.summary || c.description || c.value || (Array.isArray(c.components) ? c.components.join(', ') : '');
        return '<div class="card"><h3>' + esc(title) + '</h3><p>' + esc(body) + '</p></div>';
      }}).join('');
      stage.appendChild(grid);
      renderD3SummaryRing(stage, s);
    }}
  }}

  function go(idx) {{
    if (!filtered.length) return;
    currentIdx = Math.max(0, Math.min(filtered.length - 1, Number(idx) || 0));
    renderControls();
    renderCurrentSlide();
  }}

  prevBtn.addEventListener('click', function() {{ go(currentIdx - 1); }});
  nextBtn.addEventListener('click', function() {{ go(currentIdx + 1); }});
  jumpSel.addEventListener('change', function() {{ go(jumpSel.value); }});
  searchInput.addEventListener('input', applyFilter);
  guardFilter.addEventListener('change', applyFilter);
  document.addEventListener('keydown', function(ev) {{
    if (document.activeElement === searchInput) return;
    if (ev.key === 'ArrowRight') go(currentIdx + 1);
    else if (ev.key === 'ArrowLeft') go(currentIdx - 1);
    else if (ev.key === 'Home') go(0);
    else if (ev.key === 'End') go(filtered.length - 1);
  }});

  window.__APEX_V7__ = {{
    getVersionInfo: function() {{
      return {{
        d3: window.d3 ? window.d3.version : null,
        slides: slides.length,
        filtered: filtered.length,
        mode: payload.mode,
        profileId: payload.profile_id,
      }};
    }},
    go: go,
    renderSlide: renderCurrentSlide,
    getSlideIndex: function() {{ return currentIdx; }},
    getMotionClass: function() {{
      const s = filtered[currentIdx];
      return s ? s.motion_class : null;
    }},
    getActiveTokens: function() {{
      const cs = getComputedStyle(stage);
      return {{
        bg: cs.getPropertyValue('--bg').trim(),
        surface: cs.getPropertyValue('--surface').trim(),
        accent: cs.getPropertyValue('--accent').trim(),
        radius: cs.getPropertyValue('--radius').trim(),
        borderW: cs.getPropertyValue('--border-w').trim(),
        chromeStyle: stage.getAttribute('data-chrome-style'),
        profileId: stage.getAttribute('data-profile'),
      }};
    }},
    search: function(q) {{ searchInput.value = q || ''; applyFilter(); return filtered.length; }},
    filterGuard: function(val) {{ guardFilter.value = val || 'ALL'; applyFilter(); return filtered.length; }},
    getSvgCount: function() {{ return document.querySelectorAll('svg').length; }},
  }};

  renderControls();
  renderCurrentSlide();
}})();
</script>
</body>
</html>
"""
    for dot in DOTS:
        if dot in html_doc:
            raise ValueError(f'Prohibited middle dot character detected in generated HTML: {dot!r}')

    out_path = Path(out_html).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(out_path.suffix + '.tmp')
    tmp_path.write_text(html_doc, encoding='utf-8', newline='\n')
    tmp_path.replace(out_path)

    return {
        'status': 'HTML_COMPILED_OFFLINE',
        'html_path': str(out_path),
        'html_sha256': sha(out_path),
        'mode': payload['mode'],
        'profile_id': payload['profile_id'],
        'chrome_style': dna.get('chrome_style'),
        'slide_count': len(payload['slides']),
        'd3_version': vendor['d3_version'],
        'd3_sha256': vendor['d3_sha256'],
        'external_urls': 0,
    }


def _allowed_offline_url(url: str, resource_type: str, doc_uri: str) -> bool:
    return url.startswith(('data:', 'blob:', 'about:')) or (
        resource_type == 'document' and url.split('?')[0].split('#')[0] == doc_uri
    )


def verify_html_3viewports(
    html_path: str | Path,
    out_dir: str | Path,
    *,
    chromium: str | None = None,
) -> dict[str, Any]:
    """Verify standalone HTML across 1440x900, 1024x768, 390x844 using Playwright Chromium."""
    raw_hp = Path(html_path)
    if is_reparse_link(raw_hp):
        raise FileNotFoundError(f'Missing or unsafe HTML file: {raw_hp}')
    hp = raw_hp.resolve()
    if is_reparse_link(hp) or not hp.is_file():
        raise FileNotFoundError(f'Missing or unsafe HTML file: {hp}')
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)

    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        rep = {
            'status': 'PLAYWRIGHT_UNAVAILABLE',
            'html_path': str(hp),
            'reason': f'Playwright import unavailable: {exc}',
            'viewports': {},
            'errors': [],
        }
        save(out_p / 'html_3viewports_report.json', rep)
        return rep

    uri = hp.as_uri()
    exe = find_chromium(chromium)
    errors: list[str] = []
    console_errors: list[str] = []
    page_errors: list[str] = []
    external_requests: list[str] = []
    viewports: dict[str, Any] = {}
    screenshots: dict[str, str] = {}

    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(executable_path=exe, args=['--no-sandbox'])
            ctx = browser.new_context(offline=True, viewport={'width': 1440, 'height': 900})
            page = ctx.new_page()
            page.on('request', lambda r: None if _allowed_offline_url(r.url, r.resource_type, uri) else external_requests.append(r.url))
            page.on('console', lambda m: console_errors.append(m.text) if m.type == 'error' else None)
            page.on('pageerror', lambda e: page_errors.append(str(e)))

            try:
                page.goto(uri, wait_until='load', timeout=25000)
                page.wait_for_selector('#slide-stage', timeout=5000)
                ver = page.evaluate('window.__APEX_V7__.getVersionInfo()')
                if ver.get('d3') != '7.9.2':
                    errors.append(f'Unexpected D3 version in browser: {ver.get("d3")}')

                slide_count = int(ver.get('slides') or 0)
                for vw, vh in ((1440, 900), (1024, 768), (390, 844)):
                    page.set_viewport_size({'width': vw, 'height': vh})
                    page.wait_for_timeout(50)
                    vp_key = f'{vw}x{vh}'
                    slide_metrics: list[dict[str, Any]] = []
                    for idx in range(slide_count):
                        page.evaluate(f'window.__APEX_V7__.go({idx})')
                        page.wait_for_timeout(30)
                        m = page.evaluate(
                            """() => ({
                                scrollWidth: document.documentElement.scrollWidth,
                                innerWidth: window.innerWidth,
                                horizOk: document.documentElement.scrollWidth <= window.innerWidth + 1,
                                svgCount: document.querySelectorAll('svg').length,
                                stageTextLen: (document.getElementById('slide-stage')?.innerText || '').trim().length,
                            })"""
                        )
                        if not m['horizOk']:
                            errors.append(f'{vp_key} S{idx + 1}: horizontal overflow ({m["scrollWidth"]} > {m["innerWidth"]})')
                        if m['svgCount'] < 1:
                            errors.append(f'{vp_key} S{idx + 1}: expected >= 1 <svg> rendered by D3')
                        slide_metrics.append({'slide': idx + 1, **m})

                    page.evaluate('window.__APEX_V7__.go(0)')
                    page.wait_for_timeout(40)
                    shot = out_p / f'vp_{vp_key}.png'
                    page.screenshot(path=str(shot))
                    screenshots[vp_key] = str(shot)
                    viewports[vp_key] = {
                        'passed': all(x['horizOk'] and x['svgCount'] >= 1 for x in slide_metrics),
                        'max_scroll_width': max((x['scrollWidth'] for x in slide_metrics), default=0),
                        'min_svg_count': min((x['svgCount'] for x in slide_metrics), default=0),
                        'slides': slide_metrics,
                    }

                # Exercise search & traceability filter interactively at 1440x900
                page.set_viewport_size({'width': 1440, 'height': 900})
                after_search = page.evaluate('window.__APEX_V7__.search("__NO_MATCH_V7__")')
                if after_search != 0:
                    errors.append(f'Search filter failed to narrow unmatched query: {after_search}')
                restored = page.evaluate('window.__APEX_V7__.search("")')
                if restored != slide_count:
                    errors.append(f'Search reset failed: {restored} != {slide_count}')
            finally:
                ctx.close()
                browser.close()
    except Exception as exc:
        if 'Executable doesn\'t exist' in str(exc) or 'chromium' in str(exc).lower() and not errors:
            rep = {
                'status': 'PLAYWRIGHT_UNAVAILABLE',
                'html_path': str(hp),
                'reason': f'Chromium launch unavailable: {exc}',
                'viewports': {},
                'errors': [],
            }
            save(out_p / 'html_3viewports_report.json', rep)
            return rep
        errors.append(f'Playwright verification error: {exc}')

    if console_errors:
        errors.append(f'Console errors: {console_errors}')
    if page_errors:
        errors.append(f'Uncaught page errors: {page_errors}')
    if external_requests:
        errors.append(f'External network requests attempted: {external_requests}')

    rep = {
        'status': 'PLAYWRIGHT_3VP_PASS' if not errors else 'PLAYWRIGHT_3VP_FAIL',
        'html_path': str(hp),
        'html_sha256': sha(hp),
        'd3_version': '7.9.2',
        'viewports': viewports,
        'screenshots': screenshots,
        'console_errors': console_errors,
        'page_errors': page_errors,
        'external_requests': external_requests,
        'errors': errors,
    }
    save(out_p / 'html_3viewports_report.json', rep)
    return rep


# ---------------------------------------------------------------------------
# CLI Entry Point
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='APEX V7.0.0 Visual Render Bridge CLI')
    sub = parser.add_subparsers(dest='cmd', required=True)

    p_comp = sub.add_parser('compose-pptx', help='Compose diverse multi-pattern PPTX from JSON slide specs')
    p_comp.add_argument('specs_json', type=Path)
    p_comp.add_argument('--out-pptx', type=Path, required=True)
    p_comp.add_argument('--template-pptx', type=Path)
    p_comp.add_argument('--deck-title', default='')

    p_aud = sub.add_parser('audit-pptx', help='Run real visual + Hamming diversity audit on PPTX')
    p_aud.add_argument('pptx', type=Path)
    p_aud.add_argument('--out-dir', type=Path, required=True)
    p_aud.add_argument('--no-render', action='store_true')

    p_html = sub.add_parser('build-html', help='Compile standalone offline D3 v7.9.2 interactive HTML')
    p_html.add_argument('payload_json', type=Path)
    p_html.add_argument('--out-html', type=Path, required=True)
    p_html.add_argument('--mode', default='proposal')

    p_vp = sub.add_parser('verify-html', help='Verify HTML across 1440x900, 1024x768, 390x844')
    p_vp.add_argument('html', type=Path)
    p_vp.add_argument('--out-dir', type=Path, required=True)

    args = parser.parse_args(argv)
    if args.cmd == 'compose-pptx':
        specs = json.loads(args.specs_json.read_text(encoding='utf-8'))
        if isinstance(specs, dict):
            specs = specs.get('slides', [])
        res = compose_diverse_deck_pptx(specs, args.out_pptx, template_pptx=args.template_pptx, deck_title=args.deck_title)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == 'audit-pptx':
        res = audit_deck_visual_and_diversity(args.pptx, args.out_dir, run_render=not args.no_render)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['status'] == 'VISUAL_RENDER_VERIFIED' else 2
    if args.cmd == 'build-html':
        payload = json.loads(args.payload_json.read_text(encoding='utf-8'))
        res = build_v7_interactive_html(payload, args.out_html, mode=args.mode)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == 'verify-html':
        res = verify_html_3viewports(args.html, args.out_dir)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['status'] == 'PLAYWRIGHT_3VP_PASS' else 2
    return 2


if __name__ == '__main__':
    raise SystemExit(main())
