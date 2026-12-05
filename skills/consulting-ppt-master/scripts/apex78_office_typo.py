"""Advanced Korean/Japanese Typography Engine and Real Windows Office COM Automation.

Covers:
- Language-conditional Pretendard dependency resolution (UPG-046)
- Run-level multilingual script splitting and explicit OOXML a:latin/a:ea/a:cs emission (UPG-047)
- Exact glyph advance-width measurement via fontTools + PIL.ImageFont (UPG-048)
- Korean-aware line wrapping preventing orphan 1-char particles and number+unit splits (UPG-049)
- Customer CI font exception manifest & PDF embedded-font/fallback detector (UPG-050, UPG-070, UPG-082)
- Real Windows Microsoft PowerPoint & Excel COM automation via DispatchEx with strict
  lifecycle cleanup and zero leftover zombie processes (P1-06, P1-07, P1-10, UPG-063..065, UPG-097)
"""
from __future__ import annotations

import collections
import ctypes
import ctypes.wintypes as wt
import functools
import gc
import io
import json
import re
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_xml_fromstring
from fontTools.ttLib import TTFont
from lxml import etree as ET
from PIL import Image, ImageFont

from apex56_integrity import sha
from apex_platform import find_libreoffice, find_pretendard_dir

PRETENDARD_WEIGHTS: dict[int, str] = {
    100: 'Thin',
    300: 'Light',
    400: 'Regular',
    500: 'Medium',
    600: 'SemiBold',
    700: 'Bold',
    900: 'Black',
}
PRETENDARD_FAMILIES: tuple[str, ...] = ('Pretendard', 'Pretendard JP')

HANGUL_RE = re.compile(r'[\uac00-\ud7af\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\ud7b0-\ud7ff]')
KANA_RE = re.compile(r'[\u3040-\u309f\u30a0-\u30ff\u31f0-\u31ff\uff65-\uff9f]')
CJK_RE = re.compile(r'[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]')
LATIN_RE = re.compile(r'[A-Za-z0-9\u00c0-\u024f]')

ORPHAN_PARTICLES: frozenset[str] = frozenset({
    '을', '를', '이', '가', '은', '는', '에', '의', '와', '과', '도', '로', '만', '및', '등',
})
NUMBER_TOKEN_RE = re.compile(r'^[+-]?\d[\d,]*(?:\.\d+)?$')
UNIT_TOKENS: frozenset[str] = frozenset({
    '원', '천원', '백만원', '만원', '억원', '조원',
    '%', '%p', 'bp',
    '건', '명', '개', '종', '장', '배', '위', '차', '회',
    '년', '개월', '일', '시간', '분', '초', 'ms', 's', 'min', 'h',
    'kb', 'mb', 'gb', 'tb', 'km',
})

DEFAULT_FORBIDDEN_FALLBACKS: frozenset[str] = frozenset({
    'notosanscjk', 'notosanscjkkr', 'notosanscjkjp', 'notosanskr', 'notosansjp',
    'batang', 'batangche', 'gulim', 'gulimche', 'dotum', 'dotumche',
    'arial', 'arialmt', 'timesnewroman', 'timesnewromanpsmt',
    'malgungothic', 'malgun', 'liberationsans', 'dejavusans',
})

# PowerPoint & Excel COM constants
PP_ALERTS_NONE = 1
PP_SAVE_AS_OPENXML = 24
PP_SAVE_AS_PDF = 32
PP_FIXED_FORMAT_PDF = 2
PP_FIXED_FORMAT_INTENT_SCREEN = 1
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

ANIMATION_EFFECTS: dict[str, int] = {
    'Fade': 10,
    'Wipe': 22,
    'Fly': 2,
}
ANIMATION_EFFECT_NAMES: dict[int, str] = {v: k for k, v in ANIMATION_EFFECTS.items()}

ANIMATION_TRIGGERS: dict[str, int] = {
    'OnClick': 1,
    'WithPrevious': 2,
    'AfterPrevious': 3,
}
ANIMATION_TRIGGER_NAMES: dict[int, str] = {v: k for k, v in ANIMATION_TRIGGERS.items()}

EXCEL_ERROR_TOKENS: frozenset[str] = frozenset({
    '#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#SPILL!', '#CALC!',
})

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'


def _require(cond: bool, msg: str) -> None:
    if not cond:
        raise ValueError(msg)


def _norm_font_key(name: str) -> str:
    return re.sub(r'[^a-z0-9]', '', str(name or '').lower())


def _strip_pdf_subset_tag(name: str) -> str:
    return re.sub(r'^[A-Z]{6}\+', '', str(name or '').strip())


def _extract_texts(texts_or_deck: Any) -> list[str]:
    """Extract all authored text strings from a string, list, or deck/scene dict."""
    if isinstance(texts_or_deck, str):
        return [texts_or_deck]
    if isinstance(texts_or_deck, (list, tuple)):
        out: list[str] = []
        for item in texts_or_deck:
            out.extend(_extract_texts(item))
        return out
    if isinstance(texts_or_deck, dict):
        out = []
        for k, v in texts_or_deck.items():
            if k in ('id', 'schema', 'font', 'lang', 'locale', 'layer', 'type', 'asset', 'path', 'sha256'):
                continue
            out.extend(_extract_texts(v))
        return out
    return []


# ---------------------------------------------------------------------------
# 1) Language-conditional Pretendard dependency resolver (UPG-046)
# ---------------------------------------------------------------------------

def detect_deck_languages(texts_or_deck: Any, lang: str | None = None) -> dict[str, Any]:
    """Detect whether a deck/text requires Korean-only (7 weights) or Japanese/mixed weights (14 weights)."""
    explicit = lang
    if explicit is None and isinstance(texts_or_deck, dict):
        explicit = texts_or_deck.get('lang') or texts_or_deck.get('locale')
    texts = _extract_texts(texts_or_deck)
    combined = '\n'.join(texts)

    ko_count = len(HANGUL_RE.findall(combined))
    kana_count = len(KANA_RE.findall(combined))
    cjk_count = len(CJK_RE.findall(combined))
    latin_count = len(LATIN_RE.findall(combined))

    has_ko = ko_count > 0
    has_ja = (kana_count + cjk_count) > 0

    if explicit is not None:
        exp = str(explicit).strip().lower()
        _require(exp in ('ko', 'ja', 'ko+ja', 'mixed'), f'unsupported language hint: {explicit}')
        if exp == 'mixed':
            exp = 'ko+ja'
        # Fail-safe: never downgrade if Japanese glyphs are actually present in text.
        if exp == 'ko' and has_ja:
            mode = 'ko+ja'
        elif exp == 'ja' and has_ko:
            mode = 'ko+ja'
        else:
            mode = exp
    else:
        if has_ko and has_ja:
            mode = 'ko+ja'
        elif has_ja:
            mode = 'ja'
        else:
            mode = 'ko'

    if mode == 'ko':
        required_families = ('Pretendard',)
    elif mode == 'ja':
        required_families = ('Pretendard JP',)
    else:
        required_families = ('Pretendard', 'Pretendard JP')

    return {
        'language_mode': mode,
        'required_families': list(required_families),
        'required_weight_count': len(required_families) * len(PRETENDARD_WEIGHTS),
        'counts': {
            'hangul': ko_count,
            'kana': kana_count,
            'cjk': cjk_count,
            'latin': latin_count,
        },
    }


def scan_pretendard_directory(font_dir: str | Path | None = None) -> tuple[dict[tuple[str, int], dict[str, Any]], list[str]]:
    """Scan a directory for static Pretendard and Pretendard JP OTF/TTF font files."""
    resolved = str(font_dir) if font_dir is not None else (find_pretendard_dir() or '')
    if not resolved or not Path(resolved).is_dir():
        return {}, ['Pretendard font directory does not exist']

    root = Path(resolved).resolve()
    found: dict[tuple[str, int], dict[str, Any]] = {}
    errors: list[str] = []

    for path in sorted(root.rglob('*')):
        if path.suffix.lower() not in ('.otf', '.ttf'):
            continue
        try:
            with TTFont(path, lazy=True) as tt:
                if 'fvar' in tt:
                    continue
                name_tbl = tt['name']
                family = name_tbl.getDebugName(16) or name_tbl.getDebugName(1) or ''
                weight = int(tt['OS/2'].usWeightClass)
                if family not in PRETENDARD_FAMILIES or weight not in PRETENDARD_WEIGHTS:
                    continue
                cmap = tt.getBestCmap() or {}
                probe = '가나다ABC123' if family == 'Pretendard' else '日本語あいうABC123'
                if not all(ord(ch) in cmap for ch in probe):
                    continue
                key = (family, weight)
                if key in found:
                    errors.append(f'duplicate static face: {family} {weight}')
                    continue
                found[key] = {
                    'family': family,
                    'weight': weight,
                    'weight_name': PRETENDARD_WEIGHTS[weight],
                    'office_face': name_tbl.getDebugName(1) or family,
                    'full_name': name_tbl.getDebugName(4) or '',
                    'postscript': name_tbl.getDebugName(6) or '',
                    'path': str(path.resolve()),
                    'sha256': sha(path),
                }
        except Exception:
            continue
    return found, errors


def resolve_pretendard_dependencies(
    texts_or_deck: Any,
    font_dir: str | Path | None = None,
    lang: str | None = None,
) -> dict[str, Any]:
    """Resolve required static Pretendard weights conditionally by detected deck language."""
    lang_info = detect_deck_languages(texts_or_deck, lang=lang)
    inv, scan_errors = scan_pretendard_directory(font_dir)
    missing: list[str] = []
    faces: list[dict[str, Any]] = []

    for fam in lang_info['required_families']:
        for w, wname in sorted(PRETENDARD_WEIGHTS.items()):
            entry = inv.get((fam, w))
            if entry is None:
                missing.append(f'{fam} {wname} ({w})')
            else:
                faces.append(entry)

    errors = list(scan_errors) + [f'missing required font weight: {m}' for m in missing]
    return {
        'status': 'PASS' if not errors else 'BLOCKED',
        'language_mode': lang_info['language_mode'],
        'required_families': lang_info['required_families'],
        'required_count': lang_info['required_weight_count'],
        'found_count': len(faces),
        'faces': faces,
        'missing': missing,
        'errors': errors,
        'counts': lang_info['counts'],
    }


def get_pretendard_font_path(
    weight: int = 400,
    family: str = 'Pretendard',
    font_dir: str | Path | None = None,
) -> str:
    """Return resolved file path for a specific Pretendard family and weight."""
    _require(family in PRETENDARD_FAMILIES, f'unsupported family: {family}')
    _require(weight in PRETENDARD_WEIGHTS, f'unsupported Pretendard weight: {weight}')
    inv, errors = scan_pretendard_directory(font_dir)
    if (family, weight) not in inv:
        detail = '; '.join(errors) if errors else 'weight not found'
        raise FileNotFoundError(f'Missing {family} {PRETENDARD_WEIGHTS[weight]} ({weight}): {detail}')
    return inv[(family, weight)]['path']


# ---------------------------------------------------------------------------
# 2) Run-level multilingual script splitter & OOXML font emitter (UPG-047)
# ---------------------------------------------------------------------------

def _classify_char_script(ch: str) -> str:
    if HANGUL_RE.match(ch):
        return 'ko'
    if KANA_RE.match(ch) or CJK_RE.match(ch):
        return 'ja'
    if ch.isspace():
        return 'ws'
    if ord(ch) < 128 or ('\u00c0' <= ch <= '\u024f'):
        return 'latin'
    return 'ko'


def split_multilingual_runs(
    text: str,
    *,
    font_family: str = 'Pretendard',
    jp_family: str = 'Pretendard JP',
    default_ea: str | None = None,
) -> list[dict[str, str]]:
    """Split text into script-homogeneous runs ('ko', 'ja', 'latin') with OOXML font assignments.

    Guarantees lossless concatenation: ``''.join(r['text'] for r in runs) == text``.
    """
    _require(isinstance(text, str), 'text must be a string')
    if not text:
        return []

    raw_classes = [_classify_char_script(ch) for ch in text]
    # Attach whitespace to neighboring script to prevent single-space runs.
    resolved: list[str] = []
    for idx, cls in enumerate(raw_classes):
        if cls != 'ws':
            resolved.append(cls)
            continue
        if resolved:
            resolved.append(resolved[-1])
        else:
            nxt = next((c for c in raw_classes[idx + 1:] if c != 'ws'), 'latin')
            resolved.append(nxt)

    has_ja = ('ja' in resolved) or (default_ea == 'ja')
    default_ea_font = jp_family if has_ja else font_family

    runs: list[dict[str, str]] = []
    cur_script = resolved[0]
    buf = [text[0]]

    def flush(script: str, chunk: str) -> None:
        if script == 'ja':
            latin_f, ea_f, cs_f = jp_family, jp_family, jp_family
        elif script == 'ko':
            latin_f, ea_f, cs_f = font_family, font_family, font_family
        else:
            latin_f, ea_f, cs_f = font_family, default_ea_font, font_family
        runs.append({
            'text': chunk,
            'script': script,
            'latin_font': latin_f,
            'ea_font': ea_f,
            'cs_font': cs_f,
        })

    for ch, sc in zip(text[1:], resolved[1:]):
        if sc == cur_script:
            buf.append(ch)
        else:
            flush(cur_script, ''.join(buf))
            cur_script = sc
            buf = [ch]
    flush(cur_script, ''.join(buf))
    return runs


def emit_run_ooxml_fonts(run: Any, latin_font: str, ea_font: str, cs_font: str) -> None:
    """Write explicit non-duplicated a:latin, a:ea, and a:cs typefaces on an OOXML run."""
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement

    run.font.name = latin_font
    rpr = run._r.get_or_add_rPr()

    for tag in ('a:latin', 'a:ea', 'a:cs'):
        for existing in list(rpr.findall(qn(tag))):
            rpr.remove(existing)

    # Maintain DrawingML CT_TextCharacterProperties child ordering before sym/hlink/rtl/extLst.
    tail_tags = {qn('a:sym'), qn('a:hlinkClick'), qn('a:hlinkMouseOver'), qn('a:rtl'), qn('a:extLst')}
    insert_idx = len(rpr)
    for idx, child in enumerate(rpr):
        if child.tag in tail_tags:
            insert_idx = idx
            break

    for offset, (tag, face) in enumerate((('a:latin', latin_font), ('a:ea', ea_font), ('a:cs', cs_font))):
        el = OxmlElement(tag)
        el.set('typeface', face)
        rpr.insert(insert_idx + offset, el)


def apply_multilingual_runs(
    paragraph: Any,
    text: str,
    *,
    font_family: str = 'Pretendard',
    jp_family: str = 'Pretendard JP',
    size_pt: float | None = None,
    bold: bool | None = None,
    color_hex: str | None = None,
    default_ea: str | None = None,
) -> list[dict[str, str]]:
    """Populate a python-pptx paragraph with script-split runs and explicit OOXML font bindings."""
    from pptx.dml.color import RGBColor
    from pptx.util import Pt

    runs = split_multilingual_runs(
        text,
        font_family=font_family,
        jp_family=jp_family,
        default_ea=default_ea,
    )
    for spec in runs:
        run = paragraph.add_run()
        run.text = spec['text']
        if size_pt is not None:
            run.font.size = Pt(size_pt)
        if bold is not None:
            run.font.bold = bool(bold)
        if color_hex is not None:
            run.font.color.rgb = RGBColor.from_string(color_hex.lstrip('#'))
        emit_run_ooxml_fonts(run, spec['latin_font'], spec['ea_font'], spec['cs_font'])
    return runs


# ---------------------------------------------------------------------------
# 3) Exact glyph advance-width measurement (UPG-048)
# ---------------------------------------------------------------------------

@functools.lru_cache(maxsize=32)
def _cached_font_metrics(font_path: str) -> tuple[int, dict[int, str], dict[str, tuple[int, int]]]:
    with TTFont(font_path, lazy=True) as tt:
        upm = int(tt['head'].unitsPerEm)
        cmap = dict(tt.getBestCmap() or {})
        hmtx = dict(tt['hmtx'].metrics)
    return upm, cmap, hmtx


@functools.lru_cache(maxsize=64)
def _cached_pil_font(font_path: str, size_px: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(font_path, size_px)


def measure_text_metrics(
    text: str,
    font_path: str | Path,
    size_pt: float,
    dpi: float = 96.0,
) -> dict[str, Any]:
    """Measure exact glyph advance width using both fontTools hmtx and PIL.ImageFont."""
    _require(isinstance(text, str), 'text must be a string')
    _require(isinstance(size_pt, (int, float)) and size_pt > 0, 'size_pt must be > 0')
    _require(isinstance(dpi, (int, float)) and dpi > 0, 'dpi must be > 0')
    fp = str(Path(font_path).resolve())
    _require(Path(fp).is_file(), f'font file not found: {font_path}')

    upm, cmap, hmtx = _cached_font_metrics(fp)
    missing_glyphs: list[str] = []
    total_units = 0
    for ch in text:
        gname = cmap.get(ord(ch))
        if gname is None:
            if not ch.isspace():
                missing_glyphs.append(ch)
            gname = '.notdef'
        adv, _ = hmtx.get(gname, hmtx.get('.notdef', (upm // 2, 0)))
        total_units += adv

    ft_pt = (total_units / upm) * float(size_pt)
    ft_px = ft_pt * (float(dpi) / 72.0)

    size_px = float(size_pt) * (float(dpi) / 72.0)
    pil_font = _cached_pil_font(fp, size_px)
    pil_px = float(pil_font.getlength(text)) if text else 0.0
    pil_bbox = list(pil_font.getbbox(text)) if text else [0, 0, 0, 0]

    return {
        'text': text,
        'font_path': fp,
        'size_pt': float(size_pt),
        'dpi': float(dpi),
        'fonttools_advance_pt': round(ft_pt, 4),
        'fonttools_advance_px': round(ft_px, 4),
        'pil_advance_px': round(pil_px, 4),
        'pil_bbox': pil_bbox,
        'advance_px': round(max(ft_px, pil_px), 4),
        'missing_glyphs': sorted(set(missing_glyphs)),
    }


# ---------------------------------------------------------------------------
# 4) Korean-aware line wrapper (UPG-049)
# ---------------------------------------------------------------------------

def _is_unit_token(tok: str) -> bool:
    stripped = tok.rstrip('.,;:!?)')
    return stripped in UNIT_TOKENS or stripped.lower() in UNIT_TOKENS


def _is_orphan_particle(tok: str) -> bool:
    stripped = tok.rstrip('.,;:!?)')
    return stripped in ORPHAN_PARTICLES


def _tokenize_korean_clusters(paragraph: str) -> list[str]:
    """Group space-separated tokens so numbers stay bound to units and 1-char particles do not orphan."""
    raw = [t for t in paragraph.split(' ') if t]
    if not raw:
        return ['']

    clusters: list[str] = []
    i = 0
    while i < len(raw):
        tok = raw[i]
        # Bind number + following unit (e.g., "100" + "억원", "24" + "%")
        if i + 1 < len(raw) and NUMBER_TOKEN_RE.match(tok) and _is_unit_token(raw[i + 1]):
            clusters.append(tok + ' ' + raw[i + 1])
            i += 2
            continue
        # Bind 1-char Korean particle to preceding cluster
        if clusters and _is_orphan_particle(tok):
            clusters[-1] = clusters[-1] + ' ' + tok
            i += 1
            continue
        clusters.append(tok)
        i += 1
    return clusters


def _break_overlong_cluster(
    cluster: str,
    max_width_px: float,
    font_path: str,
    size_pt: float,
    dpi: float,
) -> list[str]:
    """Safely break an overlong single cluster while respecting number+unit and particle-orphan guards."""
    if measure_text_metrics(cluster, font_path, size_pt, dpi)['advance_px'] <= max_width_px:
        return [cluster]

    # Identify protected character spans (number+unit, trailing 1-char particle)
    n = len(cluster)
    no_break_after: set[int] = set()
    for m in re.finditer(r'[+-]?\d[\d,]*(?:\.\d+)?\s*(?:원|천원|백만원|만원|억원|조원|%p?|bp|건|명|개|종|장|년|개월|일|시간|분|초|ms|KB|MB|GB|TB|km|[가-힣]+)?', cluster):
        for idx in range(m.start(), m.end() - 1):
            no_break_after.add(idx)

    # Protect last character before a trailing 1-char particle (attached or spaced)
    stripped_end = cluster.rstrip('.,;:!?)')
    if len(stripped_end) >= 2 and stripped_end[-1] in ORPHAN_PARTICLES and not stripped_end[-2].isspace():
        no_break_after.add(len(stripped_end) - 2)
        for idx in range(len(stripped_end) - 1, n - 1):
            no_break_after.add(idx)

    lines: list[str] = []
    start = 0
    while start < n:
        best_end = start + 1
        for end in range(start + 1, n + 1):
            if end < n and (end - 1) in no_break_after:
                continue
            seg = cluster[start:end]
            w = measure_text_metrics(seg, font_path, size_pt, dpi)['advance_px']
            if w <= max_width_px:
                best_end = end
            elif end > start + 1:
                break
        if best_end < n and (best_end - 1) in no_break_after:
            # Advance to next legal breakpoint so protected span stays unbroken
            while best_end < n and (best_end - 1) in no_break_after:
                best_end += 1
        lines.append(cluster[start:best_end].strip())
        start = best_end
    return [ln for ln in lines if ln]


def _wrap_at_size(
    text: str,
    max_width_px: float,
    font_path: str,
    size_pt: float,
    dpi: float,
) -> tuple[list[str], list[float]]:
    lines: list[str] = []
    widths: list[float] = []
    for para in text.split('\n'):
        if not para.strip():
            lines.append('')
            widths.append(0.0)
            continue
        clusters = _tokenize_korean_clusters(para.strip())
        cur = ''
        for cl in clusters:
            candidate = (cur + ' ' + cl).strip() if cur else cl
            w = measure_text_metrics(candidate, font_path, size_pt, dpi)['advance_px']
            if w <= max_width_px:
                cur = candidate
            else:
                if cur:
                    lines.append(cur)
                    widths.append(measure_text_metrics(cur, font_path, size_pt, dpi)['advance_px'])
                if measure_text_metrics(cl, font_path, size_pt, dpi)['advance_px'] <= max_width_px:
                    cur = cl
                else:
                    parts = _break_overlong_cluster(cl, max_width_px, font_path, size_pt, dpi)
                    for part in parts[:-1]:
                        lines.append(part)
                        widths.append(measure_text_metrics(part, font_path, size_pt, dpi)['advance_px'])
                    cur = parts[-1]
        if cur:
            lines.append(cur)
            widths.append(measure_text_metrics(cur, font_path, size_pt, dpi)['advance_px'])
    return lines, widths


def wrap_korean_text(
    text: str,
    max_width_px: float,
    font_path: str | Path,
    size_pt: float,
    *,
    min_size_pt: float = 10.0,
    max_height_px: float | None = None,
    line_height: float = 1.15,
    dpi: float = 96.0,
) -> dict[str, Any]:
    """Wrap Korean/multilingual text without orphan particles, number+unit splits, or illegibly small fonts."""
    _require(isinstance(text, str), 'text must be a string')
    _require(max_width_px > 0, 'max_width_px must be > 0')
    _require(min_size_pt >= 8.0, 'min_size_pt must be >= 8.0pt for legibility')
    _require(size_pt >= min_size_pt, f'requested size_pt {size_pt} is below minimum legibility {min_size_pt}pt')
    fp = str(Path(font_path).resolve())

    used_size = float(size_pt)
    lines, widths = _wrap_at_size(text, max_width_px, fp, used_size, dpi)
    total_h = len(lines) * used_size * (dpi / 72.0) * line_height
    width_fits = all(w <= max_width_px + 0.5 for w in widths)
    height_fits = True if max_height_px is None else (total_h <= max_height_px + 0.5)

    if max_height_px is not None and not (width_fits and height_fits):
        candidate = float(size_pt) - 0.5
        while candidate >= min_size_pt - 1e-9:
            cand_clamped = max(min_size_pt, round(candidate, 2))
            c_lines, c_widths = _wrap_at_size(text, max_width_px, fp, cand_clamped, dpi)
            c_h = len(c_lines) * cand_clamped * (dpi / 72.0) * line_height
            lines, widths, used_size, total_h = c_lines, c_widths, cand_clamped, c_h
            width_fits = all(w <= max_width_px + 0.5 for w in widths)
            height_fits = c_h <= max_height_px + 0.5
            if width_fits and height_fits:
                break
            if cand_clamped <= min_size_pt:
                break
            candidate -= 0.5

    fits = width_fits and height_fits
    return {
        'lines': lines,
        'text': '\n'.join(lines),
        'size_pt': used_size,
        'min_size_pt': float(min_size_pt),
        'line_widths_px': [round(w, 2) for w in widths],
        'max_width_px': float(max_width_px),
        'total_height_px': round(total_h, 2),
        'fits': fits,
        'overflow': not fits,
    }


# ---------------------------------------------------------------------------
# 5) Customer CI font manifest validator & PDF font/fallback detector
# ---------------------------------------------------------------------------

def validate_ci_font_manifest(manifest: dict[str, Any]) -> dict[str, Any]:
    """Validate a customer CI font exception manifest (apex-ci-font-manifest-v1)."""
    _require(isinstance(manifest, dict), 'CI font manifest must be a dict')
    _require(manifest.get('schema') == 'apex-ci-font-manifest-v1', 'invalid CI font manifest schema')
    cust = manifest.get('customer_id')
    _require(isinstance(cust, str) and bool(cust.strip()), 'customer_id required')
    entries = manifest.get('approved_ci_fonts')
    _require(isinstance(entries, list), 'approved_ci_fonts must be a list')

    approved_keys: set[str] = set()
    approved_prefixes: list[str] = []
    for idx, entry in enumerate(entries):
        _require(isinstance(entry, dict), f'approved_ci_fonts[{idx}] must be a dict')
        fam = entry.get('family')
        reason = entry.get('reason')
        approver = entry.get('approved_by')
        _require(isinstance(fam, str) and bool(fam.strip()), f'approved_ci_fonts[{idx}].family required')
        _require(isinstance(reason, str) and bool(reason.strip()), f'approved_ci_fonts[{idx}].reason required')
        _require(isinstance(approver, str) and bool(approver.strip()), f'approved_ci_fonts[{idx}].approved_by required')

        norm_fam = _norm_font_key(fam)
        _require(
            norm_fam not in DEFAULT_FORBIDDEN_FALLBACKS,
            f'forbidden fallback font cannot be declared as CI font: {fam}',
        )
        approved_keys.add(norm_fam)

        prefixes = entry.get('postscript_prefixes') or [fam]
        _require(isinstance(prefixes, list) and prefixes, f'approved_ci_fonts[{idx}].postscript_prefixes invalid')
        for pref in prefixes:
            _require(isinstance(pref, str) and bool(pref.strip()), 'empty postscript prefix')
            norm_pref = _norm_font_key(pref)
            _require(
                norm_pref not in DEFAULT_FORBIDDEN_FALLBACKS,
                f'forbidden fallback prefix cannot be declared as CI font: {pref}',
            )
            approved_prefixes.append(norm_pref)

    extra_forbidden = {_norm_font_key(x) for x in manifest.get('forbidden_fallbacks', []) if str(x).strip()}
    return {
        'status': 'VALID',
        'customer_id': cust.strip(),
        'allow_pretendard': bool(manifest.get('allow_pretendard', True)),
        'approved_keys': sorted(approved_keys),
        'approved_prefixes': sorted(set(approved_prefixes)),
        'forbidden_keys': sorted(DEFAULT_FORBIDDEN_FALLBACKS | extra_forbidden),
    }


def _classify_observed_font(
    font_name: str,
    ci_policy: dict[str, Any] | None,
) -> str:
    clean = _norm_font_key(_strip_pdf_subset_tag(font_name))
    if not clean:
        return 'unknown'
    forbidden = set(ci_policy['forbidden_keys']) if ci_policy else set(DEFAULT_FORBIDDEN_FALLBACKS)
    for fkey in forbidden:
        if fkey in clean:
            return 'forbidden_fallback'
    allow_pretendard = ci_policy['allow_pretendard'] if ci_policy else True
    if allow_pretendard and clean.startswith('pretendard'):
        return 'pretendard'
    if ci_policy:
        for pref in ci_policy['approved_prefixes']:
            if clean == pref or clean.startswith(pref):
                return 'ci_approved'
        if clean in ci_policy['approved_keys']:
            return 'ci_approved'
    return 'undeclared'


def inspect_pdf_fonts(
    pdf_path: str | Path,
    ci_manifest: dict[str, Any] | None = None,
    required_language: str | None = None,
) -> dict[str, Any]:
    """Inspect embedded and span fonts in a PDF, allowing Pretendard/CI fonts and blocking fallbacks."""
    import fitz

    pdf = Path(pdf_path).resolve()
    _require(pdf.is_file(), f'PDF not found: {pdf_path}')
    ci_policy = validate_ci_font_manifest(ci_manifest) if ci_manifest is not None else None

    embedded_fonts: set[str] = set()
    span_fonts: set[str] = set()
    pretendard_fonts: set[str] = set()
    ci_approved_fonts: set[str] = set()
    forbidden_fallbacks: set[str] = set()
    undeclared_fonts: set[str] = set()
    missing_glyph_spans: list[dict[str, Any]] = []
    all_text_parts: list[str] = []

    with fitz.open(pdf) as doc:
        page_count = len(doc)
        for pno, page in enumerate(doc, 1):
            for f_info in page.get_fonts(full=True):
                raw_name = str(f_info[3] or '').strip()
                if raw_name:
                    embedded_fonts.add(_strip_pdf_subset_tag(raw_name))
            for blk in page.get_text('dict').get('blocks', []):
                for line in blk.get('lines', []):
                    for sp in line.get('spans', []):
                        fname = _strip_pdf_subset_tag(sp.get('font', ''))
                        txt = str(sp.get('text', ''))
                        if txt:
                            all_text_parts.append(txt)
                        if fname:
                            span_fonts.add(fname)
                        if '\ufffd' in txt or '\u25a1' in txt:
                            missing_glyph_spans.append({'page': pno, 'font': fname, 'text': txt})
            for tr in page.get_texttrace():
                fname = _strip_pdf_subset_tag(tr.get('font', ''))
                if fname:
                    span_fonts.add(fname)

    all_observed = sorted(embedded_fonts | span_fonts)
    for fname in all_observed:
        cls = _classify_observed_font(fname, ci_policy)
        if cls == 'pretendard':
            pretendard_fonts.add(fname)
        elif cls == 'ci_approved':
            ci_approved_fonts.add(fname)
        elif cls == 'forbidden_fallback':
            forbidden_fallbacks.add(fname)
        else:
            undeclared_fonts.add(fname)

    errors: list[str] = []
    if forbidden_fallbacks:
        errors.append('forbidden fallback fonts detected: ' + ', '.join(sorted(forbidden_fallbacks)))
    if undeclared_fonts:
        errors.append('undeclared non-CI fonts detected: ' + ', '.join(sorted(undeclared_fonts)))
    if missing_glyph_spans:
        errors.append(f'missing glyph placeholders detected ({len(missing_glyph_spans)} spans)')

    combined_text = '\n'.join(all_text_parts)
    if required_language in ('ja', 'ko+ja') and (KANA_RE.search(combined_text) or CJK_RE.search(combined_text)):
        if embedded_fonts and not any('pretendardjp' in _norm_font_key(f) for f in all_observed) and not ci_approved_fonts:
            errors.append('Japanese/mixed text requires Pretendard JP or approved CI JP font')

    return {
        'status': 'PASS' if not errors else 'BLOCKED',
        'pdf_path': str(pdf),
        'page_count': page_count,
        'embedded_fonts': sorted(embedded_fonts),
        'span_fonts': sorted(span_fonts),
        'pretendard_fonts': sorted(pretendard_fonts),
        'ci_approved_fonts': sorted(ci_approved_fonts),
        'forbidden_fallbacks': sorted(forbidden_fallbacks),
        'undeclared_fonts': sorted(undeclared_fonts),
        'missing_glyph_spans': missing_glyph_spans,
        'errors': errors,
    }


# ---------------------------------------------------------------------------
# 6) Windows Process Snapshot & COM Lifecycle Safety Helpers
# ---------------------------------------------------------------------------

class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ('dwSize', wt.DWORD),
        ('cntUsage', wt.DWORD),
        ('th32ProcessID', wt.DWORD),
        ('th32DefaultHeapID', ctypes.c_void_p),
        ('th32ModuleID', wt.DWORD),
        ('cntThreads', wt.DWORD),
        ('th32ParentProcessID', wt.DWORD),
        ('pcPriClassBase', wt.LONG),
        ('dwFlags', wt.DWORD),
        ('szExeFile', wt.WCHAR * 260),
    ]


def list_office_pids(exe_names: tuple[str, ...] = ('POWERPNT.EXE', 'EXCEL.EXE')) -> dict[int, str]:
    """Return currently running Windows Office process PIDs via Toolhelp32 snapshot."""
    targets = {n.upper() for n in exe_names}
    k32 = ctypes.windll.kernel32
    snap = k32.CreateToolhelp32Snapshot(0x00000002, 0)
    if snap == ctypes.c_void_p(-1).value:
        return {}
    found: dict[int, str] = {}
    try:
        pe = _PROCESSENTRY32W()
        pe.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
        ok = k32.Process32FirstW(snap, ctypes.byref(pe))
        while ok:
            exe = pe.szExeFile.upper()
            if exe in targets:
                found[int(pe.th32ProcessID)] = exe
            ok = k32.Process32NextW(snap, ctypes.byref(pe))
    finally:
        k32.CloseHandle(snap)
    return found


def _wait_for_pids_exit(pids: set[int], wait_sec: float = 5.0) -> set[int]:
    """Wait briefly for newly launched Office PIDs to finish exiting after Quit()."""
    if not pids:
        return set()
    deadline = time.monotonic() + wait_sec
    remaining = set(pids)
    while remaining and time.monotonic() < deadline:
        live = set(list_office_pids().keys())
        remaining &= live
        if not remaining:
            break
        time.sleep(0.1)
    return remaining


def _terminate_pids(pids: set[int]) -> list[int]:
    """Emergency cleanup ONLY for PIDs spawned by this call that refused to exit."""
    terminated: list[int] = []
    k32 = ctypes.windll.kernel32
    for pid in sorted(pids):
        handle = k32.OpenProcess(0x0001, False, int(pid))
        if handle:
            try:
                if k32.TerminateProcess(handle, 1):
                    terminated.append(pid)
            finally:
                k32.CloseHandle(handle)
    return terminated


# ---------------------------------------------------------------------------
# 7) Real Windows PowerPoint & Excel COM Automation
# ---------------------------------------------------------------------------

def _snapshot_pptx_invariants(pptx_path: Path) -> dict[str, Any]:
    """Extract master/layout media hashes and shape lock invariants from a PPTX package."""
    master_media: dict[str, str] = {}
    master_shapes: dict[str, list[dict[str, Any]]] = {}
    slide_shapes: dict[int, dict[str, dict[str, Any]]] = {}

    with zipfile.ZipFile(pptx_path) as z:
        for name in sorted(z.namelist()):
            if name.startswith('ppt/media/'):
                import hashlib
                master_media[name] = hashlib.sha256(z.read(name)).hexdigest()
            elif re.fullmatch(r'ppt/slideMasters/slideMaster\d+\.xml', name):
                root = safe_xml_fromstring(z.read(name))
                items = []
                for nv in root.iter(f'{{{NS_P}}}cNvPr'):
                    items.append({'id': nv.get('id'), 'name': nv.get('name', '')})
                master_shapes[name] = items

    from pptx import Presentation
    prs = Presentation(str(pptx_path))
    for s_idx, slide in enumerate(prs.slides, 1):
        per_slide: dict[str, dict[str, Any]] = {}
        for sh in slide.shapes:
            text_val = sh.text if sh.has_text_frame else ''
            per_slide[sh.name] = {
                'id': sh.shape_id,
                'name': sh.name,
                'left': int(sh.left),
                'top': int(sh.top),
                'width': int(sh.width),
                'height': int(sh.height),
                'text': text_val,
                'is_group': sh.shape_type == 6,
            }
        slide_shapes[s_idx] = per_slide

    return {
        'slide_count': len(prs.slides),
        'master_media': master_media,
        'master_shapes': master_shapes,
        'slide_shapes': slide_shapes,
    }


def _is_editable_shape_name(name: str) -> bool:
    if not isinstance(name, str) or not name.startswith('EDITABLE_'):
        return False
    upper = name.upper()
    if upper.startswith(('LOCKED_', 'FIXED_', 'MASTER_')):
        return False
    return True


def _normalize_animation_specs(animations: list[dict[str, Any]] | None) -> list[dict[str, Any]] | None:
    if animations is None:
        return None
    _require(isinstance(animations, list), 'animations must be None or a list of effect specs')
    normalized: list[dict[str, Any]] = []
    for idx, spec in enumerate(animations):
        _require(isinstance(spec, dict), f'animations[{idx}] must be a dict')
        slide = spec.get('slide')
        shape_name = spec.get('shape_name', '')
        effect = spec.get('effect', 'Fade')
        trigger = spec.get('trigger', 'AfterPrevious')
        duration = float(spec.get('duration', 0.5))
        delay = float(spec.get('delay', 0.0))
        _require(type(slide) is int and slide >= 1, f'animations[{idx}].slide must be >= 1')
        _require(
            _is_editable_shape_name(shape_name),
            f'refusing animation on locked/non-editable shape: {shape_name!r}',
        )
        _require(effect in ANIMATION_EFFECTS, f'unsupported animation effect: {effect!r}')
        _require(trigger in ANIMATION_TRIGGERS, f'unsupported animation trigger: {trigger!r}')
        _require(0.05 <= duration <= 5.0, f'animation duration out of bounds: {duration}')
        _require(0.0 <= delay <= 10.0, f'animation delay out of bounds: {delay}')
        normalized.append({
            'slide': slide,
            'shape_name': shape_name,
            'effect': effect,
            'effect_id': ANIMATION_EFFECTS[effect],
            'trigger': trigger,
            'trigger_id': ANIMATION_TRIGGERS[trigger],
            'duration': duration,
            'delay': delay,
        })
    return normalized


def _compare_pdfs_visually(pp_pdf: Path, lo_pdf: Path) -> dict[str, Any]:
    """Compare page count and rendered pixels between PowerPoint PDF and LibreOffice PDF."""
    import fitz
    import numpy as np

    pages: list[dict[str, Any]] = []
    with fitz.open(pp_pdf) as d_pp, fitz.open(lo_pdf) as d_lo:
        pp_count = len(d_pp)
        lo_count = len(d_lo)
        page_count_match = pp_count == lo_count
        for idx in range(min(pp_count, lo_count)):
            pm1 = d_pp[idx].get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
            pm2 = d_lo[idx].get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
            a1 = np.frombuffer(pm1.samples, dtype=np.uint8).reshape(pm1.height, pm1.width, 3)
            a2 = np.frombuffer(pm2.samples, dtype=np.uint8).reshape(pm2.height, pm2.width, 3)
            h = min(a1.shape[0], a2.shape[0])
            w = min(a1.shape[1], a2.shape[1])
            diff = np.abs(a1[:h, :w].astype(np.float32) - a2[:h, :w].astype(np.float32))
            mae = float(diff.mean())
            rmse = float(np.sqrt(np.mean(diff ** 2)))
            dark_pp = int((a1.mean(axis=2) < 245).sum())
            dark_lo = int((a2.mean(axis=2) < 245).sum())
            pages.append({
                'page': idx + 1,
                'pp_size': [pm1.width, pm1.height],
                'lo_size': [pm2.width, pm2.height],
                'mae_0_255': round(mae, 3),
                'rmse_0_255': round(rmse, 3),
                'dark_pixels_pp': dark_pp,
                'dark_pixels_lo': dark_lo,
            })
    max_mae = max((p['mae_0_255'] for p in pages), default=0.0)
    return {
        'page_count_match': page_count_match,
        'pp_pages': pp_count,
        'lo_pages': lo_count,
        'max_mae_0_255': round(max_mae, 3),
        'pages': pages,
    }


def _run_powerpoint_com_session(
    src_pptx: Path,
    out_pptx: Path,
    pdf_out: Path,
    anim_specs: list[dict[str, Any]] | None,
    timeout: float,
) -> dict[str, Any]:
    """Execute isolated DispatchEx PowerPoint COM session in its own scope for deterministic release."""
    import pythoncom
    import win32com.client

    start = time.monotonic()
    pythoncom.CoInitialize()
    app = None
    prs = None
    chk = None
    applied: list[dict[str, Any]] = []
    verified_seq: list[dict[str, Any]] = []
    post_shapes: dict[int, dict[str, dict[str, Any]]] = {}
    export_method = 'ExportAsFixedFormat'
    ppt_version = ''

    def check_deadline() -> None:
        if time.monotonic() - start > timeout:
            raise TimeoutError(f'PowerPoint COM exceeded timeout ({timeout}s)')

    try:
        app = win32com.client.DispatchEx('PowerPoint.Application')
        ppt_version = str(getattr(app, 'Version', ''))
        app.DisplayAlerts = PP_ALERTS_NONE
        try:
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass
        check_deadline()

        prs = app.Presentations.Open(str(src_pptx), 0, 0, 0)
        slide_count = int(prs.Slides.Count)

        if anim_specs is None:
            cycle = ('Fade', 'Wipe', 'Fly')
            auto_specs: list[dict[str, Any]] = []
            for s_idx in range(1, slide_count + 1):
                sl = prs.Slides.Item(s_idx)
                sh_count = int(sl.Shapes.Count)
                c_idx = 0
                for j in range(1, sh_count + 1):
                    sh = sl.Shapes.Item(j)
                    name = str(sh.Name)
                    if _is_editable_shape_name(name):
                        eff = cycle[c_idx % len(cycle)]
                        c_idx += 1
                        auto_specs.append({
                            'slide': s_idx,
                            'shape_name': name,
                            'effect': eff,
                            'effect_id': ANIMATION_EFFECTS[eff],
                            'trigger': 'AfterPrevious',
                            'trigger_id': ANIMATION_TRIGGERS['AfterPrevious'],
                            'duration': 0.5,
                            'delay': 0.0,
                        })
                    sh = None
                sl = None
            target_specs = auto_specs
        else:
            target_specs = anim_specs

        seq_counters: dict[int, int] = collections.Counter()
        for spec in target_specs:
            check_deadline()
            s_idx = spec['slide']
            _require(1 <= s_idx <= slide_count, f'slide index {s_idx} out of range 1..{slide_count}')
            sl = prs.Slides.Item(s_idx)
            target_shape = None
            for j in range(1, int(sl.Shapes.Count) + 1):
                cand = sl.Shapes.Item(j)
                if str(cand.Name) == spec['shape_name']:
                    target_shape = cand
                    break
                cand = None
            _require(target_shape is not None, f'target shape not found: slide {s_idx} {spec["shape_name"]}')
            seq = sl.TimeLine.MainSequence
            eff_obj = seq.AddEffect(target_shape, spec['effect_id'], 0, spec['trigger_id'], -1)
            eff_obj.Timing.Duration = spec['duration']
            eff_obj.Timing.TriggerDelayTime = spec['delay']
            seq_counters[s_idx] += 1
            applied.append({
                'slide': s_idx,
                'sequence_index': seq_counters[s_idx],
                'shape_id': int(target_shape.Id),
                'shape_name': str(target_shape.Name),
                'shape_type': int(target_shape.Type),
                'effect': spec['effect'],
                'effect_id': spec['effect_id'],
                'trigger': spec['trigger'],
                'trigger_id': spec['trigger_id'],
                'duration': spec['duration'],
                'delay': spec['delay'],
            })
            eff_obj = None
            seq = None
            target_shape = None
            sl = None

        check_deadline()
        prs.SaveCopyAs(str(out_pptx), PP_SAVE_AS_OPENXML)
        try:
            prs.ExportAsFixedFormat(
                str(pdf_out),
                PP_FIXED_FORMAT_PDF,
                PP_FIXED_FORMAT_INTENT_SCREEN,
                0, 1, 1, 0, None, 1, '',
                True, True, True, False, False,
            )
        except Exception:
            export_method = 'SaveAs_32'
            prs.SaveAs(str(pdf_out), PP_SAVE_AS_PDF)
        prs.Close()
        prs = None

        check_deadline()
        chk = app.Presentations.Open(str(out_pptx), -1, 0, 0)
        for s_idx in range(1, int(chk.Slides.Count) + 1):
            sl = chk.Slides.Item(s_idx)
            per_slide: dict[str, dict[str, Any]] = {}
            for j in range(1, int(sl.Shapes.Count) + 1):
                sh = sl.Shapes.Item(j)
                txt = ''
                try:
                    if sh.HasTextFrame and sh.TextFrame.HasText:
                        txt = str(sh.TextFrame.TextRange.Text)
                except Exception:
                    txt = ''
                per_slide[str(sh.Name)] = {
                    'id': int(sh.Id),
                    'name': str(sh.Name),
                    'left': float(sh.Left),
                    'top': float(sh.Top),
                    'width': float(sh.Width),
                    'height': float(sh.Height),
                    'text': txt,
                }
                sh = None
            post_shapes[s_idx] = per_slide

            seq = sl.TimeLine.MainSequence
            for k in range(1, int(seq.Count) + 1):
                it = seq.Item(k)
                verified_seq.append({
                    'slide': s_idx,
                    'sequence_index': k,
                    'shape_id': int(it.Shape.Id),
                    'shape_name': str(it.Shape.Name),
                    'effect_id': int(it.EffectType),
                    'effect': ANIMATION_EFFECT_NAMES.get(int(it.EffectType), str(it.EffectType)),
                    'trigger_id': int(it.Timing.TriggerType),
                    'trigger': ANIMATION_TRIGGER_NAMES.get(int(it.Timing.TriggerType), str(it.Timing.TriggerType)),
                    'duration': round(float(it.Timing.Duration), 3),
                    'delay': round(float(it.Timing.TriggerDelayTime), 3),
                })
                it = None
            seq = None
            sl = None
        chk.Close()
        chk = None
    finally:
        for obj_name in ('chk', 'prs'):
            obj = locals().get(obj_name)
            if obj is not None:
                try:
                    obj.Close()
                except Exception:
                    pass
        chk = None
        prs = None
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
            app = None
        gc.collect()
        pythoncom.CoUninitialize()

    return {
        'powerpoint_version': ppt_version,
        'export_method': export_method,
        'applied': applied,
        'verified_sequence': verified_seq,
        'post_shapes': post_shapes,
    }


def apply_and_verify_powerpoint_com(
    pptx_path: str | Path,
    out_pptx: str | Path,
    pdf_out: str | Path,
    animations: list[dict[str, Any]] | None = None,
    timeout: float = 60.0,
    *,
    ci_manifest: dict[str, Any] | None = None,
    required_language: str | None = None,
    compare_libreoffice: bool = True,
) -> dict[str, Any]:
    """Open PPTX in real Windows PowerPoint COM, apply/verify animations, export PDF, and audit fonts/locks."""
    src = Path(pptx_path).resolve()
    out = Path(out_pptx).resolve()
    pdf = Path(pdf_out).resolve()
    _require(src.is_file() and src.suffix.lower() == '.pptx', f'input PPTX missing: {pptx_path}')
    _require(out != src and pdf != src, 'output paths must differ from input pptx_path')
    _require(out.suffix.lower() == '.pptx' and pdf.suffix.lower() == '.pdf', 'invalid output extension')
    _require(not out.exists() and not pdf.exists(), 'out_pptx and pdf_out must be new non-existing paths')
    _require(timeout > 0, 'timeout must be > 0')

    out.parent.mkdir(parents=True, exist_ok=True)
    pdf.parent.mkdir(parents=True, exist_ok=True)

    anim_specs = _normalize_animation_specs(animations)
    src_sha = sha(src)
    before_inv = _snapshot_pptx_invariants(src)
    before_pids = set(list_office_pids(('POWERPNT.EXE',)).keys())

    com_result: dict[str, Any]
    forced_killed: list[int] = []
    try:
        com_result = _run_powerpoint_com_session(src, out, pdf, anim_specs, float(timeout))
    finally:
        after_pids = set(list_office_pids(('POWERPNT.EXE',)).keys())
        new_pids = after_pids - before_pids
        leftover = _wait_for_pids_exit(new_pids, wait_sec=5.0)
        if leftover:
            forced_killed = _terminate_pids(leftover)
            _wait_for_pids_exit(set(forced_killed), wait_sec=2.0)

    final_new_pids = sorted(set(list_office_pids(('POWERPNT.EXE',)).keys()) - before_pids)
    _require(sha(src) == src_sha, 'original PPTX modified unexpectedly')
    _require(out.is_file() and pdf.is_file(), 'PowerPoint COM failed to produce output PPTX or PDF')

    after_inv = _snapshot_pptx_invariants(out)
    errors: list[str] = []
    if final_new_pids:
        errors.append(f'leftover POWERPNT.EXE PIDs: {final_new_pids}')
    if forced_killed:
        errors.append(f'POWERPNT.EXE required forced termination: {forced_killed}')

    # Verify master media & master shape lock invariants
    master_media_preserved = before_inv['master_media'] == after_inv['master_media']
    master_shapes_preserved = before_inv['master_shapes'] == after_inv['master_shapes']
    if not master_media_preserved:
        errors.append('inherited master media changed after PowerPoint COM save')
    if not master_shapes_preserved:
        errors.append('slide master shape structure changed after PowerPoint COM save')

    # Verify locked / non-editable shapes on slides were untouched
    animated_keys = {(a['slide'], a['shape_name']) for a in com_result['applied']}
    locked_preserved = True
    for s_idx, shapes_map in before_inv['slide_shapes'].items():
        after_slide = after_inv['slide_shapes'].get(s_idx, {})
        for s_name, s_info in shapes_map.items():
            if (s_idx, s_name) in animated_keys or _is_editable_shape_name(s_name):
                continue
            a_info = after_slide.get(s_name)
            if not a_info or any(a_info[k] != s_info[k] for k in ('left', 'top', 'width', 'height', 'text')):
                locked_preserved = False
                errors.append(f'locked/non-editable shape modified on slide {s_idx}: {s_name}')

    # Verify MainSequence persisted effects match applied specs
    applied = com_result['applied']
    verified = com_result['verified_sequence']
    if len(verified) != len(applied):
        errors.append(f'MainSequence count mismatch: applied {len(applied)} vs persisted {len(verified)}')
    else:
        for exp, got in zip(applied, verified):
            if (
                exp['slide'] != got['slide']
                or exp['shape_name'] != got['shape_name']
                or exp['effect_id'] != got['effect_id']
                or exp['trigger_id'] != got['trigger_id']
                or abs(exp['duration'] - got['duration']) > 0.05
                or abs(exp['delay'] - got['delay']) > 0.05
            ):
                errors.append(f'MainSequence verification mismatch for slide {exp["slide"]} {exp["shape_name"]}')

    font_audit = inspect_pdf_fonts(pdf, ci_manifest=ci_manifest, required_language=required_language)
    if font_audit['errors']:
        errors.extend(font_audit['errors'])

    lo_cmp: dict[str, Any] | None = None
    if compare_libreoffice and find_libreoffice():
        from apex57_pipeline import render_pdf
        with tempfile.TemporaryDirectory(prefix='apex78-lo-') as tmpdir:
            lo_pdf = Path(tmpdir) / 'libreoffice.pdf'
            render_pdf(out, lo_pdf)
            lo_cmp = _compare_pdfs_visually(pdf, lo_pdf)
            if not lo_cmp['page_count_match']:
                errors.append(
                    f'page count mismatch between PowerPoint ({lo_cmp["pp_pages"]}) and LibreOffice ({lo_cmp["lo_pages"]})'
                )

    return {
        'status': 'PASS' if not errors else 'BLOCKED',
        'input_pptx': str(src),
        'input_sha256': src_sha,
        'output_pptx': str(out),
        'output_sha256': sha(out),
        'pdf_out': str(pdf),
        'pdf_sha256': sha(pdf),
        'powerpoint_version': com_result['powerpoint_version'],
        'export_method': com_result['export_method'],
        'animation_count': len(verified),
        'animations_verified': verified,
        'lock_invariants_preserved': master_media_preserved and master_shapes_preserved and locked_preserved,
        'master_media_preserved': master_media_preserved,
        'master_shapes_preserved': master_shapes_preserved,
        'locked_shapes_preserved': locked_preserved,
        'pdf_font_audit': font_audit,
        'libreoffice_comparison': lo_cmp,
        'office_pids_remaining': final_new_pids,
        'errors': errors,
    }


def _run_excel_com_session(xlsx_path: Path, timeout: float) -> dict[str, Any]:
    """Execute isolated DispatchEx Excel COM recalculation and formula integrity inspection."""
    import pythoncom
    import win32com.client

    start = time.monotonic()
    pythoncom.CoInitialize()
    app = None
    wb = None
    excel_version = ''
    sheets_out: list[dict[str, Any]] = []
    computed_values: dict[str, dict[str, Any]] = {}
    formula_errors: list[dict[str, Any]] = []
    formula_count = 0

    def check_deadline() -> None:
        if time.monotonic() - start > timeout:
            raise TimeoutError(f'Excel COM exceeded timeout ({timeout}s)')

    try:
        app = win32com.client.DispatchEx('Excel.Application')
        excel_version = str(getattr(app, 'Version', ''))
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        check_deadline()

        wb = app.Workbooks.Open(str(xlsx_path), 0, True)
        app.CalculateFull()
        check_deadline()

        for s_idx in range(1, int(wb.Worksheets.Count) + 1):
            check_deadline()
            ws = wb.Worksheets.Item(s_idx)
            ws_name = str(ws.Name)
            used = ws.UsedRange
            r_start = int(used.Row)
            c_start = int(used.Column)
            r_cnt = min(int(used.Rows.Count), 500)
            c_cnt = min(int(used.Columns.Count), 50)
            ws_map: dict[str, Any] = {}
            ws_formulas = 0

            from openpyxl.utils import get_column_letter
            for r_off in range(r_cnt):
                for c_off in range(c_cnt):
                    cell = ws.Cells(r_start + r_off, c_start + c_off)
                    val = cell.Value
                    disp = ''
                    try:
                        disp = str(cell.Text or '').strip()
                    except Exception:
                        disp = ''
                    frm = str(cell.Formula or '')
                    addr = f'{get_column_letter(c_start + c_off)}{r_start + r_off}'
                    is_com_err = isinstance(val, int) and (-2146826288 <= val <= -2146826200)
                    err_tok = disp.upper() if disp.upper() in EXCEL_ERROR_TOKENS else (
                        'EXCEL_COM_ERROR' if is_com_err else None
                    )
                    if err_tok is not None:
                        val_out: Any = disp or err_tok
                        formula_errors.append({
                            'sheet': ws_name,
                            'cell': addr,
                            'formula': frm,
                            'error': val_out,
                        })
                    else:
                        val_out = val
                    if val_out is not None or frm.startswith('='):
                        ws_map[addr] = val_out
                    if frm.startswith('='):
                        formula_count += 1
                        ws_formulas += 1
                    cell = None

            computed_values[ws_name] = ws_map
            sheets_out.append({
                'name': ws_name,
                'rows': r_cnt,
                'cols': c_cnt,
                'formula_count': ws_formulas,
            })
            used = None
            ws = None

        wb.Close(False)
        wb = None
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
            wb = None
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
            app = None
        gc.collect()
        pythoncom.CoUninitialize()

    return {
        'excel_version': excel_version,
        'sheets': sheets_out,
        'formula_count': formula_count,
        'formula_errors': formula_errors,
        'computed_values': computed_values,
    }


def verify_excel_workbook_com(xlsx_path: str | Path, timeout: float = 60.0) -> dict[str, Any]:
    """Open an Excel workbook in real Windows Excel COM, run CalculateFull(), and verify formula integrity."""
    src = Path(xlsx_path).resolve()
    _require(src.is_file() and src.suffix.lower() in ('.xlsx', '.xlsm'), f'workbook missing: {xlsx_path}')
    _require(timeout > 0, 'timeout must be > 0')

    src_sha = sha(src)
    before_pids = set(list_office_pids(('EXCEL.EXE',)).keys())
    forced_killed: list[int] = []
    try:
        res = _run_excel_com_session(src, float(timeout))
    finally:
        after_pids = set(list_office_pids(('EXCEL.EXE',)).keys())
        new_pids = after_pids - before_pids
        leftover = _wait_for_pids_exit(new_pids, wait_sec=5.0)
        if leftover:
            forced_killed = _terminate_pids(leftover)
            _wait_for_pids_exit(set(forced_killed), wait_sec=2.0)

    final_new_pids = sorted(set(list_office_pids(('EXCEL.EXE',)).keys()) - before_pids)
    _require(sha(src) == src_sha, 'workbook modified during read-only COM verification')

    errors: list[str] = []
    if final_new_pids:
        errors.append(f'leftover EXCEL.EXE PIDs: {final_new_pids}')
    if forced_killed:
        errors.append(f'EXCEL.EXE required forced termination: {forced_killed}')
    if res['formula_errors']:
        errors.append(f'Excel formula errors detected: {res["formula_errors"]}')

    return {
        'status': 'PASS' if not errors else 'BLOCKED',
        'xlsx_path': str(src),
        'xlsx_sha256': src_sha,
        'excel_version': res['excel_version'],
        'sheets': res['sheets'],
        'formula_count': res['formula_count'],
        'formula_errors': res['formula_errors'],
        'computed_values': res['computed_values'],
        'office_pids_remaining': final_new_pids,
        'errors': errors,
    }


# ---------------------------------------------------------------------------
# 8) End-to-End Customer CI Template Protection Check (P1-10, UPG-070)
# ---------------------------------------------------------------------------

def _apply_surgical_chart_updates(
    workbook_bytes: bytes,
    chart_xml_bytes: bytes | None,
    updates: list[dict[str, Any]],
) -> tuple[bytes, bytes | None]:
    """Update authorized cells in an embedded chart workbook and refresh chart XML <c:v> cache."""
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(workbook_bytes), data_only=False)
    try:
        for upd in updates:
            sheet = upd['sheet']
            cell_addr = upd['cell']
            new_val = upd['value']
            _require(sheet in wb.sheetnames, f'chart workbook sheet missing: {sheet}')
            ws = wb[sheet]
            ws[cell_addr].value = new_val
        buf = io.BytesIO()
        wb.save(buf)
        new_wb_bytes = buf.getvalue()
    finally:
        wb.close()

    if chart_xml_bytes is None:
        return new_wb_bytes, None

    root = ET.fromstring(chart_xml_bytes)
    # Refresh cached <c:pt idx="..."><c:v>...</c:v></c:pt> values referenced by <c:f> formulas
    cell_map = {(u['sheet'], u['cell'].upper()): u['value'] for u in updates}
    for cache_parent in root.iter():
        tag = cache_parent.tag.rsplit('}', 1)[-1]
        if tag not in ('numRef', 'strRef'):
            continue
        f_el = cache_parent.find(f'{{{NS_C}}}f')
        cache_el = cache_parent.find(f'{{{NS_C}}}numCache')
        if cache_el is None:
            cache_el = cache_parent.find(f'{{{NS_C}}}strCache')
        if f_el is None or cache_el is None or not f_el.text:
            continue
        # Parse simple range like Sheet1!$B$2:$B$4
        m = re.fullmatch(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?", f_el.text.strip())
        if not m:
            continue
        sh_name, col1, row1, col2, row2 = m.group(1), m.group(2), int(m.group(3)), m.group(4) or m.group(2), int(m.group(5) or m.group(3))
        if col1 != col2:
            continue
        pts = {int(pt.get('idx')): pt for pt in cache_el.findall(f'{{{NS_C}}}pt') if pt.get('idx') is not None}
        for idx, r_num in enumerate(range(row1, row2 + 1)):
            key = (sh_name, f'{col1}{r_num}'.upper())
            if key in cell_map and idx in pts:
                v_el = pts[idx].find(f'{{{NS_C}}}v')
                if v_el is not None:
                    v_el.text = str(cell_map[key])

    return new_wb_bytes, ET.tostring(root, encoding='UTF-8', xml_declaration=True)


def verify_ci_template_protection(
    template_pptx: str | Path,
    plan: dict[str, Any],
    out_dir: str | Path,
    *,
    timeout: float = 60.0,
) -> dict[str, Any]:
    """Verify end-to-end customer CI template protection across text, fonts, locked groups, charts, Excel & PowerPoint COM."""
    from apex71_locked_text import edit as locked_text_edit

    src = Path(template_pptx).resolve()
    out = Path(out_dir).resolve()
    _require(src.is_file() and src.suffix.lower() == '.pptx', f'template PPTX missing: {template_pptx}')
    _require(isinstance(plan, dict), 'plan must be a dict')
    out.mkdir(parents=True, exist_ok=True)

    ci_manifest = plan.get('ci_manifest')
    if ci_manifest is not None:
        validate_ci_font_manifest(ci_manifest)

    src_sha = sha(src)
    before_inv = _snapshot_pptx_invariants(src)

    # Step 1: Apply locked-text edits if replacements exist
    text_plan = plan.get('text_plan')
    working_pptx = src
    text_edit_report = None
    if text_plan:
        text_edited = out / 'step1_text_edited.pptx'
        text_edit_report = locked_text_edit(src, text_plan, text_edited)
        working_pptx = text_edited

    # Step 2: Apply optional chart workbook updates & verify via real Excel COM
    chart_updates = plan.get('chart_updates') or []
    excel_reports: list[dict[str, Any]] = []
    if chart_updates:
        by_wb: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
        wb_to_chart: dict[str, str] = {}
        for upd in chart_updates:
            wb_part = upd['workbook_part']
            by_wb[wb_part].append(upd)
            if upd.get('chart_part'):
                wb_to_chart[wb_part] = upd['chart_part']

        chart_edited = out / 'step2_chart_edited.pptx'
        wb_dir = out / 'workbooks'
        wb_dir.mkdir(exist_ok=True)
        with zipfile.ZipFile(working_pptx) as zin, zipfile.ZipFile(chart_edited, 'w') as zout:
            names = set(zin.namelist())
            for wb_part in by_wb:
                _require(wb_part in names, f'embedded workbook not found in template: {wb_part}')
            updated_parts: dict[str, bytes] = {}
            for wb_part, upds in by_wb.items():
                chart_part = wb_to_chart.get(wb_part)
                chart_bytes = zin.read(chart_part) if (chart_part and chart_part in names) else None
                new_wb, new_chart = _apply_surgical_chart_updates(zin.read(wb_part), chart_bytes, upds)
                updated_parts[wb_part] = new_wb
                if chart_part and new_chart is not None:
                    updated_parts[chart_part] = new_chart
                wb_file = wb_dir / Path(wb_part).name
                wb_file.write_bytes(new_wb)
                excel_reports.append(verify_excel_workbook_com(wb_file, timeout=timeout))

            for info in zin.infolist():
                zout.writestr(info, updated_parts.get(info.filename, zin.read(info.filename)))
        working_pptx = chart_edited
    else:
        # Still inspect any embedded chart workbooks in template via Excel COM if present
        with zipfile.ZipFile(working_pptx) as zin:
            xlsx_parts = [n for n in sorted(zin.namelist()) if n.startswith('ppt/embeddings/') and n.endswith('.xlsx')]
            if xlsx_parts:
                wb_dir = out / 'workbooks'
                wb_dir.mkdir(exist_ok=True)
                for xp in xlsx_parts:
                    wb_file = wb_dir / Path(xp).name
                    wb_file.write_bytes(zin.read(xp))
                    excel_reports.append(verify_excel_workbook_com(wb_file, timeout=timeout))

    # Step 3: Verify in real Windows PowerPoint COM (preserving locked shapes, masters, inherited logos)
    final_pptx = out / 'final_ci_verified.pptx'
    final_pdf = out / 'final_ci_powerpoint.pdf'
    animations = plan.get('animations', [])
    ppt_report = apply_and_verify_powerpoint_com(
        working_pptx,
        final_pptx,
        final_pdf,
        animations=animations,
        timeout=timeout,
        ci_manifest=ci_manifest,
        required_language=plan.get('required_language'),
        compare_libreoffice=True,
    )

    after_inv = _snapshot_pptx_invariants(final_pptx)
    locked_groups_preserved = True
    errors = list(ppt_report['errors'])
    for er in excel_reports:
        errors.extend(er.get('errors', []))

    # Verify locked groups explicitly (from plan['locked_group_names'] or any non-editable group)
    locked_group_names = set(plan.get('locked_group_names', []))
    for s_idx, shapes_map in before_inv['slide_shapes'].items():
        after_slide = after_inv['slide_shapes'].get(s_idx, {})
        for s_name, s_info in shapes_map.items():
            if s_info['is_group'] and (s_name in locked_group_names or not _is_editable_shape_name(s_name)):
                a_info = after_slide.get(s_name)
                if not a_info or any(a_info[k] != s_info[k] for k in ('left', 'top', 'width', 'height')):
                    locked_groups_preserved = False
                    errors.append(f'locked group modified on slide {s_idx}: {s_name}')

    _require(sha(src) == src_sha, 'original customer CI template mutated')

    return {
        'status': 'PASS' if not errors else 'BLOCKED',
        'template_pptx': str(src),
        'template_sha256': src_sha,
        'final_pptx': str(final_pptx),
        'final_sha256': sha(final_pptx),
        'final_pdf': str(final_pdf),
        'master_logos_preserved': ppt_report['master_media_preserved'],
        'locked_groups_preserved': locked_groups_preserved,
        'text_edit': text_edit_report,
        'excel_com': excel_reports,
        'powerpoint_com': ppt_report,
        'font_audit': ppt_report['pdf_font_audit'],
        'errors': errors,
    }
