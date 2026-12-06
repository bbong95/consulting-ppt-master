#!/usr/bin/env python3
"""APEX V7.0.0 Formal Document Publishing Engine (`apex85_formal_doc_engine.py`).

Generates publication-grade formal Korean/English deliverables from one
structured `doc_spec` across 3 formats plus optional printable PDF:
1. Pure-Python KS X 6101 OWPML `.hwpx` (round-trip verified via `apex58_hancom`)
2. Executive `.docx` via `python-docx` (cover, document control, TOC, Heading 1-3,
   profile-accented shaded tables, callout boxes, running header/footer with page
   number field, and approval sign-off table)
3. Clean Markdown `.md` (UTF-8 without BOM, LF line endings, zero middle dots)
4. Optional printable PDF via `apex_platform.find_libreoffice()` (honest status,
   never fakes PASS)
5. Structured LLM content envelope slot injection (`apply_content_envelope`) with
   middle-dot stripping, numeric anchor checking, and `[제안사 확인 필요]`
   zero-fabrication enforcement.

100% offline, deterministic, zero network calls.
"""
from __future__ import annotations

import argparse
import copy
import json
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_xml_fromstring
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

from apex56_integrity import DOTS, norm, sha
from apex58_hancom import HP, HS, extract as hancom_extract
from apex_platform import find_libreoffice

__all__ = [
    'VENDOR_CONFIRM_TAG',
    'SUPPORTED_FORMATS',
    'HWPX_REQUIRED_MEMBERS',
    'strip_middle_dots',
    'build_hwpx_document',
    'verify_hwpx_roundtrip',
    'build_docx_document',
    'verify_docx_structure',
    'export_document_pdf',
    'apply_content_envelope',
    'publish_formal_bundle',
    'main',
]

VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'
SUPPORTED_FORMATS: tuple[str, ...] = ('md', 'docx', 'hwpx')
HWPX_REQUIRED_MEMBERS: tuple[str, ...] = (
    'mimetype',
    'version.xml',
    'META-INF/container.xml',
    'META-INF/manifest.xml',
    'Contents/content.hpf',
    'Contents/header.xml',
    'Contents/section0.xml',
    'Preview/PrvText.txt',
)

_HH_NS = 'http://www.hancom.co.kr/hwpml/2011/head'
_HC_NS = 'http://www.hancom.co.kr/hwpml/2011/core'
_HV_NS = 'http://www.hancom.co.kr/hwpml/2011/version'
_OPF_NS = 'http://www.idpf.org/2007/opf/'
_OCF_NS = 'urn:oasis:names:tc:opendocument:xmlns:container'
_ODF_NS = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'
_HPF_NS = 'http://www.hancom.co.kr/schema/2011/hpf'

_HEX_RE = re.compile(r'^#[0-9A-Fa-f]{6}$')

# Unverified vendor claim patterns for zero-fabrication enforcement
_UNVERIFIED_VENDOR_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r'당사[는의]?\s+[^.\n]{0,40}\d+\s*건\s*(?:수행|구축|납품|보유)'),
    re.compile(r'(?:특급|고급|중급|초급)기술자\s+[가-힣]{2,4}\s*(?:\(|투입|배정|경력)'),
    re.compile(r'(?:확정|최종)\s*(?:계약금액|투입단가|유지보수\s*요율|단가)\s*[:=]?\s*\d[\d,.]*\s*(?:원|만원|억원|%)'),
    re.compile(r'(?:ISO\s*27001|ISMS|CMMI|GS인증|특허)\s*(?:인증번호|등록번호)\s*[:=]?\s*[A-Z0-9-]+'),
)

_DEFAULT_PROFILE: dict[str, Any] = {
    'id': 'D01',
    'name': 'Executive Editorial',
    'palette': {
        'bg': '#FFFFFF',
        'surface': '#F4F6F9',
        'ink': '#101D35',
        'muted': '#475569',
        'line': '#D8DFE8',
        'accent': '#1E3A8A',
        'accent_secondary': '#0F766E',
        'highlight': '#D97706',
    },
    'typography': {
        'heading_font': 'Pretendard',
        'body_font': 'Pretendard',
        'mono_font': 'JetBrains Mono',
    },
}


# ---------------------------------------------------------------------------
# Color, Contrast & Text Sanitization Helpers
# ---------------------------------------------------------------------------

def strip_middle_dots(text: Any) -> str:
    """Remove prohibited middle-dot characters cleanly from Korean copy."""
    s = str(text if text is not None else '')
    for ch in DOTS:
        s = s.replace(ch, ', ')
    s = re.sub(r'\s*,\s*,\s*', ', ', s)
    s = re.sub(r' +', ' ', s)
    return s.strip()


def _clean_nested(obj: Any, *, counter: list[int] | None = None) -> Any:
    """Recursively strip prohibited middle dots from strings inside nested structures."""
    if isinstance(obj, str):
        hits = sum(obj.count(ch) for ch in DOTS)
        if counter is not None and hits:
            counter[0] += hits
        return strip_middle_dots(obj)
    if isinstance(obj, list):
        return [_clean_nested(x, counter=counter) for x in obj]
    if isinstance(obj, tuple):
        return [_clean_nested(x, counter=counter) for x in obj]
    if isinstance(obj, dict):
        return {k: _clean_nested(v, counter=counter) for k, v in obj.items()}
    return obj


def _find_middle_dots(text: str) -> list[str]:
    """Return unique prohibited middle-dot characters present in text."""
    return sorted({ch for ch in DOTS if ch in text})


def _normalize_hex(color: Any, fallback: str) -> str:
    if isinstance(color, str):
        c = color.strip()
        if not c.startswith('#'):
            c = f'#{c}'
        if _HEX_RE.fullmatch(c):
            return c.upper()
    return fallback.upper()


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    c = _normalize_hex(hex_color, '#101D35')
    return int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)


def _srgb_to_linear(channel: int) -> float:
    s = channel / 255.0
    return s / 12.92 if s <= 0.04045 else ((s + 0.055) / 1.055) ** 2.4


def _relative_luminance(hex_color: str) -> float:
    r, g, b = _hex_to_rgb(hex_color)
    return (
        0.2126 * _srgb_to_linear(r)
        + 0.7152 * _srgb_to_linear(g)
        + 0.0722 * _srgb_to_linear(b)
    )


def _contrast_ratio(fg: str, bg: str) -> float:
    l1 = _relative_luminance(fg)
    l2 = _relative_luminance(bg)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _best_on_color(bg_hex: str, dark: str = '#0F172A', light: str = '#FFFFFF') -> str:
    """Pick dark or light foreground hex maximizing WCAG contrast on bg_hex."""
    return light if _contrast_ratio(light, bg_hex) >= _contrast_ratio(dark, bg_hex) else dark


def _resolve_profile(profile_spec: dict[str, Any] | str | None) -> dict[str, Any]:
    """Resolve palette and typography from a profile dict, profile ID, or fallback."""
    base = copy.deepcopy(_DEFAULT_PROFILE)
    raw: dict[str, Any] | None = None
    if isinstance(profile_spec, str) and profile_spec.strip():
        try:
            from apex83_design_profiles import get_profile
            raw = get_profile(profile_spec.strip())
        except Exception:
            raw = None
    elif isinstance(profile_spec, dict):
        raw = profile_spec

    if raw:
        pal = raw.get('palette') if isinstance(raw.get('palette'), dict) else raw
        for k, default_val in base['palette'].items():
            if k in pal:
                base['palette'][k] = _normalize_hex(pal[k], default_val)
        typo = raw.get('typography') if isinstance(raw.get('typography'), dict) else {}
        for k in ('heading_font', 'body_font', 'mono_font'):
            if isinstance(typo.get(k), str) and typo[k].strip():
                base['typography'][k] = strip_middle_dots(typo[k])
        if isinstance(raw.get('id'), str):
            base['id'] = raw['id']
        if isinstance(raw.get('name'), str):
            base['name'] = raw['name']

    # Ensure document body stays readable on light paper surface while honoring accent
    pal = base['palette']
    if _relative_luminance(pal['bg']) < 0.4:
        pal['paper_bg'] = '#FFFFFF'
        pal['paper_surface'] = '#F4F6F9'
        pal['paper_ink'] = '#101D35'
        pal['paper_muted'] = '#475569'
        pal['paper_line'] = '#CBD5E1'
    else:
        pal['paper_bg'] = pal['bg']
        pal['paper_surface'] = pal['surface']
        pal['paper_ink'] = pal['ink'] if _contrast_ratio(pal['ink'], pal['bg']) >= 4.5 else '#101D35'
        pal['paper_muted'] = pal['muted'] if _contrast_ratio(pal['muted'], pal['bg']) >= 4.5 else '#475569'
        pal['paper_line'] = pal['line']

    pal['on_accent'] = _best_on_color(pal['accent'])
    pal['on_highlight'] = _best_on_color(pal['highlight'])
    return base


# ---------------------------------------------------------------------------
# Normalized Document Spec Extraction
# ---------------------------------------------------------------------------

def _as_text_list(val: Any) -> list[str]:
    if val is None:
        return []
    if isinstance(val, str):
        parts = [p.strip() for p in re.split(r'\n{2,}', val) if p.strip()]
        return [strip_middle_dots(p) for p in parts]
    if isinstance(val, list):
        out: list[str] = []
        for item in val:
            if isinstance(item, dict):
                txt = item.get('text') or item.get('content') or ''
                if str(txt).strip():
                    out.append(strip_middle_dots(txt))
            elif item is not None and str(item).strip():
                out.append(strip_middle_dots(item))
        return out
    return [strip_middle_dots(val)]


def _normalize_table(tbl: dict[str, Any]) -> dict[str, Any]:
    headers = [strip_middle_dots(h) for h in (tbl.get('headers') or tbl.get('columns') or [])]
    raw_rows = tbl.get('rows') or []
    rows: list[list[str]] = []
    for r in raw_rows:
        if isinstance(r, dict):
            row_vals = r.get('cells') or [r.get(h, '') for h in headers]
        elif isinstance(r, (list, tuple)):
            row_vals = list(r)
        else:
            row_vals = [r]
        rows.append([strip_middle_dots(c) for c in row_vals])

    col_cnt = max([len(headers)] + [len(r) for r in rows] + [1])
    if not headers:
        headers = [f'항목 {i + 1}' for i in range(col_cnt)]
    elif len(headers) < col_cnt:
        headers.extend(f'항목 {i + 1}' for i in range(len(headers), col_cnt))
    norm_rows = [r + [''] * (col_cnt - len(r)) for r in rows]
    return {
        'caption': strip_middle_dots(tbl.get('caption') or tbl.get('title') or ''),
        'headers': headers,
        'rows': norm_rows,
        'col_widths': list(tbl.get('col_widths') or []),
    }


def _normalize_callout(co: Any) -> dict[str, str]:
    if isinstance(co, str):
        txt = strip_middle_dots(co)
        kind = 'confirm' if VENDOR_CONFIRM_TAG in txt else 'info'
        title = '제안사 확인 필요' if kind == 'confirm' else '핵심 참고 사항'
        return {'kind': kind, 'title': title, 'text': txt}
    if isinstance(co, dict):
        txt = strip_middle_dots(co.get('text') or co.get('body') or co.get('content') or '')
        kind = str(co.get('kind') or ('confirm' if VENDOR_CONFIRM_TAG in txt else 'info')).lower()
        default_title = '제안사 확인 필요' if kind == 'confirm' else '유의 사항' if kind == 'warning' else '핵심 안내'
        title = strip_middle_dots(co.get('title') or default_title)
        return {'kind': kind, 'title': title, 'text': txt}
    return {'kind': 'info', 'title': '핵심 안내', 'text': strip_middle_dots(co)}


def _flatten_sections(
    sections: list[dict[str, Any]],
    *,
    parent_level: int = 0,
    prefix: str = '',
) -> list[dict[str, Any]]:
    """Flatten nested subsections into ordered Heading 1..3 sections with numbers."""
    flat: list[dict[str, Any]] = []
    for idx, raw_sec in enumerate(sections or [], 1):
        if not isinstance(raw_sec, dict):
            continue
        sec = copy.deepcopy(raw_sec)
        explicit_level = sec.get('level')
        if isinstance(explicit_level, int) and 1 <= explicit_level <= 3:
            level = explicit_level
        else:
            level = min(3, max(1, parent_level + 1))

        number = strip_middle_dots(sec.get('number') or (f'{prefix}.{idx}' if prefix else str(idx)))
        title = strip_middle_dots(sec.get('title') or f'섹션 {number}')

        paragraphs = _as_text_list(sec.get('paragraphs'))
        if not paragraphs and sec.get('body'):
            paragraphs = _as_text_list(sec.get('body'))
        bullets = _as_text_list(sec.get('bullets'))
        tables = [_normalize_table(t) for t in (sec.get('tables') or []) if isinstance(t, dict)]
        callouts = [_normalize_callout(c) for c in (sec.get('callouts') or [])]

        # Support ordered `blocks` list in addition to flat fields
        blocks: list[dict[str, Any]] = []
        for blk in (sec.get('blocks') or []):
            if not isinstance(blk, dict):
                continue
            btype = str(blk.get('type') or 'paragraph').lower()
            if btype in ('paragraph', 'p', 'text'):
                for p in _as_text_list(blk.get('text') or blk.get('paragraphs')):
                    blocks.append({'type': 'paragraph', 'text': p})
            elif btype in ('bullets', 'list'):
                items = _as_text_list(blk.get('items') or blk.get('bullets'))
                if items:
                    blocks.append({'type': 'bullets', 'items': items})
            elif btype == 'table':
                tbl_data = blk.get('table') if isinstance(blk.get('table'), dict) else blk
                blocks.append({'type': 'table', 'table': _normalize_table(tbl_data)})
            elif btype == 'callout':
                blocks.append({'type': 'callout', 'callout': _normalize_callout(blk)})

        flat.append({
            'id': str(sec.get('id') or f'sec-{number}'),
            'number': number,
            'level': level,
            'title': title,
            'paragraphs': paragraphs,
            'bullets': bullets,
            'tables': tables,
            'callouts': callouts,
            'blocks': blocks,
        })
        subs = sec.get('subsections') or []
        if isinstance(subs, list) and subs:
            flat.extend(_flatten_sections(subs, parent_level=level, prefix=number))
    return flat


def _normalize_doc_spec(doc_spec: dict[str, Any]) -> dict[str, Any]:
    """Normalize cover, control table, sections, and sign-off metadata cleanly."""
    if not isinstance(doc_spec, dict):
        raise ValueError('doc_spec must be a dict')

    title = strip_middle_dots(doc_spec.get('title') or '공식 제안 및 사업관리 문서')
    subtitle = strip_middle_dots(doc_spec.get('subtitle') or 'Formal Deliverable Specification')
    project_type = strip_middle_dots(doc_spec.get('project_type') or 'GENERAL')
    organization = strip_middle_dots(doc_spec.get('organization') or VENDOR_CONFIRM_TAG)
    author = strip_middle_dots(doc_spec.get('author') or '수행 PMO')
    date = strip_middle_dots(doc_spec.get('date') or '2026-12-06')
    version = strip_middle_dots(doc_spec.get('version') or 'v1.0')
    document_id = strip_middle_dots(doc_spec.get('document_id') or 'DOC-APEX-001')
    confidentiality = strip_middle_dots(doc_spec.get('confidentiality') or '대외비 (제안 및 계약 관계자 외 배포 금지)')
    summary = strip_middle_dots(doc_spec.get('summary') or '')

    raw_revs = doc_spec.get('revision_history') or doc_spec.get('revisions') or []
    revisions: list[dict[str, str]] = []
    for r in raw_revs:
        if isinstance(r, dict):
            revisions.append({
                'version': strip_middle_dots(r.get('version') or version),
                'date': strip_middle_dots(r.get('date') or date),
                'author': strip_middle_dots(r.get('author') or author),
                'summary': strip_middle_dots(r.get('summary') or r.get('description') or '문서 갱신'),
            })
    if not revisions:
        revisions.append({
            'version': version,
            'date': date,
            'author': author,
            'summary': '최초 공식 발행본 작성',
        })

    sections = _flatten_sections(doc_spec.get('sections') or [])

    raw_signoff = doc_spec.get('sign_off') or doc_spec.get('approvals') or []
    sign_off: list[dict[str, str]] = []
    for s in raw_signoff:
        if isinstance(s, dict):
            sign_off.append({
                'role': strip_middle_dots(s.get('role') or '승인'),
                'department': strip_middle_dots(s.get('department') or s.get('org') or organization),
                'name': strip_middle_dots(s.get('name') or VENDOR_CONFIRM_TAG),
                'date': strip_middle_dots(s.get('date') or date),
                'signature': strip_middle_dots(s.get('signature') or '서명 또는 직인'),
            })
    if not sign_off:
        sign_off = [
            {'role': '작성', 'department': '수행 PMO', 'name': author, 'date': date, 'signature': '서명'},
            {'role': '검토', 'department': '품질보증팀', 'name': VENDOR_CONFIRM_TAG, 'date': date, 'signature': '서명'},
            {'role': '승인', 'department': organization, 'name': VENDOR_CONFIRM_TAG, 'date': date, 'signature': '서명'},
        ]

    return {
        'title': title,
        'subtitle': subtitle,
        'project_type': project_type,
        'organization': organization,
        'author': author,
        'date': date,
        'version': version,
        'document_id': document_id,
        'confidentiality': confidentiality,
        'summary': summary,
        'revision_history': revisions,
        'sections': sections,
        'sign_off': sign_off,
    }


# ---------------------------------------------------------------------------
# 1. Pure-Python Native OWPML .hwpx Builder & Round-Trip Verifier
# ---------------------------------------------------------------------------

def _el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> ET.Element:
    elem = ET.Element(tag, attrib or {})
    if text is not None:
        elem.text = text
    return elem


def _sub(parent: ET.Element, tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> ET.Element:
    elem = ET.SubElement(parent, tag, attrib or {})
    if text is not None:
        elem.text = text
    return elem


def _xml_bytes(root: ET.Element, *, standalone: bool = True) -> bytes:
    body = ET.tostring(root, encoding='utf-8', xml_declaration=False)
    decl = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' if standalone else b'<?xml version="1.0" encoding="UTF-8"?>\n'
    return decl + body


def _hwpx_build_version_xml() -> bytes:
    ET.register_namespace('hv', _HV_NS)
    root = _el(
        f'{{{_HV_NS}}}HCFVersion',
        {
            'targetApplication': 'WORDPROCESSOR',
            'major': '5',
            'minor': '1',
            'micro': '0',
            'buildNumber': '1',
            'os': '1',
            'xmlVersion': '1.4',
            'application': 'Hancom Office Hangul',
            'appVersion': '12, 0, 0, 0',
        },
    )
    return _xml_bytes(root)


def _hwpx_build_container_xml() -> bytes:
    ET.register_namespace('ocf', _OCF_NS)
    ET.register_namespace('hpf', _HPF_NS)
    root = _el(f'{{{_OCF_NS}}}container')
    rootfiles = _sub(root, f'{{{_OCF_NS}}}rootfiles')
    _sub(
        rootfiles,
        f'{{{_OCF_NS}}}rootfile',
        {
            'full-path': 'Contents/content.hpf',
            'media-type': 'application/hwpml-package+xml',
        },
    )
    return _xml_bytes(root)


def _hwpx_build_manifest_xml() -> bytes:
    ET.register_namespace('odf', _ODF_NS)
    root = _el(f'{{{_ODF_NS}}}manifest')
    return _xml_bytes(root)


def _hwpx_build_content_hpf(doc: dict[str, Any]) -> bytes:
    ET.register_namespace('opf', _OPF_NS)
    root = _el(
        f'{{{_OPF_NS}}}package',
        {'version': '', 'unique-identifier': '', 'id': ''},
    )
    meta = _sub(root, f'{{{_OPF_NS}}}metadata')
    _sub(meta, f'{{{_OPF_NS}}}title', text=doc['title'])
    _sub(meta, f'{{{_OPF_NS}}}language', text='ko')
    _sub(meta, f'{{{_OPF_NS}}}meta', {'name': 'creator', 'content': 'text'}, text=doc['author'])
    _sub(meta, f'{{{_OPF_NS}}}meta', {'name': 'date', 'content': 'text'}, text=doc['date'])

    manifest = _sub(root, f'{{{_OPF_NS}}}manifest')
    _sub(manifest, f'{{{_OPF_NS}}}item', {'id': 'header', 'href': 'header.xml', 'media-type': 'application/xml'})
    _sub(manifest, f'{{{_OPF_NS}}}item', {'id': 'section0', 'href': 'section0.xml', 'media-type': 'application/xml'})

    spine = _sub(root, f'{{{_OPF_NS}}}spine')
    _sub(spine, f'{{{_OPF_NS}}}itemref', {'idref': 'section0'})
    return _xml_bytes(root)


def _hwpx_build_header_xml(profile: dict[str, Any]) -> bytes:
    ET.register_namespace('hh', _HH_NS)
    ET.register_namespace('hc', _HC_NS)
    pal = profile['palette']
    body_font = profile['typography']['body_font']
    head_font = profile['typography']['heading_font']

    root = _el(f'{{{_HH_NS}}}head', {'version': '1.4', 'secCnt': '1'})
    _sub(root, f'{{{_HH_NS}}}beginNum', {'page': '1', 'footnote': '1', 'endnote': '1', 'pic': '1', 'tbl': '1', 'equation': '1'})
    ref_list = _sub(root, f'{{{_HH_NS}}}refList')

    # Fontfaces
    fontfaces = _sub(ref_list, f'{{{_HH_NS}}}fontfaces', {'itemCnt': '2'})
    for lang in ('HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER', 'SYMBOL', 'USER'):
        ff = _sub(fontfaces, f'{{{_HH_NS}}}fontface', {'lang': lang, 'fontCnt': '2'})
        _sub(ff, f'{{{_HH_NS}}}font', {'id': '0', 'face': body_font, 'type': 'TTF', 'isEmbedded': '0'})
        _sub(ff, f'{{{_HH_NS}}}font', {'id': '1', 'face': head_font, 'type': 'TTF', 'isEmbedded': '0'})

    # BorderFills: 1=plain, 2=header fill, 3=cell bordered, 4=alt row, 5=info callout, 6=confirm callout
    bfs = _sub(ref_list, f'{{{_HH_NS}}}borderFills', {'itemCnt': '6'})
    bf_specs = [
        ('1', 'NONE', '#FFFFFF', '#FFFFFF'),
        ('2', 'SOLID', pal['paper_line'], pal['accent']),
        ('3', 'SOLID', pal['paper_line'], '#FFFFFF'),
        ('4', 'SOLID', pal['paper_line'], pal['paper_surface']),
        ('5', 'SOLID', pal['accent'], pal['paper_surface']),
        ('6', 'SOLID', pal['highlight'], '#FFFBEB'),
    ]
    for bf_id, btype, bcolor, fcolor in bf_specs:
        bf = _sub(bfs, f'{{{_HH_NS}}}borderFill', {'id': bf_id, 'threeD': '0', 'shadow': '0', 'centerLine': 'NONE', 'breakCellSeparateLine': '0'})
        for side in ('leftBorder', 'rightBorder', 'topBorder', 'bottomBorder'):
            width = '0.4 mm' if (bf_id in ('5', '6') and side == 'leftBorder') else '0.12 mm'
            _sub(bf, f'{{{_HH_NS}}}{side}', {'type': btype, 'width': width if btype != 'NONE' else '0.1 mm', 'color': bcolor})
        fill_brush = _sub(bf, f'{{{_HH_NS}}}fillBrush')
        _sub(fill_brush, f'{{{_HC_NS}}}winBrush', {'faceColor': fcolor, 'hatchColor': '#999999', 'alpha': '0'})

    # CharProperties: 0=body, 1=title, 2=h1, 3=h2, 4=h3, 5=tbl_header, 6=muted, 7=callout
    cps = _sub(ref_list, f'{{{_HH_NS}}}charProperties', {'itemCnt': '8'})
    cp_specs = [
        ('0', '1000', pal['paper_ink'], False),
        ('1', '2000', pal['paper_ink'], True),
        ('2', '1500', pal['accent'], True),
        ('3', '1250', pal['paper_ink'], True),
        ('4', '1100', pal['paper_ink'], True),
        ('5', '1000', pal['on_accent'], True),
        ('6', '900', pal['paper_muted'], False),
        ('7', '1000', pal['paper_ink'], True),
    ]
    for cp_id, height, color, is_bold in cp_specs:
        cp = _sub(cps, f'{{{_HH_NS}}}charPr', {
            'id': cp_id,
            'height': height,
            'textColor': color,
            'shadeColor': 'none',
            'useFontSpace': '0',
            'useKerning': '0',
            'symMark': 'NONE',
            'borderFillIDRef': '1',
        })
        fref = '1' if is_bold else '0'
        _sub(cp, f'{{{_HH_NS}}}fontRef', {k: fref for k in ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user')})
        if is_bold:
            _sub(cp, f'{{{_HH_NS}}}bold')

    # ParaProperties: 0=left, 1=center, 2=heading, 3=bullet
    pps = _sub(ref_list, f'{{{_HH_NS}}}paraProperties', {'itemCnt': '4'})
    for pp_id, align, indent in (('0', 'LEFT', '0'), ('1', 'CENTER', '0'), ('2', 'LEFT', '0'), ('3', 'LEFT', '400')):
        pp = _sub(pps, f'{{{_HH_NS}}}paraPr', {'id': pp_id, 'tabPrIDRef': '0', 'condense': '0', 'fontLineHeight': '0', 'snapToGrid': '1', 'suppressLineNumbers': '0', 'checked': '0'})
        _sub(pp, f'{{{_HH_NS}}}align', {'horizontal': align, 'vertical': 'BASELINE'})
        margin = _sub(pp, f'{{{_HH_NS}}}margin')
        _sub(margin, f'{{{_HC_NS}}}intent', {'value': '0', 'unit': 'HWPUNIT'})
        _sub(margin, f'{{{_HC_NS}}}left', {'value': indent, 'unit': 'HWPUNIT'})
        _sub(margin, f'{{{_HC_NS}}}right', {'value': '0', 'unit': 'HWPUNIT'})
        _sub(margin, f'{{{_HC_NS}}}prev', {'value': '600' if pp_id == '2' else '0', 'unit': 'HWPUNIT'})
        _sub(margin, f'{{{_HC_NS}}}next', {'value': '300' if pp_id == '2' else '200', 'unit': 'HWPUNIT'})
        _sub(pp, f'{{{_HH_NS}}}lineSpacing', {'type': 'PERCENT', 'value': '150', 'unit': 'HWPUNIT'})

    styles = _sub(ref_list, f'{{{_HH_NS}}}styles', {'itemCnt': '4'})
    for st_id, st_name, para_ref, char_ref in (
        ('0', 'Normal', '0', '0'),
        ('1', 'Heading 1', '2', '2'),
        ('2', 'Heading 2', '2', '3'),
        ('3', 'Heading 3', '2', '4'),
    ):
        _sub(styles, f'{{{_HH_NS}}}style', {
            'id': st_id,
            'type': 'PARA',
            'name': st_name,
            'engName': st_name,
            'paraPrIDRef': para_ref,
            'charPrIDRef': char_ref,
            'nextStyleIDRef': '0',
            'langID': '1042',
            'lockForm': '0',
        })
    return _xml_bytes(root)


def _hwpx_add_para(
    parent: ET.Element,
    text: str,
    *,
    para_id: int,
    para_pr: str = '0',
    char_pr: str = '0',
    style_id: str = '0',
) -> ET.Element:
    p = _sub(parent, f'{{{HP}}}p', {
        'id': str(para_id),
        'paraPrIDRef': para_pr,
        'styleIDRef': style_id,
        'pageBreak': '0',
        'columnBreak': '0',
        'merged': '0',
    })
    run = _sub(p, f'{{{HP}}}run', {'charPrIDRef': char_pr})
    _sub(run, f'{{{HP}}}t', text=text)
    return p


def _hwpx_add_table(
    parent: ET.Element,
    headers: list[str],
    rows: list[list[str]],
    *,
    next_id: list[int],
    header_bf: str = '2',
    body_bf: str = '3',
    alt_bf: str = '4',
    header_char_pr: str = '5',
    body_char_pr: str = '0',
) -> None:
    """Append an OWPML `hp:tbl` inside `hp:p/hp:run` with complete cellAddr/cellSpan grid."""
    all_rows: list[tuple[list[str], bool]] = []
    if headers:
        all_rows.append((headers, True))
    for r in rows:
        all_rows.append((r, False))
    if not all_rows:
        all_rows.append((['항목'], True))

    col_cnt = max(len(r[0]) for r in all_rows)
    row_cnt = len(all_rows)
    total_w = 42520
    col_w = max(4000, total_w // max(1, col_cnt))

    next_id[0] += 1
    p = _sub(parent, f'{{{HP}}}p', {'id': str(next_id[0]), 'paraPrIDRef': '0', 'styleIDRef': '0'})
    run = _sub(p, f'{{{HP}}}run', {'charPrIDRef': body_char_pr})
    next_id[0] += 1
    tbl = _sub(run, f'{{{HP}}}tbl', {
        'id': str(next_id[0]),
        'zOrder': '0',
        'numberingType': 'TABLE',
        'textWrap': 'TOP_AND_BOTTOM',
        'textFlow': 'BOTH_SIDES',
        'lock': '0',
        'dropcapstyle': 'None',
        'pageBreak': 'CELL',
        'repeatHeader': '1',
        'rowCnt': str(row_cnt),
        'colCnt': str(col_cnt),
        'cellSpacing': '0',
        'borderFillIDRef': body_bf,
        'noAdjust': '0',
    })
    _sub(tbl, f'{{{HP}}}sz', {'width': str(col_w * col_cnt), 'widthRelTo': 'ABSOLUTE', 'height': str(row_cnt * 1800), 'heightRelTo': 'ABSOLUTE', 'protect': '0'})
    _sub(tbl, f'{{{HP}}}pos', {'treatAsChar': '1', 'affectLSpacing': '0', 'flowWithText': '1', 'allowOverlap': '0', 'holdAnchorAndSO': '0', 'vertRelTo': 'PARA', 'horzRelTo': 'COLUMN', 'vertAlign': 'TOP', 'horzAlign': 'LEFT', 'vertOffset': '0', 'horzOffset': '0'})

    for r_idx, (row_vals, is_hdr) in enumerate(all_rows):
        tr = _sub(tbl, f'{{{HP}}}tr')
        padded = list(row_vals) + [''] * (col_cnt - len(row_vals))
        for c_idx, cell_text in enumerate(padded):
            bf = header_bf if is_hdr else (alt_bf if r_idx % 2 == 0 else body_bf)
            cpr = header_char_pr if is_hdr else body_char_pr
            tc = _sub(tr, f'{{{HP}}}tc', {
                'name': '',
                'header': '1' if is_hdr else '0',
                'hasMargin': '0',
                'protect': '0',
                'editable': '0',
                'dirty': '0',
                'borderFillIDRef': bf,
            })
            sub_list = _sub(tc, f'{{{HP}}}subList', {
                'id': '',
                'textDirection': 'HORIZONTAL',
                'lineWrap': 'BREAK',
                'vertAlign': 'CENTER',
            })
            next_id[0] += 1
            _hwpx_add_para(sub_list, strip_middle_dots(cell_text), para_id=next_id[0], para_pr='0', char_pr=cpr)
            _sub(tc, f'{{{HP}}}cellAddr', {'colAddr': str(c_idx), 'rowAddr': str(r_idx)})
            _sub(tc, f'{{{HP}}}cellSpan', {'colSpan': '1', 'rowSpan': '1'})
            _sub(tc, f'{{{HP}}}cellSz', {'width': str(col_w), 'height': '1600'})
            _sub(tc, f'{{{HP}}}cellMargin', {'left': '510', 'right': '510', 'top': '283', 'bottom': '283'})


def _hwpx_add_callout(parent: ET.Element, callout: dict[str, str], *, next_id: list[int]) -> None:
    is_confirm = callout['kind'] == 'confirm' or VENDOR_CONFIRM_TAG in callout['text']
    bf_id = '6' if is_confirm else '5'
    label = f"[{callout['title']}] {callout['text']}"
    _hwpx_add_table(
        parent,
        [],
        [[label]],
        next_id=next_id,
        header_bf=bf_id,
        body_bf=bf_id,
        alt_bf=bf_id,
        header_char_pr='7',
        body_char_pr='7',
    )


def _hwpx_build_section_xml(doc: dict[str, Any]) -> tuple[bytes, str]:
    ET.register_namespace('hs', HS)
    ET.register_namespace('hp', HP)
    sec = _el(f'{{{HS}}}sec')
    next_id = [100]
    preview_lines: list[str] = []

    def add_p(text: str, *, para_pr: str = '0', char_pr: str = '0', style_id: str = '0') -> None:
        clean = strip_middle_dots(text)
        if not clean:
            return
        next_id[0] += 1
        _hwpx_add_para(sec, clean, para_id=next_id[0], para_pr=para_pr, char_pr=char_pr, style_id=style_id)
        preview_lines.append(clean)

    # 1. Cover block
    add_p(f"[{doc['project_type']}] {doc['confidentiality']}", para_pr='0', char_pr='6')
    add_p(doc['title'], para_pr='0', char_pr='1')
    if doc['subtitle']:
        add_p(doc['subtitle'], para_pr='0', char_pr='6')

    meta_rows = [
        ['문서 번호', doc['document_id'], '버전', doc['version']],
        ['발주 및 대상 기관', doc['organization'], '작성 일자', doc['date']],
        ['작성 주체', doc['author'], '사업 유형', doc['project_type']],
    ]
    _hwpx_add_table(sec, ['항목', '내용', '항목', '내용'], meta_rows, next_id=next_id)
    preview_lines.extend([' | '.join(r) for r in meta_rows])

    if doc['summary']:
        _hwpx_add_callout(sec, {'kind': 'info', 'title': '문서 요약', 'text': doc['summary']}, next_id=next_id)
        preview_lines.append(doc['summary'])

    # 2. Document Control / Revision History
    add_p('문서 제개정 이력', para_pr='2', char_pr='2', style_id='1')
    rev_rows = [[r['version'], r['date'], r['author'], r['summary']] for r in doc['revision_history']]
    _hwpx_add_table(sec, ['버전', '일자', '작성자', '변경 내용'], rev_rows, next_id=next_id)
    preview_lines.extend([' | '.join(r) for r in rev_rows])

    # 3. Sections
    for s in doc['sections']:
        lvl = s['level']
        c_pr = {1: '2', 2: '3', 3: '4'}.get(lvl, '3')
        st_id = {1: '1', 2: '2', 3: '3'}.get(lvl, '2')
        add_p(f"{s['number']}. {s['title']}", para_pr='2', char_pr=c_pr, style_id=st_id)

        if s['blocks']:
            for blk in s['blocks']:
                btype = blk['type']
                if btype == 'paragraph':
                    add_p(blk['text'], para_pr='0', char_pr='0')
                elif btype == 'bullets':
                    for item in blk['items']:
                        add_p(f"- {item}", para_pr='3', char_pr='0')
                elif btype == 'table':
                    tbl = blk['table']
                    if tbl['caption']:
                        add_p(tbl['caption'], para_pr='0', char_pr='6')
                    _hwpx_add_table(sec, tbl['headers'], tbl['rows'], next_id=next_id)
                elif btype == 'callout':
                    _hwpx_add_callout(sec, blk['callout'], next_id=next_id)

        for p_txt in s['paragraphs']:
            add_p(p_txt, para_pr='0', char_pr='0')
        for b_txt in s['bullets']:
            add_p(f"- {b_txt}", para_pr='3', char_pr='0')
        for tbl in s['tables']:
            if tbl['caption']:
                add_p(tbl['caption'], para_pr='0', char_pr='6')
            _hwpx_add_table(sec, tbl['headers'], tbl['rows'], next_id=next_id)
            preview_lines.extend([' | '.join(r) for r in tbl['rows']])
        for co in s['callouts']:
            _hwpx_add_callout(sec, co, next_id=next_id)
            preview_lines.append(co['text'])

    # 4. Sign-off / Approval Block
    add_p('검토 및 승인', para_pr='2', char_pr='2', style_id='1')
    sign_rows = [[s['role'], s['department'], s['name'], s['date'], s['signature']] for s in doc['sign_off']]
    _hwpx_add_table(sec, ['구분', '소속 부서', '성명', '일자', '서명 확인'], sign_rows, next_id=next_id)
    preview_lines.extend([' | '.join(r) for r in sign_rows])

    return _xml_bytes(sec), '\n'.join(preview_lines) + '\n'


def build_hwpx_document(
    doc_spec: dict[str, Any],
    out_hwpx: str | Path,
    *,
    profile_spec: dict[str, Any] | str | None = None,
) -> dict[str, Any]:
    """Build a valid KS X 6101 OWPML `.hwpx` package in pure Python."""
    doc = _normalize_doc_spec(doc_spec)
    profile = _resolve_profile(profile_spec)
    out_path = Path(out_hwpx)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    section_bytes, preview_text = _hwpx_build_section_xml(doc)
    members: list[tuple[str, bytes, int]] = [
        ('mimetype', b'application/hwp+zip', zipfile.ZIP_STORED),
        ('version.xml', _hwpx_build_version_xml(), zipfile.ZIP_DEFLATED),
        ('META-INF/container.xml', _hwpx_build_container_xml(), zipfile.ZIP_DEFLATED),
        ('META-INF/manifest.xml', _hwpx_build_manifest_xml(), zipfile.ZIP_DEFLATED),
        ('Contents/content.hpf', _hwpx_build_content_hpf(doc), zipfile.ZIP_DEFLATED),
        ('Contents/header.xml', _hwpx_build_header_xml(profile), zipfile.ZIP_DEFLATED),
        ('Contents/section0.xml', section_bytes, zipfile.ZIP_DEFLATED),
        ('Preview/PrvText.txt', preview_text.encode('utf-8'), zipfile.ZIP_DEFLATED),
    ]

    tmp_path = out_path.with_suffix(out_path.suffix + '.tmp')
    with zipfile.ZipFile(tmp_path, 'w') as zf:
        for arcname, payload, comp in members:
            zi = zipfile.ZipInfo(arcname)
            zi.compress_type = comp
            zf.writestr(zi, payload, compress_type=comp)
    tmp_path.replace(out_path)

    roundtrip = verify_hwpx_roundtrip(out_path)
    return {
        'format': 'hwpx',
        'path': str(out_path),
        'sha256': roundtrip['sha256'],
        'section_count': len(doc['sections']),
        'verification': roundtrip,
    }


def verify_hwpx_roundtrip(hwpx_path: str | Path) -> dict[str, Any]:
    """Verify `.hwpx` ZIP structure, XML well-formedness, and `apex58_hancom.extract()` round-trip."""
    p = Path(hwpx_path)
    errors: list[str] = []
    xml_errors: list[str] = []

    if not p.is_file():
        return {
            'status': 'FAIL',
            'passed': False,
            'hwpx_path': str(p),
            'sha256': None,
            'errors': ['HWPX file missing'],
        }

    file_sha = sha(p)
    names: list[str] = []
    mimetype_first_stored = False
    required_present = False

    try:
        with zipfile.ZipFile(p, 'r') as zf:
            bad_crc = zf.testzip()
            if bad_crc is not None:
                errors.append(f'Corrupt ZIP entry CRC: {bad_crc}')
            infos = zf.infolist()
            names = [i.filename for i in infos]
            if infos:
                first = infos[0]
                mimetype_first_stored = (
                    first.filename == 'mimetype'
                    and first.compress_type == zipfile.ZIP_STORED
                    and zf.read('mimetype') == b'application/hwp+zip'
                )
            if not mimetype_first_stored:
                errors.append('mimetype must be the first ZIP entry, uncompressed (ZIP_STORED), with application/hwp+zip')

            missing = [m for m in HWPX_REQUIRED_MEMBERS if m not in set(names)]
            required_present = len(missing) == 0
            if missing:
                errors.append(f'Missing required HWPX members: {missing}')

            for name in names:
                if name.endswith(('.xml', '.hpf')):
                    try:
                        safe_xml_fromstring(zf.read(name))
                    except Exception as exc:
                        xml_errors.append(f'{name}: {exc}')
            if xml_errors:
                errors.extend(xml_errors)
    except Exception as exc:
        errors.append(f'ZIP inspection failed: {exc}')

    units: list[dict[str, Any]] = []
    try:
        units = hancom_extract(p)
    except Exception as exc:
        errors.append(f'apex58_hancom.extract failed: {exc}')

    texts = [u for u in units if u.get('kind') == 'text']
    tables = [u for u in units if u.get('kind') == 'table']
    cells = [u for u in units if u.get('kind') == 'cell']
    all_full_grid = all(bool(t.get('details', {}).get('full_grid')) for t in tables) if tables else True
    if not all_full_grid:
        errors.append('One or more extracted HWPX tables failed full_grid coverage')

    dots_found = sorted({
        ch
        for u in texts
        for ch in _find_middle_dots(u.get('text', ''))
    })
    if dots_found:
        errors.append(f'Prohibited middle dots in HWPX text: {dots_found}')
    if not texts:
        errors.append('No text units extracted from HWPX')

    passed = len(errors) == 0
    return {
        'status': 'PASS' if passed else 'FAIL',
        'structure_status': 'VALID_XML_SCHEMA' if passed else 'INVALID_STRUCTURE',
        'host_typesetting_status': 'UNVERIFIED_HOST',
        'passed': passed,
        'hwpx_path': str(p),
        'sha256': file_sha,
        'zip_entry_count': len(names),
        'mimetype_first_stored': mimetype_first_stored,
        'required_members_present': required_present,
        'xml_errors': xml_errors,
        'extracted_unit_count': len(units),
        'text_unit_count': len(texts),
        'table_count': len(tables),
        'cell_count': len(cells),
        'all_tables_full_grid': all_full_grid,
        'middle_dot_count': len(dots_found),
        'middle_dots_found': dots_found,
        'sample_texts': [u['text'] for u in texts[:5]],
        'errors': errors,
    }


# ---------------------------------------------------------------------------
# 2. Executive .docx Builder & Verifier
# ---------------------------------------------------------------------------

def _docx_rgb(hex_color: str) -> RGBColor:
    r, g, b = _hex_to_rgb(hex_color)
    return RGBColor(r, g, b)


def _docx_set_run_font(run: Any, font_name: str, *, size_pt: float | None = None, bold: bool | None = None, color_hex: str | None = None) -> None:
    run.font.name = font_name
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if color_hex is not None:
        run.font.color.rgb = _docx_rgb(color_hex)

    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn('w:rFonts'))
    if r_fonts is None:
        r_fonts = OxmlElement('w:rFonts')
        r_pr.insert(0, r_fonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        r_fonts.set(qn(attr), font_name)


def _docx_set_cell_shading(cell: Any, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn('w:shd')):
        tc_pr.remove(existing)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    tc_pr.append(shd)


def _docx_set_cell_margins(cell: Any, *, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn('w:tcMar')):
        tc_pr.remove(existing)
    mar = OxmlElement('w:tcMar')
    for side, val in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
        node = OxmlElement(f'w:{side}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        mar.append(node)
    tc_pr.append(mar)


def _docx_set_table_borders(table: Any, line_hex: str, *, outer_sz: str = '6', inner_sz: str = '4') -> None:
    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn('w:tblBorders')):
        tbl_pr.remove(existing)
    col = line_hex.lstrip('#')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{col}"/>'
        f'<w:bottom w:val="single" w:sz="{outer_sz}" w:space="0" w:color="{col}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="{inner_sz}" w:space="0" w:color="{col}"/>'
        f'<w:insideV w:val="single" w:sz="{inner_sz}" w:space="0" w:color="{col}"/>'
        f'</w:tblBorders>'
    )
    tbl_pr.append(borders)


def _docx_mark_header_row(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn('w:tblHeader')) is None:
        tr_pr.append(OxmlElement('w:tblHeader'))
    if tr_pr.find(qn('w:cantSplit')) is None:
        tr_pr.append(OxmlElement('w:cantSplit'))


def _docx_mark_cant_split(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn('w:cantSplit')) is None:
        tr_pr.append(OxmlElement('w:cantSplit'))


def _docx_add_para_bottom_border(paragraph: Any, color_hex: str, *, sz: str = '12') -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex.lstrip("#")}"/>'
        f'</w:pBdr>'
    )
    p_pr.append(p_bdr)


def _docx_add_page_number_fields(paragraph: Any, font_name: str, color_hex: str) -> None:
    """Insert Word PAGE / NUMPAGES fields into a footer paragraph."""
    def add_field(instr: str) -> None:
        r_begin = paragraph.add_run()
        _docx_set_run_font(r_begin, font_name, size_pt=8.5, color_hex=color_hex)
        fld_begin = OxmlElement('w:fldChar')
        fld_begin.set(qn('w:fldCharType'), 'begin')
        r_begin._r.append(fld_begin)

        r_instr = paragraph.add_run()
        _docx_set_run_font(r_instr, font_name, size_pt=8.5, color_hex=color_hex)
        it = OxmlElement('w:instrText')
        it.set(qn('xml:space'), 'preserve')
        it.text = f' {instr} '
        r_instr._r.append(it)

        r_sep = paragraph.add_run()
        _docx_set_run_font(r_sep, font_name, size_pt=8.5, color_hex=color_hex)
        fld_sep = OxmlElement('w:fldChar')
        fld_sep.set(qn('w:fldCharType'), 'separate')
        r_sep._r.append(fld_sep)

        r_val = paragraph.add_run('1')
        _docx_set_run_font(r_val, font_name, size_pt=8.5, color_hex=color_hex)

        r_end = paragraph.add_run()
        _docx_set_run_font(r_end, font_name, size_pt=8.5, color_hex=color_hex)
        fld_end = OxmlElement('w:fldChar')
        fld_end.set(qn('w:fldCharType'), 'end')
        r_end._r.append(fld_end)

    r_pre = paragraph.add_run('Page ')
    _docx_set_run_font(r_pre, font_name, size_pt=8.5, color_hex=color_hex)
    add_field('PAGE')
    r_mid = paragraph.add_run(' / ')
    _docx_set_run_font(r_mid, font_name, size_pt=8.5, color_hex=color_hex)
    add_field('NUMPAGES')


def _docx_add_styled_table(
    document: Document,
    headers: list[str],
    rows: list[list[str]],
    profile: dict[str, Any],
    *,
    col_widths: list[float] | None = None,
) -> Any:
    pal = profile['palette']
    body_font = profile['typography']['body_font']
    col_cnt = max([len(headers)] + [len(r) for r in rows] + [1])
    total_rows = (1 if headers else 0) + len(rows)
    tbl = document.add_table(rows=max(1, total_rows), cols=col_cnt)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    _docx_set_table_borders(tbl, pal['paper_line'])

    usable_width_mm = 166.0
    widths_mm: list[float]
    if col_widths and len(col_widths) == col_cnt and sum(col_widths) > 0:
        total_w = sum(col_widths)
        widths_mm = [usable_width_mm * (w / total_w) for w in col_widths]
    else:
        widths_mm = [usable_width_mm / col_cnt] * col_cnt

    row_cursor = 0
    if headers:
        hdr_row = tbl.rows[0]
        _docx_mark_header_row(hdr_row)
        for c_idx in range(col_cnt):
            cell = hdr_row.cells[c_idx]
            cell.width = Mm(widths_mm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _docx_set_cell_shading(cell, pal['accent'])
            _docx_set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = headers[c_idx] if c_idx < len(headers) else ''
            run = p.add_run(strip_middle_dots(txt))
            _docx_set_run_font(run, body_font, size_pt=9.5, bold=True, color_hex=pal['on_accent'])
        row_cursor = 1

    for r_i, r_vals in enumerate(rows):
        row = tbl.rows[row_cursor + r_i]
        _docx_mark_cant_split(row)
        fill = pal['paper_surface'] if r_i % 2 == 1 else pal['paper_bg']
        for c_idx in range(col_cnt):
            cell = row.cells[c_idx]
            cell.width = Mm(widths_mm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _docx_set_cell_shading(cell, fill)
            _docx_set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = r_vals[c_idx] if c_idx < len(r_vals) else ''
            clean_txt = strip_middle_dots(txt)
            is_confirm = VENDOR_CONFIRM_TAG in clean_txt
            run = p.add_run(clean_txt)
            _docx_set_run_font(
                run,
                body_font,
                size_pt=9.0,
                bold=is_confirm,
                color_hex=pal['highlight'] if is_confirm else pal['paper_ink'],
            )
    spacer = document.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return tbl


def _docx_add_callout(document: Document, callout: dict[str, str], profile: dict[str, Any]) -> Any:
    pal = profile['palette']
    body_font = profile['typography']['body_font']
    is_confirm = callout['kind'] == 'confirm' or VENDOR_CONFIRM_TAG in callout['text']
    is_warn = callout['kind'] == 'warning'
    border_hex = pal['highlight'] if (is_confirm or is_warn) else pal['accent']
    fill_hex = '#FFFBEB' if (is_confirm or is_warn) else pal['paper_surface']

    tbl = document.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    cell.width = Mm(166.0)
    _docx_mark_cant_split(tbl.rows[0])
    _docx_set_cell_shading(cell, fill_hex)
    _docx_set_cell_margins(cell, top=110, bottom=110, left=160, right=140)

    tbl_pr = tbl._tbl.tblPr
    for existing in tbl_pr.findall(qn('w:tblBorders')):
        tbl_pr.remove(existing)
    b_col = border_hex.lstrip('#')
    l_col = pal['paper_line'].lstrip('#')
    tbl_pr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{l_col}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{l_col}"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{b_col}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{l_col}"/>'
        f'</w:tblBorders>'
    ))

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r_title = p.add_run(strip_middle_dots(callout['title']))
    _docx_set_run_font(r_title, body_font, size_pt=9.5, bold=True, color_hex=border_hex if _contrast_ratio(border_hex, fill_hex) >= 4.5 else pal['paper_ink'])

    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    r_body = p2.add_run(strip_middle_dots(callout['text']))
    _docx_set_run_font(r_body, body_font, size_pt=9.5, bold=False, color_hex=pal['paper_ink'])

    spacer = document.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return tbl


def build_docx_document(
    doc_spec: dict[str, Any],
    out_docx: str | Path,
    *,
    profile_spec: dict[str, Any] | str | None = None,
) -> dict[str, Any]:
    """Build an executive `.docx` deliverable with cover, TOC, Heading 1-3, shaded tables, and sign-off."""
    doc = _normalize_doc_spec(doc_spec)
    profile = _resolve_profile(profile_spec)
    pal = profile['palette']
    head_font = profile['typography']['heading_font']
    body_font = profile['typography']['body_font']

    document = Document()
    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(22)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(22)
    section.right_margin = Mm(22)
    section.different_first_page_header_footer = True

    # Configure base Normal and Heading 1-3 styles
    normal_style = document.styles['Normal']
    normal_style.font.name = body_font
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = _docx_rgb(pal['paper_ink'])
    for h_level, h_pt, h_color in (
        (1, 16, pal['accent']),
        (2, 13, pal['paper_ink']),
        (3, 11, pal['paper_ink']),
    ):
        st = document.styles[f'Heading {h_level}']
        st.font.name = head_font
        st.font.size = Pt(h_pt)
        st.font.bold = True
        st.font.color.rgb = _docx_rgb(h_color)

    # Running header & footer (pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    h_run = hp.add_run(f"{doc['title']}  |  {doc['organization']} ({doc['version']})")
    _docx_set_run_font(h_run, body_font, size_pt=8.5, color_hex=pal['paper_muted'])
    _docx_add_para_bottom_border(hp, pal['paper_line'], sz='4')

    ftr = section.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    f_run = fp.add_run(f"{doc['confidentiality']}    |    ")
    _docx_set_run_font(f_run, body_font, size_pt=8.5, color_hex=pal['paper_muted'])
    _docx_add_page_number_fields(fp, body_font, pal['paper_muted'])

    # Cover Page
    p_badge = document.add_paragraph()
    p_badge.paragraph_format.space_before = Pt(18)
    p_badge.paragraph_format.space_after = Pt(6)
    r_badge = p_badge.add_run(f"[{doc['project_type']}]  {doc['document_id']}")
    _docx_set_run_font(r_badge, head_font, size_pt=10.5, bold=True, color_hex=pal['accent'])

    p_title = document.add_paragraph()
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(8)
    r_title = p_title.add_run(doc['title'])
    _docx_set_run_font(r_title, head_font, size_pt=24, bold=True, color_hex=pal['paper_ink'])
    _docx_add_para_bottom_border(p_title, pal['accent'], sz='18')

    if doc['subtitle']:
        p_sub = document.add_paragraph()
        p_sub.paragraph_format.space_before = Pt(4)
        p_sub.paragraph_format.space_after = Pt(18)
        r_sub = p_sub.add_run(doc['subtitle'])
        _docx_set_run_font(r_sub, body_font, size_pt=12.5, color_hex=pal['paper_muted'])

    meta_rows = [
        ['발주 및 대상 기관', doc['organization'], '문서 번호', doc['document_id']],
        ['작성 주체', doc['author'], '작성 일자', doc['date']],
        ['문서 버전', doc['version'], '보안 등급', doc['confidentiality']],
    ]
    _docx_add_styled_table(document, ['항목', '내용', '항목', '내용'], meta_rows, profile, col_widths=[22, 28, 20, 30])

    if doc['summary']:
        _docx_add_callout(document, {'kind': 'info', 'title': '핵심 요약 (Executive Summary)', 'text': doc['summary']}, profile)

    document.add_page_break()

    # Document Control & Section TOC Summary
    h_ctrl = document.add_heading('문서 제개정 이력 및 목차', level=1)
    for r in h_ctrl.runs:
        _docx_set_run_font(r, head_font, size_pt=15, bold=True, color_hex=pal['accent'])
    _docx_add_para_bottom_border(h_ctrl, pal['accent'], sz='8')

    rev_rows = [[r['version'], r['date'], r['author'], r['summary']] for r in doc['revision_history']]
    _docx_add_styled_table(document, ['버전', '일자', '작성자', '변경 내용'], rev_rows, profile, col_widths=[14, 20, 22, 44])

    if doc['sections']:
        p_toc = document.add_heading('목차 요약 (Table of Contents)', level=2)
        for r in p_toc.runs:
            _docx_set_run_font(r, head_font, size_pt=12.5, bold=True, color_hex=pal['paper_ink'])
        toc_rows = [[s['number'], ('  ' * (s['level'] - 1)) + s['title'], f"Heading {s['level']}"] for s in doc['sections']]
        _docx_add_styled_table(document, ['번호', '장 및 절 제목', '구분'], toc_rows, profile, col_widths=[15, 65, 20])

    # Sections
    for s in doc['sections']:
        lvl = s['level']
        h_size = {1: 15.5, 2: 12.5, 3: 11.0}.get(lvl, 12.0)
        h_color = pal['accent'] if lvl == 1 else pal['paper_ink']
        h = document.add_heading(f"{s['number']}. {s['title']}", level=lvl)
        h.paragraph_format.space_before = Pt(12 if lvl == 1 else 8)
        h.paragraph_format.space_after = Pt(4)
        h.paragraph_format.keep_with_next = True
        for r in h.runs:
            _docx_set_run_font(r, head_font, size_pt=h_size, bold=True, color_hex=h_color)
        if lvl == 1:
            _docx_add_para_bottom_border(h, pal['paper_line'], sz='6')

        def emit_para(text: str) -> None:
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.line_spacing = 1.25
            r = p.add_run(strip_middle_dots(text))
            _docx_set_run_font(r, body_font, size_pt=10.0, color_hex=pal['paper_ink'])

        def emit_bullet(text: str) -> None:
            p = document.add_paragraph(style='List Bullet')
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            r = p.add_run(strip_middle_dots(text))
            _docx_set_run_font(r, body_font, size_pt=9.8, color_hex=pal['paper_ink'])

        def emit_table(tbl: dict[str, Any]) -> None:
            if tbl['caption']:
                cp = document.add_paragraph()
                cp.paragraph_format.space_before = Pt(4)
                cp.paragraph_format.space_after = Pt(2)
                cp.paragraph_format.keep_with_next = True
                cr = cp.add_run(tbl['caption'])
                _docx_set_run_font(cr, body_font, size_pt=9.0, bold=True, color_hex=pal['paper_muted'])
            _docx_add_styled_table(document, tbl['headers'], tbl['rows'], profile, col_widths=tbl.get('col_widths') or None)

        if s['blocks']:
            for blk in s['blocks']:
                btype = blk['type']
                if btype == 'paragraph':
                    emit_para(blk['text'])
                elif btype == 'bullets':
                    for item in blk['items']:
                        emit_bullet(item)
                elif btype == 'table':
                    emit_table(blk['table'])
                elif btype == 'callout':
                    _docx_add_callout(document, blk['callout'], profile)

        for p_txt in s['paragraphs']:
            emit_para(p_txt)
        for b_txt in s['bullets']:
            emit_bullet(b_txt)
        for tbl in s['tables']:
            emit_table(tbl)
        for co in s['callouts']:
            _docx_add_callout(document, co, profile)

    # Approval / Sign-off Table
    h_sign = document.add_heading('검토 및 승인', level=1)
    h_sign.paragraph_format.space_before = Pt(14)
    h_sign.paragraph_format.keep_with_next = True
    for r in h_sign.runs:
        _docx_set_run_font(r, head_font, size_pt=15, bold=True, color_hex=pal['accent'])
    _docx_add_para_bottom_border(h_sign, pal['accent'], sz='8')

    sign_rows = [[s['role'], s['department'], s['name'], s['date'], s['signature']] for s in doc['sign_off']]
    _docx_add_styled_table(document, ['구분', '소속 부서', '성명', '일자', '서명 확인'], sign_rows, profile, col_widths=[14, 24, 24, 18, 20])

    out_path = Path(out_docx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(out_path.suffix + '.tmp')
    document.save(str(tmp_path))
    tmp_path.replace(out_path)

    verification = verify_docx_structure(out_path)
    return {
        'format': 'docx',
        'path': str(out_path),
        'sha256': verification['sha256'],
        'profile_id': profile['id'],
        'section_count': len(doc['sections']),
        'verification': verification,
    }


def verify_docx_structure(docx_path: str | Path) -> dict[str, Any]:
    """Inspect `.docx` paragraphs, headings, tables, page number fields, and middle dots."""
    p = Path(docx_path)
    errors: list[str] = []
    if not p.is_file():
        return {
            'status': 'FAIL',
            'passed': False,
            'docx_path': str(p),
            'sha256': None,
            'errors': ['DOCX file missing'],
        }

    file_sha = sha(p)
    has_page_num_field = False
    try:
        with zipfile.ZipFile(p, 'r') as zf:
            bad = zf.testzip()
            if bad is not None:
                errors.append(f'Corrupt DOCX ZIP member: {bad}')
            for member in zf.namelist():
                if member.endswith('.xml'):
                    raw = zf.read(member)
                    safe_xml_fromstring(raw)
                    if 'footer' in member and b'PAGE' in raw:
                        has_page_num_field = True
    except Exception as exc:
        errors.append(f'DOCX ZIP/XML check failed: {exc}')

    para_texts: list[str] = []
    heading_count = 0
    table_count = 0
    table_cell_count = 0
    header_count = 0
    footer_count = 0
    merged_cell_count = 0
    repeating_header_rows = 0
    revision_history_present = False

    try:
        doc = Document(str(p))
        for para in doc.paragraphs:
            txt = para.text.strip()
            if txt:
                para_texts.append(txt)
                if any(k in txt for k in ('변경 이력', '개정 이력', 'Revision History', '문서 통제')):
                    revision_history_present = True
            if para.style and para.style.name and para.style.name.startswith('Heading'):
                heading_count += 1
        for tbl in doc.tables:
            table_count += 1
            if tbl.rows:
                try:
                    trPr = tbl.rows[0]._tr.trPr
                    if trPr is not None and trPr.find(qn('w:tblHeader')) is not None:
                        repeating_header_rows += 1
                except Exception:
                    pass
            seen_tcs: set[int] = set()
            for row in tbl.rows:
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in seen_tcs:
                        merged_cell_count += 1
                        continue
                    seen_tcs.add(tc_id)
                    table_cell_count += 1
                    c_txt = cell.text.strip()
                    if c_txt:
                        para_texts.append(c_txt)
        for sec in doc.sections:
            for hdr_ftr, is_hdr in ((sec.header, True), (sec.footer, False)):
                texts = [hp.text.strip() for hp in hdr_ftr.paragraphs if hp.text.strip()]
                if texts:
                    if is_hdr:
                        header_count += 1
                    else:
                        footer_count += 1
                    para_texts.extend(texts)
    except Exception as exc:
        errors.append(f'python-docx open failed: {exc}')

    dots_found = sorted({ch for txt in para_texts for ch in _find_middle_dots(txt)})
    if dots_found:
        errors.append(f'Prohibited middle dots found in DOCX: {dots_found}')
    if not para_texts:
        errors.append('DOCX has no readable text')

    passed = len(errors) == 0
    return {
        'status': 'PASS' if passed else 'FAIL',
        'structure_status': 'VALID_XML_SCHEMA' if passed else 'INVALID_STRUCTURE',
        'host_typesetting_status': 'UNVERIFIED_HOST',
        'passed': passed,
        'docx_path': str(p),
        'sha256': file_sha,
        'paragraph_count': len(para_texts),
        'heading_count': heading_count,
        'table_count': table_count,
        'table_cell_count': table_cell_count,
        'merged_cell_count': merged_cell_count,
        'repeating_header_rows': repeating_header_rows,
        'revision_history_present': revision_history_present,
        'header_count': header_count,
        'footer_count': footer_count,
        'has_page_number_field': has_page_num_field,
        'middle_dot_count': len(dots_found),
        'middle_dots_found': dots_found,
        'errors': errors,
    }


def verify_host_typesetting(source_path: str | Path, *, timeout_sec: int = 90) -> dict[str, Any]:
    """Verify real host typesetting separately from XML structure check (LO for DOCX, Hancom COM for HWPX)."""
    src = Path(source_path).resolve()
    if not src.is_file():
        return {'host_typesetting_status': 'MISSING_FILE', 'verified': False, 'errors': [str(src)]}
    sfx = src.suffix.lower()
    if sfx == '.docx':
        with tempfile.TemporaryDirectory(prefix='apex85-typeset-') as td:
            out_pdf = Path(td) / f'{src.stem}.pdf'
            res = export_document_pdf(src, out_pdf)
            if res.get('status') == 'RENDERED' and out_pdf.is_file():
                try:
                    import fitz  # PyMuPDF
                    with fitz.open(str(out_pdf)) as pdf_doc:
                        pages = len(pdf_doc)
                        txt_len = sum(len(pdf_doc[i].get_text('text')) for i in range(pages))
                    ok = pages > 0 and txt_len > 0
                    return {
                        'host_typesetting_status': 'VERIFIED_HOST_RENDER' if ok else 'HOST_RENDER_EMPTY',
                        'verified': ok,
                        'provider': 'libreoffice',
                        'page_count': pages,
                        'extracted_chars': txt_len,
                        'pdf_sha256': res.get('sha256'),
                    }
                except Exception as exc:
                    return {'host_typesetting_status': 'HOST_INSPECT_FAILED', 'verified': False, 'errors': [str(exc)]}
            return {
                'host_typesetting_status': 'BLOCKED_HOST' if res.get('status') == 'LIBREOFFICE_UNAVAILABLE' else 'HOST_RENDER_FAILED',
                'verified': False,
                'provider': 'libreoffice',
                'detail': res,
            }
    if sfx in ('.hwpx', '.hwp'):
        if sys.platform != 'win32':
            return {'host_typesetting_status': 'UNVERIFIED_HOST', 'verified': False, 'reason': 'Hancom COM requires Windows'}
        with tempfile.TemporaryDirectory(prefix='apex85-hwp-host-') as td:
            clone_p = Path(td) / src.name
            out_pdf = Path(td) / f'{src.stem}.pdf'
            shutil.copyfile(src, clone_p)
            hwp_script = (
                "import sys, json, win32com.client\n"
                "src_p, pdf_p = sys.argv[1], sys.argv[2]\n"
                "hwp = win32com.client.DispatchEx('HWPFrame.HwpObject')\n"
                "try:\n"
                "    try:\n"
                "        hwp.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModuleExample')\n"
                "    except Exception:\n"
                "        pass\n"
                "    opened = bool(hwp.Open(src_p))\n"
                "    pages = int(getattr(hwp, 'PageCount', 0) or 0)\n"
                "    saved_pdf = False\n"
                "    try:\n"
                "        saved_pdf = bool(hwp.SaveAs(pdf_p, 'PDF'))\n"
                "    except Exception:\n"
                "        saved_pdf = False\n"
                "    print(json.dumps({'opened': opened, 'page_count': pages, 'saved_pdf': saved_pdf}))\n"
                "finally:\n"
                "    try:\n"
                "        hwp.Clear(1)\n"
                "    except Exception:\n"
                "        pass\n"
                "    hwp.Quit()\n"
            )
            try:
                cp = subprocess.run(
                    [sys.executable, '-c', hwp_script, str(clone_p), str(out_pdf)],
                    capture_output=True, text=True, timeout=timeout_sec,
                )
                if cp.returncode == 0 and cp.stdout.strip():
                    data = json.loads(cp.stdout.strip().splitlines()[-1])
                    ok = bool(data.get('opened')) and (int(data.get('page_count', 0)) > 0 or bool(data.get('saved_pdf')))
                    return {
                        'host_typesetting_status': 'VERIFIED_HOST_RENDER' if ok else 'UNVERIFIED_HOST',
                        'verified': ok,
                        'provider': 'hancom_com',
                        **data,
                    }
                return {
                    'host_typesetting_status': 'BLOCKED_HOST',
                    'verified': False,
                    'provider': 'hancom_com',
                    'reason': (cp.stderr or cp.stdout or f'rc={cp.returncode}').strip()[:300],
                }
            except Exception as exc:
                return {'host_typesetting_status': 'BLOCKED_HOST', 'verified': False, 'provider': 'hancom_com', 'reason': str(exc)}
    return {'host_typesetting_status': 'UNSUPPORTED_FORMAT', 'verified': False}


# ---------------------------------------------------------------------------
# 3. Printable PDF Export (Honest LibreOffice Status)
# ---------------------------------------------------------------------------

def export_document_pdf(source_path: str | Path, out_pdf: str | Path) -> dict[str, Any]:
    """Convert `.docx` / `.hwpx` / document to printable PDF via LibreOffice headless."""
    src = Path(source_path)
    dst = Path(out_pdf)
    if not src.is_file():
        raise FileNotFoundError(f'Source document not found: {src}')

    lo = find_libreoffice()
    if not lo:
        return {
            'status': 'LIBREOFFICE_UNAVAILABLE',
            'pdf_path': None,
            'source_path': str(src),
            'sha256': None,
        }

    with tempfile.TemporaryDirectory(prefix='apex85-pdf-') as tmp_out, tempfile.TemporaryDirectory(prefix='apex85-lo-prof-') as tmp_prof:
        cmd = [
            lo,
            f'-env:UserInstallation={Path(tmp_prof).as_uri()}',
            '--headless',
            '--convert-to',
            'pdf',
            '--outdir',
            tmp_out,
            str(src.resolve()),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        except Exception as exc:
            return {
                'status': 'RENDER_FAILED',
                'pdf_path': None,
                'source_path': str(src),
                'sha256': None,
                'libreoffice': lo,
                'reason': str(exc),
            }

        produced = Path(tmp_out) / f'{src.stem}.pdf'
        if proc.returncode != 0 or not produced.is_file():
            err_tail = (proc.stderr or proc.stdout or '').strip()[-600:]
            return {
                'status': 'RENDER_FAILED',
                'pdf_path': None,
                'source_path': str(src),
                'sha256': None,
                'libreoffice': lo,
                'returncode': proc.returncode,
                'reason': err_tail or 'LibreOffice produced no PDF file',
            }

        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(produced, dst)
        return {
            'status': 'RENDERED',
            'pdf_path': str(dst),
            'source_path': str(src),
            'sha256': sha(dst),
            'libreoffice': lo,
        }


# ---------------------------------------------------------------------------
# 4. Structured LLM Content Slot Injection & Envelope Enforcement
# ---------------------------------------------------------------------------

def _collect_strings(obj: Any, *, skip_keys: tuple[str, ...] = ('numeric_anchors', 'protected_anchors', '_envelope_audit')) -> list[str]:
    out: list[str] = []
    if isinstance(obj, str):
        if obj.strip():
            out.append(obj)
    elif isinstance(obj, list):
        for item in obj:
            out.extend(_collect_strings(item, skip_keys=skip_keys))
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k in skip_keys:
                continue
            out.extend(_collect_strings(v, skip_keys=skip_keys))
    return out


def _check_zero_fabrication(obj: Any, *, on_unverified: str) -> tuple[Any, list[str]]:
    """Verify or tag unverified vendor claims with `[제안사 확인 필요]`."""
    tagged_notes: list[str] = []

    def walk(node: Any, path: str) -> Any:
        if isinstance(node, str):
            for pat in _UNVERIFIED_VENDOR_PATTERNS:
                if pat.search(node) and VENDOR_CONFIRM_TAG not in node:
                    if on_unverified == 'tag':
                        tagged_notes.append(path)
                        return f'{VENDOR_CONFIRM_TAG} {node}'
                    raise ValueError(
                        f'Zero-fabrication violation at {path}: unverified vendor claim requires {VENDOR_CONFIRM_TAG}: {node!r}'
                    )
            return node
        if isinstance(node, list):
            return [walk(x, f'{path}[{i}]') for i, x in enumerate(node)]
        if isinstance(node, dict):
            return {k: walk(v, f'{path}.{k}') for k, v in node.items()}
        return node

    return walk(obj, 'envelope'), tagged_notes


def _merge_section_payload(target: dict[str, Any], patch: dict[str, Any]) -> None:
    """Merge paragraphs, bullets, tables, callouts, and blocks into a section slot."""
    for key in ('title', 'number', 'level', 'summary'):
        if key in patch and patch[key] is not None and str(patch[key]).strip():
            target[key] = patch[key]
    for key in ('paragraphs', 'bullets', 'tables', 'callouts', 'blocks', 'body'):
        if key in patch and patch[key] is not None:
            target[key] = copy.deepcopy(patch[key])
    if isinstance(patch.get('numeric_anchors'), list):
        existing = list(target.get('numeric_anchors') or [])
        for anc in patch['numeric_anchors']:
            if anc not in existing:
                existing.append(anc)
        target['numeric_anchors'] = existing


def _index_sections(sections: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    idx: dict[str, dict[str, Any]] = {}
    for sec in sections:
        if not isinstance(sec, dict):
            continue
        for key in (sec.get('id'), sec.get('title'), sec.get('number')):
            if isinstance(key, str) and key.strip():
                idx[key.strip()] = sec
        subs = sec.get('subsections')
        if isinstance(subs, list):
            idx.update(_index_sections(subs))
    return idx


def _substitute_placeholders(obj: Any, scalar_slots: dict[str, str]) -> Any:
    if isinstance(obj, str):
        res = obj
        for k, v in scalar_slots.items():
            res = res.replace(f'{{{{{k}}}}}', v)
        return res
    if isinstance(obj, list):
        return [_substitute_placeholders(x, scalar_slots) for x in obj]
    if isinstance(obj, dict):
        return {k: _substitute_placeholders(v, scalar_slots) for k, v in obj.items()}
    return obj


def apply_content_envelope(
    doc_spec: dict[str, Any],
    content_envelope: dict[str, Any] | str | Path,
    *,
    strict: bool = True,
    on_unverified: str = 'raise',
) -> dict[str, Any]:
    """Merge authored LLM content envelope into `doc_spec` slots with guardrails."""
    if not isinstance(doc_spec, dict):
        raise ValueError('doc_spec must be a dict')
    if on_unverified not in ('raise', 'tag'):
        raise ValueError(f'Invalid on_unverified policy: {on_unverified!r}')

    if isinstance(content_envelope, (str, Path)):
        env_raw = json.loads(Path(content_envelope).read_text(encoding='utf-8-sig'))
    elif isinstance(content_envelope, dict):
        env_raw = copy.deepcopy(content_envelope)
    else:
        raise ValueError('content_envelope must be a dict or JSON file path')

    if not isinstance(env_raw, dict):
        raise ValueError('content_envelope root must be a JSON object')

    dot_counter = [0]
    merged = _clean_nested(copy.deepcopy(doc_spec), counter=dot_counter)
    envelope = _clean_nested(env_raw, counter=dot_counter)

    # Zero-fabrication enforcement on injected envelope content
    policy = on_unverified if strict else 'tag'
    envelope, tagged_paths = _check_zero_fabrication(envelope, on_unverified=policy)

    # Metadata overrides
    for meta_key in ('title', 'subtitle', 'project_type', 'organization', 'author', 'date', 'version', 'document_id', 'confidentiality', 'summary'):
        val = envelope.get(meta_key)
        if isinstance(val, str) and val.strip():
            merged[meta_key] = val
    for list_key in ('revision_history', 'sign_off'):
        if isinstance(envelope.get(list_key), list) and envelope[list_key]:
            merged[list_key] = envelope[list_key]

    merged.setdefault('sections', [])
    sec_index = _index_sections(merged['sections'])

    # Merge `slots` (dict of scalar placeholders or section slot patches)
    scalar_slots: dict[str, str] = {}
    slots = envelope.get('slots')
    if isinstance(slots, dict):
        for slot_key, slot_val in slots.items():
            if isinstance(slot_val, str):
                scalar_slots[slot_key] = slot_val
                if slot_key in ('summary', 'title', 'subtitle'):
                    merged[slot_key] = slot_val
                elif slot_key in sec_index:
                    sec_index[slot_key]['paragraphs'] = _as_text_list(slot_val)
            elif isinstance(slot_val, dict):
                if slot_key in sec_index:
                    _merge_section_payload(sec_index[slot_key], slot_val)
                else:
                    new_sec = {'id': slot_key, 'title': slot_val.get('title') or slot_key}
                    _merge_section_payload(new_sec, slot_val)
                    merged['sections'].append(new_sec)
                    sec_index[slot_key] = new_sec

    if scalar_slots:
        merged = _substitute_placeholders(merged, scalar_slots)
        sec_index = _index_sections(merged['sections'])

    # Merge `sections` (dict keyed by id/title OR list of section dicts)
    env_sections = envelope.get('sections')
    if isinstance(env_sections, dict):
        for skey, spatch in env_sections.items():
            if not isinstance(spatch, dict):
                continue
            if skey in sec_index:
                _merge_section_payload(sec_index[skey], spatch)
            else:
                new_sec = {'id': skey, 'title': spatch.get('title') or skey}
                _merge_section_payload(new_sec, spatch)
                merged['sections'].append(new_sec)
                sec_index[skey] = new_sec
    elif isinstance(env_sections, list):
        for spatch in env_sections:
            if not isinstance(spatch, dict):
                continue
            target_sec = None
            for cand in (spatch.get('id'), spatch.get('title'), spatch.get('number')):
                if isinstance(cand, str) and cand.strip() in sec_index:
                    target_sec = sec_index[cand.strip()]
                    break
            if target_sec is not None:
                _merge_section_payload(target_sec, spatch)
            else:
                new_sec = copy.deepcopy(spatch)
                merged['sections'].append(new_sec)
                sec_index = _index_sections(merged['sections'])

    # Numeric anchor verification (top-level + per-section)
    full_norm_text = norm(' '.join(_collect_strings(merged)))
    anchors_checked: list[str] = []

    top_anchors = list(merged.get('numeric_anchors') or [])
    env_anchors = envelope.get('numeric_anchors')
    if isinstance(env_anchors, list):
        for a in env_anchors:
            if a not in top_anchors:
                top_anchors.append(a)
    for anc in top_anchors:
        anchors_checked.append(str(anc))
        if norm(str(anc)) not in full_norm_text:
            raise ValueError(f'Missing required numeric anchor: {anc!r}')

    sec_anchor_map = env_anchors if isinstance(env_anchors, dict) else {}
    for sec in merged.get('sections', []):
        if not isinstance(sec, dict):
            continue
        req_anchors = list(sec.get('numeric_anchors') or sec.get('protected_anchors') or [])
        for key in (sec.get('id'), sec.get('title')):
            if key and isinstance(sec_anchor_map.get(key), list):
                req_anchors.extend(sec_anchor_map[key])
        if req_anchors:
            sec_norm = norm(' '.join(_collect_strings(sec)))
            for anc in req_anchors:
                anchors_checked.append(str(anc))
                if norm(str(anc)) not in sec_norm:
                    raise ValueError(f"Missing numeric anchor {anc!r} in section {sec.get('id') or sec.get('title')!r}")

    # Final dot check & confirmation tag count
    final_strings = _collect_strings(merged)
    confirm_count = sum(1 for s in final_strings if VENDOR_CONFIRM_TAG in s)
    merged['_envelope_audit'] = {
        'middle_dots_stripped': dot_counter[0],
        'anchors_checked': anchors_checked,
        'confirm_tag_mentions': confirm_count,
        'auto_tagged_paths': tagged_paths,
        'status': 'ENFORCED',
    }
    return merged


# ---------------------------------------------------------------------------
# 5. Markdown Renderer, Multi-Format Bundle Publisher & CLI
# ---------------------------------------------------------------------------

def _render_markdown(doc: dict[str, Any]) -> str:
    lines: list[str] = [
        f"# {doc['title']}",
        '',
        f"> {doc['subtitle']}" if doc['subtitle'] else '',
        '',
        '| 항목 | 내용 | 항목 | 내용 |',
        '| --- | --- | --- | --- |',
        f"| 문서 번호 | {doc['document_id']} | 버전 | {doc['version']} |",
        f"| 발주 및 대상 기관 | {doc['organization']} | 작성 일자 | {doc['date']} |",
        f"| 작성 주체 | {doc['author']} | 사업 유형 | {doc['project_type']} |",
        '',
    ]
    if doc['summary']:
        lines.extend([
            '## 핵심 요약',
            '',
            doc['summary'],
            '',
        ])

    lines.extend([
        '## 문서 제개정 이력',
        '',
        '| 버전 | 일자 | 작성자 | 변경 내용 |',
        '| --- | --- | --- | --- |',
    ])
    for r in doc['revision_history']:
        lines.append(f"| {r['version']} | {r['date']} | {r['author']} | {r['summary']} |")
    lines.append('')

    def emit_table(tbl: dict[str, Any]) -> None:
        if tbl['caption']:
            lines.append(f"**{tbl['caption']}**")
            lines.append('')
        lines.append('| ' + ' | '.join(tbl['headers']) + ' |')
        lines.append('| ' + ' | '.join(['---'] * len(tbl['headers'])) + ' |')
        for row in tbl['rows']:
            lines.append('| ' + ' | '.join(row) + ' |')
        lines.append('')

    for s in doc['sections']:
        hashes = '#' * min(4, s['level'] + 1)
        lines.extend([f"{hashes} {s['number']}. {s['title']}", ''])
        if s['blocks']:
            for blk in s['blocks']:
                if blk['type'] == 'paragraph':
                    lines.extend([blk['text'], ''])
                elif blk['type'] == 'bullets':
                    for item in blk['items']:
                        lines.append(f"- {item}")
                    lines.append('')
                elif blk['type'] == 'table':
                    emit_table(blk['table'])
                elif blk['type'] == 'callout':
                    co = blk['callout']
                    lines.extend([f"> **{co['title']}**: {co['text']}", ''])
        for p_txt in s['paragraphs']:
            lines.extend([p_txt, ''])
        if s['bullets']:
            for b_txt in s['bullets']:
                lines.append(f"- {b_txt}")
            lines.append('')
        for tbl in s['tables']:
            emit_table(tbl)
        for co in s['callouts']:
            lines.extend([f"> **{co['title']}**: {co['text']}", ''])

    lines.extend([
        '## 검토 및 승인',
        '',
        '| 구분 | 소속 부서 | 성명 | 일자 | 서명 확인 |',
        '| --- | --- | --- | --- | --- |',
    ])
    for s in doc['sign_off']:
        lines.append(f"| {s['role']} | {s['department']} | {s['name']} | {s['date']} | {s['signature']} |")
    lines.append('')

    md_text = '\n'.join(line for line in lines if line is not None)
    md_text = strip_middle_dots_multiline(md_text)
    return md_text.rstrip() + '\n'


def strip_middle_dots_multiline(text: str) -> str:
    """Strip middle dots line by line while preserving LF line breaks."""
    return '\n'.join(strip_middle_dots(line) if line.strip() else '' for line in text.splitlines())


def publish_formal_bundle(
    doc_spec: dict[str, Any],
    out_dir: str | Path,
    stem: str,
    *,
    formats: tuple[str, ...] = ('md', 'docx', 'hwpx'),
    profile_spec: dict[str, Any] | str | None = None,
    export_pdf: bool = False,
) -> dict[str, Any]:
    """Publish a multi-format formal deliverable bundle (`md`, `docx`, `hwpx`, optional `pdf`)."""
    if not formats:
        raise ValueError('formats must not be empty')
    norm_formats = tuple(f.lower().strip() for f in formats)
    unsupported = [f for f in norm_formats if f not in SUPPORTED_FORMATS]
    if unsupported:
        raise ValueError(f'Unsupported format(s): {unsupported}')

    clean_stem = re.sub(r'[\\/:*?"<>|]+', '_', str(stem).strip()) or 'formal_document'
    out_root = Path(out_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    doc = _normalize_doc_spec(doc_spec)

    artifacts: dict[str, Any] = {}
    errors: list[str] = []

    if 'md' in norm_formats:
        md_path = out_root / f'{clean_stem}.md'
        md_content = _render_markdown(doc)
        md_path.write_bytes(md_content.encode('utf-8'))
        artifacts['md'] = {
            'format': 'md',
            'path': str(md_path),
            'sha256': sha(md_path),
            'middle_dot_count': len(_find_middle_dots(md_content)),
        }

    if 'docx' in norm_formats:
        docx_path = out_root / f'{clean_stem}.docx'
        docx_res = build_docx_document(doc_spec, docx_path, profile_spec=profile_spec)
        artifacts['docx'] = docx_res
        if not docx_res['verification']['passed']:
            errors.extend(docx_res['verification']['errors'])

    if 'hwpx' in norm_formats:
        hwpx_path = out_root / f'{clean_stem}.hwpx'
        hwpx_res = build_hwpx_document(doc_spec, hwpx_path, profile_spec=profile_spec)
        artifacts['hwpx'] = hwpx_res
        if not hwpx_res['verification']['passed']:
            errors.extend(hwpx_res['verification']['errors'])

    pdf_result: dict[str, Any] | None = None
    if export_pdf:
        pdf_src: Path | None = None
        if 'docx' in artifacts:
            pdf_src = Path(artifacts['docx']['path'])
        elif 'hwpx' in artifacts:
            pdf_src = Path(artifacts['hwpx']['path'])
        if pdf_src is not None:
            pdf_result = export_document_pdf(pdf_src, out_root / f'{clean_stem}.pdf')
        else:
            pdf_result = {
                'status': 'SKIPPED_NO_OFFICE_SOURCE',
                'pdf_path': None,
                'sha256': None,
            }

    return {
        'schema': 'apex-formal-bundle-v1',
        'stem': clean_stem,
        'out_dir': str(out_root),
        'formats': list(norm_formats),
        'artifacts': artifacts,
        'pdf': pdf_result,
        'errors': errors,
        'status': 'BLOCKED' if errors else 'PUBLISHED',
    }


def _demo_doc_spec() -> dict[str, Any]:
    return {
        'title': '공공 클라우드 재해복구(DR) ISP 결과보고서',
        'subtitle': '목표복구시간(RTO) 15분 이하 무중단 아키텍처 및 단계별 이행계획',
        'project_type': 'ISP_ISMP',
        'organization': '한국디지털정부추진원',
        'author': '수행 PMO 컨설팅팀',
        'date': '2026-12-06',
        'version': 'v1.0',
        'document_id': 'DOC-ISP-2026-01',
        'summary': '본 보고서는 기존 시스템 현황 분석과 목표 DR 아키텍처 설계 결과를 정리하며, 미확정 계약 단가는 [제안사 확인 필요]로 구분하였다.',
        'sections': [
            {
                'id': 'sec-1',
                'level': 1,
                'title': '사업 개요 및 추진 전략',
                'paragraphs': ['목표복구시간 15분 이하, 목표복구시점 5분 이하 달성을 목표로 Active-Active 이중화 전환을 추진한다.'],
                'bullets': ['현황(As-Is) 업무영향분석 완료', '목표(To-Be) 클라우드 DR 이중화 설계'],
                'tables': [
                    {
                        'caption': '표 1. 핵심 목표 지표',
                        'headers': ['지표명', '현행(As-Is)', '목표(To-Be)', '검증 방법'],
                        'rows': [
                            ['목표복구시간(RTO)', '4시간', '15분 이하', '모의훈련 실측'],
                            ['목표복구시점(RPO)', '24시간', '5분 이하', '복제 지연 모니터링'],
                        ],
                    }
                ],
                'callouts': [
                    {'kind': 'confirm', 'title': '확인 필요 항목', 'text': '[제안사 확인 필요] 상용 클라우드 회선 월 과금 단가 최종 확인 필요'}
                ],
            }
        ],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='APEX V7.0.0 Formal Document Publisher CLI')
    sub = parser.add_subparsers(dest='command', required=True)

    p_build = sub.add_parser('build', help='Publish formal MD/DOCX/HWPX bundle from doc_spec JSON')
    p_build.add_argument('--spec', help='Path to doc_spec JSON (omit with --demo for built-in sample)')
    p_build.add_argument('--demo', action='store_true', help='Use built-in demo doc_spec')
    p_build.add_argument('--envelope', help='Optional content_envelope JSON path to inject')
    p_build.add_argument('--out-dir', required=True, help='Output directory')
    p_build.add_argument('--stem', default='formal_deliverable', help='Output filename stem')
    p_build.add_argument('--formats', default='md,docx,hwpx', help='Comma-separated formats (md,docx,hwpx)')
    p_build.add_argument('--profile', help='Optional profile ID or JSON path')
    p_build.add_argument('--export-pdf', action='store_true', help='Attempt LibreOffice PDF export')

    p_vh = sub.add_parser('validate-hwpx', help='Validate OWPML .hwpx package and apex58_hancom round-trip')
    p_vh.add_argument('hwpx_path', help='Path to .hwpx file')

    p_vd = sub.add_parser('validate-docx', help='Validate .docx structure and middle-dot compliance')
    p_vd.add_argument('docx_path', help='Path to .docx file')

    args = parser.parse_args(argv)

    if args.command == 'build':
        if args.spec:
            spec = json.loads(Path(args.spec).read_text(encoding='utf-8-sig'))
        elif args.demo:
            spec = _demo_doc_spec()
        else:
            parser.error('--spec or --demo is required for build')
        if args.envelope:
            spec = apply_content_envelope(spec, args.envelope)
        profile: dict[str, Any] | str | None = None
        if args.profile:
            pp = Path(args.profile)
            profile = json.loads(pp.read_text(encoding='utf-8-sig')) if pp.is_file() else args.profile
        fmts = tuple(x.strip() for x in args.formats.split(',') if x.strip())
        res = publish_formal_bundle(
            spec,
            args.out_dir,
            args.stem,
            formats=fmts,
            profile_spec=profile,
            export_pdf=bool(args.export_pdf),
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['status'] == 'PUBLISHED' else 1

    if args.command == 'validate-hwpx':
        res = verify_hwpx_roundtrip(args.hwpx_path)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['passed'] else 1

    if args.command == 'validate-docx':
        res = verify_docx_structure(args.docx_path)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['passed'] else 1

    return 2


if __name__ == '__main__':
    raise SystemExit(main())
