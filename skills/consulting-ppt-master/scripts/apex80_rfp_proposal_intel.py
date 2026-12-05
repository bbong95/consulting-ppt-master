"""APEX V6.1.0 Engines 1-5: RFP Intelligence, Deep Requirement Decomposition,
Evaluation Intelligence, Bid Compliance & Zero-Fabrication Guard, and Proposal Strategy.

100% offline-deterministic; zero network calls, zero middle dots in generated Korean copy.
"""
from __future__ import annotations

import collections
import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, norm, numeric_tokens, sha, stable
from apex58_hancom import extract as hancom_extract
from apex75_consulting_intel import (
    analyze_as_is_to_be,
    decompose_rfp as _base_decompose_rfp,
    polish_korean_consulting_copy,
    score_governing_message,
)

__all__ = [
    'BLUEPRINT_SECTIONS',
    'CLAIM_CLASSES',
    'VENDOR_EVIDENCE_CATEGORIES',
    'analyze_rfp_full',
    'decompose_requirements_deep',
    'detect_rfp_parrot',
    'analyze_evaluation_criteria',
    'audit_bid_compliance',
    'classify_proposal_claims',
    'build_proposal_strategy',
]

BLUEPRINT_SECTIONS: tuple[str, ...] = (
    '요구사항 이해',
    '제안 전략',
    '세부 수행방안',
    '적용 기술 및 방법론',
    '단계별 수행절차',
    '담당 역할 및 책임',
    '산출물',
    '검증 및 완료 기준',
    '기대효과',
    '원문 요구사항 대응 근거',
)

CLAIM_CLASSES: tuple[str, ...] = (
    'RFP_FACT',
    'PROPOSAL_APPROACH',
    'ASSUMPTION',
    'UNCONFIRMED',
    'VENDOR_EVIDENCE_REQUIRED',
)

VENDOR_EVIDENCE_CATEGORIES: dict[str, tuple[str, ...]] = {
    '수행실적': (
        '수행실적', '유사실적', '유사 사업', '납품실적', '구축실적', '구축 사례',
        '레퍼런스', '완료 실적', '전환 실적', '사업 실적', '실적 보유',
    ),
    '투입인력 및 경력': (
        '투입인력', '전문인력', 'PM 경력', 'PL 경력', '기술등급', '경력',
        '보유 자격', '상주인력', '참여인력', '특급기술자', '고급기술자', '인력 보유',
    ),
    '보유 특허 및 인증': (
        '특허', 'GS인증', 'ISO', 'ISMS', 'CMMI', 'CC인증', '보유 인증',
        '인증 보유', '인증 취득', '품질인증', '보안인증',
    ),
    '보유 제품 및 솔루션': (
        '보유 솔루션', '자사 솔루션', '자사 제품', '상용 SW', '자체 플랫폼',
        '라이선스 보유', '독자 기술', '자사 플랫폼', '솔루션 보유', '당사 솔루션', '당사 제품',
    ),
    '확정 사업비 및 견적': (
        '확정 사업비', '총 사업비', '사업비', '견적', '투입 단가', '단가',
        '유지보수 요율', '할인율', '제안 가격', '제안금액', '투찰', '계약금액', '실제 비용',
    ),
    '협력사 및 공급사': (
        '협력사', '공급사', '컨소시엄', '하도급', '제조사 확약', '기술지원 확약', '파트너사',
    ),
    '법적 확약 및 계약상 보증사항': (
        '법적 확약', '계약상 보증', '손해배상', '지체상금', '하자보증',
        '보증한다', '확약한다', '책임진다', '법적 책임', '보안서약', '무상 유지보수', '무상 하자', '무상 제공',
    ),
}

_VENDOR_PERFORMANCE_COUNT_RE = re.compile(r'실적\s*\d+\s*(?:건|회|개사|억원)')
_VENDOR_COST_AMOUNT_RE = re.compile(r'(?:사업비|견적|투찰|제안가|금액)\s*[:은는이가]?\s*\d[\d,.]*\s*(?:억원|백만원|천만원|만원|원)')
_VENDOR_STAFF_COUNT_RE = re.compile(r'(?:경력|투입)\s*\d+\s*(?:년|명)')

_SUPPORTED_EXTENSIONS = frozenset({'.pdf', '.hwp', '.hwpx', '.xlsx', '.xlsm', '.md', '.txt', '.csv', '.json'})
_REQ_ID_RE = re.compile(
    r'\b((?:REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER|MAR|AUR|CLR|OPR)-[A-Z0-9-]+)\b'
)
_NUMERIC_SECTION_REQ_RE = re.compile(r'^(\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\s+(.+)$')
_HEADING_RE = re.compile(
    r'^(?:#{1,6}\s+(.+)|제\s*\d+\s*[장절관조]\s*[:.]?\s*(.+)|[IVX]+\.\s+(.+)|(\d+(?:\.\d+)*)\.\s+([^\d].+))$'
)
_ANNEX_RE = re.compile(r'(?:\[|\b|<)?(?:붙임|별첨|별지|부록)\s*[\d가-힣-]*(?:\]|\b|>)?', re.I)
_FOOTNOTE_RE = re.compile(r'^(?:\[?각주\]?|\[?주\s*\d*\]?|\*{1,2}|※|\d+\))\s*(.+)$')
_BULLET_RE = re.compile(r'^(\s*)(?:[-*+○●◎▪▫▸▹]|(?:\(\d+\)|\d+\)|[가-힣]\.|[①-⑮]))\s*(.+)$')
_MANDATORY_RE = re.compile(
    r'(하여야\s*한다|해야\s*한다|필수|반드시|의무|준수해야|하여야\s*함|해야\s*함|\bmust\b|\bshall\b|\brequired\b)',
    re.I,
)
_DELIVERABLE_RE = re.compile(
    r'([가-힣A-Za-z0-9_ ]{0,16}(?:산출물|보고서|명세서|계획서|매뉴얼|지침서|결과서|대장|체크리스트|설계서|시험서|규격서|제안서|요약서))',
    re.I,
)
_VERIFY_RE = re.compile(
    r'(검증|테스트|BMT|PoC|점검|감리|인수시험|단위시험|통합시험|성능시험|모의훈련|검사|시연|확인시험)',
    re.I,
)
_AMBIGUITY_RE = re.compile(
    r'(적절히|적정한\s*수준|신속히|최대한|충분한|유연하게|협의\s*후\s*결정|별도\s*협의|필요\s*시|향후\s*결정|추후\s*확정|등\s*제반)',
    re.I,
)
_CONFLICT_COND_RE = re.compile(r'(제외|미포함|예외|단\s*,|한하여|불구하고)', re.I)
_EVAL_WEIGHT_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(?:점|%|배점)')
_PARROT_BOILERPLATE_RE = re.compile(
    r'(하여야\s*한다|해야\s*한다|하여야\s*함|해야\s*함|수행한다|수행하겠다|지원한다|지원하겠다|구축한다|구축하겠다|제공한다|제공하겠다|준수한다|준수하겠다|추진한다|추진하겠다|보장한다|보장하겠다|제출한다|제출하겠다|것임|임|함)$'
)
_PARROT_VAGUE_RE = re.compile(
    r'(최선을\s*다|성실히\s*수행|충실히\s*이행|차질\s*없이|적극\s*지원|만전을\s*기|원활히\s*추진|철저히\s*관리)',
    re.I,
)
_EXECUTION_SIGNAL_RE = re.compile(
    r'(단계|절차|프로세스|아키텍처|설계|구현|연계|자동화|모니터링|이중화|파이프라인|모듈|컴포넌트|워크플로우|백업|복제|암호화|접근통제|API|DB|Kubernetes|MSA|Zero\s*Trust|BCP|DR)',
    re.I,
)


def _clean_korean_copy(text: str) -> str:
    """Remove prohibited middle dots from generated Korean text while keeping meaning intact."""
    s = str(text or '')
    for dot in DOTS:
        s = s.replace(dot, ', ')
    s = re.sub(r'\s{2,}', ' ', s).replace(' ,', ',').strip()
    return s


def _make_source_id(label: str, locator: str, idx: int) -> str:
    return 'SRC-' + stable(f'{label}\0{locator}\0{idx}')[:16]


def _detect_origin_type(text: str, section: str, container: str = 'body') -> str:
    if container in ('footnote', 'endnote') or _FOOTNOTE_RE.match(text.strip()):
        return 'footnote'
    if container == 'table':
        return 'table'
    if _ANNEX_RE.search(section) or _ANNEX_RE.match(text.strip()):
        return 'annex'
    return 'body'


def _bullet_depth(raw_line: str) -> tuple[int, str]:
    m = _BULLET_RE.match(raw_line)
    if not m:
        return 0, raw_line.strip()
    indent = len(m.group(1).replace('\t', '  '))
    return 1 + (indent // 2), m.group(2).strip()


def _parse_markdown_table_lines(lines: list[str], source_label: str) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Extract markdown/pipe and tab-separated tables and emit table objects plus row text units."""
    tables: list[dict[str, Any]] = []
    units: list[dict[str, Any]] = []
    i = 0
    current_section = '본문'
    while i < len(lines):
        raw = lines[i]
        stripped = raw.strip()
        hm = _HEADING_RE.match(stripped)
        if hm and not stripped.startswith('|'):
            current_section = next((g for g in hm.groups() if g), current_section).strip()
        if stripped.startswith('|') and '|' in stripped[1:]:
            tbl_rows: list[list[str]] = []
            start_line = i + 1
            while i < len(lines) and lines[i].strip().startswith('|'):
                row_txt = lines[i].strip()
                cells = [c.strip() for c in row_txt.strip('|').split('|')]
                if not all(re.fullmatch(r':?-{2,}:?', c or '-') for c in cells):
                    tbl_rows.append(cells)
                i += 1
            if tbl_rows:
                t_loc = f'table:line:{start_line}'
                tables.append({
                    'locator': t_loc,
                    'section': current_section,
                    'headers': tbl_rows[0],
                    'rows': tbl_rows[1:] if len(tbl_rows) > 1 else [],
                    'raw_rows': tbl_rows,
                })
                for r_idx, row in enumerate(tbl_rows, 1):
                    joined = ' | '.join(c for c in row if c)
                    if joined:
                        loc = f'{t_loc}:row:{r_idx}'
                        units.append({
                            'source_id': _make_source_id(source_label, loc, len(units) + 1),
                            'text': joined,
                            'section': current_section,
                            'location': loc,
                            'origin_type': 'table',
                            'bullet_level': 0,
                        })
            continue
        if '\t' in raw and len([c for c in raw.split('\t') if c.strip()]) >= 2:
            if i + 1 < len(lines) and '\t' in lines[i + 1]:
                tbl_rows = []
                start_line = i + 1
                while i < len(lines) and '\t' in lines[i]:
                    cells = [c.strip() for c in lines[i].split('\t')]
                    if any(cells):
                        tbl_rows.append(cells)
                    i += 1
                if tbl_rows:
                    t_loc = f'table:line:{start_line}'
                    tables.append({
                        'locator': t_loc,
                        'section': current_section,
                        'headers': tbl_rows[0],
                        'rows': tbl_rows[1:] if len(tbl_rows) > 1 else [],
                        'raw_rows': tbl_rows,
                    })
                    for r_idx, row in enumerate(tbl_rows, 1):
                        joined = ' | '.join(c for c in row if c)
                        if joined:
                            loc = f'{t_loc}:row:{r_idx}'
                            units.append({
                                'source_id': _make_source_id(source_label, loc, len(units) + 1),
                                'text': joined,
                                'section': current_section,
                                'location': loc,
                                'origin_type': 'table',
                                'bullet_level': 0,
                            })
                continue
        i += 1
    return tables, units


def _parse_lines_to_units(
    lines: list[str],
    source_label: str,
    *,
    default_origin: str = 'body',
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    tables, table_units = _parse_markdown_table_lines(lines, source_label)
    table_units_by_loc: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for tu in table_units:
        t_loc = tu['location'].rsplit(':row:', 1)[0]
        table_units_by_loc[t_loc].append(tu)

    units: list[dict[str, Any]] = []
    current_section = '본문'
    i = 0
    while i < len(lines):
        raw = lines[i]
        stripped = raw.strip()
        if not stripped:
            i += 1
            continue
        if stripped.startswith('|') and '|' in stripped[1:]:
            t_loc = f'table:line:{i + 1}'
            units.extend(table_units_by_loc.get(t_loc, []))
            while i < len(lines) and lines[i].strip().startswith('|'):
                i += 1
            continue
        if f'table:line:{i + 1}' in table_units_by_loc:
            t_loc = f'table:line:{i + 1}'
            units.extend(table_units_by_loc.get(t_loc, []))
            while i < len(lines) and '\t' in lines[i]:
                i += 1
            continue

        hm = _HEADING_RE.match(stripped)
        if hm and not _REQ_ID_RE.search(stripped):
            title = next((g for g in hm.groups() if g), '').strip()
            if title and not _MANDATORY_RE.search(stripped):
                current_section = title

        if _ANNEX_RE.match(stripped):
            current_section = stripped[:80]

        level, clean_txt = _bullet_depth(raw)
        origin = _detect_origin_type(stripped, current_section, default_origin)
        loc = f'line:{i + 1}'
        units.append({
            'source_id': _make_source_id(source_label, loc, i + 1),
            'text': clean_txt if level > 0 else stripped,
            'section': current_section,
            'location': loc,
            'origin_type': origin,
            'bullet_level': level,
        })
        i += 1

    return units, tables


def _extract_from_file(path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    ext = path.suffix.lower()
    if ext not in _SUPPORTED_EXTENSIONS:
        raise ValueError(f'unsupported RFP file extension: {ext}')
    label = path.name

    if ext in ('.txt', '.md', '.csv'):
        lines = path.read_text(encoding='utf-8-sig').splitlines()
        return _parse_lines_to_units(lines, label)

    if ext == '.json':
        data = json.loads(path.read_text(encoding='utf-8-sig'))
        if isinstance(data, dict) and 'units' in data:
            return _extract_from_inventory(data, label)
        raise ValueError('JSON RFP input must be an inventory dict with units')

    if ext == '.pdf':
        import fitz

        units: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        current_section = '본문'
        with fitz.open(path) as doc:
            if doc.needs_pass:
                raise ValueError('protected PDF requires authorized extraction')
            for page_no, page in enumerate(doc, 1):
                raw_text = page.get_text('text') or ''
                for line_idx, raw_line in enumerate(raw_text.splitlines(), 1):
                    stripped = raw_line.strip()
                    if not stripped:
                        continue
                    hm = _HEADING_RE.match(stripped)
                    if hm and not _REQ_ID_RE.search(stripped) and not _MANDATORY_RE.search(stripped):
                        current_section = next((g for g in hm.groups() if g), current_section).strip()
                    if _ANNEX_RE.match(stripped):
                        current_section = stripped[:80]
                    level, clean_txt = _bullet_depth(raw_line)
                    origin = _detect_origin_type(stripped, current_section)
                    loc = f'page:{page_no}:line:{line_idx}'
                    units.append({
                        'source_id': _make_source_id(label, loc, len(units) + 1),
                        'text': clean_txt if level > 0 else stripped,
                        'section': current_section,
                        'location': loc,
                        'origin_type': origin,
                        'bullet_level': level,
                    })
                for annot_idx, annot in enumerate(page.annots() or [], 1):
                    info = annot.info or {}
                    content = str(info.get('content', '')).strip()
                    if content:
                        loc = f'page:{page_no}:annotation:{annot_idx}'
                        units.append({
                            'source_id': _make_source_id(label, loc, len(units) + 1),
                            'text': content,
                            'section': current_section,
                            'location': loc,
                            'origin_type': 'footnote',
                            'bullet_level': 0,
                        })
                drawings = page.get_drawings()
                if drawings and hasattr(page, 'find_tables'):
                    for t_idx, tbl in enumerate(page.find_tables(paths=drawings).tables, 1):
                        cells = tbl.extract()
                        clean_rows = [['' if c is None else str(c).strip() for c in r] for r in cells]
                        if clean_rows:
                            t_loc = f'page:{page_no}:table:{t_idx}'
                            tables.append({
                                'locator': t_loc,
                                'section': current_section,
                                'headers': clean_rows[0],
                                'rows': clean_rows[1:] if len(clean_rows) > 1 else [],
                                'raw_rows': clean_rows,
                            })
                            for r_idx, row in enumerate(clean_rows, 1):
                                joined = ' | '.join(c for c in row if c)
                                if joined:
                                    loc = f'{t_loc}:row:{r_idx}'
                                    units.append({
                                        'source_id': _make_source_id(label, loc, len(units) + 1),
                                        'text': joined,
                                        'section': current_section,
                                        'location': loc,
                                        'origin_type': 'table',
                                        'bullet_level': 0,
                                    })
        return units, tables

    if ext in ('.hwp', '.hwpx'):
        raw_units = hancom_extract(path)
        units = []
        tables = []
        current_section = '본문'
        table_cells: dict[str, dict[tuple[int, int], str]] = collections.defaultdict(dict)
        table_meta: dict[str, dict[str, Any]] = {}
        for u in raw_units:
            kind = u.get('kind', '')
            details = u.get('details', {})
            loc = str(u.get('locator', ''))
            txt = str(u.get('text', '')).strip()
            if kind == 'table':
                table_meta[loc] = {
                    'locator': loc,
                    'section': current_section,
                    'rows': int(details.get('rows', 0)),
                    'cols': int(details.get('cols', 0)),
                }
                continue
            if kind != 'text' or not txt:
                continue
            container = str(details.get('container', 'body'))
            tbl_loc = details.get('table')
            if tbl_loc and details.get('row') is not None and details.get('col') is not None:
                r_no = int(details['row'])
                c_no = int(details['col'])
                prev = table_cells[tbl_loc].get((r_no, c_no), '')
                table_cells[tbl_loc][(r_no, c_no)] = (prev + ' ' + txt).strip() if prev else txt
                origin = 'table'
            else:
                hm = _HEADING_RE.match(txt)
                if hm and not _REQ_ID_RE.search(txt) and not _MANDATORY_RE.search(txt):
                    current_section = next((g for g in hm.groups() if g), current_section).strip()
                if _ANNEX_RE.match(txt):
                    current_section = txt[:80]
                origin = _detect_origin_type(txt, current_section, container)
            level, clean_txt = _bullet_depth(txt)
            units.append({
                'source_id': _make_source_id(label, loc, len(units) + 1),
                'text': clean_txt if level > 0 else txt,
                'section': current_section,
                'location': loc,
                'origin_type': origin,
                'bullet_level': level,
            })

        for tbl_loc, meta in table_meta.items():
            cells = table_cells.get(tbl_loc, {})
            if not cells:
                continue
            max_r = max((r for r, _ in cells), default=0) + 1
            max_c = max((c for _, c in cells), default=0) + 1
            raw_rows = [
                [cells.get((r, c), '') for c in range(max_c)]
                for r in range(max_r)
            ]
            tables.append({
                'locator': tbl_loc,
                'section': meta['section'],
                'headers': raw_rows[0],
                'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                'raw_rows': raw_rows,
            })
            for r_idx, row in enumerate(raw_rows, 1):
                joined = ' | '.join(c for c in row if c)
                if joined:
                    loc = f'{tbl_loc}:row:{r_idx}'
                    units.append({
                        'source_id': _make_source_id(label, loc, len(units) + 1),
                        'text': joined,
                        'section': meta['section'],
                        'location': loc,
                        'origin_type': 'table',
                        'bullet_level': 0,
                    })
        return units, tables

    if ext in ('.xlsx', '.xlsm'):
        import openpyxl

        with zipfile.ZipFile(path) as _:
            pass
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
        units = []
        tables = []
        try:
            for ws in wb:
                raw_rows: list[list[str]] = []
                for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                    vals = ['' if v is None else str(v).strip() for v in row]
                    if not any(vals):
                        continue
                    raw_rows.append(vals)
                    joined = ' | '.join(v for v in vals if v)
                    loc = f'{ws.title}!row:{r_idx}'
                    units.append({
                        'source_id': _make_source_id(label, loc, len(units) + 1),
                        'text': joined,
                        'section': ws.title,
                        'location': loc,
                        'origin_type': 'table',
                        'bullet_level': 0,
                    })
                if raw_rows:
                    tables.append({
                        'locator': f'{ws.title}!table',
                        'section': ws.title,
                        'headers': raw_rows[0],
                        'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                        'raw_rows': raw_rows,
                    })
        finally:
            wb.close()
        return units, tables

    raise ValueError(f'unhandled extension: {ext}')


def _extract_from_inventory(inv: dict[str, Any], label: str) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    units: list[dict[str, Any]] = []
    current_section = '본문'
    for idx, u in enumerate(inv.get('units', []), 1):
        txt = str(u.get('text', '')).strip()
        if not txt:
            continue
        loc = str(u.get('locator', u.get('location', f'unit:{idx}')))
        details = u.get('details', {}) if isinstance(u.get('details'), dict) else {}
        container = str(details.get('container', 'body'))
        if details.get('table') or 'table' in loc:
            container = 'table'
        hm = _HEADING_RE.match(txt)
        if hm and not _REQ_ID_RE.search(txt) and not _MANDATORY_RE.search(txt):
            current_section = next((g for g in hm.groups() if g), current_section).strip()
        origin = str(u.get('origin_type') or _detect_origin_type(txt, current_section, container))
        level, clean_txt = _bullet_depth(txt)
        units.append({
            'source_id': str(u.get('id') or u.get('source_id') or _make_source_id(label, loc, idx)),
            'text': clean_txt if level > 0 else txt,
            'section': str(u.get('section') or current_section),
            'location': loc,
            'origin_type': origin,
            'bullet_level': level,
        })
    return units, list(inv.get('tables', []))


def _coerce_rfp_source(source: str | Path | list[Any] | dict[str, Any], source_name: str | None) -> tuple[str, list[dict[str, Any]], list[dict[str, Any]]]:
    if isinstance(source, Path):
        if not source.is_file():
            raise FileNotFoundError(f'RFP file not found: {source}')
        units, tables = _extract_from_file(source)
        return source_name or source.name, units, tables

    if isinstance(source, str):
        stripped = source.strip()
        if not stripped:
            raise ValueError('RFP source text cannot be empty')
        if '\n' not in source and len(source) <= 260:
            candidate = Path(stripped)
            if candidate.is_file():
                units, tables = _extract_from_file(candidate)
                return source_name or candidate.name, units, tables
            if candidate.suffix.lower() in _SUPPORTED_EXTENSIONS and ('/' in stripped or '\\' in stripped or len(stripped.split()) == 1):
                raise FileNotFoundError(f'RFP file not found: {candidate}')
        lines = source.splitlines()
        label = source_name or 'inline-rfp-text'
        units, tables = _parse_lines_to_units(lines, label)
        return label, units, tables

    if isinstance(source, list):
        if not source:
            raise ValueError('RFP source list cannot be empty')
        label = source_name or 'inline-rfp-lines'
        if all(isinstance(x, dict) for x in source):
            return label, *_extract_from_inventory({'units': source}, label)
        lines = [str(x) for x in source]
        units, tables = _parse_lines_to_units(lines, label)
        return label, units, tables

    if isinstance(source, dict):
        if 'schema' in source and source.get('schema') == 'apex-rfp-full-analysis-v1':
            return str(source.get('source_name', source_name or 'rfp')), list(source.get('units', [])), list(source.get('tables', []))
        if 'units' in source:
            label = source_name or 'rfp-inventory'
            units, tables = _extract_from_inventory(source, label)
            return label, units, tables
        raise ValueError('RFP dict source must contain units or be a full RFP analysis')

    raise TypeError('source must be Path, str, list, or inventory dict')


def _extract_field_value(text: str, prefixes: tuple[str, ...]) -> str | None:
    for p in prefixes:
        m = re.search(rf'(?:^|\s|\|){re.escape(p)}\s*[:：]\s*([^|]+)', text)
        if m:
            return m.group(1).strip()
    return None


def _extract_project_overview(units: list[dict[str, Any]]) -> dict[str, Any]:
    overview: dict[str, Any] = {
        'project_name': '',
        'purpose': '',
        'period': '',
        'budget': '',
        'scope': [],
        'source_ids': [],
    }
    for u in units:
        t = u['text']
        sid = u['source_id']
        matched = False
        if not overview['project_name']:
            v = _extract_field_value(t, ('사업명', '프로젝트명', '과제명', '용역명'))
            if v:
                overview['project_name'] = v
                matched = True
        if not overview['purpose']:
            v = _extract_field_value(t, ('사업목적', '추진목적', '목적', '배경 및 목적'))
            if v:
                overview['purpose'] = v
                matched = True
        if not overview['period']:
            v = _extract_field_value(t, ('사업기간', '수행기간', '계약기간', '구축기간'))
            if v:
                overview['period'] = v
                matched = True
        if not overview['budget']:
            v = _extract_field_value(t, ('사업예산', '추정가격', '배정예산', '총사업비', '예산'))
            if v:
                overview['budget'] = v
                matched = True
        scope_val = _extract_field_value(t, ('사업범위', '과업범위', '주요범위', '범위'))
        if scope_val:
            overview['scope'].append(scope_val)
            matched = True
        elif any(k in u['section'] for k in ('사업개요', '개요', '사업범위', '과업')) and len(t) > 6:
            if any(k in t for k in ('구축', '고도화', '전환', '이관', '연계', '개발', '수립')):
                overview['scope'].append(t)
                matched = True
        if matched and sid not in overview['source_ids']:
            overview['source_ids'].append(sid)
    return overview


def _extract_as_is_status(units: list[dict[str, Any]]) -> dict[str, Any]:
    as_is: dict[str, Any] = {
        'current_systems': [],
        'current_processes': [],
        'pain_points': [],
        'source_ids': [],
    }
    for u in units:
        t = u['text']
        sid = u['source_id']
        sec = u['section']
        in_asis_sec = any(k in sec for k in ('현황', 'As-Is', 'AS-IS', '현행', '문제점', '배경'))
        matched = False
        if any(k in t for k in ('현행 시스템', '기존 시스템', '레거시', '노후', '운영 중', '인프라 현황')) or (in_asis_sec and any(k in t for k in ('서버', 'DB', '시스템', '네트워크', '클라우드'))):
            as_is['current_systems'].append(t)
            matched = True
        if any(k in t for k in ('현행 업무', '수작업', '업무 절차', '처리 프로세스', '기존 업무')) or (in_asis_sec and any(k in t for k in ('업무', '처리', '운영'))):
            if t not in as_is['current_systems']:
                as_is['current_processes'].append(t)
                matched = True
        if any(k in t for k in ('문제점', '한계', '병목', '장애', '미흡', '부족', '비효율', '취약', '개선 필요', '지연')):
            as_is['pain_points'].append(t)
            matched = True
        if matched and sid not in as_is['source_ids']:
            as_is['source_ids'].append(sid)
    return as_is


def _split_req_name_and_def(text: str, req_id: str) -> tuple[str, str]:
    cleaned = text
    if req_id in cleaned:
        after = cleaned.split(req_id, 1)[1].lstrip(' :|-]).\t')
    else:
        after = cleaned
    if '|' in after:
        parts = [p.strip() for p in after.split('|') if p.strip()]
        if len(parts) >= 2:
            return parts[0][:80], ' '.join(parts[1:])
    for sep in (':', '：', ' - '):
        if sep in after:
            left, right = after.split(sep, 1)
            if 2 <= len(left.strip()) <= 50 and right.strip():
                return left.strip(), right.strip()
    words = after.split()
    name = ' '.join(words[:5])[:50] if words else req_id
    return name, after or text


def _extract_requirements(units: list[dict[str, Any]]) -> list[dict[str, Any]]:
    reqs: list[dict[str, Any]] = []
    by_id: dict[str, dict[str, Any]] = {}
    current_req: dict[str, Any] | None = None

    for u in units:
        t = u['text'].strip()
        if not t:
            continue
        m_id = _REQ_ID_RE.search(t)
        req_id = m_id.group(1) if m_id else None
        is_explicit_req = bool(req_id)

        # Skip pure evaluation weight lines or header-only table rows
        if t.startswith('요구사항 ID') or t.startswith('평가항목 |'):
            current_req = None
            continue

        if is_explicit_req and req_id:
            if req_id in by_id:
                existing = by_id[req_id]
                existing['details'].append({
                    'text': t,
                    'source_id': u['source_id'],
                    'section': u['section'],
                    'location': u['location'],
                    'origin_type': u['origin_type'],
                })
                existing['deliverables'] = sorted(set(existing['deliverables']) | {m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()})
                existing['verification_methods'] = sorted(set(existing['verification_methods']) | {m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()})
                current_req = existing
                continue

            name, definition = _split_req_name_and_def(t, req_id)
            prefix = req_id.split('-', 1)[0]
            rec = {
                'req_id': req_id,
                'family': prefix,
                'name': name,
                'definition': definition,
                'details': [],
                'mandatory': bool(_MANDATORY_RE.search(t)) or True,
                'deliverables': sorted({m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()}),
                'verification_methods': sorted({m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()}),
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
            }
            reqs.append(rec)
            by_id[req_id] = rec
            current_req = rec
            continue

        # Attach indented bullets, footnotes, or detail lines to the active requirement
        if current_req is not None and (
            u['bullet_level'] > 0
            or u['origin_type'] == 'footnote'
            or t.startswith(('세부내용', '세부조건', '정의', '내용', '단,', '조건'))
        ):
            current_req['details'].append({
                'text': t,
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
            })
            current_req['deliverables'] = sorted(set(current_req['deliverables']) | {m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()})
            current_req['verification_methods'] = sorted(set(current_req['verification_methods']) | {m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()})
            continue

        # Standalone mandatory sentence without explicit REQ-ID
        if _MANDATORY_RE.search(t) and not any(k in u['section'] for k in ('평가', '제출', '작성요령', '안내', '계약', '기술 조건', '기술 및 계약')):
            current_req = None
            auto_id = f'REQ-AUTO-{len(reqs) + 1:03d}'
            name, definition = _split_req_name_and_def(t, auto_id)
            rec = {
                'req_id': auto_id,
                'family': 'AUTO',
                'name': name,
                'definition': definition,
                'details': [],
                'mandatory': True,
                'deliverables': sorted({m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()}),
                'verification_methods': sorted({m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()}),
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
            }
            reqs.append(rec)
            by_id[auto_id] = rec
        else:
            if u['bullet_level'] == 0 and u['origin_type'] == 'body':
                current_req = None

    return reqs


def _extract_deliverables(units: list[dict[str, Any]]) -> list[dict[str, Any]]:
    deliverables: list[dict[str, Any]] = []
    seen: set[str] = set()
    for u in units:
        t = u['text']
        if not (_DELIVERABLE_RE.search(t) or '산출물' in u['section'] or '제출' in u['section']):
            continue
        if t.startswith(('산출물명 |', '제출물 |')):
            continue
        sched_m = re.search(r'(착수\s*후\s*\d+\s*일\s*이내|종료\s*전|완료\s*시|단계\s*완료\s*시|매월|분기별|납품\s*시|\d{4}[-.]\d{1,2}[-.]\d{1,2})', t)
        std_m = re.search(r'(HWPX?|PDF|PPTX?|XLSX?|원본\s*파일|부수\s*\d+부|전자파일|제본)', t, re.I)
        for m in _DELIVERABLE_RE.finditer(t):
            name = m.group(1).strip()
            if len(name) < 3 or name in seen:
                continue
            seen.add(name)
            deliverables.append({
                'name': name,
                'standard': std_m.group(1) if std_m else 'RFP 명시 기준 준수',
                'schedule': sched_m.group(1) if sched_m else '단계별 제출 일정 준수',
                'source_text': t,
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
            })
    return deliverables


def _extract_technical_conditions(units: list[dict[str, Any]]) -> dict[str, Any]:
    tech: dict[str, Any] = {
        'architecture': [],
        'standards': [],
        'performance': [],
        'security': [],
        'source_ids': [],
    }
    for u in units:
        t = u['text']
        sid = u['source_id']
        matched = False
        if any(k in t for k in ('아키텍처', '이중화', '클라우드', 'MSA', '컨테이너', 'Kubernetes', 'DR', '가용성', '네트워크 구성')):
            tech['architecture'].append(t)
            matched = True
        if any(k in t for k in ('표준', '전자정부', '프레임워크', 'KISA', 'ISMS', 'ISO', 'OWASP', '개방형', '호환성', '웹표준', '접근성')):
            tech['standards'].append(t)
            matched = True
        if any(k in t for k in ('성능', '응답시간', 'TPS', '동시', 'ms', '초 이내', 'RTO', 'RPO', '처리량', '가동률', 'SLA')):
            tech['performance'].append(t)
            matched = True
        if any(k in t for k in ('보안', '암호화', 'MFA', '다중인증', '접근통제', '개인정보', '방화벽', '취약점', '모의해킹', '시큐어코딩', '로그')):
            tech['security'].append(t)
            matched = True
        if matched and sid not in tech['source_ids']:
            tech['source_ids'].append(sid)
    return tech


def _extract_contract_conditions(units: list[dict[str, Any]]) -> dict[str, Any]:
    contract: dict[str, Any] = {
        'inspection': [],
        'handover': [],
        'warranty': [],
        'source_ids': [],
    }
    for u in units:
        t = u['text']
        sid = u['source_id']
        matched = False
        if any(k in t for k in ('검사', '검수', '인수시험', '완료검사', '감리')):
            contract['inspection'].append(t)
            matched = True
        if any(k in t for k in ('인수인계', '기술이전', '운영이관', '교육훈련', '안정화')):
            contract['handover'].append(t)
            matched = True
        if any(k in t for k in ('하자보수', '무상하자', '유지보수', '하자담보', '무상 유지')):
            contract['warranty'].append(t)
            matched = True
        if matched and sid not in contract['source_ids']:
            contract['source_ids'].append(sid)
    return contract


def _parse_eval_table_header(parts: list[str]) -> dict[str, int | None] | None:
    """Detect evaluation table header column roles (supports bare numeric weight columns)."""
    if len(parts) < 2:
        return None
    name_col: int | None = None
    cat_col: int | None = None
    weight_col: int | None = None
    method_col: int | None = None
    for idx, col in enumerate(parts):
        c = re.sub(r'\s+', '', col)
        if any(k in c for k in ('평가항목', '평가영역', '세부항목', '심사항목', '항목명')) or c == '항목':
            if name_col is None:
                name_col = idx
        elif c in ('구분', '평가구분', '유형', '분류'):
            cat_col = idx
        elif any(k in c for k in ('배점', '점수', '가중치', '배점한도')):
            weight_col = idx
        elif any(k in c for k in ('평가방법', '평가기준', '평가방식', '산정기준', '비고')):
            method_col = idx
    if name_col is not None or weight_col is not None:
        return {
            'name_col': name_col if name_col is not None else 0,
            'cat_col': cat_col,
            'weight_col': weight_col,
            'method_col': method_col,
        }
    return None


def _table_prefix_for_location(loc: str) -> str:
    if ':row:' in loc:
        return loc.rsplit(':row:', 1)[0]
    if '!row:' in loc:
        return loc.rsplit('!row:', 1)[0]
    return ''


def _extract_evaluation_criteria(units: list[dict[str, Any]]) -> list[dict[str, Any]]:
    criteria: list[dict[str, Any]] = []
    seen_names: set[str] = set()
    eval_table_headers: dict[str, dict[str, int | None]] = {}

    for u in units:
        t = u['text'].strip()
        sec = u['section']
        if t.startswith(('제안서 목차', '작성 목차', '규격', '분량', '제출방법', '제출처', '제출기한')):
            continue

        parts = [p.strip() for p in t.split('|')] if '|' in t else [t]
        t_prefix = _table_prefix_for_location(str(u.get('location', '')))

        # Register evaluation table headers regardless of section title
        if len(parts) >= 2 and (u.get('origin_type') == 'table' or '|' in t):
            hdr_map = _parse_eval_table_header(parts)
            if hdr_map is not None:
                if t_prefix:
                    eval_table_headers[t_prefix] = hdr_map
                continue

        if t.startswith(('평가항목 |', '구분 |', '평가영역 |', '항목 |')):
            continue

        hdr_info = eval_table_headers.get(t_prefix) if t_prefix else None
        in_eval_sec = any(k in sec for k in ('평가', '배점', '심사', '선정'))
        is_eval_table_row = hdr_info is not None or (u.get('origin_type') == 'table' and in_eval_sec)
        has_eval_cue = bool(_EVAL_WEIGHT_RE.search(t)) or any(
            k in t for k in ('평가항목', '정량평가', '정성평가', '기술평가', '가격평가', '정량', '정성')
        )
        if not (is_eval_table_row or (in_eval_sec and has_eval_cue) or ('평가항목' in t)):
            continue

        # Determine criterion name first and skip summary/total rows
        if hdr_info is not None and hdr_info['name_col'] is not None and hdr_info['name_col'] < len(parts):
            raw_name = parts[hdr_info['name_col']]
        elif len(parts) >= 2 and parts[0] not in ('정량', '정성', '기술평가', '가격평가'):
            raw_name = parts[0]
        elif len(parts) >= 2:
            raw_name = parts[1]
        else:
            raw_name = t

        name = re.sub(r'\(\s*\d+(?:\.\d+)?\s*(?:점|%)\s*\)', '', raw_name).strip(' :|-')
        if not name or len(name) < 2 or name in ('합계', '총계', '총점', '소계', '계', 'Total', 'TOTAL'):
            continue

        category = '미분류'
        cat_source = parts[hdr_info['cat_col']] if (hdr_info and hdr_info['cat_col'] is not None and hdr_info['cat_col'] < len(parts)) else t
        if any(k in cat_source for k in ('정량', '객관적')) or any(k in t for k in ('정량', '객관적')):
            category = '정량'
        elif any(k in cat_source for k in ('정성', '주관적', '기술능력', '기술평가')) or any(k in t for k in ('정성', '주관적', '기술능력', '기술평가')):
            category = '정성'
        elif '가격' in cat_source or '가격' in name or '가격' in t:
            category = '가격'

        weight: float | None = None
        if hdr_info is not None and hdr_info['weight_col'] is not None and hdr_info['weight_col'] < len(parts):
            w_cell = parts[hdr_info['weight_col']]
            bare_m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(?:점|%)?', w_cell)
            if bare_m:
                weight = float(bare_m.group(1))
        if weight is None:
            wm = _EVAL_WEIGHT_RE.search(t)
            if wm:
                weight = float(wm.group(1))

        method = '정성 발표 및 서면 평가'
        if category == '정량':
            method = '증빙서류 기반 정량 산정'
        elif category == '가격':
            method = '입찰가격 평점 산식 적용'
        if hdr_info is not None and hdr_info['method_col'] is not None and hdr_info['method_col'] < len(parts):
            m_cell = parts[hdr_info['method_col']].strip()
            if m_cell:
                method = m_cell
        else:
            for p in parts:
                if any(k in p for k in ('서면', '발표', '산식', '증빙', '시연', 'BMT')):
                    method = p
                    break

        if name in seen_names and weight is None:
            continue
        seen_names.add(name)

        criteria.append({
            'id': f'EVAL-{len(criteria) + 1:03d}',
            'name': name,
            'category': category,
            'weight': weight,
            'weight_specified': weight is not None,
            'method': method,
            'source_text': t,
            'source_id': u['source_id'],
            'section': sec,
            'location': u['location'],
        })
    return criteria


def _split_toc_entries(raw: str) -> list[str]:
    """Split a TOC string whether comma-separated or inline numbered ('1. A 2. B 3. C')."""
    text = str(raw or '').strip()
    if not text:
        return []
    # Check for multiple inline numbered sections like '1. 제안개요 2. 사업이해 3. 수행방안'
    if len(re.findall(r'(?:^|\s)\d+(?:\.\d+)*[.)]\s+', text)) >= 2:
        parts = [p.strip(' ,/') for p in re.split(r'(?=(?:^|\s)\d+(?:\.\d+)*[.)]\s+)', text) if p.strip(' ,/')]
        if len(parts) >= 2:
            return parts
    return [item.strip() for item in re.split(r'[,/]\s*', text) if item.strip()]


def _extract_writing_guidelines(units: list[dict[str, Any]]) -> dict[str, Any]:
    guide: dict[str, Any] = {
        'toc': [],
        'format_spec': [],
        'volume_limit': 'RFP에 별도 분량 제한 없음',
        'has_explicit_volume_limit': False,
        'submission_method': [],
        'source_ids': [],
    }
    in_toc = False
    for u in units:
        t = u['text'].strip()
        sid = u['source_id']
        sec = u['section']
        matched = False
        if any(k in t for k in ('제안서 목차', '작성 목차', '목차 구성')) or '목차' in sec:
            in_toc = True
            matched = True
            if ':' in t or '：' in t:
                after = re.split(r'[:：]', t, maxsplit=1)[1].strip()
                if after:
                    for item in _split_toc_entries(after):
                        if item not in guide['toc']:
                            guide['toc'].append(item)
        elif in_toc and (u['bullet_level'] > 0 or re.match(r'^(?:\d+\.|[I|V|X]+\.|[가-힣]\.|제\d+장)', t)):
            for item in _split_toc_entries(t):
                if item not in guide['toc']:
                    guide['toc'].append(item)
            matched = True
        elif in_toc and not any(k in sec for k in ('목차', '작성')):
            in_toc = False

        if any(k in t for k in ('A4', 'PPT', 'PPTX', 'PDF', 'HWP', '글꼴', '폰트', '여백', '단면', '양면', '가로', '세로')):
            guide['format_spec'].append(t)
            matched = True

        vol_m = re.search(r'(\d+\s*(?:페이지|쪽|매|장)\s*(?:이내|이하|제한))', t)
        if vol_m:
            guide['volume_limit'] = vol_m.group(1)
            guide['has_explicit_volume_limit'] = True
            matched = True
        elif any(k in t for k in ('분량 제한 없음', '페이지 제한 없음', '매수 제한 없음')):
            guide['volume_limit'] = '제한 없음 (RFP 명시)'
            guide['has_explicit_volume_limit'] = False
            matched = True

        if any(k in t for k in ('제출방법', '나라장터', '온라인 제출', '이메일 제출', '방문 제출', 'USB', 'e-발주시스템', '제출처', '제출기한')):
            guide['submission_method'].append(t)
            matched = True

        if matched and sid not in guide['source_ids']:
            guide['source_ids'].append(sid)
    return guide


def _extract_constraints(units: list[dict[str, Any]]) -> dict[str, Any]:
    constraints: dict[str, Any] = {
        'mandatory_conditions': [],
        'restrictions_and_exceptions': [],
        'source_ids': [],
    }
    for u in units:
        t = u['text']
        sid = u['source_id']
        matched = False
        if _CONFLICT_COND_RE.search(t) or any(k in t for k in ('제한사항', '금지', '불가', '제외')):
            constraints['restrictions_and_exceptions'].append({
                'text': t,
                'source_id': sid,
                'section': u['section'],
                'location': u['location'],
            })
            matched = True
        if _MANDATORY_RE.search(t) and any(k in t for k in ('준수', '보안', '법령', '자격', '하도급', '상주', '필수')):
            constraints['mandatory_conditions'].append({
                'text': t,
                'source_id': sid,
                'section': u['section'],
                'location': u['location'],
            })
            matched = True
        if matched and sid not in constraints['source_ids']:
            constraints['source_ids'].append(sid)
    return constraints


def _detect_rfp_diagnostics(
    units: list[dict[str, Any]],
    overview: dict[str, Any],
    reqs: list[dict[str, Any]],
    contract: dict[str, Any],
    eval_criteria: list[dict[str, Any]],
    guide: dict[str, Any],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    omissions: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []
    ambiguities: list[dict[str, Any]] = []

    # 1. Omissions
    for field_key, label in (('project_name', '사업명'), ('period', '사업기간'), ('budget', '사업예산')):
        if not overview.get(field_key):
            omissions.append({
                'domain': 'project_overview',
                'field': field_key,
                'severity': 'HIGH',
                'message': f'RFP에서 {label} 정보가 명시적으로 확인되지 않음',
            })
    if not eval_criteria:
        omissions.append({
            'domain': 'evaluation_criteria',
            'field': 'evaluation_criteria',
            'severity': 'HIGH',
            'message': 'RFP에서 평가항목 및 배점 기준이 확인되지 않음',
        })
    elif not any(c['weight_specified'] for c in eval_criteria):
        omissions.append({
            'domain': 'evaluation_criteria',
            'field': 'weights',
            'severity': 'HIGH',
            'message': '평가항목은 존재하나 배점이 명시되지 않음 (UNSPECIFIED_IN_RFP)',
        })
    if not contract.get('warranty'):
        omissions.append({
            'domain': 'contract_conditions',
            'field': 'warranty',
            'severity': 'MEDIUM',
            'message': '하자보수 또는 유지보수 조건이 RFP에서 명시되지 않음',
        })
    if not guide.get('toc'):
        omissions.append({
            'domain': 'writing_guidelines',
            'field': 'toc',
            'severity': 'MEDIUM',
            'message': 'RFP 지정 제안서 목차가 명시되지 않아 표준 제안 목차 적용 대상임',
        })
    unverified_reqs = [r['req_id'] for r in reqs if not r.get('verification_methods')]
    if unverified_reqs:
        omissions.append({
            'domain': 'requirements',
            'field': 'verification_methods',
            'severity': 'MEDIUM',
            'message': f'검증 방법이 명시되지 않은 요구사항 존재: {", ".join(unverified_reqs[:10])}',
        })

    # 2. Conflicts (e.g. different RTO/RPO/budget/period numbers across units)
    metric_sightings: dict[str, list[tuple[str, str, str]]] = collections.defaultdict(list)
    metric_patterns = {
        'RTO': re.compile(r'RTO\s*[:는은]?\s*(\d+(?:\.\d+)?\s*(?:시간|분|초|ms|h))', re.I),
        'RPO': re.compile(r'RPO\s*[:는은]?\s*(\d+(?:\.\d+)?\s*(?:시간|분|초|ms|h))', re.I),
        '예산': re.compile(r'(?:사업예산|추정가격|총사업비)\s*[:는은]?\s*(\d[\d,.]*\s*(?:억원|백만원|천만원|원))'),
        '사업기간': re.compile(r'(?:사업기간|수행기간)\s*[:는은]?\s*(\d+\s*(?:개월|일|년))'),
    }
    for u in units:
        for metric, pat in metric_patterns.items():
            m = pat.search(u['text'])
            if m:
                val = norm(m.group(1))
                metric_sightings[metric].append((val, u['source_id'], u['text']))
    for metric, sightings in metric_sightings.items():
        distinct = {s[0] for s in sightings}
        if len(distinct) > 1:
            conflicts.append({
                'type': 'NUMERIC_CONFLICT',
                'metric': metric,
                'values': sorted(distinct),
                'description': f'{metric} 수치가 문서 내 상이하게 기재됨 ({", ".join(sorted(distinct))})',
                'source_ids': [s[1] for s in sightings],
            })

    # 3. Ambiguities
    for u in units:
        m = _AMBIGUITY_RE.search(u['text'])
        if m:
            ambiguities.append({
                'type': 'VAGUE_CRITERIA',
                'term': m.group(1),
                'description': f'정량 기준 없이 모호한 표현("{m.group(1)}")이 포함되어 발주처 질의 및 기준 확정 필요',
                'source_id': u['source_id'],
                'location': u['location'],
                'text': u['text'],
            })

    return omissions, conflicts, ambiguities


def analyze_rfp_full(
    source: str | Path | list[Any] | dict[str, Any],
    *,
    source_name: str | None = None,
) -> dict[str, Any]:
    """Engine 1: Parse RFP (PDF/HWP/HWPX/XLSX/MD/TXT/lines/inventory) and extract all 9 domains + diagnostics."""
    label, units, tables = _coerce_rfp_source(source, source_name)
    footnotes = [u for u in units if u['origin_type'] == 'footnote']
    annexes = [u for u in units if u['origin_type'] == 'annex']

    project_overview = _extract_project_overview(units)
    as_is_status = _extract_as_is_status(units)
    requirements = _extract_requirements(units)
    deliverables = _extract_deliverables(units)
    technical_conditions = _extract_technical_conditions(units)
    contract_conditions = _extract_contract_conditions(units)
    evaluation_criteria = _extract_evaluation_criteria(units)
    writing_guidelines = _extract_writing_guidelines(units)
    constraints = _extract_constraints(units)

    omissions, conflicts, ambiguities = _detect_rfp_diagnostics(
        units, project_overview, requirements, contract_conditions, evaluation_criteria, writing_guidelines
    )

    return {
        'schema': 'apex-rfp-full-analysis-v1',
        'source_name': label,
        'unit_count': len(units),
        'units': units,
        'tables': tables,
        'footnotes': footnotes,
        'annexes': annexes,
        'project_overview': project_overview,
        'as_is_status': as_is_status,
        'requirements': requirements,
        'deliverables': deliverables,
        'technical_conditions': technical_conditions,
        'contract_conditions': contract_conditions,
        'evaluation_criteria': evaluation_criteria,
        'writing_guidelines': writing_guidelines,
        'constraints': constraints,
        'omissions': omissions,
        'conflicts': conflicts,
        'ambiguities': ambiguities,
    }


def _split_atomic_clauses(text: str) -> list[str]:
    """Split a compound requirement statement into atomic sub-condition clauses."""
    parts = [text.strip()]
    splitters = (
        r'\s*;\s*',
        r'\s*/\s*(?=[가-힣A-Za-z0-9]{2,})',
        r'(?<=[다함음])\.\s+',
        r'\s+(?:및|하며|하고)\s+(?=[가-힣A-Za-z0-9(]{2,})',
        r'\s+(?=(?:단,|단\s+|예외:|조건:))',
    )
    for pat in splitters:
        next_parts: list[str] = []
        for p in parts:
            segs = [s.strip() for s in re.split(pat, p) if s and s.strip()]
            next_parts.extend(segs if segs else [p])
        parts = next_parts
    # Deduplicate preserving order and ignore tiny fragments
    out: list[str] = []
    for p in parts:
        if len(p) >= 3 and p not in out:
            out.append(p)
    return out or [text.strip()]


def _build_10_section_blueprint(req: dict[str, Any], sub_conditions: list[dict[str, Any]]) -> list[dict[str, Any]]:
    req_id = req['req_id']
    name = req['name']
    defn = req['definition']
    delivs = req.get('deliverables') or ['세부 설계서', '시험 결과서']
    verifs = req.get('verification_methods') or ['단위 및 통합 검증 시험']
    src_refs = sorted({req['source_id']} | {sc['source_id'] for sc in sub_conditions})
    sub_ids = [sc['sub_id'] for sc in sub_conditions]

    contents: dict[str, str] = {
        '요구사항 이해': f'{req_id}({name})의 핵심 목적은 {defn}에 있으며, 발주처의 운영 안정성과 규정 준수를 동시에 달성해야 함',
        '제안 전략': f'원문 세부조건({", ".join(sub_ids)})을 누락 없이 구현하기 위해 단계별 검증 게이트와 자동화된 통제 체계를 적용하는 전략을 제시함',
        '세부 수행방안': ' '.join(f'[{sc["sub_id"]}] {sc["text"]}에 대한 상세 구현 및 운영 절차를 수립하여 적용함.' for sc in sub_conditions),
        '적용 기술 및 방법론': '검증된 표준 아키텍처와 표준 개발 방법론을 기반으로 확장성, 보안성, 유지보수성을 확보하는 기술 구조를 적용함',
        '단계별 수행절차': '요구분석, 상세설계, 구축 및 연계, 단위 및 통합시험, 시범운영 및 이관의 5단계 절차로 수행함',
        '담당 역할 및 책임': '사업총괄(PM) 주도하에 아키텍트, 기술리더(PL), 품질 및 보안 담당자가 역할별 R&R에 따라 산출물 검토와 이행을 책임짐',
        '산출물': f'요구사항 이행 증빙을 위해 {", ".join(delivs)}를 공식 산출물로 작성하여 단계별 검수 시 제출함',
        '검증 및 완료 기준': f'{", ".join(verifs)}을 수행하여 모든 세부조건({", ".join(sub_ids)})이 목표 기준을 100% 충족함을 입증한 후 완료 처리함',
        '기대효과': f'{name} 영역의 표준화, 운영 장애 위험 감소, 객관적 품질 검증을 통해 사업 목표 달성에 기여함',
        '원문 요구사항 대응 근거': f'원문 위치 {req["location"]}({req["origin_type"]}, 섹션: {req["section"]}), 근거 ID {", ".join(src_refs)}에 기반하여 전 조건을 추적 관리함',
    }
    blueprint: list[dict[str, Any]] = []
    for order, title in enumerate(BLUEPRINT_SECTIONS, 1):
        blueprint.append({
            'order': order,
            'title': title,
            'content': _clean_korean_copy(contents[title]),
            'source_ids': src_refs,
            'sub_condition_ids': sub_ids,
        })
    return blueprint


def decompose_requirements_deep(rfp_analysis: dict[str, Any]) -> dict[str, Any]:
    """Engine 2: Break every requirement into atomic SUB-xxx conditions and 10-section response blueprints."""
    if not isinstance(rfp_analysis, dict) or 'requirements' not in rfp_analysis:
        raise ValueError('rfp_analysis dict with requirements is required')

    reqs = rfp_analysis.get('requirements', [])
    decomposed: list[dict[str, Any]] = []
    all_subs: list[dict[str, Any]] = []
    sub_counter = 0

    for req in reqs:
        req_id = str(req.get('req_id', f'REQ-{len(decomposed) + 1:03d}'))
        req_subs: list[dict[str, Any]] = []

        raw_sources: list[dict[str, Any]] = [{
            'text': str(req.get('definition', '')).strip(),
            'source_id': req.get('source_id', ''),
            'section': req.get('section', '본문'),
            'location': req.get('location', ''),
            'origin_type': req.get('origin_type', 'body'),
        }]
        for d in req.get('details', []):
            if isinstance(d, dict) and str(d.get('text', '')).strip():
                raw_sources.append(d)
            elif isinstance(d, str) and d.strip():
                raw_sources.append({
                    'text': d.strip(),
                    'source_id': req.get('source_id', ''),
                    'section': req.get('section', '본문'),
                    'location': req.get('location', ''),
                    'origin_type': req.get('origin_type', 'body'),
                })

        for src_item in raw_sources:
            clauses = _split_atomic_clauses(str(src_item['text']))
            for clause in clauses:
                sub_counter += 1
                sub_id = f'SUB-{sub_counter:03d}'
                sub_rec = {
                    'sub_id': sub_id,
                    'req_id': req_id,
                    'text': _clean_korean_copy(clause),
                    'mandatory': bool(_MANDATORY_RE.search(clause)) or bool(req.get('mandatory', True)),
                    'source_id': str(src_item.get('source_id', req.get('source_id', ''))),
                    'section': str(src_item.get('section', req.get('section', '본문'))),
                    'location': str(src_item.get('location', req.get('location', ''))),
                    'origin_type': str(src_item.get('origin_type', req.get('origin_type', 'body'))),
                }
                req_subs.append(sub_rec)
                all_subs.append(sub_rec)

        blueprint = _build_10_section_blueprint(req, req_subs)
        decomposed.append({
            'req_id': req_id,
            'name': _clean_korean_copy(str(req.get('name', req_id))),
            'definition': _clean_korean_copy(str(req.get('definition', ''))),
            'source_id': req.get('source_id', ''),
            'section': req.get('section', '본문'),
            'location': req.get('location', ''),
            'origin_type': req.get('origin_type', 'body'),
            'sub_conditions': req_subs,
            'response_blueprint': blueprint,
        })

    return {
        'schema': 'apex-rfp-deep-decomposition-v1',
        'requirement_count': len(decomposed),
        'sub_condition_count': len(all_subs),
        'blueprint_section_titles': list(BLUEPRINT_SECTIONS),
        'requirements': decomposed,
        'sub_conditions': all_subs,
    }


def _strip_for_parrot_compare(text: str) -> set[str]:
    cleaned = _PARROT_BOILERPLATE_RE.sub('', text.strip())
    tokens = re.findall(r'[가-힣A-Za-z0-9]{2,}', cleaned)
    stop = {'한다', '해야', '하여야', '있는', '위한', '대한', '통해', '기반', '체계', '방안', '수행', '지원', '구축', '제공'}
    return {t.casefold() for t in tokens if t.casefold() not in stop}


def detect_rfp_parrot(requirement_text: str, response_text: str) -> dict[str, Any]:
    """Flag shallow RFP restatements lacking concrete execution steps, artifacts, or verification criteria."""
    if not str(requirement_text or '').strip() or not str(response_text or '').strip():
        raise ValueError('both requirement_text and response_text must be non-empty')

    req_tokens = _strip_for_parrot_compare(requirement_text)
    resp_tokens = _strip_for_parrot_compare(response_text)
    overlap = len(req_tokens & resp_tokens) / max(1, len(resp_tokens))
    novel_tokens = resp_tokens - req_tokens

    has_execution = bool(_EXECUTION_SIGNAL_RE.search(response_text)) and len(novel_tokens) >= 4
    has_artifact = bool(_DELIVERABLE_RE.search(response_text))
    has_verification = bool(_VERIFY_RE.search(response_text)) or bool(re.search(r'\d+(?:\.\d+)?\s*(?:%|ms|초|분|시간|건|일)', response_text))
    has_vague_filler = bool(_PARROT_VAGUE_RE.search(response_text))

    missing: list[str] = []
    if not has_execution:
        missing.append('execution_steps')
    if not has_artifact:
        missing.append('deliverables')
    if not has_verification:
        missing.append('verification_criteria')

    reasons: list[str] = []
    if overlap >= 0.60 and len(novel_tokens) < 6:
        reasons.append('원문 요구사항 어휘를 단순 재진술하여 신규 구현 내용이 부족함')
    if has_vague_filler:
        reasons.append('추상적 의지 표현이 포함되어 구체적 이행 근거가 부족함')
    if missing:
        reasons.append('구체적 요소 누락: ' + ', '.join(missing))

    parrot_score = round(
        min(1.0, (0.45 * overlap) + (0.18 * len(missing)) + (0.20 if has_vague_filler else 0.0)),
        3,
    )
    is_parrot = bool(
        (len(missing) >= 2 and (overlap >= 0.45 or len(novel_tokens) < 5 or has_vague_filler))
        or (overlap >= 0.70 and len(novel_tokens) < 5)
        or (len(missing) == 3)
    )

    rec = (
        '원문 반복을 제거하고 구체적 실행 절차, 산출물, 정량 검증 기준을 보완해야 함'
        if is_parrot
        else '실행 방안, 산출물, 검증 기준이 구체적으로 제시됨'
    )
    return {
        'is_parrot': is_parrot,
        'parrot_score': parrot_score,
        'overlap_ratio': round(overlap, 3),
        'novel_token_count': len(novel_tokens),
        'missing_elements': missing,
        'reasons': reasons,
        'checks': {
            'has_execution_steps': has_execution,
            'has_deliverables': has_artifact,
            'has_verification_criteria': has_verification,
            'has_vague_filler': has_vague_filler,
        },
        'recommendation': _clean_korean_copy(rec),
    }


def _evaluator_questions_for_criterion(name: str, category: str) -> list[str]:
    if category == '정량':
        return [
            f'{name} 증빙 서류의 기준일과 공식 발급기관 진위 여부가 확인되는가',
            f'{name} 만점 기준 대비 제안사의 실제 보유 수치와 격차 보완 대책이 명확한가',
        ]
    if category == '가격':
        return [
            f'{name} 산출 내역이 RFP 과업 범위 및 투입 공수와 일관되게 연결되는가',
        ]
    if any(k in name for k in ('아키텍처', '기술', '시스템', '클라우드', 'AI', '데이터')):
        return [
            f'{name} 설계가 현행 시스템의 병목과 요구사항을 기술적으로 어떻게 해결하는가',
            f'{name} 목표 성능과 장애 복구 기준(RTO/RPO)을 객관적 시험으로 입증할 수 있는가',
        ]
    if any(k in name for k in ('보안', '안전', '개인정보', '인증')):
        return [
            f'{name} 통제 방안이 관련 법령과 보안 가이드라인을 전 구간에서 충족하는가',
            f'취약점 점검 및 모의해킹 조치 완료 기준이 명확히 제시되었는가',
        ]
    if any(k in name for k in ('사업관리', '품질', '일정', '수행', '조직', '지원', '이관', '유지')):
        return [
            f'{name} 거버넌스와 위험 대응 절차가 일정 지연 없이 작동하도록 설계되었는가',
            f'산출물 품질 검증과 발주처 인수인계 및 안정화 계획이 구체적인가',
        ]
    return [
        f'{name} 평가항목에서 요구하는 핵심 성과와 검증 근거가 구체적으로 제시되었는가',
        f'단순 원칙 선언이 아닌 실행 절차와 산출물 기준이 명확한가',
    ]


def analyze_evaluation_criteria(
    rfp_analysis: dict[str, Any],
    *,
    demo_mode: bool = False,
    allow_hypothetical: bool = False,
) -> dict[str, Any]:
    """Engine 3: Extract real evaluation weights & map criteria; block dummy weights when demo_mode=False."""
    if not isinstance(rfp_analysis, dict) or 'evaluation_criteria' not in rfp_analysis:
        raise ValueError('rfp_analysis dict with evaluation_criteria is required')
    if allow_hypothetical and not demo_mode:
        raise ValueError('hypothetical evaluation weights are strictly prohibited when demo_mode=False')

    raw_criteria = list(rfp_analysis.get('evaluation_criteria', []))
    reqs = list(rfp_analysis.get('requirements', []))
    verified_weights = [c for c in raw_criteria if c.get('weight_specified') and c.get('weight') is not None]
    all_have_weights = bool(raw_criteria) and len(verified_weights) == len(raw_criteria)

    if not raw_criteria or not verified_weights:
        if not demo_mode:
            mapped_unspecified = []
            for c in raw_criteria:
                cname = _clean_korean_copy(str(c.get('name', '')))
                cat = str(c.get('category', '미분류'))
                mapped_unspecified.append({
                    'id': c.get('id', f'EVAL-{len(mapped_unspecified) + 1:03d}'),
                    'name': cname,
                    'category': cat,
                    'weight': 'UNSPECIFIED_IN_RFP',
                    'weight_specified': False,
                    'source_verified': False,
                    'method': _clean_korean_copy(str(c.get('method', ''))),
                    'evaluator_questions': _evaluator_questions_for_criterion(cname, cat),
                    'response_plan': _clean_korean_copy(f'{cname} 항목은 RFP 배점 확인 후 가중치에 비례하여 상세 대응방안을 확장함'),
                    'depth_allocation': 'UNSPECIFIED_IN_RFP',
                    'source_id': c.get('source_id', ''),
                })
            return {
                'schema': 'apex-evaluation-intel-v1',
                'status': 'UNSPECIFIED_IN_RFP',
                'source_verified': False,
                'demo_mode': False,
                'hypothetical_weights_used': False,
                'total_weight': 'UNSPECIFIED_IN_RFP',
                'criteria_count': len(mapped_unspecified),
                'criteria': mapped_unspecified,
                'errors': ['RFP 내 실제 평가 배점이 명시되지 않아 임의 배점 할당을 차단함 (UNSPECIFIED_IN_RFP)'],
            }

        # demo_mode=True: allow clearly tagged synthetic demo weights only
        demo_count = max(1, len(raw_criteria))
        demo_weight = round(100.0 / demo_count, 2)
        demo_criteria = []
        for idx, c in enumerate(raw_criteria, 1):
            cname = _clean_korean_copy(str(c.get('name', f'데모 평가항목 {idx}')))
            cat = str(c.get('category', '정성'))
            demo_criteria.append({
                'id': c.get('id', f'EVAL-{idx:03d}'),
                'name': cname,
                'category': cat,
                'weight': demo_weight,
                'weight_specified': False,
                'source_verified': False,
                'demo_placeholder': True,
                'method': _clean_korean_copy(str(c.get('method', '데모 시뮬레이션 평가'))),
                'evaluator_questions': _evaluator_questions_for_criterion(cname, cat),
                'response_plan': _clean_korean_copy(f'[데모 전용] {cname} 평가 기준 대응 전략 및 검증 산출물 제시'),
                'depth_allocation': {
                    'weight_share_pct': demo_weight,
                    'recommended_depth_level': 'STANDARD',
                },
                'source_id': c.get('source_id', ''),
            })
        return {
            'schema': 'apex-evaluation-intel-v1',
            'status': 'DEMO_ONLY_HYPOTHETICAL_WEIGHTS',
            'source_verified': False,
            'demo_mode': True,
            'hypothetical_weights_used': True,
            'total_weight': round(sum(x['weight'] for x in demo_criteria), 2),
            'criteria_count': len(demo_criteria),
            'criteria': demo_criteria,
            'errors': [],
        }

    total_weight = sum(float(c['weight']) for c in verified_weights)
    mapped: list[dict[str, Any]] = []
    errors: list[str] = []
    if not all_have_weights:
        errors.append('일부 평가항목의 배점이 RFP에 명시되지 않아 해당 항목을 UNSPECIFIED_IN_RFP로 표시함')

    for c in raw_criteria:
        cname = _clean_korean_copy(str(c.get('name', '')))
        cat = str(c.get('category', '미분류'))
        w = float(c['weight']) if c.get('weight_specified') and c.get('weight') is not None else None
        keywords = [kw for kw in re.split(r'[\s,/]+', cname) if len(kw) >= 2]
        linked_reqs = [
            r['req_id'] for r in reqs
            if any(kw in f'{r.get("name", "")} {r.get("definition", "")} {r.get("section", "")}' for kw in keywords)
        ]

        if w is not None and total_weight > 0:
            share = round((w / total_weight) * 100.0, 2)
            depth_level = 'HIGH' if share >= 20.0 else 'MEDIUM' if share >= 10.0 else 'STANDARD'
            depth_alloc: Any = {
                'weight_share_pct': share,
                'recommended_depth_level': depth_level,
                'relative_effort_multiplier': round(share / (100.0 / max(1, len(raw_criteria))), 2),
            }
        else:
            depth_alloc = 'UNSPECIFIED_IN_RFP'

        req_note = f' (연계 요구사항: {", ".join(linked_reqs[:6])})' if linked_reqs else ''
        mapped.append({
            'id': c.get('id', f'EVAL-{len(mapped) + 1:03d}'),
            'name': cname,
            'category': cat,
            'weight': w if w is not None else 'UNSPECIFIED_IN_RFP',
            'weight_specified': w is not None,
            'source_verified': w is not None,
            'method': _clean_korean_copy(str(c.get('method', ''))),
            'linked_req_ids': linked_reqs,
            'evaluator_questions': _evaluator_questions_for_criterion(cname, cat),
            'response_plan': _clean_korean_copy(
                f'{cname} 항목에 대해 실행 절차, 기술 검증 근거, 정량 성과 지표를 중심으로 대응함{req_note}'
            ),
            'depth_allocation': depth_alloc,
            'source_id': c.get('source_id', ''),
        })

    return {
        'schema': 'apex-evaluation-intel-v1',
        'status': 'VERIFIED_RFP_WEIGHTS' if all_have_weights else 'PARTIAL_UNSPECIFIED_WEIGHTS',
        'source_verified': all_have_weights,
        'demo_mode': demo_mode,
        'hypothetical_weights_used': False,
        'total_weight': round(total_weight, 2),
        'criteria_count': len(mapped),
        'criteria': mapped,
        'errors': errors,
    }


def audit_bid_compliance(
    rfp_analysis: dict[str, Any],
    proposal_plan: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Engine 4a: Enforce RFP-designated TOC priority, no arbitrary slide cap, and strict role separation."""
    if not isinstance(rfp_analysis, dict) or 'writing_guidelines' not in rfp_analysis:
        raise ValueError('rfp_analysis dict with writing_guidelines is required')

    guide = rfp_analysis.get('writing_guidelines', {})
    raw_rfp_toc = [x for x in guide.get('toc', []) if str(x).strip()]
    rfp_toc: list[str] = []
    for entry in raw_rfp_toc:
        for split_item in _split_toc_entries(str(entry)):
            cleaned = _clean_korean_copy(split_item)
            if cleaned and cleaned not in rfp_toc:
                rfp_toc.append(cleaned)

    expected_toc = rfp_toc if rfp_toc else [
        '1. 사업 이해 및 추진 전략',
        '2. 목표 시스템 및 기술 아키텍처',
        '3. 요구사항별 상세 수행방안',
        '4. 사업관리 및 품질 보안 계획',
        '5. 시험 검증 및 인수인계 방안',
    ]

    violations: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    plan = proposal_plan or {}

    # 1. RFP-designated TOC priority check (accepts either 'chapters' or 'toc' in proposal_plan)
    toc_ok = True
    plan_toc_input = plan.get('chapters') if 'chapters' in plan else plan.get('toc')
    if rfp_toc and plan_toc_input is not None:
        if isinstance(plan_toc_input, str):
            plan_titles = _split_toc_entries(plan_toc_input)
        else:
            plan_titles = []
            for c in plan_toc_input:
                title_str = str(c.get('title', c.get('name', '')) if isinstance(c, dict) else c).strip()
                plan_titles.extend(_split_toc_entries(title_str) or ([title_str] if title_str else []))
        last_idx = -1
        for req_ch in rfp_toc:
            req_core = re.sub(r'^\d+(?:\.\d+)*[.)]?\s*', '', req_ch).strip()
            match_pos = next(
                (i for i, pt in enumerate(plan_titles) if req_core and (req_core in pt or norm(req_core) in norm(pt))),
                None,
            )
            if match_pos is None:
                toc_ok = False
                violations.append({
                    'code': 'RFP_TOC_CHAPTER_MISSING',
                    'message': f'RFP 지정 목차 누락: {req_ch}',
                })
            elif match_pos < last_idx:
                toc_ok = False
                violations.append({
                    'code': 'RFP_TOC_ORDER_VIOLATION',
                    'message': f'RFP 지정 목차 순서 위반: {req_ch}',
                })
            else:
                last_idx = match_pos

    # 2. NO arbitrary slide cap enforcement
    has_rfp_vol_limit = bool(guide.get('has_explicit_volume_limit'))
    plan_cap = plan.get('arbitrary_slide_cap') or plan.get('max_slides')
    no_arbitrary_cap_ok = True
    if plan_cap is not None and not has_rfp_vol_limit:
        no_arbitrary_cap_ok = False
        violations.append({
            'code': 'ARBITRARY_SLIDE_CAP_PROHIBITED',
            'message': f'RFP에 분량 제한이 없으나 임의 슬라이드 상한({plan_cap})이 설정됨',
        })

    # 3. Strict role separation of 상세 제안서 / 발표자료 / 증빙자료
    role_separation = {
        '상세 제안서': {
            'role': '전 요구사항 및 세부조건의 10항목 완전 대응 기술서',
            'must_include': ['요구사항 10항목 대응', '요구사항 추적표 근거', '상세 설계 및 절차'],
            'must_exclude': ['증빙 없는 임의 실적 수치'],
        },
        '발표자료': {
            'role': '평가위원 의사결정 지원을 위한 핵심 수주 전략 및 시각화 덱',
            'must_include': ['수주 테마(Win Theme)', '목표 아키텍처 도식', '예상 질의응답 핵심'],
            'must_exclude': ['상세 제안서 본문의 무편집 장문 복제'],
        },
        '증빙자료': {
            'role': '제안사 공식 확인서, 실적증명서, 경력증명서, 인증서 및 견적 증빙 패키지',
            'must_include': ['실적증명서', '인력 경력 및 자격 증빙', '공식 인증서 및 확약서'],
            'must_exclude': ['미확인 추정치'],
        },
    }
    role_sep_ok = True
    if 'artifacts' in plan and isinstance(plan['artifacts'], dict):
        arts = plan['artifacts']
        if arts.get('presentation_duplicates_detailed_text'):
            role_sep_ok = False
            violations.append({
                'code': 'ROLE_SEPARATION_VIOLATION',
                'message': '발표자료가 상세 제안서 본문을 그대로 복제하여 역할 분리가 훼손됨',
            })
        if arts.get('evidence_mixed_into_narrative_without_tag'):
            role_sep_ok = False
            violations.append({
                'code': 'EVIDENCE_SEPARATION_VIOLATION',
                'message': '증빙 확인이 필요한 제안사 사실이 구분 태그 없이 본문 서술에 혼입됨',
            })

    if not guide.get('submission_method'):
        warnings.append({
            'code': 'SUBMISSION_METHOD_UNSPECIFIED',
            'message': 'RFP 내 제출방법 세부 안내 확인 필요',
        })

    return {
        'schema': 'apex-bid-compliance-audit-v1',
        'compliant': len(violations) == 0,
        'rfp_toc_enforced': bool(rfp_toc),
        'expected_toc': expected_toc,
        'arbitrary_slide_cap_enforced': False,
        'slide_cap_policy': 'NO_ARBITRARY_CAP',
        'rfp_volume_limit': guide.get('volume_limit', 'RFP에 별도 분량 제한 없음'),
        'format_requirements': guide.get('format_spec', []),
        'submission_requirements': guide.get('submission_method', []),
        'role_separation': role_separation,
        'violations': violations,
        'warnings': warnings,
        'checks': {
            'toc_priority_valid': toc_ok,
            'no_arbitrary_slide_cap': no_arbitrary_cap_ok,
            'role_separation_valid': role_sep_ok,
        },
    }


def classify_proposal_claims(claims: list[str | dict[str, Any]]) -> dict[str, Any]:
    """Engine 4b: Zero-Fabrication Vendor Fact Guard classifying claims into 5 strict classes."""
    if not isinstance(claims, list):
        raise TypeError('claims must be a list of strings or dicts')

    classified: list[dict[str, Any]] = []
    counts: collections.Counter[str] = collections.Counter()

    for idx, item in enumerate(claims, 1):
        if isinstance(item, str):
            text = item.strip()
            meta: dict[str, Any] = {}
        elif isinstance(item, dict):
            text = str(item.get('text', '')).strip()
            meta = item
        else:
            raise TypeError('each claim must be str or dict')
        if not text:
            raise ValueError(f'claim at index {idx} cannot be empty')

        vendor_verified = bool(meta.get('vendor_verified', False)) and bool(meta.get('evidence_ref'))
        rfp_source_id = meta.get('source_id') or meta.get('rfp_source_id')
        explicit_type = meta.get('claim_type')
        is_rfp_source = bool(meta.get('from_rfp')) or (
            bool(rfp_source_id) and not any(k in text for k in ('당사', '제안사는', '구축할 계획', '적용 방안', '가정', '보유', '보증한다', '제안한다'))
        )

        matched_vendor_cat: str | None = None
        if not is_rfp_source:
            for cat, keywords in VENDOR_EVIDENCE_CATEGORIES.items():
                if any(kw in text for kw in keywords):
                    matched_vendor_cat = cat
                    break
            if matched_vendor_cat is None:
                if _VENDOR_PERFORMANCE_COUNT_RE.search(text) or ('실적' in text and any(w in text for w in ('보유', '완료', '수행', '구축', '납품', '당사', '제안사'))):
                    matched_vendor_cat = '수행실적'
                elif _VENDOR_STAFF_COUNT_RE.search(text):
                    matched_vendor_cat = '투입인력 및 경력'
                elif _VENDOR_COST_AMOUNT_RE.search(text):
                    matched_vendor_cat = '확정 사업비 및 견적'
                elif any(w in text for w in ('당사는', '제안사는')) and '보유' in text:
                    matched_vendor_cat = '수행실적' if '실적' in text else '보유 제품 및 솔루션'

        tag = ''
        required_doc = ''
        if matched_vendor_cat is not None and not vendor_verified:
            classification = 'VENDOR_EVIDENCE_REQUIRED'
            tag = '[제안사 확인 필요]'
            required_doc = f'{matched_vendor_cat} 관련 공식 증빙자료 확인 및 첨부 필요'
        elif explicit_type in CLAIM_CLASSES and explicit_type != 'VENDOR_EVIDENCE_REQUIRED':
            classification = explicit_type
        elif is_rfp_source:
            classification = 'RFP_FACT'
        elif any(k in text for k in ('가정', '전제', '조건부', '협의 후', '미확정 시')):
            classification = 'ASSUMPTION'
        elif any(k in text for k in ('방안', '전략', '아키텍처', '설계', '적용 계획', '수행 절차', '목표 구조', '구현할', '제안')) and not re.search(r'\d+(?:\.\d+)?\s*(?:%|배|건|시간|억|원)', text):
            classification = 'PROPOSAL_APPROACH'
        elif re.search(r'\d+(?:\.\d+)?\s*(?:%|배|건|시간|억|원|년|개월)', text) and not rfp_source_id and not vendor_verified:
            classification = 'UNCONFIRMED'
            tag = '[제안사 확인 필요]'
            required_doc = '수치 근거 확인 및 출처 또는 증빙자료 첨부 필요'
        else:
            classification = 'PROPOSAL_APPROACH'

        counts[classification] += 1
        classified.append({
            'claim_id': f'CLM-{idx:03d}',
            'text': _clean_korean_copy(text),
            'classification': classification,
            'tag': tag,
            'vendor_evidence_category': matched_vendor_cat,
            'required_action': _clean_korean_copy(required_doc),
            'source_id': rfp_source_id or '',
            'evidence_ref': meta.get('evidence_ref', ''),
        })

    return {
        'schema': 'apex-proposal-claim-classification-v1',
        'total_claims': len(classified),
        'counts': {cls: counts[cls] for cls in CLAIM_CLASSES},
        'vendor_evidence_required_count': counts['VENDOR_EVIDENCE_REQUIRED'],
        'has_unverified_vendor_facts': counts['VENDOR_EVIDENCE_REQUIRED'] > 0,
        'claims': classified,
    }


def build_proposal_strategy(
    rfp_analysis: dict[str, Any],
    eval_analysis: dict[str, Any],
    kb_summary: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Engine 5: Build Win Themes, client CSFs, feasibility proofs, and KB-verified vs proposed capability split."""
    if not isinstance(rfp_analysis, dict) or not isinstance(eval_analysis, dict):
        raise ValueError('rfp_analysis and eval_analysis dicts are required')

    overview = rfp_analysis.get('project_overview', {})
    as_is = rfp_analysis.get('as_is_status', {})
    reqs = rfp_analysis.get('requirements', [])
    tech = rfp_analysis.get('technical_conditions', {})
    criteria = eval_analysis.get('criteria', [])

    # Extract verified KB capabilities strictly from provided kb_summary (zero fabrication)
    verified_kb: list[dict[str, Any]] = []
    if isinstance(kb_summary, dict):
        for cap in kb_summary.get('verified_capabilities', []):
            if isinstance(cap, dict) and cap.get('verified', True):
                verified_kb.append({
                    'id': cap.get('id', f'KB-{len(verified_kb) + 1:03d}'),
                    'title': _clean_korean_copy(str(cap.get('title', cap.get('name', '')))),
                    'evidence_ref': str(cap.get('evidence_ref', '')),
                    'verified': True,
                })
            elif isinstance(cap, str) and cap.strip():
                verified_kb.append({
                    'id': f'KB-{len(verified_kb) + 1:03d}',
                    'title': _clean_korean_copy(cap.strip()),
                    'evidence_ref': 'kb_summary',
                    'verified': True,
                })

    # Build Client CSFs from As-Is pain points + technical/contract constraints
    client_csfs: list[dict[str, Any]] = []
    for idx, pain in enumerate(as_is.get('pain_points', [])[:4], 1):
        client_csfs.append({
            'csf_id': f'CSF-{idx:03d}',
            'focus': _clean_korean_copy(pain),
            'driver': '현행 문제점 해소',
            'target_outcome': '정량 지표 기반 운영 병목 및 장애 위험 제거',
        })
    if tech.get('security'):
        client_csfs.append({
            'csf_id': f'CSF-{len(client_csfs) + 1:03d}',
            'focus': '전 구간 보안 통제 및 관련 법령 준수',
            'driver': '보안 필수 조건',
            'target_outcome': '암호화, 접근통제, 취약점 점검 기준 100% 충족',
        })
    if tech.get('performance'):
        client_csfs.append({
            'csf_id': f'CSF-{len(client_csfs) + 1:03d}',
            'focus': '목표 성능 및 연속성(RTO/RPO/SLA) 보장',
            'driver': '성능 및 가용성 조건',
            'target_outcome': 'BMT 및 모의훈련을 통한 목표 수치 실증 완료',
        })
    if not client_csfs:
        client_csfs.append({
            'csf_id': 'CSF-001',
            'focus': _clean_korean_copy(overview.get('purpose') or '사업 목적 달성 및 무결점 이행'),
            'driver': '사업 핵심 목표',
            'target_outcome': 'RFP 전 요구사항 및 세부조건 100% 추적 완료',
        })

    # Build Win Themes anchored to evaluation criteria (sorted by real weight if verified)
    def _sort_key(c: dict[str, Any]) -> tuple[int, float]:
        w = c.get('weight')
        return (1, float(w)) if isinstance(w, (int, float)) else (0, 0.0)

    ordered_criteria = sorted(criteria, key=_sort_key, reverse=True)
    win_themes: list[dict[str, Any]] = []
    for idx, c in enumerate(ordered_criteria[:4], 1):
        linked = c.get('linked_req_ids') or [r['req_id'] for r in reqs[:3]]
        kb_match = verified_kb[idx - 1]['title'] if idx - 1 < len(verified_kb) else None
        win_themes.append({
            'theme_id': f'WT-{idx:03d}',
            'title': _clean_korean_copy(f'{c["name"]} 중심의 검증 가능한 목표 이행 체계'),
            'client_value': _clean_korean_copy(f'평가항목 {c["name"]}의 핵심 심사 질문에 대한 단계별 실행 근거 및 검증 기준 확보'),
            'target_criteria_ids': [c['id']],
            'supporting_req_ids': linked,
            'verified_kb_proof': kb_match if kb_match else '[제안사 확인 필요] KB 내 검증된 유사 실적 또는 보유 역량 증빙 연결 필요',
            'proposed_approach': _clean_korean_copy(c.get('response_plan', '')),
        })
    if not win_themes:
        win_themes.append({
            'theme_id': 'WT-001',
            'title': _clean_korean_copy('요구사항 100% 추적 기반의 안정적 사업 완수'),
            'client_value': '발주처 과업 범위와 세부조건의 누락 없는 구현 및 검수 통과',
            'target_criteria_ids': [],
            'supporting_req_ids': [r['req_id'] for r in reqs[:5]],
            'verified_kb_proof': verified_kb[0]['title'] if verified_kb else '[제안사 확인 필요] KB 내 검증된 유사 실적 증빙 필요',
            'proposed_approach': '세부조건 단위 설계, 산출물, 검증 기준의 일관된 추적 관리 수행',
        })

    # Technical feasibility proofs
    feasibility_proofs: list[dict[str, Any]] = []
    for domain_key, label in (
        ('architecture', '목표 아키텍처 실현성'),
        ('performance', '성능 및 가용성 입증'),
        ('security', '보안 통제 준수성'),
        ('standards', '표준 및 호환성 검증'),
    ):
        items = tech.get(domain_key, [])
        if items:
            feasibility_proofs.append({
                'domain': domain_key,
                'title': label,
                'rfp_conditions': [_clean_korean_copy(x) for x in items[:3]],
                'proof_mechanism': _clean_korean_copy(f'{label} 검증을 위한 사전 PoC, 단계별 테스트 시나리오, 감리 및 인수시험 절차 수립'),
                'status': 'PROPOSED_VERIFICATION_PLAN',
            })

    vendor_gaps: list[str] = []
    if not verified_kb:
        vendor_gaps.extend([
            '[제안사 확인 필요] 유사 사업 수행실적 및 실적증명서 등록 필요',
            '[제안사 확인 필요] 핵심 투입인력(PM/PL) 경력 및 자격 증빙 확인 필요',
            '[제안사 확인 필요] 보유 인증 및 솔루션 적용 가능 여부 확인 필요',
        ])

    return {
        'schema': 'apex-proposal-strategy-v1',
        'project_name': _clean_korean_copy(overview.get('project_name') or rfp_analysis.get('source_name', '')),
        'win_themes': win_themes,
        'client_csfs': client_csfs,
        'technical_feasibility_proofs': feasibility_proofs,
        'capability_separation': {
            'verified_kb_capabilities': verified_kb,
            'proposed_approaches': [wt['proposed_approach'] for wt in win_themes if wt.get('proposed_approach')],
            'unverified_competitive_advantages_blocked': True,
            'vendor_verification_gaps': vendor_gaps,
        },
        'evaluation_weight_verified': bool(eval_analysis.get('source_verified', False)),
    }
