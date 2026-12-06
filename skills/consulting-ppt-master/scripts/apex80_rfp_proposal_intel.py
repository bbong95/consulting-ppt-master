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
import apex88_source_forensics as _a88

__all__ = [
    'BLUEPRINT_SECTIONS',
    'CLAIM_CLASSES',
    'VENDOR_EVIDENCE_CATEGORIES',
    'analyze_rfp_full',
    'analyze_rfp_bundle',
    'generate_prebid_inquiry_sheet',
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

_SUPPORTED_EXTENSIONS = frozenset({'.pdf', '.hwp', '.hwpx', '.docx', '.xlsx', '.xlsm', '.md', '.txt', '.csv', '.json'})
_KNOWN_REQ_PREFIXES: tuple[str, ...] = (
    'CNR', 'ACR', 'PSR', 'FNR', 'SFR', 'PER', 'SER', 'DAR', 'PMR', 'QUR',
    'COR', 'INR', 'IFR', 'TER', 'MAR', 'OPR', 'AUR', 'CLR', 'ECR', 'MHR',
    'STR', 'REQ',
)
_REQ_ID_RE = re.compile(
    r'\b((?:' + '|'.join(_KNOWN_REQ_PREFIXES) + r')-[A-Z0-9-]+)\b'
)
_GENERIC_REQ_ID_RE = re.compile(r'\b([A-Z]{2,5})-(\d{1,4})\b')
_REQ_ID_RANGE_RE = re.compile(
    r'\b([A-Z]{2,5})-(\d{1,4})\s*(?:~|～|\.{2,3}|-|–|—)\s*(?:([A-Z]{2,5})-)?(\d{1,4})\b'
)
_NON_REQ_PREFIXES = frozenset({
    'ISO', 'IEC', 'RFC', 'IEEE', 'ANSI', 'NIST', 'KISA', 'UTF', 'SHA', 'AES',
    'TLS', 'HTTP', 'HTTPS', 'SQL', 'CSV', 'XML', 'PDF', 'HWP', 'PPT', 'DOC',
    'XLS', 'JSON', 'HTML', 'API', 'URL', 'URI', 'DNS', 'TCP', 'UDP', 'VPN',
    'SSL', 'SSH', 'SLA', 'RTO', 'RPO', 'KPI', 'ROI', 'TCO', 'BMT', 'POC',
    'RFP', 'WBS', 'SOW', 'CPM', 'PERT', 'EVA', 'EVM', 'RAID', 'SRC', 'SUB',
    'EVAL', 'CLM', 'CSF', 'INQ', 'KB', 'GS', 'CSAP', 'ISMS', 'OWASP', 'COVID',
    'CPU', 'GPU', 'RAM', 'SSD', 'HDD', 'LAN', 'WAN', 'VLAN', 'IP', 'OS',
    'DB', 'VM', 'UI', 'UX', 'CI', 'CD', 'DR', 'HA', 'IT', 'SW', 'HW', 'NW',
    'QA', 'PM', 'PL', 'CM',
})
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
_OPTIONAL_RE = re.compile(
    r'(선택\s*(?:사항|항목|제안|적용)?|권장\s*(?:사항|함)?|검토할\s*수\s*있다|고려할\s*수\s*있다|\boptional\b|\bmay\b|\brecommended\b)',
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
                            'cells': [re.sub(r'\s+', ' ', c).strip() for c in row],
                            'table_locator': t_loc,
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
                                'cells': [re.sub(r'\s+', ' ', c).strip() for c in row],
                                'table_locator': t_loc,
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


def _norm_header_row(row: list[str]) -> tuple[str, ...]:
    return tuple(re.sub(r'\s+', ' ', str(c or '')).strip() for c in row)


def _extract_docx_table_rows(tbl: Any) -> tuple[list[list[str]], list[str]]:
    """Extract normalized table rows and merged-cell-deduplicated joined row lines."""
    raw_rows: list[list[str]] = []
    joined_lines: list[str] = []
    for row in tbl.rows:
        cells_text: list[str] = []
        unique_cells: list[str] = []
        seen_tc: set[int] = set()
        for cell in row.cells:
            txt = re.sub(r'\s+', ' ', cell.text or '').strip()
            cells_text.append(txt)
            tc_id = id(cell._tc)
            if tc_id not in seen_tc:
                seen_tc.add(tc_id)
                if txt:
                    unique_cells.append(txt)
        if any(cells_text):
            raw_rows.append(cells_text)
            joined_lines.append(' | '.join(unique_cells))
        else:
            joined_lines.append('')
    return raw_rows, joined_lines


def _extract_from_file_ex(path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    ext = path.suffix.lower()
    if ext not in _SUPPORTED_EXTENSIONS:
        raise ValueError(f'unsupported RFP file extension: {ext}')
    label = path.name
    meta: dict[str, Any] = {'scanned_pages': [], 'ocr_required': False, 'warnings': []}

    if ext in ('.txt', '.md', '.csv'):
        lines = path.read_text(encoding='utf-8-sig').splitlines()
        units, tables = _parse_lines_to_units(lines, label)
        return units, tables, meta

    if ext == '.json':
        data = json.loads(path.read_text(encoding='utf-8-sig'))
        if isinstance(data, dict) and 'units' in data:
            units, tables = _extract_from_inventory(data, label)
            return units, tables, meta
        raise ValueError('JSON RFP input must be an inventory dict with units')

    if ext == '.pdf':
        import fitz

        units: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        scanned_pages: list[int] = []
        current_section = '본문'
        active_merged_table: dict[str, Any] | None = None
        active_merged_end_page: int = -1
        with fitz.open(path) as doc:
            if doc.needs_pass:
                raise ValueError('protected PDF requires authorized extraction')
            total_pages = len(doc)
            for page_no, page in enumerate(doc, 1):
                raw_text = page.get_text('text') or ''
                stripped_page_text = raw_text.strip()
                non_trivial = re.sub(r'[\s\d\-–—./()page페이지]+', '', stripped_page_text, flags=re.I)
                has_images = bool(page.get_images(full=True) or page.get_image_info(hashes=False, xrefs=False))
                if has_images and len(non_trivial) < 5:
                    scanned_pages.append(page_no)

                drawings = page.get_drawings()
                page_tables = page.find_tables(paths=drawings).tables if (drawings and hasattr(page, 'find_tables')) else []
                table_bboxes = [fitz.Rect(t.bbox) for t in page_tables]

                if table_bboxes:
                    line_strings: list[str] = []
                    for blk in page.get_text('dict').get('blocks', []):
                        if blk.get('type', 0) != 0:
                            continue
                        for line in blk.get('lines', []):
                            lb = line.get('bbox', (0, 0, 0, 0))
                            cx = (lb[0] + lb[2]) / 2.0
                            cy = (lb[1] + lb[3]) / 2.0
                            if any(tb.x0 - 2.0 <= cx <= tb.x1 + 2.0 and tb.y0 - 2.0 <= cy <= tb.y1 + 2.0 for tb in table_bboxes):
                                continue
                            txt = ''.join(sp.get('text', '') for sp in line.get('spans', []))
                            if txt.strip():
                                line_strings.append(txt)
                else:
                    line_strings = raw_text.splitlines()

                for line_idx, raw_line in enumerate(line_strings, 1):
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
                if page_tables:
                    for t_idx, tbl in enumerate(page_tables, 1):
                        cells = tbl.extract()
                        clean_rows = [['' if c is None else str(c).strip() for c in r] for r in cells]
                        if not clean_rows:
                            continue
                        t_loc = f'page:{page_no}:table:{t_idx}'
                        curr_headers = clean_rows[0]
                        curr_data_rows = clean_rows[1:] if len(clean_rows) > 1 else []

                        can_merge = (
                            t_idx == 1
                            and active_merged_table is not None
                            and page_no == active_merged_end_page + 1
                            and len(curr_headers) == len(active_merged_table['headers'])
                            and any(_norm_header_row(curr_headers))
                            and _norm_header_row(curr_headers) == _norm_header_row(active_merged_table['headers'])
                        )
                        if can_merge and active_merged_table is not None:
                            active_merged_table['rows'].extend(curr_data_rows)
                            active_merged_table['raw_rows'].extend(curr_data_rows)
                            active_merged_table['end_page'] = page_no
                            active_merged_table.setdefault('pages', [active_merged_table.get('start_page', page_no - 1)]).append(page_no)
                            active_merged_table.setdefault('merged_from_locators', [active_merged_table['locator']]).append(t_loc)
                            active_merged_table['merged_continuation'] = True
                            active_merged_end_page = page_no
                            target_tbl_loc = active_merged_table['locator']
                            rows_to_emit = list(enumerate(curr_data_rows, 2))
                        else:
                            tbl_rec = {
                                'locator': t_loc,
                                'section': current_section,
                                'headers': curr_headers,
                                'rows': list(curr_data_rows),
                                'raw_rows': list(clean_rows),
                                'start_page': page_no,
                                'end_page': page_no,
                                'pages': [page_no],
                            }
                            tables.append(tbl_rec)
                            active_merged_table = tbl_rec
                            active_merged_end_page = page_no
                            target_tbl_loc = t_loc
                            rows_to_emit = list(enumerate(clean_rows, 1))

                        for r_idx, row in rows_to_emit:
                            joined = ' | '.join(re.sub(r'\s+', ' ', c).strip() for c in row if c and c.strip())
                            if joined:
                                loc = f'{target_tbl_loc}:cont_p{page_no}:row:{r_idx}' if can_merge else f'{t_loc}:row:{r_idx}'
                                units.append({
                                    'source_id': _make_source_id(label, loc, len(units) + 1),
                                    'text': joined,
                                    'cells': [re.sub(r'\s+', ' ', c).strip() for c in row],
                                    'section': current_section,
                                    'location': f'{t_loc}:row:{r_idx}',
                                    'table_locator': target_tbl_loc,
                                    'origin_type': 'table',
                                    'bullet_level': 0,
                                })
                else:
                    active_merged_table = None
                    active_merged_end_page = -1

        ocr_required = bool(scanned_pages) or (total_pages > 0 and len(units) == 0)
        warnings: list[dict[str, Any]] = []
        if ocr_required:
            pages_desc = ', '.join(str(p) for p in scanned_pages) if scanned_pages else '전체 페이지'
            warnings.append({
                'code': 'OCR_REQUIRED',
                'severity': 'HIGH',
                'source_file': label,
                'scanned_pages': list(scanned_pages),
                'message': _clean_korean_copy(
                    f'PDF 파일({label})의 스캔 또는 이미지 전용 페이지({pages_desc})에서 추출된 텍스트가 부족하여 OCR 처리가 필요함'
                ),
            })
        meta = {
            'scanned_pages': scanned_pages,
            'ocr_required': ocr_required,
            'warnings': warnings,
        }
        return units, tables, meta

    if ext == '.docx':
        import docx
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        doc = docx.Document(str(path))
        units = []
        tables = []
        current_section = '본문'
        p_idx = 0
        t_idx = 0

        for child in doc.element.body:
            local_name = child.tag.rsplit('}', 1)[-1]
            if local_name == 'p':
                p_idx += 1
                para = Paragraph(child, doc)
                raw_text = para.text or ''
                stripped = raw_text.strip()
                if not stripped:
                    continue
                style_name = str(para.style.name if para.style else '').strip()
                is_heading_style = bool(
                    re.match(r'^(?:Heading|제목)\s*\d*$', style_name, re.I)
                    or style_name.lower() in ('title', 'subtitle')
                )
                hm = _HEADING_RE.match(stripped)
                if is_heading_style and not _REQ_ID_RE.search(stripped) and not _MANDATORY_RE.search(stripped):
                    current_section = stripped[:80]
                elif hm and not _REQ_ID_RE.search(stripped) and not _MANDATORY_RE.search(stripped):
                    current_section = next((g for g in hm.groups() if g), current_section).strip()
                if _ANNEX_RE.match(stripped):
                    current_section = stripped[:80]

                level, clean_txt = _bullet_depth(raw_text)
                if level == 0 and (
                    (para._p.pPr is not None and para._p.pPr.numPr is not None)
                    or 'bullet' in style_name.lower()
                    or 'list' in style_name.lower()
                ):
                    level = 1
                origin = _detect_origin_type(stripped, current_section)
                loc = f'docx:p:{p_idx}'
                units.append({
                    'source_id': _make_source_id(label, loc, len(units) + 1),
                    'text': clean_txt if level > 0 else stripped,
                    'section': current_section,
                    'location': loc,
                    'origin_type': origin,
                    'bullet_level': level,
                })
            elif local_name == 'tbl':
                t_idx += 1
                tbl = Table(child, doc)
                raw_rows, joined_lines = _extract_docx_table_rows(tbl)
                if not raw_rows:
                    continue
                t_loc = f'docx:table:{t_idx}'
                tables.append({
                    'locator': t_loc,
                    'section': current_section,
                    'headers': raw_rows[0],
                    'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                    'raw_rows': raw_rows,
                })
                raw_row_idx = 0
                for r_idx, joined in enumerate(joined_lines, 1):
                    if joined:
                        row_cells = raw_rows[raw_row_idx] if raw_row_idx < len(raw_rows) else []
                        raw_row_idx += 1
                        loc = f'{t_loc}:row:{r_idx}'
                        units.append({
                            'source_id': _make_source_id(label, loc, len(units) + 1),
                            'text': joined,
                            'cells': list(row_cells),
                            'table_locator': t_loc,
                            'section': current_section,
                            'location': loc,
                            'origin_type': 'table',
                            'bullet_level': 0,
                        })

        seen_hf: set[tuple[str, str]] = set()
        for s_idx, sec in enumerate(doc.sections, 1):
            hf_slots = (
                ('header', sec.header, '머리글'),
                ('first_page_header', sec.first_page_header, '머리글'),
                ('even_page_header', sec.even_page_header, '머리글'),
                ('footer', sec.footer, '바닥글'),
                ('first_page_footer', sec.first_page_footer, '바닥글'),
                ('even_page_footer', sec.even_page_footer, '바닥글'),
            )
            for slot_name, hf_obj, sec_label in hf_slots:
                if hf_obj is None:
                    continue
                container_kind = 'footer' if 'footer' in slot_name else 'header'
                for hp_idx, hp in enumerate(hf_obj.paragraphs, 1):
                    txt = (hp.text or '').strip()
                    if not txt or (slot_name, txt) in seen_hf:
                        continue
                    seen_hf.add((slot_name, txt))
                    loc = f'docx:section:{s_idx}:{slot_name}:p:{hp_idx}'
                    origin = _detect_origin_type(txt, sec_label, container_kind)
                    units.append({
                        'source_id': _make_source_id(label, loc, len(units) + 1),
                        'text': txt,
                        'section': sec_label,
                        'location': loc,
                        'origin_type': origin,
                        'bullet_level': 0,
                    })
                for ht_idx, htbl in enumerate(hf_obj.tables, 1):
                    raw_rows, joined_lines = _extract_docx_table_rows(htbl)
                    if not raw_rows:
                        continue
                    ht_loc = f'docx:section:{s_idx}:{slot_name}:table:{ht_idx}'
                    sig = (slot_name, '\n'.join(joined_lines))
                    if sig in seen_hf:
                        continue
                    seen_hf.add(sig)
                    tables.append({
                        'locator': ht_loc,
                        'section': sec_label,
                        'headers': raw_rows[0],
                        'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                        'raw_rows': raw_rows,
                    })
                    raw_row_idx = 0
                    for r_idx, joined in enumerate(joined_lines, 1):
                        if joined:
                            row_cells = raw_rows[raw_row_idx] if raw_row_idx < len(raw_rows) else []
                            raw_row_idx += 1
                            loc = f'{ht_loc}:row:{r_idx}'
                            units.append({
                                'source_id': _make_source_id(label, loc, len(units) + 1),
                                'text': joined,
                                'cells': list(row_cells),
                                'table_locator': ht_loc,
                                'section': sec_label,
                                'location': loc,
                                'origin_type': 'table',
                                'bullet_level': 0,
                            })
        return units, tables, meta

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
            unit_rec: dict[str, Any] = {
                'source_id': _make_source_id(label, loc, len(units) + 1),
                'text': clean_txt if level > 0 else txt,
                'section': current_section,
                'location': loc,
                'origin_type': origin,
                'bullet_level': level,
            }
            if tbl_loc and details.get('row') is not None and details.get('col') is not None:
                unit_rec['is_table_cell'] = True
                unit_rec['table_locator'] = str(tbl_loc)
            units.append(unit_rec)

        for tbl_loc, tmeta in table_meta.items():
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
                'section': tmeta['section'],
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
                        'cells': [re.sub(r'\s+', ' ', c).strip() for c in row],
                        'table_locator': tbl_loc,
                        'section': tmeta['section'],
                        'location': loc,
                        'origin_type': 'table',
                        'bullet_level': 0,
                    })
        return units, tables, meta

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
                        'cells': [re.sub(r'\s+', ' ', v).strip() for v in vals],
                        'table_locator': f'{ws.title}!table',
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
        return units, tables, meta

    raise ValueError(f'unhandled extension: {ext}')


def _extract_from_file(path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    units, tables, _ = _extract_from_file_ex(path)
    return units, tables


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
        unit_rec: dict[str, Any] = {
            'source_id': str(u.get('id') or u.get('source_id') or _make_source_id(label, loc, idx)),
            'text': clean_txt if level > 0 else txt,
            'section': str(u.get('section') or current_section),
            'location': loc,
            'origin_type': origin,
            'bullet_level': level,
        }
        if isinstance(u.get('cells'), list):
            unit_rec['cells'] = list(u['cells'])
        if u.get('table_locator'):
            unit_rec['table_locator'] = u['table_locator']
        if u.get('is_table_cell') is not None:
            unit_rec['is_table_cell'] = bool(u['is_table_cell'])
        units.append(unit_rec)
    return units, list(inv.get('tables', []))


def _coerce_rfp_source_ex(
    source: str | Path | list[Any] | dict[str, Any],
    source_name: str | None,
) -> tuple[str, list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    empty_meta: dict[str, Any] = {'scanned_pages': [], 'ocr_required': False, 'warnings': []}
    if isinstance(source, Path):
        if not source.is_file():
            raise FileNotFoundError(f'RFP file not found: {source}')
        units, tables, meta = _extract_from_file_ex(source)
        return source_name or source.name, units, tables, meta

    if isinstance(source, str):
        stripped = source.strip()
        if not stripped:
            raise ValueError('RFP source text cannot be empty')
        if '\n' not in source and len(source) <= 260:
            candidate = Path(stripped)
            if candidate.is_file():
                units, tables, meta = _extract_from_file_ex(candidate)
                return source_name or candidate.name, units, tables, meta
            if candidate.suffix.lower() in _SUPPORTED_EXTENSIONS and ('/' in stripped or '\\' in stripped or len(stripped.split()) == 1):
                raise FileNotFoundError(f'RFP file not found: {candidate}')
        lines = source.splitlines()
        label = source_name or 'inline-rfp-text'
        units, tables = _parse_lines_to_units(lines, label)
        return label, units, tables, empty_meta

    if isinstance(source, list):
        if not source:
            raise ValueError('RFP source list cannot be empty')
        label = source_name or 'inline-rfp-lines'
        if all(isinstance(x, dict) for x in source):
            units, tables = _extract_from_inventory({'units': source}, label)
            return label, units, tables, empty_meta
        lines = [str(x) for x in source]
        units, tables = _parse_lines_to_units(lines, label)
        return label, units, tables, empty_meta

    if isinstance(source, dict):
        if source.get('schema') in ('apex-rfp-full-analysis-v1', 'apex-rfp-bundle-analysis-v1'):
            meta = {
                'scanned_pages': list(source.get('scanned_pages', [])),
                'ocr_required': bool(source.get('ocr_required', False)),
                'warnings': list(source.get('warnings', [])),
            }
            return str(source.get('source_name', source_name or 'rfp')), list(source.get('units', [])), list(source.get('tables', [])), meta
        if 'units' in source:
            label = source_name or 'rfp-inventory'
            units, tables = _extract_from_inventory(source, label)
            return label, units, tables, empty_meta
        raise ValueError('RFP dict source must contain units or be a full RFP analysis')

    raise TypeError('source must be Path, str, list, or inventory dict')


def _coerce_rfp_source(source: str | Path | list[Any] | dict[str, Any], source_name: str | None) -> tuple[str, list[dict[str, Any]], list[dict[str, Any]]]:
    label, units, tables, _ = _coerce_rfp_source_ex(source, source_name)
    return label, units, tables


def _spaced_label_pattern(label: str) -> str:
    compact = re.sub(r'\s+', '', label)
    return r'\s*'.join(re.escape(ch) for ch in compact)


def _extract_field_value(text: str, prefixes: tuple[str, ...]) -> str | None:
    for p in prefixes:
        p_pat = _spaced_label_pattern(p)
        m = re.search(rf'(?:^|\s|\|){p_pat}\s*[:：]\s*([^|]+)', text)
        if m:
            val = m.group(1).strip()
            if val:
                return val
        m_tbl = re.search(rf'(?:^|\|)\s*{p_pat}\s*\|\s*([^|]+)', text)
        if m_tbl:
            val = m_tbl.group(1).strip()
            if val:
                return val
    return None


def _matches_bare_field_label(text: str, prefixes: tuple[str, ...]) -> bool:
    for p in prefixes:
        p_pat = _spaced_label_pattern(p)
        if re.match(rf'^\s*(?:\|\s*)?{p_pat}\s*[:：|]?\s*$', text):
            return True
    return False


_ANY_OVERVIEW_FIELD_RE = re.compile(
    r'^(?:사\s*업\s*명|프\s*로\s*젝\s*트\s*명|과\s*제\s*명|용\s*역\s*명|'
    r'사\s*업\s*목\s*적|추\s*진\s*목\s*적|추\s*진\s*배\s*경|사\s*업\s*배\s*경|배\s*경\s*및\s*목\s*적|목\s*적|'
    r'사\s*업\s*기\s*간|수\s*행\s*기\s*간|계\s*약\s*기\s*간|구\s*축\s*기\s*간|'
    r'사\s*업\s*예\s*산|추\s*정\s*가\s*격|배\s*정\s*예\s*산|총\s*사\s*업\s*비|예\s*산|'
    r'사\s*업\s*범\s*위|과\s*업\s*범\s*위|주\s*요\s*범\s*위|범\s*위|'
    r'발\s*주\s*기\s*관|수\s*요\s*기\s*관|담\s*당\s*자|제\s*출\s*기\s*한|제\s*안\s*서\s*목\s*차)\s*(?:[:：]|$)'
)


def _extract_project_overview(units: list[dict[str, Any]]) -> dict[str, Any]:
    overview: dict[str, Any] = {
        'project_name': '',
        'purpose': '',
        'background': '',
        'period': '',
        'budget': '',
        'scope': [],
        'source_ids': [],
    }
    name_prefixes = ('사업명', '프로젝트명', '과제명', '용역명')
    purpose_prefixes = ('사업목적', '추진목적', '배경 및 목적', '추진배경', '사업배경', '목적')
    active_field: str | None = None
    active_section: str = ''
    active_table_loc: str = ''

    for u in units:
        t = re.sub(r'\s+', ' ', str(u.get('text', ''))).strip()
        if not t:
            continue
        sid = u['source_id']
        sec = str(u.get('section', ''))
        cells = u.get('cells')
        t_loc = str(u.get('table_locator') or _table_prefix_for_location(str(u.get('location', ''))))
        is_heading_line = bool(_HEADING_RE.match(t) and not _REQ_ID_RE.search(t))
        is_req_line = bool(_REQ_ID_RE.search(t))
        matched = False

        # Detect field start
        v_name = _extract_field_value(t, name_prefixes)
        v_purpose = _extract_field_value(t, ('사업목적', '추진목적', '배경 및 목적', '목적'))
        v_bg = _extract_field_value(t, ('추진배경', '사업배경'))
        v_period = _extract_field_value(t, ('사업기간', '수행기간', '계약기간', '구축기간'))
        v_budget = _extract_field_value(t, ('사업예산', '추정가격', '배정예산', '총사업비', '예산'))
        v_scope = _extract_field_value(t, ('사업범위', '과업범위', '주요범위', '범위'))

        started_new_field = False
        if not overview['project_name'] and (v_name or _matches_bare_field_label(t, name_prefixes)):
            if v_name:
                overview['project_name'] = v_name
            active_field = 'project_name'
            active_section = sec
            active_table_loc = t_loc
            started_new_field = True
            matched = True
        elif not overview['purpose'] and (v_purpose or _matches_bare_field_label(t, ('사업목적', '추진목적', '배경 및 목적', '목적'))):
            if v_purpose:
                overview['purpose'] = v_purpose
            active_field = 'purpose'
            active_section = sec
            active_table_loc = t_loc
            started_new_field = True
            matched = True
        elif v_bg or _matches_bare_field_label(t, ('추진배경', '사업배경')):
            if v_bg and v_bg not in overview['background']:
                overview['background'] = f'{overview["background"]} {v_bg}'.strip() if overview['background'] else v_bg
            if v_bg and not overview['purpose']:
                overview['purpose'] = v_bg
            elif v_bg and v_bg not in overview['purpose']:
                overview['purpose'] = f'{overview["purpose"]} {v_bg}'.strip()
            active_field = 'purpose'
            active_section = sec
            active_table_loc = t_loc
            started_new_field = True
            matched = True
        elif not overview['period'] and v_period:
            overview['period'] = v_period
            active_field = None
            started_new_field = True
            matched = True
        elif not overview['budget'] and v_budget:
            overview['budget'] = v_budget
            active_field = None
            started_new_field = True
            matched = True
        elif v_scope:
            overview['scope'].append(v_scope)
            active_field = None
            started_new_field = True
            matched = True

        # Purpose / background section heading without explicit colon label
        if not started_new_field and is_heading_line and any(k in t for k in ('사업목적', '추진배경', '추진목적', '배경 및 목적', '사업 배경')):
            active_field = 'purpose'
            active_section = next((g for g in _HEADING_RE.match(t).groups() if g), sec).strip()
            active_table_loc = ''
            started_new_field = True

        # Multi-line continuation for project_name and purpose
        if not started_new_field and active_field in ('project_name', 'purpose'):
            is_other_field = bool(_ANY_OVERVIEW_FIELD_RE.match(t))
            same_tbl_cont = (
                bool(active_table_loc)
                and t_loc == active_table_loc
                and isinstance(cells, list)
                and len(cells) >= 2
                and not cells[0].strip()
                and any(c.strip() for c in cells[1:])
            )
            same_sec_para = (
                not active_table_loc
                and u.get('origin_type') != 'table'
                and sec == active_section
                and not is_heading_line
                and not is_req_line
                and not is_other_field
                and not re.match(r'^[가-힣A-Za-z0-9\s]{1,18}[:：]', t)
            )
            if same_tbl_cont or same_sec_para:
                cont_text = ' '.join(c.strip() for c in cells[1:] if c.strip()) if same_tbl_cont else t
                if active_field == 'project_name':
                    if overview['project_name'] and not overview['project_name'].endswith(('사업', '용역', '과제')) or same_tbl_cont or not overview['project_name']:
                        overview['project_name'] = f'{overview["project_name"]} {cont_text}'.strip()
                        matched = True
                    else:
                        active_field = None
                elif active_field == 'purpose':
                    if cont_text not in overview['purpose']:
                        overview['purpose'] = f'{overview["purpose"]} {cont_text}'.strip()
                        matched = True
                    if any(k in active_section for k in ('배경',)) and cont_text not in overview['background']:
                        overview['background'] = f'{overview["background"]} {cont_text}'.strip()
            else:
                if is_other_field or is_heading_line or is_req_line or sec != active_section or (t_loc and t_loc != active_table_loc):
                    active_field = None

        if not started_new_field and not matched and any(k in sec for k in ('사업개요', '개요', '사업범위', '과업')) and len(t) > 6:
            if any(k in t for k in ('구축', '고도화', '전환', '이관', '연계', '개발', '수립')) and t != overview['project_name']:
                overview['scope'].append(t)
                matched = True

        # Also capture purpose from '목적' / '배경' section prose if purpose is still empty
        if not overview['purpose'] and not is_heading_line and any(k in sec for k in ('사업목적', '추진배경', '추진목적', '배경 및 목적')) and len(t) > 6:
            overview['purpose'] = t
            active_field = 'purpose'
            active_section = sec
            active_table_loc = ''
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


def _unit_table_key(u: dict[str, Any]) -> str:
    t_prefix = str(u.get('table_locator') or _table_prefix_for_location(str(u.get('location', ''))))
    if u.get('source_file') and t_prefix:
        return f'{u["source_file"]}::{t_prefix}'
    return t_prefix


def _unit_cells(u: dict[str, Any]) -> list[str]:
    cells = u.get('cells')
    if isinstance(cells, list) and cells:
        return [re.sub(r'\s+', ' ', str(c or '')).strip() for c in cells]
    t = str(u.get('text', '')).strip()
    return [p.strip() for p in t.split('|')] if '|' in t else [t]


def _discover_dynamic_req_prefixes(units: list[dict[str, Any]], tables: list[dict[str, Any]] | None = None) -> tuple[str, ...]:
    """Discover additional [A-Z]{2,5}-NNN requirement prefixes from requirement summary/detail tables."""
    discovered: set[str] = set()
    req_table_keys: set[str] = set()

    for tbl in tables or []:
        headers = [re.sub(r'\s+', '', str(h or '')) for h in tbl.get('headers', [])]
        sec = str(tbl.get('section', ''))
        is_eval = _parse_eval_table_header(list(tbl.get('headers', [])), in_eval_sec=False) is not None
        if is_eval:
            continue
        has_req_hdr = any('요구사항' in h for h in headers) or (
            '요구사항' in sec and any(h in ('ID', '코드', '번호', '식별자', '구분') or 'ID' in h for h in headers)
        )
        if has_req_hdr or '요구사항' in sec:
            t_loc = str(tbl.get('locator', ''))
            if tbl.get('source_file') and t_loc:
                req_table_keys.add(f'{tbl["source_file"]}::{t_loc}')
            elif t_loc:
                req_table_keys.add(t_loc)
            for row in tbl.get('raw_rows', []):
                for cell in row:
                    for m in _GENERIC_REQ_ID_RE.finditer(str(cell or '')):
                        pref = m.group(1)
                        if pref not in _KNOWN_REQ_PREFIXES and pref not in _NON_REQ_PREFIXES:
                            discovered.add(pref)

    # Also scan table units whose header or section marks them as requirement tables
    table_units_by_key: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for u in units:
        if u.get('is_table_cell'):
            continue
        t_key = _unit_table_key(u)
        if t_key and (u.get('origin_type') == 'table' or '|' in str(u.get('text', ''))):
            table_units_by_key[t_key].append(u)

    for t_key, t_units in table_units_by_key.items():
        first_cells = _unit_cells(t_units[0])
        sec = str(t_units[0].get('section', ''))
        if _parse_eval_table_header(first_cells, in_eval_sec=False) is not None:
            continue
        hdr_compact = [re.sub(r'\s+', '', c) for c in first_cells]
        if t_key in req_table_keys or any('요구사항' in c for c in hdr_compact) or (
            '요구사항' in sec and any(c in ('ID', '코드', '번호', '식별자', '구분') or 'ID' in c for c in hdr_compact)
        ):
            for tu in t_units:
                for m in _GENERIC_REQ_ID_RE.finditer(str(tu.get('text', ''))):
                    pref = m.group(1)
                    if pref not in _KNOWN_REQ_PREFIXES and pref not in _NON_REQ_PREFIXES:
                        discovered.add(pref)

    return tuple(sorted(discovered))


def _compile_req_id_re(dynamic_prefixes: tuple[str, ...]) -> re.Pattern[str]:
    if not dynamic_prefixes:
        return _REQ_ID_RE
    all_prefixes = _KNOWN_REQ_PREFIXES + dynamic_prefixes
    return re.compile(r'\b((?:' + '|'.join(re.escape(p) for p in all_prefixes) + r')-[A-Z0-9-]+)\b')


def _expand_req_ids_from_text(text: str, req_id_re: re.Pattern[str]) -> tuple[list[str], bool]:
    """Extract requirement IDs from text, expanding range expressions like CNR-001 ~ CNR-007."""
    found: list[str] = []
    seen: set[str] = set()
    had_range = False

    def _add(rid: str) -> None:
        if rid not in seen:
            seen.add(rid)
            found.append(rid)

    for rm in _REQ_ID_RANGE_RE.finditer(text):
        p1, s_str, p2, e_str = rm.group(1), rm.group(2), rm.group(3), rm.group(4)
        if (p2 is None or p2 == p1) and p1 not in _NON_REQ_PREFIXES:
            s_num, e_num = int(s_str), int(e_str)
            if s_num <= e_num and (e_num - s_num) <= 200:
                width = len(s_str)
                had_range = True
                for num in range(s_num, e_num + 1):
                    _add(f'{p1}-{num:0{width}d}')

    for m in req_id_re.finditer(text):
        _add(m.group(1))

    return found, had_range


def _infer_req_mandatory(
    text: str,
    *,
    cells: list[str] | None = None,
    mandatory_col: int | None = None,
    name: str = '',
) -> tuple[bool, bool]:
    """Return (is_mandatory, locked_by_column_or_explicit_tag)."""
    if cells and mandatory_col is not None and mandatory_col < len(cells):
        col_val = re.sub(r'\s+', '', cells[mandatory_col]).lower()
        if col_val in ('선택', '권장', '옵션', 'n', 'no', 'optional', 'o', '선택사항'):
            return False, True
        if col_val in ('필수', '의무', 'y', 'yes', 'required', 'mandatory', 'm', '필수사항'):
            return True, True

    if cells:
        for c in cells:
            cv = re.sub(r'\s+', '', c).lower()
            if cv in ('선택', '권장', 'optional', '선택사항'):
                return False, True
            if cv in ('필수', 'mandatory', 'required', '필수사항'):
                return True, True

    # Explicit optional tag on name/prefix without mandatory verb overrides
    if re.search(r'(?:\[|\()\s*(?:선택|권장|optional)\s*(?:\]|\))', f'{name} {text}', re.I) and not _MANDATORY_RE.search(text):
        return False, True

    if _MANDATORY_RE.search(text):
        return True, False
    if _OPTIONAL_RE.search(text):
        return False, False
    return False, False


def _classify_req_tables(
    units: list[dict[str, Any]],
    req_id_re: re.Pattern[str],
) -> tuple[dict[str, str], dict[str, dict[str, int | None]]]:
    """Classify tables into 'eval', 'req_summary', 'req_detail', or 'other' and return column maps."""
    table_units: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for u in units:
        if u.get('is_table_cell'):
            continue
        t_key = _unit_table_key(u)
        if t_key and (u.get('origin_type') == 'table' or '|' in str(u.get('text', ''))):
            table_units[t_key].append(u)

    table_kinds: dict[str, str] = {}
    table_cols: dict[str, dict[str, int | None]] = {}
    candidate_info: list[tuple[str, list[str], str, bool, bool, bool, bool]] = []

    for t_key, t_units in table_units.items():
        first_cells = _unit_cells(t_units[0])
        sec = str(t_units[0].get('section', ''))
        in_eval_sec = _is_eval_section(sec)
        if _parse_eval_table_header(first_cells, in_eval_sec=in_eval_sec) is not None:
            table_kinds[t_key] = 'eval'
            continue

        hdr_compact = [re.sub(r'\s+', '', c) for c in first_cells]
        has_req_hdr = any(
            any(k in h for k in ('요구사항ID', '요구사항번호', '요구사항코드', '요구사항명', '요구사항구분', '요구사항목록', '요구사항요약', '요구사항총괄', '요구사항정의', '세부요구사항'))
            for h in hdr_compact
        )
        all_texts = [str(tu.get('text', '')) for tu in t_units]
        has_req_ids = any(bool(req_id_re.search(tx)) for tx in all_texts)
        has_range = any(bool(_REQ_ID_RANGE_RE.search(tx)) for tx in all_texts)
        if not (has_req_hdr or has_req_ids or has_range):
            table_kinds[t_key] = 'other'
            continue

        # Detect column roles if header row doesn't itself contain a req_id
        hdr_has_req_id = any(bool(req_id_re.search(c)) for c in first_cells)
        id_col: int | None = None
        name_col: int | None = None
        detail_col: int | None = None
        mandatory_col: int | None = None
        has_count_col = False

        if not hdr_has_req_id:
            for idx, h in enumerate(hdr_compact):
                if any(k in h for k in ('요구사항ID', '요구사항번호', '요구사항코드', '고유번호', '식별자')) or h in ('ID', '코드', '번호'):
                    if id_col is None:
                        id_col = idx
                elif any(k in h for k in ('요구사항명', '명칭', '항목명')):
                    if name_col is None:
                        name_col = idx
                elif any(k in h for k in ('세부내용', '상세내용', '요구사항정의', '정의', '세부요구사항', '요구사항내용', '상세설명', '설명', '세부조건')) or h == '내용':
                    if detail_col is None:
                        detail_col = idx
                elif any(k in h for k in ('필수여부', '필수선택', '필수/선택', '요구수준', '중요도', 'mandatory', 'required')):
                    mandatory_col = idx
                elif any(k in h for k in ('수량', '건수', '개수', '요구사항수', '항목수', 'ID범위', '번호범위')):
                    has_count_col = True

        table_cols[t_key] = {
            'id_col': id_col,
            'name_col': name_col,
            'detail_col': detail_col,
            'mandatory_col': mandatory_col,
            'hdr_has_req_id': 1 if hdr_has_req_id else 0,
        }

        is_vertical_card = hdr_has_req_id and any(
            re.sub(r'\s+', '', _unit_cells(tu)[0]) in ('요구사항명', '요구사항명칭', '요구사항정의', '정의', '세부내용', '세부요구사항', '내용')
            for tu in t_units[1:]
        )
        is_summary_sec = any(k in sec for k in ('요구사항 목록', '요구사항 요약', '요구사항 총괄', '요구사항 현황', '요구사항 구성', '요구사항 체계', '요구사항 분류', '요구사항 개요', '총괄표', '요약표')) and '상세' not in sec
        has_detail_col = detail_col is not None or is_vertical_card
        candidate_info.append((t_key, first_cells, sec, has_detail_col, is_summary_sec, has_count_col, has_range))

    # Check whether any detail reqs exist outside summary candidates
    has_explicit_detail_elsewhere = any(c[3] for c in candidate_info) or any(
        (not u.get('is_table_cell') and u.get('origin_type') != 'table' and bool(req_id_re.search(str(u.get('text', '')))))
        for u in units
    )

    for t_key, _first_cells, _sec, has_detail_col, is_summary_sec, has_count_col, has_range in candidate_info:
        if has_range or has_count_col or (is_summary_sec and not has_detail_col):
            table_kinds[t_key] = 'req_summary'
        elif not has_detail_col and has_explicit_detail_elsewhere and not table_cols[t_key]['hdr_has_req_id']:
            table_kinds[t_key] = 'req_summary'
        else:
            table_kinds[t_key] = 'req_detail'

    return table_kinds, table_cols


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


def _extract_requirements_with_reconciliation(
    units: list[dict[str, Any]],
    tables: list[dict[str, Any]] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    dynamic_prefixes = _discover_dynamic_req_prefixes(units, tables)
    req_id_re = _compile_req_id_re(dynamic_prefixes)

    # P0-01: Vertical-card requirement tables & count-summary table reconciliation
    vertical_cards = _a88.extract_vertical_card_requirements(units, req_id_re)
    if vertical_cards:
        sum_info = _a88.extract_summary_count_table(units)
        recon = _a88.reconcile_requirement_inventory(sum_info, vertical_cards)
        mismatches = recon.get('category_mismatches', [])
        missing_labels = [
            f"{m.get('category', 'MISMATCH')}({m.get('expected')}!={m.get('actual')})"
            for m in mismatches
            if isinstance(m, dict)
        ]
        reconciliation = {
            'has_summary_table': recon['has_summary_table'],
            'reconciliation_status': recon['reconciliation_status'],
            'summary_table_req_ids': [],
            'detail_req_ids': [c['req_id'] for c in vertical_cards],
            'summary_count': recon['summary_count'],
            'detail_count': recon['detail_count'],
            'summary_category_counts': recon.get('summary_category_counts', {}),
            'detail_category_counts': recon.get('detail_category_counts', {}),
            'category_mismatches': mismatches,
            'missing_in_detail': missing_labels,
            'extra_in_detail': [],
            'reconciled': recon['reconciled'],
            'discovered_prefixes': list(dynamic_prefixes),
        }
        return vertical_cards, [], reconciliation

    table_kinds, table_cols = _classify_req_tables(units, req_id_re)

    formal_reqs: list[dict[str, Any]] = []
    auto_fallback_reqs: list[dict[str, Any]] = []
    supplementary_clauses: list[dict[str, Any]] = []
    by_id: dict[str, dict[str, Any]] = {}
    seen_auto_texts: set[str] = set()
    seen_req_texts: dict[str, set[str]] = collections.defaultdict(set)
    summary_table_req_ids: list[str] = []
    seen_summary_ids: set[str] = set()
    detail_req_ids: list[str] = []
    seen_detail_ids: set[str] = set()
    current_req: dict[str, Any] | None = None

    for u in units:
        if u.get('is_table_cell'):
            continue
        t = str(u.get('text', '')).strip()
        if not t:
            continue

        t_key = _unit_table_key(u)
        t_kind = table_kinds.get(t_key, '') if t_key else ''
        if t_kind == 'eval':
            current_req = None
            continue

        cells = _unit_cells(u) if (u.get('origin_type') == 'table' or '|' in t) else None
        col_info = table_cols.get(t_key, {}) if t_key else {}
        src_file = u.get('source_file', '')

        # Summary table handling
        if t_kind == 'req_summary':
            current_req = None
            is_header_row = (
                cells is not None
                and not req_id_re.search(t)
                and not _REQ_ID_RANGE_RE.search(t)
                and any(k in re.sub(r'\s+', '', c) for c in cells for k in ('요구사항', 'ID', '구분', '수량', '건수'))
            )
            if is_header_row:
                continue
            row_ids, had_range = _expand_req_ids_from_text(t, req_id_re)
            for rid in row_ids:
                if rid not in seen_summary_ids:
                    seen_summary_ids.add(rid)
                    summary_table_req_ids.append(rid)
            if len(row_ids) == 1 and not had_range:
                rid = row_ids[0]
                if rid not in by_id:
                    name_col = col_info.get('name_col')
                    raw_name = cells[name_col] if (cells and name_col is not None and name_col < len(cells) and cells[name_col]) else ''
                    if raw_name:
                        name, definition = raw_name[:80], raw_name
                    else:
                        name, definition = _split_req_name_and_def(t, rid)
                    mand, mand_locked = _infer_req_mandatory(
                        t, cells=cells, mandatory_col=col_info.get('mandatory_col'), name=name
                    )
                    rec: dict[str, Any] = {
                        'req_id': rid,
                        'family': rid.split('-', 1)[0],
                        'name': name,
                        'definition': definition,
                        'details': [],
                        'mandatory': mand,
                        'deliverables': sorted({m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()}),
                        'verification_methods': sorted({m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()}),
                        'source_id': u['source_id'],
                        'section': u['section'],
                        'location': u['location'],
                        'origin_type': u['origin_type'],
                        'merged_source_ids': [u['source_id']],
                        '_from_summary_only': True,
                        '_mandatory_col_locked': mand_locked,
                    }
                    if src_file:
                        rec['source_file'] = src_file
                        rec['source_files'] = [src_file]
                    seen_req_texts[rid].add(norm(t))
                    formal_reqs.append(rec)
                    by_id[rid] = rec
            continue

        # Cross-reference row inside an active vertical card table (do not treat referenced ID as a new req)
        if current_req is not None and u.get('origin_type') == 'table' and re.match(r'^(?:관련\s*요구사항|연계\s*요구사항|참조\s*요구사항|관련\s*ID)\b', t):
            detail_rec = {
                'text': t,
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
            }
            if src_file:
                detail_rec['source_file'] = src_file
            current_req['details'].append(detail_rec)
            continue

        # Determine primary req_id for this detail/body unit
        req_id: str | None = None
        if cells is not None and col_info.get('id_col') is not None:
            id_c = col_info['id_col']
            if id_c is not None and id_c < len(cells):
                m_cell = req_id_re.search(cells[id_c])
                if m_cell:
                    req_id = m_cell.group(1)
        if req_id is None:
            m_id = req_id_re.search(t)
            if m_id:
                req_id = m_id.group(1)

        # Skip header-only table rows (without an actual req_id)
        if not req_id and (t.startswith(('요구사항 ID', '요구사항ID', '요구사항 번호', '요구사항번호', '평가항목 |'))):
            current_req = None
            continue

        if req_id:
            if req_id not in seen_detail_ids:
                seen_detail_ids.add(req_id)
                detail_req_ids.append(req_id)

            nt = norm(t)
            # Extract structured name & definition from aligned cells if available
            if cells is not None and col_info.get('id_col') is not None and not col_info.get('hdr_has_req_id'):
                n_col = col_info.get('name_col')
                d_col = col_info.get('detail_col')
                c_name = cells[n_col] if (n_col is not None and n_col < len(cells) and cells[n_col]) else ''
                c_def = cells[d_col] if (d_col is not None and d_col < len(cells) and cells[d_col]) else ''
                if c_name and c_def:
                    name, definition = c_name[:80], c_def
                elif c_name:
                    rest = [cells[idx] for idx in range(len(cells)) if idx not in (col_info.get('id_col'), n_col) and cells[idx]]
                    name, definition = c_name[:80], (' '.join(rest) if rest else c_name)
                else:
                    name, definition = _split_req_name_and_def(t, req_id)
            elif cells is not None and len(cells) == 2 and any(k in re.sub(r'\s+', '', cells[0]) for k in ('요구사항ID', '요구사항번호', '고유번호', 'ID')):
                name, definition = req_id, req_id
            else:
                name, definition = _split_req_name_and_def(t, req_id)

            mand, mand_locked = _infer_req_mandatory(
                t, cells=cells, mandatory_col=col_info.get('mandatory_col'), name=name
            )

            if req_id in by_id:
                existing = by_id[req_id]
                if u['source_id'] not in existing.setdefault('merged_source_ids', [existing['source_id']]):
                    existing['merged_source_ids'].append(u['source_id'])
                if src_file and src_file not in existing.setdefault('source_files', [existing.get('source_file', '')] if existing.get('source_file') else []):
                    existing['source_files'].append(src_file)
                if existing.get('_from_summary_only'):
                    existing['name'] = name
                    existing['definition'] = definition
                    if not existing.get('_mandatory_col_locked') or mand_locked:
                        existing['mandatory'] = mand
                        existing['_mandatory_col_locked'] = mand_locked
                    existing['source_id'] = u['source_id']
                    existing['section'] = u['section']
                    existing['location'] = u['location']
                    existing['origin_type'] = u['origin_type']
                    existing['_from_summary_only'] = False
                    # Re-order so upgraded item follows detail order instead of summary-only order
                    if existing in formal_reqs:
                        formal_reqs.remove(existing)
                        formal_reqs.append(existing)
                elif nt not in seen_req_texts[req_id]:
                    seen_req_texts[req_id].add(nt)
                    detail_rec = {
                        'text': t,
                        'source_id': u['source_id'],
                        'section': u['section'],
                        'location': u['location'],
                        'origin_type': u['origin_type'],
                    }
                    if src_file:
                        detail_rec['source_file'] = src_file
                    existing['details'].append(detail_rec)
                    if not existing.get('_mandatory_col_locked') and mand:
                        existing['mandatory'] = True
                existing['deliverables'] = sorted(set(existing['deliverables']) | {m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()})
                existing['verification_methods'] = sorted(set(existing['verification_methods']) | {m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()})
                current_req = existing
                continue

            prefix = req_id.split('-', 1)[0]
            rec = {
                'req_id': req_id,
                'family': prefix,
                'name': name,
                'definition': definition,
                'details': [],
                'mandatory': mand,
                'deliverables': sorted({m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()}),
                'verification_methods': sorted({m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()}),
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
                'merged_source_ids': [u['source_id']],
                '_from_summary_only': False,
                '_mandatory_col_locked': mand_locked,
            }
            if src_file:
                rec['source_file'] = src_file
                rec['source_files'] = [src_file]
            seen_req_texts[req_id].add(nt)
            formal_reqs.append(rec)
            by_id[req_id] = rec
            current_req = rec
            continue

        # Attach indented bullets, footnotes, or detail/card lines to the active requirement
        is_card_attr = (
            current_req is not None
            and u.get('origin_type') == 'table'
            and t.startswith(('요구사항 명칭', '요구사항명', '명칭', '요구사항 정의', '세부내용', '세부 내용', '세부요구사항', '세부 요구사항', '상세내용', '산출정보', '산출물', '요구사항 분류', '정의', '내용'))
        )
        if current_req is not None and (
            u['bullet_level'] > 0
            or u['origin_type'] == 'footnote'
            or is_card_attr
            or t.startswith(('세부내용', '세부 내용', '세부조건', '정의', '내용', '단,', '조건'))
        ):
            if is_card_attr and cells and len(cells) >= 2:
                k_lbl = re.sub(r'\s+', '', cells[0])
                v_txt = ' '.join(c for c in cells[1:] if c).strip()
                if v_txt:
                    if k_lbl in ('요구사항명칭', '요구사항명', '명칭') and current_req['name'] == current_req['req_id']:
                        current_req['name'] = v_txt[:80]
                    elif any(k in k_lbl for k in ('정의', '세부내용', '세부요구사항', '상세내용')) and current_req['definition'] in (current_req['req_id'], current_req['name']):
                        current_req['definition'] = v_txt
                    if not current_req.get('_mandatory_col_locked'):
                        sub_mand, sub_locked = _infer_req_mandatory(v_txt, name=current_req['name'])
                        if sub_mand:
                            current_req['mandatory'] = True
                        elif sub_locked:
                            current_req['mandatory'] = False
                            current_req['_mandatory_col_locked'] = True
            detail_rec = {
                'text': t,
                'source_id': u['source_id'],
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
            }
            if src_file:
                detail_rec['source_file'] = src_file
            current_req['details'].append(detail_rec)
            current_req['deliverables'] = sorted(set(current_req['deliverables']) | {m.group(1).strip() for m in _DELIVERABLE_RE.finditer(t) if m.group(1).strip()})
            current_req['verification_methods'] = sorted(set(current_req['verification_methods']) | {m.group(1).strip() for m in _VERIFY_RE.finditer(t) if m.group(1).strip()})
            if not current_req.get('_mandatory_col_locked') and _MANDATORY_RE.search(t):
                if not re.search(r'(?:\[|\()\s*(?:선택|권장|optional)\s*(?:\]|\))', current_req['name'], re.I):
                    current_req['mandatory'] = True
            continue

        # Standalone mandatory sentence without explicit REQ-ID -> supplementary clause (or auto fallback if zero formal IDs)
        if _MANDATORY_RE.search(t) and not any(k in u['section'] for k in ('평가', '제출', '작성요령', '안내', '계약', '기술 조건', '기술 및 계약')):
            current_req = None
            nt = norm(t)
            if nt in seen_auto_texts:
                continue
            seen_auto_texts.add(nt)
            sup_id = f'SUP-{len(supplementary_clauses) + 1:03d}'
            supplementary_clauses.append({
                'clause_id': sup_id,
                'text': t,
                'mandatory': True,
                'section': u['section'],
                'location': u['location'],
                'origin_type': u['origin_type'],
                'source_id': u['source_id'],
            })
            auto_id = f'REQ-AUTO-{len(auto_fallback_reqs) + 1:03d}'
            name, definition = _split_req_name_and_def(t, auto_id)
            auto_rec: dict[str, Any] = {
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
                'merged_source_ids': [u['source_id']],
            }
            if src_file:
                auto_rec['source_file'] = src_file
                auto_rec['source_files'] = [src_file]
            auto_fallback_reqs.append(auto_rec)
        else:
            if u['bullet_level'] == 0 and u['origin_type'] == 'body':
                current_req = None

    for rec in formal_reqs:
        rec.pop('_from_summary_only', None)
        rec.pop('_mandatory_col_locked', None)

    if formal_reqs:
        final_reqs = formal_reqs
        final_sup = supplementary_clauses
    else:
        final_reqs = auto_fallback_reqs
        final_sup = []

    has_summary_table = bool(summary_table_req_ids)
    if has_summary_table:
        summary_set = set(summary_table_req_ids)
        detail_set = set(detail_req_ids)
        missing_in_detail = [rid for rid in summary_table_req_ids if rid not in detail_set]
        extra_in_detail = [rid for rid in detail_req_ids if rid not in summary_set]
        reconciled = (
            len(missing_in_detail) == 0
            and len(extra_in_detail) == 0
            and len(summary_table_req_ids) == len(detail_req_ids)
        )
    else:
        missing_in_detail = []
        extra_in_detail = []
        reconciled = True

    reconciliation = {
        'has_summary_table': has_summary_table,
        'summary_table_req_ids': summary_table_req_ids,
        'detail_req_ids': detail_req_ids,
        'summary_count': len(summary_table_req_ids),
        'detail_count': len(detail_req_ids),
        'missing_in_detail': missing_in_detail,
        'extra_in_detail': extra_in_detail,
        'reconciled': reconciled,
        'discovered_prefixes': list(dynamic_prefixes),
    }
    return final_reqs, final_sup, reconciliation


def _extract_requirements(units: list[dict[str, Any]]) -> list[dict[str, Any]]:
    reqs, _, _ = _extract_requirements_with_reconciliation(units)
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


def _is_eval_section(sec: str) -> bool:
    if any(k in sec for k in ('평가기준', '기술능력평가', '제안서 평가', '제안서평가', '배점기준', '심사기준', '평가방법', '평가항목', '평가표')):
        return True
    if '평가' in sec and not any(k in sec for k in ('요구사항', '성능', '위험', '보안성', '영향평가', '결과보고', '테스트', '검증')):
        return True
    return False


def _parse_eval_table_header(parts: list[str], *, in_eval_sec: bool = False) -> dict[str, int | None] | None:
    """Detect evaluation table header column roles with strict boundary checks."""
    if len(parts) < 2:
        return None
    compact_all = [re.sub(r'\s+', '', str(col or '')) for col in parts]
    # Never treat a requirement table header as an evaluation table
    if any(
        any(rk in c for rk in ('요구사항ID', '요구사항번호', '요구사항코드', '요구사항명', '세부요구사항', '고유번호'))
        for c in compact_all
    ):
        return None
    if any(_REQ_ID_RE.search(str(col or '')) or _GENERIC_REQ_ID_RE.search(str(col or '')) for col in parts):
        return None

    parent_col: int | None = None
    name_col: int | None = None
    desc_col: int | None = None
    cat_col: int | None = None
    weight_col: int | None = None
    raw_score_col: int | None = None
    converted_weight_col: int | None = None
    method_col: int | None = None
    has_explicit_eval_item = False
    has_generic_item = False

    for idx, c in enumerate(compact_all):
        if any(k in c for k in ('평가부문', '대분류', '평가영역', '평가분야', '대항목', '평가구분명')) or c in ('부문', '분야', '영역'):
            if parent_col is None:
                parent_col = idx
            if '평가' in c:
                has_explicit_eval_item = True
        elif any(k in c for k in ('세부평가항목', '세부항목', '평가항목', '심사항목')):
            if name_col is None:
                name_col = idx
            elif desc_col is None:
                desc_col = idx
            has_explicit_eval_item = True
        elif any(k in c for k in ('세부평가기준', '평가기준')) and '비고' not in c:
            if name_col is None:
                name_col = idx
            elif desc_col is None:
                desc_col = idx
            has_explicit_eval_item = True
        elif c in ('항목명', '항목'):
            if name_col is None:
                name_col = idx
            has_generic_item = True
        elif c in ('구분', '평가구분', '유형', '분류'):
            if cat_col is None:
                cat_col = idx
        elif any(k in c for k in ('환산점수', '환산배점', '환산가중치', '반영점수', '실제배점')) or c == '환산':
            converted_weight_col = idx
        elif any(k in c for k in ('원점수', '기본배점', '평가배점', '만점')):
            raw_score_col = idx
        elif any(k in c for k in ('배점한도', '배점', '점수', '가중치')):
            weight_col = idx
        elif any(k in c for k in ('평가방법', '평가방식', '산정기준', '평가내용', '비고')):
            method_col = idx

    if name_col is None and parent_col is not None:
        name_col = parent_col
        parent_col = None

    if converted_weight_col is not None and raw_score_col is None and weight_col is not None:
        raw_score_col = weight_col

    has_score_hdr = (weight_col is not None or raw_score_col is not None or converted_weight_col is not None)
    if has_explicit_eval_item and (has_score_hdr or in_eval_sec):
        pass
    elif has_generic_item and has_score_hdr:
        pass
    else:
        return None

    return {
        'parent_col': parent_col,
        'name_col': name_col if name_col is not None else 0,
        'desc_col': desc_col,
        'cat_col': cat_col,
        'weight_col': weight_col,
        'raw_score_col': raw_score_col,
        'converted_weight_col': converted_weight_col,
        'method_col': method_col,
    }


def _table_prefix_for_location(loc: str) -> str:
    if ':row:' in loc:
        return loc.rsplit(':row:', 1)[0]
    if '!row:' in loc:
        return loc.rsplit('!row:', 1)[0]
    return ''


def _parse_eval_num(text: str) -> float | None:
    s = str(text or '').strip()
    if not s:
        return None
    m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(?:점|%)?', s)
    if m:
        return float(m.group(1))
    m2 = _EVAL_WEIGHT_RE.search(s)
    if m2:
        return float(m2.group(1))
    return None


def _parse_parent_label_and_weight(raw: str) -> tuple[str, float | None]:
    txt = str(raw or '').strip()
    if not txt:
        return '', None
    m = re.search(r'\(\s*(\d+(?:\.\d+)?)\s*(?:점|%)?\s*\)', txt)
    pw = float(m.group(1)) if m else None
    clean = re.sub(r'\(\s*\d+(?:\.\d+)?\s*(?:점|%)?\s*\)', '', txt).strip(' :|-')
    return clean, pw


def _extract_evaluation_criteria_ex(
    units: list[dict[str, Any]],
    tables: list[dict[str, Any]] | None = None,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    dynamic_prefixes = _discover_dynamic_req_prefixes(units, tables)
    req_id_re = _compile_req_id_re(dynamic_prefixes)

    # P0-02: Forensic hierarchy extraction for multi-page/merged evaluation tables (e.g. 평가항목 | 세부평가항목 | 평가기준 | 배점)
    has_merged_detail_eval_table = False
    for u in units:
        if u.get('is_table_cell') or u.get('origin_type') != 'table':
            continue
        c_list = _unit_cells(u)
        hdr_c = [re.sub(r'\s+', '', c) for c in c_list]
        if (
            any(k in h for h in hdr_c for k in ('세부평가항목', '세부항목', '심사항목'))
            and any(k in h for h in hdr_c for k in ('평가항목', '평가부문', '평가영역', '대항목'))
        ):
            has_merged_detail_eval_table = True
            break
    if has_merged_detail_eval_table:
        f_criteria, f_summary = _a88.extract_evaluation_hierarchy(units, req_id_re)
        if f_criteria:
            return f_criteria, f_summary
    criteria: list[dict[str, Any]] = []
    seen_names: set[str] = set()
    eval_table_headers: dict[str, dict[str, int | None]] = {}
    table_state: dict[str, dict[str, Any]] = collections.defaultdict(
        lambda: {'last_parent_raw': '', 'declared_raw_total': None, 'declared_converted_total': None, 'rows': []}
    )
    section_declared_totals: list[float] = []
    conversion_hints: list[tuple[float, float]] = []

    for u in units:
        if u.get('is_table_cell'):
            continue
        t = str(u.get('text', '')).strip()
        if not t:
            continue
        sec = str(u.get('section', ''))
        in_eval_sec = _is_eval_section(sec)

        # Capture explicit conversion hints in eval sections (e.g., '기술능력평가 90점 (100점 만점 기준 환산)')
        if in_eval_sec:
            conv_m = re.search(r'(\d+(?:\.\d+)?)\s*점\s*(?:만점|원점수)?\s*(?:기준|에서)?\s*(?:->|→|을|를)?\s*(\d+(?:\.\d+)?)\s*점\s*(?:으로)?\s*환산', t)
            if conv_m:
                conversion_hints.append((float(conv_m.group(1)), float(conv_m.group(2))))
            else:
                conv_m2 = re.search(r'기술(?:능력)?평가\s*\(?\s*(\d+(?:\.\d+)?)\s*점[^0-9]{0,20}(\d+(?:\.\d+)?)\s*점\s*만점', t)
                if conv_m2:
                    conversion_hints.append((float(conv_m2.group(2)), float(conv_m2.group(1))))
            tot_m = re.search(r'(?:총\s*배점|배점\s*합계|평가\s*총점)\s*[:은는]?\s*(\d+(?:\.\d+)?)\s*점', t)
            if tot_m:
                section_declared_totals.append(float(tot_m.group(1)))

        if t.startswith(('제안서 목차', '작성 목차', '규격', '분량', '제출방법', '제출처', '제출기한')):
            continue

        cells = _unit_cells(u)
        t_prefix = _unit_table_key(u)
        is_table_unit = u.get('origin_type') == 'table' or '|' in t

        if len(cells) >= 2 and is_table_unit:
            hdr_map = _parse_eval_table_header(cells, in_eval_sec=in_eval_sec)
            if hdr_map is not None:
                if t_prefix:
                    eval_table_headers[t_prefix] = hdr_map
                continue

        if t.startswith(('평가항목 |', '구분 |', '평가영역 |', '평가부문 |', '항목 |')):
            continue

        hdr_info = eval_table_headers.get(t_prefix) if t_prefix else None
        is_eval_table_row = hdr_info is not None

        # Strict boundary: NEVER ingest requirement IDs or non-eval table rows
        if req_id_re.search(t):
            continue
        if is_table_unit and not is_eval_table_row:
            continue

        if not is_eval_table_row:
            # Prose lines are only allowed inside explicit eval sections with explicit criterion cues
            if not in_eval_sec:
                continue
            if t.startswith(('※', '*', '-', '단,', '주)')) or any(k in t for k in ('반올림', '소수점', '협상적격자', '점수 산정 시', '제출 서류')):
                continue
            has_eval_cue = bool(_EVAL_WEIGHT_RE.search(t)) or t.startswith(('평가항목', '정량평가', '정성평가', '기술평가', '가격평가'))
            if not has_eval_cue:
                continue

        # Check grand total rows before filtering
        first_non_empty = next((c for c in cells if c.strip()), t)
        norm_first = re.sub(r'\s+', '', first_non_empty)
        if hdr_info is not None and norm_first in ('합계', '총계', '총점', '계', 'Total', 'TOTAL', '총합계'):
            st = table_state[t_prefix]
            r_col = hdr_info.get('raw_score_col')
            c_col = hdr_info.get('converted_weight_col')
            w_col = hdr_info.get('weight_col')
            if r_col is not None and r_col < len(cells):
                rv = _parse_eval_num(cells[r_col])
                if rv is not None:
                    st['declared_raw_total'] = rv
            if c_col is not None and c_col < len(cells):
                cv = _parse_eval_num(cells[c_col])
                if cv is not None:
                    st['declared_converted_total'] = cv
            if st['declared_raw_total'] is None and w_col is not None and w_col < len(cells):
                wv = _parse_eval_num(cells[w_col])
                if wv is not None:
                    st['declared_raw_total'] = wv
                    if st['declared_converted_total'] is None:
                        st['declared_converted_total'] = wv
            if st['declared_raw_total'] is None:
                wm = _EVAL_WEIGHT_RE.search(t)
                if wm:
                    st['declared_raw_total'] = float(wm.group(1))
                    if st['declared_converted_total'] is None:
                        st['declared_converted_total'] = float(wm.group(1))
            continue

        # Handle merged parent column forward-fill
        parent_name = ''
        parent_declared_weight: float | None = None
        if hdr_info is not None and hdr_info.get('parent_col') is not None:
            p_col = hdr_info['parent_col']
            p_raw = cells[p_col] if (p_col is not None and p_col < len(cells)) else ''
            st = table_state[t_prefix]
            if p_raw:
                st['last_parent_raw'] = p_raw
            else:
                p_raw = st['last_parent_raw']
            parent_name, parent_declared_weight = _parse_parent_label_and_weight(p_raw)

        # Determine criterion name
        empty_child_with_parent = False
        if hdr_info is not None and hdr_info['name_col'] is not None and hdr_info['name_col'] < len(cells):
            raw_name = cells[hdr_info['name_col']]
            if not raw_name and hdr_info.get('desc_col') is not None and hdr_info['desc_col'] < len(cells):
                raw_name = cells[hdr_info['desc_col']]
            if not raw_name and parent_name:
                raw_name = parent_name
                empty_child_with_parent = True
        elif len(cells) >= 2 and cells[0] not in ('정량', '정성', '기술평가', '가격평가'):
            raw_name = cells[0]
        elif len(cells) >= 2:
            raw_name = cells[1]
        else:
            raw_name = t

        name = re.sub(r'\(\s*\d+(?:\.\d+)?\s*(?:점|%)\s*\)', '', raw_name).strip(' :|-')
        if not name or len(name) < 2 or name in ('합계', '총계', '총점', '계', 'Total', 'TOTAL', '총합계'):
            continue

        is_subtotal = empty_child_with_parent or bool(re.search(r'(?:소계|부분합|부문계|\bsubtotal\b)', f'{raw_name} {t}', re.I))
        if is_subtotal:
            clean_sub = re.sub(r'\s*(?:소계|부분합|부문계|subtotal)\s*', '', name, flags=re.I).strip(' :|-')
            if clean_sub:
                name = clean_sub
            elif parent_name:
                name = f'{parent_name} 소계'

        category = '미분류'
        cat_source = (
            cells[hdr_info['cat_col']]
            if (hdr_info and hdr_info['cat_col'] is not None and hdr_info['cat_col'] < len(cells))
            else f'{parent_name} {t}'
        )
        if any(k in cat_source for k in ('정량', '객관적')) or any(k in t for k in ('정량', '객관적')):
            category = '정량'
        elif any(k in cat_source for k in ('정성', '주관적', '기술능력', '기술평가')) or any(k in t for k in ('정성', '주관적', '기술능력', '기술평가')):
            category = '정성'
        elif '가격' in cat_source or '가격' in name or '가격' in t:
            category = '가격'

        raw_score: float | None = None
        converted_weight: float | None = None
        if hdr_info is not None:
            r_col = hdr_info.get('raw_score_col')
            c_col = hdr_info.get('converted_weight_col')
            w_col = hdr_info.get('weight_col')
            if r_col is not None and r_col < len(cells):
                raw_score = _parse_eval_num(cells[r_col])
            if c_col is not None and c_col < len(cells):
                converted_weight = _parse_eval_num(cells[c_col])
            if raw_score is None and w_col is not None and w_col < len(cells):
                raw_score = _parse_eval_num(cells[w_col])
            if converted_weight is None and raw_score is not None:
                converted_weight = raw_score
        if raw_score is None:
            wm = _EVAL_WEIGHT_RE.search(t)
            if wm:
                raw_score = float(wm.group(1))
                if converted_weight is None:
                    converted_weight = raw_score

        weight = converted_weight if converted_weight is not None else raw_score

        method = '정성 발표 및 서면 평가'
        if category == '정량':
            method = '증빙서류 기반 정량 산정'
        elif category == '가격':
            method = '입찰가격 평점 산식 적용'
        if hdr_info is not None and hdr_info['method_col'] is not None and hdr_info['method_col'] < len(cells):
            m_cell = cells[hdr_info['method_col']].strip()
            if m_cell:
                method = m_cell
        else:
            for p in cells:
                if any(k in p for k in ('서면', '발표', '산식', '증빙', '시연', 'BMT')):
                    method = p
                    break

        if name in seen_names and weight is None:
            continue
        seen_names.add(name)

        rec: dict[str, Any] = {
            'id': f'EVAL-{len(criteria) + 1:03d}',
            'name': name,
            'category': category,
            'weight': weight,
            'raw_score': raw_score,
            'converted_weight': converted_weight,
            'weight_specified': weight is not None,
            'is_subtotal': is_subtotal,
            'parent_name': parent_name,
            'parent_declared_weight': parent_declared_weight,
            'table_key': t_prefix,
            'method': method,
            'source_text': t,
            'source_id': u['source_id'],
            'section': sec,
            'location': u['location'],
        }
        criteria.append(rec)
        if t_prefix:
            table_state[t_prefix]['rows'].append(rec)

    # Post-pass 1: Within each table without an explicit parent_col, detect parent subtotal rows
    for t_key, st in table_state.items():
        rows = st['rows']
        if not rows or any(r.get('parent_name') for r in rows):
            continue
        i = 0
        while i < len(rows):
            r = rows[i]
            if r.get('is_subtotal') or r.get('weight') is None:
                i += 1
                continue
            r_name = r['name']
            # Check numbered hierarchy (1. Parent followed by 1.1 Child...) or contiguous sum match
            num_m = re.match(r'^(\d+)[.)]\s*(.+)$', r_name)
            matched_children: list[dict[str, Any]] = []
            if num_m:
                p_num = num_m.group(1)
                j = i + 1
                while j < len(rows):
                    c_name = rows[j]['name']
                    if re.match(rf'^{re.escape(p_num)}\.\d+', c_name) or c_name.startswith(('└', '-', '(')):
                        matched_children.append(rows[j])
                        j += 1
                    else:
                        break
            if len(matched_children) >= 2:
                child_sum = sum(float(c['raw_score']) for c in matched_children if c.get('raw_score') is not None)
                if r.get('raw_score') is not None and abs(child_sum - float(r['raw_score'])) <= 0.05:
                    r['is_subtotal'] = True
                    for c in matched_children:
                        c['parent_name'] = r_name
                        c['parent_declared_weight'] = r['raw_score']
                    i += 1 + len(matched_children)
                    continue
            # Also check contiguous sum match for non-numbered parent rows (>=2 children summing to parent)
            if r.get('raw_score') is not None and i + 2 < len(rows):
                acc = 0.0
                cand: list[dict[str, Any]] = []
                for j in range(i + 1, len(rows)):
                    w_j = rows[j].get('raw_score')
                    if w_j is None or rows[j].get('is_subtotal'):
                        break
                    acc += float(w_j)
                    cand.append(rows[j])
                    if abs(acc - float(r['raw_score'])) <= 0.05 and len(cand) >= 2:
                        # Confirm next row (if any) isn't also part of a flat 100pt list where r happens to equal first 2
                        # Require explicit category cue or sub-bullet/numbering or explicit subtotal total > 100 without dedup
                        total_if_flat = sum(float(x.get('raw_score') or 0) for x in rows if not x.get('is_subtotal'))
                        dec_t = st.get('declared_raw_total') or st.get('declared_converted_total')
                        if (dec_t is not None and total_if_flat > dec_t + 0.05) or (dec_t is None and total_if_flat > 100.05):
                            r['is_subtotal'] = True
                            for c in cand:
                                c['parent_name'] = r_name
                                c['parent_declared_weight'] = r['raw_score']
                            i = j + 1
                            break
                else:
                    i += 1
                    continue
                if r['is_subtotal']:
                    continue
            i += 1

    # Post-pass 2: Multi-table summary-vs-detail expansion (e.g. summary '기술능력평가 90' + detail tech table 100 raw)
    if len(table_state) >= 2:
        table_keys = list(table_state.keys())
        for sum_key in table_keys:
            sum_rows = table_state[sum_key]['rows']
            for det_key in table_keys:
                if det_key == sum_key:
                    continue
                det_rows = [r for r in table_state[det_key]['rows'] if not r.get('is_subtotal')]
                if len(det_rows) < 2:
                    continue
                det_raw_sum = sum(float(r['raw_score']) for r in det_rows if r.get('raw_score') is not None)
                if det_raw_sum <= 0:
                    continue
                # Look for a single matching parent row in sum_rows (e.g. '기술능력평가' or '기술성 평가')
                for sr in sum_rows:
                    if sr.get('is_subtotal') or sr.get('weight') is None:
                        continue
                    if any(k in sr['name'] for k in ('기술능력', '기술평가', '기술성', '정성평가')) and not any(k in sr['name'] for k in ('가격',)):
                        # Only link if detailed rows aren't already in sum_rows and sum_rows total looks like a parent summary
                        sum_total = sum(float(x.get('weight') or 0) for x in sum_rows if not x.get('is_subtotal'))
                        if abs(sum_total - 100.0) <= 5.0 and len(sum_rows) <= 5:
                            target_conv = float(sr['weight'])
                            sr['is_subtotal'] = True
                            ratio = target_conv / det_raw_sum
                            for dr in det_rows:
                                if dr.get('raw_score') is not None:
                                    dr['converted_weight'] = round(float(dr['raw_score']) * ratio, 4)
                                    dr['weight'] = dr['converted_weight']
                                if not dr.get('parent_name'):
                                    dr['parent_name'] = sr['name']
                                    dr['parent_declared_weight'] = target_conv
                            break

    # Post-pass 3: Single-table conversion hint (e.g. 100pt raw -> 90pt converted)
    if conversion_hints:
        raw_target, conv_target = conversion_hints[0]
        leaf_raw_all = sum(float(c['raw_score']) for c in criteria if not c.get('is_subtotal') and c.get('raw_score') is not None)
        already_converted = any(
            c.get('raw_score') is not None and c.get('converted_weight') is not None and abs(float(c['raw_score']) - float(c['converted_weight'])) > 0.01
            for c in criteria
        )
        if not already_converted and raw_target > 0 and abs(leaf_raw_all - raw_target) <= 0.05:
            ratio = conv_target / raw_target
            for c in criteria:
                if not c.get('is_subtotal') and c.get('raw_score') is not None and c.get('category') != '가격':
                    c['converted_weight'] = round(float(c['raw_score']) * ratio, 4)

    # Determine declared total & reconciliation summary
    declared_totals = [
        st['declared_converted_total'] if st['declared_converted_total'] is not None else st['declared_raw_total']
        for st in table_state.values()
        if (st['declared_converted_total'] is not None or st['declared_raw_total'] is not None)
    ]
    declared_raw_totals = [st['declared_raw_total'] for st in table_state.values() if st['declared_raw_total'] is not None]
    # If there is a summary table (total ~100) and a detail sub-table (also ~100), use the overall summary total
    declared_total: float | None = None
    if declared_totals:
        if len(table_state) >= 2 and any(r.get('is_subtotal') for r in criteria):
            declared_total = max(declared_totals)
        else:
            declared_total = declared_totals[0]
    elif section_declared_totals:
        declared_total = section_declared_totals[0]

    declared_raw_total = declared_raw_totals[0] if declared_raw_totals else declared_total

    # Clean internal table_key before returning
    for c in criteria:
        c.pop('table_key', None)

    eval_meta = {
        'declared_total_weight': declared_total,
        'declared_raw_total': declared_raw_total,
        'subtotal_count': sum(1 for c in criteria if c.get('is_subtotal')),
        'leaf_count': sum(1 for c in criteria if not c.get('is_subtotal')),
    }
    return criteria, eval_meta


def _extract_evaluation_criteria(units: list[dict[str, Any]]) -> list[dict[str, Any]]:
    criteria, _ = _extract_evaluation_criteria_ex(units)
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
        'max_pages': None,
        'proposal_max_pages': None,
        'proposal_max_sheets': None,
        'presentation_max_pages': None,
        'max_presentation_minutes': None,
        'max_qa_minutes': None,
        'paper_size': None,
        'submission_formats': [],
        'submission_method': [],
        'bid_constraints': [],
        'source_ids': [],
    }
    in_toc = False
    format_token_re = re.compile(r'\b(HWPX|HWP|PPTX|PPT|PDF|DOCX|DOC|XLSX|XLS|ZIP)\b', re.I)
    paper_re = re.compile(r'\b(A[345]|B[45]|Letter|16:9|4:3)\b', re.I)
    pres_re = re.compile(r'(?:발표|PT|프레젠테이션|설명)\s*(?:시간)?\s*[:：(\s]*?(\d+)\s*분(?:\s*(?:이내|이하|내외))?')
    qa_re = re.compile(r'(?:질의\s*응답|질의|Q\s*&\s*A|Q&A)\s*(?:시간)?\s*[:：(\s]*?(\d+)\s*분(?:\s*(?:이내|이하|내외))?', re.I)

    for u in units:
        if u.get('is_table_cell'):
            continue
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

        if any(k in t.upper() for k in ('A4', 'A3', 'PPT', 'PPTX', 'PDF', 'HWP', 'HWPX', 'DOCX')) or any(
            k in t for k in ('글꼴', '폰트', '여백', '단면', '양면', '가로', '세로', '제출형식', '파일형식', '용지')
        ):
            guide['format_spec'].append(t)
            matched = True

        pm_paper = paper_re.search(t)
        if pm_paper and guide['paper_size'] is None:
            guide['paper_size'] = pm_paper.group(1).upper()
            matched = True

        for fm in format_token_re.finditer(t):
            fmt_upper = fm.group(1).upper()
            if fmt_upper not in guide['submission_formats']:
                guide['submission_formats'].append(fmt_upper)
                matched = True

        vol_m = re.search(r'(\d+)\s*(?:페이지|쪽|매|장)\s*(?:이내|이하|제한|미만)', t)
        if not vol_m:
            vol_m = re.search(r'최대\s*(\d+)\s*(?:페이지|쪽|매|장)', t)
        if vol_m:
            pages_val = int(vol_m.group(1))
            guide['volume_limit'] = vol_m.group(0).strip()
            guide['has_explicit_volume_limit'] = True
            guide['max_pages'] = pages_val
            matched = True
        elif any(k in t for k in ('분량 제한 없음', '페이지 제한 없음', '매수 제한 없음')):
            guide['volume_limit'] = '제한 없음 (RFP 명시)'
            guide['has_explicit_volume_limit'] = False
            guide['max_pages'] = None
            matched = True

        pm_pres = pres_re.search(t)
        if pm_pres and guide['max_presentation_minutes'] is None:
            guide['max_presentation_minutes'] = int(pm_pres.group(1))
            matched = True

        pm_qa = qa_re.search(t)
        if pm_qa and guide['max_qa_minutes'] is None:
            guide['max_qa_minutes'] = int(pm_qa.group(1))
            matched = True

        if any(k in t for k in ('제출방법', '제출형식', '파일형식', '나라장터', '온라인 제출', '이메일 제출', '방문 제출', 'USB', 'e-발주시스템', '제출처', '제출기한')):
            guide['submission_method'].append(t)
            matched = True

        if matched and sid not in guide['source_ids']:
            guide['source_ids'].append(sid)

    # P0-03: Structured BidConstraint extraction (handles parentheticals like '200페이지(100장) 이내', 'A4 30쪽(단면, 양면 무관) 이내')
    f_constraints, f_overrides = _a88.extract_bid_constraints(units)
    if f_constraints:
        guide['bid_constraints'] = f_constraints
        if f_overrides.get('proposal_max_pages') is not None:
            guide['proposal_max_pages'] = f_overrides['proposal_max_pages']
        if f_overrides.get('proposal_max_sheets') is not None:
            guide['proposal_max_sheets'] = f_overrides['proposal_max_sheets']
        if f_overrides.get('presentation_max_pages') is not None:
            guide['presentation_max_pages'] = f_overrides['presentation_max_pages']
        if f_overrides.get('has_explicit_volume_limit') and f_overrides.get('max_pages') is not None:
            guide['has_explicit_volume_limit'] = True
            guide['max_pages'] = f_overrides['max_pages']
            guide['volume_limit'] = f_overrides['volume_limit']
        if guide['max_presentation_minutes'] is None and f_overrides.get('max_presentation_minutes') is not None:
            guide['max_presentation_minutes'] = f_overrides['max_presentation_minutes']
        if guide['max_qa_minutes'] is None and f_overrides.get('max_qa_minutes') is not None:
            guide['max_qa_minutes'] = f_overrides['max_qa_minutes']
        for fc in f_constraints:
            for fsid in fc.get('source_ids', []):
                if fsid and fsid not in guide['source_ids']:
                    guide['source_ids'].append(fsid)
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


def _build_analysis_payload(
    *,
    schema: str,
    label: str,
    units: list[dict[str, Any]],
    tables: list[dict[str, Any]],
    scanned_pages: list[int],
    ocr_required: bool,
    warnings: list[dict[str, Any]],
) -> dict[str, Any]:
    footnotes = [u for u in units if u['origin_type'] == 'footnote']
    annexes = [u for u in units if u['origin_type'] == 'annex']

    project_overview = _extract_project_overview(units)
    as_is_status = _extract_as_is_status(units)
    requirements, supplementary_clauses, req_reconciliation = _extract_requirements_with_reconciliation(units, tables)
    deliverables = _extract_deliverables(units)
    technical_conditions = _extract_technical_conditions(units)
    contract_conditions = _extract_contract_conditions(units)
    evaluation_criteria, eval_summary = _extract_evaluation_criteria_ex(units, tables)
    writing_guidelines = _extract_writing_guidelines(units)
    constraints = _extract_constraints(units)

    omissions, conflicts, ambiguities = _detect_rfp_diagnostics(
        units, project_overview, requirements, contract_conditions, evaluation_criteria, writing_guidelines
    )
    all_warnings = list(warnings)

    if not req_reconciliation.get('reconciled', True):
        mismatch_desc = _clean_korean_copy(
            f'요구사항 요약표({req_reconciliation["summary_count"]}건)와 상세 요구사항({req_reconciliation["detail_count"]}건)이 일치하지 않음'
        )
        conflicts.append({
            'type': 'REQUIREMENT_ID_RECONCILIATION_MISMATCH',
            'code': 'REQUIREMENT_ID_RECONCILIATION_MISMATCH',
            'summary_count': req_reconciliation['summary_count'],
            'detail_count': req_reconciliation['detail_count'],
            'missing_in_detail': list(req_reconciliation['missing_in_detail']),
            'extra_in_detail': list(req_reconciliation['extra_in_detail']),
            'description': mismatch_desc,
        })
        all_warnings.append({
            'code': 'REQUIREMENT_ID_RECONCILIATION_MISMATCH',
            'severity': 'HIGH',
            'summary_count': req_reconciliation['summary_count'],
            'detail_count': req_reconciliation['detail_count'],
            'missing_in_detail': list(req_reconciliation['missing_in_detail']),
            'extra_in_detail': list(req_reconciliation['extra_in_detail']),
            'message': mismatch_desc,
        })

    if ocr_required:
        pages_desc = ', '.join(str(p) for p in scanned_pages) if scanned_pages else '전체 페이지'
        omissions.append({
            'domain': 'ocr_extraction',
            'field': 'scanned_pages',
            'severity': 'HIGH',
            'scanned_pages': list(scanned_pages),
            'message': _clean_korean_copy(
                f'스캔 또는 이미지 전용 PDF 페이지({pages_desc})가 탐지되어 OCR 처리 후 재분석이 필요함'
            ),
        })

    return {
        'schema': schema,
        'source_name': label,
        'unit_count': len(units),
        'units': units,
        'tables': tables,
        'footnotes': footnotes,
        'annexes': annexes,
        'project_overview': project_overview,
        'as_is_status': as_is_status,
        'requirements': requirements,
        'supplementary_clauses': supplementary_clauses,
        'requirement_reconciliation': req_reconciliation,
        'deliverables': deliverables,
        'technical_conditions': technical_conditions,
        'contract_conditions': contract_conditions,
        'evaluation_criteria': evaluation_criteria,
        'evaluation_summary': eval_summary,
        'writing_guidelines': writing_guidelines,
        'bid_constraints': list(writing_guidelines.get('bid_constraints', [])),
        'constraints': constraints,
        'omissions': omissions,
        'conflicts': conflicts,
        'ambiguities': ambiguities,
        'scanned_pages': list(scanned_pages),
        'ocr_required': bool(ocr_required),
        'warnings': all_warnings,
    }


def analyze_rfp_full(
    source: str | Path | list[Any] | dict[str, Any],
    *,
    source_name: str | None = None,
) -> dict[str, Any]:
    """Engine 1: Parse RFP (PDF/HWP/HWPX/DOCX/XLSX/MD/TXT/lines/inventory) and extract all 9 domains + diagnostics."""
    label, units, tables, meta = _coerce_rfp_source_ex(source, source_name)
    return _build_analysis_payload(
        schema='apex-rfp-full-analysis-v1',
        label=label,
        units=units,
        tables=tables,
        scanned_pages=meta.get('scanned_pages', []),
        ocr_required=bool(meta.get('ocr_required', False)),
        warnings=meta.get('warnings', []),
    )


def _normalize_krw_value(raw: str) -> tuple[int | None, str]:
    cleaned = re.sub(r'\s+', '', str(raw or '').replace(',', ''))
    m_eok = re.search(r'(\d+(?:\.\d+)?)억원?', cleaned)
    if m_eok:
        val = int(round(float(m_eok.group(1)) * 100_000_000))
        return val, f'{val:,}원'
    m_cheon = re.search(r'(\d+(?:\.\d+)?)천만원?', cleaned)
    if m_cheon:
        val = int(round(float(m_cheon.group(1)) * 10_000_000))
        return val, f'{val:,}원'
    m_baek = re.search(r'(\d+(?:\.\d+)?)백만원?', cleaned)
    if m_baek:
        val = int(round(float(m_baek.group(1)) * 1_000_000))
        return val, f'{val:,}원'
    m_man = re.search(r'(\d+(?:\.\d+)?)만원?', cleaned)
    if m_man:
        val = int(round(float(m_man.group(1)) * 10_000))
        return val, f'{val:,}원'
    m_won = re.search(r'(\d+(?:\.\d+)?)원', cleaned)
    if m_won:
        val = int(round(float(m_won.group(1))))
        return val, f'{val:,}원'
    return None, norm(raw)


def _normalize_period_signature(raw: str) -> str:
    text = str(raw or '').strip()
    dates = re.findall(r'(20\d{2})[-./년\s]+(\d{1,2})[-./월\s]+(\d{1,2})일?', text)
    norm_dates = [f'{int(y):04d}-{int(m):02d}-{int(d):02d}' for y, m, d in dates]
    m_dur = re.search(r'(\d+(?:\.\d+)?)\s*(개월|일|년)', text)
    dur_str = f'{m_dur.group(1)}{m_dur.group(2)}' if m_dur else ''
    if norm_dates and dur_str:
        return f'{"~".join(norm_dates)}({dur_str})'
    if norm_dates:
        return '~'.join(norm_dates)
    if dur_str:
        return dur_str
    return norm(text)


def _normalize_deadline_signature(raw: str) -> str:
    text = str(raw or '').strip()
    m_dt = re.search(r'(20\d{2})[-./년\s]+(\d{1,2})[-./월\s]+(\d{1,2})일?', text)
    date_part = f'{int(m_dt.group(1)):04d}-{int(m_dt.group(2)):02d}-{int(m_dt.group(3)):02d}' if m_dt else ''
    m_tm = re.search(r'(\d{1,2})\s*[:시]\s*(\d{2})?', text)
    time_part = f'{int(m_tm.group(1)):02d}:{int(m_tm.group(2) or 0):02d}' if m_tm else ''
    if date_part and time_part:
        return f'{date_part} {time_part}'
    if date_part:
        return date_part
    return norm(text)


def _extract_submission_deadline(units: list[dict[str, Any]]) -> tuple[str, dict[str, Any] | None]:
    prefixes = ('제안서 제출마감', '제출마감', '제출기한', '입찰마감', '접수마감', '접수기한', '마감일시')
    for u in units:
        t = u['text']
        val = _extract_field_value(t, prefixes)
        if val:
            return val, u
        for p in prefixes:
            if p in t:
                m = re.search(r'(20\d{2}[-./년]\s*\d{1,2}[-./월]\s*\d{1,2}일?(?:\s*\d{1,2}[:시]\s*\d{0,2}분?)?)', t)
                if m:
                    return m.group(1).strip(), u
    return '', None


def _detect_cross_doc_conflicts(
    doc_records: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Detect budget, period, submission deadline, and metric conflicts across RFP bundle files."""
    if len(doc_records) < 2:
        return []

    cross_conflicts: list[dict[str, Any]] = []

    def _check_field(
        field_key: str,
        label: str,
        sightings: list[dict[str, Any]],
    ) -> None:
        if len(sightings) < 2:
            return
        distinct_norms = {s['norm_key'] for s in sightings if s['norm_key']}
        if len(distinct_norms) <= 1:
            return
        # Ensure sightings span at least 2 distinct documents
        if len({s['source_file'] for s in sightings}) < 2:
            return
        distinct_vals = []
        for s in sightings:
            if s['raw_value'] not in distinct_vals:
                distinct_vals.append(s['raw_value'])
        cross_conflicts.append({
            'type': 'CROSS_DOC_CONFLICT',
            'field': field_key,
            'metric': label,
            'values': distinct_vals,
            'documents': [
                {
                    'source_file': s['source_file'],
                    'value': s['raw_value'],
                    'normalized': s['norm_key'],
                    'source_id': s['source_id'],
                    'location': s['location'],
                }
                for s in sightings
            ],
            'source_ids': [s['source_id'] for s in sightings if s['source_id']],
            'description': _clean_korean_copy(
                f'문서 간 {label} 상충 탐지: ' + ', '.join(f'{s["source_file"]}({s["raw_value"]})' for s in sightings)
            ),
        })

    # 1. Budget across documents
    budget_sightings: list[dict[str, Any]] = []
    for d in doc_records:
        for u in d['units']:
            val = _extract_field_value(u['text'], ('사업예산', '추정가격', '배정예산', '총사업비', '예산'))
            if val:
                amt, norm_amt = _normalize_krw_value(val)
                budget_sightings.append({
                    'source_file': d['source_name'],
                    'raw_value': val,
                    'norm_key': str(amt) if amt is not None else norm_amt,
                    'source_id': u['source_id'],
                    'location': u['location'],
                })
                break
    _check_field('budget', '사업예산', budget_sightings)

    # 2. Period across documents
    period_sightings: list[dict[str, Any]] = []
    for d in doc_records:
        for u in d['units']:
            val = _extract_field_value(u['text'], ('사업기간', '수행기간', '계약기간', '구축기간'))
            if val:
                period_sightings.append({
                    'source_file': d['source_name'],
                    'raw_value': val,
                    'norm_key': _normalize_period_signature(val),
                    'source_id': u['source_id'],
                    'location': u['location'],
                })
                break
    _check_field('period', '사업기간', period_sightings)

    # 3. Submission deadline across documents
    deadline_sightings: list[dict[str, Any]] = []
    for d in doc_records:
        val, unit_ref = _extract_submission_deadline(d['units'])
        if val and unit_ref is not None:
            deadline_sightings.append({
                'source_file': d['source_name'],
                'raw_value': val,
                'norm_key': _normalize_deadline_signature(val),
                'source_id': unit_ref['source_id'],
                'location': unit_ref['location'],
            })
    _check_field('submission_deadline', '제출기한', deadline_sightings)

    # 4. Technical continuity metrics (RTO/RPO) & volume limits across documents
    for metric, pat in (
        ('RTO', re.compile(r'RTO\s*[:는은]?\s*(\d+(?:\.\d+)?\s*(?:시간|분|초|ms|h))', re.I)),
        ('RPO', re.compile(r'RPO\s*[:는은]?\s*(\d+(?:\.\d+)?\s*(?:시간|분|초|ms|h))', re.I)),
    ):
        metric_sightings: list[dict[str, Any]] = []
        for d in doc_records:
            for u in d['units']:
                m = pat.search(u['text'])
                if m:
                    raw_v = m.group(1).strip()
                    metric_sightings.append({
                        'source_file': d['source_name'],
                        'raw_value': raw_v,
                        'norm_key': norm(raw_v),
                        'source_id': u['source_id'],
                        'location': u['location'],
                    })
                    break
        _check_field(metric.lower(), metric, metric_sightings)

    return cross_conflicts


def analyze_rfp_bundle(
    sources: list[str | Path],
    *,
    bundle_name: str | None = None,
) -> dict[str, Any]:
    """Ingest a multi-file RFP bundle, preserve provenance, merge REQ-IDs, and detect cross-doc conflicts."""
    if not isinstance(sources, (list, tuple)) or not sources:
        raise ValueError('sources must be a non-empty list of RFP file paths or sources')

    all_units: list[dict[str, Any]] = []
    all_tables: list[dict[str, Any]] = []
    all_scanned_pages: list[dict[str, Any]] = []
    all_warnings: list[dict[str, Any]] = []
    doc_records: list[dict[str, Any]] = []
    seen_labels: dict[str, int] = {}
    seen_source_ids: set[str] = set()
    submission_deadlines: list[dict[str, Any]] = []

    for idx, src in enumerate(sources, 1):
        base_label, units, tables, meta = _coerce_rfp_source_ex(src, None)
        occ = seen_labels.get(base_label, 0) + 1
        seen_labels[base_label] = occ
        doc_label = base_label if occ == 1 else f'{base_label}#{occ}'

        doc_units: list[dict[str, Any]] = []
        for u_idx, u in enumerate(units, 1):
            u_copy = dict(u)
            sid = str(u_copy.get('source_id', ''))
            if not sid or sid in seen_source_ids:
                sid = _make_source_id(doc_label, str(u_copy.get('location', u_idx)), len(all_units) + u_idx)
            seen_source_ids.add(sid)
            u_copy['source_id'] = sid
            u_copy['source_file'] = doc_label
            u_copy['doc_index'] = idx
            doc_units.append(u_copy)
            all_units.append(u_copy)

        for tbl in tables:
            t_copy = dict(tbl)
            t_copy['source_file'] = doc_label
            t_copy['doc_index'] = idx
            all_tables.append(t_copy)

        if meta.get('scanned_pages'):
            for pno in meta['scanned_pages']:
                all_scanned_pages.append({'source_file': doc_label, 'page': pno})
        all_warnings.extend(meta.get('warnings', []))

        overview = _extract_project_overview(doc_units)
        deadline_val, deadline_unit = _extract_submission_deadline(doc_units)
        if deadline_val:
            submission_deadlines.append({
                'source_file': doc_label,
                'deadline': deadline_val,
                'source_id': deadline_unit['source_id'] if deadline_unit else '',
            })

        doc_records.append({
            'doc_index': idx,
            'source_name': doc_label,
            'unit_count': len(doc_units),
            'table_count': len(tables),
            'scanned_pages': list(meta.get('scanned_pages', [])),
            'ocr_required': bool(meta.get('ocr_required', False)),
            'project_overview': overview,
            'submission_deadline': deadline_val,
            'units': doc_units,
        })

    flat_scanned_pages = [item['page'] for item in all_scanned_pages]
    ocr_required = any(d['ocr_required'] for d in doc_records)
    payload = _build_analysis_payload(
        schema='apex-rfp-bundle-analysis-v1',
        label=bundle_name or ' + '.join(d['source_name'] for d in doc_records[:3]),
        units=all_units,
        tables=all_tables,
        scanned_pages=flat_scanned_pages,
        ocr_required=ocr_required,
        warnings=all_warnings,
    )

    cross_doc_conflicts = _detect_cross_doc_conflicts(doc_records)
    cross_metrics = {c['metric'] for c in cross_doc_conflicts}
    # Replace generic same-metric NUMERIC_CONFLICT with richer CROSS_DOC_CONFLICT when cross-doc applies
    filtered_conflicts = [
        c for c in payload['conflicts']
        if not (c.get('type') == 'NUMERIC_CONFLICT' and c.get('metric') in cross_metrics)
    ]
    filtered_conflicts.extend(cross_doc_conflicts)
    payload['conflicts'] = filtered_conflicts
    payload['cross_doc_conflicts'] = cross_doc_conflicts
    payload['bundle_name'] = bundle_name or payload['source_name']
    payload['document_count'] = len(doc_records)
    payload['scanned_page_details'] = all_scanned_pages
    payload['submission_deadlines'] = submission_deadlines
    payload['documents'] = [
        {k: v for k, v in d.items() if k != 'units'}
        for d in doc_records
    ]
    return payload


def _write_lf_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    normalized = text.replace('\r\n', '\n').replace('\r', '\n')
    with path.open('w', encoding='utf-8', newline='\n') as fh:
        fh.write(normalized)


def generate_prebid_inquiry_sheet(
    rfp_analysis: dict[str, Any],
    out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Generate submission-ready 발주기관 사전질의서 from omissions, conflicts, ambiguities, and unspecified weights."""
    if not isinstance(rfp_analysis, dict):
        raise ValueError('rfp_analysis dict is required')

    overview = rfp_analysis.get('project_overview', {}) if isinstance(rfp_analysis.get('project_overview'), dict) else {}
    project_name = _clean_korean_copy(
        str(overview.get('project_name') or rfp_analysis.get('bundle_name') or rfp_analysis.get('source_name') or '미지정 사업')
    )

    inquiries: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str]] = set()

    def _add_inquiry(
        *,
        category: str,
        priority: str,
        section_ref: str,
        source_id: str,
        issue_summary: str,
        inquiry_question: str,
        proposed_baseline: str,
    ) -> None:
        dedup_key = (category, norm(issue_summary))
        if dedup_key in seen_keys:
            return
        seen_keys.add(dedup_key)
        inquiries.append({
            'inquiry_id': f'INQ-{len(inquiries) + 1:03d}',
            'category': _clean_korean_copy(category),
            'priority': priority.upper(),
            'section_ref': _clean_korean_copy(section_ref),
            'source_id': source_id,
            'issue_summary': _clean_korean_copy(issue_summary),
            'inquiry_question': _clean_korean_copy(inquiry_question),
            'proposed_baseline': _clean_korean_copy(proposed_baseline),
            'agency_reply': '',
            'status': '질의대상',
        })

    # 1. Cross-doc and numeric conflicts (prioritize CROSS_DOC_CONFLICT)
    combined_conflicts: list[dict[str, Any]] = []
    combined_conflicts.extend(rfp_analysis.get('cross_doc_conflicts', []) or [])
    combined_conflicts.extend(rfp_analysis.get('conflicts', []) or [])
    for c in combined_conflicts:
        ctype = str(c.get('type', 'NUMERIC_CONFLICT'))
        metric = str(c.get('metric', c.get('field', '주요 조건')))
        vals = [str(v) for v in c.get('values', []) if str(v).strip()]
        sids = [str(s) for s in c.get('source_ids', []) if str(s).strip()]
        docs = c.get('documents', [])
        if ctype == 'CROSS_DOC_CONFLICT' or docs:
            doc_ref = ', '.join(f'{d.get("source_file", "")}({d.get("value", "")})' for d in docs) if docs else ', '.join(vals)
            _add_inquiry(
                category='문서간상충',
                priority='HIGH',
                section_ref=f'문서간 비교 ({metric})',
                source_id=', '.join(sids[:4]),
                issue_summary=c.get('description') or f'문서 간 {metric} 값이 상이함: {doc_ref}',
                inquiry_question=f'제안요청서 및 관련 문서 간 {metric} 기재 사항({", ".join(vals)})이 상이합니다. 최종 우선 적용 기준을 확인 요청드립니다.',
                proposed_baseline=f'발주기관 회신 전까지 보수적 기준(최신 공고문 또는 엄격 수치) 기준으로 검토 진행 예정',
            )
        else:
            _add_inquiry(
                category='수치상충',
                priority='HIGH',
                section_ref=f'문서 내 수치 비교 ({metric})',
                source_id=', '.join(sids[:4]),
                issue_summary=c.get('description') or f'문서 내 {metric} 수치가 상이함 ({", ".join(vals)})',
                inquiry_question=f'동일 사업 문서 내 {metric} 기준이 {", ".join(vals)}로 상이하게 기재되어 있습니다. 실제 준수 목표 기준을 확인 요청드립니다.',
                proposed_baseline=f'발주기관 회신 전까지 보다 엄격한 성능 및 복구 기준을 가정하여 아키텍처 검토 예정',
            )

    # 2. Unspecified evaluation weights
    eval_criteria = rfp_analysis.get('evaluation_criteria', []) or []
    unspec_evals = [c for c in eval_criteria if not c.get('weight_specified') or c.get('weight') is None]
    if unspec_evals:
        names = ', '.join(str(c.get('name', '')) for c in unspec_evals[:8] if str(c.get('name', '')).strip())
        eval_sids = ', '.join(str(c.get('source_id', '')) for c in unspec_evals[:4] if c.get('source_id'))
        _add_inquiry(
            category='배점미명시',
            priority='HIGH',
            section_ref='평가기준 및 배점',
            source_id=eval_sids,
            issue_summary=f'평가항목({names})의 세부 배점이 RFP에 명시되지 않음',
            inquiry_question=f'평가항목({names})별 세부 배점 및 정성/정량 평가 기준표 공개 여부를 확인 요청드립니다.',
            proposed_baseline='세부 배점 회신 전까지 임의 가중치 추정을 배제하고 전 평가항목 균형 대응으로 준비 예정',
        )

    # 3. Omissions
    for om in rfp_analysis.get('omissions', []) or []:
        field = str(om.get('field', ''))
        domain = str(om.get('domain', 'general'))
        sev = str(om.get('severity', 'MEDIUM')).upper()
        msg = str(om.get('message', ''))
        if field == 'weights' and unspec_evals:
            continue
        if field == 'scanned_pages':
            _add_inquiry(
                category='누락사항',
                priority='HIGH',
                section_ref='문서 판독 (OCR)',
                source_id='',
                issue_summary=msg or '이미지 전용 스캔 PDF 페이지 포함으로 텍스트 추출 불완전',
                inquiry_question='원본 공고 또는 제안요청서의 편집 가능한 원문 파일(HWPX, DOCX 또는 텍스트 검색 가능 PDF) 제공 가능 여부를 확인 요청드립니다.',
                proposed_baseline='원본 텍스트 파일 수령 전까지 OCR 판독 결과 대조 및 오인식 검수 병행 예정',
            )
        else:
            _add_inquiry(
                category='누락사항',
                priority=sev if sev in ('HIGH', 'MEDIUM', 'LOW') else 'MEDIUM',
                section_ref=domain,
                source_id='',
                issue_summary=msg or f'{domain} 영역 필수 정보({field}) 미확인',
                inquiry_question=f'{msg}. 해당 항목의 공식 적용 기준 및 세부 안내 사항을 확인 요청드립니다.',
                proposed_baseline='발주기관 공식 회신 수령 후 제안서 및 과업 이행 계획에 즉시 반영 예정',
            )

    # 4. Ambiguities
    for amb in rfp_analysis.get('ambiguities', []) or []:
        term = str(amb.get('term', ''))
        loc = str(amb.get('location', ''))
        sid = str(amb.get('source_id', ''))
        txt = str(amb.get('text', ''))
        excerpt = txt[:80] + ('...' if len(txt) > 80 else '')
        _add_inquiry(
            category='모호기준',
            priority='MEDIUM',
            section_ref=loc or '세부요건',
            source_id=sid,
            issue_summary=f'모호 표현("{term}") 포함: {excerpt}',
            inquiry_question=f'"{excerpt}" 문구 중 "{term}"에 해당하는 정량적 인수 및 완료 판정 기준을 확인 요청드립니다.',
            proposed_baseline='발주기관 회신 전까지 객관적 시험 지표 및 산출물 승인 기준을 구체화하여 제안 예정',
        )

    by_category = dict(collections.Counter(item['category'] for item in inquiries))
    by_priority = {p: sum(1 for item in inquiries if item['priority'] == p) for p in ('HIGH', 'MEDIUM', 'LOW')}

    output_files: dict[str, str] = {}
    result: dict[str, Any] = {
        'schema': 'apex-prebid-inquiry-sheet-v1',
        'project_name': project_name,
        'total_inquiries': len(inquiries),
        'by_category': by_category,
        'by_priority': by_priority,
        'has_cross_doc_conflicts': any(i['category'] == '문서간상충' for i in inquiries),
        'has_unspecified_weights': any(i['category'] == '배점미명시' for i in inquiries),
        'inquiries': inquiries,
        'output_files': output_files,
    }

    if out_dir is not None:
        out_path = Path(out_dir)
        out_path.mkdir(parents=True, exist_ok=True)
        xlsx_path = out_path / 'prebid_inquiry_sheet.xlsx'
        md_path = out_path / 'prebid_inquiry_sheet.md'
        json_path = out_path / 'prebid_inquiry_sheet.json'

        output_files['xlsx'] = str(xlsx_path)
        output_files['md'] = str(md_path)
        output_files['json'] = str(json_path)

        # Write Markdown
        md_lines = [
            f'# 발주기관 사전질의서: {project_name}',
            '',
            f'- 총 질의 건수: {len(inquiries)}건',
            f'- 우선순위 분포: HIGH {by_priority["HIGH"]}건, MEDIUM {by_priority["MEDIUM"]}건, LOW {by_priority["LOW"]}건',
            '',
            '| 질의번호 | 구분 | 우선순위 | 관련 근거 | 출처 ID | 현안 요약 | 질의 내용 | 제안사 검토 의견 | 발주기관 회신 |',
            '| --- | --- | --- | --- | --- | --- | --- | --- | --- |',
        ]
        for item in inquiries:
            row_cells = [
                item['inquiry_id'],
                item['category'],
                item['priority'],
                item['section_ref'],
                item['source_id'] or '-',
                item['issue_summary'],
                item['inquiry_question'],
                item['proposed_baseline'],
                item['agency_reply'] or '',
            ]
            escaped = [c.replace('|', '/').replace('\n', ' ') for c in row_cells]
            md_lines.append('| ' + ' | '.join(escaped) + ' |')
        _write_lf_text(md_path, '\n'.join(md_lines) + '\n')

        # Write styled Excel workbook with =COUNTA and =COUNTIF formulas
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '사전질의서'
        ws.views.sheetView[0].showGridLines = True

        navy_fill = PatternFill('solid', fgColor='1B365D')
        sub_fill = PatternFill('solid', fgColor='E8EEF5')
        zebra_fill = PatternFill('solid', fgColor='F7F9FC')
        white_fill = PatternFill('solid', fgColor='FFFFFF')
        high_fill = PatternFill('solid', fgColor='FDE8E8')
        med_fill = PatternFill('solid', fgColor='FEF3C7')
        thin_side = Side(style='thin', color='CBD5E1')
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.merge_cells('A1:J1')
        ws['A1'] = f'발주기관 사전질의서 ({project_name})'
        ws['A1'].font = Font(name='Malgun Gothic', size=14, bold=True, color='FFFFFF')
        ws['A1'].fill = navy_fill
        ws['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[1].height = 28

        start_row = 8
        data_start = start_row + 1
        data_end = max(data_start, start_row + len(inquiries))

        summary_rows = [
            ('총 질의 건수', f'=COUNTA(A{data_start}:A{data_end})', 'HIGH 우선순위', f'=COUNTIF(C{data_start}:C{data_end},"HIGH")', '문서간상충', f'=COUNTIF(B{data_start}:B{data_end},"문서간상충")'),
            ('누락사항', f'=COUNTIF(B{data_start}:B{data_end},"누락사항")', 'MEDIUM 우선순위', f'=COUNTIF(C{data_start}:C{data_end},"MEDIUM")', '수치상충', f'=COUNTIF(B{data_start}:B{data_end},"수치상충")'),
            ('모호기준', f'=COUNTIF(B{data_start}:B{data_end},"모호기준")', 'LOW 우선순위', f'=COUNTIF(C{data_start}:C{data_end},"LOW")', '배점미명시', f'=COUNTIF(B{data_start}:B{data_end},"배점미명시")'),
        ]
        for offset, srow in enumerate(summary_rows):
            r_no = 3 + offset
            ws.row_dimensions[r_no].height = 20
            pairs = [(1, 2, srow[0], srow[1]), (3, 4, srow[2], srow[3]), (5, 6, srow[4], srow[5])]
            for lbl_col, val_col, lbl, formula in pairs:
                lc = ws.cell(row=r_no, column=lbl_col, value=lbl)
                vc = ws.cell(row=r_no, column=val_col, value=formula)
                lc.font = Font(name='Malgun Gothic', size=10, bold=True, color='1E293B')
                lc.fill = sub_fill
                lc.border = cell_border
                lc.alignment = Alignment(horizontal='left', vertical='center')
                vc.font = Font(name='Malgun Gothic', size=10, bold=True, color='0F172A')
                vc.fill = white_fill
                vc.border = cell_border
                vc.alignment = Alignment(horizontal='center', vertical='center')

        headers = ['질의번호', '구분', '우선순위', '관련 근거', '출처 ID', '현안 요약', '질의 내용', '제안사 검토 의견', '발주기관 회신', '상태']
        ws.row_dimensions[start_row].height = 24
        for col_idx, h in enumerate(headers, 1):
            c = ws.cell(row=start_row, column=col_idx, value=h)
            c.font = Font(name='Malgun Gothic', size=10, bold=True, color='FFFFFF')
            c.fill = navy_fill
            c.border = cell_border
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        for idx, item in enumerate(inquiries):
            r_no = data_start + idx
            row_vals = [
                item['inquiry_id'],
                item['category'],
                item['priority'],
                item['section_ref'],
                item['source_id'],
                item['issue_summary'],
                item['inquiry_question'],
                item['proposed_baseline'],
                item['agency_reply'],
                item['status'],
            ]
            row_fill = zebra_fill if idx % 2 == 1 else white_fill
            ws.row_dimensions[r_no].height = 36
            for col_idx, val in enumerate(row_vals, 1):
                c = ws.cell(row=r_no, column=col_idx, value=val)
                c.font = Font(name='Malgun Gothic', size=9, color='0F172A')
                c.border = cell_border
                if col_idx == 3 and val == 'HIGH':
                    c.fill = high_fill
                    c.font = Font(name='Malgun Gothic', size=9, bold=True, color='991B1B')
                elif col_idx == 3 and val == 'MEDIUM':
                    c.fill = med_fill
                    c.font = Font(name='Malgun Gothic', size=9, bold=True, color='92400E')
                else:
                    c.fill = row_fill
                horiz = 'center' if col_idx in (1, 2, 3, 10) else 'left'
                c.alignment = Alignment(horizontal=horiz, vertical='center', wrap_text=True)

        col_widths = [12, 14, 12, 22, 18, 36, 46, 38, 26, 12]
        for col_idx, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = f'A{data_start}'
        ws.auto_filter.ref = f'A{start_row}:J{data_end}'
        wb.save(xlsx_path)

        # Write JSON last so output_files is complete
        _write_lf_text(json_path, json.dumps(result, ensure_ascii=False, indent=2) + '\n')

    return result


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
                    'mandatory': bool(_MANDATORY_RE.search(clause)) or (bool(req.get('mandatory', False)) and not bool(_OPTIONAL_RE.search(clause))),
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
    eval_summary = rfp_analysis.get('evaluation_summary', {}) if isinstance(rfp_analysis.get('evaluation_summary'), dict) else {}
    declared_total = eval_summary.get('declared_total_weight')

    leaf_raw_criteria = [c for c in raw_criteria if not c.get('is_subtotal')]
    if not leaf_raw_criteria:
        leaf_raw_criteria = raw_criteria
    verified_weights = [c for c in leaf_raw_criteria if c.get('weight_specified') and c.get('weight') is not None]
    all_have_weights = bool(leaf_raw_criteria) and len(verified_weights) == len(leaf_raw_criteria)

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
                    'raw_score': 'UNSPECIFIED_IN_RFP',
                    'converted_weight': 'UNSPECIFIED_IN_RFP',
                    'weight_specified': False,
                    'is_subtotal': bool(c.get('is_subtotal', False)),
                    'parent_name': _clean_korean_copy(str(c.get('parent_name', ''))),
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
                'weight_reconciliation_status': 'UNSPECIFIED_IN_RFP',
                'source_verified': False,
                'demo_mode': False,
                'hypothetical_weights_used': False,
                'total_weight': 'UNSPECIFIED_IN_RFP',
                'leaf_weight_sum': 'UNSPECIFIED_IN_RFP',
                'raw_total_weight': 'UNSPECIFIED_IN_RFP',
                'converted_total_weight': 'UNSPECIFIED_IN_RFP',
                'declared_total_weight': declared_total,
                'subtotal_count': sum(1 for c in mapped_unspecified if c.get('is_subtotal')),
                'leaf_criteria_count': sum(1 for c in mapped_unspecified if not c.get('is_subtotal')),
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
                'raw_score': demo_weight,
                'converted_weight': demo_weight,
                'weight_specified': False,
                'is_subtotal': bool(c.get('is_subtotal', False)),
                'parent_name': _clean_korean_copy(str(c.get('parent_name', ''))),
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
            'weight_reconciliation_status': 'UNSPECIFIED_IN_RFP',
            'source_verified': False,
            'demo_mode': True,
            'hypothetical_weights_used': True,
            'total_weight': round(sum(x['weight'] for x in demo_criteria), 2),
            'leaf_weight_sum': round(sum(x['weight'] for x in demo_criteria), 2),
            'raw_total_weight': round(sum(x['raw_score'] for x in demo_criteria), 2),
            'converted_total_weight': round(sum(x['converted_weight'] for x in demo_criteria), 2),
            'declared_total_weight': declared_total,
            'subtotal_count': 0,
            'leaf_criteria_count': len(demo_criteria),
            'criteria_count': len(demo_criteria),
            'criteria': demo_criteria,
            'errors': [],
        }

    total_weight = sum(float(c['weight']) for c in verified_weights)
    raw_total_weight = sum(
        float(c['raw_score']) if c.get('raw_score') is not None else float(c['weight'])
        for c in verified_weights
    )
    converted_total_weight = sum(
        float(c['converted_weight']) if c.get('converted_weight') is not None else float(c['weight'])
        for c in verified_weights
    )
    mapped: list[dict[str, Any]] = []
    errors: list[str] = []
    if not all_have_weights:
        errors.append('일부 평가항목의 배점이 RFP에 명시되지 않아 해당 항목을 UNSPECIFIED_IN_RFP로 표시함')

    # Reconcile leaf sum against declared total and parent subtotals
    parent_declared: dict[str, float] = {}
    parent_leaf_raw: dict[str, float] = collections.defaultdict(float)
    parent_leaf_conv: dict[str, float] = collections.defaultdict(float)
    for c in raw_criteria:
        if c.get('is_subtotal') and c.get('weight_specified') and c.get('weight') is not None:
            parent_declared[str(c.get('name', ''))] = float(c['weight'])
        elif not c.get('is_subtotal') and c.get('parent_name'):
            pname = str(c['parent_name'])
            if c.get('parent_declared_weight') is not None:
                parent_declared.setdefault(pname, float(c['parent_declared_weight']))
            if c.get('weight_specified') and c.get('weight') is not None:
                r_val = float(c['raw_score']) if c.get('raw_score') is not None else float(c['weight'])
                c_val = float(c['converted_weight']) if c.get('converted_weight') is not None else float(c['weight'])
                parent_leaf_raw[pname] += r_val
                parent_leaf_conv[pname] += c_val

    reconcile_mismatch = False
    if declared_total is not None:
        dec_f = float(declared_total)
        if not (
            abs(total_weight - dec_f) <= 0.05
            or abs(raw_total_weight - dec_f) <= 0.05
            or abs(converted_total_weight - dec_f) <= 0.05
        ):
            reconcile_mismatch = True
            errors.append(
                _clean_korean_copy(
                    f'평가항목 세부 배점 합계({round(total_weight, 2)})가 RFP 명시 총점({round(dec_f, 2)})과 일치하지 않음 (MISMATCH_BLOCKED)'
                )
            )
    for pname, p_expected in parent_declared.items():
        if pname in parent_leaf_raw:
            if not (
                abs(parent_leaf_raw[pname] - p_expected) <= 0.05
                or abs(parent_leaf_conv[pname] - p_expected) <= 0.05
            ):
                reconcile_mismatch = True
                errors.append(
                    _clean_korean_copy(
                        f'평가부문({pname}) 소계({round(p_expected, 2)})와 하위 항목 합계({round(parent_leaf_raw[pname], 2)})가 일치하지 않음 (MISMATCH_BLOCKED)'
                    )
                )

    weight_reconciliation_status = 'MISMATCH_BLOCKED' if reconcile_mismatch else 'RECONCILED'

    for c in raw_criteria:
        cname = _clean_korean_copy(str(c.get('name', '')))
        cat = str(c.get('category', '미분류'))
        is_sub = bool(c.get('is_subtotal', False))
        w = float(c['weight']) if c.get('weight_specified') and c.get('weight') is not None else None
        raw_sc = float(c['raw_score']) if c.get('raw_score') is not None else w
        conv_w = float(c['converted_weight']) if c.get('converted_weight') is not None else w
        keywords = [kw for kw in re.split(r'[\s,/]+', cname) if len(kw) >= 2]
        linked_reqs = [
            r['req_id'] for r in reqs
            if any(kw in f'{r.get("name", "")} {r.get("definition", "")} {r.get("section", "")}' for kw in keywords)
        ]

        if w is not None and total_weight > 0:
            share = round((w / total_weight) * 100.0, 2)
            if is_sub:
                depth_alloc: Any = {
                    'weight_share_pct': share,
                    'is_subtotal': True,
                    'recommended_depth_level': 'SUBTOTAL_PARENT',
                }
            else:
                depth_level = 'HIGH' if share >= 20.0 else 'MEDIUM' if share >= 10.0 else 'STANDARD'
                depth_alloc = {
                    'weight_share_pct': share,
                    'recommended_depth_level': depth_level,
                    'relative_effort_multiplier': round(share / (100.0 / max(1, len(leaf_raw_criteria))), 2),
                }
        else:
            depth_alloc = 'UNSPECIFIED_IN_RFP'

        req_note = f' (연계 요구사항: {", ".join(linked_reqs[:6])})' if linked_reqs else ''
        mapped.append({
            'id': c.get('id', f'EVAL-{len(mapped) + 1:03d}'),
            'name': cname,
            'category': cat,
            'weight': w if w is not None else 'UNSPECIFIED_IN_RFP',
            'raw_score': raw_sc if raw_sc is not None else 'UNSPECIFIED_IN_RFP',
            'converted_weight': conv_w if conv_w is not None else 'UNSPECIFIED_IN_RFP',
            'weight_specified': w is not None,
            'is_subtotal': is_sub,
            'parent_name': _clean_korean_copy(str(c.get('parent_name', ''))),
            'source_verified': (w is not None) and (not reconcile_mismatch),
            'method': _clean_korean_copy(str(c.get('method', ''))),
            'linked_req_ids': linked_reqs,
            'evaluator_questions': _evaluator_questions_for_criterion(cname, cat),
            'response_plan': _clean_korean_copy(
                f'{cname} 항목에 대해 실행 절차, 기술 검증 근거, 정량 성과 지표를 중심으로 대응함{req_note}'
            ),
            'depth_allocation': depth_alloc,
            'source_id': c.get('source_id', ''),
        })

    if reconcile_mismatch:
        status_str = 'WEIGHT_MISMATCH_BLOCKED'
        source_verified = False
    elif all_have_weights:
        status_str = 'VERIFIED_RFP_WEIGHTS'
        source_verified = True
    else:
        status_str = 'PARTIAL_UNSPECIFIED_WEIGHTS'
        source_verified = False

    return {
        'schema': 'apex-evaluation-intel-v1',
        'status': status_str,
        'weight_reconciliation_status': weight_reconciliation_status,
        'source_verified': source_verified,
        'demo_mode': demo_mode,
        'hypothetical_weights_used': False,
        'total_weight': round(total_weight, 2),
        'leaf_weight_sum': round(total_weight, 2),
        'raw_total_weight': round(raw_total_weight, 2),
        'converted_total_weight': round(converted_total_weight, 2),
        'declared_total_weight': declared_total,
        'subtotal_count': sum(1 for c in mapped if c.get('is_subtotal')),
        'leaf_criteria_count': sum(1 for c in mapped if not c.get('is_subtotal')),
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

    # 2b. Active enforcement of RFP page limit & presentation duration limit
    max_pages = guide.get('max_pages')
    max_pres_min = guide.get('max_presentation_minutes')
    volume_limit_ok = True
    presentation_time_ok = True

    plan_pages = plan.get('page_count')
    if max_pages is not None and plan_pages is not None:
        if float(plan_pages) > float(max_pages):
            volume_limit_ok = False
            violations.append({
                'code': 'VOLUME_LIMIT_EXCEEDED',
                'message': f'제안서 분량({plan_pages}쪽)이 RFP 제한({max_pages}쪽 이내)을 초과함',
            })

    plan_duration = plan.get('duration_min') if 'duration_min' in plan else plan.get('presentation_minutes')
    if max_pres_min is not None and plan_duration is not None:
        if float(plan_duration) > float(max_pres_min):
            presentation_time_ok = False
            violations.append({
                'code': 'PRESENTATION_TIME_EXCEEDED',
                'message': f'발표 시간({plan_duration}분)이 RFP 제한({max_pres_min}분 이내)을 초과함',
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
        'max_pages': max_pages,
        'max_presentation_minutes': max_pres_min,
        'max_qa_minutes': guide.get('max_qa_minutes'),
        'paper_size': guide.get('paper_size'),
        'submission_formats': list(guide.get('submission_formats', [])),
        'format_requirements': guide.get('format_spec', []),
        'submission_requirements': guide.get('submission_method', []),
        'role_separation': role_separation,
        'violations': violations,
        'warnings': warnings,
        'checks': {
            'toc_priority_valid': toc_ok,
            'no_arbitrary_slide_cap': no_arbitrary_cap_ok,
            'volume_limit_valid': volume_limit_ok,
            'presentation_time_valid': presentation_time_ok,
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
