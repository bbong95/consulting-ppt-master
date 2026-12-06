"""APEX V7.1.0 P0-01/P0-02/P0-03 RFP Source Forensics Engine.

Provides exact structural extraction and reconciliation for:
- Vertical-card and tabular e-Gov requirements + summary count reconciliation (P0-01)
- Multi-page merged-cell evaluation hierarchy + technical(raw->converted)/price separation (P0-02)
- Structured bid constraints with parenthetical qualifiers and enforcement separation (P0-03)
"""
from __future__ import annotations

import collections
import re
from typing import Any

_SUMMARY_COUNT_COL_KEYWORDS = (
    '요구사항개수', '요구사항수', '요구사항수량', '개수', '건수', '수량', '항목수',
)
_REQ_ID_INLINE_RE = re.compile(r'\b([A-Z]{2,6}-\d{1,4})\b')
_PRINTED_PAGE_RE = re.compile(r'^-\s*(\d{1,4})\s*-$')
_SUBCOND_MARKER_RE = re.compile(r'([○❍•◦\-※*‣▪▫▸])')
_PARENT_WEIGHT_RE = re.compile(r'\(\s*(\d+(?:\.\d+)?)\s*(?:점|%)?\s*\)')


def _compact(text: Any) -> str:
    return re.sub(r'\s+', '', str(text or ''))


def _clean_ws(text: Any) -> str:
    return re.sub(r'\s+', ' ', str(text or '')).strip()


def _parse_number(text: Any) -> float | None:
    s = _clean_ws(text)
    if not s:
        return None
    m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(?:점|%|건|개)?', s)
    if m:
        return float(m.group(1))
    m2 = re.search(r'(\d+(?:\.\d+)?)\s*(?:점|%)', s)
    if m2:
        return float(m2.group(1))
    return None


def _parse_int_cell(text: Any) -> int | None:
    s = _compact(text)
    if s in ('', '-', '－', '–', '—', '해당없음', '없음', 'N/A'):
        return 0
    m = re.fullmatch(r'(\d{1,4})(?:건|개)?', s)
    return int(m.group(1)) if m else None


def _physical_page_from_location(loc: str) -> int | None:
    m = re.search(r'page:(\d+)', str(loc or ''))
    return int(m.group(1)) if m else None


def extract_printed_page_map(units: list[dict[str, Any]]) -> dict[int, int]:
    """Map PDF physical page number -> printed page number parsed from `- N -` headers/footers."""
    mapping: dict[int, int] = {}
    for u in units:
        if u.get('origin_type') == 'table':
            continue
        pno = _physical_page_from_location(str(u.get('location', '')))
        if pno is None or pno in mapping:
            continue
        txt = _clean_ws(u.get('text', ''))
        m = _PRINTED_PAGE_RE.match(txt)
        if m:
            mapping[pno] = int(m.group(1))
    return mapping


def parse_source_table(table_units: list[dict[str, Any]]) -> dict[str, Any]:
    """Normalize a sequence of table-row units into structured rows with physical/printed page metadata."""
    rows: list[list[str]] = []
    unit_refs: list[dict[str, Any]] = []
    for u in table_units:
        cells = u.get('cells')
        if isinstance(cells, list) and cells:
            clean_cells = [_clean_ws(c) for c in cells]
        else:
            t = _clean_ws(u.get('text', ''))
            clean_cells = [_clean_ws(p) for p in t.split('|')] if '|' in t else [t]
        rows.append(clean_cells)
        unit_refs.append(u)
    first = table_units[0] if table_units else {}
    return {
        'table_key': str(first.get('table_locator') or ''),
        'section': str(first.get('section') or ''),
        'physical_page': _physical_page_from_location(str(first.get('location', ''))),
        'rows': rows,
        'units': unit_refs,
    }


def merge_continued_table(tables: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Merge consecutive evaluation or header-matching tables across adjacent PDF pages."""
    if not tables:
        return []
    merged: list[dict[str, Any]] = []
    for tbl in tables:
        if not merged:
            merged.append(dict(tbl))
            continue
        prev = merged[-1]
        p_page = prev.get('end_page') or prev.get('physical_page')
        c_page = tbl.get('start_page') or tbl.get('physical_page')
        p_hdr = [_compact(h) for h in (prev.get('headers') or (prev.get('rows') or [[]])[0])]
        c_hdr = [_compact(h) for h in (tbl.get('headers') or (tbl.get('rows') or [[]])[0])]
        if p_page is not None and c_page == p_page + 1 and p_hdr and p_hdr == c_hdr:
            prev['rows'] = list(prev.get('rows', [])) + list((tbl.get('rows') or [])[1:])
            prev['end_page'] = c_page
            prev['merged_continuation'] = True
        else:
            merged.append(dict(tbl))
    return merged


def _split_deliverables(raw_val: str) -> list[str]:
    cleaned = _clean_ws(raw_val)
    if not cleaned or cleaned in ('-', '－', '없음', '해당없음'):
        return []
    parts = [p.strip(' .;') for p in re.split(r'\s*[,/]\s*|\n+', cleaned) if p.strip(' .;')]
    return parts


def _parse_subconditions(raw_val: str) -> list[str]:
    text = str(raw_val or '').strip()
    if not text:
        return []
    parts = re.split(r'(?=[○❍•◦※])', text)
    items = [_clean_ws(p) for p in parts if _clean_ws(p)]
    if len(items) <= 1:
        sub_parts = re.split(r'(?=(?:^|\s)[-*]\s+)', text)
        items = [_clean_ws(p) for p in sub_parts if _clean_ws(p)]
    return items


def _detect_card_label(cells: list[str]) -> tuple[str, str]:
    """Identify vertical-card row label and value even when col 0 is merged/omitted."""
    if not cells:
        return '', ''
    c0 = _compact(cells[0])
    # Exact 3-cell row: ['요구사항 상세설명', '정의', '...'] or ['요구사항 상세설명', '세부내용', '...']
    if c0 in ('요구사항상세설명', '상세설명', '요구사항내용') and len(cells) >= 2:
        c1 = _compact(cells[1])
        val = _clean_ws(' '.join(c for c in cells[2:] if c))
        if c1 in ('정의', '요구사항정의', '개요'):
            return 'definition', val
        if c1 in ('세부내용', '상세내용', '세부요구사항', '내용'):
            return 'details', val
        return 'details', _clean_ws(' '.join(c for c in cells[1:] if c))

    val = _clean_ws(' '.join(c for c in cells[1:] if c)) if len(cells) >= 2 else ''
    if c0 in ('요구사항분류', '분류', '요구사항구분'):
        return 'category', val
    if c0 in ('요구사항고유번호', '고유번호', '요구사항번호', '요구사항ID', '요구사항코드'):
        return 'req_id', val
    if c0 in ('요구사항명칭', '요구사항명', '명칭'):
        return 'name', val
    if c0 in ('정의', '요구사항정의'):
        return 'definition', val
    if c0 in ('세부내용', '상세내용', '세부요구사항', '세부조건'):
        return 'details', val
    if c0 in ('산출정보', '산출물', '관련산출물'):
        return 'deliverables', val
    if c0 in ('관련요구사항', '연계요구사항', '참조요구사항'):
        return 'related_reqs', val
    if c0 in ('요구사항출처', '출처', '근거'):
        return 'source_ref', val
    return '', _clean_ws(' '.join(c for c in cells if c))


def extract_summary_count_table(units: list[dict[str, Any]]) -> dict[str, Any]:
    """Extract requirement count summary tables (e.g. category -> count + declared total)."""
    by_tbl: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for u in units:
        if u.get('is_table_cell'):
            continue
        if u.get('origin_type') == 'table' or '|' in str(u.get('text', '')):
            tkey = str(u.get('table_locator') or '')
            if tkey:
                by_tbl[tkey].append(u)

    summary_title_present = any(
        any(k in _compact(u.get('text', '')) for k in ('요구사항요약표', '요구사항총괄표', 'SW요구사항요약표'))
        for u in units
        if u.get('origin_type') != 'table'
    )

    for tkey, t_units in by_tbl.items():
        parsed = parse_source_table(t_units)
        rows = parsed['rows']
        if len(rows) < 2:
            continue
        hdr_compact = [_compact(c) for c in rows[0]]
        count_col: int | None = None
        for idx, hc in enumerate(hdr_compact):
            if any(k in hc for k in _SUMMARY_COUNT_COL_KEYWORDS):
                count_col = idx
                break
        if count_col is None:
            continue

        # Must also have a total row or category names like '요구사항' or '제약사항'
        has_req_cats = any(
            any(k in _compact(c) for k in ('요구사항', '제약사항', '합계', '총계'))
            for r in rows[1:]
            for c in r
        )
        if not has_req_cats:
            continue

        category_counts: dict[str, int] = {}
        declared_total: int | None = None
        source_ids: list[str] = [str(u.get('source_id', '')) for u in t_units if u.get('source_id')]

        for r_idx, r in enumerate(rows[1:], 1):
            if not r:
                continue
            row_compact = [_compact(c) for c in r]
            if any(rc in ('합계', '총계', '계', 'total') for rc in row_compact):
                # Last numeric cell is total
                for c in reversed(r):
                    iv = _parse_int_cell(c)
                    if iv is not None and iv > 0:
                        declared_total = iv
                        break
                continue
            # Skip subheader rows (e.g. '정보화전략 계획수립사업 | 소프트웨어 개발사업')
            if any('사업' in _compact(c) and '요구사항' not in _compact(c) for c in r) and _parse_int_cell(r[-1]) is None:
                continue

            # Find category label from rightmost category column before count cell
            cat_label = ''
            for c in reversed(r[:-1]):
                cc = _compact(c)
                if any(k in cc for k in ('요구사항', '제약사항')) and '요구사항정의단계' not in cc and '분석및도출' not in cc:
                    cat_label = _clean_ws(c)
                    break
            if not cat_label:
                continue
            cnt_val = _parse_int_cell(r[-1])
            if cnt_val is not None:
                category_counts[cat_label] = cnt_val

        if category_counts:
            computed_sum = sum(category_counts.values())
            if declared_total is None:
                declared_total = computed_sum
            return {
                'has_summary_table': True,
                'table_locator': tkey,
                'physical_page': parsed['physical_page'],
                'category_counts': category_counts,
                'declared_total': declared_total,
                'computed_sum': computed_sum,
                'source_ids': source_ids,
                'unparsed_summary_detected': False,
            }

    return {
        'has_summary_table': False,
        'table_locator': None,
        'physical_page': None,
        'category_counts': {},
        'declared_total': 0,
        'computed_sum': 0,
        'source_ids': [],
        'unparsed_summary_detected': summary_title_present,
    }


def extract_vertical_card_requirements(
    units: list[dict[str, Any]],
    req_id_re: re.Pattern[str],
    *,
    printed_page_map: dict[int, int] | None = None,
) -> list[dict[str, Any]]:
    """Extract e-Gov vertical requirement card tables cleanly across page breaks."""
    pmap = printed_page_map if printed_page_map is not None else extract_printed_page_map(units)
    cards: list[dict[str, Any]] = []
    pending_category = ''
    active_card: dict[str, Any] | None = None
    active_field = ''
    in_card_region = False

    # Detect whether document actually uses vertical requirement cards
    has_cards = any(
        _compact((u.get('cells') or [''])[0]) in ('요구사항고유번호', '고유번호')
        for u in units
        if u.get('origin_type') == 'table' and not u.get('is_table_cell')
    )
    if not has_cards:
        return []

    for u in units:
        if u.get('is_table_cell'):
            continue
        if u.get('origin_type') != 'table':
            # Non-table section heading like '5. 제안서 작성 요령' exits the card region
            sec = str(u.get('section', ''))
            txt = _clean_ws(u.get('text', ''))
            if active_card is not None and any(k in txt for k in ('제안서 작성', '안내 사항', '제안서 평가')):
                active_card = None
                in_card_region = False
            continue

        cells = u.get('cells')
        if not isinstance(cells, list) or not cells:
            t = _clean_ws(u.get('text', ''))
            cells = [_clean_ws(p) for p in t.split('|')] if '|' in t else [t]
        cells = [_clean_ws(c) for c in cells]

        lbl, val = _detect_card_label(cells)
        loc = str(u.get('location', ''))
        phys_p = _physical_page_from_location(loc)
        prt_p = pmap.get(phys_p) if phys_p is not None else None
        sid = str(u.get('source_id', ''))

        if lbl == 'category':
            pending_category = val
            in_card_region = True
            # Note: sometimes a new card's category row begins immediately after the prior card
            continue

        if lbl == 'req_id':
            m = req_id_re.search(val) or _REQ_ID_INLINE_RE.search(val)
            if not m:
                continue
            rid = m.group(1)
            in_card_region = True
            card = {
                'req_id': rid,
                'family': rid.split('-', 1)[0],
                'category': pending_category or str(u.get('section', '')),
                'name': rid,
                'definition': '',
                'details': [],
                'sub_conditions': [],
                'deliverables': [],
                'related_reqs': [],
                'source_ref': '',
                'verification_methods': [],
                'mandatory': False,
                'source_id': sid,
                'section': str(u.get('section', '')),
                'location': loc,
                'physical_page': phys_p,
                'printed_page': prt_p,
                'origin_type': 'table',
                'merged_source_ids': [sid] if sid else [],
                'raw_card_rows': [{'label': 'req_id', 'value': val, 'location': loc, 'source_id': sid}],
            }
            if u.get('source_file'):
                card['source_file'] = u['source_file']
                card['source_files'] = [u['source_file']]
            cards.append(card)
            active_card = card
            active_field = 'req_id'
            continue

        if active_card is None or not in_card_region:
            continue

        # Stop attaching if we clearly entered an unrelated table (e.g. evaluation table)
        if any(_compact(c) in ('평가항목', '세부평가항목', '배점', '평가부문') for c in cells):
            active_card = None
            in_card_region = False
            continue

        if sid and sid not in active_card['merged_source_ids']:
            active_card['merged_source_ids'].append(sid)

        if lbl == 'name':
            if val:
                active_card['name'] = val[:120]
            active_field = 'name'
        elif lbl == 'definition':
            if val:
                active_card['definition'] = (active_card['definition'] + ' ' + val).strip() if active_card['definition'] else val
            active_field = 'definition'
        elif lbl == 'details':
            if val:
                active_card['details'].append({
                    'text': val,
                    'source_id': sid,
                    'section': str(u.get('section', '')),
                    'location': loc,
                    'physical_page': phys_p,
                    'printed_page': prt_p,
                    'origin_type': 'table',
                })
                active_card['sub_conditions'].extend(_parse_subconditions(val))
            active_field = 'details'
        elif lbl == 'deliverables':
            for d_item in _split_deliverables(val):
                if d_item not in active_card['deliverables']:
                    active_card['deliverables'].append(d_item)
            active_field = 'deliverables'
        elif lbl == 'related_reqs':
            if val:
                active_card['related_reqs'].append(val)
            active_field = 'related_reqs'
        elif lbl == 'source_ref':
            if val:
                active_card['source_ref'] = (active_card['source_ref'] + ' ' + val).strip()
            active_field = 'source_ref'
        else:
            # Multi-page continuation row (e.g. p.34 row:1 '방안 검토 지원' continuing details from p.33)
            cont_text = _clean_ws(' '.join(c for c in cells if c))
            if cont_text:
                if active_field in ('details', 'definition', '') or cont_text.startswith(('○', '❍', '-', '※', '*', '·')):
                    active_card['details'].append({
                        'text': cont_text,
                        'source_id': sid,
                        'section': str(u.get('section', '')),
                        'location': loc,
                        'physical_page': phys_p,
                        'printed_page': prt_p,
                        'origin_type': 'table',
                        'continuation': True,
                    })
                    active_card['sub_conditions'].extend(_parse_subconditions(cont_text))
                elif active_field == 'deliverables':
                    for d_item in _split_deliverables(cont_text):
                        if d_item not in active_card['deliverables']:
                            active_card['deliverables'].append(d_item)
                elif active_field == 'source_ref':
                    active_card['source_ref'] = (active_card['source_ref'] + ' ' + cont_text).strip()

        active_card['raw_card_rows'].append({'label': lbl or f'cont:{active_field}', 'value': val, 'location': loc, 'source_id': sid})

    # Post-process mandatory, verification methods, and NOT_SPECIFIED defaults
    for card in cards:
        joined = ' '.join(
            [card['name'], card['definition']] + [d['text'] for d in card['details']]
        )
        if re.search(r'(?:하여야\s*한다|해야\s*한다|해야\s*함|하여야\s*함|필수|반드시|준수하여야|금지|의무)', joined):
            card['mandatory'] = True
        verifs: set[str] = set()
        for kw in ('검사', '검증', '시험', '테스트', '점검', '확인', '산출물', '감리', '자문'):
            if kw in joined:
                verifs.add(kw)
        card['verification_methods'] = sorted(verifs)
        if not card['definition']:
            card['definition'] = 'NOT_SPECIFIED'
        if not card['related_reqs']:
            card['related_reqs_status'] = 'NOT_SPECIFIED'
        if not card['source_ref']:
            card['source_ref'] = 'NOT_SPECIFIED'
        if not card['deliverables']:
            card['deliverables_status'] = 'NOT_SPECIFIED'

    return cards


def reconcile_requirement_inventory(
    summary_info: dict[str, Any],
    reqs: list[dict[str, Any]],
) -> dict[str, Any]:
    """Reconcile summary table counts & categories against extracted detail requirements."""
    detail_ids = [str(r.get('req_id', '')) for r in reqs if r.get('req_id')]
    cat_counts_actual: dict[str, int] = collections.Counter(
        _compact(r.get('category', '')) for r in reqs if r.get('category')
    )
    has_sum = bool(summary_info.get('has_summary_table'))
    unparsed = bool(summary_info.get('unparsed_summary_detected'))

    if unparsed and not has_sum:
        return {
            'has_summary_table': False,
            'reconciliation_status': 'UNVERIFIED',
            'summary_count': 0,
            'detail_count': len(detail_ids),
            'summary_category_counts': {},
            'detail_category_counts': dict(cat_counts_actual),
            'category_mismatches': [{'reason': 'Summary table header detected but rows failed to parse'}],
            'reconciled': False,
        }

    if not has_sum:
        return {
            'has_summary_table': False,
            'reconciliation_status': 'NOT_APPLICABLE',
            'summary_count': 0,
            'detail_count': len(detail_ids),
            'summary_category_counts': {},
            'detail_category_counts': dict(cat_counts_actual),
            'category_mismatches': [],
            'reconciled': True,
        }

    sum_cats: dict[str, int] = summary_info.get('category_counts', {})
    declared_total = int(summary_info.get('declared_total', 0))
    mismatches: list[dict[str, Any]] = []

    for cat_label, expected_cnt in sum_cats.items():
        ck = _compact(cat_label)
        actual_cnt = cat_counts_actual.get(ck, 0)
        if actual_cnt == 0:
            # Fuzzy match e.g. '제약사항' vs '제약사항'
            for ak, av in cat_counts_actual.items():
                if ck in ak or ak in ck:
                    actual_cnt = av
                    break
        if actual_cnt != expected_cnt:
            mismatches.append({
                'category': cat_label,
                'expected': expected_cnt,
                'actual': actual_cnt,
            })

    if declared_total != len(detail_ids):
        mismatches.append({
            'category': 'TOTAL',
            'expected': declared_total,
            'actual': len(detail_ids),
        })

    reconciled = (len(mismatches) == 0) and (declared_total == len(detail_ids))
    return {
        'has_summary_table': True,
        'reconciliation_status': 'RECONCILED' if reconciled else 'MISMATCH',
        'summary_count': declared_total,
        'detail_count': len(detail_ids),
        'summary_category_counts': sum_cats,
        'detail_category_counts': dict(cat_counts_actual),
        'category_mismatches': mismatches,
        'reconciled': reconciled,
    }


def extract_evaluation_hierarchy(
    units: list[dict[str, Any]],
    req_id_re: re.Pattern[str],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Extract hierarchical evaluation criteria separating TECHNICAL (raw vs converted) and PRICE."""
    # 1. Extract evaluation rules (conversion ratio, threshold, price formula) from eval section body lines
    tech_share_pct: float | None = None
    price_share_pct: float | None = None
    tech_conv_target: float | None = None
    tech_raw_target: float = 100.0
    threshold_text = ''
    threshold_pct: float | None = None

    for u in units:
        if u.get('origin_type') == 'table':
            continue
        t = _clean_ws(u.get('text', ''))
        sec = str(u.get('section', ''))
        if not ('평가' in sec or '평가' in t):
            continue
        m_mix = re.search(r'기술\s*(?:능력)?\s*평가\s*\(\s*(\d+(?:\.\d+)?)\s*%\s*\)\s*\+\s*(?:입찰)?가격\s*평가\s*\(\s*(\d+(?:\.\d+)?)\s*%\s*\)', t)
        if m_mix:
            tech_share_pct = float(m_mix.group(1))
            price_share_pct = float(m_mix.group(2))
        m_conv = re.search(r'(\d+(?:\.\d+)?)\s*점\s*만점\s*(?:으로)?\s*환산', t)
        if m_conv:
            tech_conv_target = float(m_conv.group(1))
        m_raw_conv = re.search(r'(\d+(?:\.\d+)?)\s*점\s*만점\s*기준[^0-9]{0,20}(\d+(?:\.\d+)?)\s*점\s*으로\s*환산', t)
        if m_raw_conv:
            tech_raw_target = float(m_raw_conv.group(1))
            tech_conv_target = float(m_raw_conv.group(2))
        m_thr = re.search(r'(?:기술평가\s*분야\s*)?배점한도의\s*(\d+(?:\.\d+)?)\s*%\s*이상', t)
        if m_thr:
            threshold_pct = float(m_thr.group(1))
            threshold_text = t

    if tech_conv_target is None and tech_share_pct is not None:
        tech_conv_target = tech_share_pct

    # 2. Group table rows by section / contiguous multi-page evaluation tables
    eval_tables: list[list[dict[str, Any]]] = []
    current_group: list[dict[str, Any]] = []
    active_hdr: list[str] | None = None
    last_page: int | None = None

    by_tbl: dict[str, list[dict[str, Any]]] = collections.OrderedDict()
    for u in units:
        if u.get('is_table_cell'):
            continue
        if u.get('origin_type') != 'table' and '|' not in str(u.get('text', '')):
            continue
        tkey = str(u.get('table_locator') or '')
        if tkey:
            by_tbl.setdefault(tkey, []).append(u)

    for tkey, t_units in by_tbl.items():
        parsed = parse_source_table(t_units)
        rows = parsed['rows']
        if not rows:
            continue
        hdr = rows[0]
        hdr_c = [_compact(h) for h in hdr]
        is_eval_hdr = (
            any('평가항목' in h or '세부평가항목' in h or '평가부문' in h for h in hdr_c)
            and any('배점' in h or '점수' in h or '평가기준' in h for h in hdr_c)
            and not any(rk in h for h in hdr_c for rk in ('요구사항', '고유번호'))
        )
        pno = parsed['physical_page']
        if is_eval_hdr:
            if current_group and active_hdr == hdr_c and last_page is not None and pno == last_page + 1:
                # Same evaluation table continued on next page (drop repeated header)
                current_group.extend(t_units[1:])
                last_page = pno
            else:
                if current_group:
                    eval_tables.append(current_group)
                current_group = list(t_units)
                active_hdr = hdr_c
                last_page = pno
        elif current_group and last_page is not None and pno == last_page + 1 and '평가' in parsed['section']:
            # Continuation table on next page WITHOUT repeated header (e.g. page 70 table 1)
            current_group.extend(t_units)
            last_page = pno
        else:
            if current_group:
                eval_tables.append(current_group)
                current_group = []
                active_hdr = None
                last_page = None
    if current_group:
        eval_tables.append(current_group)

    criteria: list[dict[str, Any]] = []
    declared_totals_by_domain: dict[str, float] = {}
    parent_declared_map: dict[str, float] = {}
    parent_id_map: dict[str, str] = {}

    for grp_units in eval_tables:
        parsed = parse_source_table(grp_units)
        rows = parsed['rows']
        hdr = rows[0]
        hdr_c = [_compact(h) for h in hdr]
        num_cols = len(hdr)

        # Determine column indices
        parent_col: int | None = None
        child_col: int | None = None
        desc_col: int | None = None
        score_col: int | None = None
        for idx, h in enumerate(hdr_c):
            if h in ('평가항목', '평가부문', '평가영역', '대항목') and parent_col is None:
                parent_col = idx
            elif any(k in h for k in ('세부평가항목', '세부항목', '심사항목')):
                child_col = idx
            elif any(k in h for k in ('평가기준', '세부평가기준')):
                desc_col = idx
            elif any(k in h for k in ('배점', '점수', '가중치', '배점한도')):
                score_col = idx

        if child_col is None and parent_col is not None:
            child_col = parent_col
            parent_col = None

        last_parent_name = ''
        last_parent_weight: float | None = None
        last_criterion: dict[str, Any] | None = None

        for r_idx, raw_cells in enumerate(rows[1:], 1):
            u = parsed['units'][r_idx]
            cells = [_clean_ws(c) for c in raw_cells]
            joined = ' '.join(c for c in cells if c)
            if not joined or req_id_re.search(joined):
                continue

            # Check subtotal / grand total row
            non_empty = [c for c in cells if c]
            first_c = _compact(non_empty[0]) if non_empty else ''
            if first_c in ('합계', '총계', '총점', '계', 'total', '총합계'):
                tot_v = _parse_number(non_empty[-1]) if len(non_empty) >= 2 else None
                if tot_v is not None:
                    dom = 'PRICE' if any('가격' in c.get('evaluation_domain', '') or c.get('evaluation_domain') == 'PRICE' for c in criteria[-3:]) else 'TECHNICAL'
                    declared_totals_by_domain[dom] = tot_v
                continue

            # Align row when vertically-merged col-0 parent cell was omitted by PDF extractor
            if parent_col == 0 and num_cols == 4:
                if len(cells) == 4:
                    p_raw, c_name, desc_txt, score_txt = cells[0], cells[1], cells[2], cells[3]
                    if p_raw:
                        pm = _PARENT_WEIGHT_RE.search(p_raw)
                        last_parent_weight = float(pm.group(1)) if pm else None
                        last_parent_name = _PARENT_WEIGHT_RE.sub('', p_raw).strip(' :|-')
                elif len(cells) == 3:
                    # Merged parent cell omitted on left
                    c_name, desc_txt, score_txt = cells[0], cells[1], cells[2]
                elif len(cells) == 2 and _parse_number(cells[1]) is not None:
                    c_name, desc_txt, score_txt = cells[0], '', cells[1]
                else:
                    # Mid-page continuation text (e.g. '최고등급을 부여한다...')
                    if last_criterion is not None:
                        last_criterion['description'] = (last_criterion['description'] + ' ' + joined).strip()
                        last_criterion['source_ids'].append(str(u.get('source_id', '')))
                    continue
            else:
                # Generic mapping
                p_raw = cells[parent_col] if (parent_col is not None and parent_col < len(cells)) else ''
                if p_raw:
                    pm = _PARENT_WEIGHT_RE.search(p_raw)
                    last_parent_weight = float(pm.group(1)) if pm else None
                    last_parent_name = _PARENT_WEIGHT_RE.sub('', p_raw).strip(' :|-')
                c_name = cells[child_col] if (child_col is not None and child_col < len(cells)) else (cells[0] if cells else '')
                desc_txt = cells[desc_col] if (desc_col is not None and desc_col < len(cells)) else ''
                score_txt = cells[score_col] if (score_col is not None and score_col < len(cells)) else (cells[-1] if cells else '')

            clean_name = _PARENT_WEIGHT_RE.sub('', c_name).strip(' :|-')
            if not clean_name:
                continue

            raw_score = _parse_number(score_txt)
            is_price = ('가격' in last_parent_name) or ('가격' in clean_name) or ('가격평점' in desc_txt)
            domain = 'PRICE' if is_price else 'TECHNICAL'

            if last_parent_name and last_parent_name not in parent_id_map:
                parent_id_map[last_parent_name] = f'EVAL-P-{len(parent_id_map) + 1:02d}'
            if last_parent_name and last_parent_weight is not None:
                parent_declared_map[last_parent_name] = last_parent_weight

            # Formula extraction for price row
            formula = ''
            if is_price and ('=' in desc_txt or '제안가격' in desc_txt):
                formula = desc_txt

            cid = f'EVAL-{len(criteria) + 1:03d}'
            rec: dict[str, Any] = {
                'id': cid,
                'criterion_id': cid,
                'evaluation_domain': domain,
                'parent_id': parent_id_map.get(last_parent_name, ''),
                'parent_name': last_parent_name,
                'parent_declared_weight': last_parent_weight,
                'name': clean_name,
                'category': '정량' if ('정량' in clean_name or is_price) else '정성',
                'description': desc_txt,
                'raw_max_score': raw_score,
                'raw_score': raw_score,
                'raw_scale': tech_raw_target if domain == 'TECHNICAL' else (raw_score or 10.0),
                'conversion_weight': None,
                'converted_max_score': None,
                'converted_weight': None,
                'weight': raw_score,
                'weight_specified': raw_score is not None,
                'is_subtotal': False,
                'scoring_formula': formula,
                'threshold': threshold_text if domain == 'TECHNICAL' else '',
                'source_id': str(u.get('source_id', '')),
                'source_ids': [str(u.get('source_id', ''))] if u.get('source_id') else [],
                'section': str(u.get('section', '')),
                'location': str(u.get('location', '')),
                'status': 'SPECIFIED' if raw_score is not None else 'UNSPECIFIED_IN_RFP',
            }
            criteria.append(rec)
            last_criterion = rec

    # Apply domain-separated conversion factors
    tech_items = [c for c in criteria if c['evaluation_domain'] == 'TECHNICAL' and not c['is_subtotal']]
    price_items = [c for c in criteria if c['evaluation_domain'] == 'PRICE' and not c['is_subtotal']]

    tech_raw_sum = round(sum(float(c['raw_max_score'] or 0.0) for c in tech_items), 4)
    price_raw_sum = round(sum(float(c['raw_max_score'] or 0.0) for c in price_items), 4)

    conv_ratio = 1.0
    if tech_conv_target is not None and tech_raw_sum > 0:
        conv_ratio = tech_conv_target / tech_raw_sum
    elif tech_share_pct is not None and tech_raw_sum > 0:
        conv_ratio = tech_share_pct / tech_raw_sum

    for c in tech_items:
        if c['raw_max_score'] is not None:
            conv = round(float(c['raw_max_score']) * conv_ratio, 4)
            c['conversion_weight'] = round(conv_ratio, 6)
            c['converted_max_score'] = conv
            c['converted_weight'] = conv
            c['weight'] = conv

    for c in price_items:
        if c['raw_max_score'] is not None:
            c['conversion_weight'] = 1.0
            c['converted_max_score'] = float(c['raw_max_score'])
            c['converted_weight'] = float(c['raw_max_score'])
            c['weight'] = float(c['raw_max_score'])

    tech_conv_sum = round(sum(float(c['converted_max_score'] or 0.0) for c in tech_items), 4)
    combined_conv_total = round(tech_conv_sum + price_raw_sum, 4)

    # Reconcile parent subtotals vs children
    parent_mismatches: list[dict[str, Any]] = []
    for pname, p_decl in parent_declared_map.items():
        ch_sum = round(sum(float(c['raw_max_score'] or 0.0) for c in criteria if c['parent_name'] == pname), 4)
        if abs(ch_sum - p_decl) > 0.05:
            parent_mismatches.append({'parent_name': pname, 'declared': p_decl, 'children_sum': ch_sum})

    unspecified = [c['id'] for c in criteria if c['raw_max_score'] is None]
    reconciled = (
        len(tech_items) > 0
        and len(parent_mismatches) == 0
        and len(unspecified) == 0
        and (abs(combined_conv_total - 100.0) <= 0.1 or not price_items)
    )

    summary = {
        'technical_leaf_count': len(tech_items),
        'price_leaf_count': len(price_items),
        'leaf_count': len(tech_items) + len(price_items),
        'subtotal_count': 0,
        'technical_raw_total': tech_raw_sum,
        'technical_converted_total': tech_conv_sum,
        'technical_conversion_ratio': round(conv_ratio, 6),
        'price_max_score': price_raw_sum,
        'combined_converted_total': combined_conv_total,
        'declared_total_weight': 100.0 if price_items else tech_raw_sum,
        'declared_raw_total': tech_raw_sum,
        'negotiation_threshold_pct': threshold_pct,
        'negotiation_threshold_text': threshold_text,
        'parent_mismatches': parent_mismatches,
        'unspecified_items': unspecified,
        'reconciled': reconciled,
        'reconciliation_status': 'RECONCILED' if reconciled else 'BLOCKED_MISMATCH',
    }
    return criteria, summary


def extract_bid_constraints(units: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Extract structured BidConstraint objects with target, value, unit, and enforcement level."""
    constraints: list[dict[str, Any]] = []
    vol_re = re.compile(r'(\d+)\s*(페이지|쪽|매|장)\s*(?:\(([^)]*)\)\s*)?(이내|이하|제한|미만)')
    pres_re = re.compile(r'(?:발표|PT|프레젠테이션|설명)\s*(?:시간)?\s*[:：(\s]*?(\d+)\s*분(?:\s*(?:이내|이하|내외))?')
    qa_re = re.compile(r'(?:질의\s*응답|질의|Q\s*&\s*A|Q&A)\s*(?:시간)?\s*[:：(\s]*?(\d+)\s*분(?:\s*(?:이내|이하|내외))?', re.I)

    proposal_max_pages: int | None = None
    proposal_max_sheets: int | None = None
    presentation_max_pages: int | None = None
    max_pres_min: int | None = None
    max_qa_min: int | None = None
    volume_labels: list[str] = []

    for u in units:
        if u.get('is_table_cell'):
            continue
        t = _clean_ws(u.get('text', ''))
        sid = str(u.get('source_id', ''))

        if '권고' in t:
            enforcement = 'recommended'
        elif '원칙' in t:
            enforcement = 'principle'
        elif any(k in t for k in ('반드시', '하여야', '해야 함', '불가', '금지', '필수')):
            enforcement = 'mandatory'
        else:
            enforcement = 'unknown'

        vm = vol_re.search(t)
        if vm and any(k in t for k in ('제안서', '제안요약서', '발표자료', '요약서', 'A4', '작성')):
            val = int(vm.group(1))
            unit_lbl = vm.group(2)
            paren = vm.group(3) or ''
            direction = vm.group(4)
            is_summary = any(k in t for k in ('제안요약서', '발표자료', '요약서'))
            target = 'presentation_summary' if is_summary else 'technical_proposal'
            if is_summary:
                if presentation_max_pages is None:
                    presentation_max_pages = val
            else:
                if proposal_max_pages is None:
                    proposal_max_pages = val
                m_sheets = re.search(r'(\d+)\s*장', paren)
                if m_sheets and proposal_max_sheets is None:
                    proposal_max_sheets = int(m_sheets.group(1))
            volume_labels.append(vm.group(0))
            constraints.append({
                'target': target,
                'value': val,
                'unit': unit_lbl,
                'direction': direction,
                'enforcement': enforcement,
                'exceptions': paren,
                'raw_text': t,
                'source_ids': [sid] if sid else [],
            })

        pm = pres_re.search(t)
        if pm and max_pres_min is None:
            max_pres_min = int(pm.group(1))
            constraints.append({
                'target': 'presentation_time',
                'value': max_pres_min,
                'unit': '분',
                'direction': '이내',
                'enforcement': 'mandatory' if '1부' in t or '직접' in t else enforcement,
                'exceptions': '',
                'raw_text': t,
                'source_ids': [sid] if sid else [],
            })

        qm = qa_re.search(t)
        if qm and max_qa_min is None:
            max_qa_min = int(qm.group(1))
            constraints.append({
                'target': 'qa_time',
                'value': max_qa_min,
                'unit': '분',
                'direction': '이내',
                'enforcement': enforcement,
                'exceptions': '',
                'raw_text': t,
                'source_ids': [sid] if sid else [],
            })

        if '컨소시엄이 불가' in t or '컨소시엄 불가' in t:
            constraints.append({
                'target': 'consortium',
                'value': False,
                'unit': 'boolean',
                'direction': 'prohibited',
                'enforcement': 'mandatory',
                'exceptions': '',
                'raw_text': t,
                'source_ids': [sid] if sid else [],
            })

        if '사업관리자(PM)가 직접 발표' in t or '사업관리자(PM)는' in t and '직접 발표' in t:
            constraints.append({
                'target': 'presenter',
                'value': 'PM',
                'unit': 'role',
                'direction': 'required',
                'enforcement': 'mandatory',
                'exceptions': '미발표 시 서면 평가만 진행',
                'raw_text': t,
                'source_ids': [sid] if sid else [],
            })

    summary_max_pages = presentation_max_pages if presentation_max_pages is not None else proposal_max_pages
    volume_summary = '; '.join(volume_labels) if volume_labels else 'RFP에 별도 분량 제한 없음'
    overrides = {
        'has_explicit_volume_limit': bool(constraints and summary_max_pages is not None),
        'max_pages': summary_max_pages,
        'proposal_max_pages': proposal_max_pages,
        'proposal_max_sheets': proposal_max_sheets,
        'presentation_max_pages': presentation_max_pages,
        'max_presentation_minutes': max_pres_min,
        'max_qa_minutes': max_qa_min,
        'volume_limit': volume_summary,
    }
    return constraints, overrides


def main(argv: list[str] | None = None) -> int:
    import argparse
    import json
    from pathlib import Path
    import apex80_rfp_proposal_intel as a80

    parser = argparse.ArgumentParser(prog='apex88_source_forensics.py', description='APEX V7.1 RFP Source Forensics CLI')
    sub = parser.add_subparsers(dest='command', required=True)
    p_aud = sub.add_parser('audit', help='Run deep RFP extraction, reconciliation, eval hierarchy, and constraint audit')
    p_aud.add_argument('rfp_paths', nargs='+', help='One or more RFP files (.pdf/.docx/.hwpx/.xlsx/.md/.txt)')
    p_aud.add_argument('--out', type=Path, help='Optional output JSON path')
    args = parser.parse_args(argv)

    if args.command == 'audit':
        res = a80.analyze_rfp_full(args.rfp_paths[0]) if len(args.rfp_paths) == 1 else a80.analyze_rfp_bundle(list(args.rfp_paths))
        payload = json.dumps(res, ensure_ascii=False, indent=2) + '\n'
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(payload, encoding='utf-8', newline='\n')
        print(json.dumps({
            'status': 'OK',
            'requirement_count': len(res.get('requirements', [])),
            'eval_leaf_count': len(res.get('evaluation', [])),
            'ocr_required': bool(res.get('ocr_required', False)),
            'out': str(args.out) if args.out else None,
        }, ensure_ascii=False))
        return 0
    return 2


if __name__ == '__main__':
    raise SystemExit(main())
