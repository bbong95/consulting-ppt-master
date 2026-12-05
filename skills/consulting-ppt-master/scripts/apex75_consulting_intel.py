"""Consulting document intelligence, RFP decomposition, DAG/traceability/OPOM/copy
engines, safe PDF/Office/OLE inspection, and Windows Hancom Office 2024 verification.

Offline-deterministic; never executes document macros, external links, or scripts.
"""
from __future__ import annotations

import collections
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, copy_check, norm, numeric_tokens, safe_zip, save, sha
from apex58_hancom import extract as hancom_extract
from apex72_source_objects import office_objects, pdf_objects
from apex74_workbook_binding import convert_unit, to_decimal

__all__ = [
    'HANCOM_2024_EXE',
    'CycleDetectedError',
    'decompose_rfp',
    'map_evaluation_criteria',
    'analyze_as_is_to_be',
    'build_initiative_dag',
    'link_risks_mitigations_verification',
    'extract_decision_questions',
    'validate_opom_slide',
    'score_governing_message',
    'compare_governing_messages',
    'allocate_presentation_budget',
    'polish_korean_consulting_copy',
    'extract_pdf_tables_and_images',
    'inspect_office_embedded_safely',
    'validate_bidirectional_traceability',
    'verify_hancom_windows',
]

HANCOM_2024_EXE = Path(r'C:\Program Files (x86)\Hnc\Office 2024\HOffice130\Bin\Hwp.exe')

_REQ_ID_RE = re.compile(r'\b((?:REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER)-[A-Z0-9-]+|\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\b')
_MANDATORY_RE = re.compile(r'(하여야\s*한다|해야\s*한다|필수|반드시|의무|준수해야|하여야\s*함|해야\s*함|\bmust\b|\bshall\b|\brequired\b)', re.I)
_DELIVERABLE_RE = re.compile(r'(산출물|보고서|명세서|계획서|매뉴얼|지침서|결과서|대장|체크리스트|설계서|시험서|deliverable)', re.I)
_VERIFY_RE = re.compile(r'(검증|테스트|BMT|PoC|점검|감리|인수시험|단위시험|통합시험|모의훈련|검사|시연|verification|audit)', re.I)
_COND_EXCEPTION_RULES: tuple[tuple[str, re.Pattern[str]], ...] = (
    ('exclusion', re.compile(r'(제외|미포함|제외함|제외한다|\bexcluding\b|\bexcluded\b)', re.I)),
    ('exception', re.compile(r'(예외|단서|불구하고|\bexcept\b|\bunless\b)', re.I)),
    ('condition', re.compile(r'(단\s*,|조건부|한하여|협의\s*후|별도\s*협의|할\s*수\s*있다|\bonly\s+if\b|\bsubject\s+to\b)', re.I)),
    ('assumption', re.compile(r'(가정|전제|기준으로\s*한다|\bassuming\b|\bassumption\b)', re.I)),
)

_QUESTION_RE = re.compile(r'(\?|여부|선택|결정|비교|대안|타당성|적정성|우선순위|\bvs\.?\b|\bshould\b|\bwhich\b|\bwhether\b)', re.I)
_CONCRETE_CRITERIA_RE = re.compile(
    r'(\d[\d,.]*\s*(?:%|%p|bp|원|천원|백만원|억원|조원|건|명|개|대|ms|s|min|h|시간|일|개월|년|GB|TB|MB)|'
    r'이상|이하|초과|미만|대비|단축|절감|향상|개선|전환|도입|유지|배제|우선|1단계|2단계|RTO|RPO|SLA|KPI)',
    re.I,
)
_ABSTRACT_PHRASES = (
    '최적화 추진',
    '효율화 도모',
    '선진화',
    '시너지 극대화',
    '고도화 방안',
    '전반적 개선',
    '체계적 관리',
    '혁신적 전환',
    '차세대 도약',
)


class CycleDetectedError(ValueError):
    """Raised when an initiative dependency graph contains a directed cycle."""


def _units_from_source(source: str | list[str] | dict[str, Any]) -> list[dict[str, Any]]:
    if isinstance(source, dict) and 'units' in source:
        return [
            {'source_id': u.get('id', f'SRC-{i}'), 'text': str(u.get('text', ''))}
            for i, u in enumerate(source['units'], 1)
            if str(u.get('text', '')).strip()
        ]
    if isinstance(source, list):
        lines: list[dict[str, Any]] = []
        for i, item in enumerate(source, 1):
            if isinstance(item, dict):
                lines.append({'source_id': item.get('source_id', item.get('id', f'SRC-{i}')), 'text': str(item.get('text', ''))})
            else:
                lines.append({'source_id': f'SRC-LINE-{i}', 'text': str(item)})
        return [x for x in lines if x['text'].strip()]
    if isinstance(source, str):
        return [
            {'source_id': f'SRC-LINE-{i}', 'text': line.strip()}
            for i, line in enumerate(source.splitlines(), 1)
            if line.strip()
        ]
    raise TypeError('source must be str, list, or inventory dict')


def decompose_rfp(source: str | list[str] | dict[str, Any]) -> dict[str, Any]:
    """Decompose RFP text/inventory into structured requirements and separate conditions/exceptions."""
    units = _units_from_source(source)
    requirements: list[dict[str, Any]] = []
    conditions_exceptions: list[dict[str, Any]] = []
    current_req_id: str | None = None

    for u in units:
        text = u['text'].strip()
        sid = u['source_id']
        m_id = _REQ_ID_RE.search(text)
        req_id = m_id.group(1) if m_id else None
        if req_id and re.match(r'^(REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER)-', req_id):
            current_req_id = req_id

        # Check separate conditions/exceptions/assumptions/exclusions tracker (UPG-014)
        matched_cond = False
        for ctype, pat in _COND_EXCEPTION_RULES:
            if pat.search(text):
                conditions_exceptions.append({
                    'condition_id': f'COND-{len(conditions_exceptions) + 1:03d}',
                    'req_id': req_id or current_req_id or 'UNBOUND',
                    'category': ctype,
                    'text': text,
                    'source_id': sid,
                })
                matched_cond = True
                break

        is_req = bool(
            (req_id and re.match(r'^(REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER)-', req_id))
            or _MANDATORY_RE.search(text)
            or _DELIVERABLE_RE.search(text)
        )
        if not is_req:
            continue

        assigned_id = req_id or f'REQ-AUTO-{len(requirements) + 1:03d}'
        current_req_id = assigned_id
        prefix = assigned_id.split('-', 1)[0] if '-' in assigned_id else 'CLAUSE'
        deliverables = sorted(set(m.group(1) for m in _DELIVERABLE_RE.finditer(text)))
        verifications = sorted(set(m.group(1) for m in _VERIFY_RE.finditer(text)))
        requirements.append({
            'req_id': assigned_id,
            'family': prefix,
            'mandatory': bool(_MANDATORY_RE.search(text)),
            'clause': text,
            'deliverables': deliverables,
            'verification_methods': verifications,
            'has_inline_condition': matched_cond,
            'source_id': sid,
        })

    return {
        'schema': 'apex-rfp-decomposition-v1',
        'requirement_count': len(requirements),
        'mandatory_count': sum(1 for r in requirements if r['mandatory']),
        'condition_exception_count': len(conditions_exceptions),
        'requirements': requirements,
        'conditions_exceptions': conditions_exceptions,
        'unverified_requirements': [r['req_id'] for r in requirements if not r['verification_methods']],
    }


def map_evaluation_criteria(
    criteria: list[dict[str, Any]],
    slides: list[dict[str, Any]],
) -> dict[str, Any]:
    """Map RFP evaluation criteria and scoring weights to deck slides."""
    if not criteria:
        raise ValueError('criteria list required')
    total_weight = Decimal('0')
    mappings: list[dict[str, Any]] = []
    unmapped: list[str] = []

    slide_blobs: list[tuple[str, str, set[str]]] = []
    for idx, s in enumerate(slides, 1):
        sid = str(s.get('id', f'S{idx}'))
        parts = [
            str(s.get('title', '')),
            str(s.get('message', '')),
            str(s.get('notes', '')),
        ]
        for b in s.get('body', []):
            parts.append(str(b.get('text', '') if isinstance(b, dict) else b))
        for it in s.get('items', []):
            parts.append(str(it.get('title', '') if isinstance(it, dict) else it))
            if isinstance(it, dict):
                parts.append(str(it.get('detail', '')))
        blob = ' '.join(parts).casefold()
        explicit_ids = {str(x) for x in s.get('criteria_ids', [])}
        slide_blobs.append((sid, blob, explicit_ids))

    total_slides = max(1, len(slides))
    for c in criteria:
        cid = str(c.get('id', '')).strip()
        name = str(c.get('name', '')).strip()
        if not cid or not name:
            raise ValueError('each criterion requires non-empty id and name')
        weight = to_decimal(c.get('weight', 0))
        if weight < 0:
            raise ValueError(f'criterion {cid} weight cannot be negative')
        total_weight += weight
        keywords = [str(k).casefold() for k in c.get('keywords', []) if str(k).strip()]
        if not keywords:
            keywords = [w.casefold() for w in re.split(r'[\s,/]+', name) if len(w) >= 2]

        matched_slides: list[str] = []
        for sid, blob, explicit_ids in slide_blobs:
            if cid in explicit_ids or any(kw in blob for kw in keywords):
                matched_slides.append(sid)
        if not matched_slides:
            unmapped.append(cid)
        mappings.append({
            'id': cid,
            'name': name,
            'weight': float(weight),
            'matched_slides': matched_slides,
            'slide_count': len(matched_slides),
            'slide_share_pct': round(100.0 * len(matched_slides) / total_slides, 2),
        })

    for m in mappings:
        m['weight_share_pct'] = round(float(Decimal(str(m['weight'])) * 100 / total_weight), 2) if total_weight > 0 else 0.0
        m['allocation_gap_pct'] = round(m['slide_share_pct'] - m['weight_share_pct'], 2)

    return {
        'schema': 'apex-eval-criteria-map-v1',
        'total_weight': float(total_weight),
        'slide_count': len(slides),
        'mappings': mappings,
        'unmapped_criteria': unmapped,
        'coverage_pct': round(100.0 * (len(criteria) - len(unmapped)) / len(criteria), 2),
        'status': 'CRITERIA_MAPPED' if not unmapped else 'UNMAPPED_CRITERIA_WARNING',
    }


def analyze_as_is_to_be(items: list[dict[str, Any]]) -> dict[str, Any]:
    """Compute structured quantitative (exact Decimal) and qualitative As-Is / To-Be deltas."""
    if not items:
        raise ValueError('as-is/to-be items required')
    deltas: list[dict[str, Any]] = []
    for idx, it in enumerate(items, 1):
        dim = str(it.get('dimension', it.get('domain', f'영역 {idx}'))).strip()
        as_is = it.get('as_is')
        to_be = it.get('to_be')
        unit = it.get('unit', '')
        to_be_unit = it.get('to_be_unit', unit)
        sids = it.get('source_ids', [])
        if as_is is None or to_be is None:
            raise ValueError(f'{dim}: as_is and to_be cannot be None')
        if not sids:
            raise ValueError(f'{dim}: source_ids required')

        numeric_delta = None
        pct_change = None
        kind = 'qualitative'
        direction = 'transition'
        try:
            a_dec = to_decimal(as_is)
            t_dec = to_decimal(to_be)
            if unit and to_be_unit and unit != to_be_unit:
                t_dec = convert_unit(t_dec, str(to_be_unit), str(unit))
            diff = t_dec - a_dec
            kind = 'quantitative'
            numeric_delta = str(diff)
            if a_dec != 0:
                pct = (diff / abs(a_dec)) * Decimal('100')
                pct_change = str(round(pct, 2))
            direction = 'increased' if diff > 0 else 'decreased' if diff < 0 else 'unchanged'
        except Exception:
            if str(as_is).strip() == str(to_be).strip():
                direction = 'unchanged'

        deltas.append({
            'dimension': dim,
            'kind': kind,
            'as_is': as_is,
            'to_be': to_be,
            'unit': unit,
            'delta': numeric_delta,
            'pct_change': pct_change,
            'direction': direction,
            'state_transition': f'{as_is} -> {to_be}',
            'source_ids': list(sids),
        })

    return {
        'schema': 'apex-as-is-to-be-delta-v1',
        'count': len(deltas),
        'quantitative_count': sum(1 for d in deltas if d['kind'] == 'quantitative'),
        'deltas': deltas,
    }


def _find_cycle(adj: dict[str, list[str]]) -> list[str]:
    state: dict[str, int] = {}  # 0=unvisited, 1=visiting, 2=done
    parent: dict[str, str | None] = {}

    def dfs(u: str) -> list[str] | None:
        state[u] = 1
        for v in adj.get(u, []):
            st = state.get(v, 0)
            if st == 1:
                cycle = [v, u]
                cur = u
                while cur != v and parent.get(cur) is not None:
                    cur = parent[cur]  # type: ignore[assignment]
                    cycle.append(cur)
                cycle.reverse()
                return cycle
            if st == 0:
                parent[v] = u
                found = dfs(v)
                if found:
                    return found
        state[u] = 2
        return None

    for node in sorted(adj):
        if state.get(node, 0) == 0:
            parent[node] = None
            c = dfs(node)
            if c:
                return c
    return []


def build_initiative_dag(initiatives: list[dict[str, Any]]) -> dict[str, Any]:
    """Build initiative dependency DAG, reject cycles, and compute topological sort & waves."""
    if not initiatives:
        raise ValueError('initiatives required')
    by_id: dict[str, dict[str, Any]] = {}
    for it in initiatives:
        iid = str(it.get('id', '')).strip()
        name = str(it.get('name', '')).strip()
        if not iid or not name:
            raise ValueError('initiative requires id and name')
        if iid in by_id:
            raise ValueError(f'duplicate initiative id: {iid}')
        by_id[iid] = it

    adj: dict[str, list[str]] = {iid: [] for iid in by_id}
    indeg: dict[str, int] = {iid: 0 for iid in by_id}
    deps_map: dict[str, list[str]] = {}
    for iid, it in by_id.items():
        deps = [str(d) for d in it.get('depends_on', [])]
        deps_map[iid] = deps
        for d in deps:
            if d == iid:
                raise CycleDetectedError(f'self-dependency cycle detected: {iid} -> {iid}')
            if d not in by_id:
                raise ValueError(f'initiative {iid} depends on unknown id {d}')
            adj[d].append(iid)
            indeg[iid] += 1

    # Kahn topological sort with wave tracking
    queue = collections.deque(sorted(k for k, v in indeg.items() if v == 0))
    order: list[str] = []
    wave_of: dict[str, int] = {}
    for k in queue:
        wave_of[k] = 0

    while queue:
        u = queue.popleft()
        order.append(u)
        for v in sorted(adj[u]):
            wave_of[v] = max(wave_of.get(v, 0), wave_of[u] + 1)
            indeg[v] -= 1
            if indeg[v] == 0:
                queue.append(v)

    if len(order) != len(by_id):
        cycle = _find_cycle(adj)
        raise CycleDetectedError('initiative dependency cycle detected: ' + ' -> '.join(cycle))

    waves: dict[int, list[str]] = collections.defaultdict(list)
    es: dict[str, float] = {}
    ef: dict[str, float] = {}
    pred: dict[str, str | None] = {}
    for u in order:
        waves[wave_of[u]].append(u)
        dur = float(by_id[u].get('duration_weeks', 1))
        if dur < 0:
            raise ValueError(f'negative duration on {u}')
        if not deps_map[u]:
            es[u] = 0.0
            pred[u] = None
        else:
            best_p = max(deps_map[u], key=lambda d: ef[d])
            es[u] = ef[best_p]
            pred[u] = best_p
        ef[u] = es[u] + dur

    end_node = max(order, key=lambda k: ef[k])
    crit_path: list[str] = []
    cur: str | None = end_node
    while cur is not None:
        crit_path.append(cur)
        cur = pred[cur]
    crit_path.reverse()

    return {
        'schema': 'apex-initiative-dag-v1',
        'topological_order': order,
        'waves': [waves[w] for w in sorted(waves)],
        'critical_path': crit_path,
        'total_duration_weeks': ef[end_node],
        'schedule': {
            u: {'wave': wave_of[u], 'earliest_start': es[u], 'earliest_finish': ef[u]}
            for u in order
        },
    }


def link_risks_mitigations_verification(
    risks: list[dict[str, Any]],
    mitigations: list[dict[str, Any]] | None = None,
    verifications: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Link Risk -> Mitigation -> Verification method and flag orphan risks or unverified mitigations."""
    mit_by_id = {m['id']: m for m in (mitigations or []) if m.get('id')}
    ver_by_id = {v['id']: v for v in (verifications or []) if v.get('id')}
    mit_by_risk: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for m in mitigations or []:
        if m.get('risk_id'):
            mit_by_risk[m['risk_id']].append(m)

    links: list[dict[str, Any]] = []
    orphan_risks: list[str] = []
    unverified_mitigations: list[str] = []
    errors: list[str] = []

    for r in risks:
        rid = str(r.get('id', '')).strip()
        if not rid:
            errors.append('risk missing id')
            continue
        rmits: list[dict[str, Any]] = []
        if r.get('mitigations'):
            rmits.extend(r['mitigations'])
        for mid in r.get('mitigation_ids', []):
            if mid not in mit_by_id:
                errors.append(f'{rid}: unknown mitigation_id {mid}')
            else:
                rmits.append(mit_by_id[mid])
        rmits.extend(m for m in mit_by_risk.get(rid, []) if m not in rmits)

        if not rmits:
            orphan_risks.append(rid)
            errors.append(f'{rid}: risk has no mitigation')
            continue

        for m in rmits:
            mid = str(m.get('id', m.get('mitigation_id', ''))).strip() or f'{rid}-MIT'
            vlist: list[Any] = []
            if m.get('verification'):
                vlist.append(m['verification'])
            for vid in m.get('verification_ids', []):
                if vid not in ver_by_id:
                    errors.append(f'{rid}/{mid}: unknown verification_id {vid}')
                else:
                    vlist.append(ver_by_id[vid])
            if not vlist:
                unverified_mitigations.append(mid)
                errors.append(f'{rid}/{mid}: mitigation has no verification method')
                continue
            for v in vlist:
                vid = v.get('id', '') if isinstance(v, dict) else str(v)
                vmethod = v.get('method', v.get('description', '')) if isinstance(v, dict) else str(v)
                links.append({
                    'risk_id': rid,
                    'risk_title': r.get('title', r.get('description', '')),
                    'mitigation_id': mid,
                    'mitigation': m.get('action', m.get('description', '')),
                    'verification_id': vid,
                    'verification_method': vmethod,
                    'source_ids': list(dict.fromkeys([*r.get('source_ids', []), *m.get('source_ids', [])])),
                })

    return {
        'schema': 'apex-risk-traceability-v1',
        'status': 'TRACEABLE_COMPLETE' if not errors else 'BLOCKED_INCOMPLETE_TRACE',
        'risk_count': len(risks),
        'link_count': len(links),
        'links': links,
        'orphan_risks': orphan_risks,
        'unverified_mitigations': unverified_mitigations,
        'errors': errors,
    }


def extract_decision_questions(source: str | list[str] | dict[str, Any]) -> list[dict[str, Any]]:
    """Extract decision questions, alternative options, and criteria from consulting inputs."""
    units = _units_from_source(source)
    questions: list[dict[str, Any]] = []
    for u in units:
        text = u['text'].strip()
        if not _QUESTION_RE.search(text):
            continue
        options: list[str] = []
        m_vs = re.search(r'([A-Za-z0-9가-힣_-]+)\s*(?:vs\.?|대|또는)\s*([A-Za-z0-9가-힣_-]+)', text, re.I)
        if m_vs:
            options = [m_vs.group(1), m_vs.group(2)]
        qtype = 'binary_choice' if options else ('feasibility' if '여부' in text or '타당성' in text else 'prioritization' if '우선순위' in text else 'decision_question')
        questions.append({
            'question_id': f'DQ-{len(questions) + 1:03d}',
            'question': text,
            'decision_type': qtype,
            'options': options,
            'source_id': u['source_id'],
        })
    return questions


def validate_opom_slide(slide: dict[str, Any], *, max_blocks: int = 6) -> dict[str, Any]:
    """Validate One Page One Message (OPOM) structure, single focus, evidence, and zero middle dots."""
    errors: list[str] = []
    warnings: list[str] = []
    msg = str(slide.get('message', '') or '').strip()
    if not msg:
        errors.append('missing governing message')
    if any(c in json.dumps(slide, ensure_ascii=False) for c in DOTS):
        errors.append('forbidden middle dot detected in slide')

    # Detect competing messages (multiple sentences or distinct semicolon clauses)
    sentences = [s.strip() for s in re.split(r'[.;!?]\s+|\n+', msg) if s.strip()]
    if len(sentences) > 1:
        errors.append(f'OPOM violation: governing message contains {len(sentences)} separate statements')

    sids = slide.get('source_ids', [])
    if not isinstance(sids, list) or not sids:
        errors.append('slide missing source_ids')

    blocks = slide.get('body') or slide.get('items') or slide.get('claims') or []
    if not blocks:
        errors.append('OPOM slide has no supporting body blocks')
    elif len(blocks) > max_blocks:
        errors.append(f'OPOM density exceeded: {len(blocks)} blocks > {max_blocks}')

    block_texts = []
    for idx, b in enumerate(blocks, 1):
        txt = str(b.get('text', b.get('title', '')) if isinstance(b, dict) else b).strip()
        if not txt:
            errors.append(f'empty body block[{idx}]')
        block_texts.append(txt)
        if isinstance(b, dict) and 'source_ids' in b and not b['source_ids']:
            errors.append(f'block[{idx}] has empty source_ids')

    # Topic alignment check: at least one 2+ char token from governing message appears in body/title
    msg_tokens = {t for t in re.findall(r'[A-Za-z0-9가-힣]{2,}', msg.casefold())}
    body_blob = ' '.join(block_texts).casefold()
    if msg_tokens and body_blob and not any(tok in body_blob for tok in msg_tokens):
        warnings.append('low lexical overlap between governing message and body blocks')

    return {
        'status': 'OPOM_PASS' if not errors else 'OPOM_BLOCKED',
        'slide_id': slide.get('id', ''),
        'errors': errors,
        'warnings': warnings,
        'block_count': len(blocks),
    }


def score_governing_message(
    message: str,
    *,
    source_ids: list[str] | None = None,
    evidence_texts: list[str] | None = None,
) -> dict[str, Any]:
    """Score a governing message on middle dots, source grounding, concrete criteria, and non-abstractness."""
    errors: list[str] = []
    penalties: list[str] = []
    msg = str(message or '').strip()
    if not msg:
        return {
            'score': 0,
            'passed': False,
            'errors': ['empty governing message'],
            'penalties': [],
            'checks': {},
        }

    dots_clean = not any(c in msg for c in DOTS)
    if not dots_clean:
        errors.append('prohibited middle dot character in governing message')

    has_sources = bool(source_ids and all(isinstance(x, str) and x.strip() for x in source_ids))
    if not has_sources:
        penalties.append('missing source_ids (-30)')

    evidence_aligned = True
    if evidence_texts:
        ev_blob = norm(' '.join(evidence_texts))
        ev_nums = numeric_tokens(' '.join(evidence_texts))
        msg_nums = numeric_tokens(msg)
        missing_nums = msg_nums - ev_nums
        if missing_nums:
            evidence_aligned = False
            errors.append(f'ungrounded numeric tokens not found in evidence: {dict(missing_nums)}')
        tokens = [t for t in re.findall(r'[A-Za-z0-9가-힣]{2,}', msg) if len(t) >= 2]
        if tokens and not any(norm(t) in ev_blob for t in tokens):
            evidence_aligned = False
            penalties.append('low alignment with provided evidence texts (-20)')

    concrete_hits = _CONCRETE_CRITERIA_RE.findall(msg)
    has_concrete = bool(concrete_hits)
    if not has_concrete:
        penalties.append('lacks concrete quantitative target or judgment criteria (-25)')

    abstract_hits = [p for p in _ABSTRACT_PHRASES if p in msg]
    non_abstract = not abstract_hits or has_concrete
    if abstract_hits and not has_concrete:
        penalties.append(f'abstract wording without concrete criteria: {abstract_hits} (-25)')
    elif abstract_hits:
        penalties.append(f'contains abstract phrase {abstract_hits} (-10)')

    single_sentence = len([s for s in re.split(r'[.!?]\s+', msg) if s.strip()]) <= 1
    if not single_sentence:
        penalties.append('multi-sentence governing message (-10)')

    score = 100
    if not dots_clean:
        score -= 40
    if not has_sources:
        score -= 30
    if not evidence_aligned:
        score -= 25
    if not has_concrete:
        score -= 25
    if abstract_hits and not has_concrete:
        score -= 25
    elif abstract_hits:
        score -= 10
    if not single_sentence:
        score -= 10
    score = max(0, min(100, score))

    return {
        'score': score,
        'passed': not errors and score >= 70,
        'errors': errors,
        'penalties': penalties,
        'checks': {
            'dots_clean': dots_clean,
            'has_sources': has_sources,
            'evidence_aligned': evidence_aligned,
            'has_concrete_criteria': has_concrete,
            'concrete_matches': concrete_hits,
            'abstract_hits': abstract_hits,
            'single_sentence': single_sentence,
        },
    }


def compare_governing_messages(
    option_a: str,
    option_b: str,
    *,
    source_ids: list[str] | None = None,
    evidence_texts: list[str] | None = None,
) -> dict[str, Any]:
    """Compare two governing message candidates and select the stronger executive message."""
    a_res = score_governing_message(option_a, source_ids=source_ids, evidence_texts=evidence_texts)
    b_res = score_governing_message(option_b, source_ids=source_ids, evidence_texts=evidence_texts)
    if a_res['score'] > b_res['score']:
        winner = 'A'
    elif b_res['score'] > a_res['score']:
        winner = 'B'
    else:
        winner = 'TIE'
    return {
        'winner': winner,
        'score_a': a_res['score'],
        'score_b': b_res['score'],
        'delta': a_res['score'] - b_res['score'],
        'detail_a': a_res,
        'detail_b': b_res,
    }


def allocate_presentation_budget(
    sections: list[dict[str, Any]],
    total_minutes: float,
    *,
    pace_minutes_per_slide: float = 1.5,
    max_words_per_slide: int = 120,
) -> dict[str, Any]:
    """Allocate presentation minutes and slide counts proportionally under min/max constraints."""
    if not sections:
        raise ValueError('sections required')
    if total_minutes <= 0 or pace_minutes_per_slide <= 0:
        raise ValueError('total_minutes and pace_minutes_per_slide must be positive')

    total_slides = max(len(sections), round(total_minutes / pace_minutes_per_slide))
    min_sum = sum(int(s.get('min_slides', 1)) for s in sections)
    max_sum = sum(int(s.get('max_slides', total_slides)) for s in sections)
    if min_sum > total_slides:
        total_slides = min_sum
    if max_sum < total_slides:
        raise ValueError(f'max_slides sum ({max_sum}) cannot satisfy slide budget ({total_slides})')

    weights = [float(s.get('weight', 1.0)) for s in sections]
    if any(w < 0 for w in weights) or sum(weights) <= 0:
        raise ValueError('section weights must be non-negative with positive total')

    counts = [int(s.get('min_slides', 1)) for s in sections]
    remaining = total_slides - sum(counts)
    total_w = sum(weights)
    # Largest-remainder allocation respecting max_slides
    while remaining > 0:
        candidates = [
            (i, (weights[i] / total_w) * total_slides - counts[i])
            for i, s in enumerate(sections)
            if counts[i] < int(s.get('max_slides', total_slides))
        ]
        if not candidates:
            break
        best_i = max(candidates, key=lambda x: (x[1], -x[0]))[0]
        counts[best_i] += 1
        remaining -= 1

    allocations: list[dict[str, Any]] = []
    warnings: list[str] = []
    allocated_mins = 0.0
    for idx, (sec, scount) in enumerate(zip(sections, counts)):
        if idx == len(sections) - 1:
            mins = round(total_minutes - allocated_mins, 2)
        else:
            mins = round(total_minutes * scount / total_slides, 2)
            allocated_mins += mins
        words = int(sec.get('word_count', 0))
        wps = round(words / scount, 1) if scount > 0 else 0.0
        if words > 0 and wps > max_words_per_slide:
            warnings.append(f'{sec.get("name", idx)}: {wps} words/slide exceeds {max_words_per_slide}')
        allocations.append({
            'id': sec.get('id', f'SEC-{idx + 1}'),
            'name': sec.get('name', f'Section {idx + 1}'),
            'slides': scount,
            'minutes': mins,
            'words_per_slide': wps,
        })

    return {
        'schema': 'apex-presentation-budget-v1',
        'total_minutes': total_minutes,
        'total_slides': sum(counts),
        'allocations': allocations,
        'warnings': warnings,
    }


def polish_korean_consulting_copy(
    text: str,
    *,
    protected_tokens: tuple[str, ...] | list[str] = (),
    target_style: str = 'executive',
) -> dict[str, Any]:
    """Rewrite Korean copy into concise consulting prose while preserving numbers & protected anchors."""
    if not isinstance(text, str) or not text.strip():
        raise ValueError('non-empty text required')

    before = text.strip()
    after = before

    # Replace prohibited middle dots safely so authored copy never triggers DOTS blockers.
    for dot in DOTS:
        after = after.replace(dot, ', ')

    # Replace verbose translation/AI fillers carefully without touching protected tokens or numbers.
    replacements: tuple[tuple[str, str], ...] = (
        (r'\s*에 대한 부분을\s*', '을 '),
        (r'\s*에 대한 부분\s*', ''),
        (r'을\s*통하여', '로'),
        (r'를\s*통하여', '로'),
        (r'함에\s*있어서', ' 시'),
        (r'에\s*관하여', '에 대해'),
        (r'하는\s*것이\s*가능하다', '할 수 있다'),
        (r'할\s*수\s*있을\s*것으로\s*판단된다', '할 수 있다'),
        (r'되는\s*것으로\s*나타났다', '되었다'),
    )
    for pat, repl in replacements:
        candidate = re.sub(pat, repl, after)
        # Only accept replacement if protected tokens & numeric tokens remain completely intact!
        if all(norm(tok) in norm(candidate) for tok in protected_tokens) and numeric_tokens(before) == numeric_tokens(candidate):
            after = candidate

    after = re.sub(r'\s{2,}', ' ', after).replace(' ,', ',').strip()
    if target_style == 'headline' and after.endswith('.'):
        after = after[:-1].strip()

    chk = copy_check(before, after, protected=tuple(protected_tokens), allow_derived=False)
    if chk['errors']:
        raise ValueError('copy integrity check failed: ' + str(chk['errors']))

    return {
        'before': before,
        'after': after,
        'style': target_style,
        'copy_check': chk,
        'numeric_preserved': numeric_tokens(before) == numeric_tokens(after),
        'dots_clean': not any(c in after for c in DOTS),
    }


def _extract_text_grid_tables(page: Any, page_no: int) -> list[dict[str, Any]]:
    """Fallback multi-row/col grid detector for borderless PDF tables via word coordinate clustering."""
    words = page.get_text('words')  # (x0, y0, x1, y1, word, block_no, line_no, word_no)
    if len(words) < 4:
        return []
    rows_by_y: dict[int, list[tuple[float, float, float, float, str]]] = collections.defaultdict(list)
    for x0, y0, x1, y1, w, *_ in words:
        y_bucket = round(y0 / 4.0) * 4
        rows_by_y[y_bucket].append((x0, y0, x1, y1, w))

    multi_col_rows = []
    for yk in sorted(rows_by_y):
        items = sorted(rows_by_y[yk], key=lambda t: t[0])
        # Group adjacent words in same cell (gap < 14pt) into columns
        cols: list[tuple[float, float, float, float, str]] = []
        for x0, y0, x1, y1, w in items:
            if cols and x0 - cols[-1][2] < 14.0:
                px0, py0, px1, py1, pw = cols[-1]
                cols[-1] = (px0, min(py0, y0), max(px1, x1), max(py1, y1), pw + ' ' + w)
            else:
                cols.append((x0, y0, x1, y1, w))
        if len(cols) >= 2:
            multi_col_rows.append(cols)

    if len(multi_col_rows) < 2:
        return []
    col_count = max(len(r) for r in multi_col_rows)
    if len({len(r) for r in multi_col_rows}) != 1:
        return []

    formatted_rows = []
    all_x0, all_y0, all_x1, all_y1 = [], [], [], []
    for r_i, cols in enumerate(multi_col_rows, 1):
        row_cells = []
        for c_i, (x0, y0, x1, y1, txt) in enumerate(cols, 1):
            all_x0.append(x0)
            all_y0.append(y0)
            all_x1.append(x1)
            all_y1.append(y1)
            row_cells.append({'row': r_i, 'column': c_i, 'text': txt, 'bbox': [x0, y0, x1, y1]})
        formatted_rows.append(row_cells)
    return [{
        'locator': f'page:{page_no}:objects:text-grid-table:1',
        'kind': 'pdf_text_grid_candidate',
        'details': {
            'page': page_no,
            'bbox': [min(all_x0), min(all_y0), max(all_x1), max(all_y1)],
            'row_count': len(formatted_rows),
            'column_count': col_count,
            'rows': formatted_rows,
            'detector': 'coordinate-text-grid',
        },
    }]


def extract_pdf_tables_and_images(pdf_path: str | Path) -> dict[str, Any]:
    """Extract PDF multi-row/column table candidates and image-region metadata safely (read-only)."""
    import fitz

    path = Path(pdf_path).resolve()
    before = sha(path)
    with fitz.open(path) as doc:
        ledger = pdf_objects(doc)
        text_grids: list[dict[str, Any]] = []
        for page_no, page in enumerate(doc, 1):
            if not any(u['kind'] == 'pdf_table_candidate' and u['details']['page'] == page_no for u in ledger['units']):
                text_grids.extend(_extract_text_grid_tables(page, page_no))
    if sha(path) != before:
        raise ValueError('PDF changed during extraction')

    tables = [u for u in ledger['units'] if u['kind'] == 'pdf_table_candidate'] + text_grids
    images = [u for u in ledger['units'] if u['kind'] == 'pdf_image_occurrence']
    image_resources = [u for u in ledger['units'] if u['kind'] == 'pdf_image_resource']
    return {
        'schema': 'apex-pdf-tables-images-v1',
        'source_sha256': before,
        'pages': ledger['pages'],
        'tables': tables,
        'image_regions': images,
        'image_resources': image_resources,
        'unique_image_stream_xrefs': ledger['unique_image_stream_xrefs'],
    }


def inspect_office_embedded_safely(office_path: str | Path) -> dict[str, Any]:
    """Safely inspect OOXML packages and embedded OLE/VBA binaries in memory without executing macros."""
    import olefile

    path = Path(office_path).resolve()
    before = sha(path)
    ledger = office_objects(path)

    ole_inspections: list[dict[str, Any]] = []
    has_vba_macros = False
    with safe_zip(path) as z:
        for name in sorted(z.namelist()):
            lower = name.lower()
            if 'vbaproject.bin' in lower or 'activex' in lower:
                has_vba_macros = True
            if lower.endswith('.bin') or '/embeddings/' in lower:
                raw = z.read(name)
                if raw[:8] == bytes.fromhex('d0cf11e0a1b11ae1'):
                    with olefile.OleFileIO(io.BytesIO(raw)) as ole:
                        streams = ['/'.join(s) for s in ole.listdir(streams=True, storages=False)]
                        if any('vba' in s.lower() or 'macro' in s.lower() for s in streams):
                            has_vba_macros = True
                        ole_inspections.append({
                            'part': name,
                            'sha256': hashlib.sha256(raw).hexdigest(),
                            'bytes': len(raw),
                            'is_ole_cfb': True,
                            'streams': streams,
                            'executed': False,
                        })
                elif zipfile.is_zipfile(io.BytesIO(raw)):
                    ole_inspections.append({
                        'part': name,
                        'sha256': hashlib.sha256(raw).hexdigest(),
                        'bytes': len(raw),
                        'is_ole_cfb': False,
                        'is_nested_ooxml': True,
                        'executed': False,
                    })
                else:
                    ole_inspections.append({
                        'part': name,
                        'sha256': hashlib.sha256(raw).hexdigest(),
                        'bytes': len(raw),
                        'is_ole_cfb': False,
                        'opaque': True,
                        'executed': False,
                    })

    if sha(path) != before:
        raise ValueError('office file changed during inspection')

    return {
        'schema': 'apex-office-safe-embedded-v1',
        'source_sha256': before,
        'has_vba_macros': has_vba_macros,
        'macros_executed': False,
        'ole_and_embedded': ole_inspections,
        'ledger_counts': ledger['counts'],
        'units': ledger['units'],
    }


def validate_bidirectional_traceability(
    inventory: dict[str, Any],
    claims: list[dict[str, Any]],
    slides: list[dict[str, Any]],
) -> dict[str, Any]:
    """Validate bidirectional Source <-> Claim <-> Slide traceability completeness."""
    errors: list[str] = []
    units_by_id = {u['id']: u for u in inventory.get('units', [])}
    claims_by_id = {c['id']: c for c in claims if c.get('id')}
    slides_by_id = {s['id']: s for s in slides if s.get('id')}

    if len(claims_by_id) != len(claims):
        errors.append('duplicate or missing claim IDs')
    if len(slides_by_id) != len(slides):
        errors.append('duplicate or missing slide IDs')

    source_to_claims: dict[str, set[str]] = collections.defaultdict(set)
    slide_to_claims_expected: dict[str, set[str]] = collections.defaultdict(set)

    # Forward: Claim -> Source & Claim -> Slide
    for cid, c in claims_by_id.items():
        sids = c.get('source_ids', [])
        if not sids:
            errors.append(f'claim {cid} has no source_ids')
        for sid in sids:
            if sid not in units_by_id:
                errors.append(f'claim {cid} references unknown source_id {sid}')
            else:
                source_to_claims[sid].add(cid)
        sl_ids = c.get('slide_ids', [])
        if not sl_ids:
            errors.append(f'claim {cid} has no slide_ids')
        for slid in sl_ids:
            if slid not in slides_by_id:
                errors.append(f'claim {cid} references unknown slide_id {slid}')
            else:
                slide_to_claims_expected[slid].add(cid)

    # Backward: Slide -> Claim -> Source
    for slid, sl in slides_by_id.items():
        declared_claims = set(sl.get('claim_ids', []))
        if not declared_claims:
            errors.append(f'slide {slid} has no claim_ids')
        for cid in declared_claims:
            if cid not in claims_by_id:
                errors.append(f'slide {slid} references unknown claim_id {cid}')
        if declared_claims != slide_to_claims_expected.get(slid, set()):
            errors.append(
                f'slide {slid} bidirectional claim mismatch: slide={sorted(declared_claims)} vs claims={sorted(slide_to_claims_expected.get(slid, set()))}'
            )

    # Check unmapped source units (excluding explicit non-claim dispositions if provided)
    dispositions = {d['source_id']: d['status'] for d in inventory.get('dispositions', [])}
    unmapped_sources: list[str] = []
    for sid in sorted(units_by_id):
        disp = dispositions.get(sid)
        if disp in ('excluded', 'reference'):
            if source_to_claims.get(sid):
                errors.append(f'excluded/reference source {sid} unexpectedly bound to claims')
            continue
        if not source_to_claims.get(sid):
            unmapped_sources.append(sid)
            errors.append(f'unmapped source unit without claim: {sid}')

    return {
        'schema': 'apex-bidirectional-trace-v1',
        'status': 'BIDIRECTIONAL_TRACE_PASS' if not errors else 'BLOCKED_TRACE_GAP',
        'source_count': len(units_by_id),
        'claim_count': len(claims_by_id),
        'slide_count': len(slides_by_id),
        'unmapped_sources': unmapped_sources,
        'errors': errors,
    }


def _probe_hancom_com_subprocess(file_path: Path, timeout: int) -> dict[str, Any]:
    code = (
        'import json, sys\n'
        'from pathlib import Path\n'
        'p = Path(sys.argv[1])\n'
        'res = {"com_available": False, "registered_security_module": False, '
        '"open_succeeded": False, "version": None, "text_preview": "", "error": None}\n'
        'try:\n'
        '    import win32com.client, pythoncom\n'
        '    pythoncom.CoInitialize()\n'
        '    hwp = win32com.client.DispatchEx("HWPFrame.HwpObject")\n'
        '    res["com_available"] = True\n'
        '    try:\n'
        '        res["version"] = str(getattr(hwp, "Version", ""))\n'
        '        try:\n'
        '            res["registered_security_module"] = bool(hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule"))\n'
        '        except Exception:\n'
        '            pass\n'
        '        try:\n'
        '            ok = bool(hwp.Open(str(p), "", "suspendpassword:true;forceopen:true"))\n'
        '            res["open_succeeded"] = ok\n'
        '            if ok:\n'
        '                txt = hwp.GetTextFile("TEXT", "") or ""\n'
        '                res["text_preview"] = txt[:400]\n'
        '        except Exception as exc:\n'
        '            res["error"] = str(exc)\n'
        '    finally:\n'
        '        try:\n'
        '            hwp.Clear(1)\n'
        '        except Exception:\n'
        '            pass\n'
        '        try:\n'
        '            hwp.Quit()\n'
        '        except Exception:\n'
        '            pass\n'
        '        del hwp\n'
        '        pythoncom.CoUninitialize()\n'
        'except Exception as exc:\n'
        '    res["error"] = str(exc)\n'
        'print(json.dumps(res, ensure_ascii=False))\n'
    )
    proc = subprocess.Popen(
        [sys.executable, '-c', code, str(file_path)],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    try:
        stdout, stderr = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        proc.kill()
        proc.communicate()
        return {
            'com_available': False,
            'timed_out': True,
            'error': f'Hancom COM probe timed out after {timeout}s and was terminated safely',
        }
    if proc.returncode != 0 or not stdout.strip():
        return {
            'com_available': False,
            'timed_out': False,
            'error': (stderr or stdout or f'exit {proc.returncode}')[-500:],
        }
    try:
        parsed = json.loads(stdout.strip().splitlines()[-1])
        parsed['timed_out'] = False
        return parsed
    except Exception as exc:
        return {'com_available': False, 'timed_out': False, 'error': str(exc)}


def verify_hancom_windows(
    hwp_or_hwpx_path: str | Path,
    out_dir: str | Path | None = None,
    *,
    timeout: int = 15,
    probe_com: bool = True,
) -> dict[str, Any]:
    """Verify HWP/HWPX structure cleanly via apex58_hancom + olefile/zipfile and probe Windows Hancom 2024 COM."""
    import olefile

    path = Path(hwp_or_hwpx_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f'Hancom document not found: {path}')
    ext = path.suffix.lower()
    if ext not in ('.hwp', '.hwpx'):
        raise ValueError(f'expected .hwp or .hwpx, got {ext}')

    before = sha(path)
    units = hancom_extract(path)

    container_info: dict[str, Any] = {'format': ext.lstrip('.').upper()}
    if ext == '.hwp':
        with olefile.OleFileIO(path) as ole:
            container_info['ole_streams'] = ['/'.join(s) for s in ole.listdir(streams=True, storages=False)]
    else:
        with safe_zip(path) as z:
            container_info['zip_members'] = sorted(z.namelist())
            container_info['mimetype'] = z.read('mimetype').decode('utf-8', errors='replace').strip()

    counts = dict(collections.Counter(u['kind'] for u in units))
    text_units = [u for u in units if u['kind'] == 'text']

    hwp_exe_exists = HANCOM_2024_EXE.is_file()
    if probe_com and os.name == 'nt' and hwp_exe_exists:
        com_probe = _probe_hancom_com_subprocess(path, timeout=timeout)
    else:
        com_probe = {
            'com_available': False,
            'timed_out': False,
            'skipped_reason': 'probe_com=False' if not probe_com else 'Hancom 2024 Hwp.exe unavailable',
        }

    if sha(path) != before:
        raise ValueError('source Hancom file changed during verification')

    report = {
        'schema': 'apex-hancom-windows-verify-v1',
        'file': str(path),
        'source_sha256': before,
        'hancom_2024_exe': str(HANCOM_2024_EXE),
        'hancom_2024_exe_exists': hwp_exe_exists,
        'container': container_info,
        'unit_counts': counts,
        'text_unit_count': len(text_units),
        'table_count': counts.get('table', 0),
        'cell_count': counts.get('cell', 0),
        'com_probe': com_probe,
        'status': (
            'HANCOM_WINDOWS_VERIFIED'
            if hwp_exe_exists and text_units and (not probe_com or com_probe.get('com_available'))
            else 'HANCOM_STRUCTURE_ONLY'
        ),
    }

    if out_dir is not None:
        out = Path(out_dir).resolve()
        out.mkdir(parents=True, exist_ok=True)
        save(out / 'hancom-verify.json', report)
    return report
