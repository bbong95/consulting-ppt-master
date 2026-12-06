#!/usr/bin/env python3
"""APEX V7.1.0 Offline Deterministic Inspection Evidence Engine (`apex100_inspection_evidence.py`).

100% offline, deterministic, No-AI inspection evidence extraction, ranking, original
capture with derived redaction audit, finding linkage, and SHA-256 staleness retest.

Supported formats (8): .hwp, .hwpx, .pdf, .pptx, .docx, .xlsx, .xlsm, .txt
- Zero LLM calls, zero network calls, zero macro execution.
- Strict denominator separation: total_criteria, evaluated_count, pass_count,
  fail_count, needs_human_review_count, missing_count, not_applicable_count, stale_count.
- NEVER collapses MISSING or NEEDS_HUMAN_REVIEW into PASS.
- Automatically marks affected judgments STALE when linked file SHA-256 changes.
"""
from __future__ import annotations

import collections
import datetime as _dt
import hashlib
import json
import re
import sys
import textwrap
from pathlib import Path
from typing import Any

import fitz
import openpyxl
from docx import Document
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from apex56_integrity import DOTS, norm, sha
from apex58_hancom import extract_hwp, extract_hwpx
from apex89_evidence_gate import is_reparse_or_symlink, safe_inspect_zip, sha256_file
from apex_platform import find_korean_font_file

__all__ = [
    'SUPPORTED_INSPECTION_FORMATS',
    'JUDGMENT_STATES',
    'DEFAULT_PII_REDACT_PATTERNS',
    'extract_document_units',
    'derive_acceptance_criteria',
    'rank_evidence',
    'capture_original',
    'link_findings',
    'retest',
]

SUPPORTED_INSPECTION_FORMATS: tuple[str, ...] = (
    '.hwp', '.hwpx', '.pdf', '.pptx', '.docx', '.xlsx', '.xlsm', '.txt',
)

JUDGMENT_STATES: tuple[str, ...] = (
    'PASS',
    'FAIL',
    'NEEDS_HUMAN_REVIEW',
    'MISSING',
    'NOT_APPLICABLE',
    'STALE',
)

DEFAULT_PII_REDACT_PATTERNS: tuple[str, ...] = (
    r'\b\d{6}[-\s]?[1-4]\d{6}\b',
    r'\b(?:01[016789]|02|0[3-9]\d)[-\s.]?\d{3,4}[-\s.]?\d{4}\b',
    r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}',
    r'\b\d{2,6}-\d{2,6}-\d{2,8}(?:-\d{1,4})?\b',
)

_TOKEN_RE = re.compile(r'[A-Za-z0-9가-힣]{2,}(?:-[A-Za-z0-9가-힣]+)*')
_REQ_ID_RE = re.compile(r'\b([A-Z]{2,6}-\d{1,4}(?:-\d{1,3})?)\b')
_OPEN_FINDING_STATES = frozenset({
    'OPEN', 'RESPONSE_PROPOSED', 'CORRECTION_IN_PROGRESS', 'RETEST_PENDING', 'REOPENED',
})


def _utc_now() -> str:
    return _dt.datetime.now(_dt.timezone.utc).isoformat()


def _strip_dots(text: Any) -> str:
    s = str(text if text is not None else '')
    for ch in DOTS:
        s = s.replace(ch, ', ')
    return re.sub(r' +', ' ', s).strip()


def _tokenize(text: str) -> set[str]:
    return {m.group(0).lower() for m in _TOKEN_RE.finditer(text or '')}


def _safe_path_check(path: str | Path) -> Path:
    raw = Path(path)
    if is_reparse_or_symlink(raw):
        raise ValueError(f'Symlink or reparse point rejected: {raw}')
    if not raw.is_file():
        raise FileNotFoundError(f'Source file not found: {raw}')
    ext = raw.suffix.lower()
    if ext not in SUPPORTED_INSPECTION_FORMATS:
        raise ValueError(f'Unsupported inspection format {ext!r}; supported={SUPPORTED_INSPECTION_FORMATS}')
    return raw.resolve()


def _inspect_archive_security(path: Path) -> dict[str, Any]:
    """Validate ZIP-based Office/HWPX packages safely without executing macros."""
    ext = path.suffix.lower()
    res = safe_inspect_zip(path)
    findings = list(res.get('findings', []))
    macro_present = False
    critical_errors: list[dict[str, Any]] = []
    for f in findings:
        code = f.get('code')
        detail = str(f.get('detail', '')).lower().replace('\\', '/')
        if code == 'MACRO_OR_EXECUTABLE_MEMBER' and ext == '.xlsm' and detail in ('xl/vbaproject.bin', 'xl/vbadata.xml'):
            macro_present = True
            continue
        if f.get('severity') in ('CRITICAL', 'HIGH'):
            critical_errors.append(f)
    if critical_errors:
        raise ValueError(f'Archive security check blocked {path.name}: {critical_errors}')
    return {
        'safe': True,
        'macro_present': macro_present,
        'macro_executed': False,
        'member_count': len(res.get('members', [])),
    }


def extract_document_units(source_path: str | Path) -> dict[str, Any]:
    """Deterministically extract locatable text/table units from any of the 8 supported formats."""
    p = _safe_path_check(source_path)
    ext = p.suffix.lower()
    file_hash = sha256_file(p)
    units: list[dict[str, Any]] = []
    sec_meta: dict[str, Any] = {'macro_present': False, 'macro_executed': False, 'security_status': 'VERIFIED_SAFE'}

    if ext in ('.hwpx', '.docx', '.pptx', '.xlsx', '.xlsm'):
        sec_meta.update(_inspect_archive_security(p))

    if ext == '.txt':
        raw_bytes = p.read_bytes()
        text = None
        for enc in ('utf-8-sig', 'utf-8', 'cp949'):
            try:
                text = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError(f'Unable to decode text file safely: {p}')
        for idx, line in enumerate(text.splitlines(), 1):
            if line.strip():
                units.append({
                    'locator': f'line:{idx}',
                    'page_or_sheet': f'line:{idx}',
                    'text': line.strip(),
                    'kind': 'text',
                })

    elif ext == '.pdf':
        with fitz.open(p) as doc:
            for pno, page in enumerate(doc, 1):
                txt = (page.get_text('text') or '').strip()
                if txt:
                    units.append({
                        'locator': f'page:{pno}',
                        'page_or_sheet': pno,
                        'text': txt,
                        'kind': 'page_text',
                    })
                try:
                    tabs = page.find_tables().tables
                    for ti, tbl in enumerate(tabs):
                        rows = tbl.extract()
                        flat = ' | '.join(
                            ' '.join((c or '').split())
                            for r in rows for c in r if c and str(c).strip()
                        )
                        if flat.strip():
                            units.append({
                                'locator': f'page:{pno}:table:{ti}',
                                'page_or_sheet': pno,
                                'text': flat,
                                'kind': 'table',
                                'rows': len(rows),
                                'cols': len(rows[0]) if rows else 0,
                            })
                except Exception:
                    pass

    elif ext == '.docx':
        doc = Document(str(p))
        for pi, para in enumerate(doc.paragraphs, 1):
            t = (para.text or '').strip()
            if t:
                style_name = para.style.name if para.style else ''
                units.append({
                    'locator': f'para:{pi}',
                    'page_or_sheet': f'para:{pi}',
                    'text': t,
                    'kind': 'heading' if 'Heading' in str(style_name) else 'paragraph',
                    'style': style_name,
                })
        for ti, tbl in enumerate(doc.tables):
            for ri, row in enumerate(tbl.rows):
                vals = [' '.join((c.text or '').split()) for c in row.cells]
                joined = ' | '.join(v for v in vals if v)
                if joined:
                    units.append({
                        'locator': f'table:{ti}:row:{ri}',
                        'page_or_sheet': f'table:{ti}',
                        'text': joined,
                        'kind': 'table_row',
                        'cells': vals,
                    })

    elif ext == '.pptx':
        prs = Presentation(str(p))
        for si, slide in enumerate(prs.slides, 1):
            parts: list[str] = []
            for sh_idx, shape in enumerate(slide.shapes, 1):
                if shape.has_text_frame:
                    t = ' '.join((shape.text_frame.text or '').split())
                    if t:
                        parts.append(t)
                        units.append({
                            'locator': f'slide:{si}:shape:{sh_idx}',
                            'page_or_sheet': si,
                            'text': t,
                            'kind': 'slide_text',
                        })
                elif shape.has_table:
                    for ri, row in enumerate(shape.table.rows):
                        vals = [' '.join((c.text or '').split()) for c in row.cells]
                        joined = ' | '.join(v for v in vals if v)
                        if joined:
                            parts.append(joined)
                            units.append({
                                'locator': f'slide:{si}:table:{sh_idx}:row:{ri}',
                                'page_or_sheet': si,
                                'text': joined,
                                'kind': 'slide_table_row',
                            })
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                nt = ' '.join((slide.notes_slide.notes_text_frame.text or '').split())
                if nt:
                    units.append({
                        'locator': f'slide:{si}:notes',
                        'page_or_sheet': si,
                        'text': nt,
                        'kind': 'slide_notes',
                    })

    elif ext in ('.xlsx', '.xlsm'):
        wb = openpyxl.load_workbook(str(p), read_only=True, data_only=False, keep_links=False)
        try:
            for ws in wb.worksheets:
                for r_idx, row in enumerate(ws.iter_rows(values_only=False), 1):
                    row_vals: list[str] = []
                    for c in row:
                        if c.value is not None:
                            val_str = str(c.value).strip()
                            if val_str:
                                row_vals.append(f'{c.coordinate}={val_str}')
                                units.append({
                                    'locator': f'{ws.title}!{c.coordinate}',
                                    'page_or_sheet': ws.title,
                                    'text': val_str,
                                    'kind': 'formula' if (isinstance(c.value, str) and c.value.startswith('=')) else 'cell',
                                })
                    if row_vals:
                        units.append({
                            'locator': f'{ws.title}!row:{r_idx}',
                            'page_or_sheet': ws.title,
                            'text': ' | '.join(row_vals),
                            'kind': 'sheet_row',
                        })
        finally:
            wb.close()

    elif ext == '.hwp':
        raw_units = extract_hwp(str(p))
        for u in raw_units:
            txt = str(u.get('text') or '').strip()
            if txt or u.get('kind') == 'table':
                units.append({
                    'locator': u['locator'],
                    'page_or_sheet': str(u['locator']).split(':')[0],
                    'text': txt or f"[table {u.get('details', {}).get('rows', '?')}x{u.get('details', {}).get('cols', '?')}]",
                    'kind': u.get('kind', 'text'),
                    'details': u.get('details', {}),
                })

    elif ext == '.hwpx':
        raw_units = extract_hwpx(str(p))
        for u in raw_units:
            txt = str(u.get('text') or '').strip()
            if txt or u.get('kind') == 'table':
                units.append({
                    'locator': u['locator'],
                    'page_or_sheet': str(u['locator']).split('/')[1] if '/' in str(u['locator']) else 'section0.xml',
                    'text': txt or f"[table {u.get('details', {}).get('rows', '?')}x{u.get('details', {}).get('cols', '?')}]",
                    'kind': u.get('kind', 'text'),
                    'details': u.get('details', {}),
                })

    if sha256_file(p) != file_hash:
        raise ValueError(f'Source file mutated during extraction: {p}')

    return {
        'source_path': str(p),
        'file_name': p.name,
        'format': ext,
        'source_sha256': file_hash,
        'unit_count': len(units),
        'units': units,
        **sec_meta,
    }


# ---------------------------------------------------------------------------
# Public API 1: derive_acceptance_criteria
# ---------------------------------------------------------------------------

def derive_acceptance_criteria(rfp_or_contract_data: dict[str, Any] | list[dict[str, Any]] | str | Path) -> dict[str, Any]:
    """Derive deterministic inspection acceptance criteria preserving official IDs and separating denominators."""
    if isinstance(rfp_or_contract_data, (str, Path)):
        p = Path(rfp_or_contract_data)
        if is_reparse_or_symlink(p):
            raise ValueError(f'Symlink rejected: {p}')
        data = json.loads(p.read_text(encoding='utf-8-sig'))
    else:
        data = rfp_or_contract_data

    if isinstance(data, list):
        raw_items = data
        source_meta = {'source_type': 'list_input'}
    elif isinstance(data, dict):
        raw_items = (
            data.get('requirements')
            or data.get('criteria')
            or data.get('contract_items')
            or data.get('items')
            or []
        )
        source_meta = {
            'project_name': data.get('project_name') or data.get('title') or '',
            'baseline_id': data.get('baseline_id') or data.get('contract_id') or '',
            'source_sha256': data.get('source_sha256') or '',
        }
    else:
        raise ValueError('rfp_or_contract_data must be dict, list, or JSON file path')

    criteria: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    official_ids: set[str] = set()
    total_subconditions = 0

    for idx, item in enumerate(raw_items, 1):
        if not isinstance(item, dict):
            continue
        cid = str(
            item.get('criterion_id')
            or item.get('req_id')
            or item.get('id')
            or item.get('requirement_id')
            or f'CRIT-{idx:03d}'
        ).strip()
        if cid in seen_ids:
            cid = f'{cid}#{idx}'
        seen_ids.add(cid)

        is_official = bool(item.get('is_official_id', bool(_REQ_ID_RE.match(cid))))
        if is_official:
            official_ids.add(cid)

        title = str(item.get('title') or item.get('name') or item.get('requirement_name') or cid).strip()
        description = str(
            item.get('description')
            or item.get('definition')
            or item.get('acceptance_criteria')
            or item.get('detail')
            or ''
        ).strip()

        raw_subs = item.get('subconditions') or item.get('details') or item.get('sub_items') or []
        subconditions: list[dict[str, Any]] = []
        if isinstance(raw_subs, list):
            for s_idx, sub in enumerate(raw_subs, 1):
                sub_txt = sub.get('text', '') if isinstance(sub, dict) else str(sub)
                if str(sub_txt).strip():
                    subconditions.append({
                        'sub_id': f'{cid}-SUB-{s_idx:02d}',
                        'parent_id': cid,
                        'text': str(sub_txt).strip(),
                    })
        total_subconditions += len(subconditions)

        deliverables = item.get('deliverables') or item.get('expected_deliverables') or []
        if isinstance(deliverables, str):
            deliverables = [x.strip() for x in deliverables.split(',') if x.strip()]

        verification_methods = item.get('verification_methods') or item.get('inspection_method') or []
        if isinstance(verification_methods, str):
            verification_methods = [verification_methods]

        keywords = sorted(_tokenize(' '.join([
            cid, title, description,
            ' '.join(str(d) for d in deliverables),
            ' '.join(s['text'] for s in subconditions),
        ])))

        criteria.append({
            'criterion_id': cid,
            'official_requirement_id': cid if is_official else None,
            'is_official_id': is_official,
            'category': str(item.get('category') or item.get('domain') or 'GENERAL'),
            'title': title,
            'description': description,
            'expected_deliverables': list(deliverables),
            'verification_methods': list(verification_methods),
            'subconditions': subconditions,
            'keywords': keywords,
            'mandatory': bool(item.get('mandatory', True)),
            'source_span': item.get('source_span') or item.get('location') or '',
            'human_review': item.get('human_review'),
        })

    return {
        'schema': 'apex-inspection-criteria-v1',
        'ai_used': False,
        'generated_at': _utc_now(),
        'source_meta': source_meta,
        'criteria': criteria,
        'denominators': {
            'total_criteria': len(criteria),
            'official_requirement_count': len(official_ids),
            'subcondition_count': total_subconditions,
        },
    }


# ---------------------------------------------------------------------------
# Public API 2: rank_evidence
# ---------------------------------------------------------------------------

def rank_evidence(
    criteria: dict[str, Any] | list[dict[str, Any]],
    candidate_files: list[str | Path],
    *,
    top_k: int = 5,
    min_candidate_score: float = 0.15,
) -> dict[str, Any]:
    """Deterministically rank candidate evidence units across 8 document formats without AI."""
    crit_list = criteria.get('criteria', []) if isinstance(criteria, dict) else list(criteria)
    indexed_files: list[dict[str, Any]] = []
    all_units: list[tuple[dict[str, Any], dict[str, Any], set[str]]] = []

    for fp in candidate_files:
        doc_info = extract_document_units(fp)
        file_meta = {
            'source_path': doc_info['source_path'],
            'file_name': doc_info['file_name'],
            'format': doc_info['format'],
            'source_sha256': doc_info['source_sha256'],
            'unit_count': doc_info['unit_count'],
            'macro_present': doc_info['macro_present'],
            'macro_executed': doc_info['macro_executed'],
            'security_status': doc_info['security_status'],
        }
        indexed_files.append(file_meta)
        for u in doc_info['units']:
            all_units.append((file_meta, u, _tokenize(u.get('text', ''))))

    rankings: dict[str, dict[str, Any]] = {}
    candidates_found = 0
    needs_review_count = 0

    for crit in crit_list:
        cid = crit['criterion_id']
        crit_tokens = set(crit.get('keywords') or _tokenize(f"{cid} {crit.get('title', '')} {crit.get('description', '')}"))
        crit_title_tokens = _tokenize(crit.get('title', ''))
        deliv_tokens = _tokenize(' '.join(crit.get('expected_deliverables', [])))
        scored: list[dict[str, Any]] = []

        for fmeta, unit, u_tokens in all_units:
            utext = unit.get('text', '')
            if not utext:
                continue
            exact_id_hit = norm(cid) in norm(utext)
            overlap = crit_tokens & u_tokens
            if not exact_id_hit and not overlap:
                continue
            cov = len(overlap) / max(1, len(crit_tokens))
            title_cov = len(crit_title_tokens & u_tokens) / max(1, len(crit_title_tokens)) if crit_title_tokens else 0.0
            deliv_cov = len(deliv_tokens & u_tokens) / max(1, len(deliv_tokens)) if deliv_tokens else 0.0
            score = (0.55 if exact_id_hit else 0.0) + 0.30 * cov + 0.20 * title_cov + 0.15 * deliv_cov
            score = round(min(1.0, score), 4)
            if score >= min_candidate_score or exact_id_hit:
                scored.append({
                    'criterion_id': cid,
                    'source_path': fmeta['source_path'],
                    'file_name': fmeta['file_name'],
                    'format': fmeta['format'],
                    'source_sha256': fmeta['source_sha256'],
                    'locator': unit['locator'],
                    'page_or_sheet': unit['page_or_sheet'],
                    'kind': unit['kind'],
                    'score': score,
                    'exact_id_match': exact_id_hit,
                    'matched_tokens': sorted(overlap)[:15],
                    'snippet': utext[:240],
                })

        scored.sort(key=lambda x: (-x['score'], not x['exact_id_match'], x['file_name'], str(x['locator'])))
        top_cands = scored[:top_k]

        # Ambiguity / empty check: never auto-accept; 0 or tied/low candidates => NEEDS_HUMAN_REVIEW
        top_score = top_cands[0]['score'] if top_cands else 0.0
        tied = len(top_cands) >= 2 and abs(top_cands[0]['score'] - top_cands[1]['score']) < 0.02 and not top_cands[0]['exact_id_match']
        if not top_cands or top_score < 0.30 or tied:
            cand_status = 'NEEDS_HUMAN_REVIEW'
            needs_review_count += 1
            reason = 'no_candidate_found' if not top_cands else ('ambiguous_tie' if tied else 'low_confidence_score')
        else:
            cand_status = 'CANDIDATE_FOUND'
            candidates_found += 1
            reason = 'deterministic_match_awaiting_human_approval'

        rankings[cid] = {
            'criterion_id': cid,
            'status': cand_status,
            'reason': reason,
            'top_score': top_score,
            'candidate_count': len(top_cands),
            'candidates': top_cands,
        }

    return {
        'schema': 'apex-inspection-ranking-v1',
        'ai_used': False,
        'ranked_at': _utc_now(),
        'files_indexed': indexed_files,
        'rankings': rankings,
        'summary': {
            'total_criteria': len(crit_list),
            'total_source_files': len(indexed_files),
            'candidates_found_count': candidates_found,
            'needs_human_review_count': needs_review_count,
        },
    }


# ---------------------------------------------------------------------------
# Public API 3: capture_original
# ---------------------------------------------------------------------------

def _apply_redactions(
    text: str,
    patterns: list[str],
    locator_label: str,
) -> tuple[str, list[dict[str, Any]]]:
    redacted = text
    logs: list[dict[str, Any]] = []
    for pat in patterns:
        try:
            rx = re.compile(pat)
        except re.error:
            rx = re.compile(re.escape(pat))
        matches = list(rx.finditer(redacted))
        if matches:
            redacted = rx.sub('[REDACTED]', redacted)
            logs.append({
                'pattern': pat,
                'match_count': len(matches),
                'locator': locator_label,
                'applied_to': 'DERIVED_CAPTURE_ONLY',
                'original_modified': False,
            })
    return redacted, logs


def _render_text_card_png(
    out_png: Path,
    *,
    title: str,
    subtitle: str,
    lines: list[str],
) -> None:
    """Render deterministic Pillow visual evidence card for non-PDF structured slices."""
    width = 1280
    line_h = 26
    wrapped: list[str] = []
    for ln in lines[:60]:
        parts = textwrap.wrap(ln, width=88) or ['']
        wrapped.extend(parts)
    wrapped = wrapped[:48]
    height = max(420, 140 + len(wrapped) * line_h + 40)

    img = Image.new('RGB', (width, height), '#FFFFFF')
    draw = ImageDraw.Draw(img)
    try:
        font_path = find_korean_font_file()
        title_font = ImageFont.truetype(font_path, 20)
        sub_font = ImageFont.truetype(font_path, 14)
        body_font = ImageFont.truetype(font_path, 15)
    except Exception:
        title_font = ImageFont.load_default()
        sub_font = ImageFont.load_default()
        body_font = ImageFont.load_default()

    draw.rectangle([0, 0, width, 96], fill='#0F172A')
    draw.text((28, 20), title, fill='#FFFFFF', font=title_font)
    draw.text((28, 56), subtitle, fill='#CBD5E1', font=sub_font)
    y = 118
    for ln in wrapped:
        draw.text((28, y), ln, fill='#1E293B', font=body_font)
        y += line_h
    draw.rectangle([16, 104, width - 16, height - 16], outline='#CBD5E1', width=2)
    img.save(str(out_png), format='PNG')


def capture_original(
    source_path: str | Path,
    page_or_sheet: int | str | None,
    out_dir: str | Path,
    redact_patterns: list[str] | tuple[str, ...] | str | None = None,
    *,
    criterion_id: str | None = None,
) -> dict[str, Any]:
    """Capture original evidence slice across all 8 formats and bind source + capture SHA-256."""
    p = _safe_path_check(source_path)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    source_hash = sha256_file(p)
    ext = p.suffix.lower()

    if redact_patterns is None:
        patterns: list[str] = []
    elif redact_patterns == 'DEFAULT_PII':
        patterns = list(DEFAULT_PII_REDACT_PATTERNS)
    elif isinstance(redact_patterns, str):
        patterns = [redact_patterns]
    else:
        patterns = [str(x) for x in redact_patterns if str(x)]

    selector_label = '1' if page_or_sheet is None else str(page_or_sheet)
    cap_seed = f'{source_hash}:{selector_label}:{ext}'
    capture_id = 'CAP-' + hashlib.sha256(cap_seed.encode('utf-8')).hexdigest()[:16].upper()
    png_path = out / f'{capture_id}.png'
    json_path = out / f'{capture_id}.json'

    redaction_audit_log: list[dict[str, Any]] = []
    extracted_lines: list[str] = []
    security_notes: dict[str, Any] = {'macro_present': False, 'macro_executed': False}

    if ext == '.pdf':
        if page_or_sheet is None:
            pno = 1
        elif isinstance(page_or_sheet, int):
            pno = page_or_sheet
        else:
            m = re.fullmatch(r'(?:page:)?(\d+)', str(page_or_sheet))
            if not m:
                raise ValueError('Invalid PDF page selector')
            pno = int(m.group(1))
        with fitz.open(p) as doc:
            if pno < 1 or pno > len(doc):
                raise ValueError(f'PDF page {pno} out of range 1..{len(doc)} for {p.name}')
            page = doc[pno - 1]
            raw_text = (page.get_text('text') or '').strip()
            red_text, logs = _apply_redactions(raw_text, patterns, f'page:{pno}')
            redaction_audit_log.extend(logs)
            extracted_lines = [ln.strip() for ln in red_text.splitlines() if ln.strip()]

            # Render actual original PDF page pixels (and mask matched bboxes on derived PNG copy only)
            pix = page.get_pixmap(dpi=150)
            img = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
            if patterns:
                draw = ImageDraw.Draw(img)
                scale_x = pix.width / max(1.0, page.rect.width)
                scale_y = pix.height / max(1.0, page.rect.height)
                words = page.get_text('words')
                for w in words:
                    wx0, wy0, wx1, wy1, wtext = w[0], w[1], w[2], w[3], str(w[4])
                    for pat in patterns:
                        try:
                            rx = re.compile(pat)
                        except re.error:
                            rx = re.compile(re.escape(pat))
                        if rx.search(wtext):
                            draw.rectangle(
                                [wx0 * scale_x, wy0 * scale_y, wx1 * scale_x, wy1 * scale_y],
                                fill='#000000',
                            )
            img.save(str(png_path), format='PNG')
            selector_label = f'page:{pno}'
    else:
        doc_info = extract_document_units(p)
        security_notes = {
            'macro_present': doc_info['macro_present'],
            'macro_executed': doc_info['macro_executed'],
            'security_status': doc_info['security_status'],
        }
        units = doc_info['units']
        if page_or_sheet is not None:
            sel = str(page_or_sheet).strip()
            filtered = [
                u for u in units
                if str(u.get('page_or_sheet', '')) == sel
                or str(u.get('locator', '')) == sel
                or str(u.get('locator', '')).startswith(sel + ':')
                or str(u.get('locator', '')).startswith(sel + '/')
                or (sel.isdigit() and str(u.get('page_or_sheet', '')) in (sel, f'slide:{sel}', f'para:{sel}', f'line:{sel}'))
            ]
            # For xlsx/xlsm, support 1-based sheet index
            if not filtered and ext in ('.xlsx', '.xlsm') and sel.isdigit():
                sheets = []
                for u in units:
                    sh = str(u.get('page_or_sheet', ''))
                    if sh not in sheets:
                        sheets.append(sh)
                idx = int(sel) - 1
                if 0 <= idx < len(sheets):
                    target_sh = sheets[idx]
                    filtered = [u for u in units if u.get('page_or_sheet') == target_sh]
                    selector_label = target_sh
            if not filtered:
                raise ValueError(f'No document units match selector {sel!r}')
            units = filtered

        for u in units:
            txt = str(u.get('text') or '').strip()
            if not txt:
                continue
            red_txt, logs = _apply_redactions(txt, patterns, str(u.get('locator', '')))
            redaction_audit_log.extend(logs)
            extracted_lines.append(f"[{u['locator']}] {red_txt}")

        _render_text_card_png(
            png_path,
            title=_strip_dots(f'추출 텍스트 검토용 (원본 화면 아님) | {p.name} ({selector_label})'),
            subtitle=f'Source SHA-256: {source_hash[:24]}... | Format: {ext} | Macro Executed: False',
            lines=extracted_lines or ['(추출된 텍스트 없음 - 시각 검토 필요)'],
        )

    if sha256_file(p) != source_hash:
        raise ValueError(f'Original file modified during capture: {p}')

    capture_png_hash = sha256_file(png_path)
    record: dict[str, Any] = {
        'schema': 'apex-inspection-capture-v1',
        'capture_id': capture_id,
        'criterion_id': criterion_id,
        'source_path': str(p),
        'file_name': p.name,
        'format': ext,
        'page_or_sheet': selector_label,
        'source_sha256': source_hash,
        'capture_path': str(png_path.resolve()),
        'capture_sha256': capture_png_hash,
        'capture_json_path': str(json_path.resolve()),
        'extracted_lines': extracted_lines,
        'redaction_applied': bool(redaction_audit_log),
        'redaction_audit_log': redaction_audit_log,
        'security_notes': security_notes,
        'captured_at': _utc_now(),
        'status': 'CAPTURED_REVIEW_REQUIRED',
        'capture_kind': 'PDF_PAGE_RENDER' if ext == '.pdf' else 'EXTRACTED_TEXT_PREVIEW',
        'native_visual_capture': ext == '.pdf',
        'redaction_visual_verified': False,
        'original_file_untouched': True,
    }
    json_path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding='utf-8')
    record['capture_json_sha256'] = sha256_file(json_path)
    return record


# ---------------------------------------------------------------------------
# Public API 4: link_findings
# ---------------------------------------------------------------------------

def _check_capture_integrity(cap: dict[str, Any]) -> tuple[bool, str | None]:
    src = Path(str(cap.get('source_path') or ''))
    expected_src_sha = str(cap.get('source_sha256') or '')
    if src.is_file() and expected_src_sha:
        actual_src_sha = sha256_file(src)
        if actual_src_sha != expected_src_sha:
            return False, f'source_sha256_changed:{expected_src_sha[:12]}->{actual_src_sha[:12]}'
    elif expected_src_sha and not src.is_file():
        return False, 'source_file_missing'

    cap_path = Path(str(cap.get('capture_path') or ''))
    expected_cap_sha = str(cap.get('capture_sha256') or '')
    if cap_path.is_file() and expected_cap_sha:
        actual_cap_sha = sha256_file(cap_path)
        if actual_cap_sha != expected_cap_sha:
            return False, f'capture_sha256_changed:{expected_cap_sha[:12]}->{actual_cap_sha[:12]}'
    return True, None


def _compute_denominators(
    judgments: list[dict[str, Any]],
    captures_list: list[dict[str, Any]],
) -> dict[str, Any]:
    counts = collections.Counter(j['status'] for j in judgments)
    total_criteria = len(judgments)
    pass_count = counts.get('PASS', 0)
    fail_count = counts.get('FAIL', 0)
    evaluated_count = pass_count + fail_count
    needs_human_review_count = counts.get('NEEDS_HUMAN_REVIEW', 0)
    missing_count = counts.get('MISSING', 0)
    not_applicable_count = counts.get('NOT_APPLICABLE', 0)
    stale_count = counts.get('STALE', 0)
    unique_files = {str(c.get('source_path', '')) for c in captures_list if c.get('source_path')}

    return {
        'total_criteria': total_criteria,
        'evaluated_count': evaluated_count,
        'pass_count': pass_count,
        'fail_count': fail_count,
        'needs_human_review_count': needs_human_review_count,
        'missing_count': missing_count,
        'not_applicable_count': not_applicable_count,
        'stale_count': stale_count,
        'total_captures': len(captures_list),
        'total_source_files': len(unique_files),
        'pass_rate_over_total': round(pass_count / total_criteria, 4) if total_criteria else 0.0,
        'pass_rate_over_evaluated': round(pass_count / evaluated_count, 4) if evaluated_count else 0.0,
    }


def link_findings(
    criteria: dict[str, Any] | list[dict[str, Any]],
    evidence_captures: list[dict[str, Any]] | dict[str, list[dict[str, Any]]],
    findings: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Link criteria, original captures, and findings with strict non-collapsing denominators."""
    crit_list = criteria.get('criteria', []) if isinstance(criteria, dict) else list(criteria)
    captures_by_crit: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    all_captures: list[dict[str, Any]] = []

    if isinstance(evidence_captures, dict):
        for cid, caps in evidence_captures.items():
            for c in (caps or []):
                captures_by_crit[str(cid)].append(c)
                all_captures.append(c)
    else:
        for c in (evidence_captures or []):
            all_captures.append(c)
            linked = c.get('criterion_ids') or ([c['criterion_id']] if c.get('criterion_id') else [])
            for cid in linked:
                captures_by_crit[str(cid)].append(c)

    findings_by_crit: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for f in (findings or []):
        if not isinstance(f, dict):
            continue
        targets = f.get('criterion_ids') or ([f['criterion_id']] if f.get('criterion_id') else [])
        for cid in targets:
            findings_by_crit[str(cid)].append(f)

    judgments: list[dict[str, Any]] = []
    for crit in crit_list:
        cid = crit['criterion_id']
        caps = captures_by_crit.get(cid, [])
        crit_findings = findings_by_crit.get(cid, [])
        human_rev = crit.get('human_review') if isinstance(crit.get('human_review'), dict) else None

        stale_reasons: list[str] = []
        for c in caps:
            ok, reason = _check_capture_integrity(c)
            if not ok and reason:
                stale_reasons.append(reason)

        open_findings = [
            f for f in crit_findings
            if str(f.get('status', 'OPEN')).upper() in _OPEN_FINDING_STATES
            or (str(f.get('status', '')).upper() == 'VERIFIED_CLOSED' and not f.get('human_verified_closure'))
        ]

        if stale_reasons:
            status = 'STALE'
            rationale = '; '.join(stale_reasons)
        elif open_findings:
            status = 'FAIL'
            rationale = f"{len(open_findings)} open or unverified finding(s)"
        elif human_rev and str(human_rev.get('decision', '')).upper() == 'NOT_APPLICABLE' and str(human_rev.get('reason', '')).strip():
            status = 'NOT_APPLICABLE'
            rationale = str(human_rev.get('reason')).strip()
        elif not caps:
            status = 'MISSING'
            rationale = 'no_evidence_capture_linked'
        elif (
            human_rev
            and str(human_rev.get('reviewer', '')).strip()
            and str(human_rev.get('decision', '')).upper() in ('PASS', 'EVIDENCE_ACCEPTED')
        ):
            status = 'PASS'
            rationale = f"approved_by:{human_rev['reviewer']}"
        elif human_rev and str(human_rev.get('decision', '')).upper() in ('FAIL', 'REJECTED', 'INSUFFICIENT'):
            status = 'FAIL'
            rationale = str(human_rev.get('reason') or 'rejected_by_human_reviewer')
        else:
            status = 'NEEDS_HUMAN_REVIEW'
            rationale = 'evidence_captured_but_human_review_required'

        judgments.append({
            'criterion_id': cid,
            'official_requirement_id': crit.get('official_requirement_id'),
            'title': crit.get('title', cid),
            'status': status,
            'rationale': rationale,
            'linked_capture_ids': [c.get('capture_id') for c in caps],
            'linked_source_files': [
                {'source_path': c.get('source_path'), 'source_sha256': c.get('source_sha256'), 'capture_sha256': c.get('capture_sha256')}
                for c in caps
            ],
            'linked_finding_ids': [f.get('finding_id') for f in crit_findings],
            'human_review': human_rev,
        })

    denominators = _compute_denominators(judgments, all_captures)
    overall = (
        'PASS_VERIFIED'
        if (
            denominators['total_criteria'] > 0
            and denominators['fail_count'] == 0
            and denominators['missing_count'] == 0
            and denominators['needs_human_review_count'] == 0
            and denominators['stale_count'] == 0
        )
        else ('STALE_RETEST_REQUIRED' if denominators['stale_count'] > 0 else 'REVIEW_REQUIRED')
    )

    return {
        'schema': 'apex-inspection-report-v1',
        'ai_used': False,
        'generated_at': _utc_now(),
        'overall_status': overall,
        'denominators': denominators,
        'judgments': judgments,
        'captures': all_captures,
        'findings': list(findings or []),
        'limits': 'Offline deterministic inspection linkage. Human reviewer approval is mandatory before PASS.',
    }


# ---------------------------------------------------------------------------
# Public API 5: retest
# ---------------------------------------------------------------------------

def retest(
    previous_report: dict[str, Any] | str | Path,
    updated_files: list[str | Path] | dict[str, str | Path],
    changed_ids: list[str] | set[str] | None = None,
) -> dict[str, Any]:
    """Re-verify linked source SHA-256s and automatically mark affected judgments STALE."""
    if isinstance(previous_report, (str, Path)):
        p = Path(previous_report)
        if is_reparse_or_symlink(p):
            raise ValueError(f'Symlink rejected: {p}')
        prev = json.loads(p.read_text(encoding='utf-8-sig'))
    else:
        prev = dict(previous_report)

    file_map: dict[str, Path] = {}
    if isinstance(updated_files, dict):
        for orig_p, new_p in updated_files.items():
            resolved = Path(new_p).resolve()
            file_map[str(Path(orig_p).resolve())] = resolved
            file_map[str(orig_p)] = resolved
            file_map[Path(orig_p).name] = resolved
    else:
        for item in updated_files:
            resolved = Path(item).resolve()
            file_map[str(resolved)] = resolved
            file_map[resolved.name] = resolved

    changed_id_set = {str(x) for x in (changed_ids or ())}
    stale_transitions: list[dict[str, Any]] = []
    updated_judgments: list[dict[str, Any]] = []

    for j in prev.get('judgments', []):
        nj = dict(j)
        cid = str(nj.get('criterion_id', ''))
        reasons: list[str] = []
        if cid in changed_id_set:
            reasons.append('explicit_changed_id')

        for link in nj.get('linked_source_files', []):
            orig_path = str(link.get('source_path') or '')
            old_sha = str(link.get('source_sha256') or '')
            cand_path = (
                file_map.get(orig_path)
                or file_map.get(str(Path(orig_path).resolve()) if orig_path else '')
                or file_map.get(Path(orig_path).name if orig_path else '')
                or (Path(orig_path) if orig_path else None)
            )
            if cand_path is None or not cand_path.is_file():
                reasons.append(f'linked_file_missing:{Path(orig_path).name}')
            else:
                if is_reparse_or_symlink(cand_path):
                    raise ValueError(f'Symlink rejected during retest: {cand_path}')
                new_sha = sha256_file(cand_path)
                if old_sha and new_sha != old_sha:
                    reasons.append(f'source_sha256_changed:{Path(orig_path).name}:{old_sha[:12]}->{new_sha[:12]}')

            cap_id_list = nj.get('linked_capture_ids', [])
            for cap in prev.get('captures', []):
                if cap.get('capture_id') in cap_id_list:
                    ok, cap_reason = _check_capture_integrity(cap)
                    if not ok and cap_reason and cap_reason not in reasons:
                        reasons.append(cap_reason)

        if reasons:
            prev_status = nj.get('status')
            nj['previous_status'] = prev_status
            nj['status'] = 'STALE'
            nj['stale_reasons'] = reasons
            nj['rationale'] = '; '.join(reasons)
            stale_transitions.append({
                'criterion_id': cid,
                'previous_status': prev_status,
                'new_status': 'STALE',
                'reasons': reasons,
            })
        updated_judgments.append(nj)

    all_captures = list(prev.get('captures', []))
    denominators = _compute_denominators(updated_judgments, all_captures)

    return {
        'schema': 'apex-inspection-retest-v1',
        'ai_used': False,
        'retested_at': _utc_now(),
        'overall_status': 'STALE_RETEST_REQUIRED' if denominators['stale_count'] > 0 else prev.get('overall_status', 'REVIEW_REQUIRED'),
        'denominators': denominators,
        'judgments': updated_judgments,
        'captures': all_captures,
        'findings': list(prev.get('findings', [])),
        'retest_audit': {
            'stale_transition_count': len(stale_transitions),
            'stale_transitions': stale_transitions,
            'changed_ids_input': sorted(changed_id_set),
        },
    }
