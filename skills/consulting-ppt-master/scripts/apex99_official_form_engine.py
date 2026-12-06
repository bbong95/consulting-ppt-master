#!/usr/bin/env python3
"""APEX V7.1.0 NIA Official Form Registry & Editable Form Engine (`apex99_official_form_engine.py`).

Manages the 28 LOC-02 (전자정부지원사업 사업관리방안 2018.12) official forms and 52 attachments,
enforces 4 provenance modes, detects/masks Korean PII, enforces Signature Forgery Guard,
generates real editable .docx/.hwpx/.xlsx deliverables, and performs protected layout comparison.

100% offline, deterministic, zero network calls, zero decorative middle dots in newly generated prose.
"""
from __future__ import annotations

import copy
import datetime as _dt
import json
import re
import sys
from pathlib import Path
from typing import Any

import fitz
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Mm, Pt, RGBColor

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from apex56_integrity import DOTS, norm, sha
from apex58_hancom import extract_hwp, extract_hwpx
import apex85_formal_doc_engine as a85
from apex89_evidence_gate import is_reparse_or_symlink, safe_inspect_zip, sha256_file

__all__ = [
    'PROVENANCE_MODES',
    'SUPPORTED_RENDER_FORMATS',
    'HUMAN_APPROVAL_PLACEHOLDER',
    'UNCONFIRMED_VALUE_TAG',
    'SignatureForgeryError',
    'LockedZoneViolationError',
    'load_forms_registry',
    'list_official_forms',
    'import_form',
    'compile_field_schema',
    'detect_pii',
    'mask_pii_value',
    'mask_pii_payload',
    'validate_signature_guard',
    'render_form',
    'compare_protected_layout',
]

PROVENANCE_MODES: tuple[str, ...] = (
    'CUSTOMER_LOCKED',
    'OFFICIAL_NATIVE',
    'RECONSTRUCTED_REFERENCE',
    'INTERNAL_DRAFT',
)

SUPPORTED_RENDER_FORMATS: tuple[str, ...] = ('docx', 'hwpx', 'xlsx')
HUMAN_APPROVAL_PLACEHOLDER = '[서명 필요 / HUMAN_APPROVAL_REQUIRED]'
UNCONFIRMED_VALUE_TAG = '[확인 필요]'

_REGISTRY_PATH = _HERE.parent / 'references' / 'nia-official-forms-registry.json'

# Korean PII detection regexes
_RRN_RE = re.compile(r'\b(\d{6})[-\s]?([1-4]\d{6})\b')
_PHONE_RE = re.compile(r'\b(01[016789]|02|0[3-9]\d)[-\s.]?(\d{3,4})[-\s.]?(\d{4})\b')
_EMAIL_RE = re.compile(r'\b([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b')
_ACCOUNT_RE = re.compile(r'\b(\d{2,6})[-\s](\d{2,6})[-\s](\d{2,8})(?:[-\s](\d{1,4}))?\b')

_FORGED_STATUS_VALUES = frozenset({
    'SIGNED', 'APPROVED', 'FINAL_APPROVED', 'SEALED', 'STAMPED', 'VERIFIED_APPROVED',
    '승인완료', '서명완료', '결재완료', '날인완료',
})
_FORGED_SEAL_MARKERS = (
    'AUTO_SIGN', 'FAKE_SEAL', 'IMMEDIATE_SEAL', '임의서명', '자동직인', '가짜직인',
    '전자직인자동삽입', '서명완료', '(인)', '직인',
)
_SIGNATURE_KEYS = frozenset({
    'signature', 'seal', 'seal_image', 'digital_seal', 'digital_signature',
    'stamp', 'human_approval_signature', 'approver_signature', 'sign_off',
})
_LOCKED_ZONE_KEYS = frozenset({
    'form_title', 'official_title', 'form_number', 'legal_basis',
    'protected_headers', 'locked_clauses', 'protected_zone_overrides',
})


class SignatureForgeryError(ValueError):
    """Raised when strict signature forgery rejection is requested."""


class LockedZoneViolationError(ValueError):
    """Raised when CUSTOMER_LOCKED protected zones are modified without authorization."""


def _utc_now() -> str:
    return _dt.datetime.now(_dt.timezone.utc).isoformat()


def _strip_dots(text: Any) -> str:
    return a85.strip_middle_dots(text)


def load_forms_registry(registry_path: str | Path | None = None) -> dict[str, Any]:
    """Load the 28-form / 52-attachment NIA official forms registry JSON."""
    p = Path(registry_path) if registry_path else _REGISTRY_PATH
    if not p.is_file():
        raise FileNotFoundError(f'NIA official forms registry not found: {p}')
    return json.loads(p.read_text(encoding='utf-8-sig'))


def list_official_forms(
    category: str | None = None,
    *,
    registry_path: str | Path | None = None,
) -> list[dict[str, Any]]:
    """List registered LOC-02 official forms, optionally filtered by category or process code."""
    reg = load_forms_registry(registry_path)
    forms = reg.get('forms', [])
    atts = reg.get('attachments', [])
    att_by_parent: dict[str, list[dict[str, Any]]] = {}
    for a in atts:
        att_by_parent.setdefault(a['parent_form_id'], []).append(a)

    cat_filter = str(category).strip().upper() if category else None
    results: list[dict[str, Any]] = []
    for f in forms:
        fid = f['form_id']
        fcat = str(f.get('category', '')).upper()
        procs = [str(p).upper() for p in f.get('process_codes', [])]
        if cat_filter:
            if fcat != cat_filter and not any(p.startswith(cat_filter) for p in procs):
                continue
        child_atts = att_by_parent.get(fid, [])
        results.append({
            'form_id': fid,
            'form_number': f.get('form_number'),
            'clean_title': f.get('clean_title'),
            'official_title': f.get('official_title'),
            'category': f.get('category'),
            'process_codes': f.get('process_codes', []),
            'recommended_formats': f.get('recommended_formats', []),
            'source_ref': f.get('source_ref', {}),
            'has_signature_block': bool(f.get('has_signature_block')),
            'pii_types_present': f.get('pii_types_present', []),
            'attachment_count': len(child_atts),
            'attachments': [
                {
                    'attachment_id': a['attachment_id'],
                    'clean_title': a['clean_title'],
                    'source_ref': a['source_ref'],
                }
                for a in child_atts
            ],
            'current_binding_status': f.get('current_binding_status'),
        })
    return results


# ---------------------------------------------------------------------------
# PII Detection & Masking
# ---------------------------------------------------------------------------

def mask_pii_value(value: str, pii_type: str) -> str:
    """Mask a Korean PII value deterministically while preserving non-identifying format cues."""
    s = str(value or '')
    if pii_type == 'RRN':
        return _RRN_RE.sub(r'\1-*******', s)
    if pii_type == 'PHONE':
        return _PHONE_RE.sub(lambda m: f'{m.group(1)}-****-{m.group(3)}', s)
    if pii_type == 'EMAIL':
        return _EMAIL_RE.sub(
            lambda m: f'{m.group(1)[0]}***@{m.group(2)}' if m.group(1) else f'***@{m.group(2)}',
            s,
        )
    if pii_type == 'ACCOUNT':
        if _ACCOUNT_RE.search(s):
            def _repl(m: re.Match[str]) -> str:
                tail = m.group(4) or m.group(3)
                last4 = tail[-4:] if len(tail) >= 4 else '****'
                return f'***-***-***{last4}'
            return _ACCOUNT_RE.sub(_repl, s)
        digits = re.sub(r'\D', '', s)
        if len(digits) >= 6:
            return f'***-***-***{digits[-4:]}'
        return '***-****-****'
    return '[REDACTED_PII]'


def detect_pii(data: Any, *, field_hint: str = '') -> list[dict[str, Any]]:
    """Detect Korean PII (주민등록번호, 전화번호, 이메일, 계좌번호) in strings/dicts/lists."""
    hits: list[dict[str, Any]] = []

    def _scan_str(val: str, path: str, hint: str) -> None:
        if _RRN_RE.search(val):
            hits.append({'field': path, 'pii_type': 'RRN', 'masked_preview': mask_pii_value(val, 'RRN')})
        if _PHONE_RE.search(val):
            hits.append({'field': path, 'pii_type': 'PHONE', 'masked_preview': mask_pii_value(val, 'PHONE')})
        if _EMAIL_RE.search(val):
            hits.append({'field': path, 'pii_type': 'EMAIL', 'masked_preview': mask_pii_value(val, 'EMAIL')})
        hint_l = hint.lower()
        is_acct_hint = any(k in hint_l for k in ('account', '계좌', 'bank_acct'))
        if _ACCOUNT_RE.search(val) or (is_acct_hint and re.search(r'\d{10,16}', re.sub(r'[-\s]', '', val)) and '*' not in val):
            hits.append({'field': path, 'pii_type': 'ACCOUNT', 'masked_preview': mask_pii_value(val, 'ACCOUNT')})

    def _walk(obj: Any, path: str, hint: str) -> None:
        if isinstance(obj, str):
            _scan_str(obj, path, hint)
        elif isinstance(obj, dict):
            for k, v in obj.items():
                _walk(v, f'{path}.{k}' if path else str(k), str(k))
        elif isinstance(obj, list):
            for idx, item in enumerate(obj):
                _walk(item, f'{path}[{idx}]', hint)

    _walk(data, '', field_hint)
    return hits


def mask_pii_payload(payload: dict[str, Any], schema_fields: list[dict[str, Any]] | None = None) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Return a deep-copied payload with all detected Korean PII masked and audit entries logged."""
    sens_map = {
        f['field_id']: f.get('sensitivity', 'NONE')
        for f in (schema_fields or [])
        if isinstance(f, dict) and f.get('field_id')
    }
    audit_log: list[dict[str, Any]] = []

    def _mask_str(val: str, path: str, key_name: str) -> str:
        cur = val
        sens = sens_map.get(key_name, 'NONE')
        key_l = key_name.lower()

        if _RRN_RE.search(cur) or sens == 'PII_RRN':
            masked = mask_pii_value(cur, 'RRN')
            if masked != cur:
                audit_log.append({'field': path, 'pii_type': 'RRN', 'action': 'MASKED', 'masked_value': masked})
                cur = masked
        if _PHONE_RE.search(cur) or sens == 'PII_PHONE':
            masked = mask_pii_value(cur, 'PHONE')
            if masked != cur:
                audit_log.append({'field': path, 'pii_type': 'PHONE', 'action': 'MASKED', 'masked_value': masked})
                cur = masked
        if _EMAIL_RE.search(cur) or sens == 'PII_EMAIL':
            masked = mask_pii_value(cur, 'EMAIL')
            if masked != cur:
                audit_log.append({'field': path, 'pii_type': 'EMAIL', 'action': 'MASKED', 'masked_value': masked})
                cur = masked
        is_acct = sens == 'PII_ACCOUNT' or any(k in key_l for k in ('account_number', 'account_no', '계좌'))
        if _ACCOUNT_RE.search(cur) or (is_acct and re.search(r'\d{6,}', cur) and '*' not in cur):
            masked = mask_pii_value(cur, 'ACCOUNT')
            if masked != cur:
                audit_log.append({'field': path, 'pii_type': 'ACCOUNT', 'action': 'MASKED', 'masked_value': masked})
                cur = masked
        return cur

    def _walk(obj: Any, path: str, key_name: str) -> Any:
        if isinstance(obj, str):
            return _mask_str(obj, path, key_name)
        if isinstance(obj, dict):
            return {k: _walk(v, f'{path}.{k}' if path else str(k), str(k)) for k, v in obj.items()}
        if isinstance(obj, list):
            return [_walk(v, f'{path}[{i}]', key_name) for i, v in enumerate(obj)]
        return copy.deepcopy(obj)

    masked_payload = _walk(payload, '', '')
    return masked_payload, audit_log


# ---------------------------------------------------------------------------
# Signature Forgery Guard
# ---------------------------------------------------------------------------

def _is_valid_human_approval_record(rec: Any) -> bool:
    if not isinstance(rec, dict):
        return False
    if rec.get('verified_by_human') is not True:
        return False
    for req_key in ('approved_by', 'approved_at', 'approval_evidence_id', 'verifier_role'):
        val = str(rec.get(req_key) or '').strip()
        if not val or val in (UNCONFIRMED_VALUE_TAG, HUMAN_APPROVAL_PLACEHOLDER, 'AUTO', 'SYSTEM'):
            return False
    return True


def validate_signature_guard(payload: dict[str, Any]) -> dict[str, Any]:
    """Enforce Signature Forgery Guard: reject unverified seals/signatures or auto-approved status."""
    rec = payload.get('human_approval_record')
    has_valid_human_record = _is_valid_human_approval_record(rec)
    reasons: list[str] = []

    for sk in ('approval_status', 'status', 'signature_status', 'document_status'):
        val = str(payload.get(sk) or '').strip()
        if val.upper() in _FORGED_STATUS_VALUES or val in _FORGED_STATUS_VALUES:
            if not has_valid_human_record:
                reasons.append(f'unverified_{sk}:{val}')

    for sig_key in _SIGNATURE_KEYS:
        if sig_key not in payload:
            continue
        raw_val = payload.get(sig_key)
        if raw_val is None or raw_val == '' or raw_val == HUMAN_APPROVAL_PLACEHOLDER:
            continue
        sval = str(raw_val).strip()
        if not has_valid_human_record:
            if (
                any(m in sval or m in sval.upper() for m in _FORGED_SEAL_MARKERS)
                or sig_key in ('seal_image', 'digital_seal', 'stamp', 'digital_signature')
                or len(sval) > 0
            ):
                reasons.append(f'unverified_signature_field:{sig_key}')

    if has_valid_human_record and not reasons:
        return {
            'status': 'APPROVED_BY_HUMAN',
            'document_status': 'APPROVED_BY_HUMAN',
            'rejected': False,
            'reasons': [],
            'signature_display': f"승인자: {rec['approved_by']} ({rec['verifier_role']}, {rec['approved_at']})",
            'human_approval_record': copy.deepcopy(rec),
        }

    return {
        'status': 'REJECTED_FORGERY_DOWNGRADED_TO_DRAFT' if reasons else 'DRAFT_AWAITING_HUMAN_APPROVAL',
        'document_status': 'DRAFT',
        'rejected': bool(reasons),
        'reasons': reasons,
        'signature_display': HUMAN_APPROVAL_PLACEHOLDER,
        'human_approval_record': None,
    }


# ---------------------------------------------------------------------------
# Public API: import_form & compile_field_schema
# ---------------------------------------------------------------------------

def _inspect_external_form_file(path: Path, mode: str) -> dict[str, Any]:
    if is_reparse_or_symlink(path):
        raise ValueError(f'Symlink or reparse point rejected: {path}')
    if not path.is_file():
        raise FileNotFoundError(f'Form file not found: {path}')
    ext = path.suffix.lower()
    src_sha = sha256_file(path)
    tables_info: list[dict[str, Any]] = []
    texts: list[str] = []
    page_or_section_count = 0

    if ext in ('.docx', '.hwpx', '.xlsx'):
        sec = safe_inspect_zip(path)
        crit = [f for f in sec.get('findings', []) if f.get('severity') in ('CRITICAL', 'HIGH')]
        if crit:
            raise ValueError(f'Unsafe archive rejected: {crit}')

    if ext == '.pdf':
        with fitz.open(path) as doc:
            page_or_section_count = len(doc)
            for pno, page in enumerate(doc, 1):
                txt = (page.get_text('text') or '').strip()
                if txt:
                    texts.append(txt)
                for ti, t in enumerate(page.find_tables().tables):
                    rows = t.extract()
                    tables_info.append({'page': pno, 'index': ti, 'rows': len(rows), 'cols': len(rows[0]) if rows else 0})
    elif ext == '.docx':
        doc = Document(str(path))
        page_or_section_count = len(doc.sections)
        texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for ti, t in enumerate(doc.tables):
            rows = len(t.rows)
            cols = len(t.columns)
            tables_info.append({'index': ti, 'rows': rows, 'cols': cols})
            for r in t.rows:
                for c in r.cells:
                    if c.text.strip():
                        texts.append(c.text.strip())
    elif ext == '.hwpx':
        units = extract_hwpx(str(path))
        page_or_section_count = sum(1 for u in units if str(u.get('locator', '')).endswith(':layout-review')) or 1
        for u in units:
            if u.get('kind') == 'table':
                det = u.get('details', {})
                tables_info.append({'locator': u['locator'], 'rows': det.get('rows', 0), 'cols': det.get('cols', 0)})
            elif u.get('text'):
                texts.append(str(u['text']))
    elif ext == '.hwp':
        units = extract_hwp(str(path))
        page_or_section_count = sum(1 for u in units if str(u.get('locator', '')).endswith(':layout-review')) or 1
        for u in units:
            if u.get('kind') == 'table':
                det = u.get('details', {})
                tables_info.append({'locator': u['locator'], 'rows': det.get('rows', 0), 'cols': det.get('cols', 0)})
            elif u.get('text'):
                texts.append(str(u['text']))
    elif ext == '.xlsx':
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=False, keep_links=False)
        try:
            page_or_section_count = len(wb.sheetnames)
            for ws in wb.worksheets:
                rcount = 0
                ccount = 0
                for r in ws.iter_rows(values_only=True):
                    rcount += 1
                    vals = [str(v).strip() for v in r if v is not None and str(v).strip()]
                    ccount = max(ccount, len(r))
                    texts.extend(vals)
                tables_info.append({'sheet': ws.title, 'rows': rcount, 'cols': ccount})
        finally:
            wb.close()
    else:
        raise ValueError(f'Unsupported form import extension: {ext}')

    combined = '\n'.join(texts)
    pii_hits = detect_pii(combined)
    has_sig = any(k in combined for k in ('서명', HUMAN_APPROVAL_PLACEHOLDER, '직인', '날인', '인)'))

    return {
        'schema': 'apex-official-form-import-v1',
        'form_id': f'EXT-{src_sha[:12].upper()}',
        'provenance_mode': mode,
        'is_official_equivalent': False if mode in ('RECONSTRUCTED_REFERENCE', 'INTERNAL_DRAFT') else True,
        'official_binary_attached': ext in ('.hwp', '.hwpx', '.docx', '.xlsx'),
        'source_path': str(path.resolve()),
        'source_sha256': src_sha,
        'format': ext,
        'layout_signature': {
            'page_or_section_count': page_or_section_count,
            'table_count': len(tables_info),
            'tables': tables_info,
            'header_anchors': texts[:8],
        },
        'pii_detections': pii_hits,
        'has_signature_block': has_sig,
        'imported_at': _utc_now(),
    }


def import_form(
    form_id_or_path: str | Path,
    mode: str = 'OFFICIAL_NATIVE',
    *,
    registry_path: str | Path | None = None,
) -> dict[str, Any]:
    """Import an official LOC-02 form by form_id or inspect a local form file under strict provenance mode."""
    if mode not in PROVENANCE_MODES:
        raise ValueError(f'Invalid provenance mode {mode!r}; expected one of {PROVENANCE_MODES}')

    s = str(form_id_or_path).strip()
    reg = load_forms_registry(registry_path)
    forms_by_id = {f['form_id']: f for f in reg.get('forms', [])}
    atts_by_id = {a['attachment_id']: a for a in reg.get('attachments', [])}

    if s in forms_by_id:
        f = copy.deepcopy(forms_by_id[s])
        child_atts = [copy.deepcopy(a) for a in reg.get('attachments', []) if a['parent_form_id'] == s]
        return {
            'schema': 'apex-official-form-import-v1',
            'form_id': f['form_id'],
            'provenance_mode': mode,
            'is_official_equivalent': False if mode in ('RECONSTRUCTED_REFERENCE', 'INTERNAL_DRAFT') else False,
            'official_binary_attached': False,
            'provenance_notice': (
                f'Mode={mode}: LOC-02 서식 메타데이터 기반 스키마 시드임. 공식 원본 바이너리(.hwp/.hwpx)가 첨부되지 않았으므로 '
                '공식 동일 양식 무수정 제출본으로 간주하지 않음.'
            ),
            'form': f,
            'attachments': child_atts,
            'imported_at': _utc_now(),
        }

    if s in atts_by_id:
        att = copy.deepcopy(atts_by_id[s])
        return {
            'schema': 'apex-official-form-import-v1',
            'form_id': att['attachment_id'],
            'parent_form_id': att['parent_form_id'],
            'provenance_mode': mode,
            'is_official_equivalent': False,
            'official_binary_attached': False,
            'attachment': att,
            'imported_at': _utc_now(),
        }

    return _inspect_external_form_file(Path(form_id_or_path), mode)


def compile_field_schema(
    form_id: str,
    *,
    registry_path: str | Path | None = None,
) -> dict[str, Any]:
    """Compile normalized editable field schema, PII rules, and protected zones for a registered form."""
    reg = load_forms_registry(registry_path)
    form = next((f for f in reg.get('forms', []) if f['form_id'] == form_id), None)
    if form is None:
        raise KeyError(f'Unknown official form_id: {form_id}')

    child_atts = [a for a in reg.get('attachments', []) if a['parent_form_id'] == form_id]
    compiled_fields: list[dict[str, Any]] = []
    for fld in form.get('field_schema', []):
        sens = fld.get('sensitivity', 'NONE')
        compiled_fields.append({
            **fld,
            'pii_mask_required': sens.startswith('PII_'),
            'default_value': (
                HUMAN_APPROVAL_PLACEHOLDER
                if fld.get('type') == 'signature_guard'
                else (UNCONFIRMED_VALUE_TAG if fld.get('required') else '')
            ),
        })

    return {
        'schema': 'apex-official-form-schema-v1',
        'form_id': form['form_id'],
        'revision_id': form['revision_id'],
        'clean_title': form['clean_title'],
        'official_title': form['official_title'],
        'category': form['category'],
        'process_codes': form.get('process_codes', []),
        'source_ref': form.get('source_ref', {}),
        'fields': compiled_fields,
        'protected_zones': form.get('protected_zones', []),
        'attachments': child_atts,
        'validation_rules': {
            'pii_masking_required': True,
            'signature_forgery_guard': True,
            'zero_middle_dots_in_new_copy': True,
            'unconfirmed_fallback': UNCONFIRMED_VALUE_TAG,
        },
    }


# ---------------------------------------------------------------------------
# Public API: render_form (.docx, .hwpx, .xlsx)
# ---------------------------------------------------------------------------

def _render_docx_form(
    out_path: Path,
    schema: dict[str, Any],
    resolved_rows: list[dict[str, str]],
    line_items: list[dict[str, Any]],
    sig_guard: dict[str, Any],
    mode: str,
    pii_audit: list[dict[str, Any]],
) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    sec.left_margin = Mm(20)
    sec.right_margin = Mm(20)

    style = doc.styles['Normal']
    style.font.name = 'Pretendard'
    style.font.size = Pt(10)

    src_ref = schema['source_ref']
    banner = doc.add_paragraph()
    b_run = banner.add_run(
        _strip_dots(
            f"[{mode}] [{sig_guard['document_status']}] {schema['form_id']} "
            f"(LOC-02 인쇄 p.{src_ref.get('printed_page_start')} / PDF p.{src_ref.get('physical_page_start')})"
        )
    )
    b_run.font.size = Pt(8.5)
    b_run.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    title_p = doc.add_paragraph()
    t_run = title_p.add_run(_strip_dots(f"[별지 제{schema['form_id'].split('-')[-1].lstrip('0') or '1'}호 서식] {schema['clean_title']}"))
    t_run.bold = True
    t_run.font.size = Pt(16)
    t_run.font.color.rgb = RGBColor(0x10, 0x1D, 0x35)

    if mode in ('RECONSTRUCTED_REFERENCE', 'INTERNAL_DRAFT'):
        warn_p = doc.add_paragraph()
        w_run = warn_p.add_run(_strip_dots(f'주의: 본 문서는 {mode} 모드 산출물이며 공식 원본 무수정 양식이 아님.'))
        w_run.bold = True
        w_run.font.size = Pt(9.5)
        w_run.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)

    # Primary field table
    tbl = doc.add_table(rows=1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    hdr_cells = tbl.rows[0].cells
    for idx, htxt in enumerate(('항목 ID', '서식 항목명', '입력 값', '상태 및 보호 구분')):
        hdr_cells[idx].text = htxt
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E3A8A"/>')
        hdr_cells[idx]._tc.get_or_add_tcPr().append(shd)
        for p in hdr_cells[idx].paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                r.font.size = Pt(9.5)

    for row in resolved_rows:
        rc = tbl.add_row().cells
        rc[0].text = row['field_id']
        rc[1].text = _strip_dots(row['label'])
        rc[2].text = _strip_dots(row['value'])
        rc[3].text = _strip_dots(row['status_note'])

    if line_items:
        doc.add_paragraph('')
        h2 = doc.add_paragraph()
        r2 = h2.add_run('세부 내역')
        r2.bold = True
        r2.font.size = Pt(12)
        keys = list(line_items[0].keys())
        lt = doc.add_table(rows=1, cols=len(keys))
        lt.style = 'Table Grid'
        for ci, k in enumerate(keys):
            lt.rows[0].cells[ci].text = _strip_dots(k)
        for item in line_items:
            lc = lt.add_row().cells
            for ci, k in enumerate(keys):
                lc[ci].text = _strip_dots(item.get(k, ''))

    # Signature / Human Approval Block
    doc.add_paragraph('')
    sig_h = doc.add_paragraph()
    sr = sig_h.add_run('결재 및 승인 서명란')
    sr.bold = True
    sr.font.size = Pt(11.5)

    stbl = doc.add_table(rows=2, cols=3)
    stbl.style = 'Table Grid'
    for ci, h in enumerate(('구분', '문서 상태', '서명 및 승인 확인')):
        stbl.rows[0].cells[ci].text = h
    stbl.rows[1].cells[0].text = '최종 승인자'
    stbl.rows[1].cells[1].text = sig_guard['document_status']
    stbl.rows[1].cells[2].text = _strip_dots(sig_guard['signature_display'])

    if pii_audit:
        doc.add_paragraph('')
        ap = doc.add_paragraph()
        ar = ap.add_run(_strip_dots(f"개인정보(PII) 자동 마스킹 적용 건수: {len(pii_audit)}건"))
        ar.font.size = Pt(8.5)
        ar.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    doc.save(str(out_path))


def _render_xlsx_form(
    out_path: Path,
    schema: dict[str, Any],
    resolved_rows: list[dict[str, str]],
    line_items: list[dict[str, Any]],
    sig_guard: dict[str, Any],
    mode: str,
    pii_audit: list[dict[str, Any]],
) -> None:
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = 'Form_Summary'

    hdr_fill = PatternFill('solid', fgColor='1E3A8A')
    hdr_font = Font(name='Pretendard', bold=True, color='FFFFFF', size=10)
    body_font = Font(name='Pretendard', size=10)
    thin = Side(style='thin', color='CBD5E1')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    src_ref = schema['source_ref']
    summary_rows = [
        ('항목', '값'),
        ('서식 ID', schema['form_id']),
        ('서식명', _strip_dots(schema['clean_title'])),
        ('원문 출처', f"LOC-02 인쇄 p.{src_ref.get('printed_page_start')} (PDF 물리 p.{src_ref.get('physical_page_start')}~{src_ref.get('physical_page_end')})"),
        ('출처 출처 모드 (Provenance Mode)', mode),
        ('문서 상태', sig_guard['document_status']),
        ('서명 승인 확인', _strip_dots(sig_guard['signature_display'])),
        ('위조 서명 차단 여부', 'YES' if sig_guard['rejected'] else 'NO'),
        ('PII 마스킹 건수', len(pii_audit)),
    ]
    for r_idx, (k, v) in enumerate(summary_rows, 1):
        c1 = ws_sum.cell(r_idx, 1, k)
        c2 = ws_sum.cell(r_idx, 2, v)
        for c in (c1, c2):
            c.border = border
            if r_idx == 1:
                c.fill = hdr_fill
                c.font = hdr_font
            else:
                c.font = body_font
    ws_sum.column_dimensions['A'].width = 32
    ws_sum.column_dimensions['B'].width = 64

    ws_data = wb.create_sheet('Form_Data')
    headers = ['field_id', '항목명', '입력값', '필수여부', '민감도', '상태비고']
    for ci, h in enumerate(headers, 1):
        c = ws_data.cell(1, ci, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
    for ri, row in enumerate(resolved_rows, 2):
        vals = [row['field_id'], _strip_dots(row['label']), _strip_dots(row['value']), row['required'], row['sensitivity'], _strip_dots(row['status_note'])]
        for ci, val in enumerate(vals, 1):
            c = ws_data.cell(ri, ci, val)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(wrap_text=True, vertical='center')
    for col, w in (('A', 24), ('B', 26), ('C', 38), ('D', 10), ('E', 16), ('F', 28)):
        ws_data.column_dimensions[col].width = w

    if line_items:
        ws_items = wb.create_sheet('Line_Items')
        keys = list(line_items[0].keys())
        for ci, k in enumerate(keys, 1):
            c = ws_items.cell(1, ci, _strip_dots(k))
            c.fill = hdr_fill
            c.font = hdr_font
            c.border = border
        numeric_cols: list[int] = []
        for ri, item in enumerate(line_items, 2):
            for ci, k in enumerate(keys, 1):
                val = item.get(k, '')
                c = ws_items.cell(ri, ci, val if isinstance(val, (int, float)) else _strip_dots(val))
                c.font = body_font
                c.border = border
                if isinstance(val, (int, float)) and not isinstance(val, bool) and ci not in numeric_cols:
                    numeric_cols.append(ci)
        if numeric_cols:
            tot_row = len(line_items) + 2
            ws_items.cell(tot_row, 1, '합계').font = Font(name='Pretendard', bold=True, size=10)
            for ci in numeric_cols:
                col_ltr = openpyxl.utils.get_column_letter(ci)
                c = ws_items.cell(tot_row, ci, f'=SUM({col_ltr}2:{col_ltr}{tot_row - 1})')
                c.font = Font(name='Pretendard', bold=True, size=10)
                c.border = border

    ws_prot = wb.create_sheet('Protected_Zones')
    ws_prot.cell(1, 1, '보호 영역').fill = hdr_fill
    ws_prot.cell(1, 1).font = hdr_font
    ws_prot.cell(1, 2, '편집 가능 여부').fill = hdr_fill
    ws_prot.cell(1, 2).font = hdr_font
    for ri, pz in enumerate(schema.get('protected_zones', []), 2):
        ws_prot.cell(ri, 1, _strip_dots(pz)).font = body_font
        ws_prot.cell(ri, 2, 'LOCKED (수정 불가)').font = body_font
    ws_prot.column_dimensions['A'].width = 48
    ws_prot.column_dimensions['B'].width = 24

    wb.save(str(out_path))


def _render_hwpx_form(
    out_path: Path,
    schema: dict[str, Any],
    resolved_rows: list[dict[str, str]],
    line_items: list[dict[str, Any]],
    sig_guard: dict[str, Any],
    mode: str,
    pii_audit: list[dict[str, Any]],
) -> dict[str, Any]:
    src_ref = schema['source_ref']
    field_table_rows = [
        [r['field_id'], _strip_dots(r['label']), _strip_dots(r['value']), _strip_dots(r['status_note'])]
        for r in resolved_rows
    ]
    sections: list[dict[str, Any]] = [
        {
            'id': 'sec-provenance',
            'title': '서식 출처 및 보호 정책',
            'paragraphs': [
                _strip_dots(
                    f"본 문서는 {schema['form_id']} ({schema['clean_title']}) 기준 {mode} 모드로 생성되었으며 "
                    f"LOC-02 인쇄 p.{src_ref.get('printed_page_start')} (PDF 물리 p.{src_ref.get('physical_page_start')})을 참조함."
                ),
            ],
            'callouts': [
                {
                    'kind': 'confirm' if sig_guard['document_status'] != 'APPROVED_BY_HUMAN' else 'info',
                    'title': '승인 및 서명 상태',
                    'text': _strip_dots(f"상태: {sig_guard['document_status']} | 서명란: {sig_guard['signature_display']}"),
                }
            ],
        },
        {
            'id': 'sec-fields',
            'title': '서식 입력 항목',
            'tables': [
                {
                    'caption': f"{schema['form_id']} 서식 필드 내역",
                    'headers': ['항목 ID', '항목명', '입력 값', '상태 및 비고'],
                    'rows': field_table_rows,
                }
            ],
        },
    ]
    if line_items:
        keys = list(line_items[0].keys())
        sections.append({
            'id': 'sec-items',
            'title': '세부 내역',
            'tables': [
                {
                    'caption': '세부 항목 내역',
                    'headers': [_strip_dots(k) for k in keys],
                    'rows': [[_strip_dots(it.get(k, '')) for k in keys] for it in line_items],
                }
            ],
        })
    if pii_audit:
        sections.append({
            'id': 'sec-pii',
            'title': '개인정보 마스킹 이력',
            'bullets': [
                _strip_dots(f"{entry['field']} ({entry['pii_type']}): {entry['action']} -> {entry['masked_value']}")
                for entry in pii_audit
            ],
        })

    doc_spec = {
        'title': _strip_dots(schema['clean_title']),
        'subtitle': _strip_dots(f"{schema['form_id']} | 출처 모드: {mode} | 문서 상태: {sig_guard['document_status']}"),
        'project_type': 'PUBLIC_NIA_FORM',
        'organization': _strip_dots(next((r['value'] for r in resolved_rows if r['field_id'] in ('lead_org', 'procuring_org', 'operating_org')), UNCONFIRMED_VALUE_TAG)),
        'author': 'APEX V7.1 Official Form Engine',
        'date': _dt.date.today().isoformat(),
        'version': schema.get('revision_id', 'v1.0'),
        'document_id': schema['form_id'],
        'confidentiality': f"{mode} / {sig_guard['document_status']}",
        'summary': _strip_dots(
            f"서명란: {sig_guard['signature_display']} | 미확인 값은 {UNCONFIRMED_VALUE_TAG} 로 표기함."
        ),
        'sections': sections,
        'sign_off': [
            {
                'role': '승인',
                'department': '발주 및 주관기관',
                'name': _strip_dots(sig_guard['signature_display']),
                'date': _dt.date.today().isoformat(),
                'signature': _strip_dots(sig_guard['signature_display']),
            }
        ],
    }
    a85.build_hwpx_document(doc_spec, out_path)
    return a85.verify_hwpx_roundtrip(out_path)


def render_form(
    form_id: str,
    data_payload: dict[str, Any] | None,
    out_dir: str | Path,
    formats: tuple[str, ...] | list[str] = ('docx', 'hwpx', 'xlsx'),
    mode: str = 'OFFICIAL_NATIVE',
    *,
    mask_pii: bool = True,
    strict_signature_forgery_raise: bool = False,
    registry_path: str | Path | None = None,
) -> dict[str, Any]:
    """Render an official form into editable .docx/.hwpx/.xlsx files with PII & signature guards."""
    if mode not in PROVENANCE_MODES:
        raise ValueError(f'Invalid provenance mode {mode!r}; expected one of {PROVENANCE_MODES}')

    fmts = tuple(str(f).lower().strip().lstrip('.') for f in formats)
    for fmt in fmts:
        if fmt not in SUPPORTED_RENDER_FORMATS:
            raise ValueError(f'Unsupported render format {fmt!r}; supported={SUPPORTED_RENDER_FORMATS}')

    schema = compile_field_schema(form_id, registry_path=registry_path)
    raw_payload = dict(data_payload or {})

    # 1. CUSTOMER_LOCKED protected zone enforcement
    if mode == 'CUSTOMER_LOCKED':
        violated = sorted(_LOCKED_ZONE_KEYS & set(raw_payload.keys()))
        if violated:
            raise LockedZoneViolationError(
                f'CUSTOMER_LOCKED mode prohibits modifying protected zone keys: {violated}'
            )

    # 2. Signature Forgery Guard
    sig_guard = validate_signature_guard(raw_payload)
    if sig_guard['rejected'] and strict_signature_forgery_raise:
        raise SignatureForgeryError(f"Forged or unverified signature/approval rejected: {sig_guard['reasons']}")

    # 3. PII Detection & Masking
    if mask_pii:
        safe_payload, pii_audit = mask_pii_payload(raw_payload, schema['fields'])
    else:
        safe_payload = copy.deepcopy(raw_payload)
        pii_audit = detect_pii(safe_payload)

    # 4. Resolve fields cleanly without fabrication
    resolved_rows: list[dict[str, str]] = []
    unconfirmed_fields: list[str] = []
    for fld in schema['fields']:
        fid = fld['field_id']
        if fld.get('type') == 'signature_guard':
            val = sig_guard['signature_display']
            note = f"SIGNATURE_GUARD ({sig_guard['document_status']})"
        else:
            raw_v = safe_payload.get(fid)
            if raw_v is None or str(raw_v).strip() == '':
                if fld.get('required'):
                    val = UNCONFIRMED_VALUE_TAG
                    unconfirmed_fields.append(fid)
                    note = '미입력 필수 항목'
                else:
                    val = ''
                    note = '선택 항목'
            else:
                val = str(raw_v).strip()
                note = '마스킹 적용' if any(a['field'] == fid for a in pii_audit) else '입력 확인'
        resolved_rows.append({
            'field_id': fid,
            'label': fld['label'],
            'value': val,
            'required': 'Y' if fld.get('required') else 'N',
            'sensitivity': fld.get('sensitivity', 'NONE'),
            'status_note': note,
        })

    line_items = safe_payload.get('line_items') if isinstance(safe_payload.get('line_items'), list) else []

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    stem = f"{schema['form_id']}_{mode.lower()}"
    outputs: dict[str, dict[str, Any]] = {}

    if 'docx' in fmts:
        docx_path = out / f'{stem}.docx'
        _render_docx_form(docx_path, schema, resolved_rows, line_items, sig_guard, mode, pii_audit)
        outputs['docx'] = {
            'path': str(docx_path.resolve()),
            'sha256': sha256_file(docx_path),
            'verification': a85.verify_docx_structure(docx_path),
        }

    if 'hwpx' in fmts:
        hwpx_path = out / f'{stem}.hwpx'
        hwpx_rt = _render_hwpx_form(hwpx_path, schema, resolved_rows, line_items, sig_guard, mode, pii_audit)
        outputs['hwpx'] = {
            'path': str(hwpx_path.resolve()),
            'sha256': sha256_file(hwpx_path),
            'verification': hwpx_rt,
        }

    if 'xlsx' in fmts:
        xlsx_path = out / f'{stem}.xlsx'
        _render_xlsx_form(xlsx_path, schema, resolved_rows, line_items, sig_guard, mode, pii_audit)
        outputs['xlsx'] = {
            'path': str(xlsx_path.resolve()),
            'sha256': sha256_file(xlsx_path),
        }

    status = 'GUARDED_DRAFT_RENDERED' if sig_guard['rejected'] or sig_guard['document_status'] == 'DRAFT' else 'APPROVED_FORM_RENDERED'
    return {
        'schema': 'apex-official-form-render-v1',
        'form_id': schema['form_id'],
        'provenance_mode': mode,
        'document_status': sig_guard['document_status'],
        'status': status,
        'signature_guard': sig_guard,
        'pii_masking_applied': bool(mask_pii and pii_audit),
        'pii_audit': pii_audit,
        'unconfirmed_fields': unconfirmed_fields,
        'outputs': outputs,
        'rendered_at': _utc_now(),
    }


# ---------------------------------------------------------------------------
# Public API: compare_protected_layout
# ---------------------------------------------------------------------------

def _extract_layout_metrics(path: Path) -> dict[str, Any]:
    ext = path.suffix.lower()
    if ext == '.pdf':
        with fitz.open(path) as doc:
            texts: list[str] = []
            tables: list[tuple[int, int]] = []
            for p in doc:
                texts.append(p.get_text('text') or '')
                for t in p.find_tables().tables:
                    rows = t.extract()
                    tables.append((len(rows), len(rows[0]) if rows else 0))
            return {
                'format': '.pdf',
                'container_count': len(doc),
                'table_count': len(tables),
                'table_shapes': tables,
                'text': '\n'.join(texts),
            }
    if ext == '.docx':
        doc = Document(str(path))
        texts = [p.text for p in doc.paragraphs if p.text.strip()]
        tables: list[tuple[int, int]] = []
        for t in doc.tables:
            tables.append((len(t.rows), len(t.columns)))
            for r in t.rows:
                for c in r.cells:
                    if c.text.strip():
                        texts.append(c.text.strip())
        return {
            'format': '.docx',
            'container_count': len(doc.sections),
            'table_count': len(tables),
            'table_shapes': tables,
            'text': '\n'.join(texts),
        }
    if ext == '.hwpx':
        units = extract_hwpx(str(path))
        texts = [str(u['text']) for u in units if u.get('text')]
        tables = [
            (u.get('details', {}).get('rows', 0), u.get('details', {}).get('cols', 0))
            for u in units if u.get('kind') == 'table'
        ]
        return {
            'format': '.hwpx',
            'container_count': sum(1 for u in units if str(u.get('locator', '')).endswith(':layout-review')) or 1,
            'table_count': len(tables),
            'table_shapes': tables,
            'text': '\n'.join(texts),
        }
    if ext == '.xlsx':
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=False, keep_links=False)
        try:
            texts = []
            tables = []
            for ws in wb.worksheets:
                rc = 0
                cc = 0
                for r in ws.iter_rows(values_only=True):
                    rc += 1
                    cc = max(cc, len(r))
                    for v in r:
                        if v is not None and str(v).strip():
                            texts.append(str(v).strip())
                tables.append((rc, cc))
            return {
                'format': '.xlsx',
                'container_count': len(wb.sheetnames),
                'table_count': len(tables),
                'table_shapes': tables,
                'text': '\n'.join(texts),
            }
        finally:
            wb.close()
    raise ValueError(f'Unsupported layout comparison format: {ext}')


def compare_protected_layout(
    original_path: str | Path,
    rendered_path: str | Path,
) -> dict[str, Any]:
    """Compare structural layout, protected labels, PII safety, and signature guard between original and rendered forms."""
    orig = Path(original_path)
    rend = Path(rendered_path)
    if is_reparse_or_symlink(orig) or is_reparse_or_symlink(rend):
        raise ValueError('Symlink rejected in layout comparison')
    if not orig.is_file() or not rend.is_file():
        raise FileNotFoundError(f'Missing file for comparison: orig={orig.is_file()} rend={rend.is_file()}')

    orig_sha = sha256_file(orig)
    rend_sha = sha256_file(rend)
    m_orig = _extract_layout_metrics(orig)
    m_rend = _extract_layout_metrics(rend)

    # Extract protected form ID / title anchors from original
    orig_text = m_orig['text']
    rend_text = m_rend['text']
    protected_tokens: list[str] = []
    for rx in (r'FORM-\d{4}-\d{2}', r'별지\s*제\s*\d+\s*호\s*서식'):
        for m in re.finditer(rx, orig_text):
            tok = m.group(0)
            if tok not in protected_tokens:
                protected_tokens.append(tok)

    missing_protected = [tok for tok in protected_tokens if norm(tok) not in norm(rend_text)]
    pii_leaks = detect_pii(rend_text)
    has_human_placeholder = HUMAN_APPROVAL_PLACEHOLDER in rend_text
    claims_approved = ('APPROVED_BY_HUMAN' in rend_text) or ('승인완료' in rend_text)
    sig_suspicious = claims_approved and not has_human_placeholder and ('승인자:' not in rend_text)

    table_diff = {
        'original_table_count': m_orig['table_count'],
        'rendered_table_count': m_rend['table_count'],
        'table_count_delta': m_rend['table_count'] - m_orig['table_count'],
    }
    # Fidelity score combines table preservation + protected anchor retention + zero leaks
    anchor_score = 1.0 if not protected_tokens else (len(protected_tokens) - len(missing_protected)) / len(protected_tokens)
    if m_orig['table_count'] == 0 and m_rend['table_count'] == 0:
        table_score = 1.0
    elif max(m_orig['table_count'], m_rend['table_count']) == 0:
        table_score = 1.0
    else:
        table_score = min(m_orig['table_count'], m_rend['table_count']) / max(m_orig['table_count'], m_rend['table_count'])
    fidelity_score = round(0.6 * anchor_score + 0.4 * table_score, 4)

    blockers: list[str] = []
    if pii_leaks:
        blockers.append(f'unmasked_pii_leak_detected:{len(pii_leaks)}')
    if sig_suspicious:
        blockers.append('unverified_approval_claim_without_human_record')
    if missing_protected:
        blockers.append(f'missing_protected_anchors:{missing_protected}')

    if blockers:
        status = 'BLOCKED'
    elif m_orig['format'] == m_rend['format'] and table_diff['table_count_delta'] == 0 and fidelity_score >= 0.95:
        status = 'LAYOUT_PRESERVED'
    else:
        status = 'DRIFT_DETECTED' if table_diff['table_count_delta'] != 0 else 'LAYOUT_PRESERVED'

    return {
        'schema': 'apex-official-form-layout-compare-v1',
        'status': status,
        'fidelity_score': fidelity_score,
        'original_path': str(orig.resolve()),
        'rendered_path': str(rend.resolve()),
        'original_sha256': orig_sha,
        'rendered_sha256': rend_sha,
        'original_metrics': {k: v for k, v in m_orig.items() if k != 'text'},
        'rendered_metrics': {k: v for k, v in m_rend.items() if k != 'text'},
        'table_structure_diff': table_diff,
        'protected_zone_checks': {
            'checked_anchors': protected_tokens,
            'missing_anchors': missing_protected,
        },
        'pii_leak_check': {
            'clean': len(pii_leaks) == 0,
            'leak_count': len(pii_leaks),
            'detections': pii_leaks,
        },
        'signature_guard_check': {
            'has_human_approval_placeholder': has_human_placeholder,
            'suspicious_approval_claim': sig_suspicious,
        },
        'blockers': blockers,
        'limits': 'Structural XML/PDF/XLSX layout comparison; native Word/Hancom pixel rendering requires visual verification.',
    }
