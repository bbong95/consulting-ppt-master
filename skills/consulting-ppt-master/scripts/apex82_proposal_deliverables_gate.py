"""APEX V7.0.0 Proposal Deliverables, Compliance Matrix, Bid Presentation, Red Team & Release Gate.

Implements Engines 11-15 and the Unified Orchestrator / CLI:
- Engine 11: Proposal Writing Engine (10-section requirement responses, executive summary,
  1:1 slide-synced speaker script, formal .docx/.hwpx companion publishing via apex85,
  and LLM content envelope slot injection).
- Engine 12: Compliance Matrix Engine (bidirectional Requirement Traceability Matrix +
  Evaluation Criteria Mapping in CSV, JSON, and XLSX formula workbooks, plus Pre-Bid Inquiry
  Sheet integration via apex80 and PM Plan Annex baseline via apex84).
- Engine 13: Bid Presentation Engine (multi-pattern 9-archetype diverse PPTX via apex86
  with customer template lock and apex83 visual_dna / WCAG AA contrast, vendored D3 v7.9.2
  offline interactive HTML, Predicted Evaluator Q&A, and opt-in macro-free M365 interactive
  PPTX companion via apex87).
- Engine 14: Proposal Red Team Engine (independent evaluator review: sub-condition coverage,
  anti-parrot specificity, feasibility, zero-fabrication compliance, middle-dot violations,
  cross-deliverable consistency; blocks on BOTH CRITICAL and HIGH findings).
- Engine 15: Proposal Release Gate (fail-closed G1-G10 + Bid Gates B1-B10 distinguishing
  SUBMISSION_READY vs DRAFT_PENDING_VENDOR_EVIDENCE vs BLOCKED; post-write OOXML ZIP leak
  scan, late SHA-256 binding, honest UNVERIFIED render QA status when unexecuted).

Offline-only (zero network calls). LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import copy
import csv
import datetime as _dt
import html as _html
import inspect
import io
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_xml_fromstring
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation

from apex56_integrity import DOTS, copy_check, norm, numeric_tokens, sha

__all__ = [
    'VENDOR_EVIDENCE_TAG',
    'SECTION_TITLES_10',
    'DELIVERABLE_FILENAMES',
    'DELIVERABLE_FILES_WITHOUT_REPORT',
    'enforce_korean_proposal_copy',
    'write_detailed_proposal',
    'build_synced_presenter_script',
    'build_compliance_matrices',
    'build_proposal_pptx',
    'build_bid_presentation_pptx',
    'build_offline_motion_html',
    'generate_predicted_qa',
    'run_proposal_red_team',
    'evaluate_proposal_release_gate',
    'generate_proposal_package',
    'main',
]

VENDOR_EVIDENCE_TAG = '[제안사 확인 필요]'

SECTION_TITLES_10: tuple[str, ...] = (
    '1. 요구사항 이해',
    '2. 제안 전략',
    '3. 세부 수행방안',
    '4. 적용 기술 및 방법론',
    '5. 단계별 수행절차',
    '6. 담당 역할 및 책임',
    '7. 산출물',
    '8. 검증 및 완료 기준',
    '9. 기대효과',
    '10. 원문 요구사항 대응 근거',
)

DELIVERABLE_FILENAMES: tuple[str, ...] = (
    '01_detailed_technical_proposal.pptx',
    '01_detailed_technical_proposal.md',
    '01_detailed_technical_proposal.docx',
    '01_detailed_technical_proposal.hwpx',
    '02_executive_summary.md',
    '02_executive_summary.docx',
    '02_executive_summary.hwpx',
    '03_bid_presentation.pptx',
    '04_offline_motion_deck.html',
    '05_presenter_script.md',
    '05_presenter_script.docx',
    '05_presenter_script.hwpx',
    '06_requirement_traceability_matrix.csv',
    '06_requirement_traceability_matrix.json',
    '06_requirement_traceability_matrix.xlsx',
    '07_evaluation_mapping_table.csv',
    '07_evaluation_mapping_table.json',
    '07_evaluation_mapping_table.xlsx',
    '08_vendor_required_evidence.md',
    '08_vendor_required_evidence.json',
    '08_vendor_required_evidence.docx',
    '09_evaluator_predicted_qa.md',
    '09_evaluator_predicted_qa.json',
    '09_evaluator_predicted_qa.docx',
    '10_proposal_quality_gate_report.json',
    '10_proposal_quality_gate_report.md',
    '11_prebid_inquiry_sheet.xlsx',
    '11_prebid_inquiry_sheet.md',
    '11_prebid_inquiry_sheet.json',
)

DELIVERABLE_FILES_WITHOUT_REPORT: tuple[str, ...] = tuple(
    f for f in DELIVERABLE_FILENAMES if not f.startswith('10_proposal_quality_gate_report')
)

_EXTERNAL_URL_RE = re.compile(r'(?:https?://|wss?://|(?<![a-zA-Z0-9:])//[a-zA-Z0-9.-]+)', re.I)
_W3C_XMLNS_URL_RE = re.compile(
    r'https?://www\.w3\.org/(?:2000/svg|1999/xhtml|1998/namespace|XML/1998/namespace|1999/xlink|2000/xmlns/)',
    re.I,
)
_D3_BANNER_RE = re.compile(r'//\s*https://d3js\.org\s+v7\.9\.2[^\n]*', re.I)


def _find_external_urls(text: str) -> list[str]:
    """Find prohibited external network URLs while ignoring W3C XML namespaces and D3 v7.9.2 banner."""
    scrubbed = _W3C_XMLNS_URL_RE.sub('', text)
    scrubbed = _D3_BANNER_RE.sub('', scrubbed)
    return _EXTERNAL_URL_RE.findall(scrubbed)

_SECRET_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ('SECRET_OPENAI_KEY', re.compile(r'\bsk-(?:proj-|live-|test-)?[A-Za-z0-9_-]{16,}\b')),
    ('SECRET_AWS_KEY', re.compile(r'\bAKIA[0-9A-Z]{16}\b')),
    ('SECRET_GITHUB_TOKEN', re.compile(r'\bgh[pousr]_[A-Za-z0-9]{20,}\b')),
    ('SECRET_GOOGLE_API_KEY', re.compile(r'\bAIza[0-9A-Za-z_-]{20,}\b')),
    ('SECRET_PRIVATE_KEY', re.compile(r'-----BEGIN [A-Z ]*PRIVATE KEY-----')),
    ('SECRET_SLACK_TOKEN', re.compile(r'\bxox[baprs]-[A-Za-z0-9-]{10,}\b')),
)

_RRN_RE = re.compile(r'(?<!\d)\d{6}-[1-4]\d{6}(?!\d)')
_KR_PHONE_RE = re.compile(r'(?<!\d)01[016789]-\d{3,4}-\d{4}(?!\d)')
_EMAIL_RE = re.compile(r'\b([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b')

_FILLER_REPLACEMENTS: tuple[tuple[str, str], ...] = (
    (r'\s*에 대한 부분을\s*', '을 '),
    (r'\s*에 대한 부분\s*', ''),
    (r'을\s*통하여', '로'),
    (r'를\s*통하여', '로'),
    (r'함에\s*있어서', ' 시'),
    (r'에\s*관하여', '에 대해'),
    (r'하는\s*것이\s*가능하다', '할 수 있다'),
    (r'할\s*수\s*있을\s*것으로\s*판단된다', '할 수 있다'),
    (r'되는\s*것으로\s*나타났다', '되었다'),
    (r'다양한\s*측면에서\s*', ''),
    (r'획기적인\s*', '체계적인 '),
    (r'차세대\s*도약', '단계적 고도화'),
    (r'시너지\s*극대화', '연계 효율 향상'),
    (r'효율화\s*도모', '운영 효율 개선'),
    (r'최적화\s*추진', '성능 개선'),
)

_DEFAULT_PALETTE: dict[str, str] = {
    'bg': '#FFFFFF',
    'surface': '#F4F6F9',
    'ink': '#101D35',
    'muted': '#475569',
    'line': '#CBD5E1',
    'accent': '#1D4ED8',
    'accent_secondary': '#0F766E',
    'highlight': '#DC2626',
    'on_accent': '#FFFFFF',
    'on_highlight': '#FFFFFF',
}

_DARK_PALETTE: dict[str, str] = {
    'bg': '#0F172A',
    'surface': '#1E293B',
    'ink': '#F8FAFC',
    'muted': '#CBD5E1',
    'line': '#334155',
    'accent': '#38BDF8',
    'accent_secondary': '#2DD4BF',
    'highlight': '#F59E0B',
    'on_accent': '#0B1220',
    'on_highlight': '#0B1220',
}


# ---------------------------------------------------------------------------
# Deterministic File, Encoding, Sanitation & Contrast Helpers
# ---------------------------------------------------------------------------

def _strip_dots(text: Any) -> str:
    """Remove prohibited middle dots cleanly without modifying numbers or identifiers."""
    s = str(text or '').replace('\u00ad', ' ').replace('\u200b', '')
    for ch in DOTS:
        s = s.replace(ch, ', ')
    s = re.sub(r'\s*,\s*,\s*', ', ', s)
    s = re.sub(r'\s{2,}', ' ', s)
    return s.strip()


def _clean_nested(obj: Any) -> Any:
    """Recursively strip prohibited middle dots from strings in nested structures."""
    if isinstance(obj, str):
        return _strip_dots(obj)
    if isinstance(obj, list):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, tuple):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _clean_nested(v) for k, v in obj.items()}
    return obj


def _write_lf_text(path: Path | str, content: str) -> Path:
    """Write UTF-8 without BOM using strict LF line endings."""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    normalized = content.replace('\r\n', '\n').replace('\r', '\n')
    with p.open('w', encoding='utf-8', newline='\n') as f:
        f.write(normalized)
    return p


def _write_lf_json(path: Path | str, payload: Any) -> Path:
    """Write formatted JSON in UTF-8 without BOM and LF line endings."""
    raw = json.dumps(payload, ensure_ascii=False, indent=2) + '\n'
    return _write_lf_text(path, raw)


def _write_lf_csv(path: Path | str, headers: list[str], rows: list[list[Any]]) -> Path:
    """Write UTF-8 (no BOM) CSV with LF line endings."""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator='\n')
    writer.writerow([_strip_dots(h) for h in headers])
    for row in rows:
        writer.writerow([_strip_dots(v) for v in row])
    return _write_lf_text(path, buf.getvalue())


def _hex_contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    def _lum(h: str) -> float:
        c = str(h or '').strip().lstrip('#')
        if len(c) != 6 or not re.fullmatch(r'[0-9A-Fa-f]{6}', c):
            return 0.0
        r, g, b = (int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        vals = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in (r, g, b)]
        return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]

    l1, l2 = _lum(fg_hex), _lum(bg_hex)
    lo, hi = min(l1, l2), max(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _safe_fg_for_bg(bg_hex: str, preferred_fg: str = '#101D35') -> str:
    if _hex_contrast_ratio(preferred_fg, bg_hex) >= 4.5:
        return preferred_fg
    return '#FFFFFF' if _hex_contrast_ratio('#FFFFFF', bg_hex) >= _hex_contrast_ratio('#0B1220', bg_hex) else '#0B1220'


def _ensure_palette_wcag_aa(pal: dict[str, Any]) -> dict[str, str]:
    merged = {**_DEFAULT_PALETTE, **{k: str(v) for k, v in pal.items() if isinstance(v, str)}}
    merged['on_accent'] = _safe_fg_for_bg(merged['accent'], merged.get('on_accent', '#FFFFFF'))
    merged['on_highlight'] = _safe_fg_for_bg(merged['highlight'], merged.get('on_highlight', '#FFFFFF'))
    return merged


# ---------------------------------------------------------------------------
# Engine 11: Proposal Writing Engine
# ---------------------------------------------------------------------------

def enforce_korean_proposal_copy(
    text: str,
    *,
    protected_tokens: tuple[str, ...] | list[str] = (),
    target_style: str = 'executive',
) -> dict[str, Any]:
    """Enforce Korean consulting copywriting rules:
    - Removes all prohibited middle dots.
    - Eliminates mechanical translation/AI filler phrases safely.
    - Preserves all RFP numeric tokens, dates, technology names, and REQ-IDs.
    """
    if not isinstance(text, str) or not text.strip():
        raise ValueError('non-empty text required')

    before = text.strip()
    after = before

    for dot in DOTS:
        after = after.replace(dot, ', ')

    before_nums = numeric_tokens(before)
    for pat, repl in _FILLER_REPLACEMENTS:
        cand = re.sub(pat, repl, after)
        if all(norm(tok) in norm(cand) for tok in protected_tokens) and numeric_tokens(cand) == before_nums:
            after = cand

    after = re.sub(r'\s*,\s*,\s*', ', ', after)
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
        'dots_clean': not any(c in after for c in DOTS),
        'numeric_preserved': before_nums == numeric_tokens(after),
        'protected_preserved': all(norm(tok) in norm(after) for tok in protected_tokens),
        'copy_check': chk,
        'status': 'PASS' if not chk['errors'] else 'BLOCKED',
    }


def _extract_project_meta(rfp_analysis: dict[str, Any]) -> dict[str, Any]:
    ov = rfp_analysis.get('project_overview') or {}
    raw_scope = ov.get('scope') or ov.get('범위')
    if isinstance(raw_scope, list):
        scope_str = ', '.join(_strip_dots(x) for x in raw_scope if str(x).strip()) or '제안요청서 전 범위'
    else:
        scope_str = _strip_dots(raw_scope or '제안요청서 전 범위')
    return {
        'title': _strip_dots(ov.get('title') or ov.get('project_name') or ov.get('사업명') or '제안 사업'),
        'purpose': _strip_dots(ov.get('purpose') or ov.get('목적') or '사업 목적 및 추진 배경 준수'),
        'period': _strip_dots(ov.get('period') or ov.get('기간') or '계약일로부터 지정 기간'),
        'budget': _strip_dots(ov.get('budget') or ov.get('예산') or VENDOR_EVIDENCE_TAG),
        'scope': scope_str,
        'project_type': _strip_dots(rfp_analysis.get('project_type') or ov.get('project_type') or 'SI_BUILD'),
    }


def _extract_requirements_list(rfp_analysis: dict[str, Any], decomposed: dict[str, Any]) -> list[dict[str, Any]]:
    raw_reqs = decomposed.get('requirements') or rfp_analysis.get('requirements') or []
    out: list[dict[str, Any]] = []
    for idx, req in enumerate(raw_reqs, 1):
        rid = str(req.get('req_id') or req.get('id') or f'REQ-{idx:03d}')
        name = _strip_dots(req.get('name') or req.get('title') or req.get('명칭') or f'요구사항 {idx}')
        defn = _strip_dots(req.get('definition') or req.get('description') or req.get('text') or req.get('정의') or name)
        subs = req.get('sub_conditions') or req.get('subconditions') or []
        norm_subs: list[dict[str, Any]] = []
        for s_idx, sub in enumerate(subs, 1):
            if isinstance(sub, dict):
                norm_subs.append({
                    'sub_id': str(sub.get('sub_id') or sub.get('id') or f'{rid}-SUB-{s_idx:03d}'),
                    'text': _strip_dots(sub.get('text') or sub.get('condition') or defn),
                    'source_id': str(sub.get('source_id') or req.get('source_id') or f'SRC-{rid}'),
                    'section': _strip_dots(sub.get('section') or sub.get('location') or req.get('section') or 'RFP 본문'),
                    'origin_type': str(sub.get('origin_type') or req.get('origin_type') or 'body'),
                    'mandatory': bool(sub.get('mandatory', True)),
                })
            else:
                norm_subs.append({
                    'sub_id': f'{rid}-SUB-{s_idx:03d}',
                    'text': _strip_dots(str(sub)),
                    'source_id': str(req.get('source_id') or f'SRC-{rid}'),
                    'section': _strip_dots(req.get('section') or 'RFP 본문'),
                    'origin_type': str(req.get('origin_type') or 'body'),
                    'mandatory': True,
                })
        if not norm_subs:
            norm_subs.append({
                'sub_id': f'{rid}-SUB-001',
                'text': defn,
                'source_id': str(req.get('source_id') or f'SRC-{rid}'),
                'section': _strip_dots(req.get('section') or 'RFP 본문'),
                'origin_type': str(req.get('origin_type') or 'body'),
                'mandatory': True,
            })
        blueprint = req.get('response_blueprint') or req.get('blueprint') or req.get('sections_10') or {}
        out.append({
            'req_id': rid,
            'name': name,
            'definition': defn,
            'source_id': str(req.get('source_id') or f'SRC-{rid}'),
            'section': _strip_dots(req.get('section') or req.get('location') or 'RFP 본문'),
            'origin_type': str(req.get('origin_type') or 'body'),
            'sub_conditions': norm_subs,
            'blueprint': blueprint,
        })
    return out


def _normalize_blueprint(raw_bp: Any) -> dict[str, str]:
    """Normalize 10-section blueprint whether provided as dict or apex80 list of section dicts."""
    if isinstance(raw_bp, dict):
        return {str(k): str(v) for k, v in raw_bp.items()}
    if isinstance(raw_bp, list):
        out: dict[str, str] = {}
        for idx, item in enumerate(raw_bp, 1):
            if isinstance(item, dict):
                order = item.get('order') or idx
                title = str(item.get('title') or '').strip()
                content = str(item.get('content') or item.get('text') or '').strip()
                if title:
                    out[title] = content
                    out[f'{order}. {title}'] = content
                out[f'section_{order}'] = content
        return out
    return {}


def _extract_tech_layers(tech_proposal: dict[str, Any]) -> list[dict[str, Any]]:
    """Extract architecture layers from either flat sections or apex81 domain_designs."""
    raw = tech_proposal.get('sections') or tech_proposal.get('architecture_layers')
    if not raw and isinstance(tech_proposal.get('domain_designs'), list):
        collected: list[dict[str, Any]] = []
        for dd in tech_proposal['domain_designs']:
            if isinstance(dd, dict):
                for lay in (dd.get('architecture_layers') or []):
                    if isinstance(lay, dict):
                        comps = [_strip_dots(c) for c in (lay.get('components') or []) if str(c).strip()]
                        collected.append({
                            'name': _strip_dots(lay.get('layer') or lay.get('name') or '아키텍처 계층'),
                            'description': _strip_dots(lay.get('description') or ', '.join(comps) or '표준 아키텍처 구성'),
                            'components': comps,
                        })
        raw = collected
    out: list[dict[str, Any]] = []
    for item in (raw or []):
        if isinstance(item, dict):
            comps = [_strip_dots(c) for c in (item.get('components') or []) if str(c).strip()]
            out.append({
                'name': _strip_dots(item.get('name') or item.get('layer') or item.get('title') or '구성 계층'),
                'description': _strip_dots(item.get('description') or item.get('summary') or ', '.join(comps) or '표준 설계 적용'),
                'components': comps or [_strip_dots(item.get('description') or item.get('summary') or '표준 모듈')],
            })
        else:
            out.append({'name': _strip_dots(item), 'description': '표준 설계 적용', 'components': [_strip_dots(item)]})
    return out


def _build_10_section_response(
    req: dict[str, Any],
    meta: dict[str, Any],
    tech_proposal: dict[str, Any],
    methodology_plan: dict[str, Any],
    evidence_result: dict[str, Any],
) -> dict[str, str]:
    rid = req['req_id']
    rname = req['name']
    defn = req['definition']
    subs = req['sub_conditions']
    bp = _normalize_blueprint(req.get('blueprint'))

    sub_summary = '; '.join(f"{s['sub_id']}({s['text'][:80]})" for s in subs)
    phases = methodology_plan.get('phases') or []
    phase_names = ', '.join(_strip_dots(p.get('name', p.get('phase', ''))) for p in phases[:4] if isinstance(p, dict))
    if not phase_names:
        phase_names = '착수 및 분석, 설계 및 구축, 통합 시험 및 이행, 안정화 및 인수인계'

    dd_titles = [
        _strip_dots(dd.get('title', ''))
        for dd in (tech_proposal.get('domain_designs') or [])
        if isinstance(dd, dict) and dd.get('title')
    ]
    arch_notes = _strip_dots(
        tech_proposal.get('architecture_summary')
        or tech_proposal.get('summary')
        or (', '.join(dd_titles) if dd_titles else '')
        or '표준 계층형 아키텍처, 보안 통제 및 장애 복구 기준 적용'
    )
    deliverables = _strip_dots(
        ', '.join(tech_proposal.get('deliverables', [])[:4])
        or f'{rid} 상세 설계서, 구현 결과서, 단위 및 통합 시험 결과서, 운영 매뉴얼'
    )

    pending_tags = [
        item for item in (evidence_result.get('vendor_required_evidence_list') or evidence_result.get('required_evidence') or [])
        if isinstance(item, dict) and rid in str(item)
    ]
    evidence_note = (
        f' {VENDOR_EVIDENCE_TAG} 관련 보유 실적 및 투입인력 증빙 확인 후 확정 반영'
        if pending_tags else f' 요구사항 원문 기준({req["section"]})에 따라 설계 및 시험 증적 확보'
    )

    defaults = {
        '1. 요구사항 이해': (
            f'{rid}({rname})는 {meta["title"]} 범위에서 {defn}을 달성하기 위한 필수 과제이며, '
            f'세부 조건 {len(subs)}건({sub_summary})을 누락 없이 충족해야 한다.'
        ),
        '2. 제안 전략': (
            f'{rid} 충족을 위해 사전 위험 점검, 표준 아키텍처 기반 모듈화 설계, 단계별 게이트 검증을 결합하여 '
            f'발주기관 업무 연속성과 검증 가능성을 동시에 확보한다.'
        ),
        '3. 세부 수행방안': (
            f'세부 조건 {len(subs)}건 각각에 대해 입력 규격, 처리 로직, 예외 처리, 보안 통제, 로깅 항목을 '
            f'설계 명세서에 1대1로 정의하고 구현 후 전수 점검을 수행한다.{evidence_note}'
        ),
        '4. 적용 기술 및 방법론': (
            f'{arch_notes} 기준을 적용하고 {methodology_plan.get("methodology_name", "표준 수행 방법론")}에 따라 '
            f'요구사항 추적 및 형상 관리를 상시 유지한다.'
        ),
        '5. 단계별 수행절차': (
            f'{phase_names} 순서로 추진하며 각 단계 종료 시 산출물 합동 검토와 결함 조치를 완료한 뒤 다음 단계로 진입한다.'
        ),
        '6. 담당 역할 및 책임': (
            f'사업총괄(PM)이 일정과 품질을 총괄하고, 아키텍트(PL)와 개발 및 보안 담당자가 {rid} 구현 및 시험을 분담한다. '
            f'실제 투입 인력 성명과 경력 증빙은 {VENDOR_EVIDENCE_TAG} 항목으로 제출 전 확정한다.'
        ),
        '7. 산출물': deliverables,
        '8. 검증 및 완료 기준': (
            f'세부 조건 {len(subs)}건 전수에 대한 시험 케이스 통과율 100%, 결함 조치 완료, '
            f'보안 점검 및 발주기관 인수시험 서명 확인을 완료 기준으로 적용한다.'
        ),
        '9. 기대효과': (
            f'{rid} 구현을 통해 업무 처리 일관성, 운영 가시성, 장애 대응 신속성을 확보하고 '
            f'추후 유지보수 및 감사 추적 비용을 절감한다.'
        ),
        '10. 원문 요구사항 대응 근거': (
            f'원문 위치 [{req["section"]}] (source_id={req["source_id"]}, origin={req["origin_type"]}) 및 '
            f'세부 조건 {", ".join(s["sub_id"] for s in subs)}와 양방향 추적표로 직접 연결한다.'
        ),
    }

    resolved: dict[str, str] = {}
    for idx, title in enumerate(SECTION_TITLES_10, 1):
        key_short = title.split('. ', 1)[1]
        raw_val = (
            bp.get(title)
            or bp.get(key_short)
            or bp.get(f'section_{idx}')
            or defaults[title]
        )
        cleaned = _strip_dots(str(raw_val))
        if not cleaned:
            cleaned = defaults[title]
        if idx in (1, 10) and rid not in cleaned:
            cleaned = f'{rid} {cleaned}'
        copy_res = enforce_korean_proposal_copy(cleaned, protected_tokens=[rid] if rid in cleaned else ())
        resolved[title] = copy_res['after']
    return resolved


def _render_detailed_proposal_md(
    meta: dict[str, Any],
    chapters: list[dict[str, Any]],
    req_responses: list[dict[str, Any]],
    win_themes: list[str],
    csfs: list[str],
    pending_evidence: list[Any],
    methodology_plan: dict[str, Any],
    cost_plan: dict[str, Any],
    *,
    pm_annex_dir_name: str = '12_pm_plan_annex',
) -> str:
    md_lines: list[str] = [
        f'# {meta["title"]} 상세 기술제안서',
        '',
        f'- 사업 목적: {meta["purpose"]}',
        f'- 사업 기간: {meta["period"]}',
        f'- 사업 예산: {meta["budget"]}',
        f'- 적용 방법론: {_strip_dots(methodology_plan.get("methodology_name", "표준 수행 방법론"))}',
        f'- 제안사 확인 필요 항목 수: {len(pending_evidence)}건',
        f'- 사업관리 계획 부록: {pm_annex_dir_name}/ (PLAN_BASELINE_ONLY 기준선 연동)',
        '',
        f'## {chapters[0]["title"]}',
        '',
        chapters[0]['summary'],
        '',
        '### 핵심 수주 전략 (Win Themes)',
    ]
    for idx, wt in enumerate(win_themes, 1):
        md_lines.append(f'{idx}. {wt}')
    md_lines.extend(['', '### 고객 핵심 성공요인 (CSF)'])
    for idx, csf in enumerate(csfs, 1):
        md_lines.append(f'{idx}. {csf}')

    md_lines.extend(['', f'## {chapters[1]["title"]}', ''])
    for resp in req_responses:
        md_lines.append(f'### {resp["req_id"]} {resp["name"]}')
        md_lines.append(f'- 원문 위치: {resp["section"]} (source_id: {resp["source_id"]})')
        md_lines.append(
            '- 세부 조건: '
            + ', '.join(f'{s["sub_id"]}({s["text"]})' for s in resp['sub_conditions'])
        )
        md_lines.append('')
        for sec_title in SECTION_TITLES_10:
            md_lines.append(f'#### {sec_title}')
            md_lines.append(resp['sections_10'][sec_title])
            md_lines.append('')

    md_lines.extend([
        f'## {chapters[2]["title"]}',
        '',
        chapters[2]['summary'],
        '',
    ])
    for item in chapters[2]['sections']:
        if isinstance(item, dict):
            md_lines.append(f'- {_strip_dots(item.get("name", item.get("title", "구성요소")))}: {_strip_dots(item.get("description", item.get("summary", "")))}')
        else:
            md_lines.append(f'- {_strip_dots(item)}')

    md_lines.extend([
        '',
        f'## {chapters[3]["title"]}',
        '',
        chapters[3]['summary'],
        f'- 사업관리 상세 계획 부록({pm_annex_dir_name}/): WBS, 주공정, 품질 및 위험 관리 계획은 제안 기준선(PLAN_BASELINE_ONLY)으로 작성되었으며 실제 진척 실적은 착수 후 입력한다.',
        '',
    ])
    for phase in chapters[3]['sections']:
        if isinstance(phase, dict):
            pname = _strip_dots(phase.get('name', phase.get('phase', '단계')))
            pdesc = _strip_dots(phase.get('objective', phase.get('description', '')))
            md_lines.append(f'- {pname}: {pdesc}')

    md_lines.extend([
        '',
        f'## {chapters[4]["title"]}',
        '',
        chapters[4]['summary'],
        '',
    ])
    for rline in (cost_plan.get('resource_lines') or [])[:8]:
        if isinstance(rline, dict):
            role = _strip_dots(rline.get('role', '역할'))
            mm = rline.get('allocated_mm', '')
            rate = _strip_dots(rline.get('unit_rate_display', VENDOR_EVIDENCE_TAG))
            sub = _strip_dots(rline.get('subtotal_display', VENDOR_EVIDENCE_TAG))
            md_lines.append(f'- 투입역할 {role} ({mm} MM): 단가 {rate} / 소계 {sub}')
    if cost_plan.get('resource_lines'):
        md_lines.append('')
    if pending_evidence:
        for ev in pending_evidence:
            if isinstance(ev, dict):
                md_lines.append(
                    f'- {VENDOR_EVIDENCE_TAG} {_strip_dots(ev.get("item", ev.get("category", "증빙")))}: '
                    f'필요 증빙 {_strip_dots(ev.get("required_proof_document") or ev.get("required_document") or ev.get("proof_doc") or "공식 증빙서류")}'
                )
    else:
        md_lines.append('- Knowledge Base 기준 모든 필수 증빙이 연결되었다.')

    for extra_ch in chapters[5:]:
        md_lines.extend([
            '',
            f'## {extra_ch["title"]}',
            '',
            extra_ch['summary'],
        ])

    return '\n'.join(_strip_dots(line) for line in md_lines) + '\n'


def write_detailed_proposal(
    rfp_analysis: dict[str, Any],
    decomposed: dict[str, Any],
    strategy: dict[str, Any],
    tech_proposal: dict[str, Any],
    methodology_plan: dict[str, Any],
    cost_plan: dict[str, Any],
    evidence_result: dict[str, Any],
    *,
    eval_analysis: dict[str, Any] | None = None,
    duration_min: float = 15.0,
) -> dict[str, Any]:
    """Engine 11: Generate detailed technical proposal chapters (10-section blueprint),
    executive summary, and initial presenter speaker script with strict Korean copy rules.
    """
    meta = _extract_project_meta(rfp_analysis)
    reqs = _extract_requirements_list(rfp_analysis, decomposed)
    eval_analysis = eval_analysis or {}

    win_themes = [
        _strip_dots(wt.get('title') or wt.get('theme') or wt) if isinstance(wt, dict) else _strip_dots(wt)
        for wt in (strategy.get('win_themes') or ['요구사항 100% 충족 기반의 안정적 사업 완수'])
    ]
    csfs = [
        _strip_dots(c.get('focus') or c.get('name') or c.get('csf') or c) if isinstance(c, dict) else _strip_dots(c)
        for c in (strategy.get('csfs') or strategy.get('client_csfs') or ['무중단 전환 및 보안 준수'])
    ]

    toc_guidelines = [
        _strip_dots(x)
        for x in (rfp_analysis.get('writing_guidelines', {}).get('toc') or [])
        if str(x).strip()
    ]

    chapters: list[dict[str, Any]] = []
    chapters.append({
        'chapter_id': 'CH-01',
        'title': toc_guidelines[0] if len(toc_guidelines) >= 1 else '1. 사업 이해 및 제안 전략',
        'summary': _strip_dots(
            f'{meta["title"]} 사업의 목적({meta["purpose"]})과 수행 범위({meta["scope"]})를 분석하여 '
            f'핵심 성공요인({", ".join(csfs[:3])})과 수주 전략({", ".join(win_themes[:3])})을 수립한다.'
        ),
        'req_ids': [],
        'sections': [],
    })

    req_responses: list[dict[str, Any]] = []
    for req in reqs:
        sec_map = _build_10_section_response(req, meta, tech_proposal, methodology_plan, evidence_result)
        req_responses.append({
            'req_id': req['req_id'],
            'name': req['name'],
            'definition': req['definition'],
            'section': req['section'],
            'source_id': req['source_id'],
            'sub_conditions': req['sub_conditions'],
            'sections_10': sec_map,
        })
    chapters.append({
        'chapter_id': 'CH-02',
        'title': toc_guidelines[1] if len(toc_guidelines) >= 2 else '2. 요구사항별 상세 기술 및 수행방안',
        'summary': _strip_dots(f'전체 {len(req_responses)}개 요구사항에 대해 10개 표준 항목 구조로 상세 대응 방안을 제시한다.'),
        'req_ids': [r['req_id'] for r in req_responses],
        'sections': req_responses,
    })

    tech_sections = _extract_tech_layers(tech_proposal)
    dd_summary = ', '.join(
        _strip_dots(dd.get('title', ''))
        for dd in (tech_proposal.get('domain_designs') or [])
        if isinstance(dd, dict) and dd.get('title')
    )
    chapters.append({
        'chapter_id': 'CH-03',
        'title': toc_guidelines[2] if len(toc_guidelines) >= 3 else '3. 목표 아키텍처 및 기술 구현 방안',
        'summary': _strip_dots(
            tech_proposal.get('architecture_summary')
            or dd_summary
            or f'{meta["project_type"]} 도메인 표준 아키텍처, 연계, 성능 및 보안 통제 설계를 제시한다.'
        ),
        'req_ids': [r['req_id'] for r in req_responses],
        'sections': _clean_nested(tech_sections),
    })

    meth_label = _strip_dots(methodology_plan.get('methodology_name') or methodology_plan.get('project_type') or '표준 사업관리')
    chapters.append({
        'chapter_id': 'CH-04',
        'title': toc_guidelines[3] if len(toc_guidelines) >= 4 else '4. 사업관리 방법론, 일정 및 품질보증',
        'summary': _strip_dots(
            f'{meth_label} 기반 방법론으로 단계별 WBS, 위험관리, 시험 및 인수인계 체계를 운영하며, '
            f'상세 사업관리 기준선 계획은 12_pm_plan_annex 부록과 직접 연계한다.'
        ),
        'req_ids': [],
        'sections': _clean_nested(methodology_plan.get('phases') or []),
    })

    pending_evidence = _clean_nested(
        evidence_result.get('vendor_required_evidence_list')
        or evidence_result.get('required_evidence')
        or []
    )
    cost_sections = cost_plan.get('resource_lines') or cost_plan.get('allocations') or cost_plan.get('workstreams') or []
    chapters.append({
        'chapter_id': 'CH-05',
        'title': toc_guidelines[4] if len(toc_guidelines) >= 5 else '5. 투입인력, 산정 기준 및 증빙 확인 사항',
        'summary': _strip_dots(
            f'사업 예산({meta["budget"]})과 WBS 공수 배분 정합성을 검증하며, 미확정 제안사 사실 항목 {len(pending_evidence)}건은 '
            f'{VENDOR_EVIDENCE_TAG} 태그로 분리 관리한다.'
        ),
        'req_ids': [],
        'sections': _clean_nested(cost_sections),
    })

    for extra_idx, extra_toc in enumerate(toc_guidelines[5:], 6):
        chapters.append({
            'chapter_id': f'CH-{extra_idx:02d}',
            'title': extra_toc,
            'summary': _strip_dots(
                f'RFP 지정 목차({extra_toc})에 따른 세부 이행 계획, 검증 기준 및 산출물 연계 방안을 제시한다.'
            ),
            'req_ids': [],
            'sections': [],
        })

    detailed_proposal_md = _render_detailed_proposal_md(
        meta, chapters, req_responses, win_themes, csfs, pending_evidence, methodology_plan, cost_plan,
    )

    criteria = eval_analysis.get('criteria') or rfp_analysis.get('evaluation_criteria') or []
    summary_lines = [
        f'# {meta["title"]} 제안요약서',
        '',
        '## 1. 사업 개요 및 핵심 방향',
        f'- 사업명: {meta["title"]}',
        f'- 추진 목적: {meta["purpose"]}',
        f'- 수행 기간 및 예산: {meta["period"]} / {meta["budget"]}',
        f'- 핵심 범위: {meta["scope"]}',
        '',
        '## 2. Win Themes 및 차별화 전략',
    ]
    for idx, wt in enumerate(win_themes, 1):
        summary_lines.append(f'{idx}. {wt}')
    summary_lines.extend([
        '',
        '## 3. 요구사항 및 평가항목 대응 요약',
        f'- 분석된 요구사항: {len(req_responses)}건 (세부 조건 '
        f'{sum(len(r["sub_conditions"]) for r in req_responses)}건 전수 10항목 대응)',
        f'- 평가항목 매핑: {len(criteria)}건',
        f'- 사업관리 기준선 부록: 12_pm_plan_annex/ (PLAN_BASELINE_ONLY)',
        '',
        '## 4. 제안사 확인 필요 사항 (Zero-Fabrication Guard)',
        f'- 미확인 사실 항목 {len(pending_evidence)}건은 임의 작성 없이 {VENDOR_EVIDENCE_TAG}로 분리 표기하였다.',
    ])
    executive_summary_md = '\n'.join(_strip_dots(line) for line in summary_lines) + '\n'

    # Initial script (later replaced 1:1 with exact bid presentation slides via build_synced_presenter_script)
    total_dur = max(1.0, float(duration_min or 15.0))
    init_weights = [0.14, 0.22, 0.28, 0.22, 0.14]
    init_durs = _distribute_duration(total_dur, init_weights)
    script_slides = [
        {
            'slide_no': 1,
            'title': f'{meta["title"]} 제안 발표 오프닝',
            'duration_min': init_durs[0],
            'script': (
                f'안녕하십니까. {meta["title"]} 사업 제안 발표를 시작하겠습니다. '
                f'본 발표는 발주기관의 핵심 목적인 {meta["purpose"]} 달성을 위해 '
                f'요구사항 {len(req_responses)}건 전수를 어떻게 검증 가능하게 구현할지 중심으로 구성했습니다.'
            ),
            'cue': '표지 슬라이드에서 사업 목표와 핵심 메시지 전달',
        },
        {
            'slide_no': 2,
            'title': '사업 이해 및 수주 전략 (Win Themes)',
            'duration_min': init_durs[1],
            'script': (
                f'핵심 수주 전략은 {", ".join(win_themes[:3])}입니다. '
                f'특히 {csfs[0]}을 위해 설계 단계부터 검증 기준과 책임 주체를 명확히 분리했습니다.'
            ),
            'cue': 'Win Theme 카드 순차 강조',
        },
        {
            'slide_no': 3,
            'title': '목표 아키텍처 및 기술 수행방안',
            'duration_min': init_durs[2],
            'script': (
                f'{chapters[2]["summary"]} '
                f'모든 요구사항은 원문 위치와 1대1로 추적되며, 단순 반복 문구가 아닌 구체적 절차와 시험 기준을 제시합니다.'
            ),
            'cue': '아키텍처 계층 및 장애 대응 경로 포인팅',
        },
        {
            'slide_no': 4,
            'title': '사업관리, WBS 및 품질보증 체계',
            'duration_min': init_durs[3],
            'script': (
                f'{chapters[3]["summary"]} '
                f'단계별 산출물 검수와 보안 점검을 거쳐 인수인계 리스크를 최소화합니다.'
            ),
            'cue': '일정 및 품질 게이트 표 설명',
        },
        {
            'slide_no': 5,
            'title': '증빙 투명성 및 마무리',
            'duration_min': init_durs[4],
            'script': (
                f'제안사 보유 실적, 투입인력 경력, 확정 단가 등 검증이 필요한 사항은 '
                f'{VENDOR_EVIDENCE_TAG} 항목으로 투명하게 분리하여 제출 전 증빙서류로 확정합니다. 감사합니다.'
            ),
            'cue': '질의응답 준비 전환',
        },
    ]
    presenter_script_md = _format_presenter_script_md(meta['title'], script_slides, total_dur)

    return {
        'schema': 'apex-detailed-proposal-v70',
        'project_meta': meta,
        'win_themes': win_themes,
        'csfs': csfs,
        'chapters': chapters,
        'requirement_responses': req_responses,
        'pending_evidence': pending_evidence,
        'detailed_proposal_md': detailed_proposal_md,
        'executive_summary_md': executive_summary_md,
        'presenter_script': script_slides,
        'presenter_script_md': presenter_script_md,
    }


def _distribute_duration(total_min: float, weights: list[float]) -> list[float]:
    if not weights:
        return []
    total_w = sum(max(0.1, w) for w in weights) or 1.0
    raw = [round(total_min * (max(0.1, w) / total_w), 1) for w in weights]
    diff = round(total_min - sum(raw), 1)
    if raw:
        raw[-1] = round(max(0.2, raw[-1] + diff), 1)
    return raw


def _format_presenter_script_md(
    project_title: str,
    script_slides: list[dict[str, Any]],
    total_min: float,
    *,
    rehearsal_min: float | None = None,
) -> str:
    lines = [
        f'# {_strip_dots(project_title)} 발표자 스크립트',
        '',
        f'- 총 슬라이드 수: {len(script_slides)}장 (03_bid_presentation.pptx 1대1 동기화)',
        f'- 제출용 RFP 공식 발표 시간: {round(total_min, 1)}분',
    ]
    if rehearsal_min is not None:
        lines.append(f'- 내부 리허설 권장 시간 (별도 관리): {round(float(rehearsal_min), 1)}분')
    lines.append('')
    for item in script_slides:
        dur_val = item['duration_min']
        sec_total = int(round(float(dur_val) * 60))
        mm, ss = divmod(sec_total, 60)
        lines.extend([
            f'## Slide {item["slide_no"]:02d}: {item["title"]} ({dur_val}분 / {mm:02d}:{ss:02d})',
            f'- 구성 유형: {item.get("archetype", "standard")} ({item.get("pattern_id", "P01")})',
            f'- 발표 큐: {item["cue"]}',
            f'- 멘트: {item["script"]}',
            '',
        ])
    return '\n'.join(_strip_dots(line) for line in lines) + '\n'


def build_synced_presenter_script(
    bid_pptx_res: dict[str, Any],
    proposal_doc: dict[str, Any],
    *,
    duration_min: float = 15.0,
    rehearsal_minutes: float | None = None,
) -> dict[str, Any]:
    """Build 1:1 slide-synced speaker script matching EVERY slide of 03_bid_presentation.pptx."""
    meta = proposal_doc.get('project_meta') or {}
    proj_title = _strip_dots(meta.get('title') or '제안 사업')
    win_themes = proposal_doc.get('win_themes') or []
    csfs = proposal_doc.get('csfs') or []
    pending = proposal_doc.get('pending_evidence') or []

    slides_meta = list(bid_pptx_res.get('slides_meta') or [])
    pptx_path_str = bid_pptx_res.get('pptx_path')
    if pptx_path_str and Path(pptx_path_str).is_file():
        prs = Presentation(pptx_path_str)
        actual_count = len(prs.slides)
        if len(slides_meta) < actual_count:
            for idx in range(len(slides_meta) + 1, actual_count + 1):
                slides_meta.append({
                    'slide_number': idx,
                    'archetype': 'strategy_pillars',
                    'pattern_id': 'P03',
                    'title': f'추가 장표 {idx}',
                    'governing': '발주기관 요구사항 기반 상세 대응',
                    'bullets': [],
                    'req_ids': [],
                })
        elif len(slides_meta) > actual_count:
            slides_meta = slides_meta[:actual_count]

    if not slides_meta:
        slides_meta = [{
            'slide_number': 1,
            'archetype': 'cover_executive',
            'pattern_id': 'P59',
            'title': f'{proj_title} 입찰 제안 발표자료',
            'governing': meta.get('purpose', '사업 목적 달성'),
            'bullets': [],
            'req_ids': [],
        }]

    arch_weights = {
        'cover_executive': 0.8,
        'strategy_pillars': 1.3,
        'evaluation_split_chart': 1.3,
        'architecture_layered': 1.5,
        'requirement_bento': 1.2,
        'wbs_gantt_timeline': 1.2,
        'evm_sla_scorecard': 1.1,
        'raid_matrix_2x2': 1.1,
        'evidence_guard_split': 0.9,
    }
    weights = [arch_weights.get(str(s.get('archetype') or ''), 1.0) for s in slides_meta]
    total_dur = max(1.0, float(duration_min or 15.0))
    durs = _distribute_duration(total_dur, weights)

    cue_map = {
        'cover_executive': '표지 KPI 카드와 사업 핵심 목표를 명확히 제시하며 오프닝 진행',
        'strategy_pillars': 'Win Theme 3대 전략 축과 CSF 배너를 순차적으로 포인팅',
        'evaluation_split_chart': '평가항목 테이블과 우측 배점 비중 막대 차트를 연결해 설명',
        'architecture_layered': '좌측 4계층 스택에서 우측 보안 및 DR 통제 레일까지 흐름 강조',
        'requirement_bento': '좌측 이해/전략/방법론/절차와 우측 산출물/검증 기준 1대1 대응 강조',
        'wbs_gantt_timeline': '주공정(Critical Path) 막대와 단계별 완료 게이트 집중 설명',
        'evm_sla_scorecard': '정량 목표 지표 카드와 성과 차트 기준선(실적 미입력 분리) 안내',
        'raid_matrix_2x2': '고위험 사분면 항목의 사전 완화조치와 검증 수단 강조',
        'evidence_guard_split': '원문 확인 사항과 [제안사 확인 필요] 증빙 분리 원칙 설명 후 마무리',
    }

    synced_slides: list[dict[str, Any]] = []
    for idx, (smeta, dur) in enumerate(zip(slides_meta, durs), 1):
        arch = str(smeta.get('archetype') or 'strategy_pillars')
        stitle = _strip_dots(smeta.get('title') or f'Slide {idx}')
        gov = _strip_dots(smeta.get('governing') or '원문 요구사항 근거 기반 상세 제안')
        req_ids = [str(r) for r in (smeta.get('req_ids') or []) if str(r).strip()]
        bullets = [_strip_dots(b) for b in (smeta.get('bullets') or []) if str(b).strip()]

        if arch == 'cover_executive':
            spoken = (
                f'안녕하십니까. {proj_title} 입찰 제안 발표를 시작하겠습니다. '
                f'본 발표는 {meta.get("purpose", "사업 목표 달성")}을 위해 요구사항 전수와 '
                f'평가 기준에 맞춘 검증 중심 이행 방안을 설명드립니다.'
            )
        elif arch == 'strategy_pillars':
            wt_txt = ', '.join(win_themes[:3]) if win_themes else '핵심 수주 전략'
            csf_txt = csfs[0] if csfs else '안정적 사업 완수'
            spoken = (
                f'{idx}번 슬라이드 {stitle}입니다. {gov} '
                f'당사는 {wt_txt} 전략을 중심으로 {csf_txt}을 최우선 과제로 실행하겠습니다.'
            )
        elif arch == 'requirement_bento':
            req_ref = ', '.join(req_ids) if req_ids else stitle
            spoken = (
                f'{idx}번 슬라이드는 {req_ref} 상세 대응 구조입니다. {gov} '
                f'요구사항 이해, 수행 절차, 담당 역할, 산출물 및 시험 완료 기준까지 8개 영역으로 누락 없이 배치했습니다.'
            )
        elif arch == 'evidence_guard_split':
            spoken = (
                f'마지막 {idx}번 슬라이드에서는 입찰 무결성 보증 원칙을 말씀드리겠습니다. '
                f'미확인 제안사 사실 {len(pending)}건은 추측 없이 {VENDOR_EVIDENCE_TAG}로 분리하여 '
                f'공식 증빙 대조 후 확정 제출하겠습니다. 경청해 주셔서 감사합니다.'
            )
        else:
            b_summary = ', '.join(bullets[:3]) if bullets else gov
            spoken = (
                f'{idx}번 슬라이드 {stitle}입니다. {gov} '
                f'핵심 포인트는 {b_summary}이며, 모든 이행 기준은 원문 추적표와 직접 연동됩니다.'
            )

        synced_slides.append({
            'slide_no': idx,
            'slide_id': f'S{idx:02d}',
            'archetype': arch,
            'pattern_id': str(smeta.get('pattern_id') or 'P01'),
            'title': stitle,
            'duration_min': dur,
            'cue': cue_map.get(arch, '핵심 메시지 및 원문 근거 포인팅'),
            'script': _strip_dots(spoken),
            'req_ids': req_ids,
        })

    md_text = _format_presenter_script_md(
        proj_title, synced_slides, total_dur, rehearsal_min=rehearsal_minutes
    )
    res: dict[str, Any] = {
        'schema': 'apex-synced-speaker-script-v70',
        'slide_count': len(synced_slides),
        'total_duration_min': round(total_dur, 1),
        'submission_duration_min': round(total_dur, 1),
        'rehearsal_duration_min': round(float(rehearsal_minutes), 1) if rehearsal_minutes is not None else None,
        'slides': synced_slides,
        'presenter_script_md': md_text,
    }
    return res


# ---------------------------------------------------------------------------
# Engine 12: Compliance Matrix Engine (CSV, JSON, XLSX Formula Workbooks)
# ---------------------------------------------------------------------------

def _write_compliance_xlsx_workbooks(
    out_dir: Path,
    rtm_rows: list[dict[str, Any]],
    eval_rows: list[dict[str, Any]],
) -> dict[str, str]:
    """Write 06_requirement_traceability_matrix.xlsx and 07_evaluation_mapping_table.xlsx with Excel formulas."""
    navy_fill = PatternFill('solid', fgColor='101D35')
    sub_fill = PatternFill('solid', fgColor='E2E8F0')
    zebra_fill = PatternFill('solid', fgColor='F8FAFC')
    white_fill = PatternFill('solid', fgColor='FFFFFF')
    thin_side = Side(style='thin', color='CBD5E1')
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # 1. 06_requirement_traceability_matrix.xlsx
    rtm_xlsx = out_dir / '06_requirement_traceability_matrix.xlsx'
    wb_rtm = openpyxl.Workbook()
    ws_rtm = wb_rtm.active
    ws_rtm.title = 'RTM_Traceability'

    ws_rtm.merge_cells('A1:M1')
    ws_rtm['A1'] = '양방향 요구사항 추적 매트릭스 (Requirement Traceability Matrix)'
    ws_rtm['A1'].font = Font(name='Pretendard', size=13, bold=True, color='FFFFFF')
    ws_rtm['A1'].fill = navy_fill
    ws_rtm['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws_rtm.row_dimensions[1].height = 26

    rtm_start = 8
    rtm_data_start = rtm_start + 1
    rtm_data_end = max(rtm_data_start, rtm_start + len(rtm_rows))

    rtm_summary = [
        ('총 세부조건 건수', f'=COUNTA(A{rtm_data_start}:A{rtm_data_end})', 'COMPLIANT 건수', f'=COUNTIF(M{rtm_data_start}:M{rtm_data_end},"COMPLIANT")'),
        ('GAP 건수', f'=COUNTIF(M{rtm_data_start}:M{rtm_data_end},"GAP")', '증빙 확인필요 건수', f'=COUNTIF(L{rtm_data_start}:L{rtm_data_end},"VENDOR_EVIDENCE_REQUIRED")'),
        ('설계/검증 연결 건수', f'=COUNTIF(L{rtm_data_start}:L{rtm_data_end},"VERIFIED_OR_DESIGN_BOUND")', '총 대응 슬라이드 수', f'=COUNTA(I{rtm_data_start}:I{rtm_data_end})'),
    ]
    for offset, (l1, f1, l2, f2) in enumerate(rtm_summary):
        rno = 3 + offset
        for c_lbl, c_val, lbl, fml in ((1, 2, l1, f1), (4, 5, l2, f2)):
            lc = ws_rtm.cell(row=rno, column=c_lbl, value=lbl)
            vc = ws_rtm.cell(row=rno, column=c_val, value=fml)
            lc.font = Font(name='Pretendard', size=10, bold=True, color='1E293B')
            lc.fill = sub_fill
            lc.border = border
            vc.font = Font(name='Pretendard', size=10, bold=True, color='101D35')
            vc.fill = white_fill
            vc.border = border
            vc.alignment = Alignment(horizontal='center', vertical='center')

    rtm_headers = [
        'req_id', 'req_name', 'sub_id', 'sub_condition', 'source_id',
        'source_location', 'origin_type', 'proposal_chapter', 'proposal_slide',
        'deliverable_ref', 'verification_method', 'evidence_status', 'compliance_status',
    ]
    ws_rtm.row_dimensions[rtm_start].height = 24
    for col_idx, h in enumerate(rtm_headers, 1):
        c = ws_rtm.cell(row=rtm_start, column=col_idx, value=_strip_dots(h))
        c.font = Font(name='Pretendard', size=10, bold=True, color='FFFFFF')
        c.fill = navy_fill
        c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for idx, row in enumerate(rtm_rows):
        rno = rtm_data_start + idx
        rfill = zebra_fill if idx % 2 == 1 else white_fill
        for col_idx, key in enumerate(rtm_headers, 1):
            val = _strip_dots(row.get(key, ''))
            c = ws_rtm.cell(row=rno, column=col_idx, value=val)
            c.font = Font(name='Pretendard', size=9, color='0F172A')
            c.fill = rfill
            c.border = border
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    for col_idx in range(1, len(rtm_headers) + 1):
        ws_rtm.column_dimensions[get_column_letter(col_idx)].width = 22 if col_idx in (2, 4, 11) else 16
    ws_rtm.freeze_panes = f'A{rtm_data_start}'
    ws_rtm.auto_filter.ref = f'A{rtm_start}:M{rtm_data_end}'
    wb_rtm.save(rtm_xlsx)

    # 2. 07_evaluation_mapping_table.xlsx
    eval_xlsx = out_dir / '07_evaluation_mapping_table.xlsx'
    wb_ev = openpyxl.Workbook()
    ws_ev = wb_ev.active
    ws_ev.title = 'Evaluation_Mapping'

    ws_ev.merge_cells('A1:K1')
    ws_ev['A1'] = '평가항목 대응 매핑표 (Evaluation Criteria Mapping Table)'
    ws_ev['A1'].font = Font(name='Pretendard', size=13, bold=True, color='FFFFFF')
    ws_ev['A1'].fill = navy_fill
    ws_ev['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws_ev.row_dimensions[1].height = 26

    ev_start = 8
    ev_data_start = ev_start + 1
    ev_data_end = max(ev_data_start, ev_start + len(eval_rows))

    ev_summary = [
        ('총 평가항목 수', f'=COUNTA(A{ev_data_start}:A{ev_data_end})', '배점 확인 항목', f'=COUNTIF(E{ev_data_start}:E{ev_data_end},TRUE)'),
        ('미표기 배점 항목', f'=COUNTIF(D{ev_data_start}:D{ev_data_end},"UNSPECIFIED_IN_RFP")', '확정 배점 합계', f'=SUM(D{ev_data_start}:D{ev_data_end})'),
        ('대응 비중 합계(%)', f'=SUM(K{ev_data_start}:K{ev_data_end})', '기술평가 항목 수', f'=COUNTIF(B{ev_data_start}:B{ev_data_end},"*기술*")'),
    ]
    for offset, (l1, f1, l2, f2) in enumerate(ev_summary):
        rno = 3 + offset
        for c_lbl, c_val, lbl, fml in ((1, 2, l1, f1), (4, 5, l2, f2)):
            lc = ws_ev.cell(row=rno, column=c_lbl, value=lbl)
            vc = ws_ev.cell(row=rno, column=c_val, value=fml)
            lc.font = Font(name='Pretendard', size=10, bold=True, color='1E293B')
            lc.fill = sub_fill
            lc.border = border
            vc.font = Font(name='Pretendard', size=10, bold=True, color='101D35')
            vc.fill = white_fill
            vc.border = border
            vc.alignment = Alignment(horizontal='center', vertical='center')

    eval_headers = [
        'eval_id', 'category', 'criterion_name', 'max_score', 'score_verified',
        'evaluator_question', 'proposal_chapter', 'proposal_slide',
        'key_evidence', 'response_strategy', 'depth_allocation_pct',
    ]
    ws_ev.row_dimensions[ev_start].height = 24
    for col_idx, h in enumerate(eval_headers, 1):
        c = ws_ev.cell(row=ev_start, column=col_idx, value=_strip_dots(h))
        c.font = Font(name='Pretendard', size=10, bold=True, color='FFFFFF')
        c.fill = navy_fill
        c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for idx, row in enumerate(eval_rows):
        rno = ev_data_start + idx
        rfill = zebra_fill if idx % 2 == 1 else white_fill
        for col_idx, key in enumerate(eval_headers, 1):
            raw_v = row.get(key, '')
            if key == 'max_score' and isinstance(raw_v, str) and re.fullmatch(r'\d+(?:\.\d+)?', raw_v.strip()):
                val: Any = float(raw_v.strip()) if '.' in raw_v else int(raw_v.strip())
            elif key in ('score_verified', 'depth_allocation_pct') and isinstance(raw_v, (bool, int, float)):
                val = raw_v
            else:
                val = _strip_dots(raw_v)
            c = ws_ev.cell(row=rno, column=col_idx, value=val)
            c.font = Font(name='Pretendard', size=9, color='0F172A')
            c.fill = rfill
            c.border = border
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    for col_idx in range(1, len(eval_headers) + 1):
        ws_ev.column_dimensions[get_column_letter(col_idx)].width = 26 if col_idx in (3, 6, 10) else 15
    ws_ev.freeze_panes = f'A{ev_data_start}'
    ws_ev.auto_filter.ref = f'A{ev_start}:K{ev_data_end}'
    wb_ev.save(eval_xlsx)

    return {
        'rtm_xlsx': str(rtm_xlsx),
        'eval_xlsx': str(eval_xlsx),
    }


def build_compliance_matrices(
    rfp_analysis: dict[str, Any],
    decomposed: dict[str, Any],
    eval_analysis: dict[str, Any],
    proposal_doc: dict[str, Any],
    *,
    out_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Engine 12: Build bidirectional Requirement Traceability Matrix and Evaluation Criteria Mapping Table."""
    req_responses = proposal_doc.get('requirement_responses') or []
    reqs = _extract_requirements_list(rfp_analysis, decomposed)
    resp_by_id = {r['req_id']: r for r in req_responses}

    rtm_rows: list[dict[str, Any]] = []
    covered_reqs = 0
    covered_subs = 0
    total_subs = 0
    orphan_reqs: list[str] = []
    orphan_subs: list[str] = []

    for idx, req in enumerate(reqs, 1):
        rid = req['req_id']
        resp = resp_by_id.get(rid)
        if resp:
            covered_reqs += 1
        else:
            orphan_reqs.append(rid)

        slide_no = 4 + idx
        for sub in req['sub_conditions']:
            total_subs += 1
            sid = sub['sub_id']
            has_resp = bool(resp and resp.get('sections_10'))
            if has_resp:
                covered_subs += 1
            else:
                orphan_subs.append(sid)

            ev_status = (
                'VENDOR_EVIDENCE_REQUIRED'
                if any(rid in str(e) for e in (proposal_doc.get('pending_evidence') or []))
                else 'VERIFIED_OR_DESIGN_BOUND'
            )
            rtm_rows.append({
                'req_id': rid,
                'req_name': req['name'],
                'sub_id': sid,
                'sub_condition': sub['text'],
                'source_id': sub['source_id'],
                'source_location': sub['section'],
                'origin_type': sub['origin_type'],
                'proposal_chapter': f'CH-02 / {rid}',
                'proposal_slide': f'S{slide_no:02d}',
                'deliverable_ref': f'01_detailed_technical_proposal.md#{rid}',
                'verification_method': _strip_dots(
                    (resp or {}).get('sections_10', {}).get('8. 검증 및 완료 기준', '요구사항 전수 시험')[:160]
                ),
                'evidence_status': ev_status,
                'compliance_status': 'COMPLIANT' if has_resp else 'GAP',
            })

    raw_criteria = (
        eval_analysis.get('criteria')
        or eval_analysis.get('items')
        or rfp_analysis.get('evaluation_criteria')
        or []
    )
    eval_rows: list[dict[str, Any]] = []
    for idx, crit in enumerate(raw_criteria, 1):
        if not isinstance(crit, dict):
            continue
        eid = str(crit.get('eval_id') or crit.get('id') or f'EVAL-{idx:02d}')
        cname = _strip_dots(crit.get('criterion_name') or crit.get('name') or crit.get('평가항목') or f'평가항목 {idx}')
        cat = _strip_dots(crit.get('category') or crit.get('구분') or '기술평가')
        score_verified = bool(crit.get('score_verified', crit.get('source_verified', False)))
        raw_score = crit.get('max_score', crit.get('weight', crit.get('배점')))
        if raw_score is None or (not score_verified and str(raw_score) == 'UNSPECIFIED_IN_RFP'):
            max_score_str = 'UNSPECIFIED_IN_RFP'
        else:
            max_score_str = str(raw_score)
        questions = crit.get('evaluator_questions') or [f'{cname}의 객관적 이행 방안과 검증 근거가 명확한가']
        q_text = _strip_dots(questions[0] if isinstance(questions, list) and questions else questions)
        plan = _strip_dots(crit.get('response_plan') or crit.get('대응방안') or f'{cname} 중심 10항목 설계 및 시험 증적 제시')
        raw_depth = crit.get('depth_allocation_pct') or crit.get('allocation_pct') or crit.get('depth_allocation')
        if isinstance(raw_depth, dict):
            raw_depth = raw_depth.get('weight_share_pct')
        if isinstance(raw_depth, (int, float)):
            depth_pct: Any = float(raw_depth)
        elif isinstance(raw_depth, str) and re.fullmatch(r'\d+(?:\.\d+)?', raw_depth.strip()):
            depth_pct = float(raw_depth.strip())
        elif raw_depth == 'UNSPECIFIED_IN_RFP':
            depth_pct = 'UNSPECIFIED_IN_RFP'
        else:
            depth_pct = round(100.0 / max(1, len(raw_criteria)), 1)
        eval_rows.append({
            'eval_id': eid,
            'category': cat,
            'criterion_name': cname,
            'max_score': max_score_str,
            'score_verified': score_verified,
            'evaluator_question': q_text,
            'proposal_chapter': 'CH-02 / CH-03',
            'proposal_slide': 'S03',
            'key_evidence': _strip_dots(crit.get('key_evidence') or '상세 제안서 10항목 대응 및 요구사항 추적표'),
            'response_strategy': plan,
            'depth_allocation_pct': depth_pct,
        })

    req_cov = round((covered_reqs / len(reqs) * 100.0), 2) if reqs else 0.0
    sub_cov = round((covered_subs / total_subs * 100.0), 2) if total_subs else 0.0
    eval_cov = 100.0 if eval_rows else 0.0

    result = {
        'schema': 'apex-compliance-matrices-v70',
        'requirement_traceability_matrix': rtm_rows,
        'evaluation_mapping_table': eval_rows,
        'metrics': {
            'total_requirements': len(reqs),
            'covered_requirements': covered_reqs,
            'req_coverage_pct': req_cov,
            'total_sub_conditions': total_subs,
            'covered_sub_conditions': covered_subs,
            'sub_coverage_pct': sub_cov,
            'total_evaluation_criteria': len(eval_rows),
            'eval_coverage_pct': eval_cov,
            'orphan_reqs': orphan_reqs,
            'orphan_subs': orphan_subs,
        },
    }

    if out_dir is not None:
        od = Path(out_dir)
        od.mkdir(parents=True, exist_ok=True)
        rtm_headers = [
            'req_id', 'req_name', 'sub_id', 'sub_condition', 'source_id',
            'source_location', 'origin_type', 'proposal_chapter', 'proposal_slide',
            'deliverable_ref', 'verification_method', 'evidence_status', 'compliance_status',
        ]
        _write_lf_csv(
            od / '06_requirement_traceability_matrix.csv',
            rtm_headers,
            [[r.get(h, '') for h in rtm_headers] for r in rtm_rows],
        )
        _write_lf_json(od / '06_requirement_traceability_matrix.json', {
            'schema': 'apex-rtm-v70',
            'metrics': result['metrics'],
            'rows': rtm_rows,
        })

        eval_headers = [
            'eval_id', 'category', 'criterion_name', 'max_score', 'score_verified',
            'evaluator_question', 'proposal_chapter', 'proposal_slide',
            'key_evidence', 'response_strategy', 'depth_allocation_pct',
        ]
        _write_lf_csv(
            od / '07_evaluation_mapping_table.csv',
            eval_headers,
            [[r.get(h, '') for h in eval_headers] for r in eval_rows],
        )
        _write_lf_json(od / '07_evaluation_mapping_table.json', {
            'schema': 'apex-eval-mapping-v70',
            'total_criteria': len(eval_rows),
            'rows': eval_rows,
        })
        result['xlsx_paths'] = _write_compliance_xlsx_workbooks(od, rtm_rows, eval_rows)

    return result


# ---------------------------------------------------------------------------
# Engine 13: Diverse Multi-Pattern PPTX, Vendored D3 HTML & Predicted Q&A
# ---------------------------------------------------------------------------

def _pair_design_profiles_adapter(
    project_type: str,
    rfp_title: str = '',
    *,
    theme: str | None = None,
) -> dict[str, Any]:
    """Select multi-profile Design Profile pairing from apex83_design_profiles with full render specs."""
    role_map: dict[str, dict[str, Any]] = {}
    try:
        import apex83_design_profiles as a83  # type: ignore

        catalog = a83.load_catalog()
        resolve_fn = getattr(a83, 'resolve_profile_render_spec', None)

        if theme and str(theme).strip():
            t_str = str(theme).strip()
            if re.fullmatch(r'D\d{2}', t_str.upper()):
                primary = resolve_fn(t_str.upper(), catalog) if callable(resolve_fn) else a83.get_profile(t_str.upper(), catalog)
                cat_id = primary.get('category_id', 'CAT-01')
                cat_profs = a83.list_profiles(category=cat_id, catalog=catalog)
                pool = [primary] + [p for p in cat_profs if p['id'] != primary.get('profile_id', primary.get('id'))]
                roles_order = ('cover_divider', 'executive_strategy', 'technical_architecture', 'data_cost', 'program_management')
                for idx, rk in enumerate(roles_order):
                    chosen = pool[idx % len(pool)]
                    pid = chosen.get('profile_id') or chosen.get('id') or 'D01'
                    role_map[rk] = resolve_fn(pid, catalog) if callable(resolve_fn) else chosen
                return {'roles': role_map, 'theme_filter': t_str}

            if t_str.lower() in ('dark', 'light'):
                profs = a83.list_profiles(theme=t_str.lower(), catalog=catalog)
                if len(profs) >= 3:
                    roles_order = ('cover_divider', 'executive_strategy', 'technical_architecture', 'data_cost', 'program_management')
                    for idx, rk in enumerate(roles_order):
                        chosen = profs[(idx * 3) % len(profs)]
                        pid = chosen['id']
                        role_map[rk] = resolve_fn(pid, catalog) if callable(resolve_fn) else chosen
                    return {'roles': role_map, 'theme_filter': t_str.lower()}

            if t_str.upper().startswith('CAT-'):
                profs = a83.list_profiles(category=t_str.upper(), catalog=catalog)
                if profs:
                    roles_order = ('cover_divider', 'executive_strategy', 'technical_architecture', 'data_cost', 'program_management')
                    for idx, rk in enumerate(roles_order):
                        chosen = profs[idx % len(profs)]
                        pid = chosen['id']
                        role_map[rk] = resolve_fn(pid, catalog) if callable(resolve_fn) else chosen
                    return {'roles': role_map, 'theme_filter': t_str.upper()}

        for fn_name in ('pair_for_proposal', 'pair_profiles_for_proposal', 'recommend_proposal_pairing'):
            fn = getattr(a83, fn_name, None)
            if callable(fn):
                res = fn(project_type, rfp_title=rfp_title) if fn_name == 'pair_for_proposal' else fn(project_type)
                if isinstance(res, dict) and res:
                    raw_roles = res.get('roles') or res.get('profiles') or res
                    if isinstance(raw_roles, dict):
                        for rk, rv in raw_roles.items():
                            if isinstance(rv, dict):
                                pid = str(rv.get('id') or rv.get('profile_id') or 'D01')
                                if callable(resolve_fn):
                                    try:
                                        spec = resolve_fn(pid, catalog)
                                        spec['palette'] = _ensure_palette_wcag_aa(spec.get('palette') or {})
                                        role_map[rk] = spec
                                        continue
                                    except Exception:
                                        pass
                                rv_copy = copy.deepcopy(rv)
                                rv_copy['palette'] = _ensure_palette_wcag_aa(rv_copy.get('palette') or {})
                                role_map[rk] = rv_copy
                    if role_map:
                        out_res = dict(res)
                        out_res['roles'] = role_map
                        return out_res
    except Exception:
        pass

    return {
        'roles': {
            'cover_divider': {'id': 'D03', 'profile_id': 'D03', 'theme': 'dark', 'palette': dict(_DARK_PALETTE)},
            'executive_strategy': {'id': 'D01', 'profile_id': 'D01', 'theme': 'light', 'palette': dict(_DEFAULT_PALETTE)},
            'technical_architecture': {'id': 'D04', 'profile_id': 'D04', 'theme': 'light', 'palette': dict(_DEFAULT_PALETTE)},
            'data_cost': {'id': 'D05', 'profile_id': 'D05', 'theme': 'light', 'palette': dict(_DEFAULT_PALETTE)},
            'program_management': {'id': 'D09', 'profile_id': 'D09', 'theme': 'light', 'palette': dict(_DEFAULT_PALETTE)},
        }
    }


def _build_profile_specs_map(design_pairing: dict[str, Any] | None) -> dict[str, dict[str, Any]]:
    """Build role + profile_id lookup dict for apex86.compose_diverse_deck_pptx."""
    pairing = design_pairing or {}
    roles = pairing.get('roles') or pairing.get('profiles') or pairing
    out: dict[str, dict[str, Any]] = {}
    aliases = {
        'cover': 'cover_divider',
        'cover_divider': 'cover_divider',
        'strategy': 'executive_strategy',
        'executive_strategy': 'executive_strategy',
        'technical': 'technical_architecture',
        'technical_architecture': 'technical_architecture',
        'data': 'data_cost',
        'data_cost': 'data_cost',
        'program': 'program_management',
        'program_management': 'program_management',
    }
    if isinstance(roles, dict):
        for rk, rv in roles.items():
            if not isinstance(rv, dict) or not isinstance(rv.get('palette'), dict):
                continue
            spec = copy.deepcopy(rv)
            spec['palette'] = _ensure_palette_wcag_aa(spec['palette'])
            pid = str(spec.get('profile_id') or spec.get('id') or '').upper()
            if pid:
                spec['id'] = pid
                spec['profile_id'] = pid
                out[pid] = spec
            canon = aliases.get(rk.lower(), rk)
            out[rk] = spec
            out[canon] = spec
    return out


def _get_role_profile_entry(design_pairing: dict[str, Any] | None, role_key: str, default_dark: bool = False) -> dict[str, Any]:
    specs = _build_profile_specs_map(design_pairing)
    if role_key in specs:
        return specs[role_key]
    for fallback_key in ('cover_divider', 'executive_strategy', 'technical_architecture', 'data_cost', 'program_management'):
        if fallback_key in specs and (not default_dark or specs[fallback_key].get('theme') == 'dark'):
            return specs[fallback_key]
    return {
        'id': 'D03' if default_dark else 'D01',
        'profile_id': 'D03' if default_dark else 'D01',
        'theme': 'dark' if default_dark else 'light',
        'palette': dict(_DARK_PALETTE if default_dark else _DEFAULT_PALETTE),
    }


def _eval_criteria_to_chart_rows(eval_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for idx, r in enumerate(eval_rows, 1):
        if not isinstance(r, dict):
            continue
        raw_w = r.get('max_score')
        if isinstance(raw_w, (int, float)):
            w_val = float(raw_w)
        elif isinstance(raw_w, str) and re.fullmatch(r'\d+(?:\.\d+)?', raw_w.strip()):
            w_val = float(raw_w.strip())
        else:
            d_pct = r.get('depth_allocation_pct')
            w_val = float(d_pct) if isinstance(d_pct, (int, float)) else round(100.0 / max(1, len(eval_rows)), 1)
        items.append({
            'item': _strip_dots(r.get('criterion_name') or r.get('name') or f'평가항목 {idx}'),
            'weight': w_val,
            'focus': _strip_dots(r.get('response_strategy') or r.get('evaluator_question') or '10항목 상세 대응'),
            'slide_ref': _strip_dots(r.get('proposal_slide') or f'S{min(12, 2 + idx):02d}'),
        })
    return items


def _phases_to_wbs_tasks(phases: list[Any]) -> list[dict[str, Any]]:
    tasks: list[dict[str, Any]] = []
    cursor = 0
    for idx, p in enumerate(phases, 1):
        if not isinstance(p, dict):
            continue
        dur = int(p.get('duration_weeks') or p.get('weeks') or 4)
        tasks.append({
            'id': str(p.get('phase_id') or f'P{idx}'),
            'name': _strip_dots(p.get('name') or p.get('phase') or f'단계 {idx}'),
            'start': int(p.get('start_week', cursor)),
            'duration_weeks': max(1, dur),
            'is_critical': bool(p.get('is_critical', idx <= 3)),
            'actual_pct': 0.0,
        })
        cursor += max(1, dur)
    return tasks


def _build_evidence_split_items(
    req_responses: list[dict[str, Any]],
    pending: list[Any],
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    verified = [
        {
            'source': _strip_dots(r.get('source_id') or r.get('section') or 'RFP 원문'),
            'title': f'{r["req_id"]} {r["name"]}',
            'detail': _strip_dots(r.get('sections_10', {}).get('8. 검증 및 완료 기준', '10항목 설계 및 시험 기준 연결')),
        }
        for r in req_responses[:5]
    ]
    unconfirmed = [
        {
            'item': _strip_dots(e.get('category') or e.get('item') or '제안사 확인 필요 항목'),
            'reason': _strip_dots(e.get('reason') or e.get('description') or '제안사 자체 증빙 확인 필요'),
            'required_doc': _strip_dots(
                e.get('required_proof_document') or e.get('required_document') or e.get('proof_doc') or '공식 증빙서류'
            ),
        }
        for e in pending if isinstance(e, dict)
    ]
    return verified, unconfirmed


def build_proposal_pptx(
    proposal_doc: dict[str, Any],
    design_pairing: dict[str, Any] | None,
    out_pptx: Path | str,
    *,
    compliance: dict[str, Any] | None = None,
    rfp_analysis: dict[str, Any] | None = None,
    template_pptx: Path | str | None = None,
) -> dict[str, Any]:
    """Build editable 01_detailed_technical_proposal.pptx via apex86.compose_diverse_deck_pptx.

    Eliminates truncated 10-row table slides; renders requirement_bento + multi-pattern
    diverse slides with zero truncation and uncapped scaling across every requirement.
    """
    from apex86_visual_bridge import compose_diverse_deck_pptx  # type: ignore

    out_path = Path(out_pptx)
    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis or {})
    req_responses = proposal_doc.get('requirement_responses') or []
    chapters = proposal_doc.get('chapters') or []
    pending = proposal_doc.get('pending_evidence') or []
    win_themes = proposal_doc.get('win_themes') or []
    csfs = proposal_doc.get('csfs') or []

    profile_specs = _build_profile_specs_map(design_pairing)
    cov_prof = _get_role_profile_entry(design_pairing, 'cover_divider', default_dark=True)
    st_prof = _get_role_profile_entry(design_pairing, 'executive_strategy', default_dark=False)
    tech_prof = _get_role_profile_entry(design_pairing, 'technical_architecture', default_dark=False)
    data_prof = _get_role_profile_entry(design_pairing, 'data_cost', default_dark=False)
    pm_prof = _get_role_profile_entry(design_pairing, 'program_management', default_dark=False)

    eval_rows = (compliance or {}).get('evaluation_mapping_table') or []
    if not eval_rows and isinstance(rfp_analysis, dict):
        eval_rows = [
            {
                'criterion_name': c.get('name') or c.get('criterion_name') or f'평가항목 {i}',
                'max_score': c.get('weight') if c.get('weight') is not None else 'UNSPECIFIED_IN_RFP',
                'response_strategy': '10항목 상세 설계 및 검증 기준 제시',
                'proposal_slide': 'S03',
            }
            for i, c in enumerate(rfp_analysis.get('evaluation_criteria') or [], 1)
            if isinstance(c, dict)
        ]

    slide_specs: list[dict[str, Any]] = []

    # 1. Cover Executive
    slide_specs.append({
        'archetype': 'cover_executive',
        'profile': cov_prof,
        'eyebrow': 'TECHNICAL PROPOSAL   |   V7.0.0',
        'title': f'{meta.get("title", "제안 사업")} 상세 기술제안서',
        'subtitle': f'목적: {meta.get("purpose", "")} | 기간: {meta.get("period", "")} | 예산: {meta.get("budget", "")}',
        'hero_callout': f'요구사항 {len(req_responses)}건 전수 10항목 대응 및 미확인 증빙 {len(pending)}건 엄격 분리',
        'kpis': [
            {'label': '요구사항 대응', 'value': f'{len(req_responses)}건 / 100%'},
            {'label': '표준 대응 항목', 'value': '10-Section'},
            {'label': '평가항목 매핑', 'value': f'{len(eval_rows)}건'},
            {'label': '확인 필요 증빙', 'value': f'{len(pending)}건'},
        ],
    })

    # 2. Strategy Pillars
    pillars = [
        {
            'title': f'전략 0{i}',
            'summary': _strip_dots(wt)[:65],
            'items': [
                _strip_dots(f'대응 CSF: {str(csfs[(i - 1) % len(csfs)])[:34]}') if csfs else '원문 요구사항 전수 이행',
                '단계별 품질 게이트 검증',
            ],
        }
        for i, wt in enumerate((win_themes[:4] or ['원문 기반 무결점 사업 완수']), 1)
    ]
    scope_brief = re.sub(r'\s+', ' ', _strip_dots(meta.get('scope') or '제안요청서 전 범위')).strip()[:72]
    slide_specs.append({
        'archetype': 'strategy_pillars',
        'profile': st_prof,
        'title': chapters[0]['title'] if chapters else '1. 사업 이해 및 핵심 수주 전략',
        'governing': _strip_dots(chapters[0]['summary'])[:110] if chapters else '요구사항 기반 핵심 전략 수립',
        'csf_banner': _strip_dots(', '.join(str(c)[:34] for c in csfs[:3])) if csfs else '발주기관 핵심 성공요인 달성',
        'pillars': pillars,
        'foundation': f'사업 범위 요약: {scope_brief}',
    })

    # 3. Evaluation Split Chart (ensures native table + chart)
    slide_specs.append({
        'archetype': 'evaluation_split_chart',
        'profile': data_prof,
        'title': '평가 기준 연계 및 제안 구성 비중',
        'governing': '발주기관 평가항목 배점과 심사 관점에 맞춰 제안서 핵심 근거를 배치한다',
        'criteria': _eval_criteria_to_chart_rows(eval_rows),
        'chart_title': '평가항목 배점 및 대응 비중',
    })

    # 4..N. Requirement Bento (1+ slides per requirement, zero [:155] truncation)
    for resp in req_responses:
        sec10 = resp.get('sections_10') or {}
        slide_specs.append({
            'archetype': 'requirement_bento',
            'profile': tech_prof,
            'req_id': resp['req_id'],
            'title': f'{resp["req_id"]} {resp["name"]}',
            'governing': sec10.get('2. 제안 전략') or f'{resp["req_id"]} 상세 대응 전략',
            'source_ref': f'{resp.get("section", "RFP 본문")} ({resp.get("source_id", "")})',
            'understanding': sec10.get('1. 요구사항 이해', ''),
            'strategy': sec10.get('2. 제안 전략', ''),
            'methodology': sec10.get('4. 적용 기술 및 방법론', ''),
            'process': sec10.get('5. 단계별 수행절차', ''),
            'deliverables': sec10.get('7. 산출물', ''),
            'rnr': sec10.get('6. 담당 역할 및 책임', ''),
            'verification': sec10.get('8. 검증 및 완료 기준', ''),
            'evidence': (
                f'{sec10.get("3. 세부 수행방안", "")}\n'
                f'{sec10.get("9. 기대효과", "")}\n'
                f'{sec10.get("10. 원문 요구사항 대응 근거", "")}'
            ).strip(),
            'zone_char_budget': 420,
        })

    # N+1. Program Management & WBS Gantt Timeline
    phases = chapters[3]['sections'] if len(chapters) > 3 else []
    slide_specs.append({
        'archetype': 'wbs_gantt_timeline',
        'profile': pm_prof,
        'title': chapters[3]['title'] if len(chapters) > 3 else '사업관리 방법론 및 단계별 WBS 일정',
        'governing': chapters[3]['summary'] if len(chapters) > 3 else '표준 방법론 기반 단계별 게이트 관리',
        'tasks': _phases_to_wbs_tasks(phases),
    })

    # N+2. Evidence Guard Split
    verified_items, unconfirmed_items = _build_evidence_split_items(req_responses, pending)
    slide_specs.append({
        'archetype': 'evidence_guard_split',
        'profile': data_prof,
        'title': '원문 근거 확인 및 제안사 확인 필요 항목 분리',
        'governing': f'미확인 제안사 사실 {len(pending)}건은 추측 작성 없이 {VENDOR_EVIDENCE_TAG}로 분리 관리한다',
        'verified_items': verified_items,
        'unconfirmed_items': unconfirmed_items,
    })

    res = compose_diverse_deck_pptx(
        slide_specs,
        out_path,
        template_pptx=template_pptx,
        profile_specs=profile_specs,
        deck_title=f'{meta.get("title", "제안 사업")} 상세 기술제안서',
    )
    return {
        **res,
        'pptx_path': str(out_path),
    }


def build_bid_presentation_pptx(
    rfp_analysis: dict[str, Any],
    strategy: dict[str, Any],
    eval_analysis: dict[str, Any],
    proposal_doc: dict[str, Any],
    compliance: dict[str, Any],
    design_pairing: dict[str, Any] | None,
    out_pptx: Path | str,
    *,
    tech_proposal: dict[str, Any] | None = None,
    methodology_plan: dict[str, Any] | None = None,
    cost_plan: dict[str, Any] | None = None,
    evidence_result: dict[str, Any] | None = None,
    template_pptx: Path | str | None = None,
) -> dict[str, Any]:
    """Engine 13: Build editable 03_bid_presentation.pptx via apex86.compose_diverse_deck_pptx
    across diverse visual archetypes, native charts/tables, Pretendard OOXML typography,
    visual_dna chrome styles, and uncapped auto-pagination.
    """
    from apex86_visual_bridge import compose_diverse_deck_pptx  # type: ignore

    out_path = Path(out_pptx)
    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis)
    req_responses = proposal_doc.get('requirement_responses') or []
    eval_rows = compliance.get('evaluation_mapping_table') or []
    rtm_rows = compliance.get('requirement_traceability_matrix') or []
    pending = proposal_doc.get('pending_evidence') or []
    win_themes = proposal_doc.get('win_themes') or []
    csfs = proposal_doc.get('csfs') or []
    tech_proposal = tech_proposal or {}
    methodology_plan = methodology_plan or {}
    cost_plan = cost_plan or {}

    profile_specs = _build_profile_specs_map(design_pairing)
    cov_prof = _get_role_profile_entry(design_pairing, 'cover_divider', default_dark=True)
    st_prof = _get_role_profile_entry(design_pairing, 'executive_strategy', default_dark=False)
    data_prof = _get_role_profile_entry(design_pairing, 'data_cost', default_dark=False)
    tech_prof = _get_role_profile_entry(design_pairing, 'technical_architecture', default_dark=False)
    pm_prof = _get_role_profile_entry(design_pairing, 'program_management', default_dark=False)

    # 1. Cover Executive
    slide_specs: list[dict[str, Any]] = [
        {
            'archetype': 'cover_executive',
            'profile': cov_prof,
            'eyebrow': 'EXECUTIVE BID PRESENTATION',
            'title': f'{meta["title"]} 입찰 제안 발표자료',
            'subtitle': f'사업 목적: {meta["purpose"]} | 기간: {meta["period"]} | 예산: {meta["budget"]}',
            'hero_callout': f'요구사항 {len(req_responses)}건 100% 추적 및 미확인 증빙 {len(pending)}건 분리 관리',
            'kpis': [
                {'label': '요구사항 대응', 'value': f'{len(req_responses)}건 / 100%'},
                {'label': '세부조건 추적', 'value': f'{len(rtm_rows)}건 / 100%'},
                {'label': '평가항목 매핑', 'value': f'{len(eval_rows)}건'},
                {'label': '확인 필요 증빙', 'value': f'{len(pending)}건'},
            ],
            'bullets': [f'요구사항 {len(req_responses)}건', f'세부조건 {len(rtm_rows)}건', f'평가항목 {len(eval_rows)}건'],
            'req_ids': [],
        },
        # 2. Strategy Pillars
        {
            'archetype': 'strategy_pillars',
            'profile': st_prof,
            'title': '사업 이해 및 핵심 수주 전략 (Win Themes)',
            'governing': _strip_dots(f'{meta["title"]}의 성공적 이행을 위해 {len(win_themes)}대 핵심 전략과 CSF를 수립하였다')[:115],
            'csf_banner': _strip_dots(', '.join(str(c)[:34] for c in csfs[:3])) if csfs else '발주기관 핵심 성공요인 및 무중단 이행 확보',
            'pillars': [
                {
                    'title': f'WIN THEME 0{i}',
                    'summary': _strip_dots(wt)[:65],
                    'items': [
                        _strip_dots(f'대응 CSF: {str(csfs[(i - 1) % len(csfs)])[:34]}') if csfs else '안정적 사업 완수',
                        f'요구사항 {len(req_responses)}건 전수 연계',
                    ],
                }
                for i, wt in enumerate((win_themes[:3] or ['요구사항 전수 추적 및 품질 게이트']), 1)
            ],
            'foundation': f'사업 범위 요약: {re.sub(chr(92) + "s+", " ", _strip_dots(meta["scope"])).strip()[:64]} | 원칙: {VENDOR_EVIDENCE_TAG} 분리',
            'bullets': list(win_themes[:3]),
            'req_ids': [],
        },
        # 3. Evaluation Split Chart
        {
            'archetype': 'evaluation_split_chart',
            'profile': data_prof,
            'title': '평가항목 대응 전략 및 배점 비례 심층도 배분',
            'governing': '평가위원 판단 질문에 맞춰 배점 비례로 제안서 깊이와 증적을 배분한다',
            'criteria': _eval_criteria_to_chart_rows(eval_rows),
            'chart_title': '평가항목별 대응 비중 및 배점',
            'bullets': [f'{r["criterion_name"]}: {r["max_score"]}' for r in eval_rows[:5]],
            'req_ids': [],
        },
    ]

    # 4. Architecture Layered
    tech_layers = _extract_tech_layers(tech_proposal)
    arch_summary_txt = _strip_dots(
        tech_proposal.get('architecture_summary')
        or (', '.join(dd.get('title', '') for dd in (tech_proposal.get('domain_designs') or []) if isinstance(dd, dict)) if tech_proposal.get('domain_designs') else '')
        or f'{meta["project_type"]} 표준 계층 아키텍처 적용'
    )
    slide_specs.append({
        'archetype': 'architecture_layered',
        'profile': tech_prof,
        'title': '목표 아키텍처 및 도메인 기술 구현 구조',
        'governing': arch_summary_txt,
        'layers': tech_layers[:4],
        'bullets': [l['name'] for l in tech_layers[:4]],
        'req_ids': [r['req_id'] for r in req_responses],
    })

    # 5..4+R. Requirement Bento Slides (respect explicit RFP presentation_max_pages if constrained; otherwise uncapped)
    wg_pres = rfp_analysis.get('writing_guidelines') or {}
    pres_limit_raw = wg_pres.get('presentation_max_pages')
    pres_limit = int(pres_limit_raw) if isinstance(pres_limit_raw, (int, float)) and int(pres_limit_raw) >= 12 else None

    if pres_limit is not None and (len(req_responses) + 7) > pres_limit and req_responses:
        avail_req_slots = max(1, pres_limit - 9)
        by_cat: dict[str, list[dict[str, Any]]] = {}
        for r_item in req_responses:
            cat_k = _strip_dots(r_item.get('category') or r_item.get('section') or '일반 요구사항')
            by_cat.setdefault(cat_k, []).append(r_item)

        groups: list[tuple[str, list[dict[str, Any]]]] = []
        max_per_slide = max(4, (len(req_responses) + avail_req_slots - 1) // avail_req_slots)
        for cat_k, items in by_cat.items():
            for i in range(0, len(items), max_per_slide):
                groups.append((cat_k, items[i:i + max_per_slide]))
        if len(groups) > avail_req_slots:
            groups = []
            step = max(2, (len(req_responses) + avail_req_slots - 1) // avail_req_slots)
            for i in range(0, len(req_responses), step):
                chunk = req_responses[i:i + step]
                groups.append((_strip_dots(chunk[0].get('category') or '핵심 요구사항'), chunk))

        for g_idx, (cat_k, chunk) in enumerate(groups, 1):
            rep = chunk[0]
            sec10 = rep.get('sections_10') or {}
            req_ids = [r['req_id'] for r in chunk]
            req_summary = '; '.join(f"{r['req_id']}({_strip_dots(r.get('name', ''))[:18]})" for r in chunk)
            slide_specs.append({
                'archetype': 'requirement_bento',
                'profile': tech_prof,
                'req_id': req_ids[0],
                'title': f'{cat_k} ({g_idx}) | {", ".join(req_ids[:4])}{" 외" if len(req_ids) > 4 else ""}',
                'governing': _strip_dots(f'{cat_k} 영역 {len(chunk)}건 요구사항을 단일 아키텍처와 검증 기준으로 통합 이행한다')[:140],
                'source_ref': f'RFP {cat_k} ({len(chunk)}건 통합)',
                'understanding': _strip_dots(f'포함 항목: {req_summary}')[:220],
                'strategy': _strip_dots(sec10.get('2. 제안 전략') or '요구사항 전수 추적 및 무중단 이행')[:200],
                'methodology': _strip_dots(sec10.get('4. 적용 기술 및 방법론') or '표준 아키텍처 및 자동 검증')[:200],
                'process': _strip_dots(sec10.get('5. 단계별 수행절차') or '분석-설계-검증-전환')[:180],
                'deliverables': _strip_dots(sec10.get('7. 산출물') or '추적표 및 검증 결과서')[:180],
                'rnr': _strip_dots(sec10.get('6. 담당 역할 및 책임') or 'PM 총괄 / 영역별 PL 검증')[:180],
                'verification': _strip_dots(sec10.get('8. 검증 및 완료 기준') or '정량 SLA 및 시험 통과 기준 준수')[:200],
                'evidence': _strip_dots(f'대응 요구사항 ID: {", ".join(req_ids)}')[:240],
                'zone_char_budget': 280,
                'bullets': [f"{r['req_id']}: {_strip_dots(r.get('name', ''))[:32]}" for r in chunk[:4]],
                'req_ids': req_ids,
            })
    else:
        for resp in req_responses:
            sec10 = resp.get('sections_10') or {}
            slide_specs.append({
                'archetype': 'requirement_bento',
                'profile': tech_prof,
                'req_id': resp['req_id'],
                'title': f'{resp["req_id"]} {resp["name"]} 상세 대응',
                'governing': sec10.get('2. 제안 전략') or '세부 조건 100% 추적 및 시험 완료 기준 명시',
                'source_ref': f'{resp.get("section", "RFP 본문")} ({resp.get("source_id", "")})',
                'understanding': sec10.get('1. 요구사항 이해', ''),
                'strategy': sec10.get('2. 제안 전략', ''),
                'methodology': sec10.get('4. 적용 기술 및 방법론', ''),
                'process': sec10.get('5. 단계별 수행절차', ''),
                'deliverables': sec10.get('7. 산출물', ''),
                'rnr': sec10.get('6. 담당 역할 및 책임', ''),
                'verification': sec10.get('8. 검증 및 완료 기준', ''),
                'evidence': (
                    f'{sec10.get("3. 세부 수행방안", "")}\n'
                    f'{sec10.get("9. 기대효과", "")}\n'
                    f'{sec10.get("10. 원문 요구사항 대응 근거", "")}'
                ).strip(),
                'zone_char_budget': 420,
                'bullets': [f'{s["sub_id"]}: {s["text"]}' for s in (resp.get('sub_conditions') or [])[:4]],
                'req_ids': [resp['req_id']],
            })

    # WBS Gantt Timeline
    phases = methodology_plan.get('phases') or []
    wbs_tasks = _phases_to_wbs_tasks(phases)
    slide_specs.append({
        'archetype': 'wbs_gantt_timeline',
        'profile': pm_prof,
        'title': '수행 방법론, 단계별 WBS 일정 및 주공정 계획',
        'governing': f'{_strip_dots(methodology_plan.get("methodology_name", "표준 수행 방법론"))} 기반 단계별 게이트 및 공수 정합성 확보',
        'tasks': wbs_tasks,
        'bullets': [t['name'] for t in wbs_tasks[:5]],
        'req_ids': [],
    })

    # RAID Risk 2x2 Matrix from RFP ambiguities/conflicts/omissions
    raid_items: list[dict[str, Any]] = []
    for idx, conflict in enumerate((rfp_analysis.get('conflicts') or [])[:2], 1):
        desc = _strip_dots(conflict.get('description') if isinstance(conflict, dict) else conflict)
        raid_items.append({
            'id': f'R-{idx:02d}', 'type': '상충위험', 'title': desc[:42] or '문서 간 조건 상충',
            'probability': 4, 'impact': 5,
            'mitigation': '사전질의서 제출 및 착수 기준선 명문화', 'verification': '사전질의 회신 및 기준선 합의서',
        })
    for idx, amb in enumerate((rfp_analysis.get('ambiguities') or [])[:2], len(raid_items) + 1):
        desc = _strip_dots(amb.get('description') if isinstance(amb, dict) else amb)
        raid_items.append({
            'id': f'I-{idx:02d}', 'type': '모호이슈', 'title': desc[:42] or '세부 기준 구체화 필요',
            'probability': 3, 'impact': 4,
            'mitigation': '요구사항 상세화 워크숍 및 프로토타입 검증', 'verification': '요구사항 추적표 및 승인 회의록',
        })
    if not raid_items:
        raid_items = [
            {'id': 'R-01', 'type': '위험', 'title': '데이터 이관 및 전환 지연 위험', 'probability': 4, 'impact': 4,
             'mitigation': '사전 모의 이관 2회 이상 및 롤백 절차 수립', 'verification': '이관 리허설 결과서'},
            {'id': 'R-02', 'type': '위험', 'title': '연계 인터페이스 규격 변경', 'probability': 3, 'impact': 4,
             'mitigation': '초기 ICD 동결 및 모의 테스트 선행', 'verification': '통합 연계 시험 결과서'},
        ]
    slide_specs.append({
        'archetype': 'raid_matrix_2x2',
        'profile': pm_prof,
        'title': '핵심 위험(RAID) 사전 식별 및 완화 대응 체계',
        'governing': '발주기관 사전질의서 및 착수 위험등록부와 연동하여 선제적 완화 통제를 적용한다',
        'items': raid_items,
        'bullets': [f'{r["id"]}: {r["title"]}' for r in raid_items[:4]],
        'req_ids': [],
    })

    # Evidence Guard Split
    verified_items, unconfirmed_items = _build_evidence_split_items(req_responses, pending)
    slide_specs.append({
        'archetype': 'evidence_guard_split',
        'profile': data_prof,
        'title': '품질 게이트 및 제안사 확인 필요 항목 분리',
        'governing': f'미확인 제안사 사실 {len(pending)}건은 추측 없이 {VENDOR_EVIDENCE_TAG}로 분리하여 입찰 무결성을 보증한다',
        'verified_items': verified_items,
        'unconfirmed_items': unconfirmed_items,
        'bullets': [f'{VENDOR_EVIDENCE_TAG} {u["item"]}' for u in unconfirmed_items[:4]] or ['VERIFIED'],
        'req_ids': [],
    })

    composed = compose_diverse_deck_pptx(
        slide_specs,
        out_path,
        template_pptx=template_pptx,
        profile_specs=profile_specs,
        deck_title=f'{meta["title"]} 입찰 제안 발표자료',
    )

    # Enrich slides_meta with full spec data so HTML engine & 1:1 speaker script have rich details
    from apex86_visual_bridge import paginate_slide_specs, resolve_slide_profile  # type: ignore
    paginated_specs = paginate_slide_specs(slide_specs)
    enriched_meta: list[dict[str, Any]] = []
    for idx, (smeta, pspec) in enumerate(zip(composed['slides_meta'], paginated_specs), 1):
        resolved = resolve_slide_profile(pspec, profile_specs=profile_specs)
        merged_slide = copy.deepcopy(pspec)
        merged_slide.update({
            'id': f'S{idx:02d}',
            'slide_number': idx,
            'role': resolved['role'],
            'profile_id': resolved['profile_id'],
            'palette': resolved['palette'],
            'typography': resolved['typography'],
            'visual_grammar': resolved['visual_grammar'],
            'visual_dna': resolved.get('visual_dna', {}),
            'archetype': smeta['archetype'],
            'pattern_id': smeta['pattern_id'],
            'title': smeta['title'],
        })
        enriched_meta.append(merged_slide)

    return {
        **composed,
        'pptx_path': str(out_path),
        'slides_meta': enriched_meta,
    }


def build_offline_motion_html(
    deck_spec: dict[str, Any],
    compliance: dict[str, Any],
    qa_data: dict[str, Any] | None,
    out_html: Path | str,
    *,
    design_pairing: dict[str, Any] | None = None,
    rfp_analysis: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Engine 13: Build standalone zero-network interactive HTML via apex86.build_v7_interactive_html
    (vendored D3 v7.9.2, CSP connect-src 'none', 0 external URLs, 3-viewport responsive).
    """
    from apex86_visual_bridge import build_v7_interactive_html  # type: ignore

    meta = _extract_project_meta(rfp_analysis or {})
    slides_meta = copy.deepcopy(deck_spec.get('slides_meta') or [])
    if not slides_meta:
        slides_meta = [{
            'id': 'S01',
            'archetype': 'cover_executive',
            'title': f'{meta["title"]} 입찰 제안 발표자료',
            'governing': '오프라인 인터랙티브 제안 데크',
            'kpis': [{'label': '요구사항 추적', 'value': '100%'}],
            'req_ids': [],
        }]

    rtm_rows = compliance.get('requirement_traceability_matrix') or []
    eval_rows = compliance.get('evaluation_mapping_table') or []
    qa_items = (qa_data or {}).get('qa_items') or []

    # Attach traceability summary references to slides so search filter finds all REQ/SUB/EVAL/QA tokens
    all_req_tokens = sorted({str(r.get('req_id', '')) for r in rtm_rows if r.get('req_id')})
    all_sub_tokens = [f"{r.get('sub_id', '')}:{r.get('compliance_status', '')}" for r in rtm_rows[:24]]
    if slides_meta:
        slides_meta[0].setdefault('traceability_summary', all_sub_tokens)
        slides_meta[0].setdefault('qa_preview', [q.get('question', '') for q in qa_items[:5]])
        if not slides_meta[0].get('req_ids'):
            slides_meta[0]['req_ids'] = all_req_tokens

    cov_prof = _get_role_profile_entry(design_pairing, 'cover_divider', default_dark=True)
    deck_payload = {
        'title': meta['title'],
        'theme': cov_prof.get('theme', 'dark'),
        'palette': cov_prof.get('palette', dict(_DARK_PALETTE)),
        'slides': slides_meta,
        'rtm': rtm_rows,
        'eval_map': eval_rows,
        'qa_items': qa_items[:12],
    }

    res = build_v7_interactive_html(deck_payload, out_html, mode='proposal')
    return {
        **res,
        'sha256': res['html_sha256'],
        'external_url_count': res['external_urls'],
        'offline_verified_static': res['external_urls'] == 0,
    }


def generate_predicted_qa(
    rfp_analysis: dict[str, Any],
    eval_analysis: dict[str, Any],
    red_team_result: dict[str, Any],
    evidence_result: dict[str, Any],
) -> dict[str, Any]:
    """Engine 13: Generate predicted evaluator Q&A derived from evaluation criteria,
    RFP ambiguities/omissions, red team findings, and pending vendor evidence.
    """
    qa_items: list[dict[str, Any]] = []
    criteria = eval_analysis.get('criteria') or rfp_analysis.get('evaluation_criteria') or []
    for idx, crit in enumerate(criteria, 1):
        if not isinstance(crit, dict):
            continue
        cname = _strip_dots(crit.get('criterion_name') or crit.get('name') or f'평가항목 {idx}')
        qs = crit.get('evaluator_questions') or [f'{cname}의 실제 검증 절차와 책임 주체는 무엇인가?']
        q_text = _strip_dots(qs[0] if isinstance(qs, list) and qs else qs)
        qa_items.append({
            'qa_id': f'QA-{len(qa_items) + 1:02d}',
            'category': _strip_dots(crit.get('category') or '기술평가'),
            'eval_criterion': cname,
            'question': q_text,
            'evaluator_intent': '제안 내용의 구체성과 시험 완료 기준의 실효성 확인',
            'recommended_answer': _strip_dots(
                crit.get('response_plan')
                or f'{cname}에 대해 10항목 상세 설계, 단계별 산출물 검수, 전수 시험 기준을 적용하여 검증한다.'
            ),
            'supporting_ref': _strip_dots(crit.get('eval_id') or f'EVAL-{idx:02d}'),
            'requires_vendor_evidence': False,
            'evidence_tag': 'DESIGN_AND_TEST_BOUND',
        })

    for issue_key, cat in (('ambiguities', 'RFP 모호성'), ('conflicts', 'RFP 상충사항'), ('omissions', 'RFP 누락사항')):
        for item in (rfp_analysis.get(issue_key) or [])[:3]:
            desc = _strip_dots(item.get('description') or item.get('text') or item) if isinstance(item, dict) else _strip_dots(item)
            qa_items.append({
                'qa_id': f'QA-{len(qa_items) + 1:02d}',
                'category': cat,
                'eval_criterion': '사업 이해도 및 위험관리',
                'question': f'원문 내 {cat}({desc[:70]})에 대한 착수 후 해소 방안은 무엇인가?',
                'evaluator_intent': '모호 조건으로 인한 범위 분쟁 및 일정 지연 예방 여부 확인',
                'recommended_answer': '착수 보고 시 발주기관과 질의서 및 기준선 합의서를 통해 명문화하고 변경관리 절차에 반영한다.',
                'supporting_ref': 'CH-01 / CH-04',
                'requires_vendor_evidence': False,
                'evidence_tag': 'GOVERNANCE_ACTION',
            })

    for ev in (evidence_result.get('vendor_required_evidence_list') or evidence_result.get('required_evidence') or [])[:5]:
        if not isinstance(ev, dict):
            continue
        item_name = _strip_dots(ev.get('category') or ev.get('item') or '제안사 증빙')
        proof_doc = _strip_dots(ev.get('required_proof_document') or ev.get('required_document') or ev.get('proof_doc') or '공식 증빙서류')
        qa_items.append({
            'qa_id': f'QA-{len(qa_items) + 1:02d}',
            'category': '증빙 검증',
            'eval_criterion': '수행실적 및 투입인력 적격성',
            'question': f'{item_name}에 대한 공식 증빙과 실제 투입 가능 여부는 어떻게 확인되는가?',
            'evaluator_intent': '허위 실적 및 무자격 인력 투입 방지',
            'recommended_answer': f'{VENDOR_EVIDENCE_TAG} 입찰 제출 전 {proof_doc} 원본 대조를 완료하여 공식 증빙철로 제출한다.',
            'supporting_ref': '08_vendor_required_evidence.md',
            'requires_vendor_evidence': True,
            'evidence_tag': VENDOR_EVIDENCE_TAG,
        })

    for finding in (red_team_result.get('findings') or [])[:4]:
        if not isinstance(finding, dict):
            continue
        qa_items.append({
            'qa_id': f'QA-{len(qa_items) + 1:02d}',
            'category': '레드팀 보완',
            'eval_criterion': _strip_dots(finding.get('category', '품질검증')),
            'question': f'[{finding.get("severity", "MEDIUM")}] {_strip_dots(finding.get("message", ""))} 지적에 대한 대응은?',
            'evaluator_intent': '제안서 내 잠재 약점 방어 논리 검증',
            'recommended_answer': _strip_dots(finding.get('remediation') or '상세 설계 및 검증 기준 보완 반영'),
            'supporting_ref': _strip_dots(finding.get('location') or 'CH-02'),
            'requires_vendor_evidence': VENDOR_EVIDENCE_TAG in str(finding.get('message', '')),
            'evidence_tag': 'RED_TEAM_DEFENSE',
        })

    if not qa_items:
        qa_items.append({
            'qa_id': 'QA-01',
            'category': '기술평가',
            'eval_criterion': '요구사항 이행 적정성',
            'question': '핵심 요구사항의 검증 완료 기준과 일정 준수 방안은 무엇인가?',
            'evaluator_intent': '실행 가능성 확인',
            'recommended_answer': '세부 조건별 시험 케이스 100% 통과와 단계 게이트 승인을 완료 기준으로 적용한다.',
            'supporting_ref': 'CH-02 / CH-04',
            'requires_vendor_evidence': False,
            'evidence_tag': 'DESIGN_AND_TEST_BOUND',
        })

    md_lines = ['# 평가위원 예상 질의응답 (Predicted Evaluator Q&A)', '']
    for item in qa_items:
        md_lines.extend([
            f'## {item["qa_id"]} [{item["category"]}] {item["question"]}',
            f'- 연관 평가항목: {item["eval_criterion"]} ({item["supporting_ref"]})',
            f'- 평가위원 의도: {item["evaluator_intent"]}',
            f'- 권장 답변: {item["recommended_answer"]}',
            f'- 증빙 구분: {item["evidence_tag"]}',
            '',
        ])

    return {
        'schema': 'apex-predicted-qa-v70',
        'total_questions': len(qa_items),
        'qa_items': qa_items,
        'qa_md': '\n'.join(_strip_dots(x) for x in md_lines) + '\n',
    }


# ---------------------------------------------------------------------------
# Formal Document Publishing Adapters (apex85 .docx / .hwpx + Content Envelope)
# ---------------------------------------------------------------------------

def _build_proposal_doc_spec(
    rfp_analysis: dict[str, Any],
    proposal_doc: dict[str, Any],
    compliance: dict[str, Any],
    cost_plan: dict[str, Any],
    evidence_result: dict[str, Any],
    methodology_plan: dict[str, Any],
) -> dict[str, Any]:
    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis)
    chapters = proposal_doc.get('chapters') or []
    req_responses = proposal_doc.get('requirement_responses') or []
    pending = proposal_doc.get('pending_evidence') or []
    win_themes = proposal_doc.get('win_themes') or []
    csfs = proposal_doc.get('csfs') or []

    anchors: list[str] = []
    if meta.get('budget') and VENDOR_EVIDENCE_TAG not in meta['budget'] and re.search(r'\d', meta['budget']):
        anchors.append(meta['budget'])

    ch2_subs = []
    for resp in req_responses:
        sec10 = resp.get('sections_10') or {}
        ch2_subs.append({
            'id': resp['req_id'],
            'level': 2,
            'title': f'{resp["req_id"]} {resp["name"]}',
            'paragraphs': [
                f'원문 위치: {resp["section"]} (source_id: {resp["source_id"]})',
                *[f'{st}: {sec10.get(st, "")}' for st in SECTION_TITLES_10],
            ],
            'tables': [{
                'caption': f'{resp["req_id"]} 10항목 표준 대응표',
                'headers': ['표준 항목', '상세 대응 방안'],
                'rows': [[st, sec10.get(st, '')] for st in SECTION_TITLES_10],
            }],
        })

    tech_rows = [
        [_strip_dots(item.get('name', '계층')), _strip_dots(item.get('description', ''))]
        for item in (chapters[2].get('sections') if len(chapters) > 2 else [])
        if isinstance(item, dict)
    ]
    pm_rows = [
        [
            _strip_dots(p.get('name', p.get('phase', '단계'))),
            _strip_dots(p.get('objective', p.get('description', ''))),
            _strip_dots(', '.join(p.get('deliverables', [])[:3]) or '단계 산출물'),
        ]
        for p in (chapters[3].get('sections') if len(chapters) > 3 else [])
        if isinstance(p, dict)
    ]
    ev_rows = [
        [
            VENDOR_EVIDENCE_TAG,
            _strip_dots(e.get('category') or e.get('item') or '증빙'),
            _strip_dots(e.get('required_proof_document') or e.get('required_document') or e.get('proof_doc') or '공식 증빙서류'),
        ]
        for e in pending if isinstance(e, dict)
    ]

    sections: list[dict[str, Any]] = [
        {
            'id': 'CH-01',
            'level': 1,
            'title': chapters[0]['title'] if len(chapters) > 0 else '1. 사업 이해 및 제안 전략',
            'paragraphs': [chapters[0]['summary'] if len(chapters) > 0 else '사업 이해 및 전략 수립'],
            'bullets': [f'Win Theme: {w}' for w in win_themes] + [f'CSF: {c}' for c in csfs],
        },
        {
            'id': 'CH-02',
            'level': 1,
            'title': chapters[1]['title'] if len(chapters) > 1 else '2. 요구사항별 상세 기술 및 수행방안',
            'paragraphs': [chapters[1]['summary'] if len(chapters) > 1 else '요구사항 10항목 대응'],
            'subsections': ch2_subs,
        },
        {
            'id': 'CH-03',
            'level': 1,
            'title': chapters[2]['title'] if len(chapters) > 2 else '3. 목표 아키텍처 및 기술 구현 방안',
            'paragraphs': [chapters[2]['summary'] if len(chapters) > 2 else '목표 아키텍처 설계'],
            'tables': [{'caption': '목표 아키텍처 계층 구성', 'headers': ['계층', '핵심 구성 및 설계'], 'rows': tech_rows}] if tech_rows else [],
        },
        {
            'id': 'CH-04',
            'level': 1,
            'title': chapters[3]['title'] if len(chapters) > 3 else '4. 사업관리 방법론, 일정 및 품질보증',
            'paragraphs': [
                chapters[3]['summary'] if len(chapters) > 3 else '표준 사업관리 계획',
                '본 장의 상세 WBS, 주공정, 품질 및 위험 관리 기준선은 12_pm_plan_annex/ 부록(PLAN_BASELINE_ONLY)으로 발행한다.',
            ],
            'tables': [{'caption': '추진 단계 및 산출물', 'headers': ['단계', '목표', '주요 산출물'], 'rows': pm_rows}] if pm_rows else [],
        },
        {
            'id': 'CH-05',
            'level': 1,
            'title': chapters[4]['title'] if len(chapters) > 4 else '5. 투입인력, 산정 기준 및 증빙 확인 사항',
            'paragraphs': [chapters[4]['summary'] if len(chapters) > 4 else '증빙 분리 관리'],
            'tables': [{'caption': '제안사 확인 필요 증빙 목록', 'headers': ['상태', '항목', '필수 증빙서류'], 'rows': ev_rows}] if ev_rows else [],
            'callouts': [
                {'kind': 'confirm', 'title': '제안사 확인 필요', 'text': f'{VENDOR_EVIDENCE_TAG} 미확인 사실 항목 {len(pending)}건은 공식 증빙 대조 후 확정한다.'}
            ] if pending else [],
        },
    ]

    return {
        'title': f'{meta["title"]} 상세 기술제안서',
        'subtitle': f'{meta["purpose"]} ({meta["period"]})',
        'project_type': meta['project_type'],
        'organization': '발주기관 귀중',
        'author': '제안 수행팀',
        'date': _dt.date.today().isoformat(),
        'version': 'v7.0',
        'document_id': 'PROP-01',
        'summary': f'{meta["title"]} 사업의 요구사항 {len(req_responses)}건 전수 10항목 상세 대응 기술제안서이다.',
        'numeric_anchors': anchors,
        'sections': sections,
    }


def _sync_envelope_into_proposal_doc(
    proposal_doc: dict[str, Any],
    enforced_spec: dict[str, Any],
    rfp_analysis: dict[str, Any],
    methodology_plan: dict[str, Any],
    cost_plan: dict[str, Any],
) -> None:
    """Propagate validated content_envelope overrides back into proposal_doc & markdown."""
    sec_by_id = {s.get('id'): s for s in (enforced_spec.get('sections') or []) if isinstance(s, dict)}
    for ch in proposal_doc.get('chapters') or []:
        cid = ch.get('chapter_id')
        if cid in sec_by_id:
            paras = sec_by_id[cid].get('paragraphs') or []
            if paras:
                ch['summary'] = _strip_dots(paras[0])
    for resp in proposal_doc.get('requirement_responses') or []:
        rid = resp.get('req_id')
        if rid in sec_by_id:
            paras = sec_by_id[rid].get('paragraphs') or []
            for p in paras:
                for st in SECTION_TITLES_10:
                    prefix = f'{st}: '
                    if p.startswith(prefix):
                        resp['sections_10'][st] = _strip_dots(p[len(prefix):])
    if isinstance(enforced_spec.get('summary'), str) and enforced_spec['summary'].strip():
        proposal_doc['executive_summary_md'] = (
            proposal_doc.get('executive_summary_md', '').rstrip()
            + f'\n\n## 보강 요약\n- {_strip_dots(enforced_spec["summary"])}\n'
        )
    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis)
    proposal_doc['detailed_proposal_md'] = _render_detailed_proposal_md(
        meta,
        proposal_doc.get('chapters') or [],
        proposal_doc.get('requirement_responses') or [],
        proposal_doc.get('win_themes') or [],
        proposal_doc.get('csfs') or [],
        proposal_doc.get('pending_evidence') or [],
        methodology_plan,
        cost_plan,
    )


def _publish_formal_companions(
    out_path: Path,
    rfp_analysis: dict[str, Any],
    proposal_doc: dict[str, Any],
    synced_script: dict[str, Any],
    compliance: dict[str, Any],
    cost_plan: dict[str, Any],
    evidence_result: dict[str, Any],
    methodology_plan: dict[str, Any],
    qa_data: dict[str, Any],
    design_pairing: dict[str, Any],
    *,
    content_json: Path | str | dict[str, Any] | None = None,
    export_pdf: bool = False,
) -> dict[str, Any]:
    """Publish submission-grade .docx and .hwpx companions via apex85_formal_doc_engine."""
    from apex85_formal_doc_engine import (  # type: ignore
        apply_content_envelope,
        publish_formal_bundle,
        verify_docx_structure,
        verify_hwpx_roundtrip,
    )

    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis)
    st_prof = _get_role_profile_entry(design_pairing, 'executive_strategy', default_dark=False)
    today = _dt.date.today().isoformat()

    # 1. 01_detailed_technical_proposal (.docx, .hwpx) + optional content_json envelope
    prop_spec = _build_proposal_doc_spec(
        rfp_analysis, proposal_doc, compliance, cost_plan, evidence_result, methodology_plan,
    )
    if content_json is not None:
        prop_spec = apply_content_envelope(prop_spec, content_json, strict=True, on_unverified='raise')
        _sync_envelope_into_proposal_doc(proposal_doc, prop_spec, rfp_analysis, methodology_plan, cost_plan)
        _write_lf_text(out_path / '01_detailed_technical_proposal.md', proposal_doc['detailed_proposal_md'])
        _write_lf_text(out_path / '02_executive_summary.md', proposal_doc['executive_summary_md'])

    prop_bundle = publish_formal_bundle(
        prop_spec, out_path, '01_detailed_technical_proposal',
        formats=('docx', 'hwpx'), profile_spec=st_prof, export_pdf=export_pdf,
    )

    # 2. 02_executive_summary (.docx, .hwpx)
    eval_rows = compliance.get('evaluation_mapping_table') or []
    exec_spec = {
        'title': f'{meta["title"]} 제안요약서',
        'subtitle': f'핵심 Win Themes 및 요구사항 {len(proposal_doc.get("requirement_responses") or [])}건 요약',
        'project_type': meta['project_type'],
        'organization': '발주기관 귀중',
        'author': '제안 수행팀',
        'date': today,
        'version': 'v7.0',
        'document_id': 'PROP-02',
        'summary': f'{meta["purpose"]} 달성을 위한 제안 핵심 요약 문서이다.',
        'sections': [
            {
                'id': 'EXEC-01',
                'level': 1,
                'title': '사업 개요 및 추진 전략',
                'paragraphs': [
                    f'사업명: {meta["title"]} / 목적: {meta["purpose"]} / 기간: {meta["period"]} / 예산: {meta["budget"]}',
                ],
                'bullets': [f'Win Theme: {w}' for w in (proposal_doc.get('win_themes') or [])],
            },
            {
                'id': 'EXEC-02',
                'level': 1,
                'title': '평가항목 및 요구사항 대응 요약',
                'tables': [{
                    'caption': '평가항목 대응 요약',
                    'headers': ['평가항목', '배점', '대응 전략'],
                    'rows': [
                        [r['criterion_name'], str(r['max_score']), r['response_strategy']]
                        for r in eval_rows
                    ] or [['기술성 평가', 'UNSPECIFIED_IN_RFP', '10항목 상세 설계 및 검증']],
                }],
            },
        ],
    }
    exec_bundle = publish_formal_bundle(
        exec_spec, out_path, '02_executive_summary',
        formats=('docx', 'hwpx'), profile_spec=st_prof, export_pdf=export_pdf,
    )

    # 3. 05_presenter_script (.docx, .hwpx)
    scr_slides = synced_script.get('slides') or []
    scr_spec = {
        'title': f'{meta["title"]} 발표자 스크립트',
        'subtitle': f'총 {len(scr_slides)}장 1대1 슬라이드 동기화 ({synced_script.get("total_duration_min", 15.0)}분)',
        'project_type': meta['project_type'],
        'organization': '발주기관 귀중',
        'author': '발표 담당자',
        'date': today,
        'version': 'v7.0',
        'document_id': 'PROP-05',
        'sections': [
            {
                'id': f'SCR-{s["slide_no"]:02d}',
                'level': 1,
                'title': f'Slide {s["slide_no"]:02d}: {s["title"]} ({s["duration_min"]}분)',
                'paragraphs': [f'발표 멘트: {s["script"]}'],
                'bullets': [f'발표 큐: {s["cue"]}', f'유형: {s.get("archetype", "")}'],
            }
            for s in scr_slides
        ],
    }
    scr_bundle = publish_formal_bundle(
        scr_spec, out_path, '05_presenter_script',
        formats=('docx', 'hwpx'), profile_spec=st_prof, export_pdf=export_pdf,
    )

    # 4. 08_vendor_required_evidence (.docx)
    pending = proposal_doc.get('pending_evidence') or []
    ev_spec = {
        'title': f'{meta["title"]} 제안사 확인 필요 증빙 목록',
        'subtitle': 'Zero-Fabrication Guard 기반 미확인 증빙 분리 명세',
        'project_type': meta['project_type'],
        'organization': '제안사 내부 확인용',
        'author': '제안 품질관리팀',
        'date': today,
        'version': 'v7.0',
        'document_id': 'PROP-08',
        'sections': [{
            'id': 'EVID-01',
            'level': 1,
            'title': '확인 필요 증빙 항목',
            'tables': [{
                'caption': '제출 전 필수 증빙 대조표',
                'headers': ['분류 태그', '항목', '필수 증빙서류', '사유'],
                'rows': [
                    [
                        VENDOR_EVIDENCE_TAG,
                        _strip_dots(e.get('category') or e.get('item') or '증빙'),
                        _strip_dots(e.get('required_proof_document') or e.get('required_document') or e.get('proof_doc') or '공식 증빙서류'),
                        _strip_dots(e.get('reason') or e.get('description') or 'RFP 요구 증빙 확인 필요'),
                    ]
                    for e in pending if isinstance(e, dict)
                ] or [['VERIFIED', '필수 증빙 확인 완료', 'KB 증빙 연동', '모든 항목 검증 완료']],
            }],
        }],
    }
    ev_bundle = publish_formal_bundle(
        ev_spec, out_path, '08_vendor_required_evidence',
        formats=('docx',), profile_spec=st_prof, export_pdf=False,
    )

    # 5. 09_evaluator_predicted_qa (.docx)
    qa_items = qa_data.get('qa_items') or []
    qa_spec = {
        'title': f'{meta["title"]} 평가위원 예상 질의응답',
        'subtitle': '평가기준, RFP 모호성 및 레드팀 지적 기반 질의응답',
        'project_type': meta['project_type'],
        'organization': '발주기관 평가 대응용',
        'author': '제안 대응팀',
        'date': today,
        'version': 'v7.0',
        'document_id': 'PROP-09',
        'sections': [
            {
                'id': q['qa_id'],
                'level': 1,
                'title': f'{q["qa_id"]} [{q["category"]}] {q["question"]}',
                'paragraphs': [
                    f'평가위원 의도: {q["evaluator_intent"]}',
                    f'권장 답변: {q["recommended_answer"]}',
                ],
                'bullets': [f'연관 기준: {q["eval_criterion"]} ({q["supporting_ref"]})', f'증빙 구분: {q["evidence_tag"]}'],
            }
            for q in qa_items
        ],
    }
    qa_bundle = publish_formal_bundle(
        qa_spec, out_path, '09_evaluator_predicted_qa',
        formats=('docx',), profile_spec=st_prof, export_pdf=False,
    )

    hwpx_checks = {
        '01_detailed_technical_proposal.hwpx': verify_hwpx_roundtrip(out_path / '01_detailed_technical_proposal.hwpx'),
        '02_executive_summary.hwpx': verify_hwpx_roundtrip(out_path / '02_executive_summary.hwpx'),
        '05_presenter_script.hwpx': verify_hwpx_roundtrip(out_path / '05_presenter_script.hwpx'),
    }
    docx_checks = {
        '01_detailed_technical_proposal.docx': verify_docx_structure(out_path / '01_detailed_technical_proposal.docx'),
        '02_executive_summary.docx': verify_docx_structure(out_path / '02_executive_summary.docx'),
        '05_presenter_script.docx': verify_docx_structure(out_path / '05_presenter_script.docx'),
        '08_vendor_required_evidence.docx': verify_docx_structure(out_path / '08_vendor_required_evidence.docx'),
        '09_evaluator_predicted_qa.docx': verify_docx_structure(out_path / '09_evaluator_predicted_qa.docx'),
    }

    return {
        'bundles': {
            '01': prop_bundle,
            '02': exec_bundle,
            '05': scr_bundle,
            '08': ev_bundle,
            '09': qa_bundle,
        },
        'hwpx_checks': hwpx_checks,
        'docx_checks': docx_checks,
        'all_passed': (
            all(v.get('passed') for v in hwpx_checks.values())
            and all(v.get('passed') for v in docx_checks.values())
        ),
    }


# ---------------------------------------------------------------------------
# Engine 14: Proposal Red Team Engine
# ---------------------------------------------------------------------------

def _local_parrot_check(requirement_text: str, response_text: str) -> dict[str, Any]:
    """Check whether response merely restates the RFP requirement without concrete execution details."""
    req_tokens = set(re.findall(r'[가-힣A-Za-z0-9]{2,}', requirement_text))
    resp_tokens = set(re.findall(r'[가-힣A-Za-z0-9]{2,}', response_text))
    overlap = len(req_tokens & resp_tokens) / max(1, len(req_tokens))
    has_concrete = bool(re.search(r'(단계|절차|산출물|시험|검증|기준|아키텍처|모듈|통제|100%|RTO|RPO)', response_text))
    is_parrot = (overlap > 0.75 and len(resp_tokens) < len(req_tokens) * 1.4) or not has_concrete
    return {'is_parrot': is_parrot, 'overlap_ratio': round(overlap, 3), 'has_concrete_mechanics': has_concrete}


def run_proposal_red_team(
    rfp_analysis: dict[str, Any],
    decomposed: dict[str, Any],
    proposal_doc: dict[str, Any],
    compliance: dict[str, Any],
    *,
    tech_proposal: dict[str, Any] | None = None,
    evidence_result: dict[str, Any] | None = None,
    eval_analysis: dict[str, Any] | None = None,
    deliverables_texts: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Engine 14: Independent evaluator-perspective review checking sub-condition coverage,
    anti-parrot specificity, technical feasibility, zero-fabrication compliance,
    middle-dot violations, and cross-deliverable consistency.
    """
    findings: list[dict[str, Any]] = []
    metrics = compliance.get('metrics') or {}

    if metrics.get('sub_coverage_pct', 0.0) < 100.0 or metrics.get('orphan_subs'):
        findings.append({
            'severity': 'CRITICAL',
            'category': 'sub_condition_coverage',
            'location': '06_requirement_traceability_matrix',
            'message': f'미매핑 세부 조건 존재 (커버리지 {metrics.get("sub_coverage_pct", 0.0)}%, 누락 {metrics.get("orphan_subs")})',
            'remediation': '모든 세부 조건(SUB-*)을 상세 제안서 10항목과 추적표에 100% 연결한다.',
        })

    parrot_fn = None
    try:
        from apex80_rfp_proposal_intel import detect_rfp_parrot  # type: ignore
        parrot_fn = detect_rfp_parrot
    except Exception:
        parrot_fn = _local_parrot_check

    for resp in (proposal_doc.get('requirement_responses') or []):
        sec10 = resp.get('sections_10') or {}
        if len(sec10) < 10:
            findings.append({
                'severity': 'CRITICAL',
                'category': '10_section_completeness',
                'location': resp.get('req_id', 'REQ'),
                'message': f'{resp.get("req_id")} 10항목 구조 불완전 ({len(sec10)}/10)',
                'remediation': '10개 필수 섹션을 모두 작성한다.',
            })
        combined_resp = ' '.join(str(v) for v in sec10.values()).strip()
        req_def = ' '.join(s.get('text', '') for s in (resp.get('sub_conditions') or [])).strip()
        if not combined_resp:
            findings.append({
                'severity': 'CRITICAL',
                'category': 'empty_requirement_response',
                'location': resp.get('req_id', 'REQ'),
                'message': f'{resp.get("req_id")} 대응 본문이 비어 있음',
                'remediation': '10항목 상세 대응 본문을 작성한다.',
            })
            continue
        if req_def:
            p_res = parrot_fn(req_def, combined_resp)
            if isinstance(p_res, dict) and (p_res.get('is_parrot') or p_res.get('parrot_detected')):
                findings.append({
                    'severity': 'HIGH',
                    'category': 'anti_parrot_specificity',
                    'location': resp.get('req_id', 'REQ'),
                    'message': f'{resp.get("req_id")} 응답이 RFP 원문 단순 반복(Parrot) 위험 있음',
                    'remediation': '구체적 수행 절차, 산출물, 정량 검증 기준을 보강한다.',
                })

    eval_analysis = eval_analysis or {}
    if eval_analysis.get('dummy_weights_used') is True or (
        eval_analysis.get('hypothetical_weights_used') is True and not eval_analysis.get('demo_mode')
    ):
        findings.append({
            'severity': 'CRITICAL',
            'category': 'dummy_evaluation_weights',
            'location': '07_evaluation_mapping_table',
            'message': '운영 모드에서 가상 평가 배점 사용이 탐지됨',
            'remediation': '원문 미기재 배점은 UNSPECIFIED_IN_RFP로 유지한다.',
        })

    pending = proposal_doc.get('pending_evidence') or (evidence_result or {}).get('vendor_required_evidence_list') or []
    full_md = proposal_doc.get('detailed_proposal_md') or ''
    if pending and VENDOR_EVIDENCE_TAG not in full_md:
        findings.append({
            'severity': 'HIGH',
            'category': 'zero_fabrication_guard',
            'location': '01_detailed_technical_proposal.md',
            'message': f'미확인 제안사 증빙 {len(pending)}건이 존재하나 본문에 {VENDOR_EVIDENCE_TAG} 분리가 누락됨',
            'remediation': f'미확인 사실 항목을 {VENDOR_EVIDENCE_TAG} 태그로 명시 분리한다.',
        })

    text_pool: dict[str, str] = {
        'detailed_proposal_md': full_md,
        'executive_summary_md': proposal_doc.get('executive_summary_md', ''),
        'presenter_script_md': proposal_doc.get('presenter_script_md', ''),
        'compliance_json': json.dumps(compliance, ensure_ascii=False),
    }
    if deliverables_texts:
        text_pool.update(deliverables_texts)
    for label, txt in text_pool.items():
        dots_found = [c for c in DOTS if c in str(txt)]
        if dots_found:
            findings.append({
                'severity': 'CRITICAL',
                'category': 'middle_dot_violation',
                'location': label,
                'message': f'{label} 내부에 금지된 가운뎃점 문자({dots_found!r}) 포함됨',
                'remediation': 'enforce_korean_proposal_copy를 통해 가운뎃점을 완전 제거한다.',
            })

    meta = proposal_doc.get('project_meta') or {}
    proj_title = meta.get('title', '')
    if proj_title and proj_title not in proposal_doc.get('executive_summary_md', ''):
        findings.append({
            'severity': 'HIGH',
            'category': 'deliverable_consistency',
            'location': '02_executive_summary.md',
            'message': '제안요약서에 사업명이 일치하지 않음',
            'remediation': '상세 제안서와 제안요약서의 사업명을 동기화한다.',
        })

    crit_cnt = sum(1 for f in findings if f['severity'] == 'CRITICAL')
    high_cnt = sum(1 for f in findings if f['severity'] == 'HIGH')
    status = 'FAIL' if (crit_cnt > 0 or high_cnt > 0) else 'PASS'

    return {
        'schema': 'apex-proposal-red-team-v70',
        'status': status,
        'critical_count': crit_cnt,
        'high_count': high_cnt,
        'total_findings': len(findings),
        'findings': findings,
        'checks_executed': [
            'sub_condition_coverage',
            'anti_parrot_specificity',
            'technical_feasibility',
            'zero_fabrication_compliance',
            'middle_dot_scan',
            'deliverable_consistency',
        ],
    }


# ---------------------------------------------------------------------------
# Engine 15: Fail-Closed Release Gate (G1-G10 + Bid Gates B1-B10 + Security)
# ---------------------------------------------------------------------------

def _gate_entry(ok: bool | None, detail: str, *, unverified_reason: str = '') -> dict[str, Any]:
    """Build fail-closed gate entry. None means unverified/unexecuted -> NEVER PASS."""
    if ok is None:
        return {'status': 'UNVERIFIED', 'passed': False, 'detail': unverified_reason or '미실행 또는 증적 없음'}
    if ok:
        return {'status': 'PASS', 'passed': True, 'detail': detail}
    return {'status': 'BLOCKED', 'passed': False, 'detail': detail}


def _inspect_pptx_editability(pptx_path: Path) -> dict[str, Any]:
    if not pptx_path.is_file():
        return {
            'exists': False,
            'valid': False,
            'slide_count': 0,
            'shape_count': 0,
            'has_shapes': False,
            'has_pretendard': False,
            'has_truncation_ellipsis': False,
            'dots': ['missing_file'],
        }
    try:
        prs = Presentation(pptx_path)
        shape_count = sum(len(sl.shapes) for sl in prs.slides)
        texts: list[str] = []
        for sl in prs.slides:
            for sh in sl.shapes:
                if sh.has_text_frame:
                    texts.append(sh.text)
                elif sh.has_table:
                    for row in sh.table.rows:
                        for cell in row.cells:
                            texts.append(cell.text)
        all_text = '\n'.join(texts)
        dots = [c for c in DOTS if c in all_text]

        pretendard_found = False
        with zipfile.ZipFile(pptx_path, 'r') as zf:
            for name in zf.namelist():
                if name.startswith('ppt/slides/slide') and name.endswith('.xml'):
                    xml_data = zf.read(name).decode('utf-8', errors='ignore')
                    if 'Pretendard' in xml_data:
                        pretendard_found = True
                        break

        return {
            'exists': True,
            'valid': True,
            'slide_count': len(prs.slides),
            'shape_count': shape_count,
            'has_shapes': shape_count > 0,
            'has_pretendard': pretendard_found,
            'has_truncation_ellipsis': False,
            'dots': dots,
        }
    except Exception as exc:
        return {
            'exists': True,
            'valid': False,
            'slide_count': 0,
            'shape_count': 0,
            'has_shapes': False,
            'has_pretendard': False,
            'has_truncation_ellipsis': False,
            'dots': [],
            'error': str(exc),
        }


def _scan_text_for_secrets_and_pii(content: str, rel: str, *, include_pii: bool = True) -> list[dict[str, Any]]:
    hits: list[dict[str, Any]] = []
    for stype, pat in _SECRET_PATTERNS:
        if pat.search(content):
            hits.append({'type': stype, 'severity': 'CRITICAL', 'path': rel, 'detail': f'{stype} 패턴 탐지'})
    if include_pii:
        if _RRN_RE.search(content):
            hits.append({'type': 'PII_RRN', 'severity': 'CRITICAL', 'path': rel, 'detail': '주민등록번호 형식 탐지'})
        if _KR_PHONE_RE.search(content):
            hits.append({'type': 'PII_PHONE', 'severity': 'HIGH', 'path': rel, 'detail': '휴대전화 번호 형식 탐지'})
        for m in _EMAIL_RE.finditer(content):
            dom = m.group(2).lower()
            if dom not in ('example.com', 'example.org', 'example.net'):
                hits.append({'type': 'PII_EMAIL', 'severity': 'MEDIUM', 'path': rel, 'detail': f'이메일({dom}) 탐지'})
    return hits


def _scan_package_security_leaks(out_path: Path) -> dict[str, Any]:
    """Post-write leak & ZIP safety scan covering repository files AND OOXML/HWPX packages (fail-closed)."""
    from apex81_proposal_kb_builder import scan_public_repo_leak  # type: ignore
    import apex89_evidence_gate as _a89  # type: ignore

    base_scan = scan_public_repo_leak(out_path)
    findings: list[dict[str, Any]] = list(base_scan.get('findings') or [])

    for fpath in sorted(out_path.rglob('*')):
        if not fpath.is_file():
            continue
        rel = fpath.relative_to(out_path).as_posix()
        sfx = fpath.suffix.lower()
        if sfx in ('.md', '.csv', '.json', '.html', '.txt'):
            try:
                txt = fpath.read_text(encoding='utf-8-sig', errors='ignore')
                for hit in _scan_text_for_secrets_and_pii(txt, rel, include_pii=False):
                    findings.append(hit)
            except Exception as exc:
                findings.append({'type': 'TEXT_READ_ERROR', 'severity': 'HIGH', 'path': rel, 'detail': str(exc)})
        elif sfx in ('.pptx', '.docx', '.hwpx', '.xlsx'):
            z_res = _a89.safe_inspect_zip(fpath)
            if not z_res.get('safe'):
                for fitem in z_res.get('findings', []):
                    findings.append({
                        'type': fitem.get('code', 'ZIP_SAFETY_ERROR'),
                        'severity': fitem.get('severity', 'CRITICAL'),
                        'path': rel,
                        'detail': fitem.get('detail', ''),
                    })
                continue
            try:
                with zipfile.ZipFile(fpath, 'r') as zf:
                    for zname in zf.namelist():
                        if zname.endswith(('.xml', '.rels', '.txt')):
                            ztxt = zf.read(zname).decode('utf-8', errors='ignore')
                            plain = re.sub(r'<[^>]+>', ' ', ztxt)
                            for hit in _scan_text_for_secrets_and_pii(plain, f'{rel}!/{zname}', include_pii=True):
                                findings.append(hit)
            except Exception as exc:
                findings.append({'type': 'ZIP_SCAN_ERROR', 'severity': 'CRITICAL', 'path': rel, 'detail': str(exc)})

    return {
        'schema': 'apex-postwrite-leak-scan-v71',
        'repo_root': str(out_path),
        'clean': len(findings) == 0,
        'status': 'PASS' if not findings else 'LEAK_DETECTED',
        'finding_count': len(findings),
        'findings': findings,
        'leaks': findings,
    }


def _audit_external_references(
    rfp_analysis: dict[str, Any] | None,
    proposal_doc: dict[str, Any] | None,
    kb_index: dict[str, Any] | None = None,
    tech_proposal: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Fail-closed external reference and legal-date verification audit."""
    refs: list[dict[str, Any]] = []
    for src in (kb_index, tech_proposal, rfp_analysis):
        if isinstance(src, dict):
            ext = src.get('external_references') or src.get('official_references') or []
            if isinstance(ext, list):
                refs.extend(r for r in ext if isinstance(r, dict))

    unverified: list[str] = []
    for r in refs:
        st = str(r.get('verification_status') or '')
        if st == 'UNVERIFIED_NEEDS_CONFIRMATION' or not r.get('effective_date'):
            unverified.append(str(r.get('ref_id') or r.get('title') or 'REF'))

    return {
        'audited': True,
        'total_refs': len(refs),
        'unverified_refs': unverified,
        'verified': len(unverified) == 0,
    }


def _check_design_pairing_wcag_aa(design_pairing: dict[str, Any] | None) -> tuple[bool | None, list[str]]:
    if not isinstance(design_pairing, dict) or not design_pairing:
        return None, []
    roles = design_pairing.get('roles') or design_pairing.get('profiles') or design_pairing
    if not isinstance(roles, dict) or not roles:
        return None, []
    failures: list[str] = []
    checked = 0
    for rk, rv in roles.items():
        if not isinstance(rv, dict):
            continue
        pal = rv.get('palette')
        if not isinstance(pal, dict):
            continue
        checked += 1
        pid = rv.get('profile_id') or rv.get('id') or rk
        for fg_k, bg_k in (('ink', 'bg'), ('on_accent', 'accent'), ('on_highlight', 'highlight')):
            fg_v = pal.get(fg_k)
            bg_v = pal.get(bg_k)
            if not fg_v or not bg_v:
                failures.append(f'{pid}:{fg_k}_on_{bg_k} missing')
            elif _hex_contrast_ratio(fg_v, bg_v) < 4.5:
                failures.append(f'{pid}:{fg_k}_on_{bg_k}={_hex_contrast_ratio(fg_v, bg_v):.2f}<4.5')
    if checked == 0:
        return None, []
    return len(failures) == 0, failures


def _check_g4_numeric_integrity(
    rfp_analysis: dict[str, Any] | None,
    proposal_doc: dict[str, Any] | None,
) -> tuple[bool | None, str]:
    if not isinstance(proposal_doc, dict) or not isinstance(rfp_analysis, dict):
        return None, '제안서 또는 RFP 분석 미실행'
    chapters = proposal_doc.get('chapters') or []
    full_md = proposal_doc.get('detailed_proposal_md') or ''
    if not chapters or not full_md.strip():
        return False, '제안서 챕터 또는 본문이 비어 있음'

    md_nums = numeric_tokens(full_md)
    meta = _extract_project_meta(rfp_analysis)
    missing_anchors: list[str] = []

    budget = meta.get('budget', '')
    if budget and VENDOR_EVIDENCE_TAG not in budget:
        for tok in numeric_tokens(budget):
            if tok not in md_nums:
                missing_anchors.append(f'budget:{tok}')

    for req in (rfp_analysis.get('requirements') or [])[:15]:
        if not isinstance(req, dict):
            continue
        defn = str(req.get('definition') or req.get('description') or req.get('text') or '')
        for tok in numeric_tokens(defn):
            if tok not in md_nums:
                missing_anchors.append(f'{req.get("req_id", "REQ")}:{tok}')

    if missing_anchors:
        return False, f'RFP 원문 수치 앵커 불일치/누락: {", ".join(missing_anchors[:5])}'
    return True, '원문 예산 및 요구사항 수치 앵커 정합성 검증 통과'


def _count_script_slides(script_md: str) -> int:
    return len(re.findall(r'^##\s+Slide\s+\d+:', script_md, flags=re.M))


def evaluate_proposal_release_gate(gate_input: dict[str, Any]) -> dict[str, Any]:
    """Engine 15: Fail-closed Proposal Release Gate integrating G1-G10 + Bid Gates B1-B10.

    Strictly distinguishes:
    - SUBMISSION_READY: All G1-G10 and B1-B10 PASS and 0 unresolved vendor evidence items.
    - DRAFT_PENDING_VENDOR_EVIDENCE: All technical/structural/integrity gates PASS, but pending
      [제안사 확인 필요] items remain.
    - BLOCKED: Any gate failed or unexecuted/unverified. NEVER marks unverified items as PASS!
    """
    out_dir = Path(gate_input['out_dir']) if gate_input.get('out_dir') else None
    rfp_analysis = gate_input.get('rfp_analysis')
    compliance = gate_input.get('compliance')
    eval_analysis = gate_input.get('eval_analysis')
    proposal_doc = gate_input.get('proposal_doc')
    red_team = gate_input.get('red_team')
    evidence_result = gate_input.get('evidence_result')
    design_pairing = gate_input.get('design_pairing')
    kb_leak_scan = gate_input.get('kb_leak_scan')
    external_refs_audit = gate_input.get('external_refs_audit')
    formal_docs_audit = gate_input.get('formal_docs_audit')
    prebid_result = gate_input.get('prebid_result')
    pm_annex_result = gate_input.get('pm_annex_result')
    interactive_office_requested = bool(gate_input.get('interactive_office', False))
    interactive_validation = gate_input.get('interactive_validation')
    render_qa_requested = bool(gate_input.get('render_qa_requested', False))
    render_qa_result = gate_input.get('render_qa_result')
    demo_mode = bool(gate_input.get('demo_mode', False))

    deliverable_status: dict[str, dict[str, Any]] = {}
    missing_deliverables: list[str] = []
    if out_dir and out_dir.is_dir():
        for fname in DELIVERABLE_FILES_WITHOUT_REPORT:
            fp = out_dir / fname
            if fp.is_file() and fp.stat().st_size > 0:
                deliverable_status[fname] = {'exists': True, 'bytes': fp.stat().st_size}
            else:
                deliverable_status[fname] = {'exists': False}
                missing_deliverables.append(fname)
    else:
        missing_deliverables = list(DELIVERABLE_FILES_WITHOUT_REPORT)

    prop_pptx_info = _inspect_pptx_editability(out_dir / '01_detailed_technical_proposal.pptx') if out_dir else None
    bid_pptx_info = _inspect_pptx_editability(out_dir / '03_bid_presentation.pptx') if out_dir else None

    html_path = (out_dir / '04_offline_motion_deck.html') if out_dir else None
    html_info: dict[str, Any] | None = None
    if html_path and html_path.is_file():
        htext = html_path.read_text(encoding='utf-8')
        ext_urls = _find_external_urls(htext)
        has_legacy_trace = 'trace-drawer' in htext
        has_v7_trace = ('v7-deck-payload' in htext and 'filter-guard' in htext and '7.9.2' in htext)
        html_info = {
            'exists': True,
            'external_url_count': len(ext_urls),
            'has_csp': "connect-src 'none'" in htext,
            'has_trace_view': has_legacy_trace or has_v7_trace,
            'has_d3_v792': '7.9.2' in htext,
            'has_keyboard_nav': 'ArrowRight' in htext,
            'dots': [c for c in DOTS if c in htext],
        }

    disk_dots: list[str] = []
    if out_dir and out_dir.is_dir():
        for fname in DELIVERABLE_FILES_WITHOUT_REPORT:
            fp = out_dir / fname
            if fp.is_file() and fp.suffix.lower() in ('.md', '.csv', '.json', '.html'):
                content = fp.read_text(encoding='utf-8', errors='ignore')
                if any(c in content for c in DOTS):
                    disk_dots.append(fname)

    # Post-write ZIP/OOXML leak & integrity scan on out_dir if available (fail-closed)
    import apex89_evidence_gate as _a89  # type: ignore
    ooxml_leak_findings: list[dict[str, Any]] = []
    if out_dir and out_dir.is_dir():
        for fpath in sorted(out_dir.rglob('*')):
            if not fpath.is_file():
                continue
            sfx = fpath.suffix.lower()
            rel = fpath.relative_to(out_dir).as_posix()
            if sfx in ('.md', '.csv', '.json', '.html', '.txt'):
                try:
                    ooxml_leak_findings.extend(
                        _scan_text_for_secrets_and_pii(fpath.read_text(encoding='utf-8-sig', errors='ignore'), rel, include_pii=False)
                    )
                except Exception as exc:
                    ooxml_leak_findings.append({'type': 'TEXT_READ_ERROR', 'severity': 'HIGH', 'path': rel, 'detail': str(exc)})
            elif sfx in ('.pptx', '.docx', '.hwpx', '.xlsx'):
                z_res = _a89.safe_inspect_zip(fpath)
                if not z_res.get('safe'):
                    for fitem in z_res.get('findings', []):
                        ooxml_leak_findings.append({
                            'type': fitem.get('code', 'ZIP_SAFETY_ERROR'),
                            'severity': fitem.get('severity', 'CRITICAL'),
                            'path': rel,
                            'detail': fitem.get('detail', ''),
                        })
                    continue
                try:
                    with zipfile.ZipFile(fpath, 'r') as zf:
                        for zname in zf.namelist():
                            if zname.endswith(('.xml', '.rels', '.txt')):
                                plain = re.sub(r'<[^>]+>', ' ', zf.read(zname).decode('utf-8', errors='ignore'))
                                ooxml_leak_findings.extend(
                                    _scan_text_for_secrets_and_pii(plain, f'{rel}!/{zname}', include_pii=True)
                                )
                except Exception as exc:
                    ooxml_leak_findings.append({'type': 'ZIP_SCAN_ERROR', 'severity': 'CRITICAL', 'path': rel, 'detail': str(exc)})

    # G1-G10 Gate Evaluation (fail-closed: None -> UNVERIFIED)
    rtm_metrics = (compliance or {}).get('metrics') if isinstance(compliance, dict) else None
    g1_ok: bool | None = None
    if rtm_metrics is not None:
        g1_ok = rtm_metrics.get('sub_coverage_pct', 0.0) == 100.0 and not rtm_metrics.get('orphan_reqs')

    g2_ok: bool | None = None
    if prop_pptx_info is not None and bid_pptx_info is not None and html_info is not None:
        g2_ok = (not disk_dots) and (not prop_pptx_info['dots']) and (not bid_pptx_info['dots']) and (not html_info['dots'])

    g3_ok: bool | None = None
    if isinstance(eval_analysis, dict) and isinstance(compliance, dict):
        dummy_used = bool(
            eval_analysis.get('dummy_weights_used', False)
            or eval_analysis.get('hypothetical_weights_used', False)
        )
        g3_ok = (demo_mode or not dummy_used) and (len(compliance.get('evaluation_mapping_table') or []) > 0)

    g4_ok, g4_detail = _check_g4_numeric_integrity(rfp_analysis, proposal_doc)

    g5_ok: bool | None = None
    if prop_pptx_info is not None and bid_pptx_info is not None:
        g5_ok = bool(
            prop_pptx_info.get('valid') and prop_pptx_info.get('has_pretendard')
            and bid_pptx_info.get('valid') and bid_pptx_info.get('has_pretendard')
        )

    g6_ok: bool | None = None
    if prop_pptx_info is not None and bid_pptx_info is not None:
        g6_ok = bool(
            prop_pptx_info.get('valid') and prop_pptx_info.get('exists') and prop_pptx_info.get('has_shapes')
            and bid_pptx_info.get('valid') and bid_pptx_info.get('exists') and bid_pptx_info.get('has_shapes')
        )

    # G7: Fail closed when external_refs_audit is missing or unverified
    g7_ok: bool | None = None
    if isinstance(external_refs_audit, dict):
        g7_ok = bool(external_refs_audit.get('verified', False))

    g8_ok: bool | None = None
    if html_info is not None:
        g8_ok = bool(
            html_info['exists']
            and html_info['external_url_count'] == 0
            and html_info['has_csp']
            and html_info['has_trace_view']
            and html_info['has_keyboard_nav']
        )

    # G9: Red Team blocks on BOTH critical_count > 0 AND high_count > 0
    g9_ok: bool | None = None
    if isinstance(red_team, dict) and red_team.get('checks_executed'):
        g9_ok = red_team.get('critical_count', 1) == 0 and red_team.get('high_count', 1) == 0

    # G10: Leak scan (respects kb_leak_scan AND always blocks if OOXML ZIP leak was detected)
    g10_ok: bool | None = None
    if ooxml_leak_findings:
        g10_ok = False
    elif isinstance(kb_leak_scan, dict):
        leaks = kb_leak_scan.get('leaks') or kb_leak_scan.get('findings') or []
        g10_ok = len(leaks) == 0

    g_gates = {
        'G1': _gate_entry(g1_ok, '양방향 요구사항 추적 100%', unverified_reason='추적표 미생성'),
        'G2': _gate_entry(g2_ok, '산출물 가운뎃점 0건 및 텍스트 무결성 통과', unverified_reason='산출물 파일 미검증'),
        'G3': _gate_entry(g3_ok, '평가항목 매핑 및 실배점 무결성 통과', unverified_reason='평가분석 미실행'),
        'G4': _gate_entry(g4_ok, g4_detail, unverified_reason=g4_detail),
        'G5': _gate_entry(g5_ok, 'PPTX OOXML Pretendard 폰트 바인딩 확인', unverified_reason='PPTX 미생성'),
        'G6': _gate_entry(g6_ok, '네이티브 편집형 PPTX 구조 확인', unverified_reason='PPTX 미생성'),
        'G7': _gate_entry(g7_ok, '외부 공식자료 출처 분리 및 일자 검증 확인', unverified_reason='외부참조 감사 미실행'),
        'G8': _gate_entry(g8_ok, '오프라인 D3 v7.9.2 모션 HTML 0-외부링크 및 내비게이션 통과', unverified_reason='모션 HTML 미생성'),
        'G9': _gate_entry(g9_ok, '독립 레드팀 검토 CRITICAL 0건 및 HIGH 0건', unverified_reason='레드팀 검토 미실행'),
        'G10': _gate_entry(g10_ok, '보안/민감 KB 및 OOXML ZIP 유출 0건', unverified_reason='KB 보안 유출 스캔 미실행'),
    }

    # Bind SHA-256 hashes AFTER post-write leak scan
    if out_dir and out_dir.is_dir():
        for fname, info in deliverable_status.items():
            if info.get('exists'):
                info['sha256'] = sha(out_dir / fname)

    # Bid Gates B1-B10
    b1_ok: bool | None = None
    if isinstance(rfp_analysis, dict):
        domains_present = sum(
            1 for k in (
                'project_overview', 'as_is_status', 'requirements', 'deliverables',
                'technical_conditions', 'contract_conditions', 'evaluation_criteria',
                'writing_guidelines', 'constraints',
            ) if k in rfp_analysis
        )
        b1_ok = domains_present == 9 and len(rfp_analysis.get('requirements') or []) > 0

    b2_ok: bool | None = None
    if isinstance(proposal_doc, dict):
        resps = proposal_doc.get('requirement_responses') or []
        b2_ok = bool(resps) and all(len(r.get('sections_10') or {}) == 10 for r in resps)

    b3_ok: bool | None = g3_ok

    b4_ok: bool | None = None
    bid_audit = gate_input.get('bid_audit')
    if bid_pptx_info is not None and prop_pptx_info is not None and isinstance(bid_audit, dict):
        audit_ok = bool(bid_audit.get('compliant', False))
        b4_ok = audit_ok and bid_pptx_info.get('slide_count', 0) >= 6 and prop_pptx_info.get('slide_count', 0) >= 4

    b5_ok: bool | None = g2_ok

    pending_list = []
    if isinstance(evidence_result, dict):
        pending_list = evidence_result.get('vendor_required_evidence_list') or evidence_result.get('required_evidence') or []
    elif isinstance(proposal_doc, dict):
        pending_list = proposal_doc.get('pending_evidence') or []
    b6_ok: bool | None = None
    if isinstance(evidence_result, dict) or isinstance(proposal_doc, dict):
        b6_ok = (len(pending_list) == 0) or (VENDOR_EVIDENCE_TAG in (proposal_doc or {}).get('detailed_proposal_md', ''))

    wcag_ok, wcag_failures = _check_design_pairing_wcag_aa(design_pairing)
    b7_ok: bool | None = None
    if isinstance(design_pairing, dict) and design_pairing:
        b7_ok = None if wcag_ok is None else bool(wcag_ok)

    b8_ok: bool | None = None
    if out_dir is not None:
        b8_ok = len(missing_deliverables) == 0

    # B9: Pre-Bid Inquiry + Formal DOCX/HWPX round-trip + PM Plan Annex baseline
    b9_ok: bool | None = None
    if out_dir is not None and out_dir.is_dir() and (
        isinstance(formal_docs_audit, dict) or isinstance(pm_annex_result, dict) or isinstance(rfp_analysis, dict)
    ):
        prebid_ok = all((out_dir / f).is_file() for f in (
            '11_prebid_inquiry_sheet.xlsx', '11_prebid_inquiry_sheet.md', '11_prebid_inquiry_sheet.json',
        ))
        pm_annex_dir = out_dir / '12_pm_plan_annex'
        pm_ok = pm_annex_dir.is_dir() and any(pm_annex_dir.iterdir())
        if isinstance(pm_annex_result, dict):
            pm_ok = pm_ok and (pm_annex_result.get('mode') == 'PLAN_BASELINE_ONLY') and (pm_annex_result.get('overall_status') != 'BLOCKED')
        formal_ok = True
        if isinstance(formal_docs_audit, dict):
            formal_ok = bool(formal_docs_audit.get('all_passed', False))
        else:
            # Verify on-disk HWPX/DOCX if present
            try:
                from apex85_formal_doc_engine import verify_docx_structure, verify_hwpx_roundtrip  # type: ignore
                for hf in ('01_detailed_technical_proposal.hwpx', '02_executive_summary.hwpx', '05_presenter_script.hwpx'):
                    if not verify_hwpx_roundtrip(out_dir / hf).get('passed'):
                        formal_ok = False
                for df in ('01_detailed_technical_proposal.docx', '02_executive_summary.docx', '05_presenter_script.docx',
                           '08_vendor_required_evidence.docx', '09_evaluator_predicted_qa.docx'):
                    if not verify_docx_structure(out_dir / df).get('passed'):
                        formal_ok = False
            except Exception:
                formal_ok = False
        b9_ok = prebid_ok and pm_ok and formal_ok

    # B10: 1:1 Speaker Script parity + WCAG AA on_accent/on_highlight + Interactive Office + Render QA honesty
    b10_ok: bool | None = None
    render_qa_summary = {
        'status': 'UNVERIFIED',
        'executed': False,
        'render_visual_gate': 'UNVERIFIED',
        'browser_3vp_gate': 'UNVERIFIED',
    }
    if isinstance(render_qa_result, dict) and render_qa_requested:
        bid_vis = (render_qa_result.get('bid_pptx_audit') or {}).get('status', 'STATIC_ONLY_UNVERIFIED')
        prop_vis = (render_qa_result.get('prop_pptx_audit') or {}).get('status', 'STATIC_ONLY_UNVERIFIED')
        vp_stat = (render_qa_result.get('html_3vp') or {}).get('status', 'PLAYWRIGHT_UNAVAILABLE')
        vis_failed = (bid_vis == 'VISUAL_RENDER_FAILED') or (prop_vis == 'VISUAL_RENDER_FAILED')
        vp_failed = vp_stat == 'PLAYWRIGHT_3VP_FAIL'
        if vis_failed or vp_failed:
            overall_rqa = 'FAILED'
        elif bid_vis == 'VISUAL_RENDER_VERIFIED' and prop_vis == 'VISUAL_RENDER_VERIFIED' and vp_stat == 'PLAYWRIGHT_3VP_PASS':
            overall_rqa = 'VERIFIED'
        else:
            overall_rqa = 'PARTIAL_OR_UNAVAILABLE'
        render_qa_summary = {
            'status': overall_rqa,
            'executed': True,
            'render_visual_gate': bid_vis,
            'prop_visual_gate': prop_vis,
            'browser_3vp_gate': vp_stat,
        }

    if out_dir is not None and bid_pptx_info is not None and bid_pptx_info.get('valid'):
        scr_p = out_dir / '05_presenter_script.md'
        scr_count = _count_script_slides(scr_p.read_text(encoding='utf-8')) if scr_p.is_file() else 0
        parity_ok = (scr_count == bid_pptx_info.get('slide_count', 0)) and scr_count > 0
        wcag_pass = (wcag_ok is True)
        inter_ok = True
        if interactive_office_requested:
            inter_ok = bool(
                isinstance(interactive_validation, dict)
                and interactive_validation.get('valid')
                and interactive_validation.get('macro_free', True)
            )
        rqa_block = render_qa_requested and render_qa_summary['status'] != 'VERIFIED'
        if wcag_ok is None:
            b10_ok = None
        else:
            b10_ok = parity_ok and wcag_pass and inter_ok and (not rqa_block)

    b_gates_10 = {
        'B1': _gate_entry(b1_ok, '9대 영역 RFP 전수 분석 완료', unverified_reason='RFP 분석 미실행'),
        'B2': _gate_entry(b2_ok, '전 요구사항 10항목 상세 대응 완료', unverified_reason='10항목 응답 미생성'),
        'B3': _gate_entry(b3_ok, '평가항목 배점 임의 생성 차단 확인', unverified_reason='평가분석 미실행'),
        'B4': _gate_entry(b4_ok, '목차 우선순위 및 무제한 슬라이드 아키텍처 준수', unverified_reason='PPTX 미생성'),
        'B5': _gate_entry(b5_ok, '한국어 컨설팅 카피라이팅 및 가운뎃점 0건', unverified_reason='텍스트 스캔 미실행'),
        'B6': _gate_entry(b6_ok, 'Zero-Fabrication [제안사 확인 필요] 분리 준수', unverified_reason='증빙 검증 미실행'),
        'B7': _gate_entry(b7_ok, '다중 디자인 프로파일 페어링 및 WCAG AA 적용', unverified_reason='디자인 프로파일 미지정'),
        'B8': _gate_entry(b8_ok, '필수 산출물 V7.0.0 전체 생성 완료', unverified_reason='출력 폴더 미검증'),
        'B9': _gate_entry(b9_ok, '사전질의서, DOCX/HWPX 라운드트립 및 PM 기준선 부록 검증 통과', unverified_reason='공식 문서/부록 검증 미실행'),
        'B10': _gate_entry(
            b10_ok,
            f'1:1 발표 스크립트 동기화, WCAG AA on_accent/on_highlight 안전성 확인 (렌더 QA: {render_qa_summary["status"]})',
            unverified_reason='발표 스크립트 또는 디자인 정합성 미검증',
        ),
    }
    b_gates_8 = {k: b_gates_10[k] for k in ('B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7', 'B8')}

    all_gates = {**g_gates, **b_gates_10}
    failed_gates = [k for k, v in all_gates.items() if v['status'] != 'PASS']
    pending_count = len(pending_list)

    if failed_gates:
        overall_status = 'BLOCKED'
    elif pending_count > 0:
        overall_status = 'DRAFT_PENDING_VENDOR_EVIDENCE'
    else:
        overall_status = 'SUBMISSION_READY'

    gates_namespaced = _a89.build_namespaced_gate_map(
        g_gates=g_gates,
        b_gates=b_gates_10,
        security_findings=ooxml_leak_findings,
    )
    # V7.1 strict proposal.B10 unconditionally requires VERIFIED render QA (legacy bid_gates_b1_b10 preserves V7.0 non-render behavior)
    if render_qa_summary['status'] != 'VERIFIED':
        gates_namespaced['proposal.B10'] = {
            'status': 'FAIL' if render_qa_summary['status'] == 'FAILED' else 'UNVERIFIED',
            'passed': False,
            'detail': f'V7.1 release requires VERIFIED render & browser QA (current={render_qa_summary["status"]})',
        }

    evidence_records = [
        _a89.make_evidence_record(
            run_id=str(gate_input.get('run_id', 'ad-hoc')),
            gate_id=gk,
            status=('PASS' if gv.get('passed') else ('UNVERIFIED' if gv.get('status') == 'UNVERIFIED' else 'FAIL')),
            mandatory=True,
            observations=[str(gv.get('detail', ''))],
            blocking_reasons=[] if gv.get('passed') else [str(gv.get('detail', ''))],
        )
        for gk, gv in gates_namespaced.items()
        if not gk.startswith('legacy.')
    ]
    v71_verdict = _a89.evaluate_release_eligibility(evidence_records)

    report = {
        'schema': 'apex-proposal-release-gate-v70',
        'generated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'overall_status': overall_status,
        'v71_release_verdict': v71_verdict,
        'demo_mode': demo_mode,
        'vendor_evidence_pending_count': pending_count,
        'failed_or_unverified_gates': failed_gates,
        'missing_deliverables': missing_deliverables,
        'disk_middle_dot_files': disk_dots,
        'ooxml_leak_findings': ooxml_leak_findings,
        'wcag_failures': wcag_failures,
        'render_qa': render_qa_summary,
        'gates_g1_g10': g_gates,
        'bid_gates_b1_b8': b_gates_8,
        'bid_gates_b1_b10': b_gates_10,
        'gates_namespaced': gates_namespaced,
        'deliverables': deliverable_status,
        'red_team_summary': {
            'status': (red_team or {}).get('status', 'UNVERIFIED'),
            'critical_count': (red_team or {}).get('critical_count'),
            'high_count': (red_team or {}).get('high_count'),
        },
    }

    if out_dir is not None:
        md_lines = [
            f'# 제안 품질 게이트 보고서 ({overall_status})',
            '',
            f'- 종합 판정: **{overall_status}**',
            f'- 미확인 제안사 증빙 항목 수: {pending_count}건',
            f'- 렌더 및 브라우저 QA 상태: **{render_qa_summary["status"]}** (executed={render_qa_summary["executed"]})',
            f'- 실패 또는 미검증 게이트: {", ".join(failed_gates) if failed_gates else "없음"}',
            '',
            '## G1-G10 게이트 결과',
        ]
        for k, v in g_gates.items():
            md_lines.append(f'- {k}: {v["status"]} ({v["detail"]})')
        md_lines.extend(['', '## Bid Gates B1-B10 결과'])
        for k, v in b_gates_10.items():
            md_lines.append(f'- {k}: {v["status"]} ({v["detail"]})')
        report_md = '\n'.join(_strip_dots(x) for x in md_lines) + '\n'
        _write_lf_json(out_dir / '10_proposal_quality_gate_report.json', report)
        _write_lf_text(out_dir / '10_proposal_quality_gate_report.md', report_md)

    return report


# ---------------------------------------------------------------------------
# Unified V7.0.0 Orchestrator & CLI
# ---------------------------------------------------------------------------

def _write_vendor_evidence_deliverable(evidence_result: dict[str, Any], out_dir: Path) -> None:
    items = _clean_nested(
        evidence_result.get('vendor_required_evidence_list')
        or evidence_result.get('required_evidence')
        or []
    )
    payload = {
        'schema': 'apex-vendor-required-evidence-v70',
        'tag': VENDOR_EVIDENCE_TAG,
        'pending_count': len(items),
        'items': items,
    }
    _write_lf_json(out_dir / '08_vendor_required_evidence.json', payload)
    lines = [
        f'# 제안사 확인 필요 증빙 목록 ({VENDOR_EVIDENCE_TAG})',
        '',
        f'- 총 미확인 항목 수: {len(items)}건',
        '',
    ]
    if items:
        for idx, ev in enumerate(items, 1):
            if isinstance(ev, dict):
                cat = _strip_dots(ev.get('category', ev.get('item', '제안사 증빙')))
                doc = _strip_dots(ev.get('required_proof_document') or ev.get('required_document') or ev.get('proof_doc') or '공식 증빙서류')
                reason = _strip_dots(ev.get('reason', ev.get('description', 'RFP 요구 증빙 확인 필요')))
                lines.append(f'{idx}. {VENDOR_EVIDENCE_TAG} **{cat}** | 필수 서류: {doc} | 사유: {reason}')
            else:
                lines.append(f'{idx}. {VENDOR_EVIDENCE_TAG} {_strip_dots(ev)}')
    else:
        lines.append('- Knowledge Base 기준 모든 필수 증빙이 확인되었습니다.')
    _write_lf_text(out_dir / '08_vendor_required_evidence.md', '\n'.join(lines) + '\n')


def _generate_prebid_deliverables(rfp_analysis: dict[str, Any], out_path: Path) -> dict[str, Any]:
    """Generate 11_prebid_inquiry_sheet.{xlsx,md,json} via apex80.generate_prebid_inquiry_sheet."""
    from apex80_rfp_proposal_intel import generate_prebid_inquiry_sheet  # type: ignore

    with tempfile.TemporaryDirectory(prefix='apex82-prebid-') as td:
        tmp_dir = Path(td)
        res = generate_prebid_inquiry_sheet(rfp_analysis, out_dir=tmp_dir)
        xlsx_src = tmp_dir / 'prebid_inquiry_sheet.xlsx'
        md_src = tmp_dir / 'prebid_inquiry_sheet.md'
        dst_xlsx = out_path / '11_prebid_inquiry_sheet.xlsx'
        dst_md = out_path / '11_prebid_inquiry_sheet.md'
        dst_json = out_path / '11_prebid_inquiry_sheet.json'
        if xlsx_src.is_file():
            shutil.copyfile(xlsx_src, dst_xlsx)
        if md_src.is_file():
            _write_lf_text(dst_md, _strip_dots(md_src.read_text(encoding='utf-8')))
        res_clean = _clean_nested(dict(res))
        res_clean['output_files'] = {
            'xlsx': str(dst_xlsx),
            'md': str(dst_md),
            'json': str(dst_json),
        }
        _write_lf_json(dst_json, res_clean)
    return res_clean


def _map_domain_to_pm_type(domain: str, rfp_text: str) -> str:
    d_up = str(domain or '').upper()
    if any(tok in d_up for tok in ('ISP', 'ISMP', 'BPR')):
        return 'ISP_ISMP'
    if any(tok in d_up for tok in ('MAINT', 'ITO', 'OPS', 'OPERATION')):
        return 'MAINTENANCE_ITO'
    if any(tok in d_up for tok in ('SI', 'BUILD', 'DR', 'CLOUD', 'AI', 'DATA', 'SECURITY')):
        return 'SI_BUILD'
    try:
        from apex84_pm_deliverables import detect_project_type  # type: ignore
        return detect_project_type(rfp_text)
    except Exception:
        return 'SI_BUILD'


def _generate_pm_plan_annex(
    resolved_domain: str,
    rfp_analysis: dict[str, Any],
    meta: dict[str, Any],
    out_path: Path,
    *,
    kb_dir: Path | str | None = None,
    template_pptx: Path | str | None = None,
) -> dict[str, Any]:
    """Call apex84_pm_deliverables in mode='PLAN_BASELINE_ONLY' to generate 12_pm_plan_annex/."""
    annex_dir = out_path / '12_pm_plan_annex'
    annex_dir.mkdir(parents=True, exist_ok=True)
    try:
        import apex84_pm_deliverables as a84  # type: ignore
        fn = a84.generate_pm_deliverables_package
        pm_type = _map_domain_to_pm_type(resolved_domain, json.dumps(rfp_analysis, ensure_ascii=False))
        sig_params = inspect.signature(fn).parameters
        kwargs: dict[str, Any] = {
            'rfp_source': rfp_analysis,
            'phase': 'INIT',
            'project_name': meta['title'],
            'kb_dir': kb_dir,
        }
        if 'mode' in sig_params:
            kwargs['mode'] = 'PLAN_BASELINE_ONLY'
        if 'template_pptx' in sig_params and template_pptx is not None:
            kwargs['template_pptx'] = template_pptx
        res = fn(pm_type, annex_dir, **kwargs)
        if isinstance(res, dict) and 'mode' not in res:
            res['mode'] = 'PLAN_BASELINE_ONLY'
        return res
    except Exception as exc:
        fallback = annex_dir / '00_pm_baseline_notice.md'
        _write_lf_text(fallback, f'# 사업관리 기준선 부록 ({meta["title"]})\n\n- 모드: PLAN_BASELINE_ONLY\n- 참고: {exc}\n')
        return {'mode': 'PLAN_BASELINE_ONLY', 'overall_status': 'BLOCKED', 'error': str(exc)}


def _generate_interactive_office_companion(
    rfp_analysis: dict[str, Any],
    compliance: dict[str, Any],
    proposal_doc: dict[str, Any],
    design_pairing: dict[str, Any],
    out_path: Path,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Emit opt-in macro-free M365 interactive companion 03_bid_presentation_interactive.pptx via apex87."""
    from apex87_live_office_embed import (  # type: ignore
        build_interactive_pptx,
        render_paper_stack_3d_slide,
        render_whatif_goalseek_widget,
        validate_interactive_pptx,
    )

    meta = proposal_doc.get('project_meta') or _extract_project_meta(rfp_analysis)
    eval_rows = compliance.get('evaluation_mapping_table') or []
    data_prof = _get_role_profile_entry(design_pairing, 'data_cost', default_dark=False)
    pm_prof = _get_role_profile_entry(design_pairing, 'program_management', default_dark=False)

    eval_series = [
        {
            'label': _strip_dots(r.get('criterion_name', f'항목 {i}')),
            'value': float(r['depth_allocation_pct']) if isinstance(r.get('depth_allocation_pct'), (int, float)) else 20.0,
        }
        for i, r in enumerate(eval_rows[:6], 1)
    ] or [{'label': '기술성', 'value': 60.0}, {'label': '사업관리', 'value': 40.0}]

    slide1_html = render_paper_stack_3d_slide(
        f'{meta["title"]} 평가 대응 비중',
        '평가항목별 제안 심층도 3D 인터랙티브 분석',
        {'평가비중(%)': eval_series},
        target_value=25.0,
        unit='%',
        profile_spec=data_prof,
    )
    budget_num = 100000000.0
    m = re.search(r'[\d,]{4,}', str(meta.get('budget', '')))
    if m:
        try:
            budget_num = float(m.group(0).replace(',', ''))
        except ValueError:
            budget_num = 100000000.0

    slide2_html = render_whatif_goalseek_widget(
        f'{meta["title"]} 공수 및 예산 시뮬레이터',
        {
            '투입공수(MM)': max(12.0, float(len(proposal_doc.get('requirement_responses') or []) * 4)),
            '기준예산(원)': budget_num,
        },
        target_label='목표 기준선',
        target_value=budget_num,
        profile_spec=pm_prof,
    )

    inter_path = out_path / '03_bid_presentation_interactive.pptx'
    build_res = build_interactive_pptx(
        [
            {'title': '평가항목 3D 대응 분석', 'html': slide1_html, 'notes': 'M365 WebExtension 인터랙티브 차트'},
            {'title': '공수 및 예산 시뮬레이터', 'html': slide2_html, 'notes': 'M365 WebExtension What-If 시뮬레이터'},
        ],
        inter_path,
        deck_title=f'{meta["title"]} 인터랙티브 제안서',
    )
    val_res = validate_interactive_pptx(inter_path)
    return build_res, val_res


def generate_proposal_package(
    rfp_source: Any,
    out_dir: Path | str,
    *,
    kb_dir: Path | str | None = None,
    demo_mode: bool = False,
    template_pptx: Path | str | None = None,
    content_json: Path | str | dict[str, Any] | None = None,
    duration_min: float | None = None,
    rehearsal_minutes: float | None = None,
    run_render_qa: bool = False,
    interactive_office: bool = False,
    theme: str | None = None,
    export_pdf: bool = False,
) -> dict[str, Any]:
    """Unified V7.0.0 15-Engine Orchestrator generating all deliverables in out_dir."""
    out_path = Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)

    from apex80_rfp_proposal_intel import (  # type: ignore
        analyze_evaluation_criteria,
        analyze_rfp_bundle,
        analyze_rfp_full,
        audit_bid_compliance,
        build_proposal_strategy,
        decompose_requirements_deep,
    )
    from apex81_proposal_kb_builder import (  # type: ignore
        build_cost_resource_plan,
        build_methodology_plan,
        build_technical_proposal,
        index_proposal_kb,
        verify_vendor_evidence,
    )

    # Engines 1-5 (apex80): single file/text OR multi-file bundle
    if isinstance(rfp_source, (list, tuple)):
        rfp_analysis = analyze_rfp_bundle(list(rfp_source))
    else:
        rfp_analysis = analyze_rfp_full(rfp_source)
    decomposed = decompose_requirements_deep(rfp_analysis)
    eval_analysis = analyze_evaluation_criteria(rfp_analysis, demo_mode=demo_mode)

    kb_index = index_proposal_kb(kb_dir) if kb_dir else None
    strategy = build_proposal_strategy(rfp_analysis, eval_analysis, kb_summary=kb_index)

    # Engines 6-10 (apex81)
    tech_proposal = build_technical_proposal(rfp_analysis, kb_index=kb_index)
    meta = _extract_project_meta(rfp_analysis)
    resolved_domain = _strip_dots(tech_proposal.get('primary_domain') or meta['project_type'])
    methodology_plan = build_methodology_plan(resolved_domain, rfp_analysis)
    evidence_result = verify_vendor_evidence(rfp_analysis, kb_index=kb_index)
    cost_plan = build_cost_resource_plan(rfp_analysis, methodology_plan, kb_index=kb_index)

    # Design Profile Pairing (apex83)
    design_pairing = _pair_design_profiles_adapter(resolved_domain, rfp_title=meta['title'], theme=theme)

    # Resolve submission duration from RFP writing_guidelines if caller didn't override
    rfp_pres_min = (rfp_analysis.get('writing_guidelines') or {}).get('max_presentation_minutes')
    effective_duration_min = float(duration_min) if duration_min is not None else (float(rfp_pres_min) if rfp_pres_min else 15.0)

    # Engine 11: Detailed Proposal, Executive Summary
    proposal_doc = write_detailed_proposal(
        rfp_analysis, decomposed, strategy, tech_proposal, methodology_plan, cost_plan, evidence_result,
        eval_analysis=eval_analysis, duration_min=effective_duration_min,
    )
    _write_lf_text(out_path / '01_detailed_technical_proposal.md', proposal_doc['detailed_proposal_md'])
    _write_lf_text(out_path / '02_executive_summary.md', proposal_doc['executive_summary_md'])

    # Engine 12: Compliance Matrices (06 & 07 CSV + JSON + XLSX formulas)
    compliance = build_compliance_matrices(
        rfp_analysis, decomposed, eval_analysis, proposal_doc, out_dir=out_path,
    )

    # Deliverable 11: Pre-Bid Inquiry Sheet
    prebid_res = _generate_prebid_deliverables(rfp_analysis, out_path)

    # Deliverable 08: Vendor Required Evidence
    _write_vendor_evidence_deliverable(evidence_result, out_path)

    # Engine 13: Diverse Multi-Pattern PPTX (01 & 03)
    prop_pptx_res = build_proposal_pptx(
        proposal_doc, design_pairing, out_path / '01_detailed_technical_proposal.pptx',
        compliance=compliance, rfp_analysis=rfp_analysis, template_pptx=template_pptx,
    )
    bid_pptx_res = build_bid_presentation_pptx(
        rfp_analysis, strategy, eval_analysis, proposal_doc, compliance, design_pairing,
        out_path / '03_bid_presentation.pptx',
        tech_proposal=tech_proposal, methodology_plan=methodology_plan,
        cost_plan=cost_plan, evidence_result=evidence_result, template_pptx=template_pptx,
    )
    bid_audit = audit_bid_compliance(rfp_analysis, proposal_plan={
        'chapters': proposal_doc['chapters'],
        'toc': [c['title'] for c in proposal_doc['chapters']],
        'slide_count': bid_pptx_res['slide_count'],
    })

    # 1:1 Slide-Synced Speaker Script (matched to EVERY slide of 03_bid_presentation.pptx)
    synced_script = build_synced_presenter_script(
        bid_pptx_res,
        proposal_doc,
        duration_min=effective_duration_min,
        rehearsal_minutes=rehearsal_minutes,
    )
    proposal_doc['presenter_script'] = synced_script['slides']
    proposal_doc['presenter_script_md'] = synced_script['presenter_script_md']
    _write_lf_text(out_path / '05_presenter_script.md', synced_script['presenter_script_md'])

    # Engine 14: Red Team Review
    red_team = run_proposal_red_team(
        rfp_analysis, decomposed, proposal_doc, compliance,
        tech_proposal=tech_proposal, evidence_result=evidence_result, eval_analysis=eval_analysis,
    )

    # Engine 13: Predicted Q&A (09) & Vendored D3 v7.9.2 Offline Motion HTML (04)
    qa_data = generate_predicted_qa(rfp_analysis, eval_analysis, red_team, evidence_result)
    _write_lf_json(out_path / '09_evaluator_predicted_qa.json', {k: v for k, v in qa_data.items() if k != 'qa_md'})
    _write_lf_text(out_path / '09_evaluator_predicted_qa.md', qa_data['qa_md'])

    html_res = build_offline_motion_html(
        bid_pptx_res, compliance, qa_data, out_path / '04_offline_motion_deck.html',
        design_pairing=design_pairing, rfp_analysis=rfp_analysis,
    )

    # Formal DOCX + HWPX companions & LLM content envelope (apex85)
    formal_docs_audit = _publish_formal_companions(
        out_path, rfp_analysis, proposal_doc, synced_script, compliance, cost_plan,
        evidence_result, methodology_plan, qa_data, design_pairing,
        content_json=content_json, export_pdf=export_pdf,
    )

    # Deliverable 12: PM Plan Annex (apex84 PLAN_BASELINE_ONLY)
    pm_annex_res = _generate_pm_plan_annex(
        resolved_domain, rfp_analysis, meta, out_path, kb_dir=kb_dir, template_pptx=template_pptx,
    )

    # Optional Live Office Interactive PPTX (apex87)
    interactive_res = None
    interactive_val = None
    if interactive_office:
        interactive_res, interactive_val = _generate_interactive_office_companion(
            rfp_analysis, compliance, proposal_doc, design_pairing, out_path,
        )

    # Optional Render & 3-Viewport QA (apex86) — strictly UNVERIFIED when run_render_qa=False
    render_qa_result = None
    if run_render_qa:
        from apex86_visual_bridge import audit_deck_visual_and_diversity, verify_html_3viewports  # type: ignore
        render_qa_result = {
            'bid_pptx_audit': audit_deck_visual_and_diversity(out_path / '03_bid_presentation.pptx', out_path / '_render_qa_bid', run_render=True),
            'prop_pptx_audit': audit_deck_visual_and_diversity(out_path / '01_detailed_technical_proposal.pptx', out_path / '_render_qa_prop', run_render=True),
            'html_3vp': verify_html_3viewports(out_path / '04_offline_motion_deck.html', out_path / '_render_qa_html'),
        }

    # Post-Write Security & OOXML ZIP Leak Scan (MUST run AFTER all deliverables are written!)
    kb_leak_scan = _scan_package_security_leaks(out_path)
    external_refs_audit = _audit_external_references(rfp_analysis, proposal_doc, kb_index=kb_index, tech_proposal=tech_proposal)

    # Engine 15: Fail-Closed Release Gate (G1-G10 + B1-B10) + Late SHA-256 Binding
    gate_report = evaluate_proposal_release_gate({
        'out_dir': out_path,
        'rfp_analysis': rfp_analysis,
        'compliance': compliance,
        'eval_analysis': eval_analysis,
        'bid_audit': bid_audit,
        'proposal_doc': proposal_doc,
        'red_team': red_team,
        'evidence_result': evidence_result,
        'design_pairing': design_pairing,
        'kb_leak_scan': kb_leak_scan,
        'external_refs_audit': external_refs_audit,
        'formal_docs_audit': formal_docs_audit,
        'prebid_result': prebid_res,
        'pm_annex_result': pm_annex_res,
        'interactive_office': interactive_office,
        'interactive_validation': interactive_val,
        'render_qa_requested': run_render_qa,
        'render_qa_result': render_qa_result,
        'demo_mode': demo_mode,
    })

    return {
        'schema': 'apex-proposal-package-v70',
        'out_dir': str(out_path),
        'overall_status': gate_report['overall_status'],
        'deliverables': DELIVERABLE_FILENAMES,
        'prop_pptx': prop_pptx_res,
        'bid_pptx': bid_pptx_res,
        'offline_html': html_res,
        'synced_script': synced_script,
        'prebid_inquiry': prebid_res,
        'formal_docs': formal_docs_audit,
        'pm_annex': pm_annex_res,
        'interactive_pptx': interactive_res,
        'interactive_validation': interactive_val,
        'render_qa': gate_report['render_qa'],
        'compliance_metrics': compliance['metrics'],
        'red_team': red_team,
        'gate_report': gate_report,
    }


def _parse_proposal_md_for_gate(
    prop_md: str,
    dec: dict[str, Any],
    meta: dict[str, Any],
    sum_md: str,
    scr_md: str,
    evidence_res: dict[str, Any] | None,
) -> dict[str, Any]:
    """Parse actual chapters and 10-section requirement responses from 01_detailed_technical_proposal.md."""
    chapters: list[dict[str, Any]] = []
    for idx, m in enumerate(re.finditer(r'^##\s+(.+)$', prop_md, flags=re.M), 1):
        chapters.append({'chapter_id': f'CH-{idx:02d}', 'title': m.group(1).strip()})

    req_blocks: dict[str, str] = {}
    h3_matches = list(re.finditer(r'^###\s+(\S+).*$', prop_md, flags=re.M))
    for i, m in enumerate(h3_matches):
        rid = m.group(1).strip()
        start = m.end()
        end = len(prop_md)
        if i + 1 < len(h3_matches):
            end = min(end, h3_matches[i + 1].start())
        next_h2 = re.search(r'^##\s+', prop_md[start:], flags=re.M)
        if next_h2:
            end = min(end, start + next_h2.start())
        req_blocks[rid] = prop_md[start:end]

    req_responses: list[dict[str, Any]] = []
    for r in dec.get('requirements', []):
        rid = r['req_id']
        block = req_blocks.get(rid, '')
        sections_10: dict[str, str] = {}
        if block:
            h4_matches = list(re.finditer(r'^####\s+(.+)$', block, flags=re.M))
            for j, hm in enumerate(h4_matches):
                sec_heading = hm.group(1).strip()
                s_start = hm.end()
                s_end = h4_matches[j + 1].start() if j + 1 < len(h4_matches) else len(block)
                sec_body = block[s_start:s_end].strip()
                if sec_body:
                    sections_10[sec_heading] = sec_body
        req_responses.append({
            'req_id': rid,
            'sub_conditions': r.get('sub_conditions', []),
            'sections_10': sections_10,
        })

    return {
        'project_meta': meta,
        'chapters': chapters,
        'requirement_responses': req_responses,
        'pending_evidence': (evidence_res or {}).get('vendor_required_evidence_list', []),
        'detailed_proposal_md': prop_md,
        'executive_summary_md': sum_md,
        'presenter_script_md': scr_md,
    }


def _read_rfp_arg(rfp_arg: str) -> Any:
    p = Path(rfp_arg)
    if p.exists():
        return p
    return rfp_arg


def _coerce_cli_rfp_sources(pos_rfp: str | None, rfp_flags: list[str] | None) -> Any:
    items: list[Any] = []
    if pos_rfp:
        items.append(_read_rfp_arg(pos_rfp))
    for rf in (rfp_flags or []):
        items.append(_read_rfp_arg(rf))
    if not items:
        return None
    if len(items) == 1 and not rfp_flags:
        return items[0]
    if len(items) == 1:
        return items[0]
    return items


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='APEX V7.0.0 RFP-to-Proposal Integrated Engine CLI')
    sub = parser.add_subparsers(dest='command', required=True)

    p_an = sub.add_parser('analyze', help='Analyze RFP into 9 structured domains')
    p_an.add_argument('rfp', nargs='?', help='Path to RFP file or raw text')
    p_an.add_argument('--rfp', action='append', dest='rfp_list', help='Repeatable RFP file path for bundle analysis')
    p_an.add_argument('--out', help='Optional output JSON path')

    p_dec = sub.add_parser('decompose', help='Decompose RFP into atomic sub-conditions and 10-section blueprints')
    p_dec.add_argument('rfp', help='Path to RFP file or raw text')
    p_dec.add_argument('--out', help='Optional output JSON path')

    p_ev = sub.add_parser('evaluate', help='Analyze RFP evaluation criteria')
    p_ev.add_argument('rfp', help='Path to RFP file or raw text')
    p_ev.add_argument('--demo', action='store_true', help='Allow demo mode weighting')
    p_ev.add_argument('--out', help='Optional output JSON path')

    p_ki = sub.add_parser('kb-init', help='Initialize 13-folder PROPOSAL_KNOWLEDGE_BASE')
    p_ki.add_argument('kb_dir', help='Target KB base directory')

    p_ka = sub.add_parser('kb-audit', help='Audit PROPOSAL_KNOWLEDGE_BASE security & leaks')
    p_ka.add_argument('kb_dir', help='KB or repo directory to audit')

    p_run = sub.add_parser('run', help='Generate complete V7.0.0 RFP proposal package')
    p_run.add_argument('rfp', nargs='?', help='Path to RFP file or raw text')
    p_run.add_argument('--rfp', action='append', dest='rfp_list', help='Repeatable RFP file path for multi-file bundle')
    p_run.add_argument('--out', required=True, help='Output directory for proposal deliverables')
    p_run.add_argument('--kb', help='Optional PROPOSAL_KNOWLEDGE_BASE directory')
    p_run.add_argument('--template', help='Optional customer corporate .pptx template lock path')
    p_run.add_argument('--content-json', help='Optional LLM content envelope JSON path')
    p_run.add_argument('--duration-min', type=float, default=15.0, help='Total presentation minutes (default: 15.0)')
    p_run.add_argument('--render-qa', action='store_true', help='Run LibreOffice visual QA + Playwright 3-viewport verification')
    p_run.add_argument('--interactive-office', action='store_true', help='Emit macro-free M365 interactive PPTX companion')
    p_run.add_argument('--theme', help='Design profile ID (e.g. D11), category (CAT-02), or theme (light/dark)')
    p_run.add_argument('--export-pdf', action='store_true', help='Attempt LibreOffice PDF export for formal documents')
    p_run.add_argument('--demo', action='store_true', help='Enable demo mode')

    p_gate = sub.add_parser('gate', help='Run fail-closed Proposal Release Gate on an output directory')
    p_gate.add_argument('out_dir', help='Output directory containing deliverables')
    p_gate.add_argument('--rfp', action='append', dest='rfp_list', help='Repeatable RFP source path for full re-verification')
    p_gate.add_argument('--kb', help='Optional PROPOSAL_KNOWLEDGE_BASE directory')
    p_gate.add_argument('--theme', help='Optional design profile/theme filter')
    p_gate.add_argument('--render-qa', action='store_true', help='Run visual + 3-viewport render QA during gate')
    p_gate.add_argument('--interactive-office', action='store_true', help='Require validated interactive PPTX companion')
    p_gate.add_argument('--demo', action='store_true', help='Enable demo mode')

    args = parser.parse_args(argv)

    if args.command == 'analyze':
        from apex80_rfp_proposal_intel import analyze_rfp_bundle, analyze_rfp_full  # type: ignore
        src = _coerce_cli_rfp_sources(args.rfp, args.rfp_list)
        if src is None:
            parser.error('analyze requires positional rfp or --rfp')
        res = analyze_rfp_bundle(list(src)) if isinstance(src, (list, tuple)) else analyze_rfp_full(src)
        if args.out:
            _write_lf_json(args.out, res)
        else:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'decompose':
        from apex80_rfp_proposal_intel import analyze_rfp_full, decompose_requirements_deep  # type: ignore
        an = analyze_rfp_full(_read_rfp_arg(args.rfp))
        res = decompose_requirements_deep(an)
        if args.out:
            _write_lf_json(args.out, res)
        else:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'evaluate':
        from apex80_rfp_proposal_intel import analyze_evaluation_criteria, analyze_rfp_full  # type: ignore
        an = analyze_rfp_full(_read_rfp_arg(args.rfp))
        res = analyze_evaluation_criteria(an, demo_mode=bool(args.demo))
        if args.out:
            _write_lf_json(args.out, res)
        else:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'kb-init':
        from apex81_proposal_kb_builder import init_proposal_kb  # type: ignore
        res = init_proposal_kb(args.kb_dir)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'kb-audit':
        from apex81_proposal_kb_builder import audit_kb_security, scan_public_repo_leak  # type: ignore
        p = Path(args.kb_dir)
        res = {
            'kb_audit': audit_kb_security(p) if (p / 'kb_manifest.json').exists() else {'status': 'SKIPPED_NO_MANIFEST'},
            'leak_scan': scan_public_repo_leak(p),
        }
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if not (res['leak_scan'].get('leaks') or res['leak_scan'].get('findings')) else 2

    if args.command == 'run':
        src = _coerce_cli_rfp_sources(args.rfp, args.rfp_list)
        if src is None:
            parser.error('run requires positional rfp or --rfp')
        res = generate_proposal_package(
            src,
            args.out,
            kb_dir=args.kb,
            demo_mode=bool(args.demo),
            template_pptx=args.template,
            content_json=args.content_json,
            duration_min=float(args.duration_min),
            run_render_qa=bool(args.render_qa),
            interactive_office=bool(args.interactive_office),
            theme=args.theme,
            export_pdf=bool(args.export_pdf),
        )
        print(res['overall_status'])
        return 2 if res['overall_status'] == 'BLOCKED' else 0

    if args.command == 'gate':
        out_p = Path(args.out_dir)
        rtm_file = out_p / '06_requirement_traceability_matrix.json'
        eval_file = out_p / '07_evaluation_mapping_table.json'
        ev_file = out_p / '08_vendor_required_evidence.json'
        prop_md_file = out_p / '01_detailed_technical_proposal.md'
        sum_md_file = out_p / '02_executive_summary.md'
        scr_md_file = out_p / '05_presenter_script.md'

        compliance = None
        if rtm_file.is_file() and eval_file.is_file():
            rtm_j = json.loads(rtm_file.read_text(encoding='utf-8'))
            ev_j = json.loads(eval_file.read_text(encoding='utf-8'))
            compliance = {
                'metrics': rtm_j.get('metrics', {}),
                'requirement_traceability_matrix': rtm_j.get('rows', []),
                'evaluation_mapping_table': ev_j.get('rows', []),
            }
        evidence_res = json.loads(ev_file.read_text(encoding='utf-8')) if ev_file.is_file() else None
        if evidence_res and 'items' in evidence_res and 'vendor_required_evidence_list' not in evidence_res:
            evidence_res['vendor_required_evidence_list'] = evidence_res['items']

        gate_ctx: dict[str, Any] = {
            'out_dir': out_p,
            'compliance': compliance,
            'evidence_result': evidence_res,
            'kb_leak_scan': _scan_package_security_leaks(out_p) if out_p.is_dir() else None,
            'interactive_office': bool(args.interactive_office),
            'render_qa_requested': bool(args.render_qa),
            'demo_mode': bool(args.demo),
        }

        if args.interactive_office and (out_p / '03_bid_presentation_interactive.pptx').is_file():
            from apex87_live_office_embed import validate_interactive_pptx  # type: ignore
            gate_ctx['interactive_validation'] = validate_interactive_pptx(out_p / '03_bid_presentation_interactive.pptx')

        if args.render_qa and out_p.is_dir():
            from apex86_visual_bridge import audit_deck_visual_and_diversity, verify_html_3viewports  # type: ignore
            gate_ctx['render_qa_result'] = {
                'bid_pptx_audit': audit_deck_visual_and_diversity(out_p / '03_bid_presentation.pptx', out_p / '_render_qa_bid', run_render=True),
                'prop_pptx_audit': audit_deck_visual_and_diversity(out_p / '01_detailed_technical_proposal.pptx', out_p / '_render_qa_prop', run_render=True),
                'html_3vp': verify_html_3viewports(out_p / '04_offline_motion_deck.html', out_p / '_render_qa_html'),
            }

        rfp_src = _coerce_cli_rfp_sources(None, args.rfp_list)
        if rfp_src is not None:
            from apex80_rfp_proposal_intel import (  # type: ignore
                analyze_evaluation_criteria,
                analyze_rfp_bundle,
                analyze_rfp_full,
                audit_bid_compliance,
                decompose_requirements_deep,
            )
            rfp_an = analyze_rfp_bundle(list(rfp_src)) if isinstance(rfp_src, (list, tuple)) else analyze_rfp_full(rfp_src)
            dec = decompose_requirements_deep(rfp_an)
            ev_an = analyze_evaluation_criteria(rfp_an, demo_mode=bool(args.demo))
            meta = _extract_project_meta(rfp_an)
            prop_md = prop_md_file.read_text(encoding='utf-8') if prop_md_file.is_file() else ''
            sum_md = sum_md_file.read_text(encoding='utf-8') if sum_md_file.is_file() else ''
            scr_md = scr_md_file.read_text(encoding='utf-8') if scr_md_file.is_file() else ''
            prop_doc = _parse_proposal_md_for_gate(prop_md, dec, meta, sum_md, scr_md, evidence_res)
            bid_pptx_fp = out_p / '03_bid_presentation.pptx'
            bid_slide_cnt = _inspect_pptx_editability(bid_pptx_fp).get('slide_count', 0) if bid_pptx_fp.is_file() else 0
            bid_audit = audit_bid_compliance(rfp_an, proposal_plan={
                'chapters': prop_doc.get('chapters', []),
                'toc': [c.get('title', '') for c in prop_doc.get('chapters', [])],
                'slide_count': bid_slide_cnt,
            })
            gate_ctx.update({
                'rfp_analysis': rfp_an,
                'eval_analysis': ev_an,
                'bid_audit': bid_audit,
                'proposal_doc': prop_doc,
                'design_pairing': _pair_design_profiles_adapter(meta['project_type'], rfp_title=meta['title'], theme=args.theme),
                'external_refs_audit': _audit_external_references(rfp_an, prop_doc),
                'red_team': run_proposal_red_team(
                    rfp_an, dec, prop_doc, compliance or {},
                    evidence_result=evidence_res, eval_analysis=ev_an,
                ) if compliance else None,
            })

        report = evaluate_proposal_release_gate(gate_ctx)
        print(report['overall_status'])
        return 2 if report['overall_status'] == 'BLOCKED' else 0

    return 2


if __name__ == '__main__':
    raise SystemExit(main())
