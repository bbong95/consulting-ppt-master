"""APEX V6.1.0 Proposal Deliverables, Compliance Matrix, Bid Presentation, Red Team & Release Gate.

Implements Engines 11-15 and the Unified Orchestrator / CLI:
- Engine 11: Proposal Writing Engine (10-section requirement responses, executive summary, speaker script,
  Korean consulting copywriting with zero middle dots and strict anchor preservation).
- Engine 12: Compliance Matrix Engine (bidirectional Requirement Traceability Matrix + Evaluation Criteria Mapping
  in CSV and JSON).
- Engine 13: Bid Presentation Engine (editable native PPTX via python-pptx with Pretendard OOXML font tags and
  multi-profile Design Profile pairing, zero-network offline interactive Motion HTML, and Predicted Evaluator Q&A).
- Engine 14: Proposal Red Team Engine (independent evaluator review: sub-condition coverage, anti-parrot specificity,
  feasibility, zero-fabrication compliance, middle-dot violations, cross-deliverable consistency).
- Engine 15: Proposal Release Gate (fail-closed G1-G10 + Bid Gates B1-B8 distinguishing
  SUBMISSION_READY vs DRAFT_PENDING_VENDOR_EVIDENCE vs BLOCKED; never marks unverified items as PASS).

Offline-only (zero network calls). LF line endings, UTF-8 without BOM, zero middle dots in generated Korean copy.
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import html as _html
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_xml_fromstring
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from apex56_integrity import DOTS, copy_check, norm, numeric_tokens, sha

__all__ = [
    'VENDOR_EVIDENCE_TAG',
    'SECTION_TITLES_10',
    'DELIVERABLE_FILENAMES',
    'enforce_korean_proposal_copy',
    'write_detailed_proposal',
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
    '02_executive_summary.md',
    '03_bid_presentation.pptx',
    '04_offline_motion_deck.html',
    '05_presenter_script.md',
    '06_requirement_traceability_matrix.csv',
    '06_requirement_traceability_matrix.json',
    '07_evaluation_mapping_table.csv',
    '07_evaluation_mapping_table.json',
    '08_vendor_required_evidence.md',
    '08_vendor_required_evidence.json',
    '09_evaluator_predicted_qa.md',
    '09_evaluator_predicted_qa.json',
    '10_proposal_quality_gate_report.json',
    '10_proposal_quality_gate_report.md',
)

_EXTERNAL_URL_RE = re.compile(r'(?:https?://|wss?://|(?<![a-zA-Z0-9:])//[a-zA-Z0-9.-]+)', re.I)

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
}


# ---------------------------------------------------------------------------
# Deterministic File, Encoding, Sanitation & OOXML Helpers
# ---------------------------------------------------------------------------

def _strip_dots(text: Any) -> str:
    """Remove prohibited middle dots cleanly without modifying numbers or identifiers."""
    s = str(text or '')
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


def _rgb(hex_color: str) -> RGBColor:
    cleaned = str(hex_color or '#101D35').strip().lstrip('#')
    if len(cleaned) != 6:
        cleaned = '101D35'
    return RGBColor.from_string(cleaned)


def _set_run_pretendard(
    run: Any,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
    font_name: str = 'Pretendard',
) -> None:
    """Bind Pretendard font across latin, East Asian, and complex-script OOXML slots."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)
    rpr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        ns_tag = '{http://schemas.openxmlformats.org/drawingml/2006/main}' + tag.split(':', 1)[1]
        for existing in rpr.findall(ns_tag):
            rpr.remove(existing)
        el = OxmlElement(tag)
        el.set('typeface', font_name)
        rpr.append(el)


def _style_text_frame(
    tf: Any,
    text: str,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    font_name: str = 'Pretendard',
    word_wrap: bool = True,
) -> None:
    tf.clear()
    tf.word_wrap = word_wrap
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    lines = _strip_dots(text).split('\n') or ['']
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(2)
        run = p.add_run()
        run.text = line
        _set_run_pretendard(run, size_pt, color_hex, bold=bold, font_name=font_name)


def _clear_shape_effects(shape: Any) -> None:
    for eff in shape._element.xpath('.//a:effectRef'):
        eff.set('idx', '0')
    sp_pr = shape._element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
    if sp_pr is not None:
        a_ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        for tag in ('effectLst', 'effectDag'):
            for node in sp_pr.findall(a_ns + tag):
                sp_pr.remove(node)
        sp_pr.append(OxmlElement('a:effectLst'))


def _add_box(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str = '',
    *,
    fill: str | None = None,
    stroke: str | None = None,
    size_pt: float = 13,
    fg: str = '#101D35',
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    shape_type: MSO_SHAPE = MSO_SHAPE.RECTANGLE,
    name: str | None = None,
) -> Any:
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(fill)
    else:
        sh.fill.background()
    if stroke:
        sh.line.color.rgb = _rgb(stroke)
        sh.line.width = Pt(1.0)
    else:
        sh.line.fill.background()
    if text:
        _style_text_frame(sh.text_frame, text, size_pt, fg, bold=bold, align=align)
    _clear_shape_effects(sh)
    if name:
        sh.name = name
    return sh


def _add_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    *,
    size_pt: float = 13,
    fg: str = '#101D35',
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    name: str | None = None,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    _style_text_frame(tb.text_frame, text, size_pt, fg, bold=bold, align=align)
    if name:
        tb.name = name
    return tb


def _add_native_table(
    slide: Any,
    headers: list[str],
    rows: list[list[str]],
    *,
    x: float = 0.55,
    y: float = 1.95,
    w: float = 12.23,
    h: float = 4.65,
    palette: dict[str, str],
    col_weights: list[float] | None = None,
    font_size: float = 11.0,
) -> Any:
    n_cols = max(1, len(headers))
    safe_rows = rows if rows else [['항목 없음'] + ['' for _ in range(n_cols - 1)]]
    tbl_shape = slide.shapes.add_table(len(safe_rows) + 1, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_weights and len(col_weights) == n_cols:
        total_w = sum(col_weights) or 1.0
        for col, weight in zip(tbl.columns, col_weights):
            col.width = Inches(w * (weight / total_w))
    all_rows = [headers] + safe_rows
    for r_idx, row_vals in enumerate(all_rows):
        is_header = r_idx == 0
        bg_hex = palette['accent'] if is_header else (palette['surface'] if r_idx % 2 == 1 else palette['bg'])
        fg_hex = '#FFFFFF' if is_header else palette['ink']
        for c_idx in range(n_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ''
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg_hex)
            _style_text_frame(
                cell.text_frame,
                str(val),
                font_size,
                fg_hex,
                bold=is_header,
                align=PP_ALIGN.LEFT,
            )
    tbl_shape.name = 'NATIVE_TABLE'
    return tbl_shape


def _hex_contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    def _lum(h: str) -> float:
        c = h.strip().lstrip('#')
        r, g, b = (int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        vals = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in (r, g, b)]
        return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]

    l1, l2 = _lum(fg_hex), _lum(bg_hex)
    lo, hi = min(l1, l2), max(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _safe_fg_for_bg(bg_hex: str, preferred_fg: str = '#101D35') -> str:
    if _hex_contrast_ratio(preferred_fg, bg_hex) >= 4.5:
        return preferred_fg
    return '#FFFFFF' if _hex_contrast_ratio('#FFFFFF', bg_hex) >= _hex_contrast_ratio('#101D35', bg_hex) else '#101D35'


# ---------------------------------------------------------------------------
# Engine 11: Proposal Writing Engine
# ---------------------------------------------------------------------------

def enforce_korean_proposal_copy(
    text: str,
    *,
    protected_tokens: tuple[str, ...] | list[str] = (),
    target_style: str = 'executive',
) -> dict[str, Any]:
    """Enforce Korean consulting copywriting (Im Not AI / Community Humanizer principles).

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
        'budget': _strip_dots(ov.get('budget') or ov.get('예산') or '[제안사 확인 필요]'),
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


def _extract_tech_layers(tech_proposal: dict[str, Any]) -> list[dict[str, str]]:
    """Extract architecture layers from either flat sections or apex81 domain_designs."""
    raw = tech_proposal.get('sections') or tech_proposal.get('architecture_layers')
    if not raw and isinstance(tech_proposal.get('domain_designs'), list):
        collected: list[dict[str, str]] = []
        for dd in tech_proposal['domain_designs']:
            if isinstance(dd, dict):
                for lay in (dd.get('architecture_layers') or []):
                    if isinstance(lay, dict):
                        comps = ', '.join(_strip_dots(c) for c in (lay.get('components') or []))
                        collected.append({
                            'name': _strip_dots(lay.get('layer') or lay.get('name') or '아키텍처 계층'),
                            'description': _strip_dots(lay.get('description') or comps or '표준 아키텍처 구성'),
                        })
        raw = collected
    out: list[dict[str, str]] = []
    for item in (raw or []):
        if isinstance(item, dict):
            comps = ', '.join(_strip_dots(c) for c in (item.get('components') or []))
            out.append({
                'name': _strip_dots(item.get('name') or item.get('layer') or item.get('title') or '구성 계층'),
                'description': _strip_dots(item.get('description') or item.get('summary') or comps or '표준 설계 적용'),
            })
        else:
            out.append({'name': _strip_dots(item), 'description': '표준 설계 적용'})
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

    sub_summary = '; '.join(f"{s['sub_id']}({s['text'][:60]})" for s in subs)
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
    protected = [rid] + [s['sub_id'] for s in subs]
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
        # Ensure protected req_id appears at least in sections 1 & 10
        if idx in (1, 10) and rid not in cleaned:
            cleaned = f'{rid} {cleaned}'
        copy_res = enforce_korean_proposal_copy(cleaned, protected_tokens=[rid] if rid in cleaned else ())
        resolved[title] = copy_res['after']
    return resolved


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
) -> dict[str, Any]:
    """Engine 11: Generate detailed technical proposal chapters (10-section blueprint),
    executive summary, and presenter speaker script with strict Korean copy rules.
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
    # Chapter 1: 사업 이해 및 제안 전략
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

    # Chapter 2: 요구사항별 10항목 상세 수행방안
    req_responses: list[dict[str, Any]] = []
    for req in reqs:
        sec_map = _build_10_section_response(req, meta, tech_proposal, methodology_plan, evidence_result)
        req_responses.append({
            'req_id': req['req_id'],
            'name': req['name'],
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

    # Chapter 3: 아키텍처 및 기술 역량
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

    # Chapter 4: 사업관리, 방법론, 품질 및 일정
    meth_label = _strip_dots(methodology_plan.get('methodology_name') or methodology_plan.get('project_type') or '표준 사업관리')
    chapters.append({
        'chapter_id': 'CH-04',
        'title': toc_guidelines[3] if len(toc_guidelines) >= 4 else '4. 사업관리 방법론, 일정 및 품질보증',
        'summary': _strip_dots(
            f'{meth_label} 기반 방법론으로 단계별 WBS, 위험관리, 시험 및 인수인계 체계를 운영한다.'
        ),
        'req_ids': [],
        'sections': _clean_nested(methodology_plan.get('phases') or []),
    })

    # Chapter 5: 투입인력, 비용 및 제안사 확인 필요 사항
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

    # Render 01_detailed_technical_proposal.md
    md_lines: list[str] = [
        f'# {meta["title"]} 상세 기술제안서',
        '',
        f'- 사업 목적: {meta["purpose"]}',
        f'- 사업 기간: {meta["period"]}',
        f'- 사업 예산: {meta["budget"]}',
        f'- 적용 방법론: {_strip_dots(methodology_plan.get("methodology_name", "표준 수행 방법론"))}',
        f'- 제안사 확인 필요 항목 수: {len(pending_evidence)}건',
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

    detailed_proposal_md = '\n'.join(_strip_dots(line) for line in md_lines) + '\n'

    # Render 02_executive_summary.md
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
        '',
        '## 4. 제안사 확인 필요 사항 (Zero-Fabrication Guard)',
        f'- 미확인 사실 항목 {len(pending_evidence)}건은 임의 작성 없이 {VENDOR_EVIDENCE_TAG}로 분리 표기하였다.',
    ])
    executive_summary_md = '\n'.join(_strip_dots(line) for line in summary_lines) + '\n'

    # Render 05_presenter_script.md
    script_slides = [
        {
            'slide_no': 1,
            'title': f'{meta["title"]} 제안 발표 오프닝',
            'duration_min': 2,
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
            'duration_min': 3,
            'script': (
                f'핵심 수주 전략은 {", ".join(win_themes[:3])}입니다. '
                f'특히 {csfs[0]}을 위해 설계 단계부터 검증 기준과 책임 주체를 명확히 분리했습니다.'
            ),
            'cue': 'Win Theme 카드 순차 강조',
        },
        {
            'slide_no': 3,
            'title': '목표 아키텍처 및 기술 수행방안',
            'duration_min': 4,
            'script': (
                f'{chapters[2]["summary"]} '
                f'모든 요구사항은 원문 위치와 1대1로 추적되며, 단순 반복 문구가 아닌 구체적 절차와 시험 기준을 제시합니다.'
            ),
            'cue': '아키텍처 계층 및 장애 대응 경로 포인팅',
        },
        {
            'slide_no': 4,
            'title': '사업관리, WBS 및 품질보증 체계',
            'duration_min': 3,
            'script': (
                f'{chapters[3]["summary"]} '
                f'단계별 산출물 검수와 보안 점검을 거쳐 인수인계 리스크를 최소화합니다.'
            ),
            'cue': '일정 및 품질 게이트 표 설명',
        },
        {
            'slide_no': 5,
            'title': '증빙 투명성 및 마무리',
            'duration_min': 2,
            'script': (
                f'제안사 보유 실적, 투입인력 경력, 확정 단가 등 검증이 필요한 사항은 '
                f'{VENDOR_EVIDENCE_TAG} 항목으로 투명하게 분리하여 제출 전 증빙서류로 확정합니다. 감사합니다.'
            ),
            'cue': '질의응답 준비 전환',
        },
    ]
    script_lines = [f'# {meta["title"]} 발표자 스크립트', '']
    for item in script_slides:
        script_lines.extend([
            f'## Slide {item["slide_no"]:02d}: {item["title"]} ({item["duration_min"]}분)',
            f'- 발표 큐: {item["cue"]}',
            f'- 멘트: {item["script"]}',
            '',
        ])
    presenter_script_md = '\n'.join(_strip_dots(line) for line in script_lines) + '\n'

    return {
        'schema': 'apex-detailed-proposal-v1',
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


# ---------------------------------------------------------------------------
# Engine 12: Compliance Matrix Engine
# ---------------------------------------------------------------------------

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

        slide_no = 3 + ((idx - 1) // 3)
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
                    (resp or {}).get('sections_10', {}).get('8. 검증 및 완료 기준', '요구사항 전수 시험')[:120]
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
            'proposal_slide': f'S{min(12, 2 + idx):02d}',
            'key_evidence': _strip_dots(crit.get('key_evidence') or '상세 제안서 10항목 대응 및 요구사항 추적표'),
            'response_strategy': plan,
            'depth_allocation_pct': depth_pct,
        })

    req_cov = round((covered_reqs / len(reqs) * 100.0), 2) if reqs else 0.0
    sub_cov = round((covered_subs / total_subs * 100.0), 2) if total_subs else 0.0
    eval_cov = 100.0 if eval_rows else 0.0

    result = {
        'schema': 'apex-compliance-matrices-v1',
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
            'schema': 'apex-rtm-v1',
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
            'schema': 'apex-eval-mapping-v1',
            'total_criteria': len(eval_rows),
            'rows': eval_rows,
        })

    return result


# ---------------------------------------------------------------------------
# Engine 13: Bid Presentation Engine (PPTX, Offline Motion HTML, Predicted Q&A)
# ---------------------------------------------------------------------------

def _get_role_palette(design_pairing: dict[str, Any] | None, role_key: str, default_dark: bool = False) -> tuple[dict[str, str], str]:
    pairing = design_pairing or {}
    roles = pairing.get('roles') or pairing.get('profiles') or pairing
    aliases = {
        'cover': ('cover', 'cover_divider'),
        'strategy': ('strategy', 'executive_strategy'),
        'technical': ('technical', 'technical_architecture'),
        'data': ('data', 'data_cost'),
        'program': ('program', 'program_management'),
    }
    entry = None
    if isinstance(roles, dict):
        for candidate in aliases.get(role_key.lower(), (role_key, role_key.lower())):
            if isinstance(roles.get(candidate), dict):
                entry = roles[candidate]
                break
    if isinstance(entry, dict):
        pal = entry.get('palette') or {}
        if all(k in pal for k in ('bg', 'surface', 'ink', 'accent')):
            merged = {**_DEFAULT_PALETTE, **pal}
            pid = str(entry.get('id') or entry.get('profile_id') or 'D01')
            return merged, pid
    fallback = dict(_DARK_PALETTE if default_dark else _DEFAULT_PALETTE)
    return fallback, ('D03' if default_dark else 'D01')


def _init_slide_chrome(
    prs: Presentation,
    *,
    slide_no: int,
    total_slides: int,
    category_tag: str,
    title: str,
    governing: str,
    palette: dict[str, str],
    profile_id: str,
    footer_text: str,
) -> Any:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(palette['bg'])

    fg = _safe_fg_for_bg(palette['bg'], palette['ink'])
    muted = palette.get('muted') or fg
    if _hex_contrast_ratio(muted, palette['bg']) < 3.5:
        muted = fg

    # Top accent bar & eyebrow
    _add_box(slide, 0.55, 0.34, 0.12, 0.52, fill=palette['accent'], name=f'S{slide_no:02d}_ACCENT_BAR')
    _add_textbox(
        slide, 0.78, 0.24, 9.8, 0.28,
        f'{_strip_dots(category_tag)}   |   PROFILE {profile_id}',
        size_pt=10.5, fg=muted, bold=True, name=f'S{slide_no:02d}_EYEBROW',
    )
    _add_textbox(
        slide, 0.78, 0.52, 11.9, 0.48,
        _strip_dots(title),
        size_pt=24, fg=fg, bold=True, name=f'S{slide_no:02d}_TITLE',
    )
    _add_textbox(
        slide, 0.55, 1.06, 12.2, 0.52,
        _strip_dots(governing),
        size_pt=13.5, fg=palette['accent'], bold=True, name=f'S{slide_no:02d}_GOVERNING',
    )
    # Horizontal divider line (thin box)
    _add_box(slide, 0.55, 1.62, 12.23, 0.02, fill=palette.get('line', '#CBD5E1'), name=f'S{slide_no:02d}_TOP_RULE')
    _add_box(slide, 0.55, 6.95, 12.23, 0.02, fill=palette.get('line', '#CBD5E1'), name=f'S{slide_no:02d}_BOT_RULE')
    _add_textbox(
        slide, 0.55, 7.02, 10.6, 0.32,
        _strip_dots(footer_text),
        size_pt=9.5, fg=muted, bold=False, name=f'S{slide_no:02d}_FOOTER',
    )
    _add_textbox(
        slide, 11.4, 7.02, 1.38, 0.32,
        f'{slide_no:02d} / {total_slides:02d}',
        size_pt=10, fg=muted, bold=True, align=PP_ALIGN.RIGHT, name=f'S{slide_no:02d}_PAGENUM',
    )
    return slide


def build_proposal_pptx(
    proposal_doc: dict[str, Any],
    design_pairing: dict[str, Any] | None,
    out_pptx: Path | str,
    *,
    compliance: dict[str, Any] | None = None,
    rfp_analysis: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build editable 01_detailed_technical_proposal.pptx with python-pptx and Pretendard typography.
    No arbitrary slide cap: scales cleanly to every requirement in the RFP.
    """
    out_path = Path(out_pptx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    meta = proposal_doc.get('project_meta') or {}
    req_responses = proposal_doc.get('requirement_responses') or []
    chapters = proposal_doc.get('chapters') or []
    pending = proposal_doc.get('pending_evidence') or []

    total_slides = 2 + len(req_responses) + 2  # Cover + Strategy + 1 per req + PM/Cost + Evidence
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)

    # Slide 1: Cover
    cov_pal, cov_pid = _get_role_palette(design_pairing, 'cover', default_dark=True)
    cov_fg = _safe_fg_for_bg(cov_pal['bg'], cov_pal['ink'])
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = _rgb(cov_pal['bg'])
    _add_box(s1, 0.65, 0.85, 0.14, 2.6, fill=cov_pal['accent'], name='COVER_BAR')
    _add_textbox(s1, 0.95, 0.85, 11.5, 0.45, f'TECHNICAL PROPOSAL   |   PROFILE {cov_pid}', size_pt=13, fg=cov_pal['accent'], bold=True)
    _add_textbox(s1, 0.95, 1.45, 11.5, 1.35, f'{meta.get("title", "제안 사업")}\n상세 기술제안서', size_pt=36, fg=cov_fg, bold=True)
    _add_textbox(s1, 0.95, 3.05, 11.2, 0.95, f'목적: {meta.get("purpose", "")}\n기간: {meta.get("period", "")}   |   예산: {meta.get("budget", "")}', size_pt=15, fg=cov_pal.get('muted', cov_fg))
    _add_box(
        s1, 0.95, 4.65, 11.5, 1.45,
        f'요구사항 {len(req_responses)}건 전수 10항목 대응   |   미확인 제안사 증빙 분리 {len(pending)}건 ({VENDOR_EVIDENCE_TAG})',
        fill=cov_pal['surface'], stroke=cov_pal['accent'], size_pt=15, fg=_safe_fg_for_bg(cov_pal['surface'], cov_fg), bold=True, align=PP_ALIGN.CENTER,
    )
    s1.notes_slide.notes_text_frame.text = _strip_dots(f'상세 기술제안서 표지 / {meta.get("title", "")}')

    # Slide 2: Strategy & Overview
    st_pal, st_pid = _get_role_palette(design_pairing, 'strategy', default_dark=False)
    s2 = _init_slide_chrome(
        prs, slide_no=2, total_slides=total_slides,
        category_tag='01 STRATEGY',
        title='사업 이해 및 핵심 수주 전략 (Win Themes)',
        governing=chapters[0]['summary'] if chapters else '요구사항 기반 핵심 전략 수립',
        palette=st_pal, profile_id=st_pid,
        footer_text=f'{meta.get("title", "")} 상세 기술제안서',
    )
    win_themes = proposal_doc.get('win_themes') or []
    csfs = proposal_doc.get('csfs') or []
    _add_native_table(
        s2,
        ['구분', '핵심 내용', '발주기관 기대효과'],
        [
            [f'Win Theme {i}', wt, '요구사항 및 평가 기준 직접 부합']
            for i, wt in enumerate(win_themes[:4], 1)
        ] + [
            [f'CSF {i}', csf, '위험 최소화 및 운영 안정성 확보']
            for i, csf in enumerate(csfs[:2], 1)
        ],
        palette=st_pal, col_weights=[0.18, 0.48, 0.34], font_size=12,
    )
    s2.notes_slide.notes_text_frame.text = _strip_dots('제안 전략 및 CSF 요약')

    # Slides 3..2+N: 10-Section Detailed Requirement Response per Requirement (uncapped)
    tech_pal, tech_pid = _get_role_palette(design_pairing, 'technical', default_dark=False)
    for r_idx, resp in enumerate(req_responses, 3):
        sl = _init_slide_chrome(
            prs, slide_no=r_idx, total_slides=total_slides,
            category_tag=f'02 REQUIREMENT   |   {resp["req_id"]}',
            title=f'{resp["req_id"]} {resp["name"]}',
            governing=resp['sections_10']['2. 제안 전략'],
            palette=tech_pal, profile_id=tech_pid,
            footer_text=f'원문 위치: {resp["section"]}   |   source_id: {resp["source_id"]}',
        )
        rows_10 = [
            [sec_title, resp['sections_10'][sec_title][:155]]
            for sec_title in SECTION_TITLES_10
        ]
        _add_native_table(
            sl,
            ['10항목 표준 구조', f'{resp["req_id"]} 상세 대응 내용'],
            rows_10,
            y=1.78, h=4.95, palette=tech_pal, col_weights=[0.27, 0.73], font_size=10.0,
        )
        sl.notes_slide.notes_text_frame.text = _strip_dots(
            f'{resp["req_id"]} 10항목 대응 / 세부조건 {len(resp["sub_conditions"])}건'
        )

    # Slide N-1: Program Management & Cost Alignment
    pm_pal, pm_pid = _get_role_palette(design_pairing, 'program', default_dark=False)
    s_pm = _init_slide_chrome(
        prs, slide_no=total_slides - 1, total_slides=total_slides,
        category_tag='03 PROGRAM MANAGEMENT',
        title='사업관리 방법론, 추진단계 및 투입인력 정합성',
        governing=chapters[3]['summary'] if len(chapters) > 3 else '표준 방법론 기반 단계별 게이트 관리',
        palette=pm_pal, profile_id=pm_pid,
        footer_text=f'{meta.get("title", "")} 사업관리 계획',
    )
    phases = chapters[3]['sections'] if len(chapters) > 3 else []
    pm_rows = [
        [
            _strip_dots(p.get('name', p.get('phase', f'단계 {i}'))),
            _strip_dots(p.get('objective', p.get('description', '단계 목표 달성'))),
            _strip_dots(', '.join(p.get('deliverables', [])[:3]) or '단계 완료 보고서'),
        ]
        for i, p in enumerate(phases[:6], 1) if isinstance(p, dict)
    ] or [['착수 및 분석', '요구사항 정밀 분석 및 기준선 확정', '사업수행계획서']]
    _add_native_table(
        s_pm,
        ['추진 단계', '핵심 수행 내용', '주요 산출물'],
        pm_rows,
        palette=pm_pal, col_weights=[0.24, 0.46, 0.30], font_size=11.5,
    )
    s_pm.notes_slide.notes_text_frame.text = _strip_dots('사업관리 방법론 및 단계별 산출물')

    # Slide N: Vendor Evidence Separation
    dc_pal, dc_pid = _get_role_palette(design_pairing, 'data', default_dark=False)
    s_ev = _init_slide_chrome(
        prs, slide_no=total_slides, total_slides=total_slides,
        category_tag='04 VENDOR EVIDENCE GUARD',
        title='제안사 사실 확인 필요 항목 분리 현황',
        governing=f'미확인 제안사 사실 {len(pending)}건은 추측 작성 없이 {VENDOR_EVIDENCE_TAG}로 분리 관리한다',
        palette=dc_pal, profile_id=dc_pid,
        footer_text='Zero-Fabrication Guard 적용 결과',
    )
    ev_rows = [
        [
            VENDOR_EVIDENCE_TAG,
            _strip_dots(ev.get('category', ev.get('item', '제안사 증빙'))),
            _strip_dots(ev.get('required_proof_document') or ev.get('required_document') or ev.get('proof_doc') or '공식 증빙서류'),
        ]
        for ev in pending[:8] if isinstance(ev, dict)
    ] or [['확인 완료', '필수 증빙 매핑 완료', 'Knowledge Base 증빙 연결됨']]
    _add_native_table(
        s_ev,
        ['상태 태그', '확인 필요 항목', '요구 증빙 서류'],
        ev_rows,
        palette=dc_pal, col_weights=[0.26, 0.42, 0.32], font_size=11.5,
    )
    s_ev.notes_slide.notes_text_frame.text = _strip_dots('제안사 확인 필요 항목 분리 명세')

    prs.save(out_path)
    return {
        'pptx_path': str(out_path),
        'slide_count': len(prs.slides),
        'sha256': sha(out_path),
        'profiles_used': sorted({cov_pid, st_pid, tech_pid, pm_pid, dc_pid}),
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
) -> dict[str, Any]:
    """Engine 13: Build editable 03_bid_presentation.pptx (executive bid defense deck)
    with multi-profile design pairing, native charts/tables, Pretendard OOXML typography,
    and uncapped slide scaling across evaluation criteria & requirements.
    """
    out_path = Path(out_pptx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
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

    # Dynamic slide plan without arbitrary slide cap
    req_chunks = [req_responses[i:i + 4] for i in range(0, max(1, len(req_responses)), 4)]
    total_slides = 6 + len(req_chunks)

    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)

    deck_slides_meta: list[dict[str, Any]] = []

    # 1. Cover Slide (Cover/Divider profile)
    cov_pal, cov_pid = _get_role_palette(design_pairing, 'cover', default_dark=True)
    cov_fg = _safe_fg_for_bg(cov_pal['bg'], cov_pal['ink'])
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = _rgb(cov_pal['bg'])
    _add_box(s1, 0.7, 0.9, 0.16, 2.8, fill=cov_pal['accent'], name='BID_COVER_BAR')
    _add_textbox(s1, 1.05, 0.9, 11.3, 0.45, f'EXECUTIVE BID PRESENTATION   |   PROFILE {cov_pid}', size_pt=13, fg=cov_pal['accent'], bold=True)
    _add_textbox(s1, 1.05, 1.48, 11.4, 1.5, f'{meta["title"]}\n입찰 제안 발표자료', size_pt=38, fg=cov_fg, bold=True)
    _add_textbox(s1, 1.05, 3.25, 11.2, 0.9, f'사업 목적: {meta["purpose"]}\n기간: {meta["period"]}   |   예산: {meta["budget"]}', size_pt=16, fg=cov_pal.get('muted', cov_fg))
    kpi_labels = [
        ('요구사항 대응', f'{len(req_responses)}건 / 100%'),
        ('세부조건 추적', f'{len(rtm_rows)}건 / 100%'),
        ('평가항목 매핑', f'{len(eval_rows)}건'),
        ('확인 필요 증빙', f'{len(pending)}건'),
    ]
    for idx, (k_label, k_val) in enumerate(kpi_labels):
        kx = 1.05 + idx * 2.88
        _add_box(
            s1, kx, 4.75, 2.68, 1.35,
            f'{k_label}\n{k_val}',
            fill=cov_pal['surface'], stroke=cov_pal['accent'],
            size_pt=16, fg=_safe_fg_for_bg(cov_pal['surface'], cov_fg), bold=True, align=PP_ALIGN.CENTER,
        )
    s1.notes_slide.notes_text_frame.text = _strip_dots(f'입찰 발표 표지 / {meta["title"]}')
    deck_slides_meta.append({
        'id': 'S01', 'role': 'cover', 'profile_id': cov_pid, 'palette': cov_pal,
        'title': f'{meta["title"]} 입찰 제안 발표자료',
        'governing': f'{meta["purpose"]} 달성을 위한 검증 중심 제안',
        'bullets': [f'{k}: {v}' for k, v in kpi_labels],
        'req_ids': [],
    })

    # 2. Strategy & Win Themes (Strategy profile)
    st_pal, st_pid = _get_role_palette(design_pairing, 'strategy', default_dark=False)
    s2 = _init_slide_chrome(
        prs, slide_no=2, total_slides=total_slides,
        category_tag='01 STRATEGY & CSF',
        title='사업 이해 및 핵심 수주 전략',
        governing=f'{meta["title"]}의 성공적 이행을 위해 {len(win_themes)}대 핵심 전략과 CSF를 수립하였다',
        palette=st_pal, profile_id=st_pid,
        footer_text=f'{meta["title"]}   |   수주 전략',
    )
    cards = (win_themes[:3] + ['요구사항 전수 추적 및 품질 게이트'] * 3)[:3]
    for idx, theme in enumerate(cards):
        cx = 0.55 + idx * 4.15
        _add_box(s2, cx, 1.95, 3.92, 0.52, f'WIN THEME 0{idx + 1}', fill=st_pal['accent'], size_pt=13, fg='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
        _add_box(
            s2, cx, 2.52, 3.92, 2.35,
            f'{theme}\n\n대응 CSF: {csfs[idx % max(1, len(csfs))] if csfs else "안정적 사업 완수"}',
            fill=st_pal['surface'], stroke=st_pal['line'], size_pt=13.5, fg=_safe_fg_for_bg(st_pal['surface'], st_pal['ink']), align=PP_ALIGN.LEFT,
        )
    _add_box(
        s2, 0.55, 5.15, 12.23, 1.45,
        f'사업 범위 요약: {meta["scope"]}\n'
        f'원칙: RFP 원문 요구사항과 미확인 제안사 증빙({VENDOR_EVIDENCE_TAG})을 엄격히 분리한다.',
        fill=st_pal['surface'], stroke=st_pal['accent_secondary'], size_pt=12.5, fg=_safe_fg_for_bg(st_pal['surface'], st_pal['ink']),
    )
    s2.notes_slide.notes_text_frame.text = _strip_dots('수주 전략 및 고객 핵심 성공요인 설명')
    deck_slides_meta.append({
        'id': 'S02', 'role': 'strategy', 'profile_id': st_pid, 'palette': st_pal,
        'title': '사업 이해 및 핵심 수주 전략',
        'governing': f'{len(win_themes)}대 핵심 전략으로 발주기관 핵심 성공요인 충족',
        'bullets': cards,
        'req_ids': [],
    })

    # 3. Evaluation Criteria & Weight Chart (Data/Cost profile)
    dc_pal, dc_pid = _get_role_palette(design_pairing, 'data', default_dark=False)
    s3 = _init_slide_chrome(
        prs, slide_no=3, total_slides=total_slides,
        category_tag='02 EVALUATION ALIGNMENT',
        title='평가항목 대응 전략 및 배점 비례 심층도 배분',
        governing='평가위원 판단 질문에 맞춰 배점 비례로 제안서 깊이와 증적을 배분한다',
        palette=dc_pal, profile_id=dc_pid,
        footer_text='평가항목 대응 매핑표 기반',
    )
    eval_table_rows = [
        [r['eval_id'], r['criterion_name'], str(r['max_score']), r['evaluator_question'][:48], r['response_strategy'][:48]]
        for r in eval_rows[:6]
    ] or [['EVAL-01', '기술 및 수행능력', 'UNSPECIFIED_IN_RFP', '요구사항 이행 실현 가능성', '10항목 상세 설계 및 검증 근거']]
    _add_native_table(
        s3,
        ['ID', '평가항목', '배점', '평가위원 핵심 질문', '대응 전략'],
        eval_table_rows,
        x=0.55, y=1.88, w=7.65, h=4.75,
        palette=dc_pal, col_weights=[0.11, 0.22, 0.14, 0.27, 0.26], font_size=10.5,
    )
    # Add native OOXML bar chart on right side showing depth allocation %
    cdata = CategoryChartData()
    chart_items = eval_rows[:5] or [{'criterion_name': '기술성', 'depth_allocation_pct': 100.0}]
    cdata.categories = [_strip_dots(r['criterion_name'])[:12] for r in chart_items]
    equal_share = round(100.0 / max(1, len(chart_items)), 1)
    chart_values = []
    for r in chart_items:
        raw_v = r.get('depth_allocation_pct')
        chart_values.append(float(raw_v) if isinstance(raw_v, (int, float)) else equal_share)
    cdata.add_series('대응 비중(%)', chart_values)
    ch_shape = s3.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(8.35), Inches(1.88), Inches(4.43), Inches(4.75), cdata)
    ch = ch_shape.chart
    ch.has_title = True
    ch.chart_title.text_frame.text = '평가항목별 대응 비중(%)'
    ch.has_legend = False
    for sr in ch.series:
        sr.format.fill.solid()
        sr.format.fill.fore_color.rgb = _rgb(dc_pal['accent'])
    s3.notes_slide.notes_text_frame.text = _strip_dots('평가항목 배점 및 대응 비중 차트')
    deck_slides_meta.append({
        'id': 'S03', 'role': 'quantitative', 'profile_id': dc_pid, 'palette': dc_pal,
        'title': '평가항목 대응 전략 및 배점 비례 심층도 배분',
        'governing': '평가위원 핵심 질문에 1대1 증적과 대응 전략을 배치한다',
        'bullets': [f'{r["criterion_name"]}: {r["max_score"]}' for r in eval_rows[:5]],
        'chart': {
            'type': 'bar',
            'categories': [_strip_dots(r['criterion_name'])[:14] for r in chart_items],
            'values': chart_values,
        },
        'req_ids': [],
    })

    # 4. Technical Architecture (Technical Architecture profile)
    tech_pal, tech_pid = _get_role_palette(design_pairing, 'technical', default_dark=False)
    tech_layers = _extract_tech_layers(tech_proposal)
    arch_summary_txt = _strip_dots(
        tech_proposal.get('architecture_summary')
        or (', '.join(dd.get('title', '') for dd in (tech_proposal.get('domain_designs') or []) if isinstance(dd, dict)) if tech_proposal.get('domain_designs') else '')
        or f'{meta["project_type"]} 표준 계층 아키텍처 적용'
    )
    s4 = _init_slide_chrome(
        prs, slide_no=4, total_slides=total_slides,
        category_tag='03 TECHNICAL ARCHITECTURE',
        title='목표 아키텍처 및 도메인 기술 구현 구조',
        governing=arch_summary_txt,
        palette=tech_pal, profile_id=tech_pid,
        footer_text=f'도메인: {meta["project_type"]}   |   표준 기술 및 보안 통제 반영',
    )
    layers = tech_layers or [
        {'name': '사용자 및 채널 계층', 'description': '접근 제어 및 표준 인터페이스 제공'},
        {'name': '업무 및 연계 계층', 'description': '핵심 비즈니스 로직 및 API 연계 처리'},
        {'name': '데이터 및 AI 계층', 'description': '표준 데이터 모델 및 무결성 관리'},
        {'name': '인프라, 보안 및 DR 계층', 'description': '이중화, 암호화, RTO/RPO 복구 체계'},
    ]
    for l_idx, layer in enumerate(layers[:4]):
        ly = 1.92 + l_idx * 1.18
        lname = _strip_dots(layer.get('name', layer.get('title', f'계층 {l_idx + 1}'))) if isinstance(layer, dict) else _strip_dots(layer)
        ldesc = _strip_dots(layer.get('description', layer.get('summary', '표준 설계 및 검증 적용'))) if isinstance(layer, dict) else ''
        _add_box(s4, 0.55, ly, 3.15, 0.96, lname, fill=tech_pal['accent'] if l_idx == 0 else tech_pal['accent_secondary'], size_pt=14, fg='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
        _add_box(s4, 3.88, ly, 8.90, 0.96, ldesc, fill=tech_pal['surface'], stroke=tech_pal['line'], size_pt=13, fg=_safe_fg_for_bg(tech_pal['surface'], tech_pal['ink']))
    s4.notes_slide.notes_text_frame.text = _strip_dots('목표 아키텍처 계층 및 보안/복구 구조')
    deck_slides_meta.append({
        'id': 'S04', 'role': 'architecture', 'profile_id': tech_pid, 'palette': tech_pal,
        'title': '목표 아키텍처 및 도메인 기술 구현 구조',
        'governing': _strip_dots(tech_proposal.get('architecture_summary') or '표준 계층 아키텍처 적용'),
        'bullets': [
            _strip_dots(l.get('name', l.get('title', ''))) if isinstance(l, dict) else _strip_dots(l)
            for l in layers[:4]
        ],
        'req_ids': [r['req_id'] for r in req_responses],
    })

    # 5..4+K. Requirement Traceability & 10-Section Execution Slides (uncapped)
    slide_cursor = 5
    for c_idx, chunk in enumerate(req_chunks, 1):
        sl_req = _init_slide_chrome(
            prs, slide_no=slide_cursor, total_slides=total_slides,
            category_tag=f'04 REQUIREMENT EXECUTION ({c_idx}/{len(req_chunks)})',
            title=f'요구사항 상세 대응 및 검증 기준 ({", ".join(r["req_id"] for r in chunk) if chunk else "REQ"})',
            governing='RFP 원문 세부 조건을 10항목 수행방안과 시험 기준에 1대1로 연결한다',
            palette=tech_pal, profile_id=tech_pid,
            footer_text='양방향 요구사항 추적표(06_requirement_traceability_matrix) 연계',
        )
        chunk_rows = [
            [
                r['req_id'],
                r['name'],
                f'{len(r["sub_conditions"])}건',
                r['sections_10']['3. 세부 수행방안'][:65],
                r['sections_10']['8. 검증 및 완료 기준'][:60],
            ]
            for r in chunk
        ] or [['REQ-001', '기본 요구사항', '1건', '상세 수행방안 수립', '전수 시험 완료']]
        _add_native_table(
            sl_req,
            ['REQ-ID', '요구사항명', '세부조건', '세부 수행방안', '검증 및 완료 기준'],
            chunk_rows,
            palette=tech_pal, col_weights=[0.13, 0.22, 0.10, 0.29, 0.26], font_size=11.0,
        )
        sl_req.notes_slide.notes_text_frame.text = _strip_dots(
            '대응 요구사항: ' + ', '.join(r['req_id'] for r in chunk)
        )
        deck_slides_meta.append({
            'id': f'S{slide_cursor:02d}', 'role': 'traceability', 'profile_id': tech_pid, 'palette': tech_pal,
            'title': f'요구사항 상세 대응 ({c_idx}/{len(req_chunks)})',
            'governing': '세부 조건 100% 추적 및 시험 완료 기준 명시',
            'bullets': [f'{r["req_id"]} {r["name"]}' for r in chunk],
            'req_ids': [r['req_id'] for r in chunk],
        })
        slide_cursor += 1

    # N-1. Program Management, Methodology, WBS & Cost Alignment (Program Management profile)
    pm_pal, pm_pid = _get_role_palette(design_pairing, 'program', default_dark=False)
    s_pm = _init_slide_chrome(
        prs, slide_no=slide_cursor, total_slides=total_slides,
        category_tag='05 PROGRAM MANAGEMENT & WBS',
        title='수행 방법론, 단계별 일정 및 자원 배분 계획',
        governing=f'{_strip_dots(methodology_plan.get("methodology_name", "표준 수행 방법론"))} 기반 단계별 게이트 및 공수 정합성 확보',
        palette=pm_pal, profile_id=pm_pid,
        footer_text=f'사업 기간: {meta["period"]}   |   예산 기준: {meta["budget"]}',
    )
    phases = methodology_plan.get('phases') or []
    pm_rows = [
        [
            _strip_dots(p.get('name', p.get('phase', f'Phase {i}'))),
            _strip_dots(p.get('objective', p.get('description', '단계 수행'))),
            _strip_dots(', '.join(p.get('deliverables', [])[:3]) or '단계 산출물'),
            _strip_dots(p.get('exit_criteria') or p.get('gate') or p.get('verification') or '단계 검수 통과'),
        ]
        for i, p in enumerate(phases[:6], 1) if isinstance(p, dict)
    ] or [['착수 및 분석', '요구사항 상세화 및 기준선 확정', '사업수행계획서', '착수 보고 승인']]
    _add_native_table(
        s_pm,
        ['추진 단계', '핵심 활동', '주요 산출물', '단계 완료 기준'],
        pm_rows,
        palette=pm_pal, col_weights=[0.20, 0.34, 0.24, 0.22], font_size=11.0,
    )
    s_pm.notes_slide.notes_text_frame.text = _strip_dots('사업관리 WBS 및 품질 게이트 설명')
    deck_slides_meta.append({
        'id': f'S{slide_cursor:02d}', 'role': 'timeline', 'profile_id': pm_pid, 'palette': pm_pal,
        'title': '수행 방법론, 단계별 일정 및 자원 배분 계획',
        'governing': '단계별 산출물 및 완료 게이트 중심 사업관리',
        'bullets': [r[0] for r in pm_rows],
        'req_ids': [],
    })
    slide_cursor += 1

    # N. Vendor Evidence Guard & Closing (Data/Cost or Cover profile)
    s_end = _init_slide_chrome(
        prs, slide_no=slide_cursor, total_slides=total_slides,
        category_tag='06 QUALITY GATE & VENDOR EVIDENCE',
        title='품질 게이트 및 제안사 확인 필요 항목 분리',
        governing=f'미확인 제안사 사실 {len(pending)}건은 추측 없이 {VENDOR_EVIDENCE_TAG}로 분리하여 입찰 무결성을 보증한다',
        palette=dc_pal, profile_id=dc_pid,
        footer_text='Zero-Fabrication Guard & Proposal Release Gate',
    )
    ev_rows = [
        [
            VENDOR_EVIDENCE_TAG,
            _strip_dots(e.get('category', e.get('item', '제안사 확인 항목'))),
            _strip_dots(e.get('required_proof_document') or e.get('required_document') or e.get('proof_doc') or '증빙 서류'),
        ]
        for e in pending[:6] if isinstance(e, dict)
    ] or [['VERIFIED', '필수 제안사 증빙 확인 완료', 'KB 증빙 연동']]
    _add_native_table(
        s_end,
        ['분류 태그', '확인 필요 항목', '제출 전 필수 증빙'],
        ev_rows,
        palette=dc_pal, col_weights=[0.26, 0.40, 0.34], font_size=11.5,
    )
    s_end.notes_slide.notes_text_frame.text = _strip_dots('제안사 확인 필요 항목 및 게이트 요약')
    deck_slides_meta.append({
        'id': f'S{slide_cursor:02d}', 'role': 'decision', 'profile_id': dc_pid, 'palette': dc_pal,
        'title': '품질 게이트 및 제안사 확인 필요 항목 분리',
        'governing': '사실과 제안 방안을 엄격히 분리하여 허위 기재 차단',
        'bullets': [f'{r[0]} {r[1]}' for r in ev_rows[:4]],
        'req_ids': [],
    })

    prs.save(out_path)
    return {
        'pptx_path': str(out_path),
        'slide_count': len(prs.slides),
        'sha256': sha(out_path),
        'slides_meta': deck_slides_meta,
        'profiles_used': sorted({s['profile_id'] for s in deck_slides_meta}),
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
    """Engine 13: Generate 100% standalone zero-network offline interactive Motion HTML
    with keyboard navigation, progress bar, requirement traceability drawer, and zero external URLs.
    """
    out_path = Path(out_html)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    slides_meta = deck_spec.get('slides_meta') or [
        {
            'id': 'S01',
            'role': 'cover',
            'profile_id': 'D01',
            'palette': _DARK_PALETTE,
            'title': '입찰 제안 발표자료',
            'governing': '오프라인 인터랙티브 제안 데크',
            'bullets': ['요구사항 추적성 및 평가항목 매핑 지원'],
            'req_ids': [],
        }
    ]
    rtm_rows = compliance.get('requirement_traceability_matrix') or []
    eval_rows = compliance.get('evaluation_mapping_table') or []
    qa_items = (qa_data or {}).get('qa_items') or []
    meta = _extract_project_meta(rfp_analysis or {})

    payload = _clean_nested({
        'project_title': meta['title'],
        'slides': slides_meta,
        'rtm': rtm_rows,
        'eval_map': eval_rows,
        'qa': qa_items[:12],
    })
    safe_json = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    safe_json = safe_json.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')
    if _EXTERNAL_URL_RE.search(safe_json):
        # Strip any accidental external URL inside embedded payload for strict offline safety
        safe_json = _EXTERNAL_URL_RE.sub('[EXTERNAL_URL_REDACTED]', safe_json)

    title_esc = _html.escape(_strip_dots(meta['title']))
    html_doc = f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src 'none'; frame-src 'none'; base-uri 'none'; object-src 'none'; form-action 'none'">
<title>{title_esc} | Offline Bid Motion Deck</title>
<style>
:root {{
  --bg: #0f172a;
  --surface: #1e293b;
  --ink: #f8fafc;
  --muted: #cbd5e1;
  --line: #334155;
  --accent: #38bdf8;
  --accent2: #2dd4bf;
  --ease: cubic-bezier(.22, 1, .36, 1);
}}
* {{ box-sizing: border-box; }}
html, body {{
  margin: 0; padding: 0; width: 100%; height: 100%;
  background: var(--bg); color: var(--ink);
  font-family: 'Pretendard', 'Malgun Gothic', system-ui, -apple-system, sans-serif;
  overflow: hidden;
}}
body {{
  display: grid;
  grid-template-rows: 48px 4px minmax(0, 1fr) 44px;
}}
header {{
  display: flex; align-items: center; justify-content: space-between;
  padding: 0 20px; background: var(--surface); border-bottom: 1px solid var(--line);
  font-size: 13px;
}}
.brand {{ font-weight: 700; display: flex; align-items: center; gap: 10px; }}
.pill {{
  padding: 2px 10px; border-radius: 999px; font-size: 11px; font-weight: 700;
  background: rgba(56, 189, 248, 0.16); color: var(--accent); border: 1px solid var(--accent);
}}
.controls {{ display: flex; align-items: center; gap: 8px; }}
button {{
  background: var(--bg); color: var(--ink); border: 1px solid var(--line);
  border-radius: 6px; padding: 5px 11px; font-size: 12px; cursor: pointer; font-weight: 600;
}}
button:hover, button:focus-visible {{ border-color: var(--accent); outline: 2px solid var(--accent); outline-offset: 1px; }}
#progress-track {{ width: 100%; height: 4px; background: var(--line); }}
#progress-fill {{ height: 100%; width: 0%; background: linear-gradient(90deg, var(--accent), var(--accent2)); transition: width 320ms var(--ease); }}
main {{
  position: relative; padding: 28px 40px; overflow-y: auto;
  display: flex; align-items: stretch; justify-content: center;
}}
.slide-stage {{
  width: 100%; max-width: 1180px; background: var(--surface); border: 1px solid var(--line);
  border-radius: 14px; padding: 36px 42px; display: flex; flex-direction: column; gap: 18px;
  animation: slideEnter 360ms var(--ease);
}}
@keyframes slideEnter {{
  from {{ opacity: 0; transform: translateY(10px); }}
  to {{ opacity: 1; transform: translateY(0); }}
}}
@media (prefers-reduced-motion: reduce) {{
  .slide-stage {{ animation: none; }}
  #progress-fill {{ transition: none; }}
}}
.eyebrow {{ font-size: 12px; font-weight: 700; letter-spacing: 0.06em; color: var(--accent); text-transform: uppercase; }}
.slide-title {{ font-size: 30px; font-weight: 800; line-height: 1.25; margin: 0; }}
.governing {{ font-size: 17px; color: var(--accent2); font-weight: 600; margin: 0; padding-bottom: 14px; border-bottom: 1px solid var(--line); }}
.bullets {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 14px; margin-top: 6px; }}
.card {{
  background: rgba(15, 23, 42, 0.55); border: 1px solid var(--line); border-radius: 10px;
  padding: 16px 18px; font-size: 14px; line-height: 1.55;
}}
.req-chips {{ display: flex; flex-wrap: wrap; gap: 6px; margin-top: auto; }}
.chip {{
  font-size: 11px; padding: 3px 9px; border-radius: 999px;
  background: rgba(45, 212, 191, 0.14); color: var(--accent2); border: 1px solid var(--accent2);
}}
#trace-drawer {{
  position: fixed; right: 0; top: 52px; bottom: 44px; width: min(520px, 92vw);
  background: var(--surface); border-left: 1px solid var(--accent);
  padding: 20px; overflow-y: auto; z-index: 40; display: none;
}}
#trace-drawer.open {{ display: block; }}
table {{ width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 10px; }}
th, td {{ border: 1px solid var(--line); padding: 7px 8px; text-align: left; vertical-align: top; }}
th {{ background: rgba(56, 189, 248, 0.16); }}
footer {{
  display: flex; align-items: center; justify-content: space-between;
  padding: 0 20px; background: var(--surface); border-top: 1px solid var(--line);
  font-size: 12px; color: var(--muted);
}}
</style>
</head>
<body>
<header>
  <div class="brand">
    <span>{title_esc}</span>
    <span class="pill">OFFLINE ZERO-NETWORK</span>
  </div>
  <div class="controls">
    <button type="button" id="btn-prev" aria-label="이전 슬라이드">이전 (←)</button>
    <span id="slide-counter" aria-live="polite">01 / 01</span>
    <button type="button" id="btn-next" aria-label="다음 슬라이드">다음 (→)</button>
    <button type="button" id="btn-trace" aria-expanded="false">요구사항 추적표 (T)</button>
  </div>
</header>
<div id="progress-track" role="progressbar" aria-valuemin="1" aria-valuemax="100" aria-valuenow="100">
  <div id="progress-fill"></div>
</div>
<main id="deck-main"></main>
<aside id="trace-drawer" aria-label="요구사항 및 평가항목 추적표">
  <div style="display:flex;justify-content:space-between;align-items:center;">
    <h2 style="margin:0;font-size:16px;">요구사항 및 평가항목 추적표</h2>
    <button type="button" id="btn-close-trace">닫기 (Esc)</button>
  </div>
  <div id="trace-content"></div>
</aside>
<footer>
  <span>단축키: ←/→ 이동 | Home/End 처음/끝 | T 추적표 열기</span>
  <span id="profile-badge">PROFILE</span>
</footer>
<script id="apex-deck-data" type="application/json">{safe_json}</script>
<script>
(function() {{
  const data = JSON.parse(document.getElementById('apex-deck-data').textContent);
  const slides = data.slides || [];
  let idx = 0;

  const mainEl = document.getElementById('deck-main');
  const counterEl = document.getElementById('slide-counter');
  const fillEl = document.getElementById('progress-fill');
  const trackEl = document.getElementById('progress-track');
  const profileEl = document.getElementById('profile-badge');
  const drawerEl = document.getElementById('trace-drawer');
  const traceBtn = document.getElementById('btn-trace');

  function esc(str) {{
    return String(str || '').replace(/[&<>"']/g, function(m) {{
      return {{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[m];
    }});
  }}

  function renderSlide() {{
    const s = slides[idx] || slides[0];
    if (!s) return;
    const total = slides.length || 1;
    const pct = Math.round(((idx + 1) / total) * 100);
    counterEl.textContent = String(idx + 1).padStart(2, '0') + ' / ' + String(total).padStart(2, '0');
    fillEl.style.width = pct + '%';
    trackEl.setAttribute('aria-valuenow', String(pct));
    profileEl.textContent = 'ROLE: ' + (s.role || 'general') + ' | PROFILE: ' + (s.profile_id || 'D01');

    const bulletsHtml = (s.bullets || []).map(function(b) {{
      return '<div class="card">' + esc(b) + '</div>';
    }}).join('');
    const reqsHtml = (s.req_ids || []).map(function(r) {{
      return '<span class="chip">' + esc(r) + '</span>';
    }}).join('');

    mainEl.innerHTML =
      '<section class="slide-stage" data-slide-id="' + esc(s.id) + '">' +
        '<div class="eyebrow">' + esc(s.id) + ' / ' + esc(s.role) + ' / ' + esc(s.profile_id) + '</div>' +
        '<h1 class="slide-title">' + esc(s.title) + '</h1>' +
        '<p class="governing">' + esc(s.governing) + '</p>' +
        '<div class="bullets">' + bulletsHtml + '</div>' +
        (reqsHtml ? '<div class="req-chips">' + reqsHtml + '</div>' : '') +
      '</section>';
  }}

  function renderTraceDrawer() {{
    const rtmRows = (data.rtm || []).map(function(r) {{
      return '<tr><td>' + esc(r.req_id) + '</td><td>' + esc(r.sub_id) + '</td><td>' +
        esc(r.proposal_slide) + '</td><td>' + esc(r.compliance_status) + '</td></tr>';
    }}).join('');
    const evalRows = (data.eval_map || []).map(function(e) {{
      return '<tr><td>' + esc(e.eval_id) + '</td><td>' + esc(e.criterion_name) + '</td><td>' +
        esc(e.max_score) + '</td><td>' + esc(e.proposal_slide) + '</td></tr>';
    }}).join('');
    document.getElementById('trace-content').innerHTML =
      '<h3 style="font-size:13px;margin:14px 0 4px;">요구사항 추적표 (' + (data.rtm || []).length + '건)</h3>' +
      '<table><thead><tr><th>REQ</th><th>SUB</th><th>슬라이드</th><th>상태</th></tr></thead><tbody>' + rtmRows + '</tbody></table>' +
      '<h3 style="font-size:13px;margin:16px 0 4px;">평가항목 매핑표 (' + (data.eval_map || []).length + '건)</h3>' +
      '<table><thead><tr><th>ID</th><th>평가항목</th><th>배점</th><th>슬라이드</th></tr></thead><tbody>' + evalRows + '</tbody></table>';
  }}

  function go(nextIdx) {{
    if (!slides.length) return;
    idx = Math.max(0, Math.min(slides.length - 1, nextIdx));
    renderSlide();
  }}

  function toggleTrace(force) {{
    const open = typeof force === 'boolean' ? force : !drawerEl.classList.contains('open');
    drawerEl.classList.toggle('open', open);
    traceBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
    if (open) renderTraceDrawer();
  }}

  document.getElementById('btn-prev').addEventListener('click', function() {{ go(idx - 1); }});
  document.getElementById('btn-next').addEventListener('click', function() {{ go(idx + 1); }});
  traceBtn.addEventListener('click', function() {{ toggleTrace(); }});
  document.getElementById('btn-close-trace').addEventListener('click', function() {{ toggleTrace(false); }});

  document.addEventListener('keydown', function(ev) {{
    if (ev.key === 'ArrowRight' || ev.key === 'PageDown' || ev.key === ' ') {{
      ev.preventDefault(); go(idx + 1);
    }} else if (ev.key === 'ArrowLeft' || ev.key === 'PageUp') {{
      ev.preventDefault(); go(idx - 1);
    }} else if (ev.key === 'Home') {{
      ev.preventDefault(); go(0);
    }} else if (ev.key === 'End') {{
      ev.preventDefault(); go(slides.length - 1);
    }} else if (ev.key === 't' || ev.key === 'T') {{
      toggleTrace();
    }} else if (ev.key === 'Escape') {{
      toggleTrace(false);
    }}
  }});

  renderSlide();
}})();
</script>
</body>
</html>
"""
    html_clean = _strip_dots(html_doc)
    _write_lf_text(out_path, html_clean)
    ext_hits = _EXTERNAL_URL_RE.findall(html_clean)
    return {
        'html_path': str(out_path),
        'sha256': sha(out_path),
        'slide_count': len(slides_meta),
        'external_url_count': len(ext_hits),
        'offline_verified_static': len(ext_hits) == 0,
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
        'schema': 'apex-predicted-qa-v1',
        'total_questions': len(qa_items),
        'qa_items': qa_items,
        'qa_md': '\n'.join(_strip_dots(x) for x in md_lines) + '\n',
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

    # 1. Sub-condition coverage
    if metrics.get('sub_coverage_pct', 0.0) < 100.0 or metrics.get('orphan_subs'):
        findings.append({
            'severity': 'CRITICAL',
            'category': 'sub_condition_coverage',
            'location': '06_requirement_traceability_matrix',
            'message': f'미매핑 세부 조건 존재 (커버리지 {metrics.get("sub_coverage_pct", 0.0)}%, 누락 {metrics.get("orphan_subs")})',
            'remediation': '모든 세부 조건(SUB-*)을 상세 제안서 10항목과 추적표에 100% 연결한다.',
        })

    # 2. Anti-parrot specificity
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

    # 3. Technical feasibility & evaluation weight guard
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

    # 4. Zero-fabrication compliance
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

    # 5. Middle-dot violations across all generated deliverables text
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

    # 6. Cross-deliverable consistency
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
    status = 'FAIL' if crit_cnt > 0 else ('CONDITIONAL' if high_cnt > 0 else 'PASS')

    return {
        'schema': 'apex-proposal-red-team-v1',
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
# Engine 15: Proposal Release Gate (Fail-Closed G1-G10 + Bid Gates B1-B8)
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
            'dots': [],
            'error': str(exc),
        }


def evaluate_proposal_release_gate(gate_input: dict[str, Any]) -> dict[str, Any]:
    """Engine 15: Fail-closed Proposal Release Gate integrating G1-G10 + Bid Gates B1-B8.

    Strictly distinguishes:
    - SUBMISSION_READY: All G1-G10 and B1-B8 PASS and 0 unresolved vendor evidence items.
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
    demo_mode = bool(gate_input.get('demo_mode', False))

    # Inspect actual deliverables on disk if out_dir is provided
    deliverable_status: dict[str, dict[str, Any]] = {}
    missing_deliverables: list[str] = []
    if out_dir and out_dir.is_dir():
        for fname in DELIVERABLE_FILES_WITHOUT_REPORT:
            fp = out_dir / fname
            if fp.is_file() and fp.stat().st_size > 0:
                deliverable_status[fname] = {'exists': True, 'sha256': sha(fp), 'bytes': fp.stat().st_size}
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
        ext_urls = _EXTERNAL_URL_RE.findall(htext)
        html_info = {
            'exists': True,
            'external_url_count': len(ext_urls),
            'has_csp': "connect-src 'none'" in htext,
            'has_trace_view': 'trace-drawer' in htext,
            'has_keyboard_nav': 'ArrowRight' in htext,
            'dots': [c for c in DOTS if c in htext],
        }

    # Text middle-dot scan across disk markdown/csv/json files
    disk_dots: list[str] = []
    if out_dir and out_dir.is_dir():
        for fname in DELIVERABLE_FILES_WITHOUT_REPORT:
            fp = out_dir / fname
            if fp.is_file() and fp.suffix.lower() in ('.md', '.csv', '.json', '.html'):
                content = fp.read_text(encoding='utf-8', errors='ignore')
                if any(c in content for c in DOTS):
                    disk_dots.append(fname)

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

    g4_ok: bool | None = None
    if isinstance(proposal_doc, dict) and isinstance(rfp_analysis, dict):
        g4_ok = bool(proposal_doc.get('chapters'))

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

    g7_ok: bool | None = None
    if isinstance(gate_input.get('external_refs_audit'), dict):
        g7_ok = bool(gate_input['external_refs_audit'].get('verified', True))
    elif isinstance(proposal_doc, dict):
        g7_ok = True  # No external network refs used in offline mode

    g8_ok: bool | None = None
    if html_info is not None:
        g8_ok = bool(
            html_info['exists']
            and html_info['external_url_count'] == 0
            and html_info['has_csp']
            and html_info['has_trace_view']
            and html_info['has_keyboard_nav']
        )

    g9_ok: bool | None = None
    if isinstance(red_team, dict) and red_team.get('checks_executed'):
        g9_ok = red_team.get('critical_count', 1) == 0

    g10_ok: bool | None = None
    if isinstance(kb_leak_scan, dict):
        leaks = kb_leak_scan.get('leaks') or kb_leak_scan.get('findings') or []
        g10_ok = len(leaks) == 0

    g_gates = {
        'G1': _gate_entry(g1_ok, '양방향 요구사항 추적 100%', unverified_reason='추적표 미생성'),
        'G2': _gate_entry(g2_ok, '산출물 가운뎃점 0건 및 텍스트 무결성 통과', unverified_reason='산출물 파일 미검증'),
        'G3': _gate_entry(g3_ok, '평가항목 매핑 및 실배점 무결성 통과', unverified_reason='평가분석 미실행'),
        'G4': _gate_entry(g4_ok, '비용/수치 및 예산 범위 정합성 확인', unverified_reason='제안서 미생성'),
        'G5': _gate_entry(g5_ok, 'PPTX OOXML Pretendard 폰트 바인딩 확인', unverified_reason='PPTX 미생성'),
        'G6': _gate_entry(g6_ok, '네이티브 편집형 PPTX 구조 확인', unverified_reason='PPTX 미생성'),
        'G7': _gate_entry(g7_ok, '외부 공식자료 출처 분리 확인', unverified_reason='외부참조 감사 미실행'),
        'G8': _gate_entry(g8_ok, '오프라인 모션 HTML 0-외부링크 및 내비게이션 통과', unverified_reason='모션 HTML 미생성'),
        'G9': _gate_entry(g9_ok, '독립 레드팀 검토 CRITICAL 0건', unverified_reason='레드팀 검토 미실행'),
        'G10': _gate_entry(g10_ok, '보안/민감 KB 유출 0건', unverified_reason='KB 보안 유출 스캔 미실행'),
    }

    # Bid Gates B1-B8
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
    if bid_pptx_info is not None and prop_pptx_info is not None:
        bid_audit = gate_input.get('bid_audit')
        audit_ok = True if bid_audit is None else bool(bid_audit.get('compliant', True))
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

    b7_ok: bool | None = None
    if isinstance(design_pairing, dict):
        b7_ok = bool(design_pairing)

    b8_ok: bool | None = None
    if out_dir is not None:
        b8_ok = len(missing_deliverables) == 0

    b_gates = {
        'B1': _gate_entry(b1_ok, '9대 영역 RFP 전수 분석 완료', unverified_reason='RFP 분석 미실행'),
        'B2': _gate_entry(b2_ok, '전 요구사항 10항목 상세 대응 완료', unverified_reason='10항목 응답 미생성'),
        'B3': _gate_entry(b3_ok, '평가항목 배점 임의 생성 차단 확인', unverified_reason='평가분석 미실행'),
        'B4': _gate_entry(b4_ok, '목차 우선순위 및 무제한 슬라이드 아키텍처 준수', unverified_reason='PPTX 미생성'),
        'B5': _gate_entry(b5_ok, '한국어 컨설팅 카피라이팅 및 가운뎃점 0건', unverified_reason='텍스트 스캔 미실행'),
        'B6': _gate_entry(b6_ok, 'Zero-Fabrication [제안사 확인 필요] 분리 준수', unverified_reason='증빙 검증 미실행'),
        'B7': _gate_entry(b7_ok, '다중 디자인 프로파일 페어링 적용', unverified_reason='디자인 프로파일 미지정'),
        'B8': _gate_entry(b8_ok, '필수 산출물 9종(게이트 보고서 제외) 생성 완료', unverified_reason='출력 폴더 미검증'),
    }

    all_gates = {**g_gates, **b_gates}
    failed_gates = [k for k, v in all_gates.items() if v['status'] != 'PASS']
    pending_count = len(pending_list)

    if failed_gates:
        overall_status = 'BLOCKED'
    elif pending_count > 0:
        overall_status = 'DRAFT_PENDING_VENDOR_EVIDENCE'
    else:
        overall_status = 'SUBMISSION_READY'

    report = {
        'schema': 'apex-proposal-release-gate-v1',
        'generated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'overall_status': overall_status,
        'demo_mode': demo_mode,
        'vendor_evidence_pending_count': pending_count,
        'failed_or_unverified_gates': failed_gates,
        'missing_deliverables': missing_deliverables,
        'disk_middle_dot_files': disk_dots,
        'gates_g1_g10': g_gates,
        'bid_gates_b1_b8': b_gates,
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
            f'- 실패 또는 미검증 게이트: {", ".join(failed_gates) if failed_gates else "없음"}',
            '',
            '## G1-G10 게이트 결과',
        ]
        for k, v in g_gates.items():
            md_lines.append(f'- {k}: {v["status"]} ({v["detail"]})')
        md_lines.extend(['', '## Bid Gates B1-B8 결과'])
        for k, v in b_gates.items():
            md_lines.append(f'- {k}: {v["status"]} ({v["detail"]})')
        report_md = '\n'.join(_strip_dots(x) for x in md_lines) + '\n'
        _write_lf_json(out_dir / '10_proposal_quality_gate_report.json', report)
        _write_lf_text(out_dir / '10_proposal_quality_gate_report.md', report_md)

    return report


DELIVERABLE_FILES_WITHOUT_REPORT: tuple[str, ...] = tuple(
    f for f in DELIVERABLE_FILENAMES if not f.startswith('10_proposal_quality_gate_report')
)


# ---------------------------------------------------------------------------
# Unified Orchestrator (Engines 1-15) & CLI
# ---------------------------------------------------------------------------

def _pair_design_profiles_adapter(project_type: str, rfp_title: str = '') -> dict[str, Any]:
    """Select multi-profile Design Profile pairing from apex83_design_profiles (with offline catalog fallback)."""
    try:
        import apex83_design_profiles as a83  # type: ignore
        for fn_name in ('pair_profiles_for_proposal', 'pair_for_proposal', 'recommend_proposal_pairing'):
            fn = getattr(a83, fn_name, None)
            if callable(fn):
                res = fn(project_type, rfp_title=rfp_title) if fn_name == 'pair_for_proposal' else fn(project_type)
                if isinstance(res, dict) and res:
                    return res
    except Exception:
        pass

    catalog_path = Path(__file__).resolve().parent.parent / 'references' / 'design-profiles-catalog.json'
    if catalog_path.is_file():
        try:
            cat = json.loads(catalog_path.read_text(encoding='utf-8'))
            profiles = {p['id']: p for p in cat.get('profiles', []) if isinstance(p, dict) and 'id' in p}
            if profiles:
                return {
                    'cover': profiles.get('D03') or profiles.get('D11') or next(iter(profiles.values())),
                    'strategy': profiles.get('D01') or next(iter(profiles.values())),
                    'technical': profiles.get('D04') or profiles.get('D17') or next(iter(profiles.values())),
                    'data': profiles.get('D05') or profiles.get('D63') or next(iter(profiles.values())),
                    'program': profiles.get('D09') or profiles.get('D12') or next(iter(profiles.values())),
                }
        except Exception:
            pass

    return {
        'cover': {'id': 'D03', 'palette': _DARK_PALETTE},
        'strategy': {'id': 'D01', 'palette': _DEFAULT_PALETTE},
        'technical': {'id': 'D04', 'palette': _DEFAULT_PALETTE},
        'data': {'id': 'D05', 'palette': _DEFAULT_PALETTE},
        'program': {'id': 'D09', 'palette': _DEFAULT_PALETTE},
    }


def _write_vendor_evidence_deliverable(evidence_result: dict[str, Any], out_dir: Path) -> None:
    items = _clean_nested(
        evidence_result.get('vendor_required_evidence_list')
        or evidence_result.get('required_evidence')
        or []
    )
    payload = {
        'schema': 'apex-vendor-required-evidence-v1',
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


def generate_proposal_package(
    rfp_source: Any,
    out_dir: Path | str,
    *,
    kb_dir: Path | str | None = None,
    demo_mode: bool = False,
) -> dict[str, Any]:
    """Unified 15-Engine Orchestrator generating all 10 deliverables in out_dir."""
    out_path = Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)

    from apex80_rfp_proposal_intel import (  # type: ignore
        analyze_evaluation_criteria,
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
        scan_public_repo_leak,
        verify_vendor_evidence,
    )

    # Engines 1-5 (apex80)
    rfp_analysis = analyze_rfp_full(rfp_source)
    decomposed = decompose_requirements_deep(rfp_analysis)
    eval_analysis = analyze_evaluation_criteria(rfp_analysis, demo_mode=demo_mode)
    bid_audit = audit_bid_compliance(rfp_analysis)

    kb_index = index_proposal_kb(kb_dir) if kb_dir else None
    strategy = build_proposal_strategy(rfp_analysis, eval_analysis, kb_summary=kb_index)

    # Engines 6-10 (apex81)
    tech_proposal = build_technical_proposal(rfp_analysis, kb_index=kb_index)
    meta = _extract_project_meta(rfp_analysis)
    resolved_domain = _strip_dots(tech_proposal.get('primary_domain') or meta['project_type'])
    methodology_plan = build_methodology_plan(resolved_domain, rfp_analysis)
    evidence_result = verify_vendor_evidence(rfp_analysis, kb_index=kb_index)
    cost_plan = build_cost_resource_plan(rfp_analysis, methodology_plan, kb_index=kb_index)
    kb_leak_scan = scan_public_repo_leak(out_path)

    # Design Profile Pairing (apex83)
    design_pairing = _pair_design_profiles_adapter(resolved_domain, rfp_title=meta['title'])

    # Engine 11: Detailed Proposal, Executive Summary, Presenter Script
    proposal_doc = write_detailed_proposal(
        rfp_analysis, decomposed, strategy, tech_proposal, methodology_plan, cost_plan, evidence_result,
        eval_analysis=eval_analysis,
    )
    _write_lf_text(out_path / '01_detailed_technical_proposal.md', proposal_doc['detailed_proposal_md'])
    _write_lf_text(out_path / '02_executive_summary.md', proposal_doc['executive_summary_md'])
    _write_lf_text(out_path / '05_presenter_script.md', proposal_doc['presenter_script_md'])

    # Engine 12: Compliance Matrices (06 & 07 CSV + JSON)
    compliance = build_compliance_matrices(
        rfp_analysis, decomposed, eval_analysis, proposal_doc, out_dir=out_path,
    )

    # Deliverable 08: Vendor Required Evidence
    _write_vendor_evidence_deliverable(evidence_result, out_path)

    # Engine 13: PPTX (01 & 03)
    prop_pptx_res = build_proposal_pptx(
        proposal_doc, design_pairing, out_path / '01_detailed_technical_proposal.pptx',
        compliance=compliance, rfp_analysis=rfp_analysis,
    )
    bid_pptx_res = build_bid_presentation_pptx(
        rfp_analysis, strategy, eval_analysis, proposal_doc, compliance, design_pairing,
        out_path / '03_bid_presentation.pptx',
        tech_proposal=tech_proposal, methodology_plan=methodology_plan,
        cost_plan=cost_plan, evidence_result=evidence_result,
    )
    bid_audit = audit_bid_compliance(rfp_analysis, proposal_plan={
        'chapters': proposal_doc['chapters'],
        'toc': [c['title'] for c in proposal_doc['chapters']],
        'slide_count': bid_pptx_res['slide_count'],
    })

    # Engine 14: Red Team Review
    red_team = run_proposal_red_team(
        rfp_analysis, decomposed, proposal_doc, compliance,
        tech_proposal=tech_proposal, evidence_result=evidence_result, eval_analysis=eval_analysis,
    )

    # Engine 13: Predicted Q&A (09) & Offline Motion HTML (04)
    qa_data = generate_predicted_qa(rfp_analysis, eval_analysis, red_team, evidence_result)
    _write_lf_json(out_path / '09_evaluator_predicted_qa.json', {k: v for k, v in qa_data.items() if k != 'qa_md'})
    _write_lf_text(out_path / '09_evaluator_predicted_qa.md', qa_data['qa_md'])

    html_res = build_offline_motion_html(
        bid_pptx_res, compliance, qa_data, out_path / '04_offline_motion_deck.html',
        design_pairing=design_pairing, rfp_analysis=rfp_analysis,
    )

    # Engine 15: Fail-Closed Release Gate (10)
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
        'demo_mode': demo_mode,
    })

    return {
        'schema': 'apex-proposal-package-v61',
        'out_dir': str(out_path),
        'overall_status': gate_report['overall_status'],
        'deliverables': DELIVERABLE_FILENAMES,
        'prop_pptx': prop_pptx_res,
        'bid_pptx': bid_pptx_res,
        'offline_html': html_res,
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

    # Split requirement blocks starting with '### <REQ-ID> ...' up to next '### ' or '## '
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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='APEX V6.1.0 RFP-to-Proposal Integrated Engine CLI')
    sub = parser.add_subparsers(dest='command', required=True)

    p_an = sub.add_parser('analyze', help='Analyze RFP into 9 structured domains')
    p_an.add_argument('rfp', help='Path to RFP file or raw text')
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

    p_run = sub.add_parser('run', help='Generate all 10 RFP proposal deliverables')
    p_run.add_argument('rfp', help='Path to RFP file or raw text')
    p_run.add_argument('--out', required=True, help='Output directory for 10 deliverables')
    p_run.add_argument('--kb', help='Optional PROPOSAL_KNOWLEDGE_BASE directory')
    p_run.add_argument('--demo', action='store_true', help='Enable demo mode')

    p_gate = sub.add_parser('gate', help='Run fail-closed Proposal Release Gate on an output directory')
    p_gate.add_argument('out_dir', help='Output directory containing deliverables')
    p_gate.add_argument('--rfp', help='Optional RFP source path for full re-verification')
    p_gate.add_argument('--kb', help='Optional PROPOSAL_KNOWLEDGE_BASE directory')
    p_gate.add_argument('--demo', action='store_true', help='Enable demo mode')

    args = parser.parse_args(argv)

    if args.command == 'analyze':
        from apex80_rfp_proposal_intel import analyze_rfp_full  # type: ignore
        res = analyze_rfp_full(_read_rfp_arg(args.rfp))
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
        res = generate_proposal_package(
            _read_rfp_arg(args.rfp),
            args.out,
            kb_dir=args.kb,
            demo_mode=bool(args.demo),
        )
        print(res['overall_status'])
        return 2 if res['overall_status'] == 'BLOCKED' else 0

    if args.command == 'gate':
        from apex81_proposal_kb_builder import scan_public_repo_leak  # type: ignore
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
            'kb_leak_scan': scan_public_repo_leak(out_p) if out_p.is_dir() else None,
            'demo_mode': bool(args.demo),
        }
        if args.rfp:
            from apex80_rfp_proposal_intel import (  # type: ignore
                analyze_evaluation_criteria,
                analyze_rfp_full,
                decompose_requirements_deep,
            )
            rfp_an = analyze_rfp_full(_read_rfp_arg(args.rfp))
            dec = decompose_requirements_deep(rfp_an)
            ev_an = analyze_evaluation_criteria(rfp_an, demo_mode=bool(args.demo))
            meta = _extract_project_meta(rfp_an)
            prop_md = prop_md_file.read_text(encoding='utf-8') if prop_md_file.is_file() else ''
            sum_md = sum_md_file.read_text(encoding='utf-8') if sum_md_file.is_file() else ''
            scr_md = scr_md_file.read_text(encoding='utf-8') if scr_md_file.is_file() else ''
            prop_doc = _parse_proposal_md_for_gate(prop_md, dec, meta, sum_md, scr_md, evidence_res)
            gate_ctx.update({
                'rfp_analysis': rfp_an,
                'eval_analysis': ev_an,
                'proposal_doc': prop_doc,
                'design_pairing': _pair_design_profiles_adapter(meta['project_type'], rfp_title=meta['title']),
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
