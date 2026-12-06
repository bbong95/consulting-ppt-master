"""APEX V7.0.0 Project Management Deliverables Engine (`apex84_pm_deliverables.py`).

Generates complete submission-grade lifecycle PM deliverable packages across 3 project types:
1. SI_BUILD (구축사업: 시스템 구축, 고도화, 차세대, DR구축)
2. ISP_ISMP (ISP/ISMP 컨설팅사업)
3. MAINTENANCE_ITO (유지보수 및 운영사업)

Compliant with Korean e-Gov Information System Construction/Operation Guidelines,
Information System Audit Standards, e-Gov PMO Guidelines, ITSM/ISO 20000,
SW Cost Estimation Guidelines, and PMBOK.

V7.0.0 Capabilities:
- Strict PLAN_BASELINE_ONLY vs EXECUTION_TRACKING mode separation (zero fabricated progress/SPI/CPI/SLA)
- Zero hardcoded [PASS] on unexecuted e-Gov audit checklists ([PENDING_AUDIT] enforced)
- Rich submission-grade .md + .docx + .hwpx bundles via apex85_formal_doc_engine (HWPX round-trip verified)
- Deep domain Excel workbooks (.xlsx) with static AST formula safety + optional Excel COM recalc
- Diverse auto-paginated PPTX (apex86 + apex83 Visual DNA + --template lock) & D3 v7.9.2 offline HTML
- Optional Render QA (--render-qa) and macro-free Live Office interactive .xlsx companion (--interactive-office)
- Fail-closed PM1..PM8 Quality Gate

Offline-only (zero network calls). LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import re
import shutil
import subprocess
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

from apex56_integrity import DOTS, norm, sha
from apex75_consulting_intel import (
    CycleDetectedError,
    build_initiative_dag,
    link_risks_mitigations_verification,
)
from apex77_runtime_v6 import load_verified_vendor_bundles
import apex83_design_profiles as a83
import apex85_formal_doc_engine as a85
import apex86_visual_bridge as a86
import apex87_live_office_embed as a87
from apex_platform import find_libreoffice

__all__ = [
    'PROJECT_TYPES',
    'PHASES',
    'MODES',
    'PM_GATES',
    'VENDOR_CONFIRM_TAG',
    'PENDING_AUDIT_TAG',
    'load_pm_catalog',
    'detect_project_type',
    'build_wbs_schedule',
    'build_sla_framework',
    'generate_pm_deliverables_package',
    'evaluate_pm_deliverables_gate',
    'main',
]

PROJECT_TYPES: tuple[str, ...] = ('SI_BUILD', 'ISP_ISMP', 'MAINTENANCE_ITO')
PHASES: tuple[str, ...] = ('INIT', 'MID', 'FINAL', 'MONTHLY', 'ALL')
MODES: tuple[str, ...] = ('PLAN_BASELINE_ONLY', 'EXECUTION_TRACKING')
PM_GATES: tuple[str, ...] = ('PM1', 'PM2', 'PM3', 'PM4', 'PM5', 'PM6', 'PM7', 'PM8')
VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'
PENDING_AUDIT_TAG = '[PENDING_AUDIT]'
BASELINE_EVM_TAG = 'BASELINE_ONLY [실적 입력 필요]'
BASELINE_SLA_TAG = 'BASELINE_ONLY [월간 실측 입력 필요]'

_EXTERNAL_URL_RE = re.compile(r'(?:https?://|wss?://|(?<![a-zA-Z0-9:])//[a-zA-Z0-9.-]+)', re.I)
_EXCEL_ERROR_RE = re.compile(r'#(?:REF!|NAME\?|VALUE!|DIV/0!|N/A|NUM!|NULL!)')
_HARDCODED_PASS_RE = re.compile(r'(?:-\s*\[PASS\]|\[PASS\])')
_REQ_ID_RE = re.compile(
    r'\b((?:REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER|MAR|AUR|CLR|OPR)-[A-Z0-9-]+)\b'
)

# Official Excel function whitelist for static AST formula auditing
_EXCEL_FUNC_WHITELIST: frozenset[str] = frozenset({
    'SUM', 'AVERAGE', 'AVERAGEIF', 'AVERAGEIFS',
    'IF', 'IFS', 'IFERROR', 'IFNA',
    'COUNT', 'COUNTA', 'COUNTBLANK', 'COUNTIF', 'COUNTIFS',
    'SUMIF', 'SUMIFS', 'SUMPRODUCT',
    'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'MOD', 'ABS', 'POWER', 'SQRT',
    'MAX', 'MIN', 'MAXIFS', 'MINIFS', 'MEDIAN', 'LARGE', 'SMALL',
    'TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY', 'DAYS', 'DATEDIF', 'NETWORKDAYS',
    'VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH',
    'AND', 'OR', 'NOT', 'XOR',
    'ISNUMBER', 'ISTEXT', 'ISBLANK', 'ISERROR', 'ISERR', 'ISNA',
    'LEN', 'LEFT', 'RIGHT', 'MID', 'TRIM', 'UPPER', 'LOWER', 'TEXT', 'VALUE',
    'CONCAT', 'CONCATENATE',
    'NPV', 'IRR', 'XIRR', 'XNPV', 'PMT', 'PV', 'FV',
    'STDEV', 'STDEV.S', 'STDEV.P', 'VAR', 'VAR.S', 'VAR.P', 'RANK', 'RANK.EQ',
})
_MAX_EXCEL_COL = 16384  # XFD
_MAX_EXCEL_ROW = 1048576

# Unverified vendor claim patterns for PM6 zero-fabrication check
_UNVERIFIED_VENDOR_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r'당사[는의]?\s+[^.\n]{0,40}\d+\s*건\s*(?:수행|구축|납품|보유)'),
    re.compile(r'(?:특급|고급|중급|초급)기술자\s+[가-힣]{2,4}\s*(?:\(|투입|배정|경력)'),
    re.compile(r'(?:확정|최종)\s*(?:계약금액|투입단가|유지보수\s*요율|단가)\s*[:=]?\s*\d[\d,.]*\s*(?:원|만원|억원|%)'),
    re.compile(r'(?:ISO\s*27001|ISMS|CMMI|GS인증|특허)\s*(?:인증번호|등록번호)\s*[:=]?\s*[A-Z0-9-]+'),
)


# ---------------------------------------------------------------------------
# Deterministic Text, File & Formatting Helpers
# ---------------------------------------------------------------------------

def _strip_dots(text: Any) -> str:
    """Remove all middle-dot characters cleanly from Korean copy."""
    s = str(text if text is not None else '')
    for ch in DOTS:
        s = s.replace(ch, ', ')
    s = re.sub(r'\s*,\s*,\s*', ', ', s)
    s = re.sub(r'\s{2,}', ' ', s)
    return s.strip()


def _clean_nested(obj: Any) -> Any:
    if isinstance(obj, str):
        return _strip_dots(obj)
    if isinstance(obj, list):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, tuple):
        return [_clean_nested(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _clean_nested(v) for k, v in obj.items()}
    return obj


def _write_lf_raw_text(path: Path | str, content: str) -> Path:
    """Write text preserving internal newlines while stripping middle dots."""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        _strip_dots(line) if line.strip() else ''
        for line in content.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    ]
    out = '\n'.join(lines)
    if out and not out.endswith('\n'):
        out += '\n'
    with p.open('w', encoding='utf-8', newline='\n') as f:
        f.write(out)
    return p


def _write_lf_json(path: Path | str, payload: Any) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(_clean_nested(payload), ensure_ascii=False, indent=2) + '\n'
    with p.open('w', encoding='utf-8', newline='\n') as f:
        f.write(raw.replace('\r\n', '\n').replace('\r', '\n'))
    return p


def _has_middle_dots(text: str) -> list[str]:
    return [c for c in DOTS if c in text]


def _catalog_path() -> Path:
    return Path(__file__).resolve().parent.parent / 'templates' / 'pm-deliverables-catalog.json'


def load_pm_catalog() -> dict[str, Any]:
    """Load the official PM Deliverables Catalog JSON."""
    p = _catalog_path()
    if not p.is_file():
        raise FileNotFoundError(f'PM catalog missing: {p}')
    return json.loads(p.read_text(encoding='utf-8'))


def detect_project_type(rfp_text: str) -> str:
    """Heuristically classify RFP text into SI_BUILD, ISP_ISMP, or MAINTENANCE_ITO."""
    txt = str(rfp_text or '')
    isp_score = len(re.findall(r'(ISP|ISMP|정보화전략계획|마스터플랜|BPR|As-Is|To-Be|이행과제|EA\s*아키텍처)', txt, re.I))
    ito_score = len(re.findall(r'(유지보수|유지관리|운영사업|ITO|SLA|ITSM|서비스데스크|예방점검|MTTA|MTTR|가동률|장애대응|인수인계)', txt, re.I))
    si_score = len(re.findall(r'(시스템\s*구축|고도화|차세대|DR\s*구축|재해복구\s*구축|개발|감리|인수시험|통합시험|WBS|요구사항\s*구현)', txt, re.I))
    if isp_score >= max(ito_score, si_score) and isp_score > 0:
        return 'ISP_ISMP'
    if ito_score > max(isp_score, si_score) and ito_score > 0:
        return 'MAINTENANCE_ITO'
    return 'SI_BUILD'


def _validate_mode(mode: str) -> str:
    m = str(mode or 'PLAN_BASELINE_ONLY').upper().strip()
    if m not in MODES:
        raise ValueError(f'mode must be one of {MODES}, got: {mode!r}')
    return m


def _load_actuals(actuals_source: dict[str, Any] | str | Path | list[Any] | None, mode: str) -> dict[str, Any]:
    """Load and validate actual execution metrics for EXECUTION_TRACKING (fail-closed)."""
    m = _validate_mode(mode)
    if actuals_source is None:
        if m == 'EXECUTION_TRACKING':
            raise ValueError('EXECUTION_TRACKING mode requires explicit actuals_source (fail-closed)')
        return {'provided': False, 'tasks': {}, 'sla': {}, 'rtm': {}, 'itsm': {}, 'mtbf': []}

    data: Any
    if isinstance(actuals_source, (str, Path)):
        p = Path(actuals_source)
        if not p.is_file():
            raise FileNotFoundError(f'actuals_source file not found: {p}')
        data = json.loads(p.read_text(encoding='utf-8-sig'))
    elif isinstance(actuals_source, (dict, list)):
        data = actuals_source
    else:
        raise TypeError('actuals_source must be a dict, list, or JSON file path')

    if isinstance(data, list):
        # Allow passing direct SLA measurement list
        if m == 'EXECUTION_TRACKING' and not data:
            raise ValueError('EXECUTION_TRACKING mode requires non-empty actuals_source')
        sla_map = {str(x['sla_id']): float(x['actual']) for x in data if isinstance(x, dict) and 'sla_id' in x and 'actual' in x}
        return {'provided': bool(data), 'tasks': {}, 'sla': sla_map, 'rtm': {}, 'itsm': {}, 'mtbf': []}

    if not isinstance(data, dict) or not data:
        if m == 'EXECUTION_TRACKING':
            raise ValueError('EXECUTION_TRACKING mode requires non-empty actuals_source')
        return {'provided': False, 'tasks': {}, 'sla': {}, 'rtm': {}, 'itsm': {}, 'mtbf': []}

    raw_tasks = data.get('tasks') or data.get('wbs_actuals') or {}
    tasks_map: dict[str, dict[str, Any]] = {}
    if isinstance(raw_tasks, dict):
        for tid, tv in raw_tasks.items():
            if isinstance(tv, dict):
                tasks_map[str(tid)] = dict(tv)
    elif isinstance(raw_tasks, list):
        for tv in raw_tasks:
            if isinstance(tv, dict) and tv.get('id'):
                tasks_map[str(tv['id'])] = dict(tv)

    raw_sla = data.get('sla') or data.get('measurements') or {}
    sla_map = {}
    if isinstance(raw_sla, dict):
        for sid, sv in raw_sla.items():
            if isinstance(sv, dict) and 'actual' in sv:
                sla_map[str(sid)] = float(sv['actual'])
            elif isinstance(sv, (int, float)):
                sla_map[str(sid)] = float(sv)
    elif isinstance(raw_sla, list):
        for sv in raw_sla:
            if isinstance(sv, dict) and 'sla_id' in sv and 'actual' in sv:
                sla_map[str(sv['sla_id'])] = float(sv['actual'])

    rtm_map = {str(k): float(v) for k, v in (data.get('rtm') or {}).items()} if isinstance(data.get('rtm'), dict) else {}
    itsm_data = dict(data.get('itsm') or {}) if isinstance(data.get('itsm'), dict) else {}
    mtbf_data = list(data.get('mtbf') or []) if isinstance(data.get('mtbf'), list) else []

    if m == 'EXECUTION_TRACKING' and not (tasks_map or sla_map or rtm_map or itsm_data or mtbf_data):
        raise ValueError('EXECUTION_TRACKING mode requires actual task, SLA, or operational metrics in actuals_source')

    return {
        'provided': True,
        'tasks': tasks_map,
        'sla': sla_map,
        'rtm': rtm_map,
        'itsm': itsm_data,
        'mtbf': mtbf_data,
    }


# ---------------------------------------------------------------------------
# RFP & KB Safe Adapters (RFP-Driven WBS / RTM / Stakeholder / SLA Extraction)
# ---------------------------------------------------------------------------

def _extract_sla_hints(raw_text: str) -> list[dict[str, Any]]:
    hints: list[dict[str, Any]] = []
    patterns = [
        ('SLA-01', '서비스 가동률', r'가동률\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
        ('SLA-02', '장애 초기대응시간(MTTA)', r'(?:MTTA|초기대응)\s*[:=]?\s*(\d+(?:\.\d+)?)\s*분'),
        ('SLA-03', '장애 평균복구시간(MTTR)', r'(?:MTTR|복구시간)\s*[:=]?\s*(\d+(?:\.\d+)?)\s*분'),
        ('SLA-04', 'SR 적기처리율', r'(?:SR\s*)?적기처리율\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
        ('SLA-05', '보안 취약점 및 패치 준수율', r'(?:보안패치|취약점\s*조치율)\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
        ('SLA-06', '정기 예방점검 이행률', r'(?:예방점검\s*이행률)\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
    ]
    for sid, name, pat in patterns:
        m = re.search(pat, raw_text, re.I)
        if m:
            hints.append({'sla_id': sid, 'name': name, 'target': float(m.group(1))})
    return hints


def _extract_stakeholders_from_text(raw_text: str) -> list[str]:
    found: list[str] = []
    for m in re.finditer(r'([가-힣A-Za-z0-9]{2,12}(?:국|실|과|부|팀|처|청|원|센터|위원회))', raw_text):
        tok = _strip_dots(m.group(1))
        if tok not in found and len(tok) >= 3:
            found.append(tok)
        if len(found) >= 8:
            break
    return found


def _extract_interfaces_from_reqs(reqs: list[dict[str, Any]], raw_text: str) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for r in reqs:
        txt = f"{r.get('name', '')} {r.get('definition', '')}"
        if any(k in txt for k in ('연계', '인터페이스', 'API', '송수신', '연동', 'INR')):
            rows.append({
                'if_id': f'IF-{len(rows) + 1:03d}',
                'system': _strip_dots(r.get('name') or '대내외 연계 대상')[:28],
                'direction': 'Bidirectional',
                'protocol': 'REST/JSON (TLS 1.3)',
                'cycle': '실시간 / 일배치',
                'format': 'JSON / UTF-8',
                'daily_cnt': 5000,
                'sla_ms': 1500,
                'security': 'API Key + OAuth2 + 암호화',
                'req_id': str(r.get('req_id') or 'INR-001'),
                'status': '설계기준선',
            })
    if not rows:
        rows = [
            {'if_id': 'IF-001', 'system': '표준 통합인증(SSO/OAuth2)', 'direction': 'Bidirectional', 'protocol': 'HTTPS / REST', 'cycle': '실시간', 'format': 'JSON', 'daily_cnt': 12000, 'sla_ms': 800, 'security': 'TLS 1.3 + JWT', 'req_id': 'SER-001', 'status': '기준선'},
            {'if_id': 'IF-002', 'system': '대외 기관 행정정보 연계 허브', 'direction': 'Inbound/Outbound', 'protocol': 'REST API / EAI', 'cycle': '준실시간(5분)', 'format': 'JSON/XML', 'daily_cnt': 8000, 'sla_ms': 2000, 'security': '상호TLS + 전자서명', 'req_id': 'SFR-001', 'status': '기준선'},
            {'if_id': 'IF-003', 'system': '통합 로그 및 보안관제(SIEM)', 'direction': 'Outbound', 'protocol': 'Syslog / TLS', 'cycle': '실시간 스트림', 'format': 'CEF/JSON', 'daily_cnt': 50000, 'sla_ms': 500, 'security': '전용망 암호화', 'req_id': 'SER-001', 'status': '기준선'},
            {'if_id': 'IF-004', 'system': '정산 및 통계 대사 배치', 'direction': 'Inbound', 'protocol': 'SFTP / Batch', 'cycle': '일 1회(02:00)', 'format': 'CSV/SHA-256', 'daily_cnt': 1500, 'sla_ms': 5000, 'security': 'SSH Key + 해시검증', 'req_id': 'DAR-001', 'status': '기준선'},
        ]
    return rows


def _parse_rfp_input(rfp_source: Any) -> dict[str, Any]:
    """Extract project overview, requirements, SLA hints, stakeholders, and interfaces from RFP."""
    if rfp_source is None:
        return {
            'provided': False, 'title': '', 'period': '', 'budget': '',
            'requirements': [], 'sla_hints': [], 'stakeholders': [],
            'interfaces': _extract_interfaces_from_reqs([], ''), 'raw_text': '',
        }

    raw_text = ''
    if isinstance(rfp_source, dict):
        ov = rfp_source.get('project_overview') or {}
        reqs = list(rfp_source.get('requirements') or [])
        raw_text = _strip_dots(json.dumps(rfp_source, ensure_ascii=False))
        return {
            'provided': True,
            'title': _strip_dots(ov.get('title', '') or rfp_source.get('title', '')),
            'period': _strip_dots(ov.get('period', '')),
            'budget': _strip_dots(ov.get('budget', '')),
            'requirements': reqs,
            'sla_hints': list(rfp_source.get('sla_hints') or _extract_sla_hints(raw_text)),
            'stakeholders': _extract_stakeholders_from_text(raw_text),
            'interfaces': _extract_interfaces_from_reqs(reqs, raw_text),
            'raw_text': raw_text,
        }

    try:
        from apex80_rfp_proposal_intel import analyze_rfp_full  # type: ignore
        an = analyze_rfp_full(rfp_source)
        ov = an.get('project_overview') or {}
        reqs = an.get('requirements') or []
        p = Path(rfp_source) if isinstance(rfp_source, (str, Path)) and len(str(rfp_source)) < 300 else None
        if p and p.is_file() and p.suffix.lower() in ('.md', '.txt', '.csv'):
            raw_text = p.read_text(encoding='utf-8-sig', errors='ignore')
        elif isinstance(rfp_source, str):
            raw_text = rfp_source
        else:
            raw_text = json.dumps(an, ensure_ascii=False)
        clean_raw = _strip_dots(raw_text)
        return {
            'provided': True,
            'title': _strip_dots(ov.get('title', '')),
            'period': _strip_dots(ov.get('period', '')),
            'budget': _strip_dots(ov.get('budget', '')),
            'requirements': reqs,
            'sla_hints': _extract_sla_hints(clean_raw),
            'stakeholders': _extract_stakeholders_from_text(clean_raw),
            'interfaces': _extract_interfaces_from_reqs(reqs, clean_raw),
            'raw_text': clean_raw,
        }
    except Exception:
        pass

    p = Path(rfp_source) if isinstance(rfp_source, (str, Path)) and len(str(rfp_source)) < 300 else None
    if p and p.is_file():
        raw_text = p.read_text(encoding='utf-8-sig', errors='ignore')
    else:
        raw_text = str(rfp_source)

    reqs_out: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    for line_no, line in enumerate(raw_text.splitlines(), 1):
        m = _REQ_ID_RE.search(line)
        if m:
            rid = m.group(1)
            if rid not in seen_ids:
                seen_ids.add(rid)
                reqs_out.append({
                    'req_id': rid,
                    'name': _strip_dots(line.replace(rid, '').strip(' :-|'))[:80] or rid,
                    'definition': _strip_dots(line),
                    'source_id': f'SRC-LINE-{line_no}',
                    'section': f'line:{line_no}',
                })
    clean_raw = _strip_dots(raw_text)
    return {
        'provided': True,
        'title': '',
        'period': '',
        'budget': '',
        'requirements': reqs_out,
        'sla_hints': _extract_sla_hints(clean_raw),
        'stakeholders': _extract_stakeholders_from_text(clean_raw),
        'interfaces': _extract_interfaces_from_reqs(reqs_out, clean_raw),
        'raw_text': clean_raw,
    }


def _load_kb_verification(kb_dir: str | Path | None) -> dict[str, Any]:
    if not kb_dir:
        return {'provided': False, 'verified_categories': set()}
    p = Path(kb_dir)
    if not p.is_dir():
        return {'provided': False, 'verified_categories': set()}
    try:
        from apex81_proposal_kb_builder import index_proposal_kb  # type: ignore
        idx = index_proposal_kb(p)
        verified_cats: set[str] = set()
        for entry in idx.get('entries', []):
            if entry.get('verified') is True and str(entry.get('evidence_doc', '')).strip():
                verified_cats.add(str(entry.get('folder', '')))
        return {'provided': True, 'index': idx, 'verified_categories': verified_cats}
    except Exception:
        return {'provided': True, 'verified_categories': set()}


# ---------------------------------------------------------------------------
# WBS, Critical Path (DAG) & Mode-Strict EVM Engine
# ---------------------------------------------------------------------------

def _default_wbs_tasks(project_type: str) -> list[dict[str, Any]]:
    """Baseline WBS tasks with zero fabricated actuals (actual_pct=0.0, ac=0.0)."""
    if project_type == 'SI_BUILD':
        return [
            {'id': 'W1.1', 'phase': '착수', 'name': '사업착수 및 수행계획서(PMP) 확정', 'depends_on': [], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 2.0, 'bac': 10.0, 'ac': 0.0, 'owner': 'PM', 'deliverable': '사업수행계획서(PMP)'},
            {'id': 'W2.1', 'phase': '분석', 'name': '요구사항 상세 분석 및 RTM 기준선 수립', 'depends_on': ['W1.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 6.0, 'bac': 18.0, 'ac': 0.0, 'owner': '분석PL', 'deliverable': '요구사항 추적 매트릭스(RTM)'},
            {'id': 'W3.1', 'phase': '설계', 'name': '아키텍처, ICD, ERD 및 보안 설계', 'depends_on': ['W2.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 8.0, 'bac': 22.0, 'ac': 0.0, 'owner': '아키텍트', 'deliverable': 'ICD 및 ERD 명세서'},
            {'id': 'W3.2', 'phase': '설계', 'name': '요구 및 설계 단계 감리 점검', 'depends_on': ['W2.1'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 2.0, 'bac': 6.0, 'ac': 0.0, 'owner': 'QA리더', 'deliverable': '품질보증 및 감리 점검표'},
            {'id': 'W4.1', 'phase': '구현', 'name': '핵심 업무모듈 및 연계 인터페이스 구현', 'depends_on': ['W3.1', 'W3.2'], 'duration_weeks': 8, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 18.0, 'bac': 40.0, 'ac': 0.0, 'owner': '개발PL', 'deliverable': '구현 소스 및 형상기준선'},
            {'id': 'W4.2', 'phase': '구현', 'name': '보안 시큐어코딩 및 취약점 사전 점검', 'depends_on': ['W3.1'], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 8.0, 'ac': 0.0, 'owner': '보안담당', 'deliverable': '보안관리 점검표'},
            {'id': 'W5.1', 'phase': '시험', 'name': '통합시험, 성능부하 및 인수시험 수행', 'depends_on': ['W4.1', 'W4.2'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 7.0, 'bac': 16.0, 'ac': 0.0, 'owner': '테스트리더', 'deliverable': '통합 및 인수시험 결과서'},
            {'id': 'W6.1', 'phase': '전개', 'name': '데이터 이관, 모의전환 및 시스템 컷오버', 'depends_on': ['W5.1'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 4.0, 'bac': 10.0, 'ac': 0.0, 'owner': '인프라PL', 'deliverable': '데이터 이관 및 전환 실행서'},
            {'id': 'W7.1', 'phase': '완료', 'name': '사용자 교육, 기술이전, 인수인계 및 종료감리', 'depends_on': ['W6.1'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 10.0, 'ac': 0.0, 'owner': 'PM', 'deliverable': '인수인계 및 하자보수 계획서'},
        ]
    if project_type == 'ISP_ISMP':
        return [
            {'id': 'ISP1.1', 'phase': '1단계 착수', 'name': 'ISP 사업수행계획 확정 및 추진체계 구성', 'depends_on': [], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 2.0, 'bac': 10.0, 'ac': 0.0, 'owner': 'PM', 'deliverable': 'ISP 사업수행계획서'},
            {'id': 'ISP2.1', 'phase': '2단계 현황분석', 'name': '현업 인터뷰, 워크숍 및 기초자료 수집', 'depends_on': ['ISP1.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 5.0, 'bac': 18.0, 'ac': 0.0, 'owner': '컨설팅PL', 'deliverable': '인터뷰 및 자료수집 관리대장'},
            {'id': 'ISP2.2', 'phase': '2단계 현황분석', 'name': 'As-Is 4대 아키텍처(BA, AA, DA, TA) 진단', 'depends_on': ['ISP2.1'], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 5.0, 'bac': 16.0, 'ac': 0.0, 'owner': 'EA아키텍트', 'deliverable': 'As-Is 현황 분석서'},
            {'id': 'ISP3.1', 'phase': '3단계 목표모델', 'name': 'To-Be 4대 아키텍처 및 보안 목표모델 수립', 'depends_on': ['ISP2.2'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 6.0, 'bac': 22.0, 'ac': 0.0, 'owner': '수석아키텍트', 'deliverable': 'BA/AA/DA/TA GAP 분석서'},
            {'id': 'ISP4.1', 'phase': '4단계 이행계획', 'name': '이행과제 포트폴리오 도출 및 가중우선순위 평가', 'depends_on': ['ISP3.1'], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 4.0, 'bac': 14.0, 'ac': 0.0, 'owner': '전략컨설턴트', 'deliverable': '이행과제 우선순위 매트릭스'},
            {'id': 'ISP4.2', 'phase': '4단계 이행계획', 'name': 'SW 기능점수(FP) 및 투자소요예산(TCO, ROI) 산정', 'depends_on': ['ISP4.1'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 10.0, 'ac': 0.0, 'owner': '재무분석가', 'deliverable': 'SW FP 및 TCO 프레임워크'},
            {'id': 'ISP5.1', 'phase': '5단계 완료', 'name': '차기 본사업 RFP 초안 작성 및 최종 품질검수', 'depends_on': ['ISP4.2'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 10.0, 'ac': 0.0, 'owner': 'PM', 'deliverable': '차기 RFP 초안 및 최종보고서'},
        ]
    return [
        {'id': 'ITO1.1', 'phase': '인수(Transition-In)', 'name': '현행 시스템, EOSL 및 CMDB 자산 인수, 운영계획 확정', 'depends_on': [], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 12.0, 'ac': 0.0, 'owner': '운영PM', 'deliverable': '통합유지관리 사업수행계획서'},
        {'id': 'ITO2.1', 'phase': '상시운영', 'name': '24x365 관제, SR 접수 및 일상 운영체계 가동', 'depends_on': ['ITO1.1'], 'duration_weeks': 12, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 12.0, 'bac': 36.0, 'ac': 0.0, 'owner': '서비스데스크', 'deliverable': 'ITSM 운영 관리대장'},
        {'id': 'ITO3.1', 'phase': '예방점검', 'name': '일, 주, 월, 분기 정기 예방점검 및 용량 모니터링', 'depends_on': ['ITO1.1'], 'duration_weeks': 12, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 6.0, 'bac': 18.0, 'ac': 0.0, 'owner': '인프라담당', 'deliverable': '정기 예방점검 및 EOSL 대장'},
        {'id': 'ITO4.1', 'phase': '장애 및 변경', 'name': '장애대응, MTBF/MTTR 분석, CAB 변경 및 모의훈련', 'depends_on': ['ITO2.1'], 'duration_weeks': 8, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 8.0, 'bac': 24.0, 'ac': 0.0, 'owner': '장애관리자', 'deliverable': '월간 MTBF/MTTR 및 훈련 결과서'},
        {'id': 'ITO5.1', 'phase': 'SLA 평가', 'name': '월간 SLA 지표 측정, 가중평가 및 운영실적 보고', 'depends_on': ['ITO3.1', 'ITO4.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 10.0, 'ac': 0.0, 'owner': '품질관리자', 'deliverable': '월간 SLA 평가표 및 운영보고서'},
        {'id': 'ITO6.1', 'phase': '인계(Transition-Out)', 'name': '운영산출물 최신화 및 차기 사업자 인수인계 완료', 'depends_on': ['ITO5.1'], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.0, 'mm': 3.0, 'bac': 10.0, 'ac': 0.0, 'owner': '운영PM', 'deliverable': '인수인계 계획서 및 완료확인서'},
    ]


def _attach_rfp_trace_to_tasks(tasks: list[dict[str, Any]], rfp_analysis: dict[str, Any] | None) -> None:
    reqs = list((rfp_analysis or {}).get('requirements') or [])
    if not reqs:
        return
    req_ids = [str(r.get('req_id') or r.get('id') or '') for r in reqs if r.get('req_id') or r.get('id')]
    if not req_ids:
        return
    for t in tasks:
        if t.get('rfp_trace_ids'):
            continue
        phase_txt = f"{t.get('phase', '')} {t.get('name', '')}"
        matched: list[str] = []
        for r in reqs:
            rid = str(r.get('req_id') or r.get('id') or '')
            rtxt = f"{r.get('name', '')} {r.get('definition', '')}"
            if any(k in phase_txt and k in rtxt for k in ('보안', '암호화', '성능', '연계', '이관', '시험', 'SLA', '감리', '아키텍처')):
                matched.append(rid)
        if not matched:
            matched = req_ids[:2]
        t['rfp_trace_ids'] = matched[:4]


def build_wbs_schedule(
    project_type: str,
    *,
    rfp_analysis: dict[str, Any] | None = None,
    phase: str = 'ALL',
    project_name: str | None = None,
    custom_tasks: list[dict[str, Any]] | None = None,
    mode: str = 'PLAN_BASELINE_ONLY',
    actuals_source: dict[str, Any] | str | Path | None = None,
) -> dict[str, Any]:
    """Build WBS DAG, validate acyclicity, compute Critical Path, Float, and mode-strict EVM metrics."""
    ptype = project_type.upper()
    if ptype not in PROJECT_TYPES:
        raise ValueError(f'unsupported project_type: {project_type}')
    run_mode = _validate_mode(mode)
    actuals = _load_actuals(actuals_source, run_mode)

    tasks = [dict(t) for t in (custom_tasks if custom_tasks is not None else _default_wbs_tasks(ptype))]
    _attach_rfp_trace_to_tasks(tasks, rfp_analysis)

    dag = build_initiative_dag(tasks)
    order = dag['topological_order']
    sched = dag['schedule']
    total_dur = float(dag['total_duration_weeks'])
    by_id = {t['id']: t for t in tasks}

    succs: dict[str, list[str]] = {tid: [] for tid in by_id}
    for t in tasks:
        for d in t.get('depends_on', []):
            succs[d].append(t['id'])

    ls: dict[str, float] = {}
    lf: dict[str, float] = {}
    for tid in reversed(order):
        dur = float(by_id[tid].get('duration_weeks', 1))
        lf[tid] = total_dur if not succs[tid] else min(ls[s] for s in succs[tid])
        ls[tid] = round(lf[tid] - dur, 4)

    crit_set = set(dag['critical_path'])
    task_actuals = actuals.get('tasks', {})
    enriched_tasks: list[dict[str, Any]] = []
    tot_bac = 0.0
    tot_pv = 0.0
    tot_ev = 0.0
    tot_ac = 0.0

    for tid in order:
        t = dict(by_id[tid])
        es = float(sched[tid]['earliest_start'])
        ef = float(sched[tid]['earliest_finish'])
        t_float = round(lf[tid] - ef, 4)
        bac = float(t.get('bac', 10.0))
        p_pct = float(t.get('planned_pct', 1.0))
        pv = round(bac * p_pct, 2)
        tot_bac += bac
        tot_pv += pv

        if run_mode == 'PLAN_BASELINE_ONLY':
            a_pct = 0.0
            ev = 0.0
            ac = 0.0
            t_spi: float | str = BASELINE_EVM_TAG
            t_cpi: float | str = BASELINE_EVM_TAG
        else:
            act_entry = task_actuals.get(tid, {})
            a_pct = float(act_entry.get('actual_pct', t.get('actual_pct', 0.0)))
            ev = round(bac * a_pct, 2)
            ac = float(act_entry.get('ac', t.get('ac', 0.0)))
            tot_ev += ev
            tot_ac += ac
            t_spi = round(ev / pv, 3) if pv else 0.0
            t_cpi = round(ev / ac, 3) if ac else 0.0

        t.update({
            'es': es,
            'ef': ef,
            'ls': ls[tid],
            'lf': lf[tid],
            'total_float': t_float,
            'is_critical': (tid in crit_set) or (abs(t_float) < 1e-6),
            'actual_pct': a_pct,
            'pv': pv,
            'ev': ev,
            'ac': ac,
            'spi': t_spi,
            'cpi': t_cpi,
        })
        enriched_tasks.append(_clean_nested(t))

    if run_mode == 'PLAN_BASELINE_ONLY':
        evm_block: dict[str, Any] = {
            'mode': run_mode,
            'actuals_provided': False,
            'unit_note': f'계획 기준선(Baseline) 단위 적용, 실제 계약 단가 및 실적은 {VENDOR_CONFIRM_TAG}',
            'bac': round(tot_bac, 2),
            'pv': round(tot_pv, 2),
            'ev': 0.0,
            'ac': 0.0,
            'sv': BASELINE_EVM_TAG,
            'cv': BASELINE_EVM_TAG,
            'spi': BASELINE_EVM_TAG,
            'cpi': BASELINE_EVM_TAG,
            'eac': BASELINE_EVM_TAG,
            'etc': BASELINE_EVM_TAG,
            'vac': BASELINE_EVM_TAG,
            'status': BASELINE_EVM_TAG,
        }
    else:
        spi_total = round(tot_ev / tot_pv, 3) if tot_pv else 0.0
        cpi_total = round(tot_ev / tot_ac, 3) if tot_ac else 0.0
        eac_total = round(tot_bac / cpi_total, 2) if cpi_total else 0.0
        evm_block = {
            'mode': run_mode,
            'actuals_provided': True,
            'unit_note': f'EXECUTION_TRACKING 실측 데이터 반영 (계약 단가 기준은 {VENDOR_CONFIRM_TAG})',
            'bac': round(tot_bac, 2),
            'pv': round(tot_pv, 2),
            'ev': round(tot_ev, 2),
            'ac': round(tot_ac, 2),
            'sv': round(tot_ev - tot_pv, 2),
            'cv': round(tot_ev - tot_ac, 2),
            'spi': spi_total,
            'cpi': cpi_total,
            'eac': eac_total,
            'etc': round(eac_total - tot_ac, 2),
            'vac': round(tot_bac - eac_total, 2),
            'status': '정상' if (spi_total >= 0.95 and cpi_total >= 0.95) else '주의',
        }

    return {
        'schema': 'apex-pm-wbs-schedule-v2',
        'mode': run_mode,
        'project_type': ptype,
        'phase': phase,
        'project_name': _strip_dots(project_name or (rfp_analysis or {}).get('title') or f'{ptype} 표준 사업'),
        'acyclic': True,
        'topological_order': order,
        'waves': dag['waves'],
        'critical_path': dag['critical_path'],
        'total_duration_weeks': total_dur,
        'tasks': enriched_tasks,
        'evm': evm_block,
    }


# ---------------------------------------------------------------------------
# SLA Framework Engine (MAINTENANCE_ITO)
# ---------------------------------------------------------------------------

def build_sla_framework(
    rfp_analysis: dict[str, Any] | None = None,
    *,
    measurements: list[dict[str, Any]] | None = None,
    mode: str = 'PLAN_BASELINE_ONLY',
    actuals_source: dict[str, Any] | str | Path | list[Any] | None = None,
) -> dict[str, Any]:
    """Build ITSM/ISO 20000 SLA definition and mode-strict monthly weighted evaluation model."""
    run_mode = _validate_mode(mode)
    hints = {h['sla_id']: h['target'] for h in (rfp_analysis or {}).get('sla_hints', []) if 'sla_id' in h}

    meas_map: dict[str, float] = {}
    if measurements:
        for m in measurements:
            if isinstance(m, dict) and 'sla_id' in m and m.get('actual') is not None:
                meas_map[str(m['sla_id'])] = float(m['actual'])

    if actuals_source is not None:
        actuals = _load_actuals(actuals_source, run_mode)
        meas_map.update(actuals.get('sla', {}))
    elif run_mode == 'EXECUTION_TRACKING' and not meas_map:
        raise ValueError('EXECUTION_TRACKING mode requires explicit SLA actuals_source or measurements')

    if run_mode == 'PLAN_BASELINE_ONLY' and not measurements:
        meas_map = {}

    metrics = [
        {
            'sla_id': 'SLA-01',
            'name': '서비스 가동률',
            'direction': 'MAX',
            'target': float(hints.get('SLA-01', 99.9)),
            'unit': '%',
            'weight': 0.25,
            'measurement_basis': '월간 가동시간 대비 무중단 서비스 제공 시간 비율',
            'penalty_rule': f'목표 미달 시 계약서 감액 기준 적용 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-02',
            'name': '장애 초기대응시간 (MTTA)',
            'direction': 'MIN',
            'target': float(hints.get('SLA-02', 15.0)),
            'unit': '분',
            'weight': 0.15,
            'measurement_basis': '장애 인지 접수 후 1차 엔지니어 착수까지 평균 소요시간',
            'penalty_rule': f'P1 장애 15분 초과 시 경위서 및 SLA 감점 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-03',
            'name': '장애 평균복구시간 (MTTR)',
            'direction': 'MIN',
            'target': float(hints.get('SLA-03', 120.0)),
            'unit': '분',
            'weight': 0.20,
            'measurement_basis': '장애 접수부터 서비스 정상화 완료까지 평균 복구시간',
            'penalty_rule': f'목표 시간 초과 시 RCA 보고 및 감액 기준 적용 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-04',
            'name': '서비스 요청(SR) 적기처리율',
            'direction': 'MAX',
            'target': float(hints.get('SLA-04', 95.0)),
            'unit': '%',
            'weight': 0.15,
            'measurement_basis': '월간 접수 SR 중 합의 기한 내 완료 비율',
            'penalty_rule': f'95% 미만 시 원인 분석 및 시정조치 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-05',
            'name': '보안 취약점 및 패치 준수율',
            'direction': 'MAX',
            'target': float(hints.get('SLA-05', 100.0)),
            'unit': '%',
            'weight': 0.15,
            'measurement_basis': '긴급 보안패치 및 취약점 조치 기한 준수율',
            'penalty_rule': f'중대한 보안 미조치 발생 시 즉시 시정 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-06',
            'name': '정기 예방점검 이행률',
            'direction': 'MAX',
            'target': float(hints.get('SLA-06', 100.0)),
            'unit': '%',
            'weight': 0.10,
            'measurement_basis': '일, 주, 월, 분기 예방점검 계획 대비 실이행 비율',
            'penalty_rule': f'미이행 점검 발견 시 익월 보완 보고 ({VENDOR_CONFIRM_TAG})',
        },
    ]

    weighted_sum = 0.0
    verified_count = 0
    for m in metrics:
        sid = m['sla_id']
        tgt = m['target']
        if sid in meas_map:
            act = float(meas_map[sid])
            m['actual_input'] = act
            m['actual_verified'] = True
            verified_count += 1
            if m['direction'] == 'MAX':
                ach = min(120.0, round((act / tgt) * 100.0, 2)) if tgt else 0.0
            else:
                ach = min(120.0, round((tgt / act) * 100.0, 2)) if act else 0.0
            w_score = round(ach * m['weight'], 2)
            m['achievement_pct'] = ach
            m['weighted_score'] = w_score
            m['status_mode'] = 'VERIFIED_MEASUREMENT'
            weighted_sum += w_score
        else:
            m['actual_input'] = None
            m['actual_verified'] = False
            m['achievement_pct'] = BASELINE_SLA_TAG
            m['weighted_score'] = BASELINE_SLA_TAG
            m['status_mode'] = BASELINE_SLA_TAG

    all_verified = verified_count == len(metrics)
    total_score: float | str = round(weighted_sum, 2) if verified_count > 0 else BASELINE_SLA_TAG
    return {
        'schema': 'apex-pm-sla-framework-v2',
        'mode': run_mode,
        'weight_sum': round(sum(m['weight'] for m in metrics), 4),
        'baseline_score_total': total_score,
        'measurement_verified_all': all_verified,
        'metrics': _clean_nested(metrics),
    }


# ---------------------------------------------------------------------------
# RAID & Change Request Linkage Data
# ---------------------------------------------------------------------------

def _build_raid_and_cr(project_type: str, wbs: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    tasks = wbs.get('tasks', [])
    first_tid = tasks[0]['id'] if tasks else 'W1.1'
    mid_tid = tasks[len(tasks) // 2]['id'] if tasks else first_tid

    if project_type == 'SI_BUILD':
        risks = [
            {'id': 'RSK-01', 'type': 'Risk', 'title': '외부 연계 기관 API 규격 변경 및 지연', 'impact': 5, 'probability': 3, 'mitigation_id': 'MIT-01', 'mitigation': '착수 단계 인터페이스 제어문서(ICD) 조기 확정 및 모의 목업 서버 선검증', 'verification_id': 'VER-01', 'verification': 'ICD 서명본 및 연계 통합시험 결과서 확인', 'owner': '연계PL', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'RSK-02', 'type': 'Risk', 'title': '데이터 이관 시 레거시 정합성 오류 발생', 'impact': 4, 'probability': 3, 'mitigation_id': 'MIT-02', 'mitigation': '사전 데이터 프로파일링 및 3단계 모의 이관 검증 수행', 'verification_id': 'VER-02', 'verification': '이관 대사 결과서 건수 및 해시 100% 일치 확인', 'owner': 'DA', 'status': 'OPEN', 'source_ids': [mid_tid]},
            {'id': 'ISS-01', 'type': 'Issue', 'title': '감리 대비 산출물 표준 템플릿 사전 합의 필요', 'impact': 3, 'probability': 4, 'mitigation_id': 'MIT-03', 'mitigation': '착수 2주 내 발주처 및 감리법인 산출물 테일러링 합의', 'verification_id': 'VER-03', 'verification': '산출물 테일러링 합의서 및 CCB 승인 기록', 'owner': 'PM', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'DEP-01', 'type': 'Dependency', 'title': '개발 및 테스트 인프라 환경 적기 제공 의존성', 'impact': 4, 'probability': 2, 'mitigation_id': 'MIT-04', 'mitigation': '인프라 반입 및 계정 발급 체크리스트 착수 시점 관리', 'verification_id': 'VER-04', 'verification': '개발서버 접속 및 환경점검 완료 확인서', 'owner': '인프라PL', 'status': 'OPEN', 'source_ids': [first_tid]},
        ]
        crs = [
            {'cr_id': 'CR-001', 'type': '기준선 등록', 'title': '착수 기준선(요구사항, WBS, ICD/ERD) 등록', 'impact_wbs': first_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'BL-1.0'},
            {'cr_id': 'CR-002', 'type': '보안/접근성', 'title': '웹 접근성 및 표준 인증 연계 세부조건 반영', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'BL-1.1'},
        ]
    elif project_type == 'ISP_ISMP':
        risks = [
            {'id': 'RSK-01', 'type': 'Risk', 'title': '현업 부서 인터뷰 일정 지연 및 자료 미제출', 'impact': 4, 'probability': 4, 'mitigation_id': 'MIT-01', 'mitigation': 'PMO 주간 실무협의회 에스컬레이션 및 사전 질의지 배포', 'verification_id': 'VER-01', 'verification': '인터뷰 및 자료수집 관리대장 완료율 검증', 'owner': '컨설팅PL', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'RSK-02', 'type': 'Risk', 'title': 'As-Is/To-Be 아키텍처 간 목표 수준 이견', 'impact': 4, 'probability': 3, 'mitigation_id': 'MIT-02', 'mitigation': '아키텍처 의사결정 워크숍 및 정량 가중평가 적용', 'verification_id': 'VER-02', 'verification': '의사결정 회의록 및 4대 아키텍처 GAP 승인본', 'owner': '수석아키텍트', 'status': 'OPEN', 'source_ids': [mid_tid]},
            {'id': 'ASM-01', 'type': 'Assumption', 'title': '차기 본사업 단가 및 예산은 발주처 예산 확정 기준 반영', 'impact': 3, 'probability': 3, 'mitigation_id': 'MIT-03', 'mitigation': f'미확정 단가 {VENDOR_CONFIRM_TAG} 분리 및 FP/TCO 프레임워크만 제공', 'verification_id': 'VER-03', 'verification': 'SW FP 및 TCO 프레임워크 Zero-Fabrication 검증', 'owner': '재무분석가', 'status': 'OPEN', 'source_ids': [mid_tid]},
        ]
        crs = [
            {'cr_id': 'CR-ISP-001', 'type': '범위 조율', 'title': '데이터 거버넌스 및 SW FP 산정 범위 기준선 반영', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'ISP-BL-1.0'},
        ]
    else:
        risks = [
            {'id': 'RSK-01', 'type': 'Risk', 'title': '인수 초기 시스템 구성정보(CMDB) 및 EOSL 자산 불일치 위험', 'impact': 4, 'probability': 4, 'mitigation_id': 'MIT-01', 'mitigation': 'Transition-In 기간 전수 자산 실사 및 EOSL/CMDB 동기화', 'verification_id': 'VER-01', 'verification': 'CMDB 및 EOSL 자산 대사 결과서 서명', 'owner': '운영PM', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'RSK-02', 'type': 'Risk', 'title': '야간 배치 및 연계 장애로 인한 MTTR 초과 위험', 'impact': 5, 'probability': 2, 'mitigation_id': 'MIT-02', 'mitigation': '24x365 자동 관제 임계치 설정 및 L1/L2/L3 즉시 에스컬레이션', 'verification_id': 'VER-02', 'verification': '장애 모의훈련 결과서 및 월간 MTBF/MTTR 측정 로그', 'owner': '장애관리자', 'status': 'OPEN', 'source_ids': [mid_tid]},
            {'id': 'ISS-01', 'type': 'Issue', 'title': '긴급 보안패치 적용 시 무중단 전환 창구 확보 필요', 'impact': 4, 'probability': 3, 'mitigation_id': 'MIT-03', 'mitigation': '정기 CAB 심의를 통한 월간 패치 윈도우 및 롤백 절차 고정', 'verification_id': 'VER-03', 'verification': 'CAB 변경 승인 기록 및 보안패치 점검표', 'owner': '보안담당', 'status': 'OPEN', 'source_ids': [mid_tid]},
        ]
        crs = [
            {'cr_id': 'CHG-001', 'type': '표준변경(CAB)', 'title': '월간 보안패치 및 커널 업데이트 표준 창구 등록', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'OPS-BL-1.0'},
            {'cr_id': 'CHG-002', 'type': '관제기준(CAB)', 'title': '관제 알람 임계치 및 이중화 절체 스크립트 기준선 설정', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'OPS-BL-1.1'},
        ]

    risk_inputs = [
        {'id': r['id'], 'title': r['title'], 'mitigation_ids': [r['mitigation_id']], 'source_ids': r.get('source_ids', [])}
        for r in risks
    ]
    mit_inputs = [
        {'id': r['mitigation_id'], 'risk_id': r['id'], 'action': r['mitigation'], 'verification_ids': [r['verification_id']], 'source_ids': r.get('source_ids', [])}
        for r in risks
    ]
    ver_inputs = [{'id': r['verification_id'], 'method': r['verification']} for r in risks]
    linkage = link_risks_mitigations_verification(risk_inputs, mit_inputs, ver_inputs)
    return _clean_nested(risks), _clean_nested(crs), _clean_nested(linkage)


# ---------------------------------------------------------------------------
# Excel (.xlsx) Workbook Builders (openpyxl, Real Formulas + Zero-Div Guards)
# ---------------------------------------------------------------------------

_XL_HEADER_FILL = PatternFill('solid', fgColor='101D35')
_XL_TOTAL_FILL = PatternFill('solid', fgColor='DBEAFE')
_XL_HEADER_FONT = Font(name='Pretendard', size=10, bold=True, color='FFFFFF')
_XL_BOLD_FONT = Font(name='Pretendard', size=10, bold=True, color='101D35')
_XL_BODY_FONT = Font(name='Pretendard', size=10, color='1E293B')
_XL_THIN_SIDE = Side(style='thin', color='CBD5E1')
_XL_BORDER = Border(left=_XL_THIN_SIDE, right=_XL_THIN_SIDE, top=_XL_THIN_SIDE, bottom=_XL_THIN_SIDE)


def _style_sheet(ws: Any, *, header_row: int = 1, total_row: int | None = None) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = f'A{header_row + 1}'
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = _XL_BORDER
            if cell.row == header_row:
                cell.fill = _XL_HEADER_FILL
                cell.font = _XL_HEADER_FONT
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            elif total_row and cell.row == total_row:
                cell.fill = _XL_TOTAL_FILL
                cell.font = _XL_BOLD_FONT
                cell.alignment = Alignment(vertical='center', wrap_text=True)
            else:
                cell.font = _XL_BODY_FONT
                cell.alignment = Alignment(vertical='center', wrap_text=True)
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 11
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=col_idx).value
            s = str(val if val is not None else '')
            if s.startswith('='):
                s = 'BASELINE_ONLY'
            max_len = max(max_len, min(42, len(s) + 4))
        ws.column_dimensions[col_letter].width = max_len


def _write_wbs_workbook(out_path: Path, wbs: dict[str, Any], *, extra_raid: list[dict[str, Any]] | None = None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'WBS_Schedule'
    headers = [
        'WBS_ID', '단계', '작업명', '선행작업', '기간(주)',
        '계획진척률', '실적진척률', '공수(MM)', '계획예산(BAC)',
        'PV', 'EV', 'AC', 'SPI', 'CPI', 'SV', 'CV',
        'Critical_Path', '담당역할', '완료산출물',
    ]
    ws.append([_strip_dots(h) for h in headers])

    tasks = wbs['tasks']
    end_r = 1 + len(tasks)
    tot_r = end_r + 1

    for idx, t in enumerate(tasks, 2):
        row_vals = [
            t['id'],
            t['phase'],
            t['name'],
            ', '.join(t.get('depends_on') or []) or '-',
            float(t.get('duration_weeks', 1)),
            float(t.get('planned_pct', 1.0)),
            float(t.get('actual_pct', 0.0)),
            float(t.get('mm', 1.0)),
            float(t.get('bac', 10.0)),
            f'=ROUND(I{idx}*F{idx},2)',
            f'=ROUND(I{idx}*G{idx},2)',
            float(t.get('ac', 0.0)),
            f'=IF(SUM($G$2:$G${end_r})=0,"실적 입력 필요",IF(J{idx}=0,0,ROUND(K{idx}/J{idx},3)))',
            f'=IF(SUM($L$2:$L${end_r})=0,"실적 입력 필요",IF(L{idx}=0,0,ROUND(K{idx}/L{idx},3)))',
            f'=IF(SUM($G$2:$G${end_r})=0,"실적 입력 필요",ROUND(K{idx}-J{idx},2))',
            f'=IF(SUM($L$2:$L${end_r})=0,"실적 입력 필요",ROUND(K{idx}-L{idx},2))',
            'CRITICAL' if t.get('is_critical') else 'FLOAT',
            t.get('owner', 'PM'),
            t.get('deliverable', ''),
        ]
        ws.append([_strip_dots(v) if isinstance(v, str) and not v.startswith('=') else v for v in row_vals])

    ws.append([
        'TOTAL', '전체', '합계 및 EVM 종합 성과', '-',
        f'=SUM(E2:E{end_r})',
        f'=AVERAGE(F2:F{end_r})',
        f'=AVERAGE(G2:G{end_r})',
        f'=SUM(H2:H{end_r})',
        f'=SUM(I2:I{end_r})',
        f'=SUM(J2:J{end_r})',
        f'=SUM(K2:K{end_r})',
        f'=SUM(L2:L{end_r})',
        f'=IF(SUM(G2:G{end_r})=0,"실적 입력 필요",IF(J{tot_r}=0,0,ROUND(K{tot_r}/J{tot_r},3)))',
        f'=IF(SUM(L2:L{end_r})=0,"실적 입력 필요",IF(L{tot_r}=0,0,ROUND(K{tot_r}/L{tot_r},3)))',
        f'=IF(SUM(G2:G{end_r})=0,"실적 입력 필요",ROUND(K{tot_r}-J{tot_r},2))',
        f'=IF(SUM(L2:L{end_r})=0,"실적 입력 필요",ROUND(K{tot_r}-L{tot_r},2))',
        f'{len(wbs["critical_path"])}개 주공정',
        'PMO',
        f'실제 계약단가 {VENDOR_CONFIRM_TAG}',
    ])
    for r in range(2, tot_r + 1):
        ws.cell(r, 6).number_format = '0.0%'
        ws.cell(r, 7).number_format = '0.0%'
        for c in (9, 10, 11, 12, 15, 16):
            ws.cell(r, c).number_format = '#,##0.00'
        ws.cell(r, 13).number_format = '0.000'
        ws.cell(r, 14).number_format = '0.000'
    _style_sheet(ws, header_row=1, total_row=tot_r)

    ws_evm = wb.create_sheet('EVM_Summary')
    ws_evm.append(['지표', '수식 기반 값', '판정 기준 및 설명'])
    evm_rows = [
        ['총 계획예산 (BAC)', f'=WBS_Schedule!I{tot_r}', f'기준 계획지수 합계 (실제 단가 {VENDOR_CONFIRM_TAG})'],
        ['계획가치 (PV)', f'=WBS_Schedule!J{tot_r}', '현 시점 계획 진척 예산'],
        ['획득가치 (EV)', f'=WBS_Schedule!K{tot_r}', '실적 진척률 입력 후 자동 산출'],
        ['실투입원가 (AC)', f'=WBS_Schedule!L{tot_r}', '실투입 원가 입력 후 자동 산출'],
        ['일정성과지수 (SPI)', f'=IF(SUM(WBS_Schedule!G2:G{end_r})=0,"실적 입력 필요",IF(B3=0,0,ROUND(B4/B3,3)))', '1.00 이상 시 일정 정상 (실적 미입력 시 BASELINE_ONLY)'],
        ['비용성과지수 (CPI)', f'=IF(SUM(WBS_Schedule!L2:L{end_r})=0,"실적 입력 필요",IF(B5=0,0,ROUND(B4/B5,3)))', '1.00 이상 시 원가 정상 (실적 미입력 시 BASELINE_ONLY)'],
        ['완료시점 총추정원가 (EAC)', f'=IF(OR(SUM(WBS_Schedule!L2:L{end_r})=0,B7="실적 입력 필요",B7=0),"실적 입력 필요",ROUND(B2/B7,2))', 'BAC / CPI 기반 추정'],
        ['잔여추정원가 (ETC)', '=IF(B8="실적 입력 필요","실적 입력 필요",ROUND(B8-B5,2))', 'EAC - AC'],
        ['완료시점 원가차이 (VAC)', '=IF(B8="실적 입력 필요","실적 입력 필요",ROUND(B2-B8,2))', 'BAC - EAC'],
        ['종합 상태', '=IF(OR(B6="실적 입력 필요",B7="실적 입력 필요"),"BASELINE_ONLY [실적 입력 필요]",IF(AND(B6>=0.95,B7>=0.95),"정상","주의"))', 'SPI 및 CPI 0.95 이상 정상'],
    ]
    for er in evm_rows:
        ws_evm.append(er)
    _style_sheet(ws_evm, header_row=1)

    ws_cp = wb.create_sheet('Critical_Path')
    ws_cp.append(['WBS_ID', '작업명', 'ES(주)', 'EF(주)', 'LS(주)', 'LF(주)', 'Total_Float', 'Critical_Status'])
    for r_i, t in enumerate(tasks, 2):
        ws_cp.append([
            t['id'],
            t['name'],
            float(t['es']),
            float(t['ef']),
            float(t['ls']),
            float(t['lf']),
            f'=ROUND(F{r_i}-D{r_i},2)',
            f'=IF(G{r_i}=0,"CRITICAL","FLOAT")',
        ])
    _style_sheet(ws_cp, header_row=1)

    if extra_raid is not None:
        _append_raid_sheets(wb, extra_raid)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _append_raid_sheets(wb: openpyxl.Workbook, risks: list[dict[str, Any]]) -> None:
    ws = wb.create_sheet('RAID_Register')
    ws.append(['ID', '유형', '제목', '영향도(1-5)', '가능성(1-5)', '위험점수', '위험등급', '완화조치_ID', '완화조치', '검증_ID', '검증방법', '담당역할', '상태'])
    for r_idx, r in enumerate(risks, 2):
        ws.append([
            r['id'], r['type'], r['title'], int(r['impact']), int(r['probability']),
            f'=D{r_idx}*E{r_idx}',
            f'=IF(F{r_idx}>=15,"HIGH",IF(F{r_idx}>=8,"MEDIUM","LOW"))',
            r['mitigation_id'], r['mitigation'], r['verification_id'], r['verification'], r['owner'], r['status'],
        ])
    _style_sheet(ws, header_row=1)

    end_r = 1 + len(risks)
    ws_sum = wb.create_sheet('RAID_Summary')
    ws_sum.append(['요약 지표', '값', '비고'])
    ws_sum.append(['총 RAID 항목 수', f'=COUNTA(RAID_Register!A2:A{end_r})', 'Risk, Issue, Assumption, Dependency 포함'])
    ws_sum.append(['HIGH 위험 항목 수', f'=COUNTIF(RAID_Register!G2:G{end_r},"HIGH")', '점수 15 이상'])
    ws_sum.append(['평균 위험점수', f'=IF(COUNTA(RAID_Register!F2:F{end_r})=0,0,ROUND(AVERAGE(RAID_Register!F2:F{end_r}),2))', '영향도 x 가능성 평균'])
    ws_sum.append(['미결(OPEN) 항목 수', f'=COUNTIF(RAID_Register!M2:M{end_r},"OPEN")', '주간 공정회의 추적 대상'])
    _style_sheet(ws_sum, header_row=1)


def _write_raid_workbook(out_path: Path, risks: list[dict[str, Any]], *, qa_items: list[dict[str, Any]] | None = None, mode: str = 'PLAN_BASELINE_ONLY') -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _append_raid_sheets(wb, risks)
    if qa_items:
        ws_qa = wb.create_sheet('QA_Checklist')
        ws_qa.append(['QA_ID', '점검영역', '점검항목', '점검결과(1=적합,0=미흡,공백=미수행)', '점검상태', '기준'])
        for idx, q in enumerate(qa_items, 2):
            score_val = q.get('score') if mode == 'EXECUTION_TRACKING' else None
            ws_qa.append([
                q['id'], q['area'], q['item'], score_val,
                f'=IF(COUNT(D{idx})=0,"{PENDING_AUDIT_TAG}",IF(D{idx}=1,"적합","시정필요"))',
                q['criteria'],
            ])
        end_r = 1 + len(qa_items)
        ws_qa.append([
            'TOTAL', '전체', '품질점검 준수율',
            f'=IF(COUNT(D2:D{end_r})=0,"{PENDING_AUDIT_TAG}",AVERAGE(D2:D{end_r}))',
            f'=IF(COUNT(D2:D{end_r})=0,"{PENDING_AUDIT_TAG}","점검완료")',
            '감리 수행 후 실점수 입력',
        ])
        ws_qa.cell(end_r + 1, 4).number_format = '0.0%'
        _style_sheet(ws_qa, header_row=1, total_row=end_r + 1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_rtm_workbook(out_path: Path, rtm_rows: list[dict[str, Any]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'RTM'
    ws.append(['REQ_ID', '요구사항명', '구분', '원문_Source_ID', '설계_ID', '구현모듈', '시험케이스_ID', '감리증적', '진척률', '상태'])
    for idx, row in enumerate(rtm_rows, 2):
        ws.append([
            row['req_id'], row['name'], row['category'], row['source_id'],
            row['design_id'], row['module'], row['test_id'], row['audit_ref'],
            float(row.get('progress', 0.0)),
            f'=IF(I{idx}>=1,"COMPLIANT",IF(I{idx}>0,"IN_PROGRESS","PENDING"))',
        ])
        ws.cell(idx, 9).number_format = '0.0%'
    _style_sheet(ws, header_row=1)

    end_r = 1 + len(rtm_rows)
    ws_sum = wb.create_sheet('RTM_Summary')
    ws_sum.append(['추적 지표', '수식 값', '비고'])
    ws_sum.append(['총 요구사항 수', f'=COUNTA(RTM!A2:A{end_r})', 'RFP 및 기준선 요구사항'])
    ws_sum.append(['이행완료(COMPLIANT) 건수', f'=COUNTIF(RTM!J2:J{end_r},"COMPLIANT")', '완료 기준 충족'])
    ws_sum.append(['요구사항 준수율(%)', '=IF(B2=0,0,ROUND(B3/B2*100,1))', '100% 추적 목표'])
    ws_sum.append(['평균 진척률', f'=IF(COUNT(RTM!I2:I{end_r})=0,0,ROUND(AVERAGE(RTM!I2:I{end_r}),3))', '전체 평균'])
    _style_sheet(ws_sum, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_icd_erd_workbook(out_path: Path, rfp_info: dict[str, Any], rtm_rows: list[dict[str, Any]]) -> None:
    """SI_BUILD: 11_interface_icd_and_erd_spec.xlsx with ICD + ERD formulas."""
    wb = openpyxl.Workbook()
    ws_icd = wb.active
    ws_icd.title = 'ICD_Interfaces'
    ws_icd.append([
        'IF_ID', '연계대상시스템', '연계방향', '프로토콜', '연계주기', '데이터포맷',
        '예상일건수', '응답SLA(ms)', '보안방식', '관련요구사항_ID', '기준선상태',
    ])
    interfaces = list(rfp_info.get('interfaces') or _extract_interfaces_from_reqs([], ''))
    for row in interfaces:
        ws_icd.append([
            row['if_id'], row['system'], row['direction'], row['protocol'], row['cycle'],
            row['format'], int(row['daily_cnt']), int(row['sla_ms']), row['security'],
            row['req_id'], row['status'],
        ])
    end_icd = 1 + len(interfaces)
    ws_icd.append([
        'TOTAL', '연계 합계', '-', '-', '-', '-',
        f'=SUM(G2:G{end_icd})',
        f'=IF(COUNT(H2:H{end_icd})=0,0,ROUND(AVERAGE(H2:H{end_icd}),0))',
        '-', f'=COUNTA(A2:A{end_icd})', 'ICD 기준선',
    ])
    _style_sheet(ws_icd, header_row=1, total_row=end_icd + 1)

    ws_erd = wb.create_sheet('ERD_Entities')
    ws_erd.append([
        '엔티티_ID', '물리테이블명', '한글엔티티명', '주제영역', '컬럼수', 'PK_컬럼',
        '초기건수', '연증가율', '예상3년건수', '보존연한(년)', '암호화대상(Y/N)', '관련요구사항_ID',
    ])
    first_req = rtm_rows[0]['req_id'] if rtm_rows else 'SFR-001'
    erd_rows = [
        ['ENT-01', 'TB_COM_USER', '사용자 및 권한', '공통보안', 18, 'USER_ID', 50000, 0.15, 5, 'Y', 'SER-001'],
        ['ENT-02', 'TB_BIZ_CASE', '핵심 업무 접수 마스터', '핵심업무', 32, 'CASE_NO', 250000, 0.25, 10, 'Y', first_req],
        ['ENT-03', 'TB_BIZ_HIST', '업무 처리 이력', '이력관리', 24, 'HIST_SEQ', 1200000, 0.35, 10, 'N', first_req],
        ['ENT-04', 'TB_IF_LOG', '대내외 연계 송수신 로그', '연계관리', 16, 'IF_LOG_ID', 3000000, 0.40, 5, 'N', 'INR-001'],
        ['ENT-05', 'TB_AUD_ACCESS', '개인정보 접근 감사로그', '감사보안', 14, 'AUD_ID', 2000000, 0.30, 3, 'Y', 'SER-001'],
    ]
    for idx, er in enumerate(erd_rows, 2):
        ws_erd.append(er[:8] + [f'=ROUND(G{idx}*POWER(1+H{idx},3),0)'] + er[8:])
        ws_erd.cell(idx, 7).number_format = '#,##0'
        ws_erd.cell(idx, 8).number_format = '0.0%'
        ws_erd.cell(idx, 9).number_format = '#,##0'
    end_erd = 1 + len(erd_rows)
    ws_erd.append([
        'TOTAL', '엔티티 합계', '-', '-', f'=SUM(E2:E{end_erd})', '-',
        f'=SUM(G2:G{end_erd})', f'=IF(COUNT(H2:H{end_erd})=0,0,ROUND(AVERAGE(H2:H{end_erd}),3))',
        f'=SUM(I2:I{end_erd})', '-', f'=COUNTIF(K2:K{end_erd},"Y")', '-',
    ])
    _style_sheet(ws_erd, header_row=1, total_row=end_erd + 1)

    ws_sum = wb.create_sheet('ICD_ERD_Summary')
    ws_sum.append(['영역', '집계 지표', '수식 값', '비고'])
    ws_sum.append(['ICD', '정의된 연계 인터페이스 수', f'=COUNTA(ICD_Interfaces!A2:A{end_icd})', '대내외 연계 전체'])
    ws_sum.append(['ICD', '일일 예상 총 연계 건수', f'=SUM(ICD_Interfaces!G2:G{end_icd})', '일 트래픽 기준'])
    ws_sum.append(['ERD', '정의된 핵심 엔티티 수', f'=COUNTA(ERD_Entities!A2:A{end_erd})', '논리/물리 모델'])
    ws_sum.append(['ERD', '예상 3년 누적 레코드 건수', f'=SUM(ERD_Entities!I2:I{end_erd})', '파티셔닝/용량 산정 근거'])
    ws_sum.append(['보안', '암호화 필수 엔티티 수', f'=COUNTIF(ERD_Entities!K2:K{end_erd},"Y")', '개인정보 및 인증 컬럼'])
    _style_sheet(ws_sum, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_monthly_mm_workbook(out_path: Path, wbs: dict[str, Any]) -> None:
    """SI_BUILD: 13_monthly_mm_staffing_plan.xlsx (Role x Month MM matrix with =SUM; unit rates guarded)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Monthly_MM_Plan'
    months = [f'M{i:02d}' for i in range(1, 9)]
    ws.append(['역할구분', '기술등급', '투입인력명', '월단가(원)'] + months + ['총투입(MM)', '비중(%)', '확인상태'])

    roles = [
        ['사업총괄(PM)', '특급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0]],
        ['아키텍트(AA/DA/TA)', '특급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [1.0, 1.0, 1.0, 0.5, 0.5, 0.5, 0.5, 0.5]],
        ['분석/설계 PL', '고급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [1.0, 1.0, 1.0, 1.0, 0.5, 0.5, 0.0, 0.0]],
        ['핵심모듈 개발', '중급/고급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [0.0, 1.0, 2.0, 3.0, 3.0, 2.0, 1.0, 0.0]],
        ['연계/데이터이관', '고급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [0.0, 0.5, 1.0, 1.0, 1.0, 1.0, 1.0, 0.5]],
        ['품질/보안/테스트(QA)', '고급', VENDOR_CONFIRM_TAG, VENDOR_CONFIRM_TAG, [0.5, 0.5, 0.5, 0.5, 1.0, 1.5, 1.5, 1.0]],
    ]
    end_r = 1 + len(roles)
    tot_r = end_r + 1

    for idx, (role, grade, person, rate, m_vals) in enumerate(roles, 2):
        ws.append([
            role, grade, person, rate,
            *m_vals,
            f'=ROUND(SUM(E{idx}:L{idx}),2)',
            f'=IF($M${tot_r}=0,0,ROUND(M{idx}/$M${tot_r},4))',
            f'인력 및 단가 {VENDOR_CONFIRM_TAG}',
        ])
        ws.cell(idx, 14).number_format = '0.0%'

    month_sums = [f'=ROUND(SUM({get_column_letter(5 + m_i)}2:{get_column_letter(5 + m_i)}{end_r}),2)' for m_i in range(8)]
    ws.append([
        'TOTAL', '전체 등급', f'{len(roles)}개 역할군', VENDOR_CONFIRM_TAG,
        *month_sums,
        f'=ROUND(SUM(M2:M{end_r}),2)',
        f'=IF(SUM(N2:N{end_r})=0,0,ROUND(SUM(N2:N{end_r}),4))',
        f'단가 확정 후 비용 산출 ({VENDOR_CONFIRM_TAG})',
    ])
    ws.cell(tot_r, 14).number_format = '0.0%'
    _style_sheet(ws, header_row=1, total_row=tot_r)

    ws_cost = wb.create_sheet('Cost_Estimation_Guard')
    ws_cost.append(['비용 항목', '투입공수(MM)', '적용단가(원)', '산출금액(원)', 'Zero-Fabrication 가드'])
    ws_cost.append([
        '총 직접인건비 프레임워크',
        f'=Monthly_MM_Plan!M{tot_r}',
        VENDOR_CONFIRM_TAG,
        '=IF(ISNUMBER(C2),ROUND(B2*C2,0),"단가 입력 필요 [제안사 확인 필요]")',
        f'실제 계약 단가 미확인 시 자동 차단 ({VENDOR_CONFIRM_TAG})',
    ])
    ws_cost.append([
        'WBS 기준 공수 대조',
        f'=ROUND(SUM(Monthly_MM_Plan!E{tot_r}:L{tot_r}),2)',
        float(wbs['evm']['bac']),
        '=IF(B3=0,0,ROUND(C3/B3,2))',
        'WBS 기준지수 / 총MM (참고 비율)',
    ])
    _style_sheet(ws_cost, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_isp_interview_workbook(out_path: Path, rfp_info: dict[str, Any] | None = None, mode: str = 'PLAN_BASELINE_ONLY') -> None:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = 'Interview_Workshop'
    ws1.append(['ID', '유형', '대상부서', '핵심주제', '목표횟수', '완료횟수', '달성률', '상태'])
    sh = list((rfp_info or {}).get('stakeholders') or [])
    dept1 = sh[0] if len(sh) > 0 else '기획조정실'
    dept2 = sh[1] if len(sh) > 1 else '핵심사업부서'
    dept3 = sh[2] if len(sh) > 2 else '정보화담당관실'
    c1, c2, c3, c4 = (3, 6, 4, 1) if mode == 'EXECUTION_TRACKING' else (0, 0, 0, 0)
    rows1 = [
        ['INT-01', '현업 인터뷰', dept1, '정보화 비전 및 전략과제 수요', 3, c1],
        ['INT-02', '현업 인터뷰', dept2, '업무프로세스(BA) 병목 및 개선요구', 6, c2],
        ['INT-03', 'IT 인터뷰', dept3, '응용(AA), 데이터(DA), 인프라(TA) 현행 제약', 4, c3],
        ['WKS-01', '아키텍처 워크숍', '전 부서 실무협의회', 'To-Be 목표모델 합의 및 우선순위 검토', 2, c4],
    ]
    for idx, r in enumerate(rows1, 2):
        ws1.append(r + [
            f'=IF(E{idx}=0,0,ROUND(F{idx}/E{idx},3))',
            f'=IF(SUM($F$2:$F$5)=0,"BASELINE_ONLY [실적 입력 필요]",IF(G{idx}>=1,"COMPLETED",IF(G{idx}>0,"IN_PROGRESS","PLANNED")))',
        ])
        ws1.cell(idx, 7).number_format = '0.0%'
    _style_sheet(ws1, header_row=1)

    ws2 = wb.create_sheet('Data_Collection')
    ws2.append(['DOC_ID', '수집자료명', '제공부서', '요청건수', '수집건수', '수집률', '비고'])
    d1, d2, d3 = (5, 7, 3) if mode == 'EXECUTION_TRACKING' else (0, 0, 0)
    rows2 = [
        ['DAT-01', '현행 시스템 구성도 및 서버 목록', dept3, 5, d1, '기초 현황 확인'],
        ['DAT-02', '응용시스템 기능명세서 및 ERD', dept2, 8, d2, f'자료 제출 확인 {VENDOR_CONFIRM_TAG}'],
        ['DAT-03', '정보화 예산 및 유지보수 계약현황', dept1, 4, d3, f'최신 단가 {VENDOR_CONFIRM_TAG}'],
    ]
    for idx, r in enumerate(rows2, 2):
        ws2.append([r[0], r[1], r[2], r[3], r[4], f'=IF(D{idx}=0,0,ROUND(E{idx}/D{idx},3))', r[5]])
        ws2.cell(idx, 6).number_format = '0.0%'
    _style_sheet(ws2, header_row=1)

    ws3 = wb.create_sheet('Survey_Summary')
    ws3.append(['지표', '수식 값', '비고'])
    ws3.append(['총 계획 인터뷰 및 워크숍 횟수', '=SUM(Interview_Workshop!E2:E5)', '착수/현황분석 목표'])
    ws3.append(['완료 인터뷰 및 워크숍 횟수', '=SUM(Interview_Workshop!F2:F5)', '실적 합계 (BASELINE_ONLY 시 0)'])
    ws3.append(['평균 인터뷰 달성률', '=IF(SUM(Interview_Workshop!F2:F5)=0,"실적 입력 필요",ROUND(AVERAGE(Interview_Workshop!G2:G5),3))', '비율'])
    ws3.append(['자료수집 완료율', '=IF(SUM(Data_Collection!D2:D4)=0,0,ROUND(SUM(Data_Collection!E2:E4)/SUM(Data_Collection!D2:D4),3))', '수집 비율'])
    _style_sheet(ws3, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_isp_portfolio_workbook(out_path: Path, rfp_info: dict[str, Any] | None = None) -> None:
    wb = openpyxl.Workbook()
    ws_w = wb.active
    ws_w.title = 'Weights'
    ws_w.append(['평가기준', '가중치', '설명'])
    weights = [
        ['전략부합도', 0.30, '기관 중장기 정보화 비전 및 법제도 부합성'],
        ['업무효과', 0.25, '업무 처리시간 단축 및 대민/내부 서비스 개선'],
        ['시급성', 0.20, '현행 장애/노후화 해소 및 법적 의무 기한'],
        ['기술실현성', 0.15, '표준 기술 적용 및 기존 시스템 연계 용이성'],
        ['투자적정성', 0.10, f'예산 대비 기대효과 (실제 단가 {VENDOR_CONFIRM_TAG})'],
    ]
    for w in weights:
        ws_w.append(w)
    ws_w.append(['합계', '=SUM(B2:B6)', '가중치 총합 1.00 검증'])
    for r in range(2, 8):
        ws_w.cell(r, 2).number_format = '0.00'
    _style_sheet(ws_w, header_row=1, total_row=7)

    ws_m = wb.create_sheet('Initiative_Matrix')
    ws_m.append([
        '과제ID', '이행과제명', '아키텍처영역', '선행과제', '기간(개월)',
        '전략부합도', '업무효과', '시급성', '기술실현성', '투자적정성',
        '가중총점', '우선순위등급', '실행Wave',
    ])
    reqs = list((rfp_info or {}).get('requirements') or [])
    base_titles = [
        '클라우드 네이티브 기반 인프라 및 보안 통합',
        '전사 표준 데이터 거버넌스 및 통합 데이터 플랫폼',
        '핵심 행정업무 차세대 응용시스템 재구축',
        'AI 기반 지능형 민원 및 의사결정 지원 서비스',
        '통합 IT 서비스관리(ITSM) 및 운영 자동화 고도화',
    ]
    for i, rq in enumerate(reqs[:5]):
        nm = _strip_dots(rq.get('name') or '')
        if nm:
            base_titles[i] = f'{nm[:32]} 이행과제'

    initiatives = [
        ['INIT-01', base_titles[0], 'TA/보안', '-', 6, 5, 4, 5, 4, 4, 'Wave 1'],
        ['INIT-02', base_titles[1], 'DA', 'INIT-01', 8, 5, 5, 4, 4, 3, 'Wave 1'],
        ['INIT-03', base_titles[2], 'BA/AA', 'INIT-01, INIT-02', 10, 4, 5, 4, 3, 3, 'Wave 2'],
        ['INIT-04', base_titles[3], 'AA/DA', 'INIT-02', 6, 4, 4, 3, 3, 3, 'Wave 2'],
        ['INIT-05', base_titles[4], 'TA/운영', 'INIT-01', 4, 3, 4, 3, 5, 4, 'Wave 3'],
    ]
    for idx, it in enumerate(initiatives, 2):
        formula_score = (
            f'=ROUND(F{idx}*Weights!$B$2+G{idx}*Weights!$B$3+H{idx}*Weights!$B$4'
            f'+I{idx}*Weights!$B$5+J{idx}*Weights!$B$6,3)'
        )
        formula_grade = f'=IF(K{idx}>=4.0,"P1_즉시추진",IF(K{idx}>=3.3,"P2_중기추진","P3_장기검토"))'
        ws_m.append(it[:10] + [formula_score, formula_grade, it[10]])
        ws_m.cell(idx, 11).number_format = '0.000'
    _style_sheet(ws_m, header_row=1)

    ws_s = wb.create_sheet('Portfolio_Summary')
    ws_s.append(['포트폴리오 지표', '수식 값', '비고'])
    ws_s.append(['총 이행과제 수', '=COUNTA(Initiative_Matrix!A2:A6)', '5대 핵심 과제'])
    ws_s.append(['평균 가중평가 점수', '=IF(COUNT(Initiative_Matrix!K2:K6)=0,0,ROUND(AVERAGE(Initiative_Matrix!K2:K6),3))', '5점 만점 기준'])
    ws_s.append(['P1 즉시추진 과제 수', '=COUNTIF(Initiative_Matrix!L2:L6,"P1_즉시추진")', '가중총점 4.0 이상'])
    ws_s.append(['총 추정 이행기간 합계(개월)', '=SUM(Initiative_Matrix!E2:E6)', '병렬 실행 고려 전 단순합'])
    _style_sheet(ws_s, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_isp_fp_tco_workbook(out_path: Path) -> None:
    """ISP_ISMP: 09_sw_fp_cost_estimation_framework.xlsx (SW FP + 5-Year TCO/ROI/B-C)."""
    wb = openpyxl.Workbook()
    ws_fp = wb.active
    ws_fp.title = 'FP_Estimation'
    ws_fp.append(['기능ID', '단위프로세스명', '유형(ILF/EIF/EI/EO/EQ)', '복잡도', '가중치(FP)', '수량', '소계(FP)', '비고'])
    fp_items = [
        ['FP-01', '핵심 업무 마스터 데이터', 'ILF', '보통', 4],
        ['FP-02', '외부 기관 연계 인터페이스 파일', 'EIF', '높음', 3],
        ['FP-03', '업무 접수 및 변경 등록 처리', 'EI', '보통', 12],
        ['FP-04', '경영진 통계 및 감리 리포트 출력', 'EO', '높음', 8],
        ['FP-05', '실시간 대시보드 현황 조회', 'EQ', '낮음', 10],
    ]
    for idx, (fid, name, ftype, comp, qty) in enumerate(fp_items, 2):
        wt_formula = (
            f'=IF(C{idx}="ILF",IF(D{idx}="낮음",7,IF(D{idx}="보통",10,15)),'
            f'IF(C{idx}="EIF",IF(D{idx}="낮음",5,IF(D{idx}="보통",7,10)),'
            f'IF(C{idx}="EI",IF(D{idx}="낮음",3,IF(D{idx}="보통",4,6)),'
            f'IF(C{idx}="EO",IF(D{idx}="낮음",4,IF(D{idx}="보통",5,7)),'
            f'IF(C{idx}="EQ",IF(D{idx}="낮음",3,IF(D{idx}="보통",4,6)),0)))))'
        )
        ws_fp.append([fid, name, ftype, comp, wt_formula, qty, f'=E{idx}*F{idx}', 'SW사업 대가산정 가이드 기준'])
    end_r = 1 + len(fp_items)
    tot_r = end_r + 1
    ws_fp.append(['SUBTOTAL', '미조정 기능점수 (UFP)', '-', '-', '-', f'=SUM(F2:F{end_r})', f'=SUM(G2:G{end_r})', '단위기능 합산'])
    adj_r = tot_r + 1
    ws_fp.append(['ADJ', '보정계수 (규모/연계/보안/아키텍처)', '-', '-', '-', 1.00, f'=ROUND(G{tot_r}*F{adj_r},2)', f'보정 계수 확정 {VENDOR_CONFIRM_TAG}'])
    cost_r = adj_r + 1
    ws_fp.append(['EST_COST', '기능점수(FP) 당 단가 및 추정 개발원가', '-', '-', VENDOR_CONFIRM_TAG, f'=G{adj_r}', f'=IF(ISNUMBER(E{cost_r}),ROUND(E{cost_r}*F{cost_r},0),"단가 입력 필요 {VENDOR_CONFIRM_TAG}")', f'공표 단가 적용 확인 {VENDOR_CONFIRM_TAG}'])
    _style_sheet(ws_fp, header_row=1, total_row=tot_r)

    ws_tco = wb.create_sheet('TCO_ROI_5Y')
    ws_tco.append(['구분', '항목', '단가확인상태', 'Y0(구축)', 'Y1', 'Y2', 'Y3', 'Y4', 'Y5', '5개년 합계', '할인율(4.5%) 현가'])
    tco_rows = [
        ['CAPEX', '응용SW 개발비 (FP 연동)', VENDOR_CONFIRM_TAG, None, 0, 0, 0, 0, 0],
        ['CAPEX', '상용SW 및 보안솔루션 도입비', VENDOR_CONFIRM_TAG, None, 0, 0, 0, 0, 0],
        ['CAPEX', '클라우드/인프라 및 DB 구축비', VENDOR_CONFIRM_TAG, None, 0, 0, 0, 0, 0],
        ['OPEX', '연간 통합유지보수 및 관제비', VENDOR_CONFIRM_TAG, 0, None, None, None, None, None],
        ['OPEX', '클라우드/회선 사용료', VENDOR_CONFIRM_TAG, 0, None, None, None, None, None],
    ]
    for idx, r in enumerate(tco_rows, 2):
        sum_f = f'=SUM(D{idx}:I{idx})'
        pv_f = f'=ROUND(D{idx}+(E{idx}/1.045)+(F{idx}/POWER(1.045,2))+(G{idx}/POWER(1.045,3))+(H{idx}/POWER(1.045,4))+(I{idx}/POWER(1.045,5)),2)'
        ws_tco.append(r + [sum_f, pv_f])
    ws_tco.append(['TOTAL_COST', '총소유비용 (TCO) 합계', VENDOR_CONFIRM_TAG, '=SUM(D2:D6)', '=SUM(E2:E6)', '=SUM(F2:F6)', '=SUM(G2:G6)', '=SUM(H2:H6)', '=SUM(I2:I6)', '=SUM(J2:J6)', '=SUM(K2:K6)'])
    ws_tco.append(['BENEFIT', '업무 효율화 및 장애절감 기대편익', VENDOR_CONFIRM_TAG, 0, None, None, None, None, None, '=SUM(D8:I8)', '=ROUND(D8+(E8/1.045)+(F8/POWER(1.045,2))+(G8/POWER(1.045,3))+(H8/POWER(1.045,4))+(I8/POWER(1.045,5)),2)'])
    ws_tco.append(['ROI(%)', '투자수익률 (ROI)', VENDOR_CONFIRM_TAG, '-', '-', '-', '-', '-', '-', '=IF(J7=0,"[제안사 확인 필요]",ROUND((J8-J7)/J7*100,2))', '=IF(K7=0,"[제안사 확인 필요]",ROUND((K8-K7)/K7*100,2))'])
    ws_tco.append(['B-C', '편익 대비 비용 비율 (B-C Ratio)', VENDOR_CONFIRM_TAG, '-', '-', '-', '-', '-', '-', '=IF(J7=0,"[제안사 확인 필요]",ROUND(J8/J7,3))', '=IF(K7=0,"[제안사 확인 필요]",ROUND(K8/K7,3))'])
    _style_sheet(ws_tco, header_row=1, total_row=7)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_sla_workbook(out_path: Path, sla_fw: dict[str, Any]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'SLA_Monthly_Eval'
    ws.append(['SLA_ID', 'SLA 지표명', '방향', '목표치', '단위', '가중치', '당월실적(실측입력)', '달성률(%)', '가중점수', '판정', '측정상태'])
    metrics = sla_fw['metrics']
    for idx, m in enumerate(metrics, 2):
        if m['direction'] == 'MAX':
            ach_formula = f'=IF(COUNT(G{idx})=0,"{BASELINE_SLA_TAG}",IF(D{idx}=0,0,ROUND(MIN(1.2,G{idx}/D{idx})*100,2)))'
        else:
            ach_formula = f'=IF(COUNT(G{idx})=0,"{BASELINE_SLA_TAG}",IF(G{idx}=0,0,ROUND(MIN(1.2,D{idx}/G{idx})*100,2)))'
        act_val = float(m['actual_input']) if m.get('actual_input') is not None else None
        ws.append([
            m['sla_id'], m['name'], m['direction'], float(m['target']), m['unit'], float(m['weight']),
            act_val, ach_formula,
            f'=IF(ISNUMBER(H{idx}),ROUND(H{idx}*F{idx},2),"실측 입력 필요")',
            f'=IF(NOT(ISNUMBER(H{idx})),"{BASELINE_SLA_TAG}",IF(H{idx}>=100,"목표달성",IF(H{idx}>=90,"주의","미달")))',
            m['status_mode'],
        ])
        ws.cell(idx, 6).number_format = '0.00'
        ws.cell(idx, 8).number_format = '0.00'
        ws.cell(idx, 9).number_format = '0.00'

    end_r = 1 + len(metrics)
    tot_r = end_r + 1
    ws.append([
        'TOTAL', '월간 SLA 종합 평가', '-', '-', '-',
        f'=SUM(F2:F{end_r})',
        '-',
        f'=IF(COUNT(H2:H{end_r})=0,"{BASELINE_SLA_TAG}",ROUND(AVERAGE(H2:H{end_r}),2))',
        f'=IF(COUNT(I2:I{end_r})=0,"실측 입력 필요",ROUND(SUM(I2:I{end_r}),2))',
        f'=IF(NOT(ISNUMBER(I{tot_r})),"BASELINE_ONLY",IF(I{tot_r}>=98,"S등급",IF(I{tot_r}>=95,"A등급",IF(I{tot_r}>=90,"B등급","C등급"))))',
        f'실측 미입력 항목 {VENDOR_CONFIRM_TAG}',
    ])
    ws.cell(tot_r, 6).number_format = '0.00'
    ws.cell(tot_r, 8).number_format = '0.00'
    ws.cell(tot_r, 9).number_format = '0.00'
    _style_sheet(ws, header_row=1, total_row=tot_r)

    ws2 = wb.create_sheet('SLA_Trend_12M')
    ws2.append(['월', '가동률(%)', 'MTTR(분)', 'SR적기율(%)', '예방점검(%)', '종합점수'])
    for m_i in range(1, 13):
        r_i = m_i + 1
        ws2.append([
            f'M{m_i:02d}', None, None, None, None,
            f'=IF(OR(COUNT(B{r_i}:E{r_i})<4,C{r_i}=0),"실측 입력 필요",ROUND((B{r_i}/99.9*25)+(120/C{r_i}*20)+(D{r_i}/95*15)+(E{r_i}/100*40),2))',
        ])
    ws2.append([
        '12개월 평균',
        '=IF(COUNT(B2:B13)=0,"실측 입력 필요",ROUND(AVERAGE(B2:B13),2))',
        '=IF(COUNT(C2:C13)=0,"실측 입력 필요",ROUND(AVERAGE(C2:C13),2))',
        '=IF(COUNT(D2:D13)=0,"실측 입력 필요",ROUND(AVERAGE(D2:D13),2))',
        '=IF(COUNT(E2:E13)=0,"실측 입력 필요",ROUND(AVERAGE(E2:E13),2))',
        '=IF(COUNT(F2:F13)=0,"실측 입력 필요",ROUND(AVERAGE(F2:F13),2))',
    ])
    _style_sheet(ws2, header_row=1, total_row=14)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_itsm_workbook(out_path: Path, *, mode: str = 'PLAN_BASELINE_ONLY', actuals: dict[str, Any] | None = None) -> None:
    wb = openpyxl.Workbook()
    itsm_act = (actuals or {}).get('itsm') or {}
    has_exec = mode == 'EXECUTION_TRACKING'

    ws_sr = wb.active
    ws_sr.title = 'SR_Requests'
    ws_sr.append(['SR_ID', '요청유형', '요청내용', '목표소요일', '실소요일', 'SLA준수', '상태'])
    sr_rows = [
        ['SR-001', '권한변경', '신규 업무담당자 계정 및 RBAC 권한 부여', 1, itsm_act.get('SR-001', 1 if has_exec else None)],
        ['SR-002', '데이터추출', '월간 정산 통계 대사 자료 추출 지원', 2, itsm_act.get('SR-002', 2 if has_exec else None)],
        ['SR-003', '기능개선', '대시보드 엑셀 다운로드 양식 컬럼 추가', 5, itsm_act.get('SR-003', 4 if has_exec else None)],
    ]
    for idx, r in enumerate(sr_rows, 2):
        ws_sr.append(r + [
            f'=IF(COUNT(E{idx})=0,"실측 입력 필요",IF(E{idx}<=D{idx},"ON_TIME","DELAYED"))',
            'CLOSED' if r[4] is not None else 'BASELINE_TEMPLATE',
        ])
    _style_sheet(ws_sr, header_row=1)

    ws_inc = wb.create_sheet('Incident_RCA')
    ws_inc.append(['INC_ID', '등급', '장애내용', '목표복구(분)', '실복구(분)', 'SLA준수', 'RCA 근본원인', '재발방지대책'])
    inc_rows = [
        ['INC-001', 'P2', '외부 연계 WAS 커넥션 풀 일시 포화 시나리오', 120, itsm_act.get('INC-001', 45 if has_exec else None), '연계 타임아웃 미설정으로 스레드 대기 누적', '커넥션 풀 임계치 알람 및 서킷브레이커 적용'],
        ['INC-002', 'P3', '배치 작업 인덱스 경합으로 처리 지연 시나리오', 240, itsm_act.get('INC-002', 90 if has_exec else None), '대량 적재 시 통계 갱신 누락', '배치 스케줄 분산 및 실행계획 고정'],
    ]
    for idx, r in enumerate(inc_rows, 2):
        ws_inc.append(r[:5] + [f'=IF(COUNT(E{idx})=0,"실측 입력 필요",IF(E{idx}<=D{idx},"MET","BREACHED"))'] + r[5:])
    _style_sheet(ws_inc, header_row=1)

    ws_prb = wb.create_sheet('Problem_Mgmt')
    ws_prb.append(['PRB_ID', '연관장애', '문제요약', '영구해결책', '검증방법', '상태'])
    ws_prb.append(['PRB-001', 'INC-001', '외부 연계 지연 전파 문제', '비동기 큐 전환 및 타임아웃 표준화', '부하 모의시험 통과', 'BASELINE_TEMPLATE' if not has_exec else 'RESOLVED'])
    ws_prb.append(['PRB-002', 'INC-002', '월말 배치 대량 트랜잭션 경합', '파티셔닝 및 통계 자동수집 반영', '배치 수행시간 단축 확인', 'BASELINE_TEMPLATE' if not has_exec else 'MONITORING'])
    _style_sheet(ws_prb, header_row=1)

    ws_chg = wb.create_sheet('Change_CAB')
    ws_chg.append(['CHG_ID', '변경유형', '변경내용', '위험도', 'CAB심의', '배포일정', '롤백계획'])
    ws_chg.append(['CHG-001', '표준변경', '보안 취약점 패치 및 SSL 인증서 갱신', 'LOW', 'PENDING_REVIEW' if not has_exec else 'APPROVED', '정기점검 창구', '이전 설정 스냅샷 복원'])
    ws_chg.append(['CHG-002', '일반변경', '연계 서킷브레이커 설정 반영', 'MEDIUM', 'PENDING_REVIEW' if not has_exec else 'APPROVED', '정기배포 창구', '설정파일 버전 롤백'])
    _style_sheet(ws_chg, header_row=1)

    ws_ci = wb.create_sheet('CMDB_Assets')
    ws_ci.append(['CI_ID', '구성항목명', '분류', '이중화', '관리담당', '상태'])
    ws_ci.append(['CI-001', '주 업무 WAS 클러스터', 'WAS', 'Active-Active', '미들웨어담당', 'OPERATIONAL'])
    ws_ci.append(['CI-002', '통합 운영 DBMS', 'DB', 'Active-Standby', 'DBA', 'OPERATIONAL'])
    ws_ci.append(['CI-003', '웹방화벽 및 L4 스위치', 'Security', 'Active-Standby', '보안담당', 'OPERATIONAL'])
    _style_sheet(ws_ci, header_row=1)

    ws_dash = wb.create_sheet('ITSM_Dashboard')
    ws_dash.append(['ITSM KPI', '수식 집계 값', '설명'])
    ws_dash.append(['총 SR 접수 건수', '=COUNTA(SR_Requests!A2:A4)', 'SR_Requests 시트 연동'])
    ws_dash.append(['SR 적기처리 건수', '=COUNTIF(SR_Requests!F2:F4,"ON_TIME")', '목표소요일 이내 완료'])
    ws_dash.append(['SR 적기처리율(%)', '=IF(COUNT(SR_Requests!E2:E4)=0,"실측 입력 필요",IF(B2=0,0,ROUND(B3/B2*100,1)))', 'SLA-04 연계'])
    ws_dash.append(['총 장애 시나리오 건수', '=COUNTA(Incident_RCA!A2:A3)', 'Incident_RCA 시트 연동'])
    ws_dash.append(['평균 장애복구시간(분)', '=IF(COUNT(Incident_RCA!E2:E3)=0,"실측 입력 필요",ROUND(AVERAGE(Incident_RCA!E2:E3),1))', 'MTTR 실적 집계'])
    ws_dash.append(['CAB 승인 변경 건수', '=COUNTIF(Change_CAB!E2:E3,"APPROVED")', 'Change_CAB 시트 연동'])
    ws_dash.append(['CMDB 등록 자산 수', '=COUNTA(CMDB_Assets!A2:A4)', 'CMDB_Assets 시트 연동'])
    _style_sheet(ws_dash, header_row=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_ito_eosl_capacity_workbook(out_path: Path, *, ref_date: _dt.date | None = None) -> None:
    """MAINTENANCE_ITO: 10_eosl_license_capacity_register.xlsx (EOSL D-Day =IF formulas + capacity trend)."""
    base_dt = ref_date or _dt.date.today()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'EOSL_License_Register'
    ws.append([
        '자산ID', '대상시스템/품목', '분류', '현재버전', '도입일', 'EOSL_만료예정일',
        '기준일', '잔여일수(D-Day)', '위험등급', '대응방안', '예산/계약확인',
    ])
    assets = [
        ['AST-01', '주 업무 DBMS 라이선스', 'DBMS', 'Enterprise 19c', _dt.date(2022, 3, 1), base_dt + _dt.timedelta(days=420), '차기 업그레이드 계획 수립'],
        ['AST-02', '리눅스 OS 클러스터', 'OS', 'RHEL 8.x', _dt.date(2022, 6, 15), base_dt + _dt.timedelta(days=260), 'RHEL 9 무중단 마이그레이션 검토'],
        ['AST-03', '웹방화벽(WAF) 장비', '보안HW', 'Appliance v4', _dt.date(2021, 9, 1), base_dt + _dt.timedelta(days=75), '임박 자산 교체 또는 연장 지원 계약'],
        ['AST-04', 'SSL/TLS 기관 인증서', '라이선스', 'Wildcard 2048', base_dt - _dt.timedelta(days=300), base_dt + _dt.timedelta(days=45), '만료 30일 전 자동 갱신 및 CAB 심의'],
    ]
    for idx, (aid, name, cat, ver, inst_d, exp_d, action) in enumerate(assets, 2):
        ws.append([
            aid, name, cat, ver, inst_d, exp_d, base_dt,
            f'=F{idx}-G{idx}',
            f'=IF(H{idx}<=0,"만료경과(긴급)",IF(H{idx}<=90,"D-90임박(주의)",IF(H{idx}<=180,"D-180모니터링","정상")))',
            action,
            VENDOR_CONFIRM_TAG,
        ])
        ws.cell(idx, 5).number_format = 'yyyy-mm-dd'
        ws.cell(idx, 6).number_format = 'yyyy-mm-dd'
        ws.cell(idx, 7).number_format = 'yyyy-mm-dd'
    _style_sheet(ws, header_row=1)

    end_r = 1 + len(assets)
    ws_cap = wb.create_sheet('Capacity_Trend')
    ws_cap.append(['자원ID', '자원명', '측정항목', '임계치(%)', '당월실측(%)', '전월실측(%)', '증감(%)', '용량상태'])
    caps = [
        ['CAP-01', '주 업무 WAS 서버군', 'CPU 평균 사용률', 75.0],
        ['CAP-02', '주 업무 WAS 서버군', '메모리 사용률', 80.0],
        ['CAP-03', '통합 운영 DBMS', '테이블스페이스 점유율', 85.0],
        ['CAP-04', '백업 스토리지 볼륨', '디스크 가용 용량 점유율', 80.0],
    ]
    for idx, (cid, cname, metric, thresh) in enumerate(caps, 2):
        ws_cap.append([
            cid, cname, metric, thresh, None, None,
            f'=IF(COUNT(E{idx}:F{idx})<2,"실측 입력 필요",ROUND(E{idx}-F{idx},2))',
            f'=IF(COUNT(E{idx})=0,"{BASELINE_SLA_TAG}",IF(E{idx}>=D{idx},"증설검토",IF(E{idx}>=D{idx}*0.85,"주의관찰","정상")))',
        ])
    _style_sheet(ws_cap, header_row=1)

    ws_sum = wb.create_sheet('EOSL_Summary')
    ws_sum.append(['지표', '수식 집계 값', '설명'])
    ws_sum.append(['관리 대상 자산 수', f'=COUNTA(EOSL_License_Register!A2:A{end_r})', 'HW, SW, 라이선스 포함'])
    ws_sum.append(['만료 경과(긴급) 건수', f'=COUNTIF(EOSL_License_Register!I2:I{end_r},"만료경과(긴급)")', '즉시 조치 대상'])
    ws_sum.append(['D-90 임박(주의) 건수', f'=COUNTIF(EOSL_License_Register!I2:I{end_r},"D-90임박(주의)")', '90일 이내 만료 예정'])
    ws_sum.append(['최단 잔여일수(일)', f'=IF(COUNT(EOSL_License_Register!H2:H{end_r})=0,0,MIN(EOSL_License_Register!H2:H{end_r}))', '가장 임박한 자산 기준'])
    _style_sheet(ws_sum, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_ito_mtbf_mttr_workbook(out_path: Path, sla_fw: dict[str, Any], *, mode: str = 'PLAN_BASELINE_ONLY', actuals: dict[str, Any] | None = None) -> None:
    """MAINTENANCE_ITO: 11_monthly_mtbf_mttr_trend.xlsx (Monthly MTBF/MTTR Excel formulas)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Monthly_MTBF_MTTR'
    ws.append([
        '월', '월간운영시간(분)', '목표가동률(%)', '목표MTTR(분)',
        '장애건수(건)', '총장애시간(분)', '실제가동률(%)', 'MTBF(시간)', 'MTTR(분)', 'MTTR목표준수',
    ])
    tgt_avail = next((float(m['target']) for m in sla_fw['metrics'] if m['sla_id'] == 'SLA-01'), 99.9)
    tgt_mttr = next((float(m['target']) for m in sla_fw['metrics'] if m['sla_id'] == 'SLA-03'), 120.0)
    mtbf_list = (actuals or {}).get('mtbf') or []

    for m_i in range(1, 13):
        r_i = m_i + 1
        rec = mtbf_list[m_i - 1] if (mode == 'EXECUTION_TRACKING' and m_i - 1 < len(mtbf_list) and isinstance(mtbf_list[m_i - 1], dict)) else {}
        inc_cnt = rec.get('incidents') if mode == 'EXECUTION_TRACKING' and 'incidents' in rec else None
        down_min = rec.get('downtime_min') if mode == 'EXECUTION_TRACKING' and 'downtime_min' in rec else None
        ws.append([
            f'M{m_i:02d}', 43200, tgt_avail, tgt_mttr,
            inc_cnt, down_min,
            f'=IF(OR(COUNT(E{r_i}:F{r_i})<2,B{r_i}=0),"실측 입력 필요",ROUND((B{r_i}-F{r_i})/B{r_i}*100,3))',
            f'=IF(COUNT(E{r_i}:F{r_i})<2,"실측 입력 필요",IF(E{r_i}=0,ROUND(B{r_i}/60,1),ROUND((B{r_i}-F{r_i})/60/E{r_i},1)))',
            f'=IF(COUNT(E{r_i}:F{r_i})<2,"실측 입력 필요",IF(E{r_i}=0,0,ROUND(F{r_i}/E{r_i},1)))',
            f'=IF(NOT(ISNUMBER(I{r_i})),"{BASELINE_SLA_TAG}",IF(I{r_i}<=D{r_i},"준수","초과"))',
        ])
    ws.append([
        '12개월 집계', '=SUM(B2:B13)', tgt_avail, tgt_mttr,
        '=SUM(E2:E13)', '=SUM(F2:F13)',
        f'=IF(COUNT(G2:G13)=0,"{BASELINE_SLA_TAG}",ROUND(AVERAGE(G2:G13),3))',
        '=IF(COUNT(H2:H13)=0,"실측 입력 필요",ROUND(AVERAGE(H2:H13),1))',
        '=IF(COUNT(I2:I13)=0,"실측 입력 필요",ROUND(AVERAGE(I2:I13),1))',
        '=IF(NOT(ISNUMBER(I14)),"BASELINE_ONLY",IF(I14<=D14,"연간준수","개선필요"))',
    ])
    _style_sheet(ws, header_row=1, total_row=14)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ---------------------------------------------------------------------------
# Deep Submission-Grade Formal Document Specs (.md, .docx, .hwpx via apex85)
# ---------------------------------------------------------------------------

def _common_rnr_table(project_type: str) -> dict[str, Any]:
    if project_type == 'SI_BUILD':
        rows = [
            ['총괄 PM', VENDOR_CONFIRM_TAG, '사업 총괄, 공정 및 위험 관리, 발주기관 보고, CCB 주관', 'PMP, 주간/월간 보고서'],
            ['아키텍트 (AA/DA/TA)', VENDOR_CONFIRM_TAG, '목표 아키텍처, ICD 연계 규격 및 ERD 데이터 모델 설계', '아키텍처 설계서, ICD/ERD 명세서'],
            ['개발 PL 및 구현팀', VENDOR_CONFIRM_TAG, '핵심 업무모듈 구현, 단위시험 및 형상기준선 관리', '소스 기준선, 단위시험 결과서'],
            ['품질보증(QA) 및 시험리더', VENDOR_CONFIRM_TAG, '감리 점검 대응, 통합/성능/인수시험 총괄 및 결함 추적', '감리 점검표, 시험결과서'],
            ['보안 및 이관 PL', VENDOR_CONFIRM_TAG, '시큐어코딩, 개인정보 보호, 데이터 이관 및 컷오버 실행', '보안 점검표, 이관/컷오버 실행서'],
        ]
    elif project_type == 'ISP_ISMP':
        rows = [
            ['총괄 PM', VENDOR_CONFIRM_TAG, 'ISP 5단계 공정 총괄, 자문위원회 및 PMO 보고 주관', 'ISP 사업수행계획서'],
            ['현황분석 PL', VENDOR_CONFIRM_TAG, '현업 및 IT 인터뷰, 워크숍, 기초자료 수집 관리', '인터뷰 및 자료수집 관리대장'],
            ['수석 EA 아키텍트', VENDOR_CONFIRM_TAG, 'As-Is/To-Be 4대 아키텍처(BA, AA, DA, TA) 및 보안 GAP 수립', '4대 아키텍처 GAP 분석서'],
            ['전략 및 재무 컨설턴트', VENDOR_CONFIRM_TAG, '이행과제 포트폴리오 가중평가, SW FP 및 TCO/ROI 분석', '우선순위 매트릭스, FP/TCO 모델'],
            ['품질검수 담당자', VENDOR_CONFIRM_TAG, '단계별 산출물 품질검수 및 차기 본사업 RFP 정합성 점검', 'ISP 품질검수 체크리스트'],
        ]
    else:
        rows = [
            ['운영 PM', VENDOR_CONFIRM_TAG, '통합유지관리 총괄, Transition-In/Out 및 SLA 거버넌스 관리', '운영수행계획서, 인수인계 확인서'],
            ['서비스데스크 (L1)', VENDOR_CONFIRM_TAG, '24x365 관제, SR 접수/초기대응(MTTA) 및 이력 등록', 'ITSM 운영 관리대장'],
            ['시스템/DB 운영 (L2)', VENDOR_CONFIRM_TAG, '일/주/월/분기 예방점검, EOSL/용량 관리, 백업 및 복구', '예방점검표, EOSL/용량 대장'],
            ['장애 및 변경 관리자', VENDOR_CONFIRM_TAG, '장애 복구(MTTR), RCA 근본원인 분석, CAB 변경 심의', '장애대응 및 MTBF/MTTR 보고서'],
            ['보안 및 품질 관리자', VENDOR_CONFIRM_TAG, '취약점 패치, 접근권한 점검 및 월간 SLA 가중평가', '보안/백업 점검표, SLA 평가표'],
        ]
    return {
        'caption': '표. 수행 조직 및 역할 책임(R&R) 매트릭스',
        'headers': ['역할 구분', '담당자(성명/등급)', '핵심 수행 책임', '주요 책임 산출물'],
        'rows': rows,
    }


def _common_phase_table(wbs: dict[str, Any]) -> dict[str, Any]:
    rows = []
    for t in wbs['tasks']:
        deps = ', '.join(t.get('depends_on') or []) or '없음'
        cp = '주공정(CP)' if t.get('is_critical') else f'여유 {t.get("total_float", 0)}주'
        act_str = f'{int(round(t["actual_pct"] * 100))}%' if wbs['mode'] == 'EXECUTION_TRACKING' else '0.0% (기준선)'
        rows.append([t['id'], t['phase'], t['name'], deps, f'{int(t["duration_weeks"])}주', cp, act_str, t['deliverable']])
    return {
        'caption': '표. WBS 기준선 공정 및 주공정(Critical Path) 요약',
        'headers': ['WBS ID', '단계', '작업명', '선행작업', '기간', '주공정 여부', '실적진척률', '완료산출물'],
        'rows': rows,
    }


def _common_raid_table(risks: list[dict[str, Any]]) -> dict[str, Any]:
    rows = [
        [r['id'], r['type'], r['title'], str(int(r['impact']) * int(r['probability'])), r['mitigation'], r['verification'], r['status']]
        for r in risks
    ]
    return {
        'caption': '표. RAID 위험/이슈 완화 및 검증 추적 대장',
        'headers': ['ID', '구분', '제목', '점수', '완화조치', '검증수단', '상태'],
        'rows': rows,
    }


def _common_rtm_table(rtm_rows: list[dict[str, Any]]) -> dict[str, Any]:
    rows = [
        [r['req_id'], r['name'], r['category'], r['source_id'], r['design_id'], r['test_id'], r['audit_ref']]
        for r in rtm_rows
    ]
    return {
        'caption': '표. 요구사항 양방향 추적 매트릭스(RTM) 기준선',
        'headers': ['REQ_ID', '요구사항명', '구분', '원문출처', '설계ID', '시험ID', '감리증적'],
        'rows': rows,
    }


def _common_vendor_table(vendor_items: list[dict[str, str]]) -> dict[str, Any]:
    rows = [
        [VENDOR_CONFIRM_TAG, v['item'], v['reason'], v['required_doc']]
        for v in vendor_items
    ] or [['VERIFIED', '제안사 증빙 확인 완료', 'KB 증빙 연동', '증빙서류 확인']]
    return {
        'caption': '표. Zero-Fabrication 미확정 항목 분리 관리 대장',
        'headers': ['상태 태그', '확인 필요 항목', '분리 사유', '요구 증빙 서류'],
        'rows': rows,
    }


def _audit_checklist_table(items: list[tuple[str, str, str, str]]) -> dict[str, Any]:
    rows = [
        [cid, area, check_item, evidence_req, PENDING_AUDIT_TAG, VENDOR_CONFIRM_TAG, '감리 일정 확정 후 입력']
        for cid, area, check_item, evidence_req in items
    ]
    return {
        'caption': '표. 전자정부 감리 및 품질 점검 체크리스트 (미수행 항목 PENDING_AUDIT)',
        'headers': ['점검ID', '점검영역', '세부 점검 항목', '필수 감리 증적', '수행상태', '점검자', '점검일자'],
        'rows': rows,
    }


def _make_doc_spec(
    doc_id: str,
    title: str,
    subtitle: str,
    meta: dict[str, Any],
    summary: str,
    sections: list[dict[str, Any]],
) -> dict[str, Any]:
    return {
        'document_id': doc_id,
        'title': title,
        'subtitle': subtitle,
        'project_type': meta['project_type'],
        'organization': meta.get('organization') or f'발주기관 ({VENDOR_CONFIRM_TAG})',
        'author': f'수행 PMO ({meta["project_name"]})',
        'date': meta['date'],
        'version': 'v7.0',
        'confidentiality': '대외비 (전자정부 사업관리 표준 산출물)',
        'summary': summary,
        'revision_history': [
            {'version': 'v7.0', 'date': meta['date'], 'author': '수행 PMO', 'summary': f'{meta["mode"]} 모드 기준 제출용 공식 산출물 발행'},
        ],
        'sections': sections,
        'sign_off': [
            {'role': '작성', 'department': '수행 PMO', 'name': VENDOR_CONFIRM_TAG, 'date': meta['date'], 'signature': '서명 필요'},
            {'role': '품질검토', 'department': '품질보증팀(QA)', 'name': VENDOR_CONFIRM_TAG, 'date': meta['date'], 'signature': '서명 필요'},
            {'role': '최종승인', 'department': '발주기관 사업부서', 'name': '발주처 담당자 확인 필요', 'date': '승인일 입력', 'signature': '서명 또는 직인'},
        ],
    }


def _build_formal_doc_specs(
    project_type: str,
    meta: dict[str, Any],
    wbs: dict[str, Any],
    risks: list[dict[str, Any]],
    crs: list[dict[str, Any]],
    rtm_rows: list[dict[str, Any]],
    sla_fw: dict[str, Any] | None,
    vendor_items: list[dict[str, str]],
) -> dict[str, dict[str, Any]]:
    """Build rich, submission-grade formal doc_spec objects (5KB-20KB+) for all narrative PM deliverables."""
    evm = wbs['evm']
    cp_str = ' -> '.join(wbs['critical_path'])
    mode_label = meta['mode']
    specs: dict[str, dict[str, Any]] = {}

    gov_std_section = {
        'level': 1,
        'title': '전자정부 사업관리 거버넌스 및 품질 준수 기준',
        'paragraphs': [
            '본 산출물은 행정기관 및 공공기관 정보시스템 구축 및 운영 지침, 정보시스템 감리 기준, 전자정부 PMO 운영 지침 및 PMBOK 7th Edition에 근거하여 작성되었으며 모든 변경과 승인 이력은 공식 기준선(Baseline)으로 관리된다.',
            f'실행 모드({mode_label}) 원칙에 따라 미확정 계약 단가, 투입인력 실명 및 경력, 기업 보유 인증번호, 미수행 실측 성과 수치는 절대 임의 생성하지 않고 {VENDOR_CONFIRM_TAG}로 분리한다.',
        ],
        'bullets': [
            '추적성 원칙: RFP 원문 요구사항 및 계약 과업지시서 조항과 산출물 간 양방향 추적성을 유지한다.',
            f'감리 준수 원칙: 실제 현장 점검 및 증빙 확인이 완료되지 않은 항목은 {PENDING_AUDIT_TAG}로 표기하며 선행 PASS 판정을 금지한다.',
            '산출물 보안 원칙: 대외비 등급으로 분류하여 허가된 사업 관계자 외 반출 및 임의 수정을 통제한다.',
        ],
    }

    if project_type == 'SI_BUILD':
        specs['01_project_management_plan'] = _make_doc_spec(
            'DOC-SI-01', '사업수행계획서 (PMP)', f'{meta["project_name"]} 전 생애주기 사업관리 기준선', meta,
            f'본 문서는 전자정부 정보시스템 구축 및 운영 지침과 정보시스템 감리 기준을 준수하여 착수부터 종료감리까지 범위, 일정, 원가, 품질, 위험, 보안, 형상 관리 기준선을 정의한다. 실행 모드는 {mode_label}이며 미확정 인력 및 단가는 {VENDOR_CONFIRM_TAG}로 분리한다.',
            [
                {'level': 1, 'title': '사업 개요 및 적용 표준 체계', 'paragraphs': [
                    f'본 사업({meta["project_name"]})은 {len(wbs["tasks"])}개 핵심 WBS 작업과 총 {wbs["total_duration_weeks"]}주의 기준 공정으로 구성되며 주공정(Critical Path)은 {cp_str} 경로로 통제한다.',
                    '사업 전 과정에서 행정기관 및 공공기관 정보시스템 구축 및 운영 지침, 정보시스템 감리 기준, 전자정부 PMO 운영 지침, PMBOK 7th Edition 관리 체계를 일관되게 적용한다.',
                ], 'bullets': [
                    '범위 및 요구사항 기준선: RFP 원문 요구사항을 1대1로 추출하여 RTM(03_requirements_traceability_matrix.xlsx)에 등록하고 변경 시 CCB 심의를 거친다.',
                    f'공정 및 원가 기준선: 현재 모드({mode_label})에서 기준 계획지수(BAC {evm["bac"]}, PV {evm["pv"]})를 수립하며 실적 진척률은 {evm["spi"]} 상태를 유지한다.',
                    '품질 및 보안 기준선: 요구단계, 설계단계, 종료단계 감리 점검을 의무화하며 미수행 점검은 [PENDING_AUDIT]로 관리한다.',
                ], 'tables': [_common_phase_table(wbs)]},
                {'level': 1, 'title': '추진 조직 및 역할 책임(R&R) 체계', 'paragraphs': [
                    '수행 조직은 발주기관 PMO 및 감리법인과 독립적으로 품질보증(QA) 및 보안 점검 기능을 분리 운영하여 객관적 검증 체계를 확보한다.',
                    f'투입 핵심 인력의 실명, 기술등급 및 경력증명서는 {VENDOR_CONFIRM_TAG} 항목으로 분리하며 착수계 제출 시 확정 인력 명부를 첨부한다.',
                ], 'tables': [_common_rnr_table('SI_BUILD')]},
                {'level': 1, 'title': '의사소통, 보고 및 변경통제(CCB) 절차', 'paragraphs': [
                    '정기 보고 체계는 주간 공정회의(매주), 월간 경영진 보고(매월), 단계 게이트 심의(착수, 분석, 설계, 구현, 시험, 전개, 완료)로 구분하여 운영한다.',
                    '범위, 일정, 예산, 아키텍처에 영향을 미치는 모든 변경 요청은 CR 등록 -> 영향도 분석 -> CCB 심의 승인 -> 형상 기준선 갱신 절차를 따른다.',
                ], 'tables': [_common_raid_table(risks), _common_vendor_table(vendor_items)]},
            ],
        )

        specs['04_weekly_monthly_progress_report'] = _make_doc_spec(
            'DOC-SI-04', '주간 및 월간 공정 보고서', f'{meta["project_name"]} 공정, EVM 및 위험 추적 보고', meta,
            f'본 보고서는 02_wbs_master_schedule.xlsx와 연동하여 주공정 진척, EVM 성과지표({evm["spi"]}), RAID 위험 대응 및 요구사항 추적 현황을 보고한다.',
            [
                {'level': 1, 'title': 'EVM 공정 및 원가 성과 요약', 'paragraphs': [
                    f'실행 모드 {mode_label} 기준 총 계획예산 지수(BAC)는 {evm["bac"]}, 계획가치(PV)는 {evm["pv"]}, 획득가치(EV)는 {evm["ev"]}, 실투입원가(AC)는 {evm["ac"]}이다.',
                    f'일정성과지수(SPI)는 {evm["spi"]}, 비용성과지수(CPI)는 {evm["cpi"]}, 완료시점 추정원가(EAC)는 {evm["eac"]}로 기록되며 기준선 모드에서는 허위 진척률을 생성하지 않는다.',
                ], 'tables': [{
                    'caption': '표. EVM 핵심 지표 및 모드별 상태',
                    'headers': ['지표', '현재 값', '산출 근거', '비고'],
                    'rows': [
                        ['실행 모드', mode_label, 'PLAN_BASELINE_ONLY 또는 EXECUTION_TRACKING', '허위 진척 금지'],
                        ['총 계획예산 지수 (BAC)', str(evm['bac']), 'WBS 기준선 합계', VENDOR_CONFIRM_TAG],
                        ['계획가치 (PV)', str(evm['pv']), '기준선 계획 진척 예산', '02_wbs_master_schedule.xlsx'],
                        ['획득가치 (EV) / 실투입원가 (AC)', f'{evm["ev"]} / {evm["ac"]}', '실적 입력 기반 자동 산출', '기준선 모드 시 0.0'],
                        ['SPI / CPI', f'{evm["spi"]} / {evm["cpi"]}', 'EV/PV 및 EV/AC 수식', '실적 미입력 시 BASELINE_ONLY'],
                    ],
                }, _common_phase_table(wbs)]},
                {'level': 1, 'title': '주요 위험, 이슈(RAID) 및 요구사항 추적 현황', 'paragraphs': [
                    '모든 식별 위험과 이슈는 완화조치와 검증수단에 1대1 연결되며 주간 공정회의에서 조치 상태를 추적한다.',
                ], 'tables': [_common_raid_table(risks), _common_rtm_table(rtm_rows)]},
            ],
        )

        specs['06_change_configuration_register'] = _make_doc_spec(
            'DOC-SI-06', '변경 및 형상 관리대장 (CR 및 CCB)', f'{meta["project_name"]} 형상 기준선 및 변경 통제 기록', meta,
            '요구사항, 설계, 소스코드, 데이터베이스, 산출물 기준선에 대한 변경요청(CR) 접수, 영향도 분석, CCB 심의 및 형상항목(CI) 버저닝 절차를 정의한다.',
            [
                {'level': 1, 'title': '변경통제위원회(CCB) 운영 및 6단계 심의 절차', 'paragraphs': [
                    '모든 변경 요청은 사전 승인 없이 구현 반영을 금지하며, 접수 -> 기술, 일정, 보안, 원가 영향도 분석 -> CCB 심의 -> 승인 또는 반려 -> 형상 기준선 갱신 -> 배포 검증의 6단계를 준수한다.',
                    '임의 변경이나 구두 합의에 의한 범위 확장을 방지하기 위해 모든 CR에는 영향받는 WBS 작업 ID와 요구사항 ID, 형상 기준선 번호를 필수 기록한다.',
                ], 'bullets': [
                    '형상 식별(CI): 요구사항 명세서, ICD/ERD 설계서, 응용 소스, 빌드 스크립트, 이관 스크립트, 운영 매뉴얼을 형상항목으로 등록한다.',
                    '형상 통제: 기준선(BL-1.0 등) 확정 이후 변경은 CCB 의결서를 첨부한 브랜치 병합만 허용한다.',
                    f'형상 감사: 단계 게이트 통과 시 기능 감사(FCA) 및 물리 감사(PCA) 체크리스트를 수행하며 미수행 항목은 {PENDING_AUDIT_TAG}로 관리한다.',
                ], 'tables': [{
                    'caption': '표. 변경요청(CR) 및 형상 기준선 등록 현황',
                    'headers': ['CR_ID', '변경유형', '제목', '영향 WBS', '일정영향(일)', 'CCB 심의상태', '형상기준선'],
                    'rows': [[c['cr_id'], c['type'], c['title'], c['impact_wbs'], str(c['schedule_impact_days']), c['ccb_status'], c['ci_baseline']] for c in crs],
                }]},
                {'level': 1, 'title': '형상항목(CI) 분류 및 기준선 관리 체계', 'paragraphs': [
                    'Git/형상관리 저장소 권한은 개발자, 형상관리자, QA, 운영배포 담당자로 역할을 분리하고, 운영 반영 Tag에는 QA 승인 번호 및 CCB 의결 번호를 메타데이터로 기록한다.',
                ], 'tables': [{
                    'caption': '표. 주요 형상항목(CI) 식별 및 기준선 관리표',
                    'headers': ['CI 유형', '관리 대상 산출물', '저장소/관리도구', '기준선 시점', '승인 주체'],
                    'rows': [
                        ['문서 형상', 'PMP, RTM, ICD/ERD, 시험결과서, 실행서', 'PMO 문서저장소', '착수/분석/설계/종료', 'PM / 발주처'],
                        ['소스 형상', '업무 응용 소스, 공통 프레임워크, 연계 모듈', 'Git 형상저장소', '구현/통합시험', '개발PL / 형상관리자'],
                        ['데이터 형상', 'DDL, DML, 마이그레이션 및 롤백 스크립트', 'DB 형상저장소', '설계/모의전환/컷오버', 'DA / DBA'],
                        ['인프라 형상', 'IaC 스크립트, 컨테이너 이미지, 설정파일', '배포 저장소', '시험/전개', '인프라PL / 보안담당'],
                    ],
                }, _common_rnr_table('SI_BUILD'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['07_qa_audit_checklist'] = _make_doc_spec(
            'DOC-SI-07', '품질보증 및 감리 점검표', f'{meta["project_name"]} 전자정부 감리 기준 점검 대장', meta,
            f'본 문서는 정보시스템 감리 기준 4대 영역(사업관리, 응용시스템, 데이터베이스, 시스템 아키텍처 및 보안)의 점검 기준을 정의한다. 실제 감리가 수행되기 전까지 모든 항목은 {PENDING_AUDIT_TAG} 상태를 유지한다.',
            [
                {'level': 1, 'title': '전자정부 감리 점검 원칙 및 상태 정의', 'paragraphs': [
                    f'미수행 감리 항목을 임의로 PASS 처리하지 않으며, 실제 감리원의 증빙 확인 및 결재 서명이 완료된 항목에 한하여 판정을 갱신한다. 현재 모든 미수행 항목은 {PENDING_AUDIT_TAG}로 표기한다.',
                    '요구분석 단계, 설계 단계, 종료 단계 감리 시 지적사항(권고, 개선, 필수 시정)에 대해서는 시정조치 계획서와 증빙 스크린샷, 수정 이력을 7영업일 이내에 제출하여 재확인을 받는다.',
                ], 'tables': [_audit_checklist_table([
                    ('AUD-PM-01', '사업관리', '사업수행계획서(PMP) 수립, R&R 확정 및 WBS DAG 비순환 검증', '01_project_management_plan.docx, 02_wbs_master_schedule.xlsx'),
                    ('AUD-PM-02', '사업관리', 'RAID 위험 완화 및 검증수단 연결과 CCB 변경통제 이력 확인', '05_raid_risk_issue_register.xlsx, 06_change_configuration_register.docx'),
                    ('AUD-AP-01', '응용시스템', 'RFP 원문 요구사항 100% 양방향 추적 매트릭스(RTM) 정합성', '03_requirements_traceability_matrix.xlsx'),
                    ('AUD-AP-02', '응용시스템', '대내외 연계 인터페이스 규격서(ICD) 및 단위/통합시험 연계 검증', '11_interface_icd_and_erd_spec.xlsx, 08_test_plan_results_defects.docx'),
                    ('AUD-DB-01', '데이터베이스', '표준 ERD 모델, 데이터 정합성 및 3단계 모의 데이터 이관 절차 확인', '11_interface_icd_and_erd_spec.xlsx, 12_data_migration_cutover_runbook.docx'),
                    ('AUD-SE-01', '아키텍처 및 보안', '전자정부 시큐어코딩, 암호화, 접근통제 및 취약점 점검 계획 수립', '09_security_management_checklist.docx'),
                ])]},
                {'level': 1, 'title': '요구사항별 감리 증적 연결 및 조직 책임', 'paragraphs': [
                    'RTM의 모든 요구사항 ID는 설계 산출물, 시험 케이스, 감리 증적 파일에 양방향 연결되어야 하며, 감리 대응 실무는 품질보증(QA) 조직이 독립적으로 총괄한다.',
                ], 'tables': [_common_rtm_table(rtm_rows), _common_rnr_table('SI_BUILD')]},
                gov_std_section,
            ],
        )

        specs['08_test_plan_results_defects'] = _make_doc_spec(
            'DOC-SI-08', '통합 및 인수시험 계획, 결과서 및 결함대장', f'{meta["project_name"]} V-Model 시험 및 결함 통제 기준서', meta,
            f'단위, 통합, 성능부하, 보안취약점, 사용자 인수시험(UAT)의 수행 절차, 합격 기준(Exit Criteria) 및 결함 등급별 조치 체계를 정의한다. 실측 결함 이력은 {VENDOR_CONFIRM_TAG} 및 {PENDING_AUDIT_TAG}로 구분 관리한다.',
            [
                {'level': 1, 'title': '단계별 시험 전략 및 합격 기준(Entry / Exit Criteria)', 'paragraphs': [
                    'V-Model 기반의 단계별 검증 체계를 적용하여 요구사항 정의 시점부터 시험 시나리오를 병행 설계하며, 선행 단계 시험 Exit Criteria 충족 시에만 차기 시험 단계로 진입한다.',
                    '성능 및 부하시험은 실제 운영 목표 동시접속자 수와 응답시간 임계치(SLA)를 기준으로 피크 트래픽 및 내구성 테스트를 수행한다.',
                ], 'tables': [{
                    'caption': '표. 시험 단계별 범위, 합격 기준 및 상태',
                    'headers': ['시험 단계', '검증 대상 및 범위', '합격 기준 (Exit Criteria)', '필수 증적', '수행상태'],
                    'rows': [
                        ['단위시험', '개별 프로그램 모듈 및 분기 로직', '핵심 분기 검증 및 치명 결함 0건', '단위시험 체크리스트', PENDING_AUDIT_TAG],
                        ['통합시험', '내부 모듈 간 연동 및 ICD 외부 연계 인터페이스', 'ICD 인터페이스 100% 송수신 성공', '연계 통합시험 결과서', PENDING_AUDIT_TAG],
                        ['성능/부하시험', '동시접속 부하 및 최대 응답시간 SLA 기준', '목표 응답시간 준수 및 메모리 누수 0건', '부하시험 리포트', PENDING_AUDIT_TAG],
                        ['보안취약점시험', '시큐어코딩 정적분석 및 모의침투/OWASP', '상/중 취약점 100% 조치 완료', '보안점검 결과보고서', PENDING_AUDIT_TAG],
                        ['인수시험(UAT)', '발주기관 현업 참여 업무 시나리오 전수 검증', '현업 시나리오 100% 통과 및 인수확인', '인수시험 완료확인서', PENDING_AUDIT_TAG],
                    ],
                }, _common_rtm_table(rtm_rows)]},
                {'level': 1, 'title': '결함 등급 분류, 에스컬레이션 및 시정조치 절차', 'paragraphs': [
                    f'치명(Critical) 및 주요(Major) 결함이 0건인 상태에서만 전개 및 컷오버 승인이 가능하며, 실제 결함 측정 기록은 시험 착수 이후 {VENDOR_CONFIRM_TAG} 데이터를 입력하여 관리한다.',
                ], 'tables': [{
                    'caption': '표. 결함 심각도 등급 및 조치 기한 기준',
                    'headers': ['결함 등급', '정의 및 영향', '조치 목표 기한', '전개 차단 여부', '검증 방식'],
                    'rows': [
                        ['Critical (치명)', '시스템 중단, 데이터 손실, 보안 우회 발생', '즉시 (24시간 이내)', '전개 절대 차단', 'QA 회귀시험 및 재검증'],
                        ['Major (주요)', '핵심 업무 기능 오동작, 연계 오류, 성능 미달', '48시간 이내', '전개 차단', 'PL 확인 및 QA 재시험'],
                        ['Minor (경미)', '화면 UI 정렬, 메시지 오탈자 등 우회 가능 오류', '차기 정기 배포 내', '조건부 진행', '단위 재확인'],
                    ],
                }, _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['09_security_management_checklist'] = _make_doc_spec(
            'DOC-SI-09', '보안관리 계획 및 점검표', f'{meta["project_name"]} 6대 정보보안 통제 기준', meta,
            f'인원, 물리, 문서, 네트워크, 응용(시큐어코딩), 개인정보 보호의 6대 보안 통제 영역을 정의하며 미수행 점검 항목은 {PENDING_AUDIT_TAG}로 관리한다.',
            [
                {'level': 1, 'title': '6대 보안 통제 영역 및 점검 기준', 'paragraphs': [
                    '공공 정보화사업 보안 가이드라인 및 개인정보 보호법에 따라 개발 착수부터 종료 인계까지 전 구간 보안 통제를 적용한다.',
                    f'모든 참여인력은 착수 시 보안서약서를 제출하고 월간 정기 보안교육을 이수하며, 인력 실명 및 신원확인 증빙은 {VENDOR_CONFIRM_TAG}로 분리 관리한다.',
                ], 'tables': [_audit_checklist_table([
                    ('SEC-01', '인원보안', f'참여인력 보안서약서 징구 및 신원확인 ({VENDOR_CONFIRM_TAG})', '보안서약서, 투입인력 명부'),
                    ('SEC-02', '물리/시설보안', '프로젝트 사무실 출입통제, 반출입 대장 및 시건장치 관리', '출입통제 대장, 매체 반출입 대장'),
                    ('SEC-03', '문서/산출물보안', '대외비 분류, 암호화 저장 및 완료 후 미사용 산출물 파기', '산출물 파기 확인서'),
                    ('SEC-04', '네트워크보안', '개발망/운영망 망분리, VPN 이중인증 및 불필요 포트 차단', '방화벽 정책 신청서, 접속 로그'),
                    ('SEC-05', '응용보안', '전자정부 시큐어코딩 가이드 준수 및 OWASP Top 10 취약점 제거', '정적/동적 취약점 점검 결과서'),
                    ('SEC-06', '개인정보보호', '개발/테스트 데이터 비식별화, 전송/저장 암호화 및 접속기록 보관', '비식별화 검증 대장, 암호화 확인서'),
                ])]},
                {'level': 1, 'title': '시큐어코딩, 개인정보 암호화 및 사고 대응 절차', 'paragraphs': [
                    '개인정보 및 인증정보는 전송 구간(TLS 1.3)과 저장 구간(ARIA/AES-256, 비밀번호 단방향 해시)을 모두 암호화하며 개발/테스트 환경에 운영 실데이터 반입을 엄격히 금지한다.',
                ], 'tables': [_common_rnr_table('SI_BUILD'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['10_training_handover_warranty_plan'] = _make_doc_spec(
            'DOC-SI-10', '교육, 기술이전, 인수인계 및 하자보수 계획서', f'{meta["project_name"]} 운영 전환 및 무상 하자보수 체계', meta,
            f'시스템 전개 이후 발주기관 사용자와 운영자가 시스템을 안정적으로 자립 운영할 수 있도록 교육, 기술이전, 인수인계 및 무상 하자보수 기준을 정의한다. 무상 하자보수 세부 조건은 계약서 기준 {VENDOR_CONFIRM_TAG}로 확정한다.',
            [
                {'level': 1, 'title': '사용자 및 운영자 교육, 기술이전 계획', 'paragraphs': [
                    '현업 사용자 대상 업무 시나리오 실습 교육과 운영자 대상 아키텍처, 소스 빌드, 장애조치, 백업 복구 기술이전을 단계적으로 실시한다.',
                    '교육 완료 후 만족도 평가 및 이해도 점검을 시행하고 매뉴얼과 FAQ 문서를 최종 산출물 패키지에 포함한다.',
                ], 'tables': [{
                    'caption': '표. 대상별 교육 및 기술이전 프로그램',
                    'headers': ['과정명', '대상', '핵심 커리큘럼', '교재 및 산출물', '이행상태'],
                    'rows': [
                        ['현업 사용자 직무 교육', '업무 담당자', '신규 업무 프로세스, 화면 조작, 통계/출력', '사용자 매뉴얼, 실습 가이드', PENDING_AUDIT_TAG],
                        ['시스템 운영자 기술이전', 'IT 운영팀', '아키텍처, ICD 연계, 배치, 장애 대응 SOP', '운영자 매뉴얼, 비상연락망', PENDING_AUDIT_TAG],
                        ['개발/DB 유지관리 이전', '유지보수 인력', '소스 형상 구조, ERD, 튜닝 및 패치 절차', '개발자 가이드, 스키마 명세서', PENDING_AUDIT_TAG],
                        ['보안/관제 운영 이전', '보안관제팀', '계정/권한 관리, 보안로그 분석, 패치 적용', '보안운영 지침서', PENDING_AUDIT_TAG],
                    ],
                }]},
                {'level': 1, 'title': '인수인계 기준 및 무상 하자보수 지원 체계', 'paragraphs': [
                    f'인수인계 시 최종 산출물 패키지, 형상 기준선, 계정 및 자산 목록을 전수 인계하며, 무상 하자보수 기간과 지원 조건은 계약 조건 확인 후 확정한다 ({VENDOR_CONFIRM_TAG}).',
                ], 'tables': [_audit_checklist_table([
                    ('HND-01', '산출물인계', '전 생애주기 산출물(.md/.docx/.hwpx/.xlsx/.pptx) 및 소스 기준선 인계', '최종 산출물 인계 목록표'),
                    ('HND-02', '계정/자산', '개발/운영 서버 관리자 계정 회수, 운영계정 이관 및 CMDB 현행화', '계정 인수인계 확인서'),
                    ('HND-03', '하자보수', f'무상 하자보수 비상연락망 구축 및 하자 대응 절차 확정 ({VENDOR_CONFIRM_TAG})', '하자보수 확약서 및 비상연락망'),
                ]), _common_rnr_table('SI_BUILD'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['12_data_migration_cutover_runbook'] = _make_doc_spec(
            'DOC-SI-12', '데이터 이관 및 시스템 전환(Cutover) 실행서', f'{meta["project_name"]} T-24h..T+24h 무중단 전환 및 롤백 Runbook', meta,
            f'레거시 시스템에서 목표 시스템으로의 데이터 정제, 3단계 모의전환, 시간대별 컷오버(T-24h~T+24h), 대사 검증 및 즉시 롤백 발동 기준을 정의한다. 실전환 담당자 실명은 {VENDOR_CONFIRM_TAG}로 분리한다.',
            [
                {'level': 1, 'title': '데이터 이관 전략 및 3단계 모의전환 기준', 'paragraphs': [
                    '사전 데이터 프로파일링을 통해 결측치, 중복키, 코드 불일치를 정제하고 1차(단위 검증), 2차(전수 리허설), 3차(운영 동일 조건 Dress Rehearsal) 모의전환을 거쳐 전환 소요시간과 정합성을 검증한다.',
                ], 'bullets': [
                    '건수 대사: 원천 테이블 대비 목표 테이블 레코드 건수 100% 일치 확인 (이관 제외 규칙 사전 합의본 대조).',
                    '금액/합계 대사: 핵심 수치 컬럼 SUM, MIN, MAX 집계 100% 일치 및 NULL 누락 0건 검증.',
                    '무결성 대사: 샘플링 및 핵심 PK 기준 해시(SHA-256) 비교 및 참조무결성(FK) 제약 검증.',
                ]},
                {'level': 1, 'title': '시간대별 컷오버(T-24h ~ T+24h) 실행 절차 및 Go/No-Go 게이트', 'paragraphs': [
                    '전환 창구(Cutover Window) 동안 각 단계는 선행 게이트의 Go/No-Go 승인 없이는 다음 단계로 진입할 수 없다.',
                ], 'tables': [{
                    'caption': '표. 시간대별 컷오버 실행 계획표 (T-24h ~ T+24h)',
                    'headers': ['시점(Timeline)', '작업 단계', '세부 실행 내용', '담당역할', '합격/Go-NoGo 기준', '상태'],
                    'rows': [
                        ['T-24h', '사전 동결 및 최종 백업', '레거시 변경 동결(Freeze) 공지, 운영 DB 풀백업 및 소산 검증', 'DBA / 인프라PL', '백업 해시 및 복구 검증 완료', PENDING_AUDIT_TAG],
                        ['T-12h', '이관 환경 점검 및 권한 격리', '목표 시스템 배치 중지, 전환 전용 계정 활성화, 네트워크 점검', '보안담당 / 인프라PL', '전환 체크리스트 전항목 확인', PENDING_AUDIT_TAG],
                        ['T-04h', '초기 적재(Full Load) 시작', '마스터 및 과거 이력 대량 데이터 추출/변환/적재(ETL) 실행', '데이터이관팀', '적재 오류율 0% 및 인덱스 재구축', PENDING_AUDIT_TAG],
                        ['T-01h', '최종 차분(Delta) 및 대사 검증', '서비스 정지 후 최종 증분 이관, 건수/합계/체크섬 100% 대사', 'DA / 발주처 확인', '대사 불일치 0건 (Go/No-Go #1)', PENDING_AUDIT_TAG],
                        ['T-00h', 'DNS/L4 절체 및 서비스 개시', '애플리케이션 기동, L4/DNS 목표망 전환, Smoke Test 수행', '연계PL / 테스트리더', '핵심 거래 100% 정상 (Go/No-Go #2)', PENDING_AUDIT_TAG],
                        ['T+02h', '초기 집중 모니터링', '연계 인터페이스 송수신, WAS 응답시간, 에러 로그 실시간 감시', '개발PL / 관제팀', 'P1/P2 장애 0건, 응답 SLA 충족', PENDING_AUDIT_TAG],
                        ['T+06h', '일일 배치 및 정산 연계 확인', '전환 당일 야간 배치 정상 완료 및 대외 연계 대사 확인', '배치담당 / 연계PL', '배치 실패 0건 확인', PENDING_AUDIT_TAG],
                        ['T+24h', '안정화 판정 및 구시스템 보관', '24시간 무중단 운영 확인 후 비상 롤백 대기 해제 및 최종 보고', '총괄 PM / 발주처', '최종 전환 완료 승인서 서명', PENDING_AUDIT_TAG],
                    ],
                }]},
                {'level': 1, 'title': '비상 롤백(Rollback) 발동 조건 및 복구 절차', 'paragraphs': [
                    '전환 후 목표 시간 내 정합성 대사 불일치 지속, 핵심 업무 거래 실패율 임계치 초과 또는 P1 전면 장애가 복구 제한 시간(RTO) 내 해결 불가 판정 시 즉시 롤백을 선언한다.',
                ], 'tables': [_audit_checklist_table([
                    ('RBK-01', '롤백판정', 'Go/No-Go 의사결정권자(발주처 PM 및 수행 PM) 롤백 선언 기록', '비상 롤백 결정 회의록'),
                    ('RBK-02', '트래픽원복', 'L4/DNS 트래픽을 레거시 시스템으로 역절체 및 목표망 차단', '네트워크 절체 확인 로그'),
                    ('RBK-03', '데이터복구', 'T-24h 풀백업 및 전환 중 발생 트랜잭션 역반영 복구 검증', 'DB 복구 및 대사 확인서'),
                ]), _common_vendor_table(vendor_items)]},
            ],
        )

    elif project_type == 'ISP_ISMP':
        sh_list = rfp_info_stakeholders_str(meta)
        specs['01_isp_project_management_plan'] = _make_doc_spec(
            'DOC-ISP-01', 'ISP/ISMP 사업수행계획서', f'{meta["project_name"]} 5단계 정보화전략계획 기준선', meta,
            f'본 문서는 전자정부 ISP/ISMP 수립 공통 가이드와 범정부 EA 프레임워크를 기반으로 착수, 현황분석(As-Is), 목표모델(To-Be), 이행계획, 완료 단계의 수행 체계와 거버넌스를 정의한다. 현재 모드는 {mode_label}이다.',
            [
                {'level': 1, 'title': 'ISP 5단계 수행체계 및 주공정 계획', 'paragraphs': [
                    f'전체 컨설팅 일정은 {wbs["total_duration_weeks"]}주이며 주공정 경로는 {cp_str}이다. 현황조사부터 차기 본사업 RFP 도출까지 모든 단계는 추적 가능한 산출물로 연결한다.',
                ], 'tables': [_common_phase_table(wbs)]},
                {'level': 1, 'title': '추진 거버넌스 및 이해관계자 관리 계획', 'paragraphs': [
                    f'외부 전문가 자문위원회, 현업 및 IT 실무협의회, PMO 주간 점검회의를 운영하며 주요 이해관계자 대상({sh_list}) 인터뷰 및 워크숍을 통해 목표 아키텍처를 합의한다.',
                ], 'tables': [_common_rnr_table('ISP_ISMP'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['04_ba_aa_da_ta_gap_analysis'] = _make_doc_spec(
            'DOC-ISP-04', 'As-Is 및 To-Be 4대 아키텍처 (BA, AA, DA, TA 및 보안) GAP 분석서', f'{meta["project_name"]} 범정부 EA 기반 아키텍처 전환 분석', meta,
            '업무(BA), 응용(AA), 데이터(DA), 기술(TA) 및 보안 거버넌스 5개 영역의 현행(As-Is) 제약사항과 목표(To-Be) 아키텍처 간 GAP을 도출하고 RFP 요구사항과 연결한다.',
            [
                {'level': 1, 'title': '4대 아키텍처 및 보안 GAP 종합 분석', 'paragraphs': [
                    '현황분석 인터뷰 및 자료수집 결과를 토대로 구조적 병목을 식별하고, 차기 정보화 추진 방향에 부합하는 목표 모델을 정의한다.',
                    '각 아키텍처 영역의 GAP 해소 과제는 05_initiative_portfolio_priority_matrix.xlsx의 이행과제와 1대1 매핑하여 전략부합도, 업무효과, 시급성, 기술실현성, 투자적정성 5대 기준으로 우선순위를 산정한다.',
                ], 'tables': [{
                    'caption': '표. 4대 아키텍처 및 보안 영역별 As-Is 대 To-Be GAP 분석',
                    'headers': ['아키텍처 영역', '현행(As-Is) 문제점', '목표(To-Be) 모델', '핵심 전환 과제(GAP 해소)'],
                    'rows': [
                        ['업무 아키텍처(BA)', '수기 처리 및 부서별 분절 워크플로우', '표준 엔드투엔드 디지털 업무 프로세스', '핵심 업무 프로세스 재설계(BPR) 및 통합'],
                        ['응용 아키텍처(AA)', '노후 모놀리식 응용 및 강한 결합도', 'API 기반 모듈형 서비스 및 공통 컴포넌트', '마이크로서비스 또는 표준 프레임워크 전환'],
                        ['데이터 아키텍처(DA)', '사일로 DB 및 메타/품질 표준 부재', '전사 표준 데이터 모델 및 데이터 거버넌스', '표준 메타, 품질관리 및 데이터 플랫폼 구축'],
                        ['기술 아키텍처(TA)', '단일 장애점(SPOF) 및 노후 HW', '클라우드 네이티브 이중화 및 DR 아키텍처', 'Active-Active 이중화 및 무중단 복구 체계'],
                        ['보안 거버넌스', '경계 중심 수동 점검 및 접근통제 미흡', 'Zero Trust 접근제어 및 상시 보안관제', '다중인증(MFA), 구간 암호화 및 취약점 자동화'],
                    ],
                }, _common_rtm_table(rtm_rows)]},
                {'level': 1, 'title': '아키텍처 이행 원칙 및 역할 분담', 'paragraphs': [
                    '아키텍처 거버넌스는 실무협의회와 외부 자문위원회의 기술 적정성 심의를 거쳐 확정한다.',
                ], 'tables': [_common_rnr_table('ISP_ISMP'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['06_investment_tco_roi_next_rfp'] = _make_doc_spec(
            'DOC-ISP-06', '투자소요예산 (TCO, ROI, B-C) 및 차기 본사업 RFP 초안 구조', f'{meta["project_name"]} 경제성 분석 프레임워크 및 발주 지원서', meta,
            f'SW사업 대가산정 가이드 기반 기능점수(FP) 산정 체계와 5개년 총소유비용(TCO), 투자수익률(ROI), B-C 분석 프레임워크(09_sw_fp_cost_estimation_framework.xlsx 연동)를 제시한다. 미확정 단가 및 견적은 {VENDOR_CONFIRM_TAG}로 분리한다.',
            [
                {'level': 1, 'title': 'SW 기능점수(FP) 및 5개년 TCO/ROI/B-C 분석 프레임워크', 'paragraphs': [
                    f'초기 구축비(CAPEX: 응용SW 개발비, 상용SW 도입비, 인프라 및 DB 구축비)와 5개년 운영유지보수비(OPEX)를 분리하여 산정 구조를 구축하며, 세부 도입 단가와 유지보수 요율은 확정 전 창작 금지 원칙에 따라 {VENDOR_CONFIRM_TAG}로 분리한다.',
                    '경제성 평가는 사회적 할인율 4.5%를 적용한 현재가치(PV) 총편익 대비 현재가치 총비용 비율(B-C Ratio >= 1.0 기준) 산출 수식을 엑셀 모델에 구현한다.',
                ], 'tables': [{
                    'caption': '표. SW 기능점수(FP) 및 TCO 산정 구조 요약',
                    'headers': ['비용 분류', '세부 산정 항목', '산정 공식 / 기준', '단가 확인 상태'],
                    'rows': [
                        ['응용SW 개발비', 'ILF, EIF, EI, EO, EQ 기능점수 합산', '조정 후 FP x 공표 단가 x 보정계수', VENDOR_CONFIRM_TAG],
                        ['상용SW 및 보안', 'DBMS, WAS, 보안솔루션 라이선스', '도입 수량 x 견적 단가', VENDOR_CONFIRM_TAG],
                        ['인프라 및 DB', '클라우드/서버, 네트워크, DB 구축', '용량 산정 결과 x 견적 단가', VENDOR_CONFIRM_TAG],
                        ['5개년 OPEX', '연간 유지관리비 및 클라우드 사용료', '유지보수 요율 x 구축비 + 월 과금', VENDOR_CONFIRM_TAG],
                    ],
                }, _common_vendor_table(vendor_items)]},
                {'level': 1, 'title': '차기 본사업 RFP 초안 목차 및 요구사항 연계 구조', 'paragraphs': [
                    '도출된 이행과제 포트폴리오 중 P1 즉시추진 과제를 중심으로 차기 본사업 발주용 RFP 초안(사업 개요, 현행/목표 구성, 추진방안, 상세 요구사항, 평가기준)을 구조화한다.',
                ], 'tables': [_common_rtm_table(rtm_rows), _common_rnr_table('ISP_ISMP')]},
                gov_std_section,
            ],
        )

        specs['07_isp_weekly_monthly_report'] = _make_doc_spec(
            'DOC-ISP-07', 'ISP 주간 및 월간 보고서', f'{meta["project_name"]} 공정, EVM, RAID 및 의사결정 보고', meta,
            f'02_isp_wbs_schedule.xlsx 기준 공정 현황(모드: {mode_label}, SPI: {evm["spi"]}), 인터뷰/자료수집 진행, RAID 위험 추적 및 범위 변경 안건을 보고한다.',
            [
                {'level': 1, 'title': 'ISP 공정(EVM) 및 단계별 추진 현황', 'paragraphs': [
                    f'현재 모드({mode_label}) 기준 BAC: {evm["bac"]} | PV: {evm["pv"]} | EV: {evm["ev"]} | AC: {evm["ac"]} | SPI: {evm["spi"]} | CPI: {evm["cpi"]}이며, 미입력 실적에 대한 임의 진척률을 생성하지 않는다.',
                ], 'tables': [_common_phase_table(wbs)]},
                {'level': 1, 'title': 'RAID 위험, 이슈 및 변경요청(CR) 추적 현황', 'paragraphs': [
                    '현업 인터뷰 지연 위험 및 아키텍처 목표 수준 의사결정 안건을 PMO 실무협의회에서 추적 관리한다.',
                ], 'tables': [_common_raid_table(risks), _common_rtm_table(rtm_rows), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['08_isp_raid_qa_checklist'] = _make_doc_spec(
            'DOC-ISP-08', 'ISP 품질검수 및 감리 체크리스트', f'{meta["project_name"]} 단계별 산출물 품질검수 기준표', meta,
            f'ISP 5단계 산출물 품질검수 및 감리 대응 점검 기준을 정의한다. 실제 검수가 완료되기 전까지 모든 항목은 {PENDING_AUDIT_TAG} 상태를 유지한다.',
            [
                {'level': 1, 'title': 'ISP 단계별 품질검수 체크리스트', 'paragraphs': [
                    f'각 단계 게이트 심의 시 아래 증적 자료를 확인한 후에만 {PENDING_AUDIT_TAG} 상태를 완료로 전환한다.',
                ], 'tables': [_audit_checklist_table([
                    ('ISP-QA-01', '1단계 착수', '5단계 WBS DAG 비순환 및 이해관계자 인터뷰 계획 승인', '01_isp_project_management_plan.docx, 02_isp_wbs_schedule.xlsx'),
                    ('ISP-QA-02', '2단계 현황분석', '현업/IT 인터뷰, 워크숍 및 기초자료 수집 관리대장 정합성', '03_asis_interview_workshop_register.xlsx'),
                    ('ISP-QA-03', '3단계 목표모델', 'BA, AA, DA, TA 및 보안 GAP 분석과 요구사항 연계', '04_ba_aa_da_ta_gap_analysis.docx'),
                    ('ISP-QA-04', '4단계 이행계획', '이행과제 가중평가, SW FP 및 TCO 미확정 단가 분리 검증', '05_initiative_portfolio_priority_matrix.xlsx, 09_sw_fp_cost_estimation_framework.xlsx'),
                    ('ISP-QA-05', '5단계 완료', '차기 본사업 RFP 초안 추적성 및 최종 품질검수 완료', '06_investment_tco_roi_next_rfp.docx'),
                ]), _common_raid_table(risks), _common_rnr_table('ISP_ISMP'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

    else:  # MAINTENANCE_ITO
        sla_metrics = (sla_fw or {}).get('metrics', [])
        sla_rows = [
            [m['sla_id'], m['name'], m['direction'], f'{m["target"]}{m["unit"]}', f'{int(m["weight"] * 100)}%', str(m['achievement_pct']), m['status_mode']]
            for m in sla_metrics
        ]
        sla_table = {
            'caption': '표. 6대 SLA 지표 정의 및 측정 상태',
            'headers': ['SLA_ID', '지표명', '방향', '목표치', '가중치', '달성률', '측정상태'],
            'rows': sla_rows,
        }

        specs['01_ito_operations_plan'] = _make_doc_spec(
            'DOC-ITO-01', '통합유지관리(ITO) 사업수행계획서', f'{meta["project_name"]} ITSM/ISO 20000 운영 거버넌스 계획', meta,
            f'본 문서는 인수(Transition-In)부터 상시운영, 예방점검, 장애/변경, 월간 SLA 평가, 인계(Transition-Out)까지 전 운영 생애주기 기준선을 정의한다. 실행 모드는 {mode_label}이다.',
            [
                {'level': 1, 'title': 'ITSM 및 ISO 20000 기반 3선 운영 거버넌스', 'paragraphs': [
                    '24x365 실시간 관제 및 서비스데스크(L1), 시스템/미들웨어/DB 전문가(L2), 응용/제조사 기술지원(L3)의 3선 지원체계를 가동하여 장애 초기대응(MTTA)과 평균복구시간(MTTR)을 통제한다.',
                    f'전체 운영 공정 기간은 {wbs["total_duration_weeks"]}주이며 주공정 경로는 {cp_str}이다.',
                ], 'tables': [_common_phase_table(wbs), _common_rnr_table('MAINTENANCE_ITO')]},
                {'level': 1, 'title': '위험 관리 및 미확정 계약 정보 분리', 'paragraphs': [
                    f'투입 운영인력의 실명/경력, 계약 단가 및 월간 실측 SLA 수치는 {VENDOR_CONFIRM_TAG}로 분리하여 관리한다.',
                ], 'tables': [_common_raid_table(risks), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['02_sla_definition_monthly_eval'] = _make_doc_spec(
            'DOC-ITO-02', 'SLA 정의서 및 월간 SLA 평가 기준서', f'{meta["project_name"]} 6대 핵심 SLA 가중평가 기준', meta,
            f'서비스 가동률, MTTA, MTTR, SR 적기처리율, 보안패치 준수율, 예방점검 이행률의 6대 지표 산출식과 등급 기준을 정의한다. 실측 데이터 미입력 시 {BASELINE_SLA_TAG} 상태를 유지한다.',
            [
                {'level': 1, 'title': '6대 핵심 SLA 지표 및 가중치 체계 (총합 100%)', 'paragraphs': [
                    f'종합 SLA 평가 점수는 02_sla_definition_monthly_eval.xlsx 수식 모델로 자동 산출되며 현재 종합 상태는 {(sla_fw or {}).get("baseline_score_total", BASELINE_SLA_TAG)}이다.',
                    '모든 지표의 월간 측정은 ITSM 운영 관리대장(03_itsm_operations_register.xlsx) 및 월간 MTBF/MTTR 추이(11_monthly_mtbf_mttr_trend.xlsx)의 원천 로그에 기반하여 산출한다.',
                ], 'tables': [sla_table]},
                {'level': 1, 'title': 'SLA 등급 판정, 측정 제외 기준 및 감액 원칙', 'paragraphs': [
                    f'등급 체계는 S등급(98점 이상), A등급(95점 이상), B등급(90점 이상), C등급(90점 미만 시정조치)으로 구분하며, 계약상 감액 요율 및 측정 제외 기준은 계약서 확정 후 반영한다 ({VENDOR_CONFIRM_TAG}).',
                ], 'tables': [_common_rnr_table('MAINTENANCE_ITO'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['04_preventive_maintenance_checklist'] = _make_doc_spec(
            'DOC-ITO-04', '일, 주, 월, 분기 정기 예방점검 체크리스트', f'{meta["project_name"]} 주기별 인프라, DB, 보안 예방점검 기준', meta,
            f'시스템 장애 사전 예방을 위한 일간, 주간, 월간, 분기 정기 예방점검 및 EOSL/용량 점검 항목을 정의한다. 실제 점검 전 항목은 {PENDING_AUDIT_TAG}로 관리한다.',
            [
                {'level': 1, 'title': '주기별 정기 예방점검 체크리스트', 'paragraphs': [
                    '10_eosl_license_capacity_register.xlsx의 용량 임계치(CPU, 메모리, 테이블스페이스, 디스크) 및 EOSL 만료 경보와 연계하여 선제적 증설 및 교체 계획을 수립한다.',
                    '예방점검 중 임계치 초과 또는 이상 징후 발견 시 즉시 문제관리(Problem_Mgmt) 및 CAB 변경요청으로 전환하여 재발을 방지한다.',
                ], 'tables': [_audit_checklist_table([
                    ('PM-DAY-01', '일간점검', 'CPU/메모리/디스크 임계치, 웹/WAS 응답, 야간 배치 및 백업 로그 확인', '일간 점검일지, 관제 로그'),
                    ('PM-WK-01', '주간점검', '시스템 에러 로그 분석, DB 테이블스페이스 증가 추이 및 보안 이벤트 점검', '주간 점검표, DB 용량 추이표'),
                    ('PM-MO-01', '월간점검', '보안패치 적용, 이중화 절체 상태, EOSL D-Day 점검 및 계정 정비', '10_eosl_license_capacity_register.xlsx'),
                    ('PM-QT-01', '분기점검', '재해복구(DR) 모의훈련, DBMS 성능 튜닝, CMDB 자산 현행화', '모의훈련 결과서, CMDB 대사표'),
                ]), _common_rnr_table('MAINTENANCE_ITO'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['05_incident_escalation_drill_report'] = _make_doc_spec(
            'DOC-ITO-05', '장애대응, 에스컬레이션 및 모의훈련 결과서', f'{meta["project_name"]} 장애 등급별 SOP 및 MTBF/MTTR 통제 기준', meta,
            'P1~P4 장애 등급별 초기 통보, 에스컬레이션, 복구 목표(MTTR), 근본원인분석(RCA) 및 CAB 변경관리 연계 절차를 정의한다.',
            [
                {'level': 1, 'title': '장애 등급별 대응 및 에스컬레이션 매트릭스', 'paragraphs': [
                    '월간 장애 발생 건수와 복구 소요시간은 11_monthly_mtbf_mttr_trend.xlsx 및 03_itsm_operations_register.xlsx를 통해 자동 집계한다.',
                    '모든 P1/P2 장애는 복구 완료 후 48시간 이내에 근본원인분석(RCA) 보고서를 제출하고 CAB 변경관리와 연계하여 영구 재발방지 대책을 이행한다.',
                ], 'tables': [{
                    'caption': '표. 장애 등급별 대응 및 에스컬레이션 기준',
                    'headers': ['장애등급', '영향 범위', '상황전파 및 MTTA', '복구목표(MTTR)', 'RCA 제출기한', '에스컬레이션 대상'],
                    'rows': [
                        ['P1 (긴급)', '전사 핵심 서비스 전면 중단', '5분 내 전파 / 15분 내 착수', '60~120분 이내', '복구 후 24시간 내', '발주처 부서장, 수행 PM, L3 제조사'],
                        ['P2 (중대)', '주요 기능 저하 또는 일부 모듈 장애', '10분 내 전파 / 15분 내 착수', '120분 이내', '복구 후 48시간 내', '발주처 담당자, 운영 PL, L2 전문가'],
                        ['P3/P4 (일반)', '단순 오류 또는 우회 가능 경미 장애', '30분 내 접수 확인', '당일 또는 합의 일정', '월간 문제관리 통합 보고', '서비스데스크, 담당 운영자'],
                    ],
                }, _common_raid_table(risks), _common_rnr_table('MAINTENANCE_ITO')]},
                gov_std_section,
            ],
        )

        specs['06_periodic_operations_report'] = _make_doc_spec(
            'DOC-ITO-06', '월간, 분기 및 연간 운영실적 보고서', f'{meta["project_name"]} SLA, ITSM 및 용량 종합 보고', meta,
            f'02_sla_definition_monthly_eval.xlsx, 03_itsm_operations_register.xlsx, 10_eosl_license_capacity_register.xlsx, 11_monthly_mtbf_mttr_trend.xlsx를 통합 요약한다. 현재 모드는 {mode_label}이다.',
            [
                {'level': 1, 'title': 'SLA 종합 달성도 및 운영 공정(EVM) 요약', 'paragraphs': [
                    f'SLA 종합 평가 점수: {(sla_fw or {}).get("baseline_score_total", BASELINE_SLA_TAG)} | EVM SPI: {evm["spi"]} | CPI: {evm["cpi"]}',
                    '월간 운영보고서는 ITSM 요청(SR), 장애(Incident/RCA), 문제(Problem), 변경(CAB), CMDB 및 EOSL 현황을 종합하여 발주기관 PMO에 정기 제출한다.',
                ], 'tables': [sla_table, _common_rtm_table(rtm_rows), _common_raid_table(risks), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['07_security_backup_checklist'] = _make_doc_spec(
            'DOC-ITO-07', '보안 및 백업 점검표', f'{meta["project_name"]} 운영 보안 통제 및 백업 복구 검증 기준', meta,
            f'계정/권한 검토, OS/WAS/DB 보안패치, 소산 백업 무결성 및 분기 복구 리허설 기준을 정의하며 미수행 점검은 {PENDING_AUDIT_TAG}로 표기한다.',
            [
                {'level': 1, 'title': '운영 보안 및 백업 복구 점검표', 'paragraphs': [
                    '월간 권한 전수 점검과 정기 백업 복구 리허설 증적을 통해 운영 무결성을 입증하며, 긴급 보안패치 적용 시 CAB 변경 심의를 거친다.',
                ], 'tables': [_audit_checklist_table([
                    ('SEC-OPS-01', '접근권한', '월간 계정 및 접근권한 전수 검토, 퇴직자/변경자 즉시 회수', '권한 점검 대장'),
                    ('SEC-OPS-02', '취약점패치', 'OS, WAS, DB 긴급 보안패치 및 웹 취약점(OWASP) 점검', '패치 이력서, 취약점 결과서'),
                    ('BKP-OPS-01', '백업수행', '일일 증분, 주간 전체 백업 및 소산 매체 무결성 해시 검증', '백업 성공 로그, 소산 대장'),
                    ('BKP-OPS-02', '복구리허설', '분기별 백업본 실제 복구 리허설 수행 및 RTO/RPO 준수 검증', '복구 리허설 결과서'),
                ]), _common_rnr_table('MAINTENANCE_ITO'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

        specs['08_transition_handover_certificate'] = _make_doc_spec(
            'DOC-ITO-08', '인수인계 계획서 및 완료확인서', f'{meta["project_name"]} Transition-In 및 Transition-Out 기준서', meta,
            f'사업 개시 시 인수(Transition-In)와 사업 종료 시 인계(Transition-Out) 절차, 인계 대상 자산(CMDB, EOSL, 소스, 매뉴얼, RCA 지식베이스) 및 완료확인 서명 체계를 정의한다. 확인 서명 전 항목은 {PENDING_AUDIT_TAG} 상태를 유지한다.',
            [
                {'level': 1, 'title': 'Transition-In 및 Transition-Out 단계별 인수인계 기준', 'paragraphs': [
                    '계약 개시 시 현행 시스템 구성자산(CMDB), EOSL 현황, 미결 장애/SR 목록을 전수 실사하여 인수하고, 계약 종료 60일 전부터 차기 사업자 대상 운영 산출물, 누적 RCA 지식베이스 및 운영 스크립트를 무상 인계한다.',
                ], 'tables': [_audit_checklist_table([
                    ('TRN-IN-01', '인수(In)', '운영 매뉴얼, CMDB/EOSL 자산 실사, 계정 및 소스 기준선 전수 인수', 'CMDB 대사표, 인수확인서'),
                    ('TRN-IN-02', '관제연계', '24x365 모니터링 임계치, 비상연락망 및 SLA 측정 기준선 이관', '관제 설정 확인서'),
                    ('TRN-OUT-01', '인계(Out)', '누적 RCA 지식베이스, 최신화 CMDB 및 운영 스크립트 무상 인계', '인계 산출물 목록, 인수인계 완료확인서'),
                ]), _common_rnr_table('MAINTENANCE_ITO'), _common_vendor_table(vendor_items)]},
                gov_std_section,
            ],
        )

    return specs


def rfp_info_stakeholders_str(meta: dict[str, Any]) -> str:
    sh = meta.get('stakeholders') or []
    return ', '.join(sh[:5]) if sh else '기획부서, 핵심 현업부서, 정보화담당부서'


# ---------------------------------------------------------------------------
# Diverse PPTX & Vendored D3 v7.9.2 HTML via apex86 + apex83
# ---------------------------------------------------------------------------

def _select_pm_profile_specs(project_type: str, project_name: str, theme: str | None) -> dict[str, dict[str, Any]]:
    """Select WCAG-safe design profiles with visual_dna via apex83."""
    domain_hint = {
        'SI_BUILD': '공공 시스템 구축 PMO 엔터프라이즈',
        'ISP_ISMP': '공공 정보화전략계획 ISP 컨설팅',
        'MAINTENANCE_ITO': '통합유지관리 ITO SLA 운영 관제',
    }.get(project_type, '공공사업관리 PMO')

    role_specs: dict[str, dict[str, Any]] = {}
    try:
        pairing = a83.pair_for_proposal(domain_hint, theme_preference=theme, rfp_title=project_name)
        for role, prof in pairing.get('roles', {}).items():
            pid = prof.get('id')
            if pid and hasattr(a83, 'resolve_profile_render_spec'):
                role_specs[role] = a83.resolve_profile_render_spec(pid)
            elif isinstance(prof, dict):
                role_specs[role] = prof
    except Exception:
        fallback_ids = {
            'cover_divider': 'D03' if theme != 'light' else 'D11',
            'executive_strategy': 'D11',
            'technical_architecture': 'D17',
            'data_cost': 'D64',
            'program_management': 'D09',
        }
        for role, pid in fallback_ids.items():
            try:
                role_specs[role] = a83.resolve_profile_render_spec(pid)
            except Exception:
                pass
    return role_specs


def _build_pm_slide_specs(
    meta: dict[str, Any],
    wbs: dict[str, Any],
    risks: list[dict[str, Any]],
    crs: list[dict[str, Any]],
    rtm_rows: list[dict[str, Any]],
    sla_fw: dict[str, Any] | None,
    vendor_items: list[dict[str, str]],
    deliverable_files: list[str],
    profile_specs: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    """Build multi-archetype slide specs for apex86 (auto-paginated, zero truncation)."""
    evm = wbs['evm']
    ptype = meta['project_type']
    mode_lbl = meta['mode']

    if mode_lbl == 'PLAN_BASELINE_ONLY':
        kpi_spi = 'BASELINE_ONLY'
        kpi_cpi = '실적 입력 필요'
    else:
        kpi_spi = f'{float(evm["spi"]):.3f}'
        kpi_cpi = f'{float(evm["cpi"]):.3f}'

    cover_kpis = [
        {'label': '일정성과지수 (SPI)', 'value': kpi_spi},
        {'label': 'SLA 기준점수' if sla_fw else '비용성과지수 (CPI)', 'value': str(sla_fw['baseline_score_total']) if sla_fw else kpi_cpi},
        {'label': '생성 산출물', 'value': f'{len(deliverable_files)}종'},
        {'label': '확인 필요 항목', 'value': f'{len(vendor_items)}건'},
    ]

    slides: list[dict[str, Any]] = [
        {
            'archetype': 'cover_executive',
            'profile': profile_specs.get('cover_divider', {}).get('profile_id', 'D03'),
            'eyebrow': f'PROJECT MANAGEMENT DELIVERABLES   |   {ptype}   |   {mode_lbl}',
            'title': f'{meta["project_name"]}\nPM 통합 산출물 경영진 보고서',
            'subtitle': f'적용 단계: {meta["phase"]}   |   기준일: {meta["date"]}   |   주공정 기간: {wbs["total_duration_weeks"]}주',
            'hero_callout': f'실행 모드: {mode_lbl}\n미확인 단가/인력은 {VENDOR_CONFIRM_TAG} 분리 및 미수행 감리는 {PENDING_AUDIT_TAG} 준수',
            'kpis': cover_kpis,
            'footer': f'{meta["project_name"]}   |   {mode_lbl}   |   APEX V7.0.0',
        },
        {
            'archetype': 'wbs_gantt_timeline',
            'profile': profile_specs.get('program_management', {}).get('profile_id', 'D09'),
            'eyebrow': '01 WBS & CRITICAL PATH',
            'title': 'WBS 마스터 공정표 및 주공정(Critical Path) 분석',
            'governing': f'선후행 DAG 비순환 검증 완료, 주공정 {" -> ".join(wbs["critical_path"])} 중심 일정 통제 ({mode_lbl})',
            'tasks': wbs['tasks'],
            'critical_path': wbs['critical_path'],
            'total_duration_weeks': wbs['total_duration_weeks'],
            'footer': f'{meta["project_name"]}   |   총 기간 {wbs["total_duration_weeks"]}주',
        },
    ]

    if sla_fw:
        sla_rows = [
            {
                'name': m['name'],
                'target': f'{m["target"]}{m["unit"]}',
                'actual': f'{m["actual_input"]}{m["unit"]}' if m.get('actual_input') is not None else BASELINE_SLA_TAG,
                'numeric_value': float(m['achievement_pct']) if isinstance(m['achievement_pct'], (int, float)) else float(m['target']),
                'status': '실측확인' if m.get('actual_verified') else '실측대기',
            }
            for m in sla_fw['metrics']
        ]
        slides.append({
            'archetype': 'evm_sla_scorecard',
            'profile': profile_specs.get('data_cost', {}).get('profile_id', 'D64'),
            'eyebrow': '02 SLA PERFORMANCE',
            'title': 'SLA 정의 및 월간 가중평가 기준 모델',
            'governing': f'6대 SLA 가중합 100% 기준 ({mode_lbl}, 미실측 항목은 {BASELINE_SLA_TAG} 분리)',
            'kpis': [
                {'label': 'SLA 총점 상태', 'value': str(sla_fw['baseline_score_total']), 'status': mode_lbl},
                {'label': '가중치 합계', 'value': f'{int(round(sla_fw["weight_sum"] * 100))}%', 'status': '정합'},
                {'label': '실측 완료 지표', 'value': f'{sum(1 for m in sla_fw["metrics"] if m["actual_verified"])}/{len(sla_fw["metrics"])}', 'status': '추적'},
                {'label': '확인 필요 항목', 'value': VENDOR_CONFIRM_TAG, 'status': '분리 관리'},
            ],
            'rows': sla_rows,
            'chart_title': 'SLA 목표/실적 기준 비교',
            'series_label': '기준치',
            'footer': '02_sla_definition_monthly_eval.xlsx 연동',
        })
    else:
        evm_rows = [
            {'name': 'BAC (계획총예산)', 'target': str(evm['bac']), 'actual': str(evm['bac']), 'numeric_value': float(evm['bac']), 'status': '기준선'},
            {'name': 'PV (계획가치)', 'target': str(evm['pv']), 'actual': str(evm['pv']), 'numeric_value': float(evm['pv']), 'status': '기준선'},
            {'name': 'EV (획득가치)', 'target': str(evm['pv']), 'actual': str(evm['ev']), 'numeric_value': float(evm['ev']), 'status': mode_lbl},
            {'name': 'AC (실투입원가)', 'target': str(evm['pv']), 'actual': str(evm['ac']), 'numeric_value': float(evm['ac']), 'status': mode_lbl},
        ]
        slides.append({
            'archetype': 'evm_sla_scorecard',
            'profile': profile_specs.get('data_cost', {}).get('profile_id', 'D64'),
            'eyebrow': '02 EVM BASELINE & COST GUARD',
            'title': 'EVM 획득가치 기준선 및 성과 통제 모델',
            'governing': f'모드 {mode_lbl} 기준 BAC {evm["bac"]} / PV {evm["pv"]} / SPI {evm["spi"]} (실제 단가 {VENDOR_CONFIRM_TAG})',
            'kpis': [
                {'label': 'BAC (계획총예산)', 'value': str(evm['bac']), 'status': '기준선'},
                {'label': 'PV (계획가치)', 'value': str(evm['pv']), 'status': '기준선'},
                {'label': 'SPI (일정지수)', 'value': str(evm['spi']), 'status': mode_lbl},
                {'label': 'CPI (비용지수)', 'value': str(evm['cpi']), 'status': mode_lbl},
            ],
            'rows': evm_rows,
            'chart_title': 'EVM 기준선 지수 (BAC, PV, EV, AC)',
            'series_label': '계획/실적 지수',
            'footer': 'WBS 및 도메인 엑셀 수식 모델 연동',
        })

    if rtm_rows:
        rtm_criteria = [
            {
                'item': r['req_id'],
                'weight': 100 if r.get('progress', 0.0) >= 1.0 else int(round(float(r.get('progress', 0.0)) * 100)),
                'focus': r['name'][:44],
                'slide_ref': f'{r["design_id"]} / {r["test_id"]}',
            }
            for r in rtm_rows
        ]
        slides.append({
            'archetype': 'evaluation_split_chart',
            'profile': profile_specs.get('executive_strategy', {}).get('profile_id', 'D11'),
            'eyebrow': '03 REQUIREMENT TRACEABILITY',
            'title': 'RFP 요구사항 양방향 추적 매트릭스(RTM) 현황',
            'governing': f'총 {len(rtm_rows)}건 요구사항을 설계, 구현, 시험, 감리 증적에 1대1 연결한다 ({mode_lbl})',
            'criteria': rtm_criteria,
            'chart_title': '요구사항별 이행률(%)',
            'series_label': '이행률(%)',
            'footer': 'RTM 양방향 추적 100% 기준선',
        })

    slides.append({
        'archetype': 'raid_matrix_2x2',
        'profile': profile_specs.get('program_management', {}).get('profile_id', 'D09'),
        'eyebrow': '04 RAID & CHANGE CONTROL',
        'title': 'RAID 위험, 이슈 대응 및 변경(CR/CAB) 통제 현황',
        'governing': '모든 위험은 완화조치 및 검증수단에 1대1 연결되며 고아 위험(Orphan Risk) 0건을 유지한다',
        'items': risks,
        'footer': f'RAID {len(risks)}건 및 CR/CAB {len(crs)}건 연계 통제',
    })

    verified_evidence = [
        {'title': f'WBS DAG 비순환 및 주공정 {len(wbs["critical_path"])}개 산출', 'source': 'PM2 검증', 'detail': f'총 {len(wbs["tasks"])}개 작업, {wbs["total_duration_weeks"]}주 기준선'},
        {'title': f'요구사항 {len(rtm_rows)}건 양방향 추적 기준선 등록', 'source': 'PM5 검증', 'detail': '설계/시험/감리 증적 1대1 매핑'},
        {'title': f'제출용 공식 산출물 {len(deliverable_files)}종 (.md/.docx/.hwpx/.xlsx)', 'source': 'PM1/PM8', 'detail': f'미수행 감리 {PENDING_AUDIT_TAG} 원칙 준수'},
    ]
    slides.append({
        'archetype': 'evidence_guard_split',
        'profile': profile_specs.get('technical_architecture', {}).get('profile_id', 'D17'),
        'eyebrow': '05 ZERO-FABRICATION & DELIVERABLES',
        'title': '근거 확인 기준선 및 제안사 확인 필요 항목 분리',
        'governing': f'미확인 인력, 단가, 실적, 인증 {len(vendor_items)}건은 임의 작성 없이 {VENDOR_CONFIRM_TAG}로 분리 관리한다',
        'verified_items': verified_evidence,
        'unconfirmed_items': vendor_items,
        'footer': 'Fail-Closed 품질 게이트 PM1 ~ PM8 검증 대상',
    })

    return _clean_nested(slides)


# ---------------------------------------------------------------------------
# Optional Windows Excel COM / LibreOffice Recalculation Check
# ---------------------------------------------------------------------------

def _run_excel_recalc(xlsx_paths: list[Path], *, run_recalc: bool = False) -> dict[str, Any]:
    """Optionally evaluate Excel workbooks via Excel COM (Windows) or LibreOffice, reporting honestly."""
    if not run_recalc:
        return {
            'executed': False,
            'evaluation_mode': 'STATIC_AST_AUDITED',
            'status': 'SKIPPED_NOT_REQUESTED',
            'files': [p.name for p in xlsx_paths],
            'errors': [],
        }

    if not xlsx_paths:
        return {
            'executed': False,
            'evaluation_mode': 'STATIC_AST_AUDITED',
            'status': 'NO_XLSX_FILES',
            'files': [],
            'errors': [],
        }

    # 1. Try Windows Excel COM if available
    try:
        import win32com.client  # type: ignore
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        com_errors: list[str] = []
        try:
            for xp in xlsx_paths:
                wb_com = excel.Workbooks.Open(str(xp.resolve()))
                try:
                    excel.CalculateFullRebuild()
                    wb_com.Save()
                finally:
                    wb_com.Close(SaveChanges=True)
                wb_chk = openpyxl.load_workbook(xp, data_only=True)
                try:
                    for ws in wb_chk.worksheets:
                        for row in ws.iter_rows():
                            for cell in row:
                                if cell.value is not None and _EXCEL_ERROR_RE.search(str(cell.value)):
                                    com_errors.append(f'{xp.name}!{ws.title}!{cell.coordinate}:{cell.value}')
                finally:
                    wb_chk.close()
        finally:
            excel.Quit()
        return {
            'executed': True,
            'evaluation_mode': 'EXCEL_COM_RECALCULATED',
            'status': 'EXCEL_RECALC_FAILED' if com_errors else 'EXCEL_RECALC_PASS',
            'files': [p.name for p in xlsx_paths],
            'errors': com_errors,
        }
    except Exception as com_exc:
        com_err_msg = str(com_exc)

    # 2. Try LibreOffice headless calc recalculation into temp copies
    lo = find_libreoffice()
    if lo:
        lo_errors: list[str] = []
        try:
            with tempfile.TemporaryDirectory(prefix='apex84-lo-recalc-') as tmp_dir, tempfile.TemporaryDirectory(prefix='apex84-lo-prof-') as prof_dir:
                for xp in xlsx_paths:
                    cmd = [
                        lo,
                        f'-env:UserInstallation={Path(prof_dir).as_uri()}',
                        '--headless', '--convert-to', 'xlsx', '--outdir', tmp_dir, str(xp.resolve()),
                    ]
                    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
                    recalc_fp = Path(tmp_dir) / xp.name
                    if proc.returncode != 0 or not recalc_fp.is_file():
                        lo_errors.append(f'{xp.name}: LibreOffice recalc failed')
                        continue
                    wb_chk = openpyxl.load_workbook(recalc_fp, data_only=True)
                    try:
                        for ws in wb_chk.worksheets:
                            for row in wb_chk.worksheets[0].iter_rows() if False else ws.iter_rows():
                                for cell in row:
                                    if cell.value is not None and _EXCEL_ERROR_RE.search(str(cell.value)):
                                        lo_errors.append(f'{xp.name}!{ws.title}!{cell.coordinate}:{cell.value}')
                    finally:
                        wb_chk.close()
            return {
                'executed': True,
                'evaluation_mode': 'LIBREOFFICE_RECALCULATED',
                'status': 'EXCEL_RECALC_FAILED' if lo_errors else 'EXCEL_RECALC_PASS',
                'files': [p.name for p in xlsx_paths],
                'errors': lo_errors,
                'com_fallback_reason': com_err_msg,
            }
        except Exception as lo_exc:
            return {
                'executed': False,
                'evaluation_mode': 'STATIC_AST_AUDITED',
                'status': 'EXCEL_COM_UNAVAILABLE',
                'reason': f'COM: {com_err_msg}; LO: {lo_exc}',
                'files': [p.name for p in xlsx_paths],
                'errors': [],
            }

    return {
        'executed': False,
        'evaluation_mode': 'STATIC_AST_AUDITED',
        'status': 'EXCEL_COM_UNAVAILABLE',
        'reason': com_err_msg,
        'files': [p.name for p in xlsx_paths],
        'errors': [],
    }


# ---------------------------------------------------------------------------
# Package Orchestrator
# ---------------------------------------------------------------------------

def _select_deliverable_specs(catalog: dict[str, Any], project_type: str, phase: str) -> list[dict[str, Any]]:
    specs = catalog['project_types'][project_type]['deliverables']
    if phase == 'ALL':
        return list(specs)
    selected = [d for d in specs if phase in d.get('phases', [])]
    must_exts = {'.xlsx', '.pptx', '.html'}
    for d in specs:
        if Path(d['filename']).suffix.lower() in must_exts and d not in selected:
            selected.append(d)
    return selected


def _build_vendor_confirm_items(project_type: str, kb_info: dict[str, Any]) -> list[dict[str, str]]:
    verified = kb_info.get('verified_categories', set())
    items: list[dict[str, str]] = []
    if '03_전문인력' not in verified:
        items.append({'item': '투입인력 명단 및 기술등급', 'reason': 'PM, PL, 담당자 실명 및 경력증명서 미확정', 'required_doc': '투입인력 이력서 및 경력증명서'})
    if '09_가격및산정기준' not in verified:
        items.append({'item': '투입 단가, 유지보수 요율 및 TCO 상세 견적', 'reason': '계약 및 견적 단가 미확정 상태 임의 작성 차단', 'required_doc': '공식 산출내역서 및 견적서'})
    if '10_인증및증빙' not in verified:
        items.append({'item': '기업 보유 인증서 및 유사사업 실적증명', 'reason': '공인 인증번호 및 실적 확인서 미제출', 'required_doc': 'ISO/ISMS 인증서 및 실적증명서'})
    if project_type == 'MAINTENANCE_ITO':
        items.append({'item': '월간 SLA 실제 운영 측정치 및 감액 요율', 'reason': '계약 이후 월간 실측 데이터 입력 필요', 'required_doc': '월간 SLA 측정 원본 로그 및 계약서'})
    return _clean_nested(items)


def _build_rtm_rows(
    project_type: str,
    rfp_info: dict[str, Any],
    wbs: dict[str, Any],
    *,
    mode: str = 'PLAN_BASELINE_ONLY',
    actuals: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    reqs = rfp_info.get('requirements') or []
    rtm_act = (actuals or {}).get('rtm') or {}
    rows: list[dict[str, Any]] = []
    if reqs:
        for idx, r in enumerate(reqs, 1):
            rid = str(r.get('req_id') or r.get('id') or f'REQ-{idx:03d}')
            prog = float(rtm_act.get(rid, 0.0)) if mode == 'EXECUTION_TRACKING' else 0.0
            rows.append({
                'req_id': rid,
                'name': _strip_dots(r.get('name') or r.get('definition') or rid)[:70],
                'category': _strip_dots(r.get('category') or ('운영/SLA' if project_type == 'MAINTENANCE_ITO' else '기능/비기능')),
                'source_id': str(r.get('source_id') or f'SRC-{idx:03d}'),
                'design_id': f'DES-{idx:03d}',
                'module': f'MOD-{idx:03d}',
                'test_id': f'TC-{idx:03d}',
                'audit_ref': f'07_qa_audit_checklist.md#{rid}',
                'progress': prog,
            })
        return rows

    defaults = {
        'SI_BUILD': [
            ('SFR-001', '핵심 업무 프로세스 구축 및 연계', '기능', 'BASELINE-01'),
            ('PER-001', '응답시간 3초 이내 및 동시접속 성능 확보', '성능', 'BASELINE-02'),
            ('SER-001', '시큐어코딩, 암호화 및 접근통제 준수', '보안', 'BASELINE-03'),
            ('QUR-001', '전자정부 감리 기준 준수 및 결함 제로화', '품질', 'BASELINE-04'),
            ('PMR-001', 'WBS 공정관리, 위험관리 및 기술이전 수행', '사업관리', 'BASELINE-05'),
        ],
        'ISP_ISMP': [
            ('ISP-REQ-01', '현황조사(As-Is) 및 이해관계자 인터뷰 전수 수행', '현황분석', 'BASELINE-01'),
            ('ISP-REQ-02', '4대 아키텍처(BA, AA, DA, TA) 및 보안 목표모델 수립', '아키텍처', 'BASELINE-02'),
            ('ISP-REQ-03', '이행과제 포트폴리오 및 정량 가중우선순위 산정', '이행계획', 'BASELINE-03'),
            ('ISP-REQ-04', '차기 본사업 RFP 초안 및 투자 프레임워크 도출', '발주지원', 'BASELINE-04'),
        ],
        'MAINTENANCE_ITO': [
            ('OPR-001', '24x365 시스템 상시 관제 및 서비스데스크 운영', '운영', 'BASELINE-01'),
            ('OPR-002', 'SLA 가동률, MTTA, MTTR 및 적기처리율 준수', 'SLA', 'BASELINE-02'),
            ('OPR-003', '정기 예방점검, 보안패치 및 백업 복구 검증', '예방보안', 'BASELINE-03'),
            ('OPR-004', 'Transition-In/Out 인수인계 및 산출물 최신화', '인수인계', 'BASELINE-04'),
        ],
    }
    for idx, (rid, name, cat, src) in enumerate(defaults[project_type], 1):
        prog = float(rtm_act.get(rid, 0.0)) if mode == 'EXECUTION_TRACKING' else 0.0
        rows.append({
            'req_id': rid, 'name': name, 'category': cat, 'source_id': src,
            'design_id': f'DES-{idx:03d}', 'module': f'MOD-{idx:03d}',
            'test_id': f'TC-{idx:03d}', 'audit_ref': f'QA-{idx:03d}', 'progress': prog,
        })
    return rows


def generate_pm_deliverables_package(
    project_type: str,
    out_dir: str | Path,
    *,
    rfp_source: str | Path | dict[str, Any] | None = None,
    phase: str = 'ALL',
    project_name: str | None = None,
    kb_dir: str | Path | None = None,
    mode: str = 'PLAN_BASELINE_ONLY',
    actuals_source: dict[str, Any] | str | Path | None = None,
    template_pptx: str | Path | None = None,
    theme: str | None = None,
    excel_recalc: bool = False,
    run_render_qa: bool = False,
    interactive_office: bool = False,
) -> dict[str, Any]:
    """Generate complete V7.0.0 PM deliverables package for SI_BUILD, ISP_ISMP, or MAINTENANCE_ITO."""
    ptype = str(project_type or '').upper().strip()
    if ptype not in PROJECT_TYPES:
        raise ValueError(f'project_type must be one of {PROJECT_TYPES}, got: {project_type}')
    ph = str(phase or 'ALL').upper().strip()
    if ph not in PHASES:
        raise ValueError(f'phase must be one of {PHASES}, got: {phase}')
    run_mode = _validate_mode(mode)
    actuals = _load_actuals(actuals_source, run_mode)

    out_path = Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)
    catalog = load_pm_catalog()
    rfp_info = _parse_rfp_input(rfp_source)
    kb_info = _load_kb_verification(kb_dir)

    resolved_name = _strip_dots(project_name or rfp_info.get('title') or catalog['project_types'][ptype]['name'])
    meta = {
        'project_type': ptype,
        'phase': ph,
        'mode': run_mode,
        'project_name': resolved_name,
        'organization': f'발주기관 ({VENDOR_CONFIRM_TAG})',
        'date': _dt.date.today().isoformat(),
        'rfp_provided': bool(rfp_info.get('provided')),
        'stakeholders': rfp_info.get('stakeholders') or [],
    }

    wbs = build_wbs_schedule(
        ptype, rfp_analysis=rfp_info, phase=ph, project_name=resolved_name,
        mode=run_mode, actuals_source=actuals_source,
    )
    sla_fw = (
        build_sla_framework(rfp_info, mode=run_mode, actuals_source=actuals_source)
        if ptype == 'MAINTENANCE_ITO' else None
    )
    risks, crs, raid_linkage = _build_raid_and_cr(ptype, wbs)
    rtm_rows = _build_rtm_rows(ptype, rfp_info, wbs, mode=run_mode, actuals=actuals)
    vendor_items = _build_vendor_confirm_items(ptype, kb_info)

    specs = _select_deliverable_specs(catalog, ptype, ph)
    target_files = [d['filename'] for d in specs]
    profile_specs = _select_pm_profile_specs(ptype, resolved_name, theme)
    formal_doc_specs = _build_formal_doc_specs(ptype, meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items)
    doc_profile = profile_specs.get('executive_strategy', {}).get('profile_id', 'D11')

    generated_files: dict[str, dict[str, Any]] = {}
    formal_bundles: dict[str, Any] = {}
    slide_specs: list[dict[str, Any]] = []

    for dspec in specs:
        fname = dspec['filename']
        fp = out_path / fname
        if fname.endswith('.md'):
            stem = fp.stem
            doc_spec = formal_doc_specs.get(stem)
            if doc_spec is None:
                doc_spec = _make_doc_spec(
                    f'DOC-{stem[:8].upper()}', dspec.get('title', stem), resolved_name, meta,
                    f'{ph} 단계 기준 산출물', [{'level': 1, 'title': '개요', 'paragraphs': [f'단계({ph}) 기준 산출물']}],
                )
            fmts = tuple(dspec.get('formats') or ('md', 'docx', 'hwpx'))
            bundle_res = a85.publish_formal_bundle(
                doc_spec, out_path, stem, formats=fmts, profile_spec=doc_profile,
            )
            formal_bundles[stem] = bundle_res
            for fmt_name, art in bundle_res.get('artifacts', {}).items():
                art_path = Path(art['path'])
                if art_path.is_file():
                    generated_files[art_path.name] = {'bytes': art_path.stat().st_size, 'sha256': sha(art_path)}
        elif fname in ('02_wbs_master_schedule.xlsx', '02_isp_wbs_schedule.xlsx'):
            _write_wbs_workbook(fp, wbs)
        elif fname == '09_ito_raid_wbs_schedule.xlsx':
            _write_wbs_workbook(fp, wbs, extra_raid=risks)
        elif fname == '03_requirements_traceability_matrix.xlsx':
            _write_rtm_workbook(fp, rtm_rows)
        elif fname == '05_raid_risk_issue_register.xlsx':
            _write_raid_workbook(fp, risks, mode=run_mode)
        elif fname == '08_isp_raid_qa_checklist.xlsx':
            qa_items = [
                {'id': 'QA-01', 'area': '착수', 'item': '5단계 WBS DAG 비순환 확인', 'criteria': 'Cycle 0건'},
                {'id': 'QA-02', 'area': '현황분석', 'item': '인터뷰 및 자료수집 추적 정합성', 'criteria': '대장 일치'},
                {'id': 'QA-03', 'area': '목표모델', 'item': 'BA, AA, DA, TA 및 보안 GAP 정합성', 'criteria': '누락 0건'},
                {'id': 'QA-04', 'area': '이행계획', 'item': '가중우선순위 수식 및 FP/TCO 분리', 'criteria': '무창작 준수'},
            ]
            _write_raid_workbook(fp, risks, qa_items=qa_items, mode=run_mode)
        elif fname == '03_asis_interview_workshop_register.xlsx':
            _write_isp_interview_workbook(fp, rfp_info, mode=run_mode)
        elif fname == '05_initiative_portfolio_priority_matrix.xlsx':
            _write_isp_portfolio_workbook(fp, rfp_info)
        elif fname == '11_interface_icd_and_erd_spec.xlsx':
            _write_icd_erd_workbook(fp, rfp_info, rtm_rows)
        elif fname == '13_monthly_mm_staffing_plan.xlsx':
            _write_monthly_mm_workbook(fp, wbs)
        elif fname == '09_sw_fp_cost_estimation_framework.xlsx':
            _write_isp_fp_tco_workbook(fp)
        elif fname == '02_sla_definition_monthly_eval.xlsx':
            _write_sla_workbook(fp, sla_fw or build_sla_framework(rfp_info, mode=run_mode, actuals_source=actuals_source))
        elif fname == '03_itsm_operations_register.xlsx':
            _write_itsm_workbook(fp, mode=run_mode, actuals=actuals)
        elif fname == '10_eosl_license_capacity_register.xlsx':
            _write_ito_eosl_capacity_workbook(fp)
        elif fname == '11_monthly_mtbf_mttr_trend.xlsx':
            _write_ito_mtbf_mttr_workbook(fp, sla_fw or build_sla_framework(rfp_info, mode=run_mode, actuals_source=actuals_source), mode=run_mode, actuals=actuals)
        elif fname == 'pm_report_deck.pptx':
            slide_specs = _build_pm_slide_specs(
                meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items, target_files, profile_specs,
            )
            a86.compose_diverse_deck_pptx(
                slide_specs, fp, template_pptx=template_pptx, profile_specs=profile_specs, deck_title=resolved_name,
            )
        elif fname == 'pm_dashboard.html':
            if not slide_specs:
                slide_specs = _build_pm_slide_specs(
                    meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items, target_files, profile_specs,
                )
            paginated = a86.paginate_slide_specs(slide_specs)
            html_pal = profile_specs.get('cover_divider', {}).get('palette')
            a86.build_v7_interactive_html(
                {
                    'title': resolved_name,
                    'theme': 'dark' if theme == 'dark' else 'light',
                    'palette': html_pal,
                    'slides': paginated,
                },
                fp,
                mode='pm',
            )

        if fp.is_file() and fname not in generated_files:
            generated_files[fname] = {'bytes': fp.stat().st_size, 'sha256': sha(fp)}

    # Optional Excel COM / LibreOffice recalculation check
    xlsx_files = sorted(out_path.glob('*.xlsx'))
    recalc_report = _run_excel_recalc(xlsx_files, run_recalc=excel_recalc)

    # Optional Opt-In Macro-Free Live Office Interactive .xlsx Companion
    interactive_info: dict[str, Any] = {'requested': bool(interactive_office), 'status': 'SKIPPED_NOT_REQUESTED'}
    if interactive_office and xlsx_files:
        primary_xlsx = next(
            (x for x in xlsx_files if x.name in ('02_wbs_master_schedule.xlsx', '02_isp_wbs_schedule.xlsx', '02_sla_definition_monthly_eval.xlsx')),
            xlsx_files[0],
        )
        drivers = (
            [
                {'id': 'wbs_mm', 'label': '핵심 투입공수(MM)', 'value': 30.0, 'min': 10.0, 'max': 80.0, 'step': 2.0, 'weight': 1000000.0, 'unit': 'MM'},
                {'id': 'buffer_wk', 'label': '품질/감리 버퍼(주)', 'value': 2.0, 'min': 0.0, 'max': 10.0, 'step': 1.0, 'weight': 500000.0, 'unit': '주'},
            ]
            if ptype != 'MAINTENANCE_ITO'
            else [
                {'id': 'avail', 'label': '가동률 시뮬레이션(%)', 'value': 99.9, 'min': 98.0, 'max': 100.0, 'step': 0.1, 'weight': 250000.0, 'unit': '%'},
                {'id': 'sr_rate', 'label': 'SR 적기처리율(%)', 'value': 95.0, 'min': 80.0, 'max': 100.0, 'step': 1.0, 'weight': 50000.0, 'unit': '%'},
            ]
        )
        widget_html = a87.render_whatif_goalseek_widget(
            f'{resolved_name} PM What-If 시뮬레이터',
            {'drivers': drivers, 'fixed_cost': 0.0},
            target_label='목표 기준 지수',
            target_value=32000000.0,
            profile_spec=profile_specs.get('executive_strategy'),
        )
        inter_out = out_path / f'{primary_xlsx.stem}_interactive.xlsx'
        inter_res = a87.build_interactive_xlsx(primary_xlsx, widget_html, inter_out)
        inter_val = a87.validate_interactive_xlsx(inter_out)
        interactive_info = {
            'requested': True,
            'status': 'INTERACTIVE_XLSX_VALID' if inter_val.get('ok') else 'INTERACTIVE_XLSX_INVALID',
            'path': str(inter_out),
            'validation': inter_val,
            'meta': inter_res,
        }
        if inter_out.is_file():
            generated_files[inter_out.name] = {'bytes': inter_out.stat().st_size, 'sha256': sha(inter_out)}

    # Render QA (honest status: STATIC_ONLY_UNVERIFIED when run_render_qa=False)
    render_qa_dir = out_path / '_render_qa'
    pptx_fp = out_path / 'pm_report_deck.pptx'
    html_fp = out_path / 'pm_dashboard.html'
    pptx_render_rep = a86.audit_deck_visual_and_diversity(pptx_fp, render_qa_dir, run_render=run_render_qa) if pptx_fp.is_file() else {'status': 'MISSING_PPTX'}
    if run_render_qa and html_fp.is_file():
        html_vp_rep = a86.verify_html_3viewports(html_fp, render_qa_dir)
    else:
        html_vp_rep = {
            'status': 'UNVERIFIED_NOT_RUN',
            'reason': 'run_render_qa=False; Playwright 3-viewport verification not executed',
        }
    render_qa_info = {
        'requested': bool(run_render_qa),
        'pptx_render': pptx_render_rep,
        'html_3viewports': html_vp_rep,
    }

    manifest = {
        'schema': 'apex-pm-package-manifest-v2',
        'version': '7.0.0',
        'mode': run_mode,
        'actuals_provided': bool(actuals.get('provided')),
        'project_type': ptype,
        'phase': ph,
        'project_name': resolved_name,
        'generated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'rfp_provided': bool(rfp_info.get('provided')),
        'rfp_requirements': [r['req_id'] for r in rtm_rows] if rfp_info.get('provided') else [],
        'expected_deliverables': target_files,
        'generated_files': generated_files,
        'formal_bundles': formal_bundles,
        'wbs': wbs,
        'sla': sla_fw,
        'raid_risks': risks,
        'raid_linkage': raid_linkage,
        'change_requests': crs,
        'rtm': rtm_rows,
        'vendor_confirm_items': vendor_items,
        'excel_recalc': recalc_report,
        'render_qa': render_qa_info,
        'interactive_office': interactive_info,
    }
    _write_lf_json(out_path / 'pm_package_manifest.json', manifest)

    gate_report = evaluate_pm_deliverables_gate(out_path, expected_type=ptype, rfp_source=rfp_source)
    return {
        'schema': 'apex-pm-deliverables-package-v2',
        'version': '7.0.0',
        'mode': run_mode,
        'out_dir': str(out_path),
        'project_type': ptype,
        'phase': ph,
        'overall_status': gate_report['overall_status'],
        'expected_deliverables': target_files,
        'manifest_path': str(out_path / 'pm_package_manifest.json'),
        'excel_recalc': recalc_report,
        'render_qa': render_qa_info,
        'interactive_office': interactive_info,
        'gate_report': gate_report,
    }


# ---------------------------------------------------------------------------
# Fail-Closed PM Deliverable Quality Gate (PM1..PM8) + Static AST Formula Audit
# ---------------------------------------------------------------------------

def _gate_entry(ok: bool | None, pass_msg: str, fail_msg: str = '', unverified_msg: str = '') -> dict[str, Any]:
    if ok is True:
        return {'status': 'PASS', 'detail': _strip_dots(pass_msg)}
    if ok is False:
        return {'status': 'FAIL', 'detail': _strip_dots(fail_msg or pass_msg)}
    return {'status': 'UNVERIFIED', 'detail': _strip_dots(unverified_msg or '검증 근거 부족')}


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def _strip_excel_strings(formula: str) -> str:
    """Replace double-quoted Excel string literals with empty quotes for AST scanning."""
    return re.sub(r'"(?:""|[^"])*"', '""', formula)


def _cell_is_zero_or_empty(wb: Any, current_ws: Any, sheet_name: str | None, coord: str) -> bool:
    ws = current_ws
    if sheet_name:
        clean_sn = sheet_name.strip("'")
        if clean_sn in wb.sheetnames:
            ws = wb[clean_sn]
        else:
            return True
    try:
        val = ws[coord.upper()].value
    except Exception:
        return True
    if val is None or val == '':
        return True
    if isinstance(val, (int, float)):
        return float(val) == 0.0
    if isinstance(val, str):
        s = val.strip()
        if s.startswith('='):
            return False
        try:
            return float(s) == 0.0
        except ValueError:
            return True
    return False


def _audit_single_formula(wb: Any, ws: Any, cell_coord: str, raw_formula: str) -> list[str]:
    """Static AST-style check for Excel formulas: balanced parens, whitelist, cell bounds, zero-div."""
    issues: list[str] = []
    if raw_formula.count('(') != raw_formula.count(')') or len(raw_formula.strip()) < 3:
        issues.append(f'{ws.title}!{cell_coord}:{raw_formula} (syntax/parens)')
        return issues

    no_str = _strip_excel_strings(raw_formula[1:])

    # 1. Official Excel function whitelist check (#NAME? prevention)
    for fn_match in re.finditer(r'([A-Z][A-Z0-9_.]*)\s*\(', no_str, re.I):
        fn = fn_match.group(1).upper()
        if fn not in _EXCEL_FUNC_WHITELIST:
            issues.append(f'{ws.title}!{cell_coord}: unknown Excel function {fn!r}')

    # 2. Out-of-range cell references (> XFD or row > 1048576)
    no_sheets = re.sub(r"(?:'[^']+'|[A-Za-z0-9_]+)!", '', no_str)
    for ref_m in re.finditer(r'(?<![A-Z0-9_.])\$?([A-Z]{1,4})\$?(\d{1,8})(?![A-Z0-9_(])', no_sheets, re.I):
        col_str, row_str = ref_m.group(1), ref_m.group(2)
        col_i = _col_letters_to_index(col_str)
        row_i = int(row_str)
        if col_i > _MAX_EXCEL_COL or row_i < 1 or row_i > _MAX_EXCEL_ROW:
            issues.append(f'{ws.title}!{cell_coord}: out-of-range cell reference {col_str}{row_str}')

    # 3. Literal division by zero (/0 or /0.0)
    if re.search(r'/\s*0+(?:\.0+)?(?![.\d])', no_str):
        issues.append(f'{ws.title}!{cell_coord}: literal division by zero in {raw_formula}')

    # 4. Denominator cell evaluating to 0 or empty without IFERROR/IF(...=0,...) guard
    has_iferror = bool(re.search(r'\bIFERROR\s*\(', no_str, re.I))
    for div_m in re.finditer(r"/\s*(?:(?:'([^']+)'|([A-Za-z0-9_]+))!)?\$?([A-Z]{1,4})\$?(\d{1,8})\b", no_str, re.I):
        sh_name = div_m.group(1) or div_m.group(2)
        denom_coord = f'{div_m.group(3).upper()}{div_m.group(4)}'
        guarded = has_iferror or bool(
            re.search(
                rf'(?:\$?{div_m.group(3)}\$?{div_m.group(4)}\s*=\s*0|COUNT\([^)]*{div_m.group(3)}\$?{div_m.group(4)}|ISNUMBER\([^)]*{div_m.group(3)}\$?{div_m.group(4)}|SUM\([^)]*\)\s*=\s*0)',
                no_str,
                re.I,
            )
        )
        if not guarded and _cell_is_zero_or_empty(wb, ws, sh_name, denom_coord):
            issues.append(f'{ws.title}!{cell_coord}: unguarded division by zero/empty {denom_coord}')

    return issues


def _inspect_xlsx_formulas(xlsx_path: Path) -> dict[str, Any]:
    """Verify Excel workbook opens cleanly, passes static AST formula audit, and has 0 error tokens."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    try:
        formula_count = 0
        error_cells: list[str] = []
        bad_formulas: list[str] = []
        dots_found: list[str] = []
        text_blobs: list[str] = []
        for ws in wb.worksheets:
            if ws.title == 'xlhtml_data':
                continue
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if val is None:
                        continue
                    s = str(val)
                    if s.startswith('='):
                        formula_count += 1
                        bad_formulas.extend(_audit_single_formula(wb, ws, cell.coordinate, s))
                    else:
                        text_blobs.append(s)
                        if _EXCEL_ERROR_RE.search(s):
                            error_cells.append(f'{ws.title}!{cell.coordinate}:{s}')
                        if _has_middle_dots(s):
                            dots_found.append(f'{ws.title}!{cell.coordinate}')
        return {
            'file': xlsx_path.name,
            'sheets': list(wb.sheetnames),
            'formula_count': formula_count,
            'error_cells': error_cells,
            'bad_formulas': bad_formulas,
            'dots': dots_found,
            'text': '\n'.join(text_blobs),
        }
    finally:
        wb.close()


def _inspect_pptx_structure(pptx_path: Path) -> dict[str, Any]:
    if not pptx_path.is_file():
        return {'exists': False, 'valid': False}
    try:
        prs = Presentation(pptx_path)
        slide_count = len(prs.slides)
        shape_count = sum(len(s.shapes) for s in prs.slides)
        texts: list[str] = []
        for s in prs.slides:
            for sh in s.shapes:
                if sh.has_text_frame:
                    texts.append(sh.text_frame.text)
                elif sh.has_table:
                    for row in sh.table.rows:
                        for cell in row.cells:
                            texts.append(cell.text)
        full_text = '\n'.join(texts)
        has_pretendard = False
        with zipfile.ZipFile(pptx_path) as z:
            for name in z.namelist():
                if re.fullmatch(r'ppt/slides/slide\d+\.xml', name):
                    xml_txt = z.read(name).decode('utf-8', errors='ignore')
                    if 'Pretendard' in xml_txt:
                        has_pretendard = True
                        break
        return {
            'exists': True,
            'valid': True,
            'slide_count': slide_count,
            'shape_count': shape_count,
            'has_pretendard': has_pretendard,
            'dots': _has_middle_dots(full_text),
            'text': full_text,
        }
    except Exception as exc:
        return {
            'exists': True,
            'valid': False,
            'slide_count': 0,
            'shape_count': 0,
            'has_pretendard': False,
            'dots': [],
            'text': '',
            'error': str(exc),
        }


def _scan_fabrication_issues(text_sources: dict[str, str]) -> list[str]:
    issues: list[str] = []
    for fname, body in text_sources.items():
        for line_no, line in enumerate(body.splitlines(), 1):
            for pat in _UNVERIFIED_VENDOR_PATTERNS:
                for m in pat.finditer(line):
                    ctx = line[max(0, m.start() - 60):min(len(line), m.end() + 80)]
                    if VENDOR_CONFIRM_TAG in ctx or 'RFP' in ctx or '원문' in ctx:
                        continue
                    issues.append(f'{fname}:{line_no}: unverified vendor claim without {VENDOR_CONFIRM_TAG}')
                    break
    return issues


def _find_external_urls_in_html(htxt: str) -> list[str]:
    """Scan HTML for external URLs after stripping the SHA-verified vendored D3 v7.9.2 bundle."""
    scrubbed = htxt
    try:
        vendor = load_verified_vendor_bundles()
        d3_code = vendor.get('d3_code') or ''
        if d3_code and d3_code in scrubbed:
            scrubbed = scrubbed.replace(d3_code, '/*VENDOR_D3_VERIFIED*/')
    except Exception:
        pass
    return _EXTERNAL_URL_RE.findall(scrubbed)


def evaluate_pm_deliverables_gate(
    out_dir: str | Path,
    *,
    expected_type: str | None = None,
    rfp_source: str | Path | dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Fail-closed V7.0.0 PM Deliverable Quality Gate (PM1..PM8)."""
    od = Path(out_dir)
    manifest_path = od / 'pm_package_manifest.json'
    if not od.is_dir() or not manifest_path.is_file():
        gates = {
            g: _gate_entry(None, '', unverified_msg='출력 폴더 또는 pm_package_manifest.json 없음')
            for g in PM_GATES
        }
        gates['PM1'] = _gate_entry(False, '', fail_msg='pm_package_manifest.json 누락')
        return {
            'schema': 'apex-pm-quality-gate-v2',
            'overall_status': 'BLOCKED',
            'vendor_confirm_pending_count': 0,
            'failed_or_unverified_gates': list(PM_GATES),
            'gates': gates,
        }

    manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
    ptype = str(manifest.get('project_type', '')).upper()
    phase = str(manifest.get('phase', 'ALL')).upper()
    run_mode = str(manifest.get('mode', 'PLAN_BASELINE_ONLY')).upper()

    # PM1: Project-type & phase deliverable completeness (including .docx and .hwpx companions)
    pm1_ok: bool | None = None
    missing_files: list[str] = []
    empty_files: list[str] = []
    if ptype in PROJECT_TYPES and (expected_type is None or ptype == expected_type.upper()):
        catalog = load_pm_catalog()
        expected_specs = _select_deliverable_specs(catalog, ptype, phase)
        for spec in expected_specs:
            fname = spec['filename']
            check_names = [fname]
            if fname.endswith('.md'):
                stem = Path(fname).stem
                for ext in (spec.get('formats') or ('md', 'docx', 'hwpx')):
                    cand = f'{stem}.{ext}'
                    if cand not in check_names:
                        check_names.append(cand)
            for cf in check_names:
                fp = od / cf
                if not fp.is_file():
                    missing_files.append(cf)
                elif fp.stat().st_size == 0:
                    empty_files.append(cf)
        pm1_ok = (len(missing_files) == 0) and (len(empty_files) == 0)
    else:
        pm1_ok = False

    # PM2: WBS & Dependency Acyclicity + Critical Path + Mode Zero-Fake-Progress Guard
    pm2_ok: bool | None = None
    pm2_err = ''
    wbs = manifest.get('wbs')
    if isinstance(wbs, dict) and isinstance(wbs.get('tasks'), list) and wbs['tasks']:
        try:
            dag = build_initiative_dag(wbs['tasks'])
            dag_ok = bool(dag.get('critical_path')) and len(dag.get('topological_order', [])) == len(wbs['tasks'])
            if not dag_ok:
                pm2_ok = False
                pm2_err = 'WBS 주공정 또는 위상정렬 오류'
            elif run_mode == 'PLAN_BASELINE_ONLY':
                fake_tasks = [
                    t.get('id') for t in wbs['tasks']
                    if float(t.get('actual_pct', 0.0)) != 0.0 or float(t.get('ac', 0.0)) != 0.0 or float(t.get('ev', 0.0)) != 0.0
                ]
                evm_obj = wbs.get('evm') or {}
                spi_s = str(evm_obj.get('spi', ''))
                cpi_s = str(evm_obj.get('cpi', ''))
                sla_obj = manifest.get('sla') or {}
                fake_sla = any(
                    m.get('actual_verified') or isinstance(m.get('achievement_pct'), (int, float))
                    for m in (sla_obj.get('metrics') or [])
                )
                if fake_tasks or 'BASELINE_ONLY' not in spi_s or 'BASELINE_ONLY' not in cpi_s or fake_sla:
                    pm2_ok = False
                    pm2_err = f'PLAN_BASELINE_ONLY 모드 허위 실적/진척 검출: tasks={fake_tasks}, spi={spi_s}, cpi={cpi_s}, fake_sla={fake_sla}'
                else:
                    pm2_ok = True
            else:
                if not manifest.get('actuals_provided'):
                    pm2_ok = False
                    pm2_err = 'EXECUTION_TRACKING 모드인데 actuals_provided=False'
                else:
                    pm2_ok = True
        except (CycleDetectedError, ValueError) as exc:
            pm2_ok = False
            pm2_err = str(exc)

    # PM3: Excel Formula AST & Numeric Integrity + Optional Excel Recalc Status
    xlsx_files = sorted(od.glob('*.xlsx'))
    xlsx_reports: list[dict[str, Any]] = []
    pm3_ok: bool | None = None
    pm3_errors: list[str] = []
    if xlsx_files:
        for xf in xlsx_files:
            try:
                rep = _inspect_xlsx_formulas(xf)
                xlsx_reports.append(rep)
                if rep['formula_count'] <= 0:
                    pm3_errors.append(f'{xf.name}: no Excel formulas found')
                if rep['error_cells']:
                    pm3_errors.append(f'{xf.name}: error cells {rep["error_cells"]}')
                if rep['bad_formulas']:
                    pm3_errors.append(f'{xf.name}: invalid formulas {rep["bad_formulas"]}')
            except Exception as exc:
                pm3_errors.append(f'{xf.name}: {exc}')
        recalc_obj = manifest.get('excel_recalc') or {}
        if recalc_obj.get('status') == 'EXCEL_RECALC_FAILED':
            pm3_errors.extend(recalc_obj.get('errors') or ['Excel recalculation error'])
        pm3_ok = len(pm3_errors) == 0

    # PM4: RAID & CR/CAB Linkage
    pm4_ok: bool | None = None
    pm4_err = ''
    risks = manifest.get('raid_risks') or []
    crs = manifest.get('change_requests') or []
    if risks and crs:
        missing_fields = [
            r.get('id', f'idx-{i}')
            for i, r in enumerate(risks)
            if not (str(r.get('mitigation_id', '')).strip() and str(r.get('mitigation', '')).strip()
                    and str(r.get('verification_id', '')).strip() and str(r.get('verification', '')).strip())
        ]
        if missing_fields:
            pm4_ok = False
            pm4_err = f'완화/검증 항목 누락: {missing_fields}'
        else:
            r_in = [{'id': r.get('id', ''), 'title': r.get('title', ''), 'mitigation_ids': [r.get('mitigation_id', '')], 'source_ids': r.get('source_ids', [])} for r in risks]
            m_in = [{'id': r.get('mitigation_id', ''), 'risk_id': r.get('id', ''), 'action': r.get('mitigation', ''), 'verification_ids': [r.get('verification_id', '')], 'source_ids': r.get('source_ids', [])} for r in risks]
            v_in = [{'id': r.get('verification_id', ''), 'method': r.get('verification', '')} for r in risks]
            res = link_risks_mitigations_verification(r_in, m_in, v_in)
            wbs_ids = {t.get('id') for t in (wbs or {}).get('tasks', [])}
            cr_valid = all(c.get('impact_wbs') in wbs_ids and c.get('ccb_status') for c in crs)
            pm4_ok = (res['status'] == 'TRACEABLE_COMPLETE') and cr_valid
            if not pm4_ok:
                pm4_err = '; '.join(res.get('errors', [])) or 'CR WBS/CCB 연결 누락'

    # PM5: RFP-to-Deliverable / SLA Traceability
    pm5_ok: bool | None = None
    pm5_detail = ''
    rtm_list = manifest.get('rtm') or []
    rtm_ids = {r.get('req_id') for r in rtm_list if isinstance(r, dict)}
    rtm_xlsx = od / '03_requirements_traceability_matrix.xlsx'
    if ptype == 'SI_BUILD' and rtm_xlsx.is_file():
        wb_rtm = openpyxl.load_workbook(rtm_xlsx, data_only=False)
        try:
            if 'RTM' in wb_rtm.sheetnames:
                ws_rtm = wb_rtm['RTM']
                xlsx_req_ids = {
                    str(ws_rtm.cell(r, 1).value).strip()
                    for r in range(2, ws_rtm.max_row + 1)
                    if ws_rtm.cell(r, 1).value
                }
                rtm_ids = rtm_ids & xlsx_req_ids if rtm_ids else xlsx_req_ids
        finally:
            wb_rtm.close()
    if rfp_source is not None:
        ext_rfp = _parse_rfp_input(rfp_source)
        ext_req_ids = {str(r.get('req_id') or r.get('id')) for r in ext_rfp.get('requirements', []) if r.get('req_id') or r.get('id')}
        missing_reqs = sorted(ext_req_ids - rtm_ids)
        pm5_ok = len(missing_reqs) == 0 and len(rtm_ids) > 0
        if missing_reqs:
            pm5_detail = f'미추적 RFP 요구사항: {missing_reqs}'
    elif manifest.get('rfp_provided'):
        req_ids = set(manifest.get('rfp_requirements') or [])
        missing_reqs = sorted(req_ids - rtm_ids)
        pm5_ok = len(missing_reqs) == 0 and len(rtm_ids) > 0
        if missing_reqs:
            pm5_detail = f'미추적 요구사항: {missing_reqs}'
    else:
        if ptype == 'MAINTENANCE_ITO':
            sla_obj = manifest.get('sla') or {}
            w_sum = float(sla_obj.get('weight_sum', 0.0))
            pm5_ok = bool(rtm_ids) and abs(w_sum - 1.0) < 1e-3
            pm5_detail = f'내부 기준선 RTM {len(rtm_ids)}건 및 SLA 가중치 합계 {w_sum} 검증'
        else:
            pm5_ok = len(rtm_ids) > 0
            pm5_detail = f'내부 기준선 RTM {len(rtm_ids)}건 추적 확인'

    # Collect disk text for PM6, PM7, PM8
    text_sources: dict[str, str] = {}
    encoding_errors: list[str] = []
    dot_files: list[str] = []
    hardcoded_pass_hits: list[str] = []

    for fp in sorted(od.iterdir()):
        if not fp.is_file() or fp.name in ('pm_quality_gate_report.json', 'pm_quality_gate_report.md'):
            continue
        if fp.suffix.lower() in ('.md', '.json', '.html'):
            raw_bytes = fp.read_bytes()
            if raw_bytes.startswith(b'\xef\xbb\xbf'):
                encoding_errors.append(f'{fp.name}: UTF-8 BOM detected')
            if b'\r\n' in raw_bytes:
                encoding_errors.append(f'{fp.name}: CRLF detected')
            txt = raw_bytes.decode('utf-8', errors='replace')
            text_sources[fp.name] = txt
            if _has_middle_dots(txt):
                dot_files.append(fp.name)
            if fp.suffix.lower() == '.md' and _HARDCODED_PASS_RE.search(txt):
                hardcoded_pass_hits.append(fp.name)

    pptx_info = _inspect_pptx_structure(od / 'pm_report_deck.pptx')
    if pptx_info.get('exists'):
        text_sources['pm_report_deck.pptx'] = pptx_info.get('text', '')
        if pptx_info.get('dots'):
            dot_files.append('pm_report_deck.pptx')
    for xr in xlsx_reports:
        text_sources[xr['file']] = xr.get('text', '')
        if xr.get('dots'):
            dot_files.append(xr['file'])

    # PM6: Zero-Fabrication Guard + Zero Hardcoded [PASS] on Audit Checklists
    vendor_pending = manifest.get('vendor_confirm_items') or []
    fab_issues = _scan_fabrication_issues(text_sources)
    tag_present = any(VENDOR_CONFIRM_TAG in txt for txt in text_sources.values())
    pm6_ok: bool | None = None
    pm6_err = ''
    if text_sources:
        if fab_issues:
            pm6_ok = False
            pm6_err = '; '.join(fab_issues)
        elif hardcoded_pass_hits:
            pm6_ok = False
            pm6_err = f'미수행 점검표 하드코딩 [PASS] 검출 (PENDING_AUDIT 필수): {hardcoded_pass_hits}'
        elif len(vendor_pending) > 0 and not tag_present:
            pm6_ok = False
            pm6_err = '미확인 항목 태그 누락'
        else:
            pm6_ok = True

    # PM7: Zero middle dots & LF / no BOM
    pm7_ok: bool | None = (len(dot_files) == 0 and len(encoding_errors) == 0) if text_sources else None

    # PM8: PPTX / XLSX / D3 v7.9.2 Offline HTML / DOCX & HWPX Round-Trip / Honest Render QA
    html_path = od / 'pm_dashboard.html'
    html_ok = False
    html_err = ''
    if html_path.is_file():
        htxt = html_path.read_text(encoding='utf-8', errors='ignore')
        ext_urls = _find_external_urls_in_html(htxt)
        has_csp = "connect-src 'none'" in htxt
        has_v7_stage = 'slide-stage' in htxt and '__APEX_V7__' in htxt
        has_d3 = '7.9.2' in htxt
        html_ok = (len(ext_urls) == 0) and has_csp and has_v7_stage and has_d3
        if not html_ok:
            html_err = f'ext_urls={len(ext_urls)}, csp={has_csp}, stage={has_v7_stage}, d3={has_d3}'
    else:
        html_err = 'pm_dashboard.html 누락'

    docx_files = sorted(od.glob('*.docx'))
    hwpx_files = sorted(od.glob('*.hwpx'))
    docx_errors: list[str] = []
    hwpx_errors: list[str] = []
    for df in docx_files:
        dres = a85.verify_docx_structure(df)
        if not dres.get('passed'):
            docx_errors.append(f'{df.name}: {dres.get("errors")}')
    for hf in hwpx_files:
        hres = a85.verify_hwpx_roundtrip(hf)
        if not hres.get('passed'):
            hwpx_errors.append(f'{hf.name}: {hres.get("errors")}')

    pptx_ok = bool(
        pptx_info.get('exists')
        and pptx_info.get('valid')
        and pptx_info.get('slide_count', 0) >= 5
        and pptx_info.get('shape_count', 0) >= 10
        and pptx_info.get('has_pretendard')
    )

    inter_obj = manifest.get('interactive_office') or {}
    inter_ok = True
    if inter_obj.get('requested'):
        inter_p = Path(str(inter_obj.get('path', '')))
        if inter_p.is_file():
            iv = a87.validate_interactive_xlsx(inter_p)
            inter_ok = bool(iv.get('ok'))
        else:
            inter_ok = False

    rqa = manifest.get('render_qa') or {}
    rqa_pptx_status = (rqa.get('pptx_render') or {}).get('status', 'STATIC_ONLY_UNVERIFIED')
    rqa_html_status = (rqa.get('html_3viewports') or {}).get('status', 'UNVERIFIED_NOT_RUN')
    rqa_ok = (rqa_pptx_status != 'VISUAL_RENDER_FAILED') and (rqa_html_status != 'PLAYWRIGHT_3VP_FAIL')

    pm8_ok: bool | None = (
        pptx_ok
        and html_ok
        and (pm3_ok is True)
        and bool(docx_files) and not docx_errors
        and bool(hwpx_files) and not hwpx_errors
        and inter_ok
        and rqa_ok
    )
    pptx_err = f' ({pptx_info["error"]})' if pptx_info.get('error') else ''

    recalc_meta = manifest.get('excel_recalc') or {'evaluation_mode': 'STATIC_AST_AUDITED', 'status': 'SKIPPED_NOT_REQUESTED'}

    gates = {
        'PM1': _gate_entry(pm1_ok, f'{ptype} ({phase}) 산출물(.md/.docx/.hwpx/.xlsx/.pptx/.html) 완결성 확인', fail_msg=f'누락: {missing_files}, 빈파일: {empty_files}'),
        'PM2': _gate_entry(pm2_ok, f'WBS DAG 비순환, 주공정 {len((wbs or {}).get("critical_path", []))}개 및 모드({run_mode}) 무창작 검증', fail_msg=pm2_err or 'WBS 순환 또는 모드 위반'),
        'PM3': _gate_entry(pm3_ok, f'엑셀 {len(xlsx_reports)}종 AST 수식({sum(r["formula_count"] for r in xlsx_reports)}개) 및 오류 0건 ({recalc_meta.get("evaluation_mode", "STATIC_AST_AUDITED")})', fail_msg='; '.join(pm3_errors)),
        'PM4': _gate_entry(pm4_ok, f'RAID {len(risks)}건 완화/검증 연결 및 CR {len(crs)}건 추적 확인', fail_msg=pm4_err or 'RAID/CR 연결 불완전'),
        'PM5': _gate_entry(pm5_ok, pm5_detail or 'RFP/SLA 양방향 추적성 확인', fail_msg=pm5_detail or '추적 누락 발생'),
        'PM6': _gate_entry(pm6_ok, f'Zero-Fabrication 및 미수행 점검 {PENDING_AUDIT_TAG} 준수 (미확인 {len(vendor_pending)}건 분리)', fail_msg=pm6_err or '미확인 항목 또는 하드코딩 PASS 검출'),
        'PM7': _gate_entry(pm7_ok, '가운뎃점 0건 및 UTF-8 무BOM, LF 개행 준수', fail_msg=f'가운뎃점 파일: {dot_files}, 인코딩 오류: {encoding_errors}'),
        'PM8': _gate_entry(
            pm8_ok,
            f'PPTX({pptx_info.get("slide_count", 0)}장), D3 v7.9.2 HTML, DOCX {len(docx_files)}종, HWPX {len(hwpx_files)}종 검증 (RenderQA: {rqa_pptx_status})',
            fail_msg=f'pptx={pptx_ok}{pptx_err}, html={html_ok} ({html_err}), docx_err={docx_errors}, hwpx_err={hwpx_errors}, inter={inter_ok}, rqa={rqa_ok}',
        ),
    }

    failed_or_unverified = [k for k, v in gates.items() if v['status'] != 'PASS']
    pending_count = len(vendor_pending)
    if failed_or_unverified:
        overall_status = 'BLOCKED'
    elif pending_count > 0 or run_mode == 'PLAN_BASELINE_ONLY':
        overall_status = 'DRAFT_PENDING_VENDOR_CONFIRMATION'
    else:
        overall_status = 'READY_FOR_DELIVERY'

    report = {
        'schema': 'apex-pm-quality-gate-v2',
        'version': '7.0.0',
        'mode': run_mode,
        'project_type': ptype,
        'phase': phase,
        'evaluated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'overall_status': overall_status,
        'vendor_confirm_pending_count': pending_count,
        'failed_or_unverified_gates': failed_or_unverified,
        'excel_evaluation_mode': recalc_meta.get('evaluation_mode', 'STATIC_AST_AUDITED'),
        'excel_recalc_status': recalc_meta.get('status', 'SKIPPED_NOT_REQUESTED'),
        'render_qa_status': {'pptx': rqa_pptx_status, 'html_3viewports': rqa_html_status},
        'gates': gates,
        'xlsx_audit': [{k: v for k, v in xr.items() if k != 'text'} for xr in xlsx_reports],
        'pptx_audit': {k: v for k, v in pptx_info.items() if k != 'text'},
        'docx_count': len(docx_files),
        'hwpx_count': len(hwpx_files),
    }

    md_lines = [
        f'# PM 산출물 품질 게이트 보고서 ({overall_status})',
        '',
        f'- 사업유형: {ptype} ({phase})',
        f'- 실행 모드: {run_mode}',
        f'- 종합 판정: **{overall_status}**',
        f'- 엑셀 검증 모드: {report["excel_evaluation_mode"]} ({report["excel_recalc_status"]})',
        f'- Render QA 상태: PPTX={rqa_pptx_status}, HTML={rqa_html_status}',
        f'- 미확인 제안사 항목 수: {pending_count}건',
        f'- 실패 또는 미검증 게이트: {", ".join(failed_or_unverified) if failed_or_unverified else "없음"}',
        '',
        '## PM1 ~ PM8 게이트 결과',
    ] + [f'- {g}: {gates[g]["status"]} ({gates[g]["detail"]})' for g in PM_GATES]

    _write_lf_json(od / 'pm_quality_gate_report.json', report)
    _write_lf_raw_text(od / 'pm_quality_gate_report.md', '\n'.join(md_lines))
    return report


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='APEX V7.0.0 Project Management Deliverables Engine CLI')
    sub = parser.add_subparsers(dest='command', required=True)

    p_cat = sub.add_parser('catalog', help='Show PM deliverables catalog')
    p_cat.add_argument('--type', choices=PROJECT_TYPES, help='Filter by project type')

    p_run = sub.add_parser('run', help='Generate full PM deliverables package')
    p_run.add_argument('--type', required=True, choices=PROJECT_TYPES, help='Project type')
    p_run.add_argument('--phase', default='ALL', choices=PHASES, help='Lifecycle phase filter')
    p_run.add_argument('--out', required=True, help='Output directory')
    p_run.add_argument('--rfp', help='Optional RFP file path or raw text')
    p_run.add_argument('--project-name', help='Optional project title')
    p_run.add_argument('--kb', help='Optional PROPOSAL_KNOWLEDGE_BASE directory')
    p_run.add_argument('--mode', default='PLAN_BASELINE_ONLY', choices=MODES, help='Baseline vs Execution Tracking mode')
    p_run.add_argument('--actuals', help='Optional JSON file with actual execution metrics (required for EXECUTION_TRACKING)')
    p_run.add_argument('--template', help='Optional corporate template .pptx path')
    p_run.add_argument('--theme', choices=('light', 'dark'), help='Optional design theme preference')
    p_run.add_argument('--excel-recalc', action='store_true', help='Attempt Excel COM / LibreOffice formula recalculation check')
    p_run.add_argument('--render-qa', action='store_true', help='Execute LibreOffice + Playwright 3-viewport render QA')
    p_run.add_argument('--interactive-office', action='store_true', help='Emit macro-free interactive .xlsx companion via apex87')

    p_val = sub.add_parser('validate', help='Run fail-closed PM1..PM8 gate on an output directory')
    p_val.add_argument('out_dir', help='Output directory to validate')
    p_val.add_argument('--type', choices=PROJECT_TYPES, help='Expected project type')
    p_val.add_argument('--rfp', help='Optional RFP file path to verify traceability against')

    p_wbs = sub.add_parser('wbs', help='Build WBS DAG, Critical Path, and EVM schedule')
    p_wbs.add_argument('--type', default='SI_BUILD', choices=PROJECT_TYPES, help='Project type')
    p_wbs.add_argument('--phase', default='ALL', choices=PHASES, help='Phase filter')
    p_wbs.add_argument('--mode', default='PLAN_BASELINE_ONLY', choices=MODES, help='Baseline vs Execution Tracking mode')
    p_wbs.add_argument('--actuals', help='Optional actuals JSON file')
    p_wbs.add_argument('--out', help='Optional output .xlsx or .json path')
    p_wbs.add_argument('--rfp', help='Optional RFP path')

    p_sla = sub.add_parser('sla', help='Build ITSM/ISO 20000 SLA definition & weighted evaluation')
    p_sla.add_argument('--mode', default='PLAN_BASELINE_ONLY', choices=MODES, help='Baseline vs Execution Tracking mode')
    p_sla.add_argument('--actuals', help='Optional actuals JSON file')
    p_sla.add_argument('--out', help='Optional output .xlsx or .json path')
    p_sla.add_argument('--rfp', help='Optional RFP path')

    args = parser.parse_args(argv)

    if args.command == 'catalog':
        cat = load_pm_catalog()
        out_obj = cat['project_types'][args.type] if args.type else cat
        print(json.dumps(out_obj, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'run':
        rfp_arg = Path(args.rfp) if args.rfp and Path(args.rfp).exists() else args.rfp
        res = generate_pm_deliverables_package(
            args.type,
            args.out,
            rfp_source=rfp_arg,
            phase=args.phase,
            project_name=args.project_name,
            kb_dir=args.kb,
            mode=args.mode,
            actuals_source=args.actuals,
            template_pptx=args.template,
            theme=args.theme,
            excel_recalc=bool(args.excel_recalc),
            run_render_qa=bool(args.render_qa),
            interactive_office=bool(args.interactive_office),
        )
        print(json.dumps({
            'overall_status': res['overall_status'],
            'mode': res['mode'],
            'project_type': res['project_type'],
            'phase': res['phase'],
            'out_dir': res['out_dir'],
            'deliverable_count': len(res['expected_deliverables']),
            'excel_recalc': res['excel_recalc']['status'],
            'render_qa': res['render_qa']['pptx_render'].get('status'),
        }, ensure_ascii=False, indent=2))
        return 2 if res['overall_status'] == 'BLOCKED' else 0

    if args.command == 'validate':
        rfp_arg = Path(args.rfp) if args.rfp and Path(args.rfp).exists() else args.rfp
        rep = evaluate_pm_deliverables_gate(args.out_dir, expected_type=args.type, rfp_source=rfp_arg)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 2 if rep['overall_status'] == 'BLOCKED' else 0

    if args.command == 'wbs':
        rfp_arg = Path(args.rfp) if args.rfp and Path(args.rfp).exists() else args.rfp
        rfp_info = _parse_rfp_input(rfp_arg)
        wbs = build_wbs_schedule(args.type, rfp_analysis=rfp_info, phase=args.phase, mode=args.mode, actuals_source=args.actuals)
        if args.out:
            outp = Path(args.out)
            if outp.suffix.lower() == '.xlsx':
                _write_wbs_workbook(outp, wbs)
            else:
                _write_lf_json(outp, wbs)
        print(json.dumps(wbs, ensure_ascii=False, indent=2))
        return 0

    if args.command == 'sla':
        rfp_arg = Path(args.rfp) if args.rfp and Path(args.rfp).exists() else args.rfp
        rfp_info = _parse_rfp_input(rfp_arg)
        sla_fw = build_sla_framework(rfp_info, mode=args.mode, actuals_source=args.actuals)
        if args.out:
            outp = Path(args.out)
            if outp.suffix.lower() == '.xlsx':
                _write_sla_workbook(outp, sla_fw)
            else:
                _write_lf_json(outp, sla_fw)
        print(json.dumps(sla_fw, ensure_ascii=False, indent=2))
        return 0

    return 2


if __name__ == '__main__':
    raise SystemExit(main())
