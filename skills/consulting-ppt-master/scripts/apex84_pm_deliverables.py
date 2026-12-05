"""APEX V6.1.0 Project Management Deliverables Engine (`apex84_pm_deliverables.py`).

Generates complete lifecycle PM deliverable packages across 3 project types:
1. SI_BUILD (구축사업: 시스템 구축, 고도화, 차세대, DR구축)
2. ISP_ISMP (ISP/ISMP 컨설팅사업)
3. MAINTENANCE_ITO (유지보수 및 운영사업)

Compliant with Korean e-Gov Information System Construction/Operation Guidelines,
Information System Audit Standards, e-Gov PMO Guidelines, ITSM/ISO 20000, and PMBOK.

Outputs:
- Real editable Excel Workbooks (.xlsx via openpyxl) with real Excel formulas
- Complete structured Markdown + JSON PM deliverables
- Real editable Executive PM Report PPTX (pm_report_deck.pptx via python-pptx, Pretendard)
- Zero-network Offline Interactive PM Dashboard HTML (pm_dashboard.html)
- Fail-closed PM Deliverable Quality Gate (PM1..PM8)

Offline-only (zero network calls). LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import datetime as _dt
import html as _html
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_xml_fromstring
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from apex56_integrity import DOTS, norm, sha
from apex75_consulting_intel import (
    CycleDetectedError,
    build_initiative_dag,
    link_risks_mitigations_verification,
)

__all__ = [
    'PROJECT_TYPES',
    'PHASES',
    'PM_GATES',
    'VENDOR_CONFIRM_TAG',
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
PM_GATES: tuple[str, ...] = ('PM1', 'PM2', 'PM3', 'PM4', 'PM5', 'PM6', 'PM7', 'PM8')
VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'

_EXTERNAL_URL_RE = re.compile(r'(?:https?://|wss?://|(?<![a-zA-Z0-9:])//[a-zA-Z0-9.-]+)', re.I)
_EXCEL_ERROR_RE = re.compile(r'#(?:REF!|NAME\?|VALUE!|DIV/0!|N/A|NUM!|NULL!)')
_REQ_ID_RE = re.compile(
    r'\b((?:REQ|SFR|PER|SER|DAR|PMR|QUR|COR|INR|TER|MAR|AUR|CLR|OPR)-[A-Z0-9-]+)\b'
)

# Unverified vendor claim patterns for PM6 zero-fabrication check
_UNVERIFIED_VENDOR_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r'당사[는의]?\s+[^.\n]{0,40}\d+\s*건\s*(?:수행|구축|납품|보유)'),
    re.compile(r'(?:특급|고급|중급|초급)기술자\s+[가-힣]{2,4}\s*(?:\(|투입|배정|경력)'),
    re.compile(r'(?:확정|최종)\s*(?:계약금액|투입단가|유지보수\s*요율|단가)\s*[:=]?\s*\d[\d,.]*\s*(?:원|만원|억원|%)'),
    re.compile(r'(?:ISO\s*27001|ISMS|CMMI|GS인증|특허)\s*(?:인증번호|등록번호)\s*[:=]?\s*[A-Z0-9-]+'),
)

_FALLBACK_PROFILES: dict[str, dict[str, Any]] = {
    'cover': {
        'id': 'D03',
        'name': 'Mission Critical',
        'palette': {
            'bg': '#101D35',
            'surface': '#1C304D',
            'ink': '#F8FAFC',
            'muted': '#CBD5E1',
            'line': '#334E73',
            'accent': '#38BDF8',
            'accent_secondary': '#2DD4BF',
            'highlight': '#F59E0B',
        },
    },
    'program': {
        'id': 'D09',
        'name': 'Program Management',
        'palette': {
            'bg': '#FFFFFF',
            'surface': '#F4F6F9',
            'ink': '#101D35',
            'muted': '#475569',
            'line': '#D8DFE8',
            'accent': '#2563EB',
            'accent_secondary': '#0F766E',
            'highlight': '#D97706',
        },
    },
    'data': {
        'id': 'D64',
        'name': 'PowerBI Executive Light',
        'palette': {
            'bg': '#F8FAFC',
            'surface': '#FFFFFF',
            'ink': '#1E293B',
            'muted': '#475569',
            'line': '#CBD5E1',
            'accent': '#0284C7',
            'accent_secondary': '#0F766E',
            'highlight': '#D97706',
        },
    },
}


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


def _write_lf_text(path: Path | str, content: str) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    normalized = _strip_dots(content).replace('\r\n', '\n').replace('\r', '\n')
    if normalized and not normalized.endswith('\n'):
        normalized += '\n'
    with p.open('w', encoding='utf-8', newline='\n') as f:
        f.write(normalized)
    return p


def _write_lf_raw_text(path: Path | str, content: str) -> Path:
    """Write text preserving internal formatting (newlines) while stripping dots."""
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    lines = [_strip_dots(line) if line.strip() else '' for line in content.replace('\r\n', '\n').replace('\r', '\n').split('\n')]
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


def _load_design_profiles() -> dict[str, dict[str, Any]]:
    """Load D03, D09, D64 from apex83_design_profiles or references JSON, with safe fallback."""
    resolved = {k: dict(v) for k, v in _FALLBACK_PROFILES.items()}
    try:
        import apex83_design_profiles as a83  # type: ignore
        get_fn = getattr(a83, 'get_profile', None)
        if callable(get_fn):
            for role, pid in (('cover', 'D03'), ('program', 'D09'), ('data', 'D64')):
                prof = get_fn(pid)
                if isinstance(prof, dict) and isinstance(prof.get('palette'), dict):
                    resolved[role] = prof
            return resolved
    except Exception:
        pass

    cat_path = Path(__file__).resolve().parent.parent / 'references' / 'design-profiles-catalog.json'
    if cat_path.is_file():
        try:
            data = json.loads(cat_path.read_text(encoding='utf-8'))
            profs = data.get('profiles', [])
            by_id = (
                {p['id']: p for p in profs if isinstance(p, dict) and 'id' in p}
                if isinstance(profs, list)
                else (profs if isinstance(profs, dict) else {})
            )
            for role, pid in (('cover', 'D03'), ('program', 'D09'), ('data', 'D64')):
                prof = by_id.get(pid)
                if isinstance(prof, dict) and isinstance(prof.get('palette'), dict):
                    resolved[role] = prof
        except Exception:
            pass
    return resolved


# ---------------------------------------------------------------------------
# RFP & KB Safe Adapters
# ---------------------------------------------------------------------------

def _parse_rfp_input(rfp_source: Any) -> dict[str, Any]:
    """Extract project overview, requirements, deliverables, and SLA hints from RFP."""
    if rfp_source is None:
        return {'provided': False, 'requirements': [], 'sla_hints': [], 'raw_text': ''}

    raw_text = ''
    if isinstance(rfp_source, dict):
        return {
            'provided': True,
            'title': _strip_dots(rfp_source.get('project_overview', {}).get('title', '') or rfp_source.get('title', '')),
            'period': _strip_dots(rfp_source.get('project_overview', {}).get('period', '')),
            'budget': _strip_dots(rfp_source.get('project_overview', {}).get('budget', '')),
            'requirements': list(rfp_source.get('requirements') or []),
            'sla_hints': list(rfp_source.get('sla_hints') or []),
            'raw_text': _strip_dots(json.dumps(rfp_source, ensure_ascii=False)),
        }

    # Try apex80 if file path or string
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
        return {
            'provided': True,
            'title': _strip_dots(ov.get('title', '')),
            'period': _strip_dots(ov.get('period', '')),
            'budget': _strip_dots(ov.get('budget', '')),
            'requirements': reqs,
            'sla_hints': _extract_sla_hints(raw_text),
            'raw_text': _strip_dots(raw_text),
        }
    except Exception:
        pass

    p = Path(rfp_source) if isinstance(rfp_source, (str, Path)) and len(str(rfp_source)) < 300 else None
    if p and p.is_file():
        raw_text = p.read_text(encoding='utf-8-sig', errors='ignore')
    else:
        raw_text = str(rfp_source)

    reqs: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    for line_no, line in enumerate(raw_text.splitlines(), 1):
        m = _REQ_ID_RE.search(line)
        if m:
            rid = m.group(1)
            if rid not in seen_ids:
                seen_ids.add(rid)
                reqs.append({
                    'req_id': rid,
                    'name': _strip_dots(line.replace(rid, '').strip(' :-|'))[:80] or rid,
                    'definition': _strip_dots(line),
                    'source_id': f'SRC-LINE-{line_no}',
                    'section': f'line:{line_no}',
                })
    return {
        'provided': True,
        'title': '',
        'period': '',
        'budget': '',
        'requirements': reqs,
        'sla_hints': _extract_sla_hints(raw_text),
        'raw_text': _strip_dots(raw_text),
    }


def _extract_sla_hints(raw_text: str) -> list[dict[str, Any]]:
    hints: list[dict[str, Any]] = []
    patterns = [
        ('SLA-01', '서비스 가동률', r'가동률\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
        ('SLA-02', '장애 초기대응시간(MTTA)', r'(?:MTTA|초기대응)\s*[:=]?\s*(\d+)\s*분'),
        ('SLA-03', '장애 평균복구시간(MTTR)', r'(?:MTTR|복구시간)\s*[:=]?\s*(\d+)\s*분'),
        ('SLA-04', 'SR 적기처리율', r'적기처리율\s*[:=]?\s*(\d+(?:\.\d+)?)\s*%'),
    ]
    for sid, name, pat in patterns:
        m = re.search(pat, raw_text, re.I)
        if m:
            hints.append({'sla_id': sid, 'name': name, 'target': float(m.group(1))})
    return hints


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
# WBS, Critical Path (DAG) & EVM Engine
# ---------------------------------------------------------------------------

def _default_wbs_tasks(project_type: str) -> list[dict[str, Any]]:
    if project_type == 'SI_BUILD':
        return [
            {'id': 'W1.1', 'phase': '착수', 'name': '사업착수 및 수행계획서(PMP) 확정', 'depends_on': [], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 2.0, 'bac': 10.0, 'ac': 9.8, 'owner': 'PM', 'deliverable': '사업수행계획서(PMP)'},
            {'id': 'W2.1', 'phase': '분석', 'name': '요구사항 상세 분석 및 RTM 기준선 수립', 'depends_on': ['W1.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 6.0, 'bac': 18.0, 'ac': 17.5, 'owner': '분석PL', 'deliverable': '요구사항 추적 매트릭스(RTM)'},
            {'id': 'W3.1', 'phase': '설계', 'name': '아키텍처, DB 및 보안 설계', 'depends_on': ['W2.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 0.95, 'mm': 8.0, 'bac': 22.0, 'ac': 21.5, 'owner': '아키텍트', 'deliverable': '아키텍처 및 보안 설계서'},
            {'id': 'W3.2', 'phase': '설계', 'name': '요구단계 감리 및 품질 게이트 점검', 'depends_on': ['W2.1'], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 2.0, 'bac': 6.0, 'ac': 6.0, 'owner': 'QA리더', 'deliverable': '품질보증 및 감리 점검표'},
            {'id': 'W4.1', 'phase': '구현', 'name': '핵심 업무모듈 및 연계 인터페이스 구현', 'depends_on': ['W3.1', 'W3.2'], 'duration_weeks': 8, 'planned_pct': 0.85, 'actual_pct': 0.82, 'mm': 18.0, 'bac': 40.0, 'ac': 34.0, 'owner': '개발PL', 'deliverable': '구현 소스 및 형상기준선'},
            {'id': 'W4.2', 'phase': '구현', 'name': '보안 시큐어코딩 및 취약점 사전 점검', 'depends_on': ['W3.1'], 'duration_weeks': 3, 'planned_pct': 0.80, 'actual_pct': 0.80, 'mm': 3.0, 'bac': 8.0, 'ac': 6.4, 'owner': '보안담당', 'deliverable': '보안관리 점검표'},
            {'id': 'W5.1', 'phase': '시험', 'name': '통합시험, 성능부하 및 인수시험 수행', 'depends_on': ['W4.1', 'W4.2'], 'duration_weeks': 4, 'planned_pct': 0.50, 'actual_pct': 0.48, 'mm': 7.0, 'bac': 16.0, 'ac': 7.8, 'owner': '테스트리더', 'deliverable': '통합 및 인수시험 결과서'},
            {'id': 'W6.1', 'phase': '전개', 'name': '데이터 이관, 시스템 전개 및 모의 전환', 'depends_on': ['W5.1'], 'duration_weeks': 2, 'planned_pct': 0.25, 'actual_pct': 0.25, 'mm': 4.0, 'bac': 10.0, 'ac': 2.5, 'owner': '인프라PL', 'deliverable': '전개 및 전환 보고서'},
            {'id': 'W7.1', 'phase': '완료', 'name': '사용자 교육, 기술이전, 인수인계 및 종료감리', 'depends_on': ['W6.1'], 'duration_weeks': 2, 'planned_pct': 0.10, 'actual_pct': 0.10, 'mm': 3.0, 'bac': 10.0, 'ac': 1.0, 'owner': 'PM', 'deliverable': '인수인계 및 하자보수 계획서'},
        ]
    if project_type == 'ISP_ISMP':
        return [
            {'id': 'ISP1.1', 'phase': '1단계 착수', 'name': 'ISP 사업수행계획 확정 및 추진체계 구성', 'depends_on': [], 'duration_weeks': 2, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 2.0, 'bac': 10.0, 'ac': 9.8, 'owner': 'PM', 'deliverable': 'ISP 사업수행계획서'},
            {'id': 'ISP2.1', 'phase': '2단계 현황분석', 'name': '현업 인터뷰, 워크숍 및 기초자료 수집', 'depends_on': ['ISP1.1'], 'duration_weeks': 4, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 5.0, 'bac': 18.0, 'ac': 17.6, 'owner': '컨설팅PL', 'deliverable': '인터뷰 및 자료수집 관리대장'},
            {'id': 'ISP2.2', 'phase': '2단계 현황분석', 'name': 'As-Is 4대 아키텍처(BA, AA, DA, TA) 진단', 'depends_on': ['ISP2.1'], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 0.95, 'mm': 5.0, 'bac': 16.0, 'ac': 15.5, 'owner': 'EA아키텍트', 'deliverable': 'As-Is 현황 분석서'},
            {'id': 'ISP3.1', 'phase': '3단계 목표모델', 'name': 'To-Be 4대 아키텍처 및 보안 목표모델 수립', 'depends_on': ['ISP2.2'], 'duration_weeks': 4, 'planned_pct': 0.85, 'actual_pct': 0.82, 'mm': 6.0, 'bac': 22.0, 'ac': 18.5, 'owner': '수석아키텍트', 'deliverable': 'BA/AA/DA/TA GAP 분석서'},
            {'id': 'ISP4.1', 'phase': '4단계 이행계획', 'name': '이행과제 포트폴리오 도출 및 가중우선순위 평가', 'depends_on': ['ISP3.1'], 'duration_weeks': 3, 'planned_pct': 0.65, 'actual_pct': 0.65, 'mm': 4.0, 'bac': 14.0, 'ac': 9.0, 'owner': '전략컨설턴트', 'deliverable': '이행과제 우선순위 매트릭스'},
            {'id': 'ISP4.2', 'phase': '4단계 이행계획', 'name': '투자소요예산(TCO, ROI, B-C) 및 로드맵 확정', 'depends_on': ['ISP4.1'], 'duration_weeks': 2, 'planned_pct': 0.50, 'actual_pct': 0.50, 'mm': 3.0, 'bac': 10.0, 'ac': 5.0, 'owner': '재무분석가', 'deliverable': '투자소요예산 분석서'},
            {'id': 'ISP5.1', 'phase': '5단계 완료', 'name': '차기 본사업 RFP 초안 작성 및 최종 품질검수', 'depends_on': ['ISP4.2'], 'duration_weeks': 2, 'planned_pct': 0.25, 'actual_pct': 0.25, 'mm': 3.0, 'bac': 10.0, 'ac': 2.5, 'owner': 'PM', 'deliverable': '차기 RFP 초안 및 최종보고서'},
        ]
    # MAINTENANCE_ITO
    return [
        {'id': 'ITO1.1', 'phase': '인수(Transition-In)', 'name': '현행 시스템 및 CMDB 자산 인수, 운영계획 확정', 'depends_on': [], 'duration_weeks': 3, 'planned_pct': 1.0, 'actual_pct': 1.0, 'mm': 3.0, 'bac': 12.0, 'ac': 11.8, 'owner': '운영PM', 'deliverable': '통합유지관리 사업수행계획서'},
        {'id': 'ITO2.1', 'phase': '상시운영', 'name': '24x365 관제, SR 접수 및 일상 운영체계 가동', 'depends_on': ['ITO1.1'], 'duration_weeks': 12, 'planned_pct': 0.90, 'actual_pct': 0.90, 'mm': 12.0, 'bac': 36.0, 'ac': 32.0, 'owner': '서비스데스크', 'deliverable': 'ITSM 운영 관리대장'},
        {'id': 'ITO3.1', 'phase': '예방점검', 'name': '일, 주, 월, 분기 정기 예방점검 및 백업 검증', 'depends_on': ['ITO1.1'], 'duration_weeks': 12, 'planned_pct': 0.90, 'actual_pct': 0.88, 'mm': 6.0, 'bac': 18.0, 'ac': 16.0, 'owner': '인프라담당', 'deliverable': '정기 예방점검 및 보안 체크리스트'},
        {'id': 'ITO4.1', 'phase': '장애 및 변경', 'name': '장애대응, RCA 근본원인 분석, CAB 변경 및 모의훈련', 'depends_on': ['ITO2.1'], 'duration_weeks': 8, 'planned_pct': 0.80, 'actual_pct': 0.80, 'mm': 8.0, 'bac': 24.0, 'ac': 19.0, 'owner': '장애관리자', 'deliverable': '장애대응 및 모의훈련 결과서'},
        {'id': 'ITO5.1', 'phase': 'SLA 평가', 'name': '월간 SLA 지표 측정, 가중평가 및 운영실적 보고', 'depends_on': ['ITO3.1', 'ITO4.1'], 'duration_weeks': 4, 'planned_pct': 0.75, 'actual_pct': 0.75, 'mm': 3.0, 'bac': 10.0, 'ac': 7.5, 'owner': '품질관리자', 'deliverable': '월간 SLA 평가표 및 운영보고서'},
        {'id': 'ITO6.1', 'phase': '인계(Transition-Out)', 'name': '운영산출물 최신화 및 차기 사업자 인수인계 완료', 'depends_on': ['ITO5.1'], 'duration_weeks': 3, 'planned_pct': 0.20, 'actual_pct': 0.20, 'mm': 3.0, 'bac': 10.0, 'ac': 2.0, 'owner': '운영PM', 'deliverable': '인수인계 계획서 및 완료확인서'},
    ]


def build_wbs_schedule(
    project_type: str,
    *,
    rfp_analysis: dict[str, Any] | None = None,
    phase: str = 'ALL',
    project_name: str | None = None,
    custom_tasks: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Build WBS DAG, validate acyclicity, compute Critical Path, Float, and EVM metrics."""
    ptype = project_type.upper()
    if ptype not in PROJECT_TYPES:
        raise ValueError(f'unsupported project_type: {project_type}')
    tasks = [dict(t) for t in (custom_tasks if custom_tasks is not None else _default_wbs_tasks(ptype))]

    # Validate acyclicity and compute forward pass via apex75_consulting_intel
    dag = build_initiative_dag(tasks)
    order = dag['topological_order']
    sched = dag['schedule']
    total_dur = float(dag['total_duration_weeks'])
    by_id = {t['id']: t for t in tasks}

    # Backward pass for LS, LF, Total Float
    succs: dict[str, list[str]] = {tid: [] for tid in by_id}
    for t in tasks:
        for d in t.get('depends_on', []):
            succs[d].append(t['id'])

    ls: dict[str, float] = {}
    lf: dict[str, float] = {}
    for tid in reversed(order):
        dur = float(by_id[tid].get('duration_weeks', 1))
        if not succs[tid]:
            lf[tid] = total_dur
        else:
            lf[tid] = min(ls[s] for s in succs[tid])
        ls[tid] = round(lf[tid] - dur, 4)

    crit_set = set(dag['critical_path'])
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
        a_pct = float(t.get('actual_pct', p_pct))
        pv = round(bac * p_pct, 2)
        ev = round(bac * a_pct, 2)
        ac = float(t.get('ac', ev))
        tot_bac += bac
        tot_pv += pv
        tot_ev += ev
        tot_ac += ac
        t.update({
            'es': es,
            'ef': ef,
            'ls': ls[tid],
            'lf': lf[tid],
            'total_float': t_float,
            'is_critical': (tid in crit_set) or (abs(t_float) < 1e-6),
            'pv': pv,
            'ev': ev,
            'ac': ac,
            'spi': round(ev / pv, 3) if pv else 0.0,
            'cpi': round(ev / ac, 3) if ac else 0.0,
        })
        enriched_tasks.append(_clean_nested(t))

    spi_total = round(tot_ev / tot_pv, 3) if tot_pv else 0.0
    cpi_total = round(tot_ev / tot_ac, 3) if tot_ac else 0.0
    eac_total = round(tot_bac / cpi_total, 2) if cpi_total else 0.0

    return {
        'schema': 'apex-pm-wbs-schedule-v1',
        'project_type': ptype,
        'phase': phase,
        'project_name': _strip_dots(project_name or (rfp_analysis or {}).get('title') or f'{ptype} 표준 사업'),
        'acyclic': True,
        'topological_order': order,
        'waves': dag['waves'],
        'critical_path': dag['critical_path'],
        'total_duration_weeks': total_dur,
        'tasks': enriched_tasks,
        'evm': {
            'unit_note': f'기준 계획지수(Baseline Index) 단위 적용, 실제 계약 단가 및 인건비는 {VENDOR_CONFIRM_TAG}',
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
        },
    }


# ---------------------------------------------------------------------------
# SLA Framework Engine (MAINTENANCE_ITO)
# ---------------------------------------------------------------------------

def build_sla_framework(
    rfp_analysis: dict[str, Any] | None = None,
    *,
    measurements: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Build ITSM/ISO 20000 SLA definition and monthly weighted evaluation model."""
    hints = {h['sla_id']: h['target'] for h in (rfp_analysis or {}).get('sla_hints', []) if 'sla_id' in h}
    meas_map = {m['sla_id']: m.get('actual') for m in (measurements or []) if isinstance(m, dict) and 'sla_id' in m}

    metrics = [
        {
            'sla_id': 'SLA-01',
            'name': '서비스 가동률',
            'direction': 'MAX',
            'target': float(hints.get('SLA-01', 99.9)),
            'unit': '%',
            'weight': 0.25,
            'actual_input': float(meas_map['SLA-01']) if 'SLA-01' in meas_map else float(hints.get('SLA-01', 99.9)),
            'actual_verified': 'SLA-01' in meas_map,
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
            'actual_input': float(meas_map['SLA-02']) if 'SLA-02' in meas_map else float(hints.get('SLA-02', 15.0)),
            'actual_verified': 'SLA-02' in meas_map,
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
            'actual_input': float(meas_map['SLA-03']) if 'SLA-03' in meas_map else float(hints.get('SLA-03', 120.0)),
            'actual_verified': 'SLA-03' in meas_map,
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
            'actual_input': float(meas_map['SLA-04']) if 'SLA-04' in meas_map else float(hints.get('SLA-04', 95.0)),
            'actual_verified': 'SLA-04' in meas_map,
            'measurement_basis': '월간 접수 SR 중 합의 기한 내 완료 비율',
            'penalty_rule': f'95% 미만 시 원인 분석 및 시정조치 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-05',
            'name': '보안 취약점 및 패치 준수율',
            'direction': 'MAX',
            'target': 100.0,
            'unit': '%',
            'weight': 0.15,
            'actual_input': float(meas_map['SLA-05']) if 'SLA-05' in meas_map else 100.0,
            'actual_verified': 'SLA-05' in meas_map,
            'measurement_basis': '긴급 보안패치 및 취약점 조치 기한 준수율',
            'penalty_rule': f'중대한 보안 미조치 발생 시 즉시 시정 ({VENDOR_CONFIRM_TAG})',
        },
        {
            'sla_id': 'SLA-06',
            'name': '정기 예방점검 이행률',
            'direction': 'MAX',
            'target': 100.0,
            'unit': '%',
            'weight': 0.10,
            'actual_input': float(meas_map['SLA-06']) if 'SLA-06' in meas_map else 100.0,
            'actual_verified': 'SLA-06' in meas_map,
            'measurement_basis': '일, 주, 월, 분기 예방점검 계획 대비 실이행 비율',
            'penalty_rule': f'미이행 점검 발견 시 익월 보완 보고 ({VENDOR_CONFIRM_TAG})',
        },
    ]

    weighted_sum = 0.0
    for m in metrics:
        tgt = m['target']
        act = m['actual_input']
        if m['direction'] == 'MAX':
            ach = min(120.0, round((act / tgt) * 100.0, 2)) if tgt else 0.0
        else:
            ach = min(120.0, round((tgt / act) * 100.0, 2)) if act else 0.0
        w_score = round(ach * m['weight'], 2)
        m['achievement_pct'] = ach
        m['weighted_score'] = w_score
        m['status_mode'] = 'VERIFIED_MEASUREMENT' if m['actual_verified'] else f'BASELINE_TEMPLATE {VENDOR_CONFIRM_TAG}'
        weighted_sum += w_score

    return {
        'schema': 'apex-pm-sla-framework-v1',
        'weight_sum': round(sum(m['weight'] for m in metrics), 4),
        'baseline_score_total': round(weighted_sum, 2),
        'measurement_verified_all': all(m['actual_verified'] for m in metrics),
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
            {'id': 'ISS-01', 'type': 'Issue', 'title': '감리 대비 산출물 표준 템플릿 사전 합의 필요', 'impact': 3, 'probability': 4, 'mitigation_id': 'MIT-03', 'mitigation': '착수 2주 내 발주처 및 감리법인 산출물 테일러링 합의', 'verification_id': 'VER-03', 'verification': '산출물 테일러링 합의서 및 CCB 승인 기록', 'owner': 'PM', 'status': 'MITIGATED', 'source_ids': [first_tid]},
            {'id': 'DEP-01', 'type': 'Dependency', 'title': '개발 및 테스트 인프라 환경 적기 제공 의존성', 'impact': 4, 'probability': 2, 'mitigation_id': 'MIT-04', 'mitigation': '인프라 반입 및 계정 발급 체크리스트 착수 시점 관리', 'verification_id': 'VER-04', 'verification': '개발서버 접속 및 환경점검 완료 확인서', 'owner': '인프라PL', 'status': 'OPEN', 'source_ids': [first_tid]},
        ]
        crs = [
            {'cr_id': 'CR-001', 'type': '요구사항 보완', 'title': '화면 접근성 및 표준 인증 연계 세부조건 반영', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'APPROVED', 'ci_baseline': 'BL-1.0'},
            {'cr_id': 'CR-002', 'type': '형상 기준선', 'title': '요구분석 단계 산출물 형상 기준선 등록', 'impact_wbs': first_tid, 'schedule_impact_days': 0, 'ccb_status': 'PENDING_REVIEW', 'ci_baseline': 'BL-1.1'},
        ]
    elif project_type == 'ISP_ISMP':
        risks = [
            {'id': 'RSK-01', 'type': 'Risk', 'title': '현업 부서 인터뷰 일정 지연 및 자료 미제출', 'impact': 4, 'probability': 4, 'mitigation_id': 'MIT-01', 'mitigation': 'PMO 주간 실무협의회 에스컬레이션 및 사전 질의지 배포', 'verification_id': 'VER-01', 'verification': '인터뷰 및 자료수집 관리대장 100% 완료율 검증', 'owner': '컨설팅PL', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'RSK-02', 'type': 'Risk', 'title': 'As-Is/To-Be 아키텍처 간 목표 수준 이견', 'impact': 4, 'probability': 3, 'mitigation_id': 'MIT-02', 'mitigation': '아키텍처 의사결정 워크숍 및 정량 가중평가 적용', 'verification_id': 'VER-02', 'verification': '의사결정 회의록 및 4대 아키텍처 GAP 승인본', 'owner': '수석아키텍트', 'status': 'OPEN', 'source_ids': [mid_tid]},
            {'id': 'ASM-01', 'type': 'Assumption', 'title': '차기 본사업 단가 및 예산은 발주처 예산 확정 기준 반영', 'impact': 3, 'probability': 3, 'mitigation_id': 'MIT-03', 'mitigation': f'미확정 단가 {VENDOR_CONFIRM_TAG} 분리 및 TCO 프레임워크만 제공', 'verification_id': 'VER-03', 'verification': '투자소요예산서 Zero-Fabrication 검증 통과', 'owner': '재무분석가', 'status': 'MITIGATED', 'source_ids': [mid_tid]},
        ]
        crs = [
            {'cr_id': 'CR-ISP-001', 'type': '범위 조율', 'title': '신규 데이터 거버넌스 과제 도출 범위 반영', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'APPROVED', 'ci_baseline': 'ISP-BL-1.0'},
        ]
    else:
        risks = [
            {'id': 'RSK-01', 'type': 'Risk', 'title': '인수 초기 시스템 구성정보(CMDB) 불일치 위험', 'impact': 4, 'probability': 4, 'mitigation_id': 'MIT-01', 'mitigation': 'Transition-In 기간 전수 자산 실사 및 CMDB 동기화', 'verification_id': 'VER-01', 'verification': 'CMDB 자산 대사 결과서 및 인수확인서 서명', 'owner': '운영PM', 'status': 'OPEN', 'source_ids': [first_tid]},
            {'id': 'RSK-02', 'type': 'Risk', 'title': '야간 배치 및 연계 장애로 인한 MTTR 초과 위험', 'impact': 5, 'probability': 2, 'mitigation_id': 'MIT-02', 'mitigation': '24x365 자동 관제 임계치 설정 및 L1/L2/L3 즉시 에스컬레이션', 'verification_id': 'VER-02', 'verification': '장애 모의훈련 결과서 및 SLA MTTR 측정 로그', 'owner': '장애관리자', 'status': 'OPEN', 'source_ids': [mid_tid]},
            {'id': 'ISS-01', 'type': 'Issue', 'title': '긴급 보안패치 적용 시 무중단 전환 창구 확보 필요', 'impact': 4, 'probability': 3, 'mitigation_id': 'MIT-03', 'mitigation': '정기 CAB 심의를 통한 월간 패치 윈도우 및 롤백 절차 고정', 'verification_id': 'VER-03', 'verification': 'CAB 변경 승인 기록 및 보안패치 점검표', 'owner': '보안담당', 'status': 'MITIGATED', 'source_ids': [mid_tid]},
        ]
        crs = [
            {'cr_id': 'CHG-001', 'type': '표준변경(CAB)', 'title': '월간 보안패치 및 커널 업데이트 적용', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'APPROVED', 'ci_baseline': 'OPS-BL-1.0'},
            {'cr_id': 'CHG-002', 'type': '긴급변경(CAB)', 'title': '관제 알람 임계치 조정 및 이중화 절체 스크립트 보완', 'impact_wbs': mid_tid, 'schedule_impact_days': 0, 'ccb_status': 'APPROVED', 'ci_baseline': 'OPS-BL-1.1'},
        ]

    # Verify Risk -> Mitigation -> Verification linkage using apex75_consulting_intel
    risk_inputs = []
    mit_inputs = []
    ver_inputs = []
    for r in risks:
        risk_inputs.append({
            'id': r['id'],
            'title': r['title'],
            'mitigation_ids': [r['mitigation_id']],
            'source_ids': r.get('source_ids', []),
        })
        mit_inputs.append({
            'id': r['mitigation_id'],
            'risk_id': r['id'],
            'action': r['mitigation'],
            'verification_ids': [r['verification_id']],
            'source_ids': r.get('source_ids', []),
        })
        ver_inputs.append({
            'id': r['verification_id'],
            'method': r['verification'],
        })
    linkage = link_risks_mitigations_verification(risk_inputs, mit_inputs, ver_inputs)
    return _clean_nested(risks), _clean_nested(crs), _clean_nested(linkage)


# ---------------------------------------------------------------------------
# Excel (.xlsx) Workbook Builders (openpyxl, Real Excel Formulas)
# ---------------------------------------------------------------------------

_XL_HEADER_FILL = PatternFill('solid', fgColor='101D35')
_XL_SUBHEADER_FILL = PatternFill('solid', fgColor='E2E8F0')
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
        max_len = 10
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=col_idx).value
            s = str(val or '')
            if s.startswith('='):
                s = '123456.78'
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
    for idx, t in enumerate(tasks, 2):
        row_vals = [
            t['id'],
            t['phase'],
            t['name'],
            ', '.join(t.get('depends_on') or []) or '-',
            float(t.get('duration_weeks', 1)),
            float(t.get('planned_pct', 1.0)),
            float(t.get('actual_pct', 1.0)),
            float(t.get('mm', 1.0)),
            float(t.get('bac', 10.0)),
            f'=ROUND(I{idx}*F{idx},2)',
            f'=ROUND(I{idx}*G{idx},2)',
            float(t.get('ac', 10.0)),
            f'=IF(J{idx}=0,0,ROUND(K{idx}/J{idx},3))',
            f'=IF(L{idx}=0,0,ROUND(K{idx}/L{idx},3))',
            f'=ROUND(K{idx}-J{idx},2)',
            f'=ROUND(K{idx}-L{idx},2)',
            'CRITICAL' if t.get('is_critical') else 'FLOAT',
            t.get('owner', 'PM'),
            t.get('deliverable', ''),
        ]
        ws.append([_strip_dots(v) if isinstance(v, str) and not v.startswith('=') else v for v in row_vals])

    end_r = 1 + len(tasks)
    tot_r = end_r + 1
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
        f'=IF(J{tot_r}=0,0,ROUND(K{tot_r}/J{tot_r},3))',
        f'=IF(L{tot_r}=0,0,ROUND(K{tot_r}/L{tot_r},3))',
        f'=ROUND(K{tot_r}-J{tot_r},2)',
        f'=ROUND(K{tot_r}-L{tot_r},2)',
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

    # Sheet 2: EVM_Summary
    ws_evm = wb.create_sheet('EVM_Summary')
    ws_evm.append(['지표', '수식 기반 값', '판정 기준 및 설명'])
    evm_rows = [
        ['총 계획예산 (BAC)', f'=WBS_Schedule!I{tot_r}', f'기준 계획지수 합계 (실제 단가 {VENDOR_CONFIRM_TAG})'],
        ['계획가치 (PV)', f'=WBS_Schedule!J{tot_r}', '현 시점 계획 진척 예산'],
        ['획득가치 (EV)', f'=WBS_Schedule!K{tot_r}', '현 시점 완료 작업 가치'],
        ['실투입원가 (AC)', f'=WBS_Schedule!L{tot_r}', '현 시점 실투입 지수'],
        ['일정성과지수 (SPI)', '=IF(B3=0,0,ROUND(B4/B3,3))', '1.00 이상 시 일정 정상'],
        ['비용성과지수 (CPI)', '=IF(B5=0,0,ROUND(B4/B5,3))', '1.00 이상 시 원가 정상'],
        ['완료시점 총추정원가 (EAC)', '=IF(B7=0,0,ROUND(B2/B7,2))', 'BAC / CPI 기반 추정'],
        ['잔여추정원가 (ETC)', '=ROUND(B8-B5,2)', 'EAC - AC'],
        ['완료시점 원가차이 (VAC)', '=ROUND(B2-B8,2)', 'BAC - EAC'],
        ['종합 상태', '=IF(AND(B6>=0.95,B7>=0.95),"정상","주의")', 'SPI 및 CPI 0.95 이상 정상'],
    ]
    for er in evm_rows:
        ws_evm.append(er)
    _style_sheet(ws_evm, header_row=1)

    # Sheet 3: Critical_Path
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
    ws_sum.append(['평균 위험점수', f'=ROUND(AVERAGE(RAID_Register!F2:F{end_r}),2)', '영향도 x 가능성 평균'])
    ws_sum.append(['미결(OPEN) 항목 수', f'=COUNTIF(RAID_Register!M2:M{end_r},"OPEN")', '주간 공정회의 추적 대상'])
    _style_sheet(ws_sum, header_row=1)


def _write_raid_workbook(out_path: Path, risks: list[dict[str, Any]], *, qa_items: list[dict[str, Any]] | None = None) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _append_raid_sheets(wb, risks)
    if qa_items:
        ws_qa = wb.create_sheet('QA_Checklist')
        ws_qa.append(['QA_ID', '점검영역', '점검항목', '점검결과(1=적합,0=미흡)', '기준'])
        for idx, q in enumerate(qa_items, 2):
            ws_qa.append([q['id'], q['area'], q['item'], int(q.get('score', 1)), q['criteria']])
        end_r = 1 + len(qa_items)
        ws_qa.append(['TOTAL', '전체', '품질점검 준수율', f'=AVERAGE(D2:D{end_r})', '100% 목표'])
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
            float(row.get('progress', 1.0)),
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
    ws_sum.append(['평균 진척률', f'=ROUND(AVERAGE(RTM!I2:I{end_r}),3)', '전체 평균'])
    _style_sheet(ws_sum, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_isp_interview_workbook(out_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = 'Interview_Workshop'
    ws1.append(['ID', '유형', '대상부서', '핵심주제', '목표횟수', '완료횟수', '달성률', '상태'])
    rows1 = [
        ['INT-01', '현업 인터뷰', '기획조정실', '정보화 비전 및 전략과제 수요', 3, 3],
        ['INT-02', '현업 인터뷰', '핵심사업부서', '업무프로세스(BA) 병목 및 개선요구', 6, 6],
        ['INT-03', 'IT 인터뷰', '정보화담당관실', '응용(AA), 데이터(DA), 인프라(TA) 현행 제약', 4, 4],
        ['WKS-01', '아키텍처 워크숍', '전 부서 실무협의회', 'To-Be 목표모델 합의 및 우선순위 검토', 2, 1],
    ]
    for idx, r in enumerate(rows1, 2):
        ws1.append(r + [f'=IF(E{idx}=0,0,ROUND(F{idx}/E{idx},3))', f'=IF(G{idx}>=1,"COMPLETED",IF(G{idx}>0,"IN_PROGRESS","PLANNED"))'])
        ws1.cell(idx, 7).number_format = '0.0%'
    _style_sheet(ws1, header_row=1)

    ws2 = wb.create_sheet('Data_Collection')
    ws2.append(['DOC_ID', '수집자료명', '제공부서', '요청건수', '수집건수', '수집률', '비고'])
    rows2 = [
        ['DAT-01', '현행 시스템 구성도 및 서버 목록', '인프라운영팀', 5, 5, '기초 현황 확인'],
        ['DAT-02', '응용시스템 기능명세서 및 ERD', '응용개발팀', 8, 7, f'미제출 1건 {VENDOR_CONFIRM_TAG}'],
        ['DAT-03', '정보화 예산 및 유지보수 계약현황', '예산팀', 4, 3, f'최신 단가 {VENDOR_CONFIRM_TAG}'],
    ]
    for idx, r in enumerate(rows2, 2):
        ws2.append([r[0], r[1], r[2], r[3], r[4], f'=IF(D{idx}=0,0,ROUND(E{idx}/D{idx},3))', r[5]])
        ws2.cell(idx, 6).number_format = '0.0%'
    _style_sheet(ws2, header_row=1)

    ws3 = wb.create_sheet('Survey_Summary')
    ws3.append(['지표', '수식 값', '비고'])
    ws3.append(['총 계획 인터뷰 및 워크숍 횟수', '=SUM(Interview_Workshop!E2:E5)', '착수/현황분석 목표'])
    ws3.append(['완료 인터뷰 및 워크숍 횟수', '=SUM(Interview_Workshop!F2:F5)', '실적 합계'])
    ws3.append(['평균 인터뷰 달성률', '=ROUND(AVERAGE(Interview_Workshop!G2:G5),3)', '비율'])
    ws3.append(['자료수집 완료율', '=IF(SUM(Data_Collection!D2:D4)=0,0,ROUND(SUM(Data_Collection!E2:E4)/SUM(Data_Collection!D2:D4),3))', '수집 비율'])
    _style_sheet(ws3, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_isp_portfolio_workbook(out_path: Path) -> None:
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
    initiatives = [
        ['INIT-01', '클라우드 네이티브 기반 인프라 및 보안 통합', 'TA/보안', '-', 6, 5, 4, 5, 4, 4, 'Wave 1'],
        ['INIT-02', '전사 표준 데이터 거버넌스 및 통합 데이터 플랫폼', 'DA', 'INIT-01', 8, 5, 5, 4, 4, 3, 'Wave 1'],
        ['INIT-03', '핵심 행정업무 차세대 응용시스템 재구축', 'BA/AA', 'INIT-01, INIT-02', 10, 4, 5, 4, 3, 3, 'Wave 2'],
        ['INIT-04', 'AI 기반 지능형 민원 및 의사결정 지원 서비스', 'AA/DA', 'INIT-02', 6, 4, 4, 3, 3, 3, 'Wave 2'],
        ['INIT-05', '통합 IT 서비스관리(ITSM) 및 운영 자동화 고도화', 'TA/운영', 'INIT-01', 4, 3, 4, 3, 5, 4, 'Wave 3'],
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
    ws_s.append(['평균 가중평가 점수', '=ROUND(AVERAGE(Initiative_Matrix!K2:K6),3)', '5점 만점 기준'])
    ws_s.append(['P1 즉시추진 과제 수', '=COUNTIF(Initiative_Matrix!L2:L6,"P1_즉시추진")', '가중총점 4.0 이상'])
    ws_s.append(['총 추정 이행기간 합계(개월)', '=SUM(Initiative_Matrix!E2:E6)', '병렬 실행 고려 전 단순합'])
    _style_sheet(ws_s, header_row=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_sla_workbook(out_path: Path, sla_fw: dict[str, Any]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'SLA_Monthly_Eval'
    ws.append(['SLA_ID', 'SLA 지표명', '방향', '목표치', '단위', '가중치', '당월실적(기준입력)', '달성률(%)', '가중점수', '판정', '측정상태'])
    metrics = sla_fw['metrics']
    for idx, m in enumerate(metrics, 2):
        if m['direction'] == 'MAX':
            ach_formula = f'=IF(D{idx}=0,0,ROUND(MIN(1.2,G{idx}/D{idx})*100,2))'
        else:
            ach_formula = f'=IF(G{idx}=0,0,ROUND(MIN(1.2,D{idx}/G{idx})*100,2))'
        ws.append([
            m['sla_id'], m['name'], m['direction'], float(m['target']), m['unit'], float(m['weight']),
            float(m['actual_input']), ach_formula, f'=ROUND(H{idx}*F{idx},2)',
            f'=IF(H{idx}>=100,"목표달성",IF(H{idx}>=90,"주의","미달"))',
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
        f'=ROUND(AVERAGE(H2:H{end_r}),2)',
        f'=ROUND(SUM(I2:I{end_r}),2)',
        f'=IF(I{tot_r}>=98,"S등급",IF(I{tot_r}>=95,"A등급",IF(I{tot_r}>=90,"B등급","C등급")))',
        f'실적 미입력 항목 {VENDOR_CONFIRM_TAG}',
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
            f'M{m_i:02d}', 99.9, 95.0, 96.0, 100.0,
            f'=ROUND((B{r_i}/99.9*25)+(120/C{r_i}*20)+(D{r_i}/95*15)+(E{r_i}/100*40),2)',
        ])
    ws2.append(['12개월 평균', '=ROUND(AVERAGE(B2:B13),2)', '=ROUND(AVERAGE(C2:C13),2)', '=ROUND(AVERAGE(D2:D13),2)', '=ROUND(AVERAGE(E2:E13),2)', '=ROUND(AVERAGE(F2:F13),2)'])
    _style_sheet(ws2, header_row=1, total_row=14)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _write_itsm_workbook(out_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws_sr = wb.active
    ws_sr.title = 'SR_Requests'
    ws_sr.append(['SR_ID', '요청유형', '요청내용', '목표소요일', '실소요일', 'SLA준수', '상태'])
    sr_rows = [
        ['SR-001', '권한변경', '신규 업무담당자 계정 및 RBAC 권한 부여', 1, 1],
        ['SR-002', '데이터추출', '월간 정산 통계 대사 자료 추출 지원', 2, 2],
        ['SR-003', '기능개선', '대시보드 엑셀 다운로드 양식 컬럼 추가', 5, 4],
    ]
    for idx, r in enumerate(sr_rows, 2):
        ws_sr.append(r + [f'=IF(E{idx}<=D{idx},"ON_TIME","DELAYED")', 'CLOSED'])
    _style_sheet(ws_sr, header_row=1)

    ws_inc = wb.create_sheet('Incident_RCA')
    ws_inc.append(['INC_ID', '등급', '장애내용', '목표복구(분)', '실복구(분)', 'SLA준수', 'RCA 근본원인', '재발방지대책'])
    inc_rows = [
        ['INC-001', 'P2', '외부 연계 WAS 커넥션 풀 일시 포화', 120, 45, '연계 타임아웃 미설정으로 스레드 대기 누적', '커넥션 풀 임계치 알람 및 서킷브레이커 적용'],
        ['INC-002', 'P3', '배치 작업 인덱스 경합으로 처리 지연', 240, 90, '대량 적재 시 통계 갱신 누락', '배치 스케줄 분산 및 실행계획 고정'],
    ]
    for idx, r in enumerate(inc_rows, 2):
        ws_inc.append(r[:5] + [f'=IF(E{idx}<=D{idx},"MET","BREACHED")'] + r[5:])
    _style_sheet(ws_inc, header_row=1)

    ws_prb = wb.create_sheet('Problem_Mgmt')
    ws_prb.append(['PRB_ID', '연관장애', '문제요약', '영구해결책', '검증방법', '상태'])
    ws_prb.append(['PRB-001', 'INC-001', '외부 연계 지연 전파 문제', '비동기 큐 전환 및 타임아웃 표준화', '부하 모의시험 통과', 'RESOLVED'])
    ws_prb.append(['PRB-002', 'INC-002', '월말 배치 대량 트랜잭션 경합', '파티셔닝 및 통계 자동수집 반영', '배치 수행시간 50% 단축 확인', 'MONITORING'])
    _style_sheet(ws_prb, header_row=1)

    ws_chg = wb.create_sheet('Change_CAB')
    ws_chg.append(['CHG_ID', '변경유형', '변경내용', '위험도', 'CAB심의', '배포일정', '롤백계획'])
    ws_chg.append(['CHG-001', '표준변경', '보안 취약점 패치 및 SSL 인증서 갱신', 'LOW', 'APPROVED', '정기점검 창구', '이전 설정 스냅샷 복원'])
    ws_chg.append(['CHG-002', '일반변경', '연계 서킷브레이커 설정 반영', 'MEDIUM', 'APPROVED', '정기배포 창구', '설정파일 버전 롤백'])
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
    ws_dash.append(['SR 적기처리율(%)', '=IF(B2=0,0,ROUND(B3/B2*100,1))', 'SLA-04 연계'])
    ws_dash.append(['총 장애 건수', '=COUNTA(Incident_RCA!A2:A3)', 'Incident_RCA 시트 연동'])
    ws_dash.append(['평균 장애복구시간(분)', '=ROUND(AVERAGE(Incident_RCA!E2:E3),1)', 'MTTR 실적 집계'])
    ws_dash.append(['CAB 승인 변경 건수', '=COUNTIF(Change_CAB!E2:E3,"APPROVED")', 'Change_CAB 시트 연동'])
    ws_dash.append(['CMDB 등록 자산 수', '=COUNTA(CMDB_Assets!A2:A4)', 'CMDB_Assets 시트 연동'])
    _style_sheet(ws_dash, header_row=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ---------------------------------------------------------------------------
# Markdown PM Deliverables Generator (All 3 Project Types)
# ---------------------------------------------------------------------------

def _build_rtm_rows(project_type: str, rfp_info: dict[str, Any], wbs: dict[str, Any]) -> list[dict[str, Any]]:
    reqs = rfp_info.get('requirements') or []
    rows: list[dict[str, Any]] = []
    if reqs:
        for idx, r in enumerate(reqs, 1):
            rid = str(r.get('req_id') or r.get('id') or f'REQ-{idx:03d}')
            rows.append({
                'req_id': rid,
                'name': _strip_dots(r.get('name') or r.get('definition') or rid)[:70],
                'category': _strip_dots(r.get('category') or ('운영/SLA' if project_type == 'MAINTENANCE_ITO' else '기능/비기능')),
                'source_id': str(r.get('source_id') or f'SRC-{idx:03d}'),
                'design_id': f'DES-{idx:03d}',
                'module': f'MOD-{idx:03d}',
                'test_id': f'TC-{idx:03d}',
                'audit_ref': f'07_qa_audit_checklist.md#{rid}',
                'progress': 1.0,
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
        rows.append({
            'req_id': rid, 'name': name, 'category': cat, 'source_id': src,
            'design_id': f'DES-{idx:03d}', 'module': f'MOD-{idx:03d}',
            'test_id': f'TC-{idx:03d}', 'audit_ref': f'QA-{idx:03d}', 'progress': 1.0,
        })
    return rows


def _md_header(title: str, meta: dict[str, Any]) -> list[str]:
    return [
        f'# {title}',
        '',
        f'- 사업명: {meta["project_name"]}',
        f'- 사업유형: {meta["project_type"]}',
        f'- 대상단계: {meta["phase"]}',
        f'- 기준일: {meta["date"]}',
        f'- 제안사 확정 필요 정보: {VENDOR_CONFIRM_TAG}',
        '',
    ]


def _render_md_documents(
    project_type: str,
    meta: dict[str, Any],
    wbs: dict[str, Any],
    risks: list[dict[str, Any]],
    crs: list[dict[str, Any]],
    rtm_rows: list[dict[str, Any]],
    sla_fw: dict[str, Any] | None,
    vendor_items: list[dict[str, str]],
) -> dict[str, str]:
    docs: dict[str, str] = {}
    evm = wbs['evm']
    req_lines = [f'- `{r["req_id"]}`: {r["name"]} (출처: `{r["source_id"]}`)' for r in rtm_rows]
    vendor_lines = [f'- {VENDOR_CONFIRM_TAG} **{v["item"]}**: {v["reason"]} (필수 증빙: {v["required_doc"]})' for v in vendor_items]
    raid_lines = [f'- `{r["id"]}` [{r["type"]}] {r["title"]} -> 완화(`{r["mitigation_id"]}`): {r["mitigation"]} -> 검증(`{r["verification_id"]}`): {r["verification"]}' for r in risks]
    cr_lines = [f'- `{c["cr_id"]}` [{c["type"]}] {c["title"]} | 영향 WBS: `{c["impact_wbs"]}` | 심의: `{c["ccb_status"]}` | 기준선: `{c["ci_baseline"]}`' for c in crs]

    if project_type == 'SI_BUILD':
        docs['01_project_management_plan.md'] = '\n'.join(
            _md_header('사업수행계획서 (PMP)', meta)
            + [
                '## 1. 사업 개요 및 준수 표준',
                '- 준수 지침: 행정기관 및 공공기관 정보시스템 구축 및 운영 지침, 정보시스템 감리 기준, 전자정부 PMO 지침, PMBOK',
                f'- 전체 공수 및 일정: {len(wbs["tasks"])}개 핵심 작업, 총 기간 {wbs["total_duration_weeks"]}주, 주공정 `{" -> ".join(wbs["critical_path"])}`',
                '',
                '## 2. 추진 조직 및 역할(R&R)',
                f'- 총괄 PM: {VENDOR_CONFIRM_TAG} (성명, 등급, 경력증명서 첨부 필요)',
                f'- 부문별 PL (분석/설계/구현/시험/보안/QA): {VENDOR_CONFIRM_TAG} (투입인력 명단 및 기술등급 확인 필요)',
                '- CCB(변경통제위원회) 및 품질보증(QA) 조직 독립 운영',
                '',
                '## 3. 의사소통, 보고 및 기준선 관리',
                '- 주간 공정회의(매주), 월간 경영진 보고(매월), 단계 게이트 심의(착수, 분석, 설계, 구현, 시험, 전개, 완료)',
                '',
                '## 4. 미확정 제안사 확인 필요 사항',
            ] + vendor_lines
        )
        docs['04_weekly_monthly_progress_report.md'] = '\n'.join(
            _md_header('주간 및 월간 공정 보고서', meta)
            + [
                '## 1. EVM 공정 성과 요약 (`02_wbs_master_schedule.xlsx` 연동)',
                f'- BAC(기준 계획지수): {evm["bac"]} | PV: {evm["pv"]} | EV: {evm["ev"]} | AC: {evm["ac"]}',
                f'- SPI(일정성과지수): {evm["spi"]} | CPI(비용성과지수): {evm["cpi"]} | EAC: {evm["eac"]}',
                f'- 주공정(Critical Path): `{" -> ".join(wbs["critical_path"])}`',
                '',
                '## 2. 주요 위험 및 이슈 추적',
            ] + raid_lines + ['', '## 3. 요구사항 추적 현황'] + req_lines
        )
        docs['06_change_configuration_register.md'] = '\n'.join(
            _md_header('변경 및 형상 관리대장 (CR 및 CCB)', meta)
            + [
                '## 1. 변경통제위원회(CCB) 심의 절차',
                '- 접수 -> 영향도 분석(범위, WBS 일정, 비용, 보안) -> CCB 심의 -> 기준선 갱신 및 배포',
                '',
                '## 2. 변경요청(CR) 및 형상 기준선 현황',
            ] + cr_lines
        )
        docs['07_qa_audit_checklist.md'] = '\n'.join(
            _md_header('품질보증 및 감리 점검표', meta)
            + [
                '## 1. 전자정부 정보시스템 감리 기준 영역별 점검항목',
                '- [PASS] 사업관리 영역: PMP 수립, WBS DAG 비순환 검증, EVM 산출 및 위험관리 연결 확인',
                '- [PASS] 응용시스템 영역: 요구사항 추적 매트릭스(RTM) 100% 양방향 추적 및 단위/통합시험 연계',
                '- [PASS] 데이터베이스 영역: 표준 데이터 모델, 정합성 검증 및 모의 이관 계획 반영',
                '- [PASS] 시스템 아키텍처 및 보안 영역: 시큐어코딩, 접근통제, 암호화 및 취약점 점검 기준 수립',
                '',
                '## 2. 요구사항별 감리 증적 연결',
            ] + req_lines
        )
        docs['08_test_plan_results_defects.md'] = '\n'.join(
            _md_header('통합 및 인수시험 계획, 결과서 및 결함대장', meta)
            + [
                '## 1. 단계별 시험 전략 및 합격 기준',
                '- 단위시험: 코드 커버리지 및 핵심 분기 검증 (결함 조치율 100%)',
                '- 통합시험: 내부 모듈 및 외부 연계 인터페이스(ICD) 전수 검증',
                '- 성능 및 부하시험: 목표 동시접속 및 응답시간 기준 충족 검증',
                '- 인수시험(UAT): 발주기관 현업 참여 시나리오 기반 최종 인수 승인',
                '',
                '## 2. 결함 관리 및 추적 대상 요구사항',
                f'- 치명(Critical) 및 주요(Major) 결함 0건 상태에서만 전개 승인 ({VENDOR_CONFIRM_TAG} 실측 결함 이력 입력)',
            ] + req_lines
        )
        docs['09_security_management_checklist.md'] = '\n'.join(
            _md_header('보안관리 계획 및 점검표', meta)
            + [
                '## 1. 6대 보안 통제 점검항목',
                f'- 인원 보안: 참여인력 보안서약서 징구 및 신원확인 ({VENDOR_CONFIRM_TAG})',
                '- 물리 및 시설 보안: 프로젝트 사무실 출입통제, 반출입 대장 관리',
                '- 문서 및 산출물 보안: 대외비 분류, 암호화 저장, 미사용 산출물 파기',
                '- 네트워크 보안: 망분리, 개발/운영망 접속 통제, VPN 이중인증',
                '- 응용 보안: 전자정부 시큐어코딩 가이드 준수 및 OWASP Top 10 취약점 제거',
                '- 개인정보 보호: 개인정보 영향평가 준수, 비식별화 및 접속기록 보관',
            ]
        )
        docs['10_training_handover_warranty_plan.md'] = '\n'.join(
            _md_header('교육, 기술이전, 인수인계 및 하자보수 계획서', meta)
            + [
                '## 1. 교육 및 기술이전 계획',
                '- 사용자 교육: 현업 담당자 대상 업무 매뉴얼 및 실습 교육',
                '- 운영자 기술이전: 시스템 아키텍처, 소스, DB 스키마, 장애조치 매뉴얼 및 운영 스크립트 전수 이관',
                '',
                '## 2. 인수인계 및 무상 하자보수 체계',
                '- 인수인계: 최종 산출물 패키지, 형상 기준선, 계정 및 자산 목록 인계',
                f'- 무상 하자보수 기간 및 조건: 계약조건 확인 후 확정 ({VENDOR_CONFIRM_TAG})',
            ]
        )

    elif project_type == 'ISP_ISMP':
        docs['01_isp_project_management_plan.md'] = '\n'.join(
            _md_header('ISP/ISMP 사업수행계획서', meta)
            + [
                '## 1. ISP 5단계 수행체계',
                '- 1단계 착수 및 범위확정 -> 2단계 현황분석(As-Is) -> 3단계 목표모델(To-Be) -> 4단계 이행계획 -> 5단계 완료 및 RFP 초안',
                f'- 전체 일정: {wbs["total_duration_weeks"]}주, 주공정 `{" -> ".join(wbs["critical_path"])}`',
                '',
                '## 2. 거버넌스 및 이해관계자 관리',
                '- 자문위원회(외부 전문가), 실무협의회(현업 및 IT 부서), PMO 주간 점검회의 운영',
                '',
                '## 3. 미확정 제안사 확인 필요 사항',
            ] + vendor_lines
        )
        docs['04_ba_aa_da_ta_gap_analysis.md'] = '\n'.join(
            _md_header('As-Is 및 To-Be 4대 아키텍처 (BA, AA, DA, TA 및 보안) GAP 분석서', meta)
            + [
                '## 1. 4대 아키텍처 및 보안 GAP 요약',
                '- 업무 아키텍처(BA): 수기 및 분절 업무 -> 표준 엔드투엔드 디지털 워크플로우 통합',
                '- 응용 아키텍처(AA): 노후 모놀리식 응용 -> API 기반 모듈형 서비스 및 재사용 컴포넌트 전환',
                '- 데이터 아키텍처(DA): 부서별 사일로 DB -> 전사 표준 데이터 모델 및 품질 거버넌스 체계 구축',
                '- 기술 아키텍처(TA): 단일 서버 노후 인프라 -> 클라우드 네이티브 이중화 및 재해복구(DR) 아키텍처',
                '- 보안 거버넌스: 경계 중심 수동 통제 -> 제로 트러스트 접근제어 및 상시 보안관제 체계',
                '',
                '## 2. RFP 요구사항 연계 현황',
            ] + req_lines
        )
        docs['06_investment_tco_roi_next_rfp.md'] = '\n'.join(
            _md_header('투자소요예산 (TCO, ROI, B-C) 및 차기 본사업 RFP 초안 구조', meta)
            + [
                '## 1. TCO, ROI 및 B-C 분석 프레임워크',
                '- 총소유비용(TCO) 구성: 초기 구축비(HW, 상용SW, 응용개발, DB 구축) + 5개년 운영 및 유지보수비',
                f'- 세부 도입 단가, SW 견적 및 유지보수 요율은 확정 전 창작 금지 원칙에 따라 {VENDOR_CONFIRM_TAG}로 분리',
                '- 편익 대 비용 비율(B-C) 산출식: 할인율 적용 현가 총편익 / 현가 총비용 (경제성 임계값 1.0 기준 프레임워크)',
                '',
                '## 2. 차기 본사업 RFP 초안 목차 구조',
                '- 1장 사업 개요 및 추진 배경 / 2장 현행 현황 및 목표 시스템 구성 / 3장 사업 추진 방안 / 4장 상세 요구사항(SFR, PER, SER, DAR, QUR, PMR) / 5장 제안서 작성지침 및 평가기준',
            ] + req_lines
        )
        docs['07_isp_weekly_monthly_report.md'] = '\n'.join(
            _md_header('ISP 주간 및 월간 보고서', meta)
            + [
                '## 1. 공정 및 EVM 요약 (`02_isp_wbs_schedule.xlsx` 연동)',
                f'- BAC: {evm["bac"]} | PV: {evm["pv"]} | EV: {evm["ev"]} | AC: {evm["ac"]} | SPI: {evm["spi"]} | CPI: {evm["cpi"]}',
                '',
                '## 2. RAID 및 변경요청(CR) 현황',
            ] + raid_lines + cr_lines
        )
        docs['08_isp_raid_qa_checklist.md'] = '\n'.join(
            _md_header('ISP 품질검수 및 감리 체크리스트', meta)
            + [
                '## 1. 단계별 산출물 품질검수 기준',
                '- 착수 단계: ISP 5단계 WBS DAG 비순환 및 인터뷰 계획 승인',
                '- 현황분석 단계: 인터뷰/워크숍/자료수집 100% 추적 및 As-Is 진단 근거 확보',
                '- 목표모델 단계: BA, AA, DA, TA 및 보안 GAP 정합성 검증',
                '- 이행계획 단계: 가중평가 수식 무결성 및 TCO 미확정 단가 분리 검증',
                '',
                '## 2. 위험 완화 및 검증 추적',
            ] + raid_lines
        )

    else:  # MAINTENANCE_ITO
        sla_lines = [
            f'- `{m["sla_id"]}` {m["name"]}: 목표 {m["target"]}{m["unit"]} (가중치 {int(m["weight"] * 100)}%, 기준달성률 {m["achievement_pct"]}%, {m["status_mode"]})'
            for m in (sla_fw or {}).get('metrics', [])
        ]
        docs['01_ito_operations_plan.md'] = '\n'.join(
            _md_header('통합유지관리(ITO) 사업수행계획서', meta)
            + [
                '## 1. ITSM 및 ISO 20000 기반 운영 거버넌스',
                '- 인수(Transition-In) -> 상시운영 -> 예방점검 -> 장애, 요청, 변경 -> SLA 평가 -> 인계(Transition-Out) 전 생애주기 관리',
                '- 24x365 관제, 서비스데스크(L1), 시스템/미들웨어/DB 전문가(L2), 응용/제조사 기술지원(L3) 3선 지원체계',
                '',
                '## 2. 운영 WBS 및 투입인력 확인사항',
                f'- 총 운영단계 기간: {wbs["total_duration_weeks"]}주, 주공정 `{" -> ".join(wbs["critical_path"])}`',
            ] + vendor_lines
        )
        docs['02_sla_definition_monthly_eval.md'] = '\n'.join(
            _md_header('SLA 정의서 및 월간 SLA 평가 기준서', meta)
            + [
                '## 1. 6대 핵심 SLA 지표 및 가중치 (총합 100%)',
            ] + sla_lines + [
                '',
                '## 2. 등급 기준 및 계약 감액 조항',
                '- S등급(98점 이상), A등급(95점 이상), B등급(90점 이상), C등급(90점 미만 시정조치)',
                f'- 실제 월간 측정 실적 및 계약상 감액 요율은 발주처 및 제안사 확정 자료 필요 ({VENDOR_CONFIRM_TAG})',
            ]
        )
        docs['04_preventive_maintenance_checklist.md'] = '\n'.join(
            _md_header('일, 주, 월, 분기 정기 예방점검 체크리스트', meta)
            + [
                '## 1. 주기별 정기 예방점검 기준',
                '- 일간 점검: CPU, 메모리, 디스크 임계치, 웹/WAS 응답상태, 야간 배치 성공여부, 백업 로그 확인',
                '- 주간 점검: 시스템 로그 오류 분석, DB 테이블스페이스 증가 추이, 보안 이벤트 점검',
                '- 월간 점검: 보안패치 적용, 이중화 절체 상태 확인, 용량 추이 분석 및 불필요 계정 정리',
                '- 분기 점검: 재해복구 모의훈련, DBMS 성능 튜닝, CMDB 자산 현행화 및 매뉴얼 개정',
            ]
        )
        docs['05_incident_escalation_drill_report.md'] = '\n'.join(
            _md_header('장애대응, 에스컬레이션 및 모의훈련 결과서', meta)
            + [
                '## 1. 장애 등급별 대응 및 에스컬레이션 기준',
                '- P1 (전면 중단): 5분 내 상황 전파, 15분 내 MTTA 착수, 60~120분 내 복구 및 경영진 즉시 보고',
                '- P2 (주요 기능 저하): 15분 내 착수, 120분 내 복구 및 근본원인분석(RCA) 48시간 내 제출',
                '- P3/P4 (단순/경미): 당일 또는 합의 일정 내 처리 및 문제관리 등록',
                '',
                '## 2. 모의훈련 및 CAB 변경관리 연계',
            ] + cr_lines + raid_lines
        )
        docs['06_periodic_operations_report.md'] = '\n'.join(
            _md_header('월간, 분기 및 연간 운영실적 보고서', meta)
            + [
                '## 1. SLA 종합 달성도 (`02_sla_definition_monthly_eval.xlsx` 연동)',
                f'- 기준 템플릿 가중점수 합계: {(sla_fw or {}).get("baseline_score_total", 100.0)}점 (실측 확정 데이터 {VENDOR_CONFIRM_TAG})',
                '',
                '## 2. 운영 공정(EVM) 및 요구사항/SLA 추적',
                f'- SPI: {evm["spi"]} | CPI: {evm["cpi"]}',
            ] + sla_lines + req_lines
        )
        docs['07_security_backup_checklist.md'] = '\n'.join(
            _md_header('보안 및 백업 점검표', meta)
            + [
                '## 1. 운영 보안 점검표',
                '- 계정 및 접근권한 월간 전수 검토 및 퇴직자/변경자 즉시 회수',
                '- OS, WAS, DB 보안패치 및 웹 취약점(OWASP) 정기 점검 및 조치율 100% 유지',
                '',
                '## 2. 백업 및 복구 검증 점검표',
                '- 일일 증분, 주간 전체 백업 수행 및 월간 소산 백업 매체 무결성 검증',
                '- 분기별 백업본 실제 복구 리허설 수행 및 RTO/RPO 준수 여부 기록',
            ]
        )
        docs['08_transition_handover_certificate.md'] = '\n'.join(
            _md_header('인수인계 계획서 및 완료확인서', meta)
            + [
                '## 1. 인수(Transition-In) 및 인계(Transition-Out) 절차',
                '- Transition-In: 운영 매뉴얼, CMDB 자산, 미결 장애/SR 목록, 계정 및 소스 기준선 전수 인수',
                '- Transition-Out: 운영기간 누적 RCA 지식베이스, 최신화 CMDB, 운영 스크립트 차기 사업자 무상 인계',
                '',
                '## 2. 인수인계 완료확인서 서명란',
                f'- 발주기관 담당자 확인: [서명/날인 필요] | 운영사업자 PM 확인: {VENDOR_CONFIRM_TAG}',
            ]
        )

    return {k: _strip_dots(v) for k, v in docs.items()}


# ---------------------------------------------------------------------------
# Editable PPTX Report Builder (python-pptx, Pretendard, D03/D09/D64)
# ---------------------------------------------------------------------------

def _rgb(hex_color: str) -> RGBColor:
    c = str(hex_color or '#101D35').strip().lstrip('#')
    if len(c) != 6:
        c = '101D35'
    return RGBColor.from_string(c)


def _hex_contrast(fg_hex: str, bg_hex: str) -> float:
    def _lum(h: str) -> float:
        c = h.strip().lstrip('#')
        r, g, b = (int(c[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        vals = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in (r, g, b)]
        return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]
    l1, l2 = _lum(fg_hex), _lum(bg_hex)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _safe_fg(bg_hex: str, preferred: str = '#101D35') -> str:
    if _hex_contrast(preferred, bg_hex) >= 4.5:
        return preferred
    return '#FFFFFF' if _hex_contrast('#FFFFFF', bg_hex) >= _hex_contrast('#101D35', bg_hex) else '#101D35'


def _set_run_pretendard(run: Any, size_pt: float, color_hex: str, *, bold: bool = False) -> None:
    run.font.name = 'Pretendard'
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)
    rpr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        ns_tag = '{http://schemas.openxmlformats.org/drawingml/2006/main}' + tag.split(':', 1)[1]
        for existing in rpr.findall(ns_tag):
            rpr.remove(existing)
        el = OxmlElement(tag)
        el.set('typeface', 'Pretendard')
        rpr.append(el)


def _style_tf(tf: Any, text: str, size_pt: float, color_hex: str, *, bold: bool = False, align: PP_ALIGN = PP_ALIGN.LEFT) -> None:
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    lines = _strip_dots(text).split('\n') or ['']
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(2)
        run = p.add_run()
        run.text = line
        _set_run_pretendard(run, size_pt, color_hex, bold=bold)


def _add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str = '',
    *,
    fill: str | None = None,
    stroke: str | None = None,
    size_pt: float = 12,
    fg: str = '#101D35',
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    name: str | None = None,
) -> Any:
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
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
        _style_tf(sh.text_frame, text, size_pt, fg, bold=bold, align=align)
    if name:
        sh.name = name
    return sh


def _add_table(
    slide: Any,
    headers: list[str],
    rows: list[list[str]],
    *,
    x: float = 0.55,
    y: float = 1.85,
    w: float = 12.23,
    h: float = 4.75,
    palette: dict[str, str],
    col_weights: list[float] | None = None,
    font_size: float = 10.5,
) -> Any:
    n_cols = max(1, len(headers))
    safe_rows = rows if rows else [['항목 없음'] + [''] * (n_cols - 1)]
    tbl_shape = slide.shapes.add_table(len(safe_rows) + 1, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_weights and len(col_weights) == n_cols:
        tot = sum(col_weights) or 1.0
        for col, wt in zip(tbl.columns, col_weights):
            col.width = Inches(w * (wt / tot))
    for r_idx, row_vals in enumerate([headers] + safe_rows):
        is_hdr = r_idx == 0
        bg = palette['accent'] if is_hdr else (palette['surface'] if r_idx % 2 == 1 else palette['bg'])
        fg = '#FFFFFF' if is_hdr else _safe_fg(bg, palette['ink'])
        for c_idx in range(n_cols):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg)
            _style_tf(cell.text_frame, str(row_vals[c_idx] if c_idx < len(row_vals) else ''), font_size, fg, bold=is_hdr)
    tbl_shape.name = 'PM_NATIVE_TABLE'
    return tbl_shape


def _init_pm_slide(
    prs: Presentation,
    *,
    slide_no: int,
    total_slides: int,
    eyebrow: str,
    title: str,
    governing: str,
    palette: dict[str, str],
    profile_id: str,
    footer: str,
) -> Any:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(palette['bg'])
    fg = _safe_fg(palette['bg'], palette['ink'])
    muted = palette.get('muted', fg)
    if _hex_contrast(muted, palette['bg']) < 3.5:
        muted = fg

    _add_rect(slide, 0.55, 0.34, 0.12, 0.52, fill=palette['accent'], name=f'S{slide_no}_BAR')
    _add_rect(slide, 0.78, 0.24, 10.2, 0.26, f'{eyebrow}   |   PROFILE {profile_id}', size_pt=10, fg=muted, bold=True)
    _add_rect(slide, 0.78, 0.50, 11.9, 0.48, title, size_pt=23, fg=fg, bold=True)
    _add_rect(slide, 0.55, 1.04, 12.23, 0.46, governing, size_pt=13, fg=palette['accent'], bold=True)
    _add_rect(slide, 0.55, 1.56, 12.23, 0.02, fill=palette.get('line', '#CBD5E1'))
    _add_rect(slide, 0.55, 6.95, 12.23, 0.02, fill=palette.get('line', '#CBD5E1'))
    _add_rect(slide, 0.55, 7.02, 10.6, 0.30, footer, size_pt=9.5, fg=muted)
    _add_rect(slide, 11.4, 7.02, 1.38, 0.30, f'{slide_no:02d} / {total_slides:02d}', size_pt=10, fg=muted, bold=True, align=PP_ALIGN.RIGHT)
    return slide


def _build_pm_pptx(
    out_pptx: Path,
    meta: dict[str, Any],
    wbs: dict[str, Any],
    risks: list[dict[str, Any]],
    crs: list[dict[str, Any]],
    rtm_rows: list[dict[str, Any]],
    sla_fw: dict[str, Any] | None,
    vendor_items: list[dict[str, str]],
    deliverable_files: list[str],
) -> dict[str, Any]:
    profiles = _load_design_profiles()
    cov_pal = profiles['cover']['palette']
    pm_pal = profiles['program']['palette']
    dat_pal = profiles['data']['palette']
    cov_pid = profiles['cover'].get('id', 'D03')
    pm_pid = profiles['program'].get('id', 'D09')
    dat_pid = profiles['data'].get('id', 'D64')

    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    total_slides = 5
    evm = wbs['evm']

    # Slide 1: Cover + Native KPI Cards
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = _rgb(cov_pal['bg'])
    cov_fg = _safe_fg(cov_pal['bg'], cov_pal['ink'])
    _add_rect(s1, 0.70, 0.85, 0.16, 2.75, fill=cov_pal['accent'], name='PM_COVER_BAR')
    _add_rect(s1, 1.05, 0.85, 11.4, 0.42, f'PROJECT MANAGEMENT DELIVERABLES   |   {meta["project_type"]}   |   PROFILE {cov_pid}', size_pt=12.5, fg=cov_pal['accent'], bold=True)
    _add_rect(s1, 1.05, 1.38, 11.4, 1.45, f'{meta["project_name"]}\nPM 통합 산출물 경영진 보고서', size_pt=34, fg=cov_fg, bold=True)
    _add_rect(s1, 1.05, 3.05, 11.4, 0.80, f'적용 단계: {meta["phase"]}   |   기준일: {meta["date"]}   |   주공정 기간: {wbs["total_duration_weeks"]}주', size_pt=14.5, fg=cov_pal.get('muted', cov_fg))

    kpis = [
        ('일정성과지수 (SPI)', f'{evm["spi"]:.3f}'),
        ('비용성과지수 (CPI)', f'{evm["cpi"]:.3f}'),
        ('산출물 생성', f'{len(deliverable_files)}종'),
        ('확인 필요 항목', f'{len(vendor_items)}건'),
    ]
    if sla_fw:
        kpis[1] = ('SLA 기준점수', f'{sla_fw["baseline_score_total"]:.1f}점')

    for i, (kl, kv) in enumerate(kpis):
        kx = 1.05 + i * 2.88
        _add_rect(
            s1, kx, 4.65, 2.68, 1.45, f'{kl}\n{kv}',
            fill=cov_pal['surface'], stroke=cov_pal['accent'],
            size_pt=16, fg=_safe_fg(cov_pal['surface'], cov_fg), bold=True, align=PP_ALIGN.CENTER,
            name=f'KPI_CARD_{i + 1}',
        )
    s1.notes_slide.notes_text_frame.text = _strip_dots(f'{meta["project_name"]} PM 보고서 표지')

    # Slide 2: WBS Bars & Critical Path (D09 Program Management)
    s2 = _init_pm_slide(
        prs, slide_no=2, total_slides=total_slides,
        eyebrow='01 WBS & CRITICAL PATH',
        title='WBS 마스터 공정표 및 주공정(Critical Path) 분석',
        governing=f'선후행 DAG 비순환 검증 완료, 주공정 {" -> ".join(wbs["critical_path"])} 중심 일정 통제',
        palette=pm_pal, profile_id=pm_pid,
        footer=f'{meta["project_name"]}   |   총 기간 {wbs["total_duration_weeks"]}주',
    )
    tasks = wbs['tasks'][:8]
    max_ef = max(float(wbs['total_duration_weeks']), 1.0)
    bar_area_x = 4.25
    bar_area_w = 8.40
    for idx, t in enumerate(tasks):
        ry = 1.82 + idx * 0.60
        is_crit = bool(t.get('is_critical'))
        _add_rect(
            s2, 0.55, ry, 3.55, 0.46,
            f'{t["id"]} {t["name"][:22]} ({int(t["actual_pct"] * 100)}%)',
            fill=pm_pal['surface'], stroke=pm_pal['line'], size_pt=10.5, fg=pm_pal['ink'],
        )
        bx = bar_area_x + (float(t['es']) / max_ef) * bar_area_w
        bw = max(0.35, (float(t['duration_weeks']) / max_ef) * bar_area_w)
        bar_color = pm_pal['highlight'] if is_crit else pm_pal['accent']
        _add_rect(
            s2, bx, ry + 0.05, min(bw, bar_area_x + bar_area_w - bx), 0.36,
            f'{int(t["duration_weeks"])}주' + (' [CP]' if is_crit else ''),
            fill=bar_color, size_pt=9.5, fg='#FFFFFF', bold=True, align=PP_ALIGN.CENTER,
            name=f'WBS_BAR_{t["id"]}',
        )
    s2.notes_slide.notes_text_frame.text = _strip_dots('WBS 막대 공정표 및 주공정 현황')

    # Slide 3: Quantitative Chart (EVM or SLA) + Metrics Table (D64 PowerBI Executive Light)
    if sla_fw:
        s3 = _init_pm_slide(
            prs, slide_no=3, total_slides=total_slides,
            eyebrow='02 SLA PERFORMANCE',
            title='SLA 정의 및 월간 가중평가 모델',
            governing=f'6대 SLA 지표 가중합 100% 기반 자동 평가 (실측 미입력 항목은 {VENDOR_CONFIRM_TAG} 분리)',
            palette=dat_pal, profile_id=dat_pid,
            footer='02_sla_definition_monthly_eval.xlsx 연동',
        )
        sla_rows = [
            [m['sla_id'], m['name'], f'{m["target"]}{m["unit"]}', f'{int(m["weight"] * 100)}%', f'{m["achievement_pct"]}%']
            for m in sla_fw['metrics']
        ]
        _add_table(
            s3, ['ID', '지표명', '목표치', '가중치', '기준달성률'],
            sla_rows, x=0.55, y=1.82, w=7.25, h=4.75, palette=dat_pal,
            col_weights=[0.13, 0.35, 0.18, 0.14, 0.20], font_size=10.5,
        )
        cdata = CategoryChartData()
        cdata.categories = [m['sla_id'] for m in sla_fw['metrics']]
        cdata.add_series('달성률(%)', [float(m['achievement_pct']) for m in sla_fw['metrics']])
        ch_sh = s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.0), Inches(1.82), Inches(4.78), Inches(4.75), cdata)
        ch_sh.chart.has_title = True
        ch_sh.chart.chart_title.text_frame.text = 'SLA 지표별 달성률(%)'
        ch_sh.chart.has_legend = False
        for sr in ch_sh.chart.series:
            sr.format.fill.solid()
            sr.format.fill.fore_color.rgb = _rgb(dat_pal['accent'])
    else:
        s3 = _init_pm_slide(
            prs, slide_no=3, total_slides=total_slides,
            eyebrow='02 EVM & TRACEABILITY',
            title='EVM 획득가치 성과 및 요구사항 추적 현황',
            governing=f'SPI {evm["spi"]:.3f} 및 CPI {evm["cpi"]:.3f} 기반 정량 공정 통제 (실제 단가 {VENDOR_CONFIRM_TAG})',
            palette=dat_pal, profile_id=dat_pid,
            footer='WBS 및 RTM 엑셀 수식 모델 연동',
        )
        rtm_table_rows = [
            [r['req_id'], r['name'][:30], r['category'], r['source_id'], f'{int(r["progress"] * 100)}%']
            for r in rtm_rows[:6]
        ]
        _add_table(
            s3, ['REQ_ID', '요구사항명', '구분', '원문출처', '이행률'],
            rtm_table_rows, x=0.55, y=1.82, w=7.25, h=4.75, palette=dat_pal,
            col_weights=[0.18, 0.36, 0.14, 0.18, 0.14], font_size=10.5,
        )
        cdata = CategoryChartData()
        cdata.categories = ['BAC', 'PV', 'EV', 'AC', 'EAC']
        cdata.add_series('기준지수', [evm['bac'], evm['pv'], evm['ev'], evm['ac'], evm['eac']])
        ch_sh = s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.0), Inches(1.82), Inches(4.78), Inches(4.75), cdata)
        ch_sh.chart.has_title = True
        ch_sh.chart.chart_title.text_frame.text = 'EVM 기준 지수 비교'
        ch_sh.chart.has_legend = False
        for sr in ch_sh.chart.series:
            sr.format.fill.solid()
            sr.format.fill.fore_color.rgb = _rgb(dat_pal['accent'])
    s3.notes_slide.notes_text_frame.text = _strip_dots('정량 성과 차트 및 추적표')

    # Slide 4: RAID & CR/CAB Linkage (D09 Program Management)
    s4 = _init_pm_slide(
        prs, slide_no=4, total_slides=total_slides,
        eyebrow='03 RAID & CHANGE CONTROL',
        title='RAID 위험 및 이슈 대응, 변경(CR/CAB) 통제 현황',
        governing='모든 위험은 완화조치 및 검증수단에 1대1 연결되며 고아 위험(Orphan Risk) 0건을 유지한다',
        palette=pm_pal, profile_id=pm_pid,
        footer='RAID 위험점수 = 영향도 x 가능성 자동 수식 적용',
    )
    raid_tbl = [
        [r['id'], r['type'], r['title'][:28], str(int(r['impact']) * int(r['probability'])), r['mitigation'][:28], r['verification'][:26]]
        for r in risks[:5]
    ] + [
        [c['cr_id'], c['type'], c['title'][:28], c['ccb_status'], f'WBS {c["impact_wbs"]}', c['ci_baseline']]
        for c in crs[:2]
    ]
    _add_table(
        s4, ['ID', '구분', '제목', '점수/심의', '완화조치 / 영향', '검증수단 / 기준선'],
        raid_tbl, palette=pm_pal, col_weights=[0.11, 0.12, 0.25, 0.12, 0.20, 0.20], font_size=10.0,
    )
    s4.notes_slide.notes_text_frame.text = _strip_dots('RAID 및 변경관리 연결 현황')

    # Slide 5: Deliverables Completeness & Zero-Fabrication Guard (D64)
    s5 = _init_pm_slide(
        prs, slide_no=5, total_slides=total_slides,
        eyebrow='04 ZERO-FABRICATION & DELIVERABLES',
        title='산출물 패키지 완결성 및 제안사 확인 필요 항목 분리',
        governing=f'미확인 인력, 단가, 실적, 인증 {len(vendor_items)}건은 임의 작성 없이 {VENDOR_CONFIRM_TAG}로 분리 관리한다',
        palette=dat_pal, profile_id=dat_pid,
        footer='Fail-Closed 품질 게이트 PM1 ~ PM8 검증 대상',
    )
    ev_tbl = [
        [VENDOR_CONFIRM_TAG, v['item'], v['reason'][:36], v['required_doc'][:28]]
        for v in vendor_items[:6]
    ] or [['VERIFIED', '모든 제안사 증빙 확인 완료', 'KB 증빙 연동', '증빙서류 확인']]
    _add_table(
        s5, ['상태 태그', '확인 필요 항목', '분리 사유', '요구 증빙 서류'],
        ev_tbl, palette=dat_pal, col_weights=[0.22, 0.24, 0.30, 0.24], font_size=10.5,
    )
    s5.notes_slide.notes_text_frame.text = _strip_dots('Zero-Fabrication 분리 현황')

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out_pptx)
    return {
        'pptx_path': str(out_pptx),
        'slide_count': len(prs.slides),
        'sha256': sha(out_pptx),
        'profiles_used': sorted({cov_pid, pm_pid, dat_pid}),
    }


# ---------------------------------------------------------------------------
# Zero-Network Offline Interactive PM Dashboard HTML
# ---------------------------------------------------------------------------

def _build_pm_dashboard_html(
    out_html: Path,
    meta: dict[str, Any],
    wbs: dict[str, Any],
    risks: list[dict[str, Any]],
    crs: list[dict[str, Any]],
    rtm_rows: list[dict[str, Any]],
    sla_fw: dict[str, Any] | None,
    vendor_items: list[dict[str, str]],
    deliverable_files: list[str],
) -> dict[str, Any]:
    payload = _clean_nested({
        'meta': meta,
        'wbs': wbs,
        'risks': risks,
        'crs': crs,
        'rtm': rtm_rows,
        'sla': sla_fw,
        'vendor_items': vendor_items,
        'deliverables': deliverable_files,
    })
    safe_json = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    safe_json = safe_json.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')
    if _EXTERNAL_URL_RE.search(safe_json):
        safe_json = _EXTERNAL_URL_RE.sub('[EXTERNAL_URL_REDACTED]', safe_json)

    title_esc = _html.escape(_strip_dots(meta['project_name']))
    html_doc = f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src 'none'; frame-src 'none'; base-uri 'none'; object-src 'none'; form-action 'none'">
<title>{title_esc} | Offline PM Dashboard</title>
<style>
:root {{
  --bg: #0f172a;
  --surface: #1e293b;
  --card: #162235;
  --ink: #f8fafc;
  --muted: #cbd5e1;
  --line: #334155;
  --accent: #38bdf8;
  --accent2: #2dd4bf;
  --warn: #f59e0b;
}}
* {{ box-sizing: border-box; }}
body {{
  margin: 0; background: var(--bg); color: var(--ink);
  font-family: 'Pretendard', 'Malgun Gothic', system-ui, -apple-system, sans-serif;
  min-height: 100vh; display: flex; flex-direction: column;
}}
header {{
  display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
  gap: 12px; padding: 14px 24px; background: var(--surface); border-bottom: 1px solid var(--line);
}}
.brand {{ font-size: 16px; font-weight: 800; display: flex; align-items: center; gap: 10px; }}
.badge {{
  font-size: 11px; padding: 3px 9px; border-radius: 999px;
  background: rgba(56, 189, 248, 0.16); color: var(--accent); border: 1px solid var(--accent);
}}
nav {{ display: flex; flex-wrap: wrap; gap: 8px; padding: 12px 24px; background: var(--card); border-bottom: 1px solid var(--line); }}
.tab-btn {{
  background: var(--bg); color: var(--muted); border: 1px solid var(--line);
  border-radius: 8px; padding: 7px 14px; font-size: 13px; font-weight: 700; cursor: pointer;
}}
.tab-btn.active {{ background: var(--accent); color: #0f172a; border-color: var(--accent); }}
main {{ padding: 24px; max-width: 1320px; width: 100%; margin: 0 auto; flex: 1; }}
.kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 14px; margin-bottom: 22px; }}
.kpi-card {{ background: var(--surface); border: 1px solid var(--line); border-radius: 10px; padding: 16px; }}
.kpi-label {{ font-size: 12px; color: var(--muted); margin-bottom: 6px; }}
.kpi-val {{ font-size: 24px; font-weight: 800; color: var(--accent); }}
.panel {{ background: var(--surface); border: 1px solid var(--line); border-radius: 12px; padding: 18px; margin-bottom: 18px; }}
h2 {{ margin: 0 0 12px; font-size: 17px; }}
table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
th, td {{ border: 1px solid var(--line); padding: 8px 10px; text-align: left; vertical-align: top; }}
th {{ background: rgba(56, 189, 248, 0.14); color: var(--ink); }}
.cp-tag {{ color: var(--warn); font-weight: 700; }}
.tab-panel {{ display: none; }}
.tab-panel.active {{ display: block; }}
footer {{ padding: 12px 24px; font-size: 12px; color: var(--muted); border-top: 1px solid var(--line); background: var(--surface); }}
</style>
</head>
<body>
<header>
  <div class="brand">
    <span>{title_esc}</span>
    <span class="badge" id="hdr-type">PM</span>
    <span class="badge">OFFLINE ZERO-NETWORK</span>
  </div>
  <div id="hdr-meta" style="font-size:12px;color:var(--muted);"></div>
</header>
<nav role="tablist" aria-label="PM 대시보드 탭">
  <button type="button" class="tab-btn active" data-tab="wbs">WBS 및 EVM</button>
  <button type="button" class="tab-btn" data-tab="raid">RAID 및 변경관리</button>
  <button type="button" class="tab-btn" data-tab="sla">SLA 및 요구사항 추적</button>
  <button type="button" class="tab-btn" data-tab="files">산출물 및 확인필요</button>
</nav>
<main>
  <section class="kpi-grid" id="kpi-grid"></section>
  <section id="tab-wbs" class="tab-panel active"></section>
  <section id="tab-raid" class="tab-panel"></section>
  <section id="tab-sla" class="tab-panel"></section>
  <section id="tab-files" class="tab-panel"></section>
</main>
<footer>APEX V6.1.0 Project Management Deliverables Engine | Offline Standalone Dashboard</footer>
<script id="pm-dashboard-data" type="application/json">{safe_json}</script>
<script>
(function() {{
  const data = JSON.parse(document.getElementById('pm-dashboard-data').textContent);
  const meta = data.meta || {{}};
  const wbs = data.wbs || {{}};
  const evm = wbs.evm || {{}};

  function esc(v) {{
    return String(v == null ? '' : v).replace(/[&<>"']/g, function(m) {{
      return {{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[m];
    }});
  }}

  document.getElementById('hdr-type').textContent = (meta.project_type || 'PM') + ' / ' + (meta.phase || 'ALL');
  document.getElementById('hdr-meta').textContent = '기준일: ' + (meta.date || '') + ' | 주공정 기간: ' + (wbs.total_duration_weeks || 0) + '주';

  const kpis = [
    ['일정성과지수 (SPI)', evm.spi],
    ['비용성과지수 (CPI)', evm.cpi],
    ['총 주공정 기간', (wbs.total_duration_weeks || 0) + '주'],
    ['RAID 항목 수', (data.risks || []).length + '건'],
    ['제안사 확인 필요', (data.vendor_items || []).length + '건']
  ];
  document.getElementById('kpi-grid').innerHTML = kpis.map(function(k) {{
    return '<div class="kpi-card"><div class="kpi-label">' + esc(k[0]) + '</div><div class="kpi-val">' + esc(k[1]) + '</div></div>';
  }}).join('');

  const wbsRows = (wbs.tasks || []).map(function(t) {{
    return '<tr><td>' + esc(t.id) + '</td><td>' + esc(t.phase) + '</td><td>' + esc(t.name) +
      '</td><td>' + esc((t.depends_on || []).join(', ') || '-') + '</td><td>' + esc(t.duration_weeks) +
      '주</td><td>' + Math.round((t.actual_pct || 0) * 100) + '%</td><td>' + esc(t.spi) +
      '</td><td class="' + (t.is_critical ? 'cp-tag' : '') + '">' + (t.is_critical ? 'CRITICAL' : 'FLOAT ' + esc(t.total_float)) + '</td></tr>';
  }}).join('');
  document.getElementById('tab-wbs').innerHTML =
    '<div class="panel"><h2>WBS 공정 및 EVM 성과 (주공정: ' + esc((wbs.critical_path || []).join(' -> ')) + ')</h2>' +
    '<table><thead><tr><th>ID</th><th>단계</th><th>작업명</th><th>선행작업</th><th>기간</th><th>진척률</th><th>SPI</th><th>주공정</th></tr></thead>' +
    '<tbody>' + wbsRows + '</tbody></table></div>';

  const raidRows = (data.risks || []).map(function(r) {{
    return '<tr><td>' + esc(r.id) + '</td><td>' + esc(r.type) + '</td><td>' + esc(r.title) +
      '</td><td>' + esc(Number(r.impact) * Number(r.probability)) + '</td><td>' + esc(r.mitigation) +
      '</td><td>' + esc(r.verification) + '</td><td>' + esc(r.status) + '</td></tr>';
  }}).join('');
  const crRows = (data.crs || []).map(function(c) {{
    return '<tr><td>' + esc(c.cr_id) + '</td><td>' + esc(c.type) + '</td><td>' + esc(c.title) +
      '</td><td>' + esc(c.impact_wbs) + '</td><td>' + esc(c.ccb_status) + '</td><td>' + esc(c.ci_baseline) + '</td></tr>';
  }}).join('');
  document.getElementById('tab-raid').innerHTML =
    '<div class="panel"><h2>RAID 위험 및 이슈 대장</h2><table><thead><tr><th>ID</th><th>유형</th><th>제목</th><th>점수</th><th>완화조치</th><th>검증수단</th><th>상태</th></tr></thead><tbody>' + raidRows + '</tbody></table></div>' +
    '<div class="panel"><h2>변경 및 형상 관리(CR/CAB)</h2><table><thead><tr><th>ID</th><th>구분</th><th>제목</th><th>영향 WBS</th><th>심의</th><th>기준선</th></tr></thead><tbody>' + crRows + '</tbody></table></div>';

  const slaHtml = data.sla ? (
    '<div class="panel"><h2>SLA 월간 평가 기준 (총점: ' + esc(data.sla.baseline_score_total) + '점)</h2>' +
    '<table><thead><tr><th>ID</th><th>지표명</th><th>목표</th><th>가중치</th><th>달성률</th><th>상태</th></tr></thead><tbody>' +
    (data.sla.metrics || []).map(function(m) {{
      return '<tr><td>' + esc(m.sla_id) + '</td><td>' + esc(m.name) + '</td><td>' + esc(m.target) + esc(m.unit) +
        '</td><td>' + Math.round(m.weight * 100) + '%</td><td>' + esc(m.achievement_pct) + '%</td><td>' + esc(m.status_mode) + '</td></tr>';
    }}).join('') + '</tbody></table></div>'
  ) : '';
  const rtmRows = (data.rtm || []).map(function(r) {{
    return '<tr><td>' + esc(r.req_id) + '</td><td>' + esc(r.name) + '</td><td>' + esc(r.category) +
      '</td><td>' + esc(r.source_id) + '</td><td>' + esc(r.test_id) + '</td><td>' + Math.round((r.progress || 0) * 100) + '%</td></tr>';
  }}).join('');
  document.getElementById('tab-sla').innerHTML = slaHtml +
    '<div class="panel"><h2>요구사항 추적 매트릭스 (RTM)</h2><table><thead><tr><th>REQ_ID</th><th>요구사항명</th><th>구분</th><th>원문출처</th><th>시험ID</th><th>이행률</th></tr></thead><tbody>' + rtmRows + '</tbody></table></div>';

  const fileRows = (data.deliverables || []).map(function(f, idx) {{
    return '<tr><td>' + (idx + 1) + '</td><td>' + esc(f) + '</td></tr>';
  }}).join('');
  const vRows = (data.vendor_items || []).map(function(v) {{
    return '<tr><td>' + esc(v.item) + '</td><td>' + esc(v.reason) + '</td><td>' + esc(v.required_doc) + '</td></tr>';
  }}).join('');
  document.getElementById('tab-files').innerHTML =
    '<div class="panel"><h2>생성 산출물 목록</h2><table><thead><tr><th>No</th><th>파일명</th></tr></thead><tbody>' + fileRows + '</tbody></table></div>' +
    '<div class="panel"><h2>Zero-Fabrication 확인 필요 항목</h2><table><thead><tr><th>항목</th><th>사유</th><th>필수 증빙</th></tr></thead><tbody>' + vRows + '</tbody></table></div>';

  const btns = document.querySelectorAll('.tab-btn');
  btns.forEach(function(btn) {{
    btn.addEventListener('click', function() {{
      const t = btn.getAttribute('data-tab');
      btns.forEach(function(b) {{ b.classList.toggle('active', b === btn); }});
      document.querySelectorAll('.tab-panel').forEach(function(p) {{
        p.classList.toggle('active', p.id === 'tab-' + t);
      }});
    }});
  }});
}})();
</script>
</body>
</html>
"""
    _write_lf_raw_text(out_html, html_doc)
    written = out_html.read_text(encoding='utf-8')
    ext_hits = _EXTERNAL_URL_RE.findall(written)
    return {
        'html_path': str(out_html),
        'sha256': sha(out_html),
        'external_url_count': len(ext_hits),
        'offline_verified': len(ext_hits) == 0,
    }


# ---------------------------------------------------------------------------
# Package Orchestrator
# ---------------------------------------------------------------------------

def _select_deliverable_specs(catalog: dict[str, Any], project_type: str, phase: str) -> list[dict[str, Any]]:
    specs = catalog['project_types'][project_type]['deliverables']
    if phase == 'ALL':
        return list(specs)
    selected = [d for d in specs if phase in d.get('phases', [])]
    # Always include core tracking workbooks, PPTX, and HTML for gate consistency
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


def generate_pm_deliverables_package(
    project_type: str,
    out_dir: str | Path,
    *,
    rfp_source: str | Path | dict[str, Any] | None = None,
    phase: str = 'ALL',
    project_name: str | None = None,
    kb_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Generate complete PM deliverables package for SI_BUILD, ISP_ISMP, or MAINTENANCE_ITO."""
    ptype = str(project_type or '').upper().strip()
    if ptype not in PROJECT_TYPES:
        raise ValueError(f'project_type must be one of {PROJECT_TYPES}, got: {project_type}')
    ph = str(phase or 'ALL').upper().strip()
    if ph not in PHASES:
        raise ValueError(f'phase must be one of {PHASES}, got: {phase}')

    out_path = Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)
    catalog = load_pm_catalog()
    rfp_info = _parse_rfp_input(rfp_source)
    kb_info = _load_kb_verification(kb_dir)

    resolved_name = _strip_dots(project_name or rfp_info.get('title') or catalog['project_types'][ptype]['name'])
    meta = {
        'project_type': ptype,
        'phase': ph,
        'project_name': resolved_name,
        'date': _dt.date.today().isoformat(),
        'rfp_provided': bool(rfp_info.get('provided')),
    }

    wbs = build_wbs_schedule(ptype, rfp_analysis=rfp_info, phase=ph, project_name=resolved_name)
    sla_fw = build_sla_framework(rfp_info) if ptype == 'MAINTENANCE_ITO' else None
    risks, crs, raid_linkage = _build_raid_and_cr(ptype, wbs)
    rtm_rows = _build_rtm_rows(ptype, rfp_info, wbs)
    vendor_items = _build_vendor_confirm_items(ptype, kb_info)

    specs = _select_deliverable_specs(catalog, ptype, ph)
    target_files = [d['filename'] for d in specs]
    md_docs = _render_md_documents(ptype, meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items)

    generated_files: dict[str, dict[str, Any]] = {}

    for fname in target_files:
        fp = out_path / fname
        if fname.endswith('.md'):
            body = md_docs.get(fname)
            if body is None:
                body = '\n'.join(_md_header(fname, meta) + [f'- 단계({ph}) 기준 산출물 작성 완료'])
            _write_lf_raw_text(fp, body)
        elif fname in ('02_wbs_master_schedule.xlsx', '02_isp_wbs_schedule.xlsx'):
            _write_wbs_workbook(fp, wbs)
        elif fname == '09_ito_raid_wbs_schedule.xlsx':
            _write_wbs_workbook(fp, wbs, extra_raid=risks)
        elif fname == '03_requirements_traceability_matrix.xlsx':
            _write_rtm_workbook(fp, rtm_rows)
        elif fname == '05_raid_risk_issue_register.xlsx':
            _write_raid_workbook(fp, risks)
        elif fname == '08_isp_raid_qa_checklist.xlsx':
            qa_items = [
                {'id': 'QA-01', 'area': '착수', 'item': '5단계 WBS DAG 비순환 확인', 'score': 1, 'criteria': 'Cycle 0건'},
                {'id': 'QA-02', 'area': '현황분석', 'item': '인터뷰 및 자료수집 100% 추적', 'score': 1, 'criteria': '대장 일치'},
                {'id': 'QA-03', 'area': '목표모델', 'item': 'BA, AA, DA, TA 및 보안 GAP 정합성', 'score': 1, 'criteria': '누락 0건'},
                {'id': 'QA-04', 'area': '이행계획', 'item': '가중우선순위 수식 및 TCO 분리', 'score': 1, 'criteria': '무창작 준수'},
            ]
            _write_raid_workbook(fp, risks, qa_items=qa_items)
        elif fname == '03_asis_interview_workshop_register.xlsx':
            _write_isp_interview_workbook(fp)
        elif fname == '05_initiative_portfolio_priority_matrix.xlsx':
            _write_isp_portfolio_workbook(fp)
        elif fname == '02_sla_definition_monthly_eval.xlsx':
            _write_sla_workbook(fp, sla_fw or build_sla_framework(rfp_info))
        elif fname == '03_itsm_operations_register.xlsx':
            _write_itsm_workbook(fp)
        elif fname == 'pm_report_deck.pptx':
            _build_pm_pptx(fp, meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items, target_files)
        elif fname == 'pm_dashboard.html':
            _build_pm_dashboard_html(fp, meta, wbs, risks, crs, rtm_rows, sla_fw, vendor_items, target_files)

        if fp.is_file():
            generated_files[fname] = {'bytes': fp.stat().st_size, 'sha256': sha(fp)}

    manifest = {
        'schema': 'apex-pm-package-manifest-v1',
        'version': '6.1.0',
        'project_type': ptype,
        'phase': ph,
        'project_name': resolved_name,
        'generated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'rfp_provided': bool(rfp_info.get('provided')),
        'rfp_requirements': [r['req_id'] for r in rtm_rows] if rfp_info.get('provided') else [],
        'expected_deliverables': target_files,
        'generated_files': generated_files,
        'wbs': wbs,
        'sla': sla_fw,
        'raid_risks': risks,
        'raid_linkage': raid_linkage,
        'change_requests': crs,
        'rtm': rtm_rows,
        'vendor_confirm_items': vendor_items,
    }
    _write_lf_json(out_path / 'pm_package_manifest.json', manifest)

    gate_report = evaluate_pm_deliverables_gate(out_path, expected_type=ptype, rfp_source=rfp_source)
    return {
        'schema': 'apex-pm-deliverables-package-v1',
        'out_dir': str(out_path),
        'project_type': ptype,
        'phase': ph,
        'overall_status': gate_report['overall_status'],
        'expected_deliverables': target_files,
        'manifest_path': str(out_path / 'pm_package_manifest.json'),
        'gate_report': gate_report,
    }


# ---------------------------------------------------------------------------
# Fail-Closed PM Deliverable Quality Gate (PM1..PM8)
# ---------------------------------------------------------------------------

def _gate_entry(ok: bool | None, pass_msg: str, fail_msg: str = '', unverified_msg: str = '') -> dict[str, Any]:
    if ok is True:
        return {'status': 'PASS', 'detail': _strip_dots(pass_msg)}
    if ok is False:
        return {'status': 'FAIL', 'detail': _strip_dots(fail_msg or pass_msg)}
    return {'status': 'UNVERIFIED', 'detail': _strip_dots(unverified_msg or '검증 근거 부족')}


def _inspect_xlsx_formulas(xlsx_path: Path) -> dict[str, Any]:
    """Verify Excel workbook opens cleanly, contains real formulas, and has zero error tokens."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    try:
        formula_count = 0
        error_cells: list[str] = []
        bad_formulas: list[str] = []
        dots_found: list[str] = []
        text_blobs: list[str] = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if val is None:
                        continue
                    s = str(val)
                    if s.startswith('='):
                        formula_count += 1
                        if s.count('(') != s.count(')') or len(s.strip()) < 3:
                            bad_formulas.append(f'{ws.title}!{cell.coordinate}:{s}')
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


def evaluate_pm_deliverables_gate(
    out_dir: str | Path,
    *,
    expected_type: str | None = None,
    rfp_source: str | Path | dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Fail-closed PM Deliverable Quality Gate (PM1..PM8).

    Never marks unverified items PASS. Distinguishes:
    - READY_FOR_DELIVERY (all gates PASS and 0 pending vendor confirmation items)
    - DRAFT_PENDING_VENDOR_CONFIRMATION (all PM1..PM8 technical/zero-fabrication gates pass,
      but unconfirmed vendor facts remain separated with [제안사 확인 필요])
    - BLOCKED (any PM1..PM8 gate FAIL or UNVERIFIED)
    """
    od = Path(out_dir)
    manifest_path = od / 'pm_package_manifest.json'
    if not od.is_dir() or not manifest_path.is_file():
        gates = {
            g: _gate_entry(None, '', unverified_msg='출력 폴더 또는 pm_package_manifest.json 없음')
            for g in PM_GATES
        }
        gates['PM1'] = _gate_entry(False, '', fail_msg='pm_package_manifest.json 누락')
        return {
            'schema': 'apex-pm-quality-gate-v1',
            'overall_status': 'BLOCKED',
            'vendor_confirm_pending_count': 0,
            'failed_or_unverified_gates': list(PM_GATES),
            'gates': gates,
        }

    manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
    ptype = str(manifest.get('project_type', '')).upper()
    phase = str(manifest.get('phase', 'ALL')).upper()

    # PM1: Project-type & phase deliverable completeness
    pm1_ok: bool | None = None
    missing_files: list[str] = []
    empty_files: list[str] = []
    if ptype in PROJECT_TYPES and (expected_type is None or ptype == expected_type.upper()):
        catalog = load_pm_catalog()
        expected_specs = _select_deliverable_specs(catalog, ptype, phase)
        expected_names = [s['filename'] for s in expected_specs]
        for fname in expected_names:
            fp = od / fname
            if not fp.is_file():
                missing_files.append(fname)
            elif fp.stat().st_size == 0:
                empty_files.append(fname)
        pm1_ok = (len(missing_files) == 0) and (len(empty_files) == 0)
    else:
        pm1_ok = False

    # PM2: WBS & Dependency Acyclicity + Critical Path
    pm2_ok: bool | None = None
    pm2_err = ''
    wbs = manifest.get('wbs')
    if isinstance(wbs, dict) and isinstance(wbs.get('tasks'), list) and wbs['tasks']:
        try:
            dag = build_initiative_dag(wbs['tasks'])
            pm2_ok = bool(dag.get('critical_path')) and len(dag.get('topological_order', [])) == len(wbs['tasks'])
        except (CycleDetectedError, ValueError) as exc:
            pm2_ok = False
            pm2_err = str(exc)

    # PM3: Excel Formula & Numeric Integrity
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
        # Internal baseline traceability check (no external RFP supplied)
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

    pptx_info = _inspect_pptx_structure(od / 'pm_report_deck.pptx')
    if pptx_info.get('exists'):
        text_sources['pm_report_deck.pptx'] = pptx_info.get('text', '')
        if pptx_info.get('dots'):
            dot_files.append('pm_report_deck.pptx')
    for xr in xlsx_reports:
        text_sources[xr['file']] = xr.get('text', '')
        if xr.get('dots'):
            dot_files.append(xr['file'])

    # PM6: Zero-Fabrication Guard
    vendor_pending = manifest.get('vendor_confirm_items') or []
    fab_issues = _scan_fabrication_issues(text_sources)
    tag_present = any(VENDOR_CONFIRM_TAG in txt for txt in text_sources.values())
    pm6_ok: bool | None = None
    if text_sources:
        if fab_issues:
            pm6_ok = False
        elif len(vendor_pending) > 0 and not tag_present:
            pm6_ok = False
        else:
            pm6_ok = True

    # PM7: Zero middle dots & LF / no BOM
    pm7_ok: bool | None = (len(dot_files) == 0 and len(encoding_errors) == 0) if text_sources else None

    # PM8: PPTX / XLSX / Offline HTML structural verification
    html_path = od / 'pm_dashboard.html'
    html_ok = False
    html_err = ''
    if html_path.is_file():
        htxt = html_path.read_text(encoding='utf-8', errors='ignore')
        ext_urls = _EXTERNAL_URL_RE.findall(htxt)
        has_csp = "connect-src 'none'" in htxt
        has_tabs = 'tab-wbs' in htxt and 'tab-raid' in htxt
        html_ok = (len(ext_urls) == 0) and has_csp and has_tabs
        if ext_urls:
            html_err = f'외부 URL 검출 {len(ext_urls)}건'
    else:
        html_err = 'pm_dashboard.html 누락'

    pptx_ok = bool(
        pptx_info.get('exists')
        and pptx_info.get('valid')
        and pptx_info.get('slide_count', 0) >= 5
        and pptx_info.get('shape_count', 0) >= 10
        and pptx_info.get('has_pretendard')
    )
    pm8_ok: bool | None = pptx_ok and html_ok and (pm3_ok is True)
    pptx_err = f' ({pptx_info["error"]})' if pptx_info.get('error') else ''

    gates = {
        'PM1': _gate_entry(pm1_ok, f'{ptype} ({phase}) 산출물 완결성 확인', fail_msg=f'누락: {missing_files}, 빈파일: {empty_files}'),
        'PM2': _gate_entry(pm2_ok, f'WBS DAG 비순환 및 주공정 {len((wbs or {}).get("critical_path", []))}개 확인', fail_msg=pm2_err or 'WBS 순환 또는 주공정 오류'),
        'PM3': _gate_entry(pm3_ok, f'엑셀 {len(xlsx_reports)}종 실수식({sum(r["formula_count"] for r in xlsx_reports)}개) 및 오류 0건 확인', fail_msg='; '.join(pm3_errors)),
        'PM4': _gate_entry(pm4_ok, f'RAID {len(risks)}건 완화/검증 연결 및 CR {len(crs)}건 추적 확인', fail_msg=pm4_err or 'RAID/CR 연결 불완전'),
        'PM5': _gate_entry(pm5_ok, pm5_detail or 'RFP/SLA 양방향 추적성 확인', fail_msg=pm5_detail or '추적 누락 발생'),
        'PM6': _gate_entry(pm6_ok, f'Zero-Fabrication 준수 (미확인 {len(vendor_pending)}건 {VENDOR_CONFIRM_TAG} 분리)', fail_msg='; '.join(fab_issues) or '미확인 항목 태그 누락'),
        'PM7': _gate_entry(pm7_ok, '가운뎃점 0건 및 UTF-8 무BOM, LF 개행 준수', fail_msg=f'가운뎃점 파일: {dot_files}, 인코딩 오류: {encoding_errors}'),
        'PM8': _gate_entry(pm8_ok, '편집형 PPTX(Pretendard), XLSX, 오프라인 HTML(외부링크 0건) 검증 완료', fail_msg=f'pptx_ok={pptx_ok}{pptx_err}, html_ok={html_ok} ({html_err})'),
    }

    failed_or_unverified = [k for k, v in gates.items() if v['status'] != 'PASS']
    pending_count = len(vendor_pending)
    if failed_or_unverified:
        overall_status = 'BLOCKED'
    elif pending_count > 0:
        overall_status = 'DRAFT_PENDING_VENDOR_CONFIRMATION'
    else:
        overall_status = 'READY_FOR_DELIVERY'

    report = {
        'schema': 'apex-pm-quality-gate-v1',
        'project_type': ptype,
        'phase': phase,
        'evaluated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'overall_status': overall_status,
        'vendor_confirm_pending_count': pending_count,
        'failed_or_unverified_gates': failed_or_unverified,
        'gates': gates,
        'xlsx_audit': [{k: v for k, v in xr.items() if k != 'text'} for xr in xlsx_reports],
        'pptx_audit': {k: v for k, v in pptx_info.items() if k != 'text'},
    }

    md_lines = [
        f'# PM 산출물 품질 게이트 보고서 ({overall_status})',
        '',
        f'- 사업유형: {ptype} ({phase})',
        f'- 종합 판정: **{overall_status}**',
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
    parser = argparse.ArgumentParser(description='APEX V6.1.0 Project Management Deliverables Engine CLI')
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

    p_val = sub.add_parser('validate', help='Run fail-closed PM1..PM8 gate on an output directory')
    p_val.add_argument('out_dir', help='Output directory to validate')
    p_val.add_argument('--type', choices=PROJECT_TYPES, help='Expected project type')
    p_val.add_argument('--rfp', help='Optional RFP file path to verify traceability against')

    p_wbs = sub.add_parser('wbs', help='Build WBS DAG, Critical Path, and EVM schedule')
    p_wbs.add_argument('--type', default='SI_BUILD', choices=PROJECT_TYPES, help='Project type')
    p_wbs.add_argument('--phase', default='ALL', choices=PHASES, help='Phase filter')
    p_wbs.add_argument('--out', help='Optional output .xlsx or .json path')
    p_wbs.add_argument('--rfp', help='Optional RFP path')

    p_sla = sub.add_parser('sla', help='Build ITSM/ISO 20000 SLA definition & weighted evaluation')
    p_sla.add_argument('--out', help='Optional output .xlsx or .json path')
    p_sla.add_argument('--rfp', help='Optional RFP path')

    args = parser.parse_args(argv)

    if args.command == 'catalog':
        cat = load_pm_catalog()
        if args.type:
            out_obj = cat['project_types'][args.type]
        else:
            out_obj = cat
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
        )
        print(json.dumps({
            'overall_status': res['overall_status'],
            'project_type': res['project_type'],
            'phase': res['phase'],
            'out_dir': res['out_dir'],
            'deliverable_count': len(res['expected_deliverables']),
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
        wbs = build_wbs_schedule(args.type, rfp_analysis=rfp_info, phase=args.phase)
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
        sla_fw = build_sla_framework(rfp_info)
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
