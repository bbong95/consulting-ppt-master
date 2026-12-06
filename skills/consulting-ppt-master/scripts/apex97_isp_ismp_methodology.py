"""APEX V7.1.0 NIA ISP/ISMP Methodology Engine (`apex97_isp_ismp_methodology.py`).

Implements LOC-01 (ISP/ISMP 수립 공통가이드 제9판 일부개정, 2025.12) methodology
classification, activity DAG construction, ISP 17-activity deliverable derivation,
ISMP 20-activity requirement decomposition, and ISP-R01..ISP-R12 final review audit.

Critical invariants:
- NEVER auto-exempt projects under 20억 KRW; check statutory exception/review criteria
  (신규구축, 대규모 개선, 다부처 연계, 재해복구, 국가중요시스템) and flag
  CONDITIONAL_REVIEW_REQUIRED.
- Enforce 2025.12 9th edition partial revision: DPG principle replaced by cloud-first
  technology review (민간클라우드 -> 공공클라우드 -> 자체클라우드 -> 장비도입),
  cloud-native application review, and DR integration.
- Strictly separate institutional review, contract inspection, and independent audit.
- Offline-only (zero network calls), LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, sha, stable
from apex75_consulting_intel import CycleDetectedError, build_initiative_dag

__all__ = [
    'SMALL_SCALE_THRESHOLD_KRW',
    'STATUTORY_TRIGGER_CODES',
    'CLOUD_PRIORITY_ORDER',
    'load_methodology_catalog',
    'classify_methodology',
    'build_activity_graph',
    'derive_isp_deliverables',
    'derive_ismp_requirements',
    'audit_review',
    'main',
]

SMALL_SCALE_THRESHOLD_KRW = 2_000_000_000
STATUTORY_TRIGGER_CODES: tuple[str, ...] = (
    '신규구축',
    '대규모 개선',
    '다부처 연계',
    '재해복구',
    '국가중요시스템',
)
CLOUD_PRIORITY_ORDER: tuple[str, ...] = (
    '민간클라우드',
    '공공클라우드',
    '자체클라우드',
    '장비도입',
)
VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'
PENDING_REVIEW_STATUS = 'PENDING_REVIEW'


def _strip_dots(text: Any) -> str:
    """Remove decorative middle dots from newly generated Korean prose."""
    s = str(text if text is not None else '')
    for ch in DOTS:
        s = s.replace(ch, '/')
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


def _catalog_path() -> Path:
    return Path(__file__).resolve().parent.parent / 'references' / 'nia-methodology-catalog.json'


def load_methodology_catalog() -> dict[str, Any]:
    """Load `nia-methodology-catalog.json` from references."""
    p = _catalog_path()
    if not p.is_file():
        raise FileNotFoundError(f'NIA methodology catalog missing: {p}')
    return json.loads(p.read_text(encoding='utf-8'))


def _parse_budget_krw(project_profile: dict[str, Any]) -> int | None:
    """Extract total build budget in KRW without guessing missing values."""
    for key in ('total_build_cost_krw', 'budget_krw', 'total_cost_krw'):
        val = project_profile.get(key)
        if val is not None and val != '':
            try:
                return int(round(float(str(val).replace(',', '').strip())))
            except (TypeError, ValueError) as exc:
                raise ValueError(f'invalid {key}: {val!r}') from exc
    eok_val = project_profile.get('budget_eok')
    if eok_val is not None and eok_val != '':
        try:
            return int(round(float(str(eok_val).replace(',', '').strip()) * 100_000_000))
        except (TypeError, ValueError) as exc:
            raise ValueError(f'invalid budget_eok: {eok_val!r}') from exc
    text = ' '.join(
        str(project_profile.get(k, '') or '')
        for k in ('budget_text', 'budget', 'scale_text')
    )
    m_eok = re.search(r'(\d+(?:\.\d+)?)\s*억', text.replace(',', ''))
    if m_eok:
        return int(round(float(m_eok.group(1)) * 100_000_000))
    m_won = re.search(r'(\d+)\s*원', text.replace(',', ''))
    if m_won:
        return int(m_won.group(1))
    return None


def _detect_statutory_triggers(
    project_profile: dict[str, Any],
    catalog: dict[str, Any],
) -> list[dict[str, str]]:
    """Evaluate the 5 statutory review triggers from explicit flags and text."""
    triggers_cfg = catalog['statutory_exception_criteria']['mandatory_review_triggers']
    explicit_flag_map = {
        '신규구축': ('is_new_build', 'new_build'),
        '대규모 개선': ('is_large_scale_improvement', 'large_scale_improvement', 'is_rebuild'),
        '다부처 연계': ('is_multi_ministry', 'multi_ministry_linkage'),
        '재해복구': ('has_disaster_recovery', 'is_disaster_recovery', 'disaster_recovery'),
        '국가중요시스템': ('is_national_critical', 'national_critical_system'),
    }
    raw_explicit = {
        _strip_dots(str(x))
        for x in (project_profile.get('statutory_triggers') or [])
        if str(x).strip()
    }
    blob = ' '.join(
        str(project_profile.get(k, '') or '')
        for k in ('project_name', 'title', 'description', 'scope', 'project_type', 'system_grade')
    )
    if isinstance(project_profile.get('keywords'), (list, tuple)):
        blob += ' ' + ' '.join(str(x) for x in project_profile['keywords'])
    blob_lower = blob.lower()

    matched: list[dict[str, str]] = []
    for item in triggers_cfg:
        label = item['label']
        flag_hit = any(bool(project_profile.get(fk)) for fk in explicit_flag_map.get(label, ()))
        explicit_hit = label in raw_explicit or item['code'] in raw_explicit
        kw_hit = any(str(kw).lower() in blob_lower for kw in item.get('keywords', ()))
        if flag_hit or explicit_hit or kw_hit:
            reasons: list[str] = []
            if flag_hit or explicit_hit:
                reasons.append('명시적 사업 속성 플래그')
            if kw_hit:
                reasons.append('사업 범위 키워드 매칭')
            matched.append({
                'code': item['code'],
                'label': label,
                'reason': ', '.join(reasons),
            })
    return matched


def _evaluate_readiness(project_profile: dict[str, Any]) -> dict[str, Any]:
    """Evaluate LOC-01 p14 readiness checklist (Q1..Q4)."""
    raw = project_profile.get('readiness') if isinstance(project_profile.get('readiness'), dict) else {}
    key_aliases = {
        'Q1': ('Q1', 'q1', 'target_model_explainable'),
        'Q2': ('Q2', 'q2', 'user_needs_identified'),
        'Q3': ('Q3', 'q3', 'services_specified'),
        'Q4': ('Q4', 'q4', 'detailed_functions_defined'),
    }
    answers: dict[str, bool | None] = {}
    for qid, aliases in key_aliases.items():
        val: bool | None = None
        for ak in aliases:
            if ak in raw and raw[ak] is not None:
                val = bool(raw[ak])
                break
            if ak in project_profile and project_profile[ak] is not None:
                val = bool(project_profile[ak])
                break
        answers[qid] = val
    yes_count = sum(1 for v in answers.values() if v is True)
    all_yes = all(v is True for v in answers.values())
    all_answered = all(v is not None for v in answers.values())
    return {
        'answers': answers,
        'yes_count': yes_count,
        'total_questions': 4,
        'all_yes': all_yes,
        'all_answered': all_answered,
    }


def classify_methodology(project_profile: dict[str, Any]) -> dict[str, Any]:
    """Classify project into ISP/ISMP/small-scale conditional review with zero auto-exemption <20억 KRW."""
    if not isinstance(project_profile, dict):
        raise TypeError('project_profile must be a dict')

    catalog = load_methodology_catalog()
    budget_krw = _parse_budget_krw(project_profile)
    triggers = _detect_statutory_triggers(project_profile, catalog)
    readiness = _evaluate_readiness(project_profile)

    is_agency_plan = bool(project_profile.get('multi_year_agency_plan'))
    is_under_20eok = budget_krw is not None and budget_krw < SMALL_SCALE_THRESHOLD_KRW
    requested_auto_exempt = bool(
        project_profile.get('auto_exempt')
        or project_profile.get('request_auto_exempt')
        or project_profile.get('exempt_small_scale')
    )

    # CRITICAL INVARIANT: Never auto-exempt projects under 20억 KRW.
    auto_exempt = False
    exemption_allowed = False
    small_scale_plan_required = bool(is_under_20eok)
    pre_consultation_required = bool(is_under_20eok or budget_krw is None or triggers)

    if is_agency_plan:
        recommended = 'AGENCY_LONG_TERM_PLAN'
    elif readiness['all_yes']:
        recommended = 'ISMP'
    else:
        recommended = 'ISP'

    review_notes: list[str] = []
    if is_under_20eok:
        review_status = 'CONDITIONAL_REVIEW_REQUIRED'
        review_notes.append(
            f'총구축비 {budget_krw:,}원은 20억원 미만 소규모 사업이나 자동 면제는 불가하며, '
            '사전협의 및 소규모 정보시스템 구축 사업계획서 제출 검토가 필수임'
        )
        if triggers:
            trig_labels = ', '.join(t['label'] for t in triggers)
            review_notes.append(
                f'법령상 중점 검토 요건({trig_labels})이 탐지되어 소규모 예외 적용이 차단되고 '
                f'{recommended} 또는 조건부 심층 검토가 요구됨'
            )
        if requested_auto_exempt:
            review_notes.append(
                '요청된 20억원 미만 자동 면제 플래그는 NIA 제9판 지침 위반으로 거부됨'
            )
    elif budget_krw is None:
        review_status = 'CONDITIONAL_REVIEW_REQUIRED'
        review_notes.append(
            '총구축비 금액이 미확정 상태이므로 규모 기준 면제 판정이 불가하며 조건부 검토가 필요함'
        )
    else:
        review_status = 'STANDARD_REVIEW_REQUIRED'
        if triggers:
            trig_labels = ', '.join(t['label'] for t in triggers)
            review_notes.append(f'법령상 주요 검토 요건 확인: {trig_labels}')

    if is_agency_plan:
        review_notes.append(
            '기관 중장기 정보화 계획은 개별 시스템 구축 예산 요구 근거로 직접 사용할 수 없음 (LOC-01 p15)'
        )

    return _clean_nested({
        'schema': 'apex-nia-methodology-classification-v1',
        'catalog_version': catalog['version'],
        'revision_2025_12': catalog['revision_2025_12']['effective_date'],
        'project_name': str(project_profile.get('project_name') or project_profile.get('title') or VENDOR_CONFIRM_TAG),
        'total_build_cost_krw': budget_krw,
        'threshold_krw': SMALL_SCALE_THRESHOLD_KRW,
        'is_under_threshold': is_under_20eok,
        'recommended_methodology': recommended,
        'review_status': review_status,
        'auto_exempt': auto_exempt,
        'exemption_allowed': exemption_allowed,
        'auto_exempt_rejected': bool(requested_auto_exempt and (is_under_20eok or budget_krw is None)),
        'small_scale_plan_required': small_scale_plan_required,
        'pre_consultation_required': pre_consultation_required,
        'budget_request_allowed_for_system_build': not is_agency_plan,
        'readiness': readiness,
        'statutory_triggers_matched': triggers,
        'cloud_first_priority': list(CLOUD_PRIORITY_ORDER),
        'cloud_native_review_required': True,
        'dr_integration_required': True,
        'procedure_separation': {
            'institutional_review': '기획재정부 및 NIA ISP/ISMP 사전검토',
            'contract_inspection': '용역 계약상 발주기관 검사 (PM.E01)',
            'independent_audit': '독립 감리법인 정보시스템 감리 (PM.F02)',
            'combined_single_pass_prohibited': True,
        },
        'review_notes': review_notes,
    })


def _build_single_graph(
    mtype: str,
    catalog: dict[str, Any],
    include_cloud_first: bool,
) -> dict[str, Any]:
    if mtype == 'ISP':
        phases = catalog['isp_phases']
        raw_activities = catalog['isp_activities']
    elif mtype == 'ISMP':
        phases = catalog['ismp_phases']
        raw_activities = catalog['ismp_activities']
    else:
        raise ValueError(f'unsupported methodology_type: {mtype!r}')

    dag_input: list[dict[str, Any]] = []
    by_id: dict[str, dict[str, Any]] = {}
    for act in raw_activities:
        aid = act['id']
        by_id[aid] = act
        dag_input.append({
            'id': aid,
            'name': _strip_dots(act['name']),
            'depends_on': list(act.get('depends_on', [])),
            'duration_weeks': int(act.get('duration_weeks', 1)),
        })

    dag = build_initiative_dag(dag_input)
    sched = dag['schedule']
    nodes: list[dict[str, Any]] = []
    edges: list[dict[str, str]] = []

    for act in raw_activities:
        aid = act['id']
        s_info = sched.get(aid, {})
        node: dict[str, Any] = {
            'id': aid,
            'phase_id': act['phase_id'],
            'phase_name': _strip_dots(act['phase_name']),
            'name': _strip_dots(act['name']),
            'depends_on': list(act.get('depends_on', [])),
            'duration_weeks': int(act.get('duration_weeks', 1)),
            'start_week': s_info.get('earliest_start', 0),
            'end_week': s_info.get('earliest_finish', 0),
            'wave': s_info.get('wave', 0),
            'source_loc': act['source_loc'],
            'cloud_dr_impact': bool(act.get('cloud_dr_impact', False)),
        }
        if 'optional' in act:
            node['optional'] = bool(act['optional'])
        if 'no_standalone_deliverable' in act:
            node['no_standalone_deliverable'] = bool(act['no_standalone_deliverable'])
        if 'deliverable_group_id' in act:
            node['deliverable_group_id'] = act['deliverable_group_id']

        if include_cloud_first and act.get('cloud_dr_impact'):
            node['cloud_first_revision'] = {
                'revision': '2025.12 제9판 일부개정',
                'replaces': 'DPG 기본원칙 우선 검토',
                'cloud_priority_order': list(CLOUD_PRIORITY_ORDER),
                'cloud_native_review': True,
                'dr_integration_review': True,
            }
        nodes.append(node)
        for dep in act.get('depends_on', []):
            edges.append({'from': dep, 'to': aid})

    return {
        'methodology_type': mtype,
        'phase_count': len(phases),
        'activity_count': len(nodes),
        'phases': _clean_nested(phases),
        'nodes': nodes,
        'edges': edges,
        'topological_order': list(dag['topological_order']),
        'waves': list(dag['waves']),
        'critical_path': list(dag['critical_path']),
        'total_duration_weeks': dag['total_duration_weeks'],
        'acyclic': True,
        'include_cloud_first': bool(include_cloud_first),
    }


def build_activity_graph(methodology_type: str, include_cloud_first: bool = True) -> dict[str, Any]:
    """Build acyclic activity graph for ISP (17 activities), ISMP (20 activities), or BOTH."""
    mtype = str(methodology_type or '').upper().strip()
    catalog = load_methodology_catalog()
    warnings: list[str] = []
    if not include_cloud_first:
        warnings.append(
            '2025.12 제9판 일부개정 클라우드 우선 적용 검토 노드가 비활성화되어 ISP-R10 심사 시 보완이 필요함'
        )

    if mtype in ('ISP', 'ISMP'):
        graph = _build_single_graph(mtype, catalog, include_cloud_first)
        return _clean_nested({
            'schema': 'apex-nia-activity-graph-v1',
            'revision_2025_12': catalog['revision_2025_12']['effective_date'],
            'cloud_priority_order': list(CLOUD_PRIORITY_ORDER) if include_cloud_first else [],
            'warnings': warnings,
            **graph,
        })
    if mtype in ('BOTH', 'ISP_ISMP'):
        isp_g = _build_single_graph('ISP', catalog, include_cloud_first)
        ismp_g = _build_single_graph('ISMP', catalog, include_cloud_first)
        return _clean_nested({
            'schema': 'apex-nia-activity-graph-v1',
            'methodology_type': mtype,
            'revision_2025_12': catalog['revision_2025_12']['effective_date'],
            'include_cloud_first': bool(include_cloud_first),
            'cloud_priority_order': list(CLOUD_PRIORITY_ORDER) if include_cloud_first else [],
            'warnings': warnings,
            'graphs': {'ISP': isp_g, 'ISMP': ismp_g},
        })
    raise ValueError(f'methodology_type must be ISP, ISMP, or ISP_ISMP/BOTH, got: {methodology_type!r}')


def derive_isp_deliverables(
    project_profile: dict[str, Any],
    selected_activities: list[str] | None = None,
) -> dict[str, Any]:
    """Derive 15 ISP deliverable groups mapped to ISP-01..ISP-17 with cost-scope separation."""
    if not isinstance(project_profile, dict):
        raise TypeError('project_profile must be a dict')

    catalog = load_methodology_catalog()
    classification = classify_methodology(project_profile)
    all_acts = catalog['isp_activities']
    valid_ids = {a['id'] for a in all_acts}

    if selected_activities is not None:
        selected_set = {str(x).upper().strip() for x in selected_activities}
        unknown = sorted(selected_set - valid_ids)
        if unknown:
            raise ValueError(f'unknown ISP activity IDs: {unknown}')
    else:
        selected_set = set(valid_ids)

    omitted_activities = [a['id'] for a in all_acts if a['id'] not in selected_set]
    groups: dict[str, dict[str, Any]] = {}
    activity_mappings: list[dict[str, Any]] = []

    for act in all_acts:
        aid = act['id']
        included = aid in selected_set
        dg_id = act['deliverable_group_id']
        if included:
            if dg_id not in groups:
                base_title = _strip_dots(act['deliverable_title'])
                if dg_id == 'ISP-DG-15':
                    base_title = '통합 이행계획 수립서 (일정, 총구축비 및 근거, 기대효과)'
                groups[dg_id] = {
                    'deliverable_id': dg_id,
                    'title': base_title,
                    'phase_id': act['phase_id'],
                    'phase_name': _strip_dots(act['phase_name']),
                    'activity_ids': [],
                    'sub_sections': [],
                    'completion_checks': [],
                    'formats': ['md', 'docx', 'hwpx'] if dg_id != 'ISP-DG-15' else ['md', 'docx', 'hwpx', 'xlsx'],
                    'status': 'PLAN_BASELINE_ONLY',
                    'cost_scope': 'BUILD_COST_ONLY_EXCLUDES_OPS' if dg_id == 'ISP-DG-15' else 'NON_COST',
                }
            groups[dg_id]['activity_ids'].append(aid)
            groups[dg_id]['sub_sections'].append({
                'activity_id': aid,
                'activity_name': _strip_dots(act['name']),
                'deliverable_subtitle': _strip_dots(act['deliverable_title']),
                'inputs': [_strip_dots(x) for x in act['inputs']],
                'source_loc': act['source_loc'],
            })
            groups[dg_id]['completion_checks'].append(_strip_dots(act['completion_criteria']))

        activity_mappings.append({
            'activity_id': aid,
            'activity_name': _strip_dots(act['name']),
            'deliverable_group_id': dg_id,
            'included': included,
            'status': 'SELECTED' if included else 'OMITTED_REQUIRES_RATIONALE',
            'cloud_dr_impact': bool(act.get('cloud_dr_impact', False)),
        })

    deliverable_list = list(groups.values())
    build_cost = classification['total_build_cost_krw']
    ops_cost = project_profile.get('ops_cost_krw')
    cost_separation = {
        'total_build_cost_krw': build_cost,
        'ops_cost_krw': int(ops_cost) if isinstance(ops_cost, (int, float)) else None,
        'ops_cost_excluded_from_build_cost': True,
        'tco_mixed_with_build_cost': False,
        'note': 'LOC-01 p70 및 p80 기준에 따라 총구축비(국고 범위)와 운영유지관리비를 엄격히 분리함',
    }

    return _clean_nested({
        'schema': 'apex-nia-isp-deliverables-v1',
        'project_name': classification['project_name'],
        'classification': classification,
        'total_isp_activities': len(all_acts),
        'selected_activity_count': len(selected_set),
        'omitted_activities': omitted_activities,
        'deliverable_group_count': len(deliverable_list),
        'deliverables': deliverable_list,
        'activity_mappings': activity_mappings,
        'cost_scope_separation': cost_separation,
        'cloud_first_checkpoints': [
            {
                'activity_id': a['id'],
                'priority_order': list(CLOUD_PRIORITY_ORDER),
                'cloud_native_review': True,
                'dr_integration_review': True,
            }
            for a in all_acts
            if a.get('cloud_dr_impact') and a['id'] in selected_set
        ],
    })


def _classify_ismp_req_category(req: dict[str, Any]) -> str:
    rid = str(req.get('req_id') or req.get('id') or '').upper()
    blob = f"{req.get('category', '')} {req.get('name', '')} {req.get('definition', '')} {req.get('text', '')}".lower()
    if rid.startswith(('FNR-', 'SFR-')) or any(k in blob for k in ('기능', '업무', '화면', '처리', '민원', '조회')):
        return '기능적 요구사항'
    if rid.startswith(('PER-', 'SER-', 'QUR-', 'DAR-', 'CLR-')) or any(k in blob for k in ('성능', '보안', '품질', '가용성', 'rto', 'rpo', '재해복구', '개인정보')):
        return '비기능적 요구사항'
    if rid.startswith(('TER-', 'IFR-', 'INR-', 'ACR-', 'MAR-')) or any(k in blob for k in ('아키텍처', '클라우드', '네트워크', '연계', '인터페이스', '표준', 'hw', 'sw')):
        return '기술적 요구사항'
    return '프로젝트 지원 요구사항'


def derive_ismp_requirements(
    project_profile: dict[str, Any],
    rfp_analysis: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Derive ISMP-01..ISMP-20 requirement decomposition and bidirectional trace integrated with apex80."""
    if not isinstance(project_profile, dict):
        raise TypeError('project_profile must be a dict')
    if rfp_analysis is not None and not isinstance(rfp_analysis, dict):
        raise TypeError('rfp_analysis must be a dict or None')

    catalog = load_methodology_catalog()
    classification = classify_methodology(project_profile)
    rfp_data = rfp_analysis or {}
    raw_reqs = list(rfp_data.get('requirements') or project_profile.get('requirements') or [])

    categorized: dict[str, list[dict[str, Any]]] = {
        '기능적 요구사항': [],
        '기술적 요구사항': [],
        '비기능적 요구사항': [],
        '프로젝트 지원 요구사항': [],
    }
    trace_matrix: list[dict[str, Any]] = []
    split_procurement_candidates: list[dict[str, Any]] = []

    for idx, req in enumerate(raw_reqs, 1):
        req_id = str(req.get('req_id') or req.get('id') or f'REQ-UNSPECIFIED-{idx:03d}')
        title = _strip_dots(req.get('name') or req.get('title') or req.get('definition') or '')
        source_id = str(req.get('source_id') or req.get('location') or f'SRC-PROFILE-{idx:03d}')
        cat = _classify_ismp_req_category(req)
        entry = {
            'req_id': req_id,
            'title': title,
            'category': cat,
            'source_id': source_id,
            'origin_type': req.get('origin_type', 'profile'),
            'mandatory': bool(req.get('mandatory', True)),
        }
        categorized[cat].append(entry)

        if cat == '기능적 요구사항':
            linked_acts = ['ISMP-09', 'ISMP-11', 'ISMP-13', 'ISMP-14', 'ISMP-15', 'ISMP-19']
        elif cat in ('기술적 요구사항', '비기능적 요구사항'):
            linked_acts = ['ISMP-10', 'ISMP-11', 'ISMP-12', 'ISMP-13', 'ISMP-14', 'ISMP-15', 'ISMP-16', 'ISMP-19']
        else:
            linked_acts = ['ISMP-03', 'ISMP-14', 'ISMP-15', 'ISMP-16', 'ISMP-19', 'ISMP-20']

        trace_matrix.append({
            'req_id': req_id,
            'source_id': source_id,
            'category': cat,
            'ismp_activities': linked_acts,
            'target_deliverables': ['정보시스템 요건 기술서 (최종 확정)', '제안요청서 (RFP)'],
            'verification_method': _strip_dots(req.get('verification') or '요구사항 검토 및 인수시험 연결 필요'),
        })

        blob = f"{title} {req.get('definition', '')}".lower()
        if any(k in blob for k in ('상용sw', '패키지', '솔루션', '분리발주', '직접구매', 'dbms', 'was', 'apm')):
            split_procurement_candidates.append({
                'req_id': req_id,
                'item_name': title[:80],
                'evaluation_activity': 'ISMP-17',
                'status': 'DIRECT_PURCHASE_EVALUATION_REQUIRED',
            })

    optional_executed = bool(project_profile.get('include_ismp_benchmarking', False))
    optional_omit_reason = str(
        project_profile.get('ismp_benchmarking_omit_reason')
        or '기존 시스템 재구축으로 사전 준비도 충족, 선택 활동 미수행 사유 기록'
    )

    activities_plan: list[dict[str, Any]] = []
    for act in catalog['ismp_activities']:
        aid = act['id']
        if act.get('no_standalone_deliverable'):
            exec_mode = 'TRACE_RECORD_ONLY'
            doc_required = False
        elif act.get('optional'):
            exec_mode = 'EXECUTED' if optional_executed else 'OPTIONAL_OMITTED'
            doc_required = optional_executed
        else:
            exec_mode = 'MANDATORY'
            doc_required = True
        activities_plan.append({
            'activity_id': aid,
            'phase_id': act['phase_id'],
            'phase_name': _strip_dots(act['phase_name']),
            'name': _strip_dots(act['name']),
            'execution_mode': exec_mode,
            'standalone_document_required': doc_required,
            'deliverable_title': _strip_dots(act['deliverable_title']),
            'verification_criteria': _strip_dots(act['verification_criteria']),
            'omit_reason': '' if doc_required or act.get('no_standalone_deliverable') else _strip_dots(optional_omit_reason),
            'cloud_dr_impact': bool(act.get('cloud_dr_impact', False)),
        })

    reconciliation = rfp_data.get('requirement_reconciliation') or {
        'reconciled': True,
        'summary_count': len(raw_reqs),
        'detail_count': len(raw_reqs),
    }

    return _clean_nested({
        'schema': 'apex-nia-ismp-requirements-v1',
        'project_name': classification['project_name'],
        'classification': classification,
        'rfp_source_name': rfp_data.get('source_name', 'project_profile'),
        'requirement_count': len(raw_reqs),
        'requirement_reconciliation': reconciliation,
        'requirements_by_category': categorized,
        'activities_plan': activities_plan,
        'traceability_matrix': trace_matrix,
        'split_procurement_candidates': split_procurement_candidates,
        'cloud_and_dr_checkpoints': {
            'revision': '2025.12 제9판 일부개정',
            'cloud_priority_order': list(CLOUD_PRIORITY_ORDER),
            'ismp_12_architecture_cloud_native_check': True,
            'ismp_16_private_cloud_digital_service_check': True,
            'dr_transition_included': True,
        },
    })


def _extract_bundle_cost_checks(bundle: dict[str, Any]) -> dict[str, Any]:
    """Validate total build cost reconciliation and build/ops separation."""
    total_build = bundle.get('total_build_cost_krw')
    initiatives = bundle.get('initiatives') or []
    ops_cost = bundle.get('ops_cost_krw')
    ops_included = bool(bundle.get('ops_cost_included_in_build_cost', False))
    if total_build is None and 'cost_scope_separation' in bundle:
        sep = bundle['cost_scope_separation']
        total_build = sep.get('total_build_cost_krw')
        ops_cost = sep.get('ops_cost_krw')

    init_sum = None
    if initiatives and all(isinstance(x, dict) and x.get('build_cost_krw') is not None for x in initiatives):
        init_sum = sum(int(x['build_cost_krw']) for x in initiatives)

    reconciled = (
        total_build is not None
        and init_sum is not None
        and int(total_build) == int(init_sum)
        and not ops_included
    )
    return {
        'total_build_cost_krw': total_build,
        'initiatives_cost_sum_krw': init_sum,
        'ops_cost_krw': ops_cost,
        'ops_cost_included_in_build_cost': ops_included,
        'reconciled': reconciled,
    }


def audit_review(
    deliverable_bundle: dict[str, Any],
    project_profile: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Audit deliverable bundle against LOC-01 ISP-R01..ISP-R12 + 2025.12 cloud/DR & <20억 rules."""
    if not isinstance(deliverable_bundle, dict):
        raise TypeError('deliverable_bundle must be a dict')

    catalog = load_methodology_catalog()
    checklist = catalog['isp_review_checklist']
    profile = dict(project_profile or deliverable_bundle.get('project_profile') or {})
    classification = classify_methodology(profile) if profile else None

    evidence_map = deliverable_bundle.get('review_evidence') or {}
    initiatives = deliverable_bundle.get('initiatives') or []
    goals = set(deliverable_bundle.get('business_goals') or [])
    orphan_initiatives = [
        str(x.get('id') or x.get('name') or 'UNKNOWN')
        for x in initiatives
        if isinstance(x, dict) and not (x.get('goal_ids') or x.get('goal_id'))
    ]
    if goals and initiatives:
        for x in initiatives:
            if isinstance(x, dict):
                gids = set(x.get('goal_ids') or ([x['goal_id']] if x.get('goal_id') else []))
                if gids and not gids.intersection(goals):
                    iid = str(x.get('id') or x.get('name') or 'UNKNOWN')
                    if iid not in orphan_initiatives:
                        orphan_initiatives.append(iid)

    cloud_rev = deliverable_bundle.get('cloud_first_review') or {}
    dpg_only_legacy = bool(deliverable_bundle.get('dpg_only_review')) or bool(cloud_rev.get('dpg_only'))
    cloud_reviewed = bool(cloud_rev.get('cloud_priority_evaluated')) and bool(
        cloud_rev.get('cloud_native_reviewed') or cloud_rev.get('infeasible_reason')
    )
    dr_reviewed = bool(cloud_rev.get('dr_integration_reviewed'))
    cost_check = _extract_bundle_cost_checks(deliverable_bundle)
    tta_check = deliverable_bundle.get('tta_hw_sizing') or {}

    results: list[dict[str, Any]] = []
    for item in checklist:
        rid = item['id']
        ev = evidence_map.get(rid) if isinstance(evidence_map, dict) else None
        status = PENDING_REVIEW_STATUS
        finding = '검토 증빙 미제출 (자동 합격 불가)'

        if rid == 'ISP-R02':
            if initiatives and not orphan_initiatives and (goals or all(x.get('goal_id') or x.get('goal_ids') for x in initiatives if isinstance(x, dict))):
                status = 'PASS'
                finding = '모든 이행과제가 사업목표와 일관성 있게 연결됨'
            elif orphan_initiatives:
                status = 'FAIL'
                finding = f'목표 미연결 고아 이행과제 발견: {", ".join(orphan_initiatives)}'
            elif ev and ev.get('verified'):
                status = 'PASS'
                finding = _strip_dots(ev.get('evidence', '목표-과제 매핑 확인'))
        elif rid == 'ISP-R10':
            if dpg_only_legacy and not cloud_reviewed:
                status = 'FAIL'
                finding = '2025.12 제9판 일부개정에 따라 DPG 기본원칙 단독 검토는 불허되며 클라우드 기술 우선 적용 및 클라우드 네이티브 검토가 필수임'
            elif cloud_reviewed and dr_reviewed:
                status = 'PASS'
                finding = '민간클라우드 우선 검토, 클라우드 네이티브 전환 및 DR 연계 검토 완료'
            elif cloud_reviewed and not dr_reviewed:
                status = 'FAIL'
                finding = '클라우드 전환 검토는 존재하나 재해복구(DR) 연계 검토가 누락됨'
            elif cloud_rev:
                status = 'FAIL'
                finding = '클라우드 우선순위(민간->공공->자체->장비) 또는 적용 불가 사유가 불충분함'
        elif rid == 'ISP-R11':
            if cost_check['ops_cost_included_in_build_cost']:
                status = 'FAIL'
                finding = '총구축비에 운영유지관리비가 혼입됨 (LOC-01 p70 구축비/운영비 분리 원칙 위반)'
            elif cost_check['reconciled']:
                status = 'PASS'
                finding = f"총구축비 {int(cost_check['total_build_cost_krw']):,}원과 이행과제 합계 일치 및 운영비 분리 확인"
            elif cost_check['total_build_cost_krw'] is not None and cost_check['initiatives_cost_sum_krw'] is not None:
                status = 'FAIL'
                finding = (
                    f"총구축비({cost_check['total_build_cost_krw']:,}원)와 "
                    f"이행과제 합계({cost_check['initiatives_cost_sum_krw']:,}원) 불일치"
                )
        elif rid == 'ISP-R12':
            if tta_check.get('verified') and tta_check.get('tta_version'):
                status = 'PASS'
                finding = f"TTA 하드웨어 규모산정 지침({tta_check['tta_version']}) 준수 확인"
            elif ev and ev.get('verified'):
                status = 'PASS'
                finding = _strip_dots(ev.get('evidence', 'HW 용량산정 확인'))
        else:
            if isinstance(ev, dict) and ev.get('verified') and ev.get('evidence'):
                status = 'PASS'
                finding = _strip_dots(ev['evidence'])
            elif isinstance(ev, dict) and ev.get('failed'):
                status = 'FAIL'
                finding = _strip_dots(ev.get('reason') or '검토 기준 미충족')

        results.append({
            'id': rid,
            'area': _strip_dots(item['area']),
            'item': _strip_dots(item['item']),
            'status': status,
            'finding': finding,
            'revision_2025_12_updated': bool(item.get('revision_2025_12_updated')),
            'source_loc': item['source_loc'],
        })

    pass_count = sum(1 for r in results if r['status'] == 'PASS')
    fail_count = sum(1 for r in results if r['status'] == 'FAIL')
    pending_count = sum(1 for r in results if r['status'] == PENDING_REVIEW_STATUS)

    conditional_review_required = bool(
        classification and classification['review_status'] == 'CONDITIONAL_REVIEW_REQUIRED'
    )
    if fail_count > 0:
        overall_verdict = 'CORRECTION_REQUIRED'
    elif conditional_review_required:
        overall_verdict = 'CONDITIONAL_REVIEW_REQUIRED'
    elif pending_count > 0:
        overall_verdict = 'PENDING_HUMAN_REVIEW'
    else:
        overall_verdict = 'REVIEW_READY'

    return _clean_nested({
        'schema': 'apex-nia-isp-review-audit-v1',
        'revision_2025_12': catalog['revision_2025_12']['effective_date'],
        'overall_verdict': overall_verdict,
        'conditional_review_required': conditional_review_required,
        'classification': classification,
        'summary': {
            'total_items': len(results),
            'pass_count': pass_count,
            'fail_count': fail_count,
            'pending_count': pending_count,
        },
        'orphan_initiatives': orphan_initiatives,
        'cost_reconciliation': cost_check,
        'items': results,
    })


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog='apex97_isp_ismp_methodology.py',
        description='NIA ISP/ISMP Methodology Engine (LOC-01 9th edition 2025.12)',
    )
    sub = parser.add_subparsers(dest='action', required=True)

    p_cls = sub.add_parser('classify', help='Classify ISP vs ISMP and check <20억 conditional review')
    p_cls.add_argument('--profile', required=True, help='Path to project_profile JSON')

    p_grp = sub.add_parser('graph', help='Build ISP or ISMP activity DAG')
    p_grp.add_argument('--type', default='ISP', choices=['ISP', 'ISMP', 'ISP_ISMP', 'BOTH'])
    p_grp.add_argument('--no-cloud-first', action='store_true')

    p_isp = sub.add_parser('isp', help='Derive ISP deliverables from project_profile JSON')
    p_isp.add_argument('--profile', required=True)

    p_ismp = sub.add_parser('ismp', help='Derive ISMP requirements from profile + optional rfp_analysis JSON')
    p_ismp.add_argument('--profile', required=True)
    p_ismp.add_argument('--rfp-json', default=None)

    p_rev = sub.add_parser('final-review', help='Audit ISP-R01..ISP-R12 review checklist')
    p_rev.add_argument('--bundle', required=True)
    p_rev.add_argument('--profile', default=None)

    args = parser.parse_args(argv)
    if args.action == 'classify':
        prof = json.loads(Path(args.profile).read_text(encoding='utf-8-sig'))
        res = classify_methodology(prof)
    elif args.action == 'graph':
        res = build_activity_graph(args.type, include_cloud_first=not args.no_cloud_first)
    elif args.action == 'isp':
        prof = json.loads(Path(args.profile).read_text(encoding='utf-8-sig'))
        res = derive_isp_deliverables(prof)
    elif args.action == 'ismp':
        prof = json.loads(Path(args.profile).read_text(encoding='utf-8-sig'))
        rfp = json.loads(Path(args.rfp_json).read_text(encoding='utf-8-sig')) if args.rfp_json else None
        res = derive_ismp_requirements(prof, rfp)
    else:
        bundle = json.loads(Path(args.bundle).read_text(encoding='utf-8-sig'))
        prof = json.loads(Path(args.profile).read_text(encoding='utf-8-sig')) if args.profile else None
        res = audit_review(bundle, prof)

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
