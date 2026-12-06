"""APEX V7.1.0 NIA Public Lifecycle Engine (`apex98_public_lifecycle.py`).

Implements LOC-03 (전자정부지원사업 사업관리매뉴얼 V6.0, 2022.4) 6-stage,
36-process lifecycle management (PM.A01..PM.F03), stakeholder RACI matrix,
evidence-gated state transitions, immutable frozen baselines, and STALE
cascade change impact propagation across WBS -> deliverables -> inspection ->
cost -> schedule, plus LOC-03 Appendix 1-4 standard deliverable inventory.

CRITICAL NAMESPACE:
- Uses PM.A01..PM.F03 exclusively (never bare D01..D12) so PM.D01 never
  collides with design profile IDs D01..D144.

Offline-only (zero network calls), LF line endings, UTF-8 without BOM, zero middle dots.
"""
from __future__ import annotations

import argparse
import copy
import datetime as _dt
import json
import re
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, stable
from apex75_consulting_intel import build_initiative_dag

__all__ = [
    'NAMESPACE_PREFIX',
    'STALE_CASCADE_ORDER',
    'STATUS_ENUM',
    'BaselineImmutableError',
    'LifecycleTransitionError',
    'FrozenDict',
    'load_lifecycle_catalog',
    'select_processes',
    'build_raci',
    'transition',
    'freeze_baseline',
    'verify_baseline_integrity',
    'impact_change',
    'main',
]

NAMESPACE_PREFIX = 'PM.'
STALE_CASCADE_ORDER: tuple[str, ...] = (
    'wbs',
    'deliverables',
    'inspection',
    'cost',
    'schedule',
)
STATUS_ENUM: tuple[str, ...] = (
    'NOT_STARTED',
    'DRAFT',
    'SUBMITTED',
    'UNDER_REVIEW',
    'CORRECTION_REQUIRED',
    'APPROVED',
    'SUPERSEDED',
    'CANCELLED',
    'BLOCKED',
)
_OWNER_OR_AUDITOR_GATES: frozenset[str] = frozenset({
    'PM.A02', 'PM.A05', 'PM.B04', 'PM.C06', 'PM.C08', 'PM.D03',
    'PM.D04', 'PM.D05', 'PM.E01', 'PM.E02', 'PM.F02', 'PM.F03',
})


class BaselineImmutableError(TypeError, ValueError):
    """Raised on any attempt to mutate or tamper with a frozen lifecycle baseline."""


class LifecycleTransitionError(ValueError):
    """Raised when a lifecycle state transition violates gating or authority rules."""


class FrozenDict(dict):
    """Read-only dict subclass (JSON-serializable) that rejects in-place mutations."""

    def _reject(self, *_: Any, **__: Any) -> Any:
        raise BaselineImmutableError('frozen baseline cannot be mutated in place; use impact_change()')

    __setitem__ = _reject
    __delitem__ = _reject
    clear = _reject
    pop = _reject
    popitem = _reject
    setdefault = _reject
    update = _reject

    def __ior__(self, other: Any) -> Any:
        raise BaselineImmutableError('frozen baseline cannot be mutated in place; use impact_change()')


def _freeze_value(val: Any) -> Any:
    if isinstance(val, FrozenDict):
        return val
    if isinstance(val, dict):
        return FrozenDict({k: _freeze_value(v) for k, v in val.items()})
    if isinstance(val, (list, tuple)):
        return tuple(_freeze_value(x) for x in val)
    return copy.deepcopy(val)


def _unfreeze_value(val: Any) -> Any:
    if isinstance(val, dict):
        return {k: _unfreeze_value(v) for k, v in val.items()}
    if isinstance(val, (list, tuple)):
        return [_unfreeze_value(x) for x in val]
    return copy.deepcopy(val)


def _strip_dots(text: Any) -> str:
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
    return Path(__file__).resolve().parent.parent / 'references' / 'nia-lifecycle-processes.json'


def load_lifecycle_catalog() -> dict[str, Any]:
    """Load `nia-lifecycle-processes.json` and assert PM.* namespace safety."""
    p = _catalog_path()
    if not p.is_file():
        raise FileNotFoundError(f'NIA lifecycle catalog missing: {p}')
    data = json.loads(p.read_text(encoding='utf-8'))
    for proc in data.get('processes', []):
        pid = str(proc.get('id', ''))
        if not re.fullmatch(r'PM\.[A-F]\d{2}', pid):
            raise ValueError(f'invalid process namespace {pid!r}; expected PM.<A-F><NN>')
    return data


def _normalize_project_type(project_type: str) -> tuple[str, bool]:
    pt = str(project_type or '').upper().strip()
    alias_map = {
        'SI': 'SI_BUILD',
        'SI_BUILD': 'SI_BUILD',
        'DR': 'SI_BUILD',
        'ISP': 'ISP_ISMP',
        'ISMP': 'ISP_ISMP',
        'ISP_ISMP': 'ISP_ISMP',
        'ITO': 'MAINTENANCE_ITO',
        'MAINTENANCE': 'MAINTENANCE_ITO',
        'MAINTENANCE_ITO': 'MAINTENANCE_ITO',
        'AI': 'PUBLIC_AI',
        'PUBLIC_AI': 'PUBLIC_AI',
        'PMO': 'PMO',
        'PRIVATE': 'NON_NIA',
        'COMMERCIAL': 'NON_NIA',
        'NON_NIA': 'NON_NIA',
    }
    if pt not in alias_map:
        raise ValueError(f'unsupported project_type: {project_type!r}')
    norm_pt = alias_map[pt]
    return norm_pt, (norm_pt != 'NON_NIA')


def _normalize_scale(scale: Any) -> dict[str, Any]:
    if scale is None:
        return {'label': 'UNSPECIFIED', 'budget_krw': None, 'audit_likely': None}
    if isinstance(scale, (int, float)):
        krw = int(scale)
        lbl = 'SMALL' if krw < 2_000_000_000 else ('MEDIUM' if krw < 5_000_000_000 else 'LARGE')
        return {'label': lbl, 'budget_krw': krw, 'audit_likely': krw >= 5_000_000_000}
    if isinstance(scale, dict):
        krw = scale.get('budget_krw') or scale.get('total_build_cost_krw')
        lbl = str(scale.get('label') or '').upper().strip()
        if not lbl and isinstance(krw, (int, float)):
            lbl = 'SMALL' if krw < 2_000_000_000 else ('MEDIUM' if krw < 5_000_000_000 else 'LARGE')
        return {
            'label': lbl or 'UNSPECIFIED',
            'budget_krw': int(krw) if isinstance(krw, (int, float)) else None,
            'audit_likely': scale.get('requires_audit'),
        }
    s = str(scale).upper().strip()
    if s in ('SMALL', '소규모'):
        return {'label': 'SMALL', 'budget_krw': None, 'audit_likely': False}
    if s in ('MEDIUM', '중규모'):
        return {'label': 'MEDIUM', 'budget_krw': None, 'audit_likely': None}
    if s in ('LARGE', '대규모'):
        return {'label': 'LARGE', 'budget_krw': None, 'audit_likely': True}
    return {'label': s, 'budget_krw': None, 'audit_likely': None}


def select_processes(
    project_type: str,
    contract_type: str | None = None,
    scale: str | dict[str, Any] | int | float | None = None,
) -> dict[str, Any]:
    """Select applicable PM.A01..PM.F03 processes, F00 continuous track, and Appendix 1-4 deliverables."""
    norm_pt, is_nia_public = _normalize_project_type(project_type)
    ctype = str(contract_type or 'GENERAL_COMPETITIVE').upper().strip()
    scale_info = _normalize_scale(scale)
    catalog = load_lifecycle_catalog()

    selected: list[dict[str, Any]] = []
    excluded: list[dict[str, Any]] = []
    dag_items: list[dict[str, Any]] = []

    for proc in catalog['processes']:
        pid = proc['id']
        if not is_nia_public:
            status = 'OPTIONAL_NON_NIA'
            reason = '비공공/민간 사업으로 NIA 전자정부 사업관리 절차를 강제하지 않음'
        else:
            applicable = norm_pt in proc.get('applicable_project_types', [])
            status = 'REQUIRED' if applicable else 'NOT_APPLICABLE'
            reason = '' if applicable else f'사업유형({norm_pt})의 표준 필수 대상 범위 외'

            # Contract & scale tailoring rules (never silent N/A)
            if pid == 'PM.F03':
                if ctype in ('DELEGATED', '위임발주'):
                    status = 'REQUIRED'
                    reason = '위임발주 계약 유형에 따라 필수 적용'
                else:
                    status = 'CONDITIONAL'
                    reason = f'계약유형({ctype})상 위임발주 해당 시 적용'
            elif pid == 'PM.D05':
                if ctype in ('SUBCONTRACT_ALLOWED', '하도급'):
                    status = 'REQUIRED'
                    reason = '하도급 허용 계약으로 하도급 관리 필수'
                elif status == 'REQUIRED':
                    status = 'CONDITIONAL'
                    reason = '하도급 발생 또는 승인 요청 시 적용'
            elif pid == 'PM.C09':
                if scale_info['label'] == 'LARGE' or ctype in ('NEGOTIATION', '협상'):
                    status = 'CONDITIONAL'
                    reason = '대규모/협상계약 등 제안서 보상 대상 요건 충족 시 적용'
                else:
                    status = 'NOT_APPLICABLE'
                    reason = f'규모({scale_info["label"]}) 및 계약유형({ctype})상 제안서 보상 비대상'
            elif pid == 'PM.F02':
                if scale_info.get('audit_likely') is True or norm_pt == 'SI_BUILD':
                    status = 'CONDITIONAL' if scale_info.get('audit_likely') is None else 'REQUIRED'
                    reason = '현행 전자정부법/감리기준상 감리 대상성 확인 후 적용'
                elif norm_pt == 'ISP_ISMP':
                    status = 'NOT_APPLICABLE'
                    reason = 'ISP/ISMP 수립 단계는 감리법상 구축 감리 의무 대상이 아님 (사전검토 별도)'

        row = {
            'process_id': pid,
            'stage_group': proc['stage_group'],
            'stage_code': proc['stage_code'],
            'name': _strip_dots(proc['name']),
            'printed_page': proc['printed_page'],
            'continuous_track': bool(proc['continuous_track']),
            'selection_status': status,
            'justification': reason or '전자정부지원사업 표준 생애주기 필수 프로세스',
            'depends_on': list(proc.get('depends_on', [])),
            'inputs': [_strip_dots(x) for x in proc.get('inputs', [])],
            'outputs': [_strip_dots(x) for x in proc.get('outputs', [])],
            'approval_gate': _strip_dots(proc.get('approval_gate', '')),
            'state': {
                'process_id': pid,
                'status': 'NOT_STARTED',
                'actual_pct': 0.0,
                'mode': 'PLAN_BASELINE_ONLY',
                'evidence_ids': [],
            },
        }
        if status in ('REQUIRED', 'CONDITIONAL', 'OPTIONAL_NON_NIA'):
            selected.append(row)
        else:
            excluded.append(row)

    selected_ids = {r['process_id'] for r in selected}
    for r in selected:
        deps = [d for d in r['depends_on'] if d in selected_ids]
        dag_items.append({
            'id': r['process_id'],
            'name': r['name'],
            'depends_on': deps,
            'duration_weeks': 2,
        })
    dag = build_initiative_dag(dag_items) if dag_items else {'topological_order': [], 'waves': {}}

    std_deliverables = [
        {
            **d,
            'status': 'PLAN_BASELINE_ONLY',
            'selected': d['process_id'] in selected_ids,
        }
        for d in catalog['standard_deliverable_inventory']
        if d['process_id'] in selected_ids
    ]

    return _clean_nested({
        'schema': 'apex-nia-lifecycle-selection-v1',
        'catalog_version': catalog['version'],
        'namespace_prefix': NAMESPACE_PREFIX,
        'project_type': norm_pt,
        'is_nia_public_mandate': is_nia_public,
        'contract_type': ctype,
        'scale': scale_info,
        'mode': 'PLAN_BASELINE_ONLY',
        'total_catalog_processes': len(catalog['processes']),
        'selected_count': len(selected),
        'excluded_count': len(excluded),
        'continuous_f00_processes': [r['process_id'] for r in selected if r['continuous_track']],
        'selected_processes': selected,
        'excluded_processes': excluded,
        'topological_order': list(dag['topological_order']),
        'appendix_inventory': catalog['appendix_inventory'],
        'standard_deliverables': std_deliverables,
    })


def build_raci(
    selected_processes: dict[str, Any] | list[dict[str, Any]] | list[str],
    stakeholders: dict[str, Any] | list[str] | None = None,
) -> dict[str, Any]:
    """Build RACI matrix across NIA public stakeholders, supporting multi-role & conflict checks."""
    catalog = load_lifecycle_catalog()
    proc_by_id = {p['id']: p for p in catalog['processes']}
    default_roles = [r['role_id'] for r in catalog['stakeholder_roles']]

    if isinstance(selected_processes, dict):
        raw_list = selected_processes.get('selected_processes', [])
    elif isinstance(selected_processes, (list, tuple)):
        raw_list = list(selected_processes)
    else:
        raise TypeError('selected_processes must be select_processes() output or a list')

    pids: list[str] = []
    for item in raw_list:
        if isinstance(item, str):
            pid = item.strip()
        elif isinstance(item, dict):
            pid = str(item.get('process_id') or item.get('id') or '').strip()
        else:
            raise TypeError(f'invalid process entry: {item!r}')
        if pid not in proc_by_id:
            raise ValueError(f'unknown lifecycle process_id: {pid!r}')
        if pid not in pids:
            pids.append(pid)

    role_assignments: dict[str, Any] = {}
    multi_role_entities: dict[str, list[str]] = {}
    if isinstance(stakeholders, dict):
        role_assignments = dict(stakeholders.get('role_assignments') or stakeholders)
        active_roles = list(dict.fromkeys(list(default_roles) + [
            k for k in role_assignments.keys() if k not in ('joint_venture', 'multi_agency', 'delegated_procurement')
        ]))
        entity_roles: dict[str, list[str]] = {}
        for role_k, org_v in role_assignments.items():
            if role_k in ('joint_venture', 'multi_agency', 'delegated_procurement'):
                continue
            orgs = org_v if isinstance(org_v, (list, tuple)) else [org_v]
            for org in orgs:
                oname = str(org or '').strip()
                if oname:
                    entity_roles.setdefault(oname, []).append(role_k)
        multi_role_entities = {k: v for k, v in entity_roles.items() if len(v) > 1}
    elif isinstance(stakeholders, (list, tuple)):
        active_roles = [str(s) for s in stakeholders]
    else:
        active_roles = list(default_roles)

    role_conflicts: list[dict[str, str]] = []
    for org, roles in multi_role_entities.items():
        if 'CONTRACTOR' in roles and 'AUDIT_FIRM' in roles:
            role_conflicts.append({
                'entity': org,
                'conflict_type': 'AUDITOR_INDEPENDENCE_VIOLATION',
                'detail': '동일 기관이 수행사업자(CONTRACTOR)와 독립 감리법인(AUDIT_FIRM)을 겸임할 수 없음',
            })
        if 'CONTRACTOR' in roles and 'CONTRACTING_AGENCY' in roles:
            role_conflicts.append({
                'entity': org,
                'conflict_type': 'OWNER_CONTRACTOR_CONFLICT',
                'detail': '동일 기관이 발주기관과 수행사업자 역할을 동시에 맡을 수 없음',
            })

    matrix: list[dict[str, Any]] = []
    for pid in pids:
        p = proc_by_id[pid]
        base_raci = dict(p['default_raci'])
        row_raci = {role: base_raci.get(role, 'I') for role in active_roles}
        has_a = 'A' in row_raci.values()
        has_r = 'R' in row_raci.values()
        matrix.append({
            'process_id': pid,
            'process_name': _strip_dots(p['name']),
            'stage_code': p['stage_code'],
            'continuous_track': bool(p['continuous_track']),
            'raci': row_raci,
            'valid_accountability': has_a and has_r,
            'assigned_organizations': role_assignments if role_assignments else None,
        })

    return _clean_nested({
        'schema': 'apex-nia-lifecycle-raci-v1',
        'process_count': len(matrix),
        'roles': active_roles,
        'role_assignments': role_assignments,
        'multi_role_entities': multi_role_entities,
        'role_conflicts': role_conflicts,
        'has_conflicts': bool(role_conflicts),
        'matrix': matrix,
    })


def transition(
    process_state: dict[str, Any],
    target_status: str,
    actor: str | None = None,
    evidence_ids: list[str] | None = None,
) -> dict[str, Any]:
    """Perform an evidence-gated, non-mutating lifecycle state transition."""
    if not isinstance(process_state, dict):
        raise TypeError('process_state must be a dict')

    target = str(target_status or '').upper().strip()
    if target not in STATUS_ENUM:
        raise LifecycleTransitionError(f'invalid target_status: {target_status!r}')

    catalog = load_lifecycle_catalog()
    allowed_map = catalog['allowed_transitions']
    current = str(process_state.get('status') or 'NOT_STARTED').upper().strip()
    if current not in allowed_map:
        raise LifecycleTransitionError(f'invalid current status: {current!r}')

    if target not in allowed_map[current]:
        raise LifecycleTransitionError(
            f'illegal transition {current} -> {target}; allowed: {allowed_map[current]}'
        )

    ev_list = [str(e).strip() for e in (evidence_ids or []) if str(e).strip()]
    if target in catalog['evidence_gated_targets'] and not ev_list:
        raise LifecycleTransitionError(
            f'transition {current} -> {target} requires non-empty evidence_ids'
        )

    pid = str(process_state.get('process_id') or '')
    actor_str = str(actor or '').strip()
    if target == 'APPROVED':
        if not actor_str:
            raise LifecycleTransitionError('APPROVED transition requires explicit human approver actor')
        actor_upper = actor_str.upper()
        if pid in _OWNER_OR_AUDITOR_GATES and (
            'CONTRACTOR' in actor_upper or '수행사업자' in actor_str or 'VENDOR' in actor_upper
        ):
            raise LifecycleTransitionError(
                f'role conflict: contractor actor {actor_str!r} cannot approve gate {pid}'
            )

    new_state = _unfreeze_value(process_state)
    history = list(new_state.get('transition_history') or [])
    history.append({
        'from': current,
        'to': target,
        'actor': actor_str or 'SYSTEM_UNSPECIFIED',
        'evidence_ids': ev_list,
        'timestamp': _dt.datetime.now(_dt.timezone.utc).isoformat(),
    })
    merged_ev = list(dict.fromkeys(list(new_state.get('evidence_ids') or []) + ev_list))
    new_state['status'] = target
    new_state['last_actor'] = actor_str or None
    new_state['evidence_ids'] = merged_ev
    new_state['transition_history'] = history
    return _clean_nested(new_state)


def _baseline_hash_payload(plan_dict: dict[str, Any]) -> dict[str, Any]:
    """Canonical subset hashed for baseline integrity verification."""
    return {
        'baseline_id': plan_dict.get('baseline_id'),
        'version': plan_dict.get('version'),
        'approver': plan_dict.get('approver'),
        'processes': plan_dict.get('processes', []),
        'wbs': plan_dict.get('wbs', []),
        'deliverables': plan_dict.get('deliverables', []),
        'inspection': plan_dict.get('inspection', []),
        'cost': plan_dict.get('cost', []),
        'schedule': plan_dict.get('schedule', []),
    }


def _compute_baseline_hash(plan_dict: dict[str, Any]) -> str:
    canonical = json.dumps(_baseline_hash_payload(plan_dict), ensure_ascii=False, sort_keys=True)
    return stable(canonical)


def verify_baseline_integrity(baseline_plan: dict[str, Any]) -> bool:
    """Verify frozen flag and SHA-256 baseline_hash; raise BaselineImmutableError on tampering."""
    if not isinstance(baseline_plan, dict) or not baseline_plan.get('frozen'):
        raise BaselineImmutableError('baseline_plan must be a frozen baseline snapshot')
    expected = str(baseline_plan.get('baseline_hash') or '')
    actual = _compute_baseline_hash(_unfreeze_value(baseline_plan))
    if not expected or expected != actual:
        raise BaselineImmutableError(
            f'baseline integrity check failed (hash mismatch: expected={expected}, actual={actual})'
        )
    return True


def freeze_baseline(
    lifecycle_plan: dict[str, Any],
    baseline_id: str,
    approver: str | None = None,
) -> FrozenDict:
    """Create an immutable, SHA-256 sealed baseline snapshot (never mutates input)."""
    if not isinstance(lifecycle_plan, dict):
        raise TypeError('lifecycle_plan must be a dict')
    if lifecycle_plan.get('frozen'):
        raise BaselineImmutableError(
            'cannot re-freeze an already frozen baseline in place; use impact_change() for new revisions'
        )
    bid = str(baseline_id or '').strip()
    if not bid:
        raise ValueError('baseline_id is required')
    app = str(approver or '').strip()
    if not app:
        raise ValueError('approver is required to freeze a baseline (no auto-approval)')

    raw = _clean_nested(_unfreeze_value(lifecycle_plan))
    snapshot: dict[str, Any] = {
        'schema': 'apex-nia-frozen-baseline-v1',
        'baseline_id': bid,
        'version': int(raw.get('version') or 1),
        'frozen': True,
        'immutable': True,
        'approver': app,
        'frozen_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'project_type': raw.get('project_type', 'SI_BUILD'),
        'mode': raw.get('mode', 'PLAN_BASELINE_ONLY'),
        'processes': list(raw.get('processes') or raw.get('selected_processes') or []),
        'wbs': list(raw.get('wbs') or raw.get('wbs_items') or []),
        'deliverables': list(raw.get('deliverables') or raw.get('standard_deliverables') or []),
        'inspection': list(raw.get('inspection') or raw.get('inspection_criteria') or []),
        'cost': list(raw.get('cost') or raw.get('cost_items') or []),
        'schedule': list(raw.get('schedule') or raw.get('schedule_items') or []),
    }
    snapshot['baseline_hash'] = _compute_baseline_hash(snapshot)
    return _freeze_value(snapshot)


def _item_id(item: dict[str, Any]) -> str:
    for k in ('id', 'wbs_id', 'deliverable_id', 'inspection_id', 'cost_id', 'schedule_id', 'process_id', 'task_id'):
        if item.get(k):
            return str(item[k])
    return ''


def _collect_refs(item: dict[str, Any]) -> set[str]:
    refs: set[str] = set()
    for k in (
        'id', 'wbs_id', 'deliverable_id', 'inspection_id', 'cost_id', 'schedule_id',
        'process_id', 'task_id', 'req_id', 'parent_id',
    ):
        if item.get(k):
            refs.add(str(item[k]))
    for lk in (
        'depends_on', 'req_ids', 'wbs_ids', 'deliverable_ids', 'inspection_ids',
        'cost_ids', 'linked_ids', 'process_ids',
    ):
        vals = item.get(lk)
        if isinstance(vals, (list, tuple)):
            for v in vals:
                if v:
                    refs.add(str(v))
    return refs


def impact_change(
    baseline_plan: dict[str, Any],
    change_request: dict[str, Any],
) -> FrozenDict:
    """Trace change request through WBS -> deliverables -> inspection -> cost -> schedule with STALE cascade."""
    verify_baseline_integrity(baseline_plan)
    if not isinstance(change_request, dict):
        raise TypeError('change_request must be a dict')

    cr_id = str(change_request.get('change_id') or change_request.get('id') or '').strip()
    if not cr_id:
        raise ValueError('change_request requires change_id or id')
    reason = _strip_dots(change_request.get('reason') or change_request.get('description') or '변경요청 영향')

    seeds: set[str] = set()
    for sk in (
        'target_ids', 'affected_ids', 'affected_wbs_ids', 'affected_process_ids',
        'affected_req_ids', 'affected_deliverable_ids',
    ):
        vals = change_request.get(sk)
        if isinstance(vals, (list, tuple)):
            seeds.update(str(v) for v in vals if str(v).strip())
        elif isinstance(vals, str) and vals.strip():
            seeds.add(vals.strip())
    if not seeds:
        raise ValueError('change_request must specify at least one target_id or affected_*_ids')

    working = _unfreeze_value(baseline_plan)
    cascade_details: dict[str, list[str]] = {layer: [] for layer in STALE_CASCADE_ORDER}
    propagated_ids: set[str] = set(seeds)

    # Propagate strictly in WBS -> deliverables -> inspection -> cost -> schedule order
    for layer in STALE_CASCADE_ORDER:
        items = list(working.get(layer) or [])
        updated_items: list[dict[str, Any]] = []
        # Repeat pass within layer for intra-layer dependencies (e.g. schedule/WBS predecessors)
        layer_dirty = True
        stale_indices: set[int] = set()
        while layer_dirty:
            layer_dirty = False
            for idx, item in enumerate(items):
                if idx in stale_indices or not isinstance(item, dict):
                    continue
                refs = _collect_refs(item)
                if refs.intersection(propagated_ids):
                    stale_indices.add(idx)
                    iid = _item_id(item)
                    if iid and iid not in propagated_ids:
                        propagated_ids.add(iid)
                        layer_dirty = True
        for idx, item in enumerate(items):
            item_copy = dict(item)
            if idx in stale_indices:
                iid = _item_id(item_copy) or f'{layer}-{idx + 1}'
                item_copy['previous_status'] = item_copy.get('status', 'APPROVED')
                item_copy['status'] = 'STALE'
                item_copy['stale_reason'] = f'변경요청({cr_id}) 연쇄 영향: {reason}'
                item_copy['triggered_by'] = cr_id
                cascade_details[layer].append(iid)
            updated_items.append(item_copy)
        working[layer] = updated_items

    approver = str(change_request.get('approver') or '').strip()
    ev_ids = [str(e).strip() for e in (change_request.get('evidence_ids') or []) if str(e).strip()]
    approved_change = bool(approver and ev_ids)

    new_version = int(working.get('version') or 1) + 1
    new_snapshot: dict[str, Any] = {
        'schema': 'apex-nia-change-impact-snapshot-v1',
        'baseline_id': f"{working['baseline_id']}-R{new_version}",
        'parent_baseline_id': working['baseline_id'],
        'parent_baseline_hash': working['baseline_hash'],
        'version': new_version,
        'frozen': True,
        'immutable': True,
        'approver': approver or working['approver'],
        'approval_status': 'APPROVED_REVISION_STALE_REVERIFY' if approved_change else 'PENDING_APPROVAL',
        'frozen_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'project_type': working.get('project_type', 'SI_BUILD'),
        'mode': working.get('mode', 'PLAN_BASELINE_ONLY'),
        'change_request': {
            'change_id': cr_id,
            'reason': reason,
            'seed_ids': sorted(seeds),
            'approved': approved_change,
            'evidence_ids': ev_ids,
        },
        'stale_cascade': {
            'order': list(STALE_CASCADE_ORDER),
            'propagated_ids': sorted(propagated_ids),
            'stale_counts': {layer: len(cascade_details[layer]) for layer in STALE_CASCADE_ORDER},
            'stale_ids': cascade_details,
            'total_stale': sum(len(v) for v in cascade_details.values()),
            'reverification_required': True,
        },
        'processes': working.get('processes', []),
        'wbs': working.get('wbs', []),
        'deliverables': working.get('deliverables', []),
        'inspection': working.get('inspection', []),
        'cost': working.get('cost', []),
        'schedule': working.get('schedule', []),
    }
    new_snapshot['baseline_hash'] = _compute_baseline_hash(new_snapshot)
    return _freeze_value(new_snapshot)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog='apex98_public_lifecycle.py',
        description='NIA Public Lifecycle Engine (LOC-03 36 Processes PM.A01..PM.F03)',
    )
    sub = parser.add_subparsers(dest='action', required=True)

    p_sel = sub.add_parser('select', help='Select processes for project_type/contract_type/scale')
    p_sel.add_argument('--project-type', required=True)
    p_sel.add_argument('--contract-type', default=None)
    p_sel.add_argument('--scale', default=None)

    p_raci = sub.add_parser('raci', help='Build RACI matrix')
    p_raci.add_argument('--project-type', default='SI_BUILD')

    p_frz = sub.add_parser('freeze', help='Freeze lifecycle baseline snapshot')
    p_frz.add_argument('--plan', required=True)
    p_frz.add_argument('--baseline-id', required=True)
    p_frz.add_argument('--approver', required=True)

    p_chg = sub.add_parser('change-impact', help='Run STALE cascade impact on frozen baseline')
    p_chg.add_argument('--baseline', required=True)
    p_chg.add_argument('--change', required=True)

    args = parser.parse_args(argv)
    if args.action == 'select':
        res: Any = select_processes(args.project_type, args.contract_type, args.scale)
    elif args.action == 'raci':
        sel = select_processes(args.project_type)
        res = build_raci(sel)
    elif args.action == 'freeze':
        plan = json.loads(Path(args.plan).read_text(encoding='utf-8-sig'))
        res = freeze_baseline(plan, args.baseline_id, args.approver)
    else:
        base = json.loads(Path(args.baseline).read_text(encoding='utf-8-sig'))
        chg = json.loads(Path(args.change).read_text(encoding='utf-8-sig'))
        # Re-seal plain JSON input as frozen baseline if frozen=True and valid hash
        res = impact_change(base, chg)

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
