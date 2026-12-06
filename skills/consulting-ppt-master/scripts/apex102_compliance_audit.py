#!/usr/bin/env python3
"""APEX V7.1.0 NIA Compliance, Audit, Ops/SLA, Public AI, N13 Visual Binding & Release Gate (`apex102_compliance_audit.py`).

Implements N9 (5 audit role tracks & finding lifecycle), N12 (LAW-01 ops/SOP/SLA/DR + Public AI),
N13 (D73..D138 PPTX/offline HTML visualization binding with factual priority),
and N14 (NI01..NI48 gate check + hash-bound release gate).

Zero decorative middle dots in newly generated Korean prose.
"""
from __future__ import annotations

import datetime as _dt
import json
import sys
from copy import deepcopy
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import openpyxl

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex85_formal_doc_engine as a85
import apex86_visual_bridge as a86
import apex89_evidence_gate as a89
import apex90_scene_ir as a90
import apex92_motion_runtime as a92
import apex93_render_critic as a93

SKILL_ROOT = SCRIPTS_DIR.parent
REFERENCES_DIR = SKILL_ROOT / 'references'
DEFAULT_CONTROLS_CATALOG = REFERENCES_DIR / 'nia-compliance-controls.json'
DEFAULT_V71_PROFILES_PATH = REFERENCES_DIR / 'design-profiles-catalog-v71.json'

KST = ZoneInfo('Asia/Seoul')
MIDDLE_DOTS = ('\u00b7', '\u318d', '\u30fb')

ROLE_TRACKS: tuple[str, ...] = (
    'AUDIT_PROCUREMENT',
    'AUDITOR_WORKSPACE',
    'VENDOR_PREP',
    'OWNER_INSCTION' if False else 'OWNER_INSPECTION',
    'INTERNAL_QA',
)

FINDING_STATES: tuple[str, ...] = (
    'OPEN',
    'RESPONSE_PROPOSED',
    'CORRECTION_IN_PROGRESS',
    'RETEST_PENDING',
    'VERIFIED_CLOSED',
    'REOPENED',
    'ACCEPTED_EXCEPTION',
)

VALID_PROJECT_TYPES: tuple[str, ...] = ('SI_BUILD', 'ISP_ISMP', 'MAINTENANCE_ITO', 'PUBLIC_AI')

__all__ = [
    'ROLE_TRACKS',
    'FINDING_STATES',
    'DEFAULT_CONTROLS_CATALOG',
    'compile_control_catalog',
    'evaluate_controls',
    'advance_finding',
    'propagate_artifact_staleness',
    'build_ops_playbook',
    'evaluate_public_ai_compliance',
    'bind_visual_deliverables',
    'verify_release',
    'export_nia_domain_packages',
]


def _strip_dots(text: Any) -> str:
    s = str(text or '')
    for d in MIDDLE_DOTS:
        s = s.replace(d, ' ')
    return s


def _load_controls_catalog(path: str | Path | None = None) -> dict[str, Any]:
    p = Path(path) if path else DEFAULT_CONTROLS_CATALOG
    if not p.is_file():
        raise FileNotFoundError(f'NIA compliance controls catalog not found: {p}')
    return json.loads(p.read_text(encoding='utf-8'))


def _load_v71_profiles_map(path: str | Path | None = None) -> dict[str, dict[str, Any]]:
    p = Path(path) if path else DEFAULT_V71_PROFILES_PATH
    if not p.is_file():
        return {}
    data = json.loads(p.read_text(encoding='utf-8'))
    profiles = data.get('profiles', []) if isinstance(data, dict) else data
    out: dict[str, dict[str, Any]] = {}
    for prof in profiles:
        pid = str(prof.get('id') or prof.get('profile_id') or '').strip().upper()
        if pid:
            out[pid] = prof
    return out


def _parse_kst_dt(ts: Any) -> _dt.datetime:
    """Normalize ISO timestamp string or datetime to Asia/Seoul (KST)."""
    if isinstance(ts, _dt.datetime):
        dt = ts
    else:
        raw = str(ts or '').strip()
        if raw.endswith('Z'):
            raw = raw[:-1] + '+00:00'
        dt = _dt.datetime.fromisoformat(raw)
    if dt.tzinfo is None:
        return dt.replace(tzinfo=KST)
    return dt.astimezone(KST)


def _merge_intervals(intervals: list[tuple[_dt.datetime, _dt.datetime]]) -> list[tuple[_dt.datetime, _dt.datetime]]:
    """Merge overlapping [start, end] intervals deterministically."""
    valid = [(s, e) for s, e in intervals if e > s]
    if not valid:
        return []
    valid.sort(key=lambda pair: (pair[0], pair[1]))
    merged: list[tuple[_dt.datetime, _dt.datetime]] = [valid[0]]
    for s, e in valid[1:]:
        prev_s, prev_e = merged[-1]
        if s <= prev_e:
            merged[-1] = (prev_s, max(prev_e, e))
        else:
            merged.append((s, e))
    return merged


def _subtract_intervals(
    base: list[tuple[_dt.datetime, _dt.datetime]],
    exclusions: list[tuple[_dt.datetime, _dt.datetime]],
) -> list[tuple[_dt.datetime, _dt.datetime]]:
    """Subtract exclusion intervals from base intervals."""
    if not exclusions:
        return list(base)
    excl = _merge_intervals(exclusions)
    result: list[tuple[_dt.datetime, _dt.datetime]] = []
    for bs, be in base:
        cur_segments = [(bs, be)]
        for es, ee in excl:
            next_segments: list[tuple[_dt.datetime, _dt.datetime]] = []
            for cs, ce in cur_segments:
                if ee <= cs or es >= ce:
                    next_segments.append((cs, ce))
                else:
                    if cs < es:
                        next_segments.append((cs, es))
                    if ee < ce:
                        next_segments.append((ee, ce))
            cur_segments = next_segments
        result.extend(cur_segments)
    return result


def _td_seconds(td: _dt.timedelta) -> Decimal:
    return Decimal(td.days * 86400 + td.seconds) + (Decimal(td.microseconds) / Decimal('1000000'))


def _interval_minutes(intervals: list[tuple[_dt.datetime, _dt.datetime]]) -> Decimal:
    total_sec = Decimal('0')
    for s, e in intervals:
        total_sec += _td_seconds(e - s)
    res = total_sec / Decimal('60')
    return res.quantize(Decimal('1')) if res == res.to_integral_value() else res.normalize()


def compile_control_catalog(
    standard_kb: dict[str, Any] | list[dict[str, Any]] | None = None,
    project_type: str = 'SI_BUILD',
    *,
    ai_enabled: bool | None = None,
    catalog_path: str | Path | None = None,
) -> dict[str, Any]:
    """Compile applicable NIA compliance control catalog filtering drafts and conditional AI controls."""
    ptype = str(project_type or 'SI_BUILD').strip().upper()
    if ptype not in VALID_PROJECT_TYPES:
        raise ValueError(f'Unsupported project_type {ptype!r}; expected one of {VALID_PROJECT_TYPES}')

    base = _load_controls_catalog(catalog_path)
    use_ai = ai_enabled if ai_enabled is not None else (ptype == 'PUBLIC_AI')

    selected_controls: list[dict[str, Any]] = []
    excluded_controls: list[dict[str, Any]] = []
    for ctl in base.get('audit_controls', []):
        app_types = ctl.get('applicable_project_types') or []
        if app_types and ptype not in app_types:
            excluded_controls.append({'control_id': ctl['control_id'], 'reason': f'not applicable to {ptype}'})
            continue
        if ctl.get('conditional_flag') == 'ai_enabled' and not use_ai:
            excluded_controls.append({'control_id': ctl['control_id'], 'reason': 'ai_enabled=False'})
            continue
        selected_controls.append(deepcopy(ctl))

    kb_records: list[dict[str, Any]] = []
    if isinstance(standard_kb, dict):
        kb_records = list(standard_kb.get('records') or standard_kb.get('sources') or standard_kb.get('rules') or [])
    elif isinstance(standard_kb, list):
        kb_records = list(standard_kb)

    blocked_kb_sources: list[dict[str, Any]] = []
    active_kb_sources: list[dict[str, Any]] = []
    for rec in kb_records:
        st = str(rec.get('status') or '').upper()
        auth = str(rec.get('authority_class') or '').upper()
        if st in ('DRAFT_NOT_ENFORCED', 'HISTORICAL_REFERENCE', 'SUPERSEDED', 'BLOCKED_SOURCE_ACCESS') or auth in (
            'DRAFT_NOT_ENFORCED', 'HISTORICAL_REFERENCE', 'LEGISLATIVE_DRAFT'
        ):
            blocked_kb_sources.append({
                'source_id': rec.get('source_id') or rec.get('id'),
                'status': st or auth,
                'reason': 'Draft, superseded, or unacquired source excluded from binding controls',
            })
        else:
            active_kb_sources.append(rec)

    return {
        'schema': 'apex-nia-compiled-controls-v71',
        'project_type': ptype,
        'ai_enabled': use_ai,
        'role_tracks': base.get('role_tracks', {}),
        'finding_lifecycle': base.get('finding_lifecycle', {}),
        'controls': selected_controls,
        'excluded_controls': excluded_controls,
        'ops_stability_domains': base.get('ops_stability_domains', []),
        'public_ai_controls': base.get('public_ai_controls', []),
        'active_kb_sources': active_kb_sources,
        'blocked_kb_sources': blocked_kb_sources,
        'ni_gates': base.get('ni_gates', []),
    }


def evaluate_controls(
    project_artifacts: dict[str, Any],
    catalog: dict[str, Any] | None = None,
    role_track: str = 'VENDOR_PREP',
) -> dict[str, Any]:
    """Evaluate project artifacts under strict audit role separation and checklist provenance rules."""
    track = str(role_track or 'VENDOR_PREP').strip().upper()
    if track not in ROLE_TRACKS:
        raise ValueError(f'Invalid role_track {track!r}; expected one of {ROLE_TRACKS}')

    cat = catalog or compile_control_catalog(project_type=str(project_artifacts.get('project_type') or 'SI_BUILD'))
    track_meta = (cat.get('role_tracks') or {}).get(track, {})
    can_statutory_pass = bool(track_meta.get('can_issue_statutory_audit_pass', False))

    errors: list[str] = []
    warnings: list[str] = []

    # NIA-F14: Checklist provenance guard — cannot mark custom checklist as official NIA checklist without verified PDF SHA-256
    checklist_meta = project_artifacts.get('checklist_metadata') or {}
    if checklist_meta.get('claimed_official_nia'):
        src_sha = str(checklist_meta.get('source_pdf_sha256') or '').strip()
        ver = str(checklist_meta.get('checklist_version') or '').strip()
        if not src_sha or not ver or checklist_meta.get('unverified_mapping', False):
            errors.append(
                'NIA-F14: Custom or unverified checklist cannot be labeled as official NIA statutory checklist without verified source_pdf_sha256 and checklist_version'
            )

    # Role separation guard: VENDOR_PREP / INTERNAL_QA / AUDIT_PROCUREMENT / OWNER_INSPECTION cannot claim statutory audit PASS
    requested_claim = str(project_artifacts.get('requested_declaration') or '').upper()
    if requested_claim in ('STATUTORY_AUDIT_PASS', 'LEGAL_AUDIT_PASS') and not can_statutory_pass:
        errors.append(
            f'NIA-F12: role_track={track} is not authorized to declare {requested_claim}; requires independent AUDITOR_WORKSPACE'
        )

    provided_ev = project_artifacts.get('evidence') or {}
    artifact_hashes = dict(project_artifacts.get('artifact_hashes') or {})

    evaluations: list[dict[str, Any]] = []
    passed_count = 0
    missing_count = 0
    stale_count = 0

    for ctl in cat.get('controls', []):
        cid = ctl['control_id']
        req_items = list(ctl.get('required_evidence') or [])
        present_items: list[str] = []
        missing_items: list[str] = []
        linked_hashes: dict[str, str] = {}

        for req_k in req_items:
            ev_entry = provided_ev.get(req_k)
            if isinstance(ev_entry, dict):
                has_val = bool(ev_entry.get('path') or ev_entry.get('sha256') or ev_entry.get('verified'))
                if has_val:
                    present_items.append(req_k)
                    if ev_entry.get('sha256'):
                        linked_hashes[req_k] = str(ev_entry['sha256'])
                else:
                    missing_items.append(req_k)
            elif ev_entry:
                present_items.append(req_k)
                if req_k in artifact_hashes:
                    linked_hashes[req_k] = str(artifact_hashes[req_k])
            else:
                missing_items.append(req_k)

        if missing_items:
            ctl_status = 'EVIDENCE_MISSING'
            missing_count += 1
        elif track == 'AUDITOR_WORKSPACE' and project_artifacts.get('independent_auditor_verified'):
            ctl_status = 'AUDITOR_VERIFIED'
            passed_count += 1
        elif track in ('VENDOR_PREP', 'INTERNAL_QA', 'OWNER_INSPECTION', 'AUDIT_PROCUREMENT'):
            ctl_status = 'PREP_EVIDENCE_PRESENT_PENDING_AUDIT'
            passed_count += 1
        else:
            ctl_status = 'PENDING_AUDIT'

        evaluations.append({
            'control_id': cid,
            'domain': ctl['domain'],
            'candidate_status': ctl.get('candidate_status', 'DESIGN_CANDIDATE'),
            'status': ctl_status,
            'present_evidence': present_items,
            'missing_evidence': missing_items,
            'linked_hashes': linked_hashes,
        })

    # Validate any submitted findings for NIA-F12 (no evidence-free VERIFIED_CLOSED)
    findings_in = list(project_artifacts.get('findings') or [])
    for fnd in findings_in:
        if str(fnd.get('status') or '').upper() == 'VERIFIED_CLOSED':
            hs = fnd.get('human_signoff') or {}
            if not (hs.get('reviewer_id') and hs.get('independent_decision') == 'APPROVED' and fnd.get('retest_result') == 'PASS' and fnd.get('correction_artifacts')):
                errors.append(
                    f'NIA-F12: Finding {fnd.get("finding_id")} marked VERIFIED_CLOSED without human_signoff, retest PASS, and correction_artifacts'
                )

    if errors:
        overall_status = 'BLOCKED'
    elif missing_count > 0:
        overall_status = 'EVIDENCE_INCOMPLETE'
    elif track == 'AUDITOR_WORKSPACE' and project_artifacts.get('independent_auditor_verified'):
        overall_status = 'AUDITOR_REVIEWED'
    else:
        overall_status = 'PENDING_AUDIT'

    return {
        'schema': 'apex-nia-control-evaluation-v71',
        'passed': len(errors) == 0 and missing_count == 0,
        'status': overall_status,
        'role_track': track,
        'can_issue_statutory_audit_pass': can_statutory_pass,
        'total_controls': len(evaluations),
        'evidence_present_count': passed_count,
        'evidence_missing_count': missing_count,
        'stale_count': stale_count,
        'evaluations': evaluations,
        'warnings': warnings,
        'errors': errors,
    }


def advance_finding(
    finding: dict[str, Any],
    target_status: str,
    *,
    actor: str | None = None,
    role_track: str = 'VENDOR_PREP',
    human_signoff: dict[str, Any] | None = None,
    evidence_ids: list[str] | None = None,
    correction_artifacts: list[str] | None = None,
    retest_result: str | None = None,
    exception_rationale: str | None = None,
) -> dict[str, Any]:
    """Advance an audit finding along the N9.3 lifecycle with strict human sign-off gates."""
    cur_state = str(finding.get('status') or 'OPEN').upper()
    tgt_state = str(target_status or '').upper()
    track = str(role_track or 'VENDOR_PREP').upper()
    if tgt_state not in FINDING_STATES:
        raise ValueError(f'Invalid target finding status {tgt_state!r}')
    if track not in ROLE_TRACKS:
        raise ValueError(f'Invalid role_track {track!r}')

    cat = _load_controls_catalog()
    transitions = (cat.get('finding_lifecycle') or {}).get('transitions', {})
    allowed = transitions.get(cur_state, [])
    if tgt_state not in allowed:
        raise ValueError(f'Illegal finding transition {cur_state} -> {tgt_state}; allowed={allowed}')

    merged_ev = list(dict.fromkeys(list(finding.get('evidence_ids') or []) + list(evidence_ids or [])))
    merged_corr = list(dict.fromkeys(list(finding.get('correction_artifacts') or []) + list(correction_artifacts or [])))

    if tgt_state == 'VERIFIED_CLOSED':
        if track != 'AUDITOR_WORKSPACE':
            raise PermissionError(f'NIA-F12: role_track={track} cannot close finding to VERIFIED_CLOSED; requires AUDITOR_WORKSPACE')
        if not human_signoff or not human_signoff.get('reviewer_id') or not human_signoff.get('signed_at') or human_signoff.get('independent_decision') != 'APPROVED':
            raise PermissionError('NIA-F12: VERIFIED_CLOSED requires valid human_signoff (reviewer_id, signed_at, independent_decision=APPROVED)')
        if str(retest_result or '').upper() != 'PASS':
            raise ValueError('NIA-F12: VERIFIED_CLOSED requires retest_result="PASS"')
        if not merged_ev or not merged_corr:
            raise ValueError('NIA-F12: VERIFIED_CLOSED requires non-empty evidence_ids and correction_artifacts')

    if tgt_state == 'ACCEPTED_EXCEPTION':
        if not human_signoff or not human_signoff.get('reviewer_id') or not str(exception_rationale or '').strip():
            raise PermissionError('ACCEPTED_EXCEPTION requires human_signoff and non-empty exception_rationale')

    updated = deepcopy(finding)
    updated['status'] = tgt_state
    updated['evidence_ids'] = merged_ev
    updated['correction_artifacts'] = merged_corr
    if retest_result is not None:
        updated['retest_result'] = str(retest_result).upper()
    if human_signoff:
        updated['human_signoff'] = deepcopy(human_signoff)
    if exception_rationale:
        updated['exception_rationale'] = str(exception_rationale)
    updated['revision'] = int(updated.get('revision', 0)) + 1
    history = list(updated.get('history') or [])
    history.append({
        'from': cur_state,
        'to': tgt_state,
        'actor': actor or 'SYSTEM',
        'role_track': track,
        'at': _dt.datetime.now(KST).isoformat(),
    })
    updated['history'] = history
    return updated


def propagate_artifact_staleness(
    evaluation_report: dict[str, Any],
    updated_artifact_hashes: dict[str, str],
) -> dict[str, Any]:
    """Mark all control evaluations referencing modified artifacts as STALE (NIA-F13)."""
    res = deepcopy(evaluation_report)
    stale_count = 0
    invalidated_controls: list[str] = []

    for ev in res.get('evaluations', []):
        linked = ev.get('linked_hashes') or {}
        changed_keys: list[str] = []
        for art_key, old_hash in linked.items():
            new_hash = updated_artifact_hashes.get(art_key)
            if new_hash and new_hash != old_hash:
                changed_keys.append(art_key)
        if changed_keys:
            ev['status'] = 'STALE'
            ev['stale_reason'] = f'Source artifact hash changed: {changed_keys}'
            stale_count += 1
            invalidated_controls.append(ev['control_id'])

    res['stale_count'] = stale_count
    if stale_count > 0:
        res['status'] = 'STALE_REVALIDATION_REQUIRED'
        res['passed'] = False
        res['invalidated_controls'] = invalidated_controls
    return res


def build_ops_playbook(
    system_spec: dict[str, Any],
    sla_contract: dict[str, Any] | None = None,
    actual_metrics: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build LAW-01 ops/SOP/SLA/preventive-check/incident/backup/DR playbook with strict metric guards."""
    sys_id = str(system_spec.get('system_id') or 'SYS-01')
    sys_name = _strip_dots(system_spec.get('name') or system_spec.get('system_name') or '공공 정보시스템')
    org_name = _strip_dots(system_spec.get('owner_org') or '[확인 필요]')
    grade = str(system_spec.get('importance_grade') or 'UNCONFIRMED_GRADE')

    contract = dict(sla_contract or {})
    target_avail_str = str(contract.get('target_availability_pct') or '99.90')
    target_mttr_min = contract.get('target_mttr_minutes', 60)
    excl_maint_from_denom = bool(contract.get('exclude_planned_maintenance_from_denominator', True))

    # Build domain-specific SOP graph (never generic empty card stubs — prevents NIA-F15)
    sop_flows = list(system_spec.get('sop_procedures') or [])
    if not sop_flows:
        sop_flows = [
            {
                'sop_id': f'SOP-{sys_id}-INC',
                'title': f'{sys_name} 장애 대응 및 복구 표준절차',
                'swimlanes': ['관제담당자', '시스템운영자', '발주기관담당자', '재해복구책임자'],
                'nodes': [
                    {'id': 'N1', 'label': '장애 탐지 및 KST 시각 기록', 'lane': '관제담당자', 'type': 'start'},
                    {'id': 'N2', 'label': '영향도 및 등급 판정', 'lane': '관제담당자', 'type': 'decision'},
                    {'id': 'N3', 'label': '임시 우회 및 1차 복구', 'lane': '시스템운영자', 'type': 'action'},
                    {'id': 'N4', 'label': '발주기관 보고 및 승인', 'lane': '발주기관담당자', 'type': 'approval'},
                    {'id': 'N5', 'label': 'DR 전환 판단 분기', 'lane': '재해복구책임자', 'type': 'decision'},
                    {'id': 'N6', 'label': '원인 분석(RCA) 및 종결', 'lane': '시스템운영자', 'type': 'end'},
                ],
                'edges': [
                    {'from': 'N1', 'to': 'N2', 'condition': '탐지 완료'},
                    {'from': 'N2', 'to': 'N3', 'condition': '일반 장애'},
                    {'from': 'N2', 'to': 'N5', 'condition': '중대 장애 (RTO 임박)'},
                    {'from': 'N3', 'to': 'N4', 'condition': '복구 확인'},
                    {'from': 'N5', 'to': 'N4', 'condition': 'DR 전환 실행 또는 원복'},
                    {'from': 'N4', 'to': 'N6', 'condition': '담당자 승인 완료'},
                ],
            },
            {
                'sop_id': f'SOP-{sys_id}-CHG',
                'title': f'{sys_name} 변경 및 배포 관리 절차',
                'swimlanes': ['변경요청자', '변경검토위원회', '배포운영자'],
                'nodes': [
                    {'id': 'C1', 'label': '변경 요청 및 영향도 평가', 'lane': '변경요청자', 'type': 'start'},
                    {'id': 'C2', 'label': '사전 승인 및 롤백 계획 검증', 'lane': '변경검토위원회', 'type': 'decision'},
                    {'id': 'C3', 'label': '점검창 내 배포 실행', 'lane': '배포운영자', 'type': 'action'},
                    {'id': 'C4', 'label': '사후 검증 및 롤백 분기', 'lane': '배포운영자', 'type': 'decision'},
                    {'id': 'C5', 'label': '변경 완료 기록', 'lane': '변경검토위원회', 'type': 'end'},
                ],
                'edges': [
                    {'from': 'C1', 'to': 'C2', 'condition': '요청 접수'},
                    {'from': 'C2', 'to': 'C3', 'condition': '승인'},
                    {'from': 'C3', 'to': 'C4', 'condition': '배포 완료'},
                    {'from': 'C4', 'to': 'C5', 'condition': '정상 동작'},
                    {'from': 'C4', 'to': 'C2', 'condition': '이상 발생 시 롤백 및 재검토'},
                ],
            },
        ]

    # SLA evaluation: mandatory BASELINE_ONLY if actual_metrics is None or empty
    sla_eval: dict[str, Any]
    if not actual_metrics:
        sla_eval = {
            'status': 'BASELINE_ONLY',
            'passed': True,
            'target_availability_pct': target_avail_str,
            'target_mttr_minutes': target_mttr_min,
            'achieved_availability_pct': None,
            'achieved_mttr_minutes': None,
            'total_measurement_minutes': None,
            'valid_measurement_minutes': None,
            'effective_outage_minutes': None,
            'deduplicated_outage_intervals': [],
            'note': '실측 데이터 미제공 상태이므로 BASELINE_ONLY로 관리하며 달성률을 생성하지 않는다.',
        }
    else:
        errors: list[str] = []
        period_start_raw = actual_metrics.get('period_start')
        period_end_raw = actual_metrics.get('period_end')

        if period_start_raw and period_end_raw:
            p_start = _parse_kst_dt(period_start_raw)
            p_end = _parse_kst_dt(period_end_raw)
            raw_total_min = _interval_minutes([(p_start, p_end)]) if p_end > p_start else Decimal('0')
        else:
            p_start = None
            p_end = None
            raw_total_min = Decimal(str(actual_metrics.get('total_measurement_minutes', 0)))

        # Planned maintenance windows (only approved=True excluded)
        maint_intervals: list[tuple[_dt.datetime, _dt.datetime]] = []
        for mw in actual_metrics.get('planned_maintenance') or []:
            if not mw.get('approved', True):
                continue
            ms = _parse_kst_dt(mw['start'])
            me = _parse_kst_dt(mw['end'])
            if p_start and p_end:
                ms = max(ms, p_start)
                me = min(me, p_end)
            if me > ms:
                maint_intervals.append((ms, me))
        merged_maint = _merge_intervals(maint_intervals)
        maint_minutes = _interval_minutes(merged_maint)

        valid_minutes = raw_total_min - maint_minutes if excl_maint_from_denom else raw_total_min

        # Outage incidents: normalize to KST, clip to period, merge overlaps, subtract approved maintenance
        inc_intervals: list[tuple[_dt.datetime, _dt.datetime]] = []
        for inc in actual_metrics.get('incidents') or []:
            is_dt = _parse_kst_dt(inc['start'])
            ie_dt = _parse_kst_dt(inc['end'])
            if p_start and p_end:
                is_dt = max(is_dt, p_start)
                ie_dt = min(ie_dt, p_end)
            if ie_dt > is_dt:
                inc_intervals.append((is_dt, ie_dt))

        merged_inc = _merge_intervals(inc_intervals)
        net_inc = _subtract_intervals(merged_inc, merged_maint)
        outage_minutes = _interval_minutes(net_inc)

        if valid_minutes <= Decimal('0'):
            # NIA-F11: zero-denominator guard
            errors.append('NIA-F11: valid_measurement_minutes <= 0; cannot evaluate SLA availability')
            sla_eval = {
                'status': 'UNVERIFIED_ZERO_DENOMINATOR',
                'passed': False,
                'timezone': 'Asia/Seoul',
                'target_availability_pct': target_avail_str,
                'achieved_availability_pct': None,
                'total_measurement_minutes': str(raw_total_min),
                'valid_measurement_minutes': str(valid_minutes),
                'planned_maintenance_minutes': str(maint_minutes),
                'effective_outage_minutes': str(outage_minutes),
                'deduplicated_outage_intervals': [[s.isoformat(), e.isoformat()] for s, e in net_inc],
                'errors': errors,
            }
        else:
            clamped_outage = min(outage_minutes, valid_minutes)
            avail_pct = (((valid_minutes - clamped_outage) / valid_minutes) * Decimal('100')).quantize(
                Decimal('0.0001'), rounding=ROUND_HALF_UP
            )
            mttr_min: str | None = None
            if net_inc:
                mttr_val = (outage_minutes / Decimal(len(net_inc))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
                mttr_min = str(mttr_val)
            else:
                mttr_min = '0.00'

            target_d = Decimal(target_avail_str)
            met_target = avail_pct >= target_d
            sla_eval = {
                'status': 'SLA_MEASURED_PASS' if met_target else 'SLA_MEASURED_BREACH',
                'passed': True,
                'met_target': met_target,
                'timezone': 'Asia/Seoul',
                'target_availability_pct': target_avail_str,
                'achieved_availability_pct': str(avail_pct),
                'target_mttr_minutes': target_mttr_min,
                'achieved_mttr_minutes': mttr_min,
                'raw_incident_count': len(actual_metrics.get('incidents') or []),
                'deduplicated_interval_count': len(net_inc),
                'total_measurement_minutes': str(raw_total_min),
                'valid_measurement_minutes': str(valid_minutes),
                'planned_maintenance_minutes': str(maint_minutes),
                'effective_outage_minutes': str(outage_minutes),
                'deduplicated_outage_intervals': [[s.isoformat(), e.isoformat()] for s, e in net_inc],
                'errors': [],
            }

    # DR & Backup separation: never mark DR drill PASS without actual exercise logs
    dr_actuals = system_spec.get('dr_exercise_actuals')
    if not dr_actuals:
        dr_status = 'BASELINE_ONLY_UNVERIFIED_DRILL'
    elif dr_actuals.get('drill_executed') and dr_actuals.get('data_integrity_verified'):
        dr_status = 'DR_EXERCISE_VERIFIED'
    else:
        dr_status = 'DR_EXERCISE_INCOMPLETE'

    preventive_plan = list(system_spec.get('preventive_checks') or [
        {'check_id': 'PC-01', 'asset_type': 'SERVER_OS', 'frequency': 'MONTHLY', 'status': 'PLANNED_BASELINE'},
        {'check_id': 'PC-02', 'asset_type': 'DBMS', 'frequency': 'MONTHLY', 'status': 'PLANNED_BASELINE'},
        {'check_id': 'PC-03', 'asset_type': 'BACKUP_MEDIA', 'frequency': 'WEEKLY', 'status': 'PLANNED_BASELINE'},
    ])

    return {
        'schema': 'apex-nia-ops-playbook-v71',
        'system_inventory': {
            'system_id': sys_id,
            'system_name': sys_name,
            'owner_org': org_name,
            'importance_grade': grade,
            'dependencies': list(system_spec.get('dependencies') or []),
            'irm_submission_mode': 'LOCAL_PREP_ONLY_REQUIRES_AUTH',
        },
        'law_basis': 'LAW-01 (행정기관 및 공공기관 정보시스템 안정성 고시) 및 REG-01..04',
        'sop_flows': sop_flows,
        'sla_evaluation': sla_eval,
        'preventive_checks': preventive_plan,
        'backup_and_dr': {
            'target_rto_minutes': system_spec.get('target_rto_minutes'),
            'target_rpo_minutes': system_spec.get('target_rpo_minutes'),
            'offsite_backup_policy': system_spec.get('offsite_backup_policy') or '소산 백업 주기 및 암호화 확인 필요',
            'dr_exercise_status': dr_status,
            'dr_exercise_actuals': dr_actuals,
        },
    }


def evaluate_public_ai_compliance(
    ai_system_spec: dict[str, Any],
    source_registry: dict[str, Any] | list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Evaluate public AI governance distinguishing binding REG-12/AI-02 vs DRAFT_NOT_ENFORCED drafts."""
    cat = _load_controls_catalog()
    ai_controls = cat.get('public_ai_controls', [])

    errors: list[str] = []
    warnings: list[str] = []

    binding_checks: list[dict[str, Any]] = []
    draft_items: list[dict[str, Any]] = []

    # Check data boundary / remote LLM transfer safety
    data_cls = str(ai_system_spec.get('data_classification') or 'UNCLASSIFIED').upper()
    boundary = str(ai_system_spec.get('deployment_boundary') or 'CLOSED_NETWORK').upper()
    ext_approved = bool(ai_system_spec.get('external_transfer_approved', False))
    provider = str(ai_system_spec.get('provider') or '')

    if (boundary in ('CLOSED_NETWORK', 'NO_AI', 'AIRGAPPED') or data_cls in ('PII', 'CONFIDENTIAL', 'RESTRICTED', 'CUSTOMER_SENSITIVE')) and not ext_approved:
        if ai_system_spec.get('uses_remote_llm_api', False) or provider.lower() in ('openai_remote', 'anthropic_remote', 'gemini_remote'):
            errors.append(
                f'SECURITY_BOUNDARY_VIOLATION: data_classification={data_cls}, deployment_boundary={boundary} prohibits unapproved remote provider {provider!r}'
            )

    # Block reusing AI-02 casebook pilot projects as vendor credentials
    for cred in ai_system_spec.get('vendor_credentials') or []:
        if cred.get('from_ai02_casebook') or str(cred.get('source_type') or '').upper() == 'AI_02_CASEBOOK':
            errors.append(
                f'CASEBOOK_MISUSE_BLOCKED: AI-02 service pilot case {cred.get("case_id") or cred.get("title")!r} cannot be claimed as vendor past-performance credential'
            )

    # Check source_registry for draft items
    if source_registry:
        recs = source_registry.get('records', []) if isinstance(source_registry, dict) else list(source_registry)
        for r in recs:
            if str(r.get('status') or '').upper() == 'DRAFT_NOT_ENFORCED' or str(r.get('authority_class') or '').upper() == 'DRAFT_NOT_ENFORCED':
                draft_items.append({
                    'source_id': r.get('source_id') or r.get('id'),
                    'title': _strip_dots(r.get('title') or ''),
                    'binding_status': 'DRAFT_NOT_ENFORCED',
                    'enforced': False,
                })

    for ctl in ai_controls:
        b_status = str(ctl.get('binding_status') or 'BINDING_GUIDELINE')
        if b_status == 'DRAFT_NOT_ENFORCED':
            draft_items.append({
                'control_id': ctl['id'],
                'source_id': ctl['source_id'],
                'title': _strip_dots(ctl['title']),
                'binding_status': 'DRAFT_NOT_ENFORCED',
                'enforced': False,
            })
            continue

        req_fields = list(ctl.get('required_fields') or [])
        missing = [f for f in req_fields if ai_system_spec.get(f) in (None, '', [], {})]
        c_status = 'PASS' if not missing else 'FAIL'
        if missing:
            errors.append(f'{ctl["id"]} missing required governance fields: {missing}')
        binding_checks.append({
            'control_id': ctl['id'],
            'source_id': ctl['source_id'],
            'title': _strip_dots(ctl['title']),
            'binding_status': b_status,
            'status': c_status,
            'missing_fields': missing,
        })

    return {
        'schema': 'apex-nia-public-ai-governance-v71',
        'passed': len(errors) == 0,
        'status': 'COMPLIANT' if len(errors) == 0 else 'NON_COMPLIANT_OR_BLOCKED',
        'binding_checks': binding_checks,
        'draft_not_enforced_items': draft_items,
        'warnings': warnings,
        'errors': errors,
    }


def _build_slides_for_bundle(
    nia_bundle: dict[str, Any],
    profile_ids: list[str] | None,
    profiles_map: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Convert NIA domain JSON bundle into factual-first slide_specs and validated SceneIRs."""
    cat = _load_controls_catalog()
    n13_map = cat.get('n13_profile_bindings', {})
    domain = str(nia_bundle.get('domain') or 'audit').lower()
    default_profiles = (n13_map.get(domain) or {}).get('profiles') or ['D136']
    chosen_profiles = [p.upper() for p in (profile_ids or default_profiles)]

    def _prof(idx: int) -> str:
        pid = chosen_profiles[idx % len(chosen_profiles)]
        return pid if pid in profiles_map else 'D136'

    title = _strip_dots(nia_bundle.get('title') or f'NIA {domain.upper()} 전문 분석 보고')
    manifest_sha = str(nia_bundle.get('source_manifest_sha256') or '0' * 64)
    project_id = str(nia_bundle.get('project_id') or 'NIA-PROJECT')

    slides: list[dict[str, Any]] = []
    scenes: list[dict[str, Any]] = []

    # Slide 1: Cover
    p0 = _prof(0)
    slides.append({
        'archetype': 'cover_executive',
        'profile': p0,
        'eyebrow': f'NIA PUBLIC IT COMPLIANCE | {domain.upper()}',
        'title': title,
        'subtitle': _strip_dots(nia_bundle.get('subtitle') or '원문 근거 기반 사실 구조 우선 시각화 보고서'),
        'governing': _strip_dots(nia_bundle.get('governing') or '법령 및 공식 기준 근거와 미확인 항목 분리 원칙 적용'),
        'footer': f'PROFILE {p0} | FACT_FIRST_GOVERNANCE',
    })
    scenes.append(a90.build_scene_ir(
        project_id=project_id,
        source_manifest_sha256=manifest_sha,
        scene_id='SCENE-01',
        governing_claim_id='CLM-COVER-01',
        claim_status='FACT' if nia_bundle.get('is_verified_fact') else 'EXAMPLE',
        profile_id=p0,
        pattern_id='P59',
        archetype='cover_executive',
        entities=[{'id': 'E-TITLE', 'layer': 'L4', 'editable': True}],
        data_sets=[{'id': 'DS-01', 'unit': 'count', 'example_data': not bool(nia_bundle.get('is_verified_fact'))}],
    ))

    # Domain-specific factual slides
    if 'ops_playbook' in nia_bundle or domain == 'ops':
        ops = nia_bundle.get('ops_playbook') or nia_bundle
        sla = ops.get('sla_evaluation') or {}
        sla_status = str(sla.get('status') or 'BASELINE_ONLY')
        avail_disp = sla.get('achieved_availability_pct') or ('BASELINE_ONLY' if sla_status == 'BASELINE_ONLY' else '미평가')
        mttr_disp = sla.get('achieved_mttr_minutes') or ('BASELINE_ONLY' if sla_status == 'BASELINE_ONLY' else '미평가')
        p1 = _prof(1 % len(chosen_profiles))
        slides.append({
            'archetype': 'evm_sla_scorecard',
            'profile': p1,
            'title': 'LAW-01 운영안정성 및 SLA 기준 지표 현황',
            'governing': _strip_dots(f'SLA 상태: {sla_status} (목표 {sla.get("target_availability_pct", "99.90")}%, 실측 미제공 시 허위 달성률 생성 금지)'),
            'kpis': [
                {'label': 'SLA 평가 상태', 'value': sla_status, 'status': '공식 기준 분리'},
                {'label': '가용성 목표', 'value': f'{sla.get("target_availability_pct", "99.90")}%', 'status': '계약 기준'},
                {'label': '실측 가용성', 'value': str(avail_disp), 'status': '실측 근거' if sla.get('achieved_availability_pct') else '미측정'},
                {'label': '평균 복구시간(MTTR)', 'value': str(mttr_disp), 'status': 'KST 기준'},
            ],
            'rows': [
                {'name': '서비스 가용성', 'target': f'{sla.get("target_availability_pct", "99.90")}%', 'actual': str(avail_disp), 'status': sla_status},
                {'name': 'DR 훈련 상태', 'target': '연 1회 실훈련', 'actual': str((ops.get('backup_and_dr') or {}).get('dr_exercise_status', 'BASELINE_ONLY')), 'status': '훈련 검증 분리'},
                {'name': '예방점검 항목', 'target': f'{len(ops.get("preventive_checks") or [])}건', 'actual': '계획 기준선', 'status': 'BASELINE_ONLY'},
            ],
            'chart_categories': ['가용성 목표', '예방점검 수', 'SOP 흐름 수'],
            'chart_values': [
                float(Decimal(str(sla.get('target_availability_pct') or '99.9'))),
                float(len(ops.get('preventive_checks') or [])),
                float(len(ops.get('sop_flows') or [])),
            ],
            'footer': f'PROFILE {p1} | LAW-01 / REG-01..04',
        })
        scenes.append(a90.build_scene_ir(
            project_id=project_id,
            source_manifest_sha256=manifest_sha,
            scene_id='SCENE-02',
            governing_claim_id='CLM-OPS-01',
            claim_status='FACT' if nia_bundle.get('is_verified_fact') else 'EXAMPLE',
            profile_id=p1,
            pattern_id='P58',
            archetype='evm_sla_scorecard',
            entities=[{'id': 'E-SLA-TBL', 'layer': 'L3', 'editable': True}],
            data_sets=[{'id': 'DS-SLA', 'unit': 'percent', 'example_data': not bool(nia_bundle.get('is_verified_fact'))}],
        ))

    if 'control_evaluation' in nia_bundle or domain == 'audit':
        cev = nia_bundle.get('control_evaluation') or nia_bundle
        evals = list(cev.get('evaluations') or [])
        p2 = _prof(1 % len(chosen_profiles))
        slides.append({
            'archetype': 'evidence_guard_split',
            'profile': p2,
            'title': f'감리 통제 점검 및 증적 추적 ({cev.get("role_track", "VENDOR_PREP")})',
            'governing': _strip_dots(f'판정 상태: {cev.get("status", "PENDING_AUDIT")} (총 {cev.get("total_controls", len(evals))}건 통제, 독립 감리의견 분리)'),
            'rows': [
                {
                    'control': e.get('control_id', ''),
                    'domain': e.get('domain', ''),
                    'status': e.get('status', ''),
                    'missing': ', '.join(e.get('missing_evidence') or []) or '없음',
                }
                for e in evals[:8]
            ],
            'items': [
                {'label': e.get('control_id', ''), 'detail': f'{e.get("domain", "")} | {e.get("status", "")}'}
                for e in evals[:6]
            ],
            'footer': f'PROFILE {p2} | AUD-05 / AUD-06 / AUD-09',
        })
        scenes.append(a90.build_scene_ir(
            project_id=project_id,
            source_manifest_sha256=manifest_sha,
            scene_id='SCENE-03',
            governing_claim_id='CLM-AUD-01',
            claim_status='FACT' if nia_bundle.get('is_verified_fact') else 'EXAMPLE',
            profile_id=p2,
            pattern_id='P56',
            archetype='evidence_guard_split',
            entities=[{'id': 'E-AUD-EV', 'layer': 'L3', 'editable': True}],
            data_sets=[{'id': 'DS-AUD', 'unit': 'controls', 'example_data': not bool(nia_bundle.get('is_verified_fact'))}],
        ))

    if 'ai_compliance' in nia_bundle or domain == 'ai':
        aiv = nia_bundle.get('ai_compliance') or nia_bundle
        b_checks = list(aiv.get('binding_checks') or [])
        d_items = list(aiv.get('draft_not_enforced_items') or [])
        p3 = _prof(1 % len(chosen_profiles))
        slides.append({
            'archetype': 'strategy_pillars',
            'profile': p3,
            'title': '공공 AI 거버넌스 적용 기준 및 입안예고 분리',
            'governing': _strip_dots(f'적용 상태: {aiv.get("status", "REVIEW_ONLY")} (REG-12/AI-02 확정 기준과 DRAFT_NOT_ENFORCED 분리)'),
            'pillars': [
                {'title': c.get('control_id', ''), 'body': f'{_strip_dots(c.get("title", ""))} -> {c.get("status", "")}'}
                for c in b_checks[:4]
            ] or [{'title': 'AI 거버넌스', 'body': 'REG-12 및 AI-02 기준 검증'}],
            'csf_banner': f'비구속 초안(DRAFT_NOT_ENFORCED): {len(d_items)}건 분리 관리',
            'footer': f'PROFILE {p3} | REG-12 / AI-02',
        })
        scenes.append(a90.build_scene_ir(
            project_id=project_id,
            source_manifest_sha256=manifest_sha,
            scene_id='SCENE-04',
            governing_claim_id='CLM-AI-01',
            claim_status='FACT' if nia_bundle.get('is_verified_fact') else 'EXAMPLE',
            profile_id=p3,
            pattern_id='P03',
            archetype='strategy_pillars',
            entities=[{'id': 'E-AI-CTL', 'layer': 'L4', 'editable': True}],
            data_sets=[{'id': 'DS-AI', 'unit': 'controls', 'example_data': not bool(nia_bundle.get('is_verified_fact'))}],
        ))

    if len(slides) == 1:
        p_fb = _prof(1 % len(chosen_profiles))
        slides.append({
            'archetype': 'requirement_bento',
            'profile': p_fb,
            'title': 'NIA 기준 사실 구조 요약',
            'governing': _strip_dots('원문 사실과 미확인 항목을 분리한 네이티브 편집형 요약'),
            'requirements': [{'id': 'REQ-01', 'title': title, 'detail': '원문 근거 추적 가능'}],
            'footer': f'PROFILE {p_fb}',
        })

    for sc in scenes:
        val = a90.validate_scene_ir(sc)
        if not val.get('valid'):
            raise ValueError(f'SceneIR validation failed: {val.get("errors")}')

    return slides, scenes


def bind_visual_deliverables(
    nia_bundle: dict[str, Any],
    profile_ids: list[str] | None = None,
    out_dir: str | Path | None = None,
    *,
    run_render_qa: bool = False,
) -> dict[str, Any]:
    """Bind NIA domain JSON data to D73..D138 PPTX and offline D3 HTML via apex86/90/92/93."""
    profiles_map = _load_v71_profiles_map()
    if profile_ids:
        invalid = [p for p in profile_ids if p.upper() not in profiles_map]
        if invalid:
            raise ValueError(f'Unknown D-profile IDs {invalid}; expected D01..D144 in v71 catalog')

    slides, scenes = _build_slides_for_bundle(nia_bundle, profile_ids, profiles_map)
    domain = str(nia_bundle.get('domain') or 'nia').lower()
    stem = _strip_dots(nia_bundle.get('file_stem') or f'nia_{domain}_deck').replace(' ', '_')
    target_dir = Path(out_dir).resolve() if out_dir else (Path.cwd() / 'nia_visual_out').resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    out_pptx = target_dir / f'{stem}.pptx'
    out_html = target_dir / f'{stem}.html'

    # Filter profile_specs to requested / used profiles so D73..D138 resolve accurately
    used_pids = {str(s.get('profile') or '').upper() for s in slides}
    active_profile_specs = {k: profiles_map[k] for k in used_pids if k in profiles_map}

    pptx_res = a86.compose_diverse_deck_pptx(
        slides,
        out_pptx,
        profile_specs=active_profile_specs,
        deck_title=_strip_dots(nia_bundle.get('title') or f'NIA {domain.upper()}'),
    )

    html_payload = {
        'title': _strip_dots(nia_bundle.get('title') or f'NIA {domain.upper()}'),
        'profile_specs': active_profile_specs,
        'slides': slides,
        'motion_manifest': a92.get_motion_runtime_manifest(),
        'factual_structure_priority': True,
    }
    html_res = a86.build_v7_interactive_html(html_payload, out_html, mode='proposal')

    geom_audit = a93.inspect_pptx_geometry_and_fonts(out_pptx)
    render_critic: dict[str, Any] | None = None
    if run_render_qa:
        render_critic = a93.render_and_critique_pptx(out_pptx, target_dir / 'render_qa')

    return {
        'schema': 'apex-nia-visual-binding-v71',
        'passed': geom_audit.get('middle_dot_hits', 0) == 0 and geom_audit.get('empty_slide_count', 0) == 0,
        'factual_structure_priority': True,
        'profiles_bound': sorted(used_pids),
        'scene_count': len(scenes),
        'pptx_path': str(out_pptx),
        'pptx_sha256': pptx_res.get('sha256'),
        'html_path': str(out_html),
        'html_sha256': html_res.get('sha256'),
        'geometry_audit': geom_audit,
        'render_critic': render_critic,
    }


def verify_release(
    run_dir: str | Path,
    bundle: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Evaluate NI01..NI48 gates with fail-closed hash integrity and honest release eligibility status."""
    rdir = Path(run_dir).resolve()
    cat = _load_controls_catalog()
    ni_defs = list(cat.get('ni_gates', []))
    b = dict(bundle or {})
    explicit_gates = dict(b.get('gate_results') or {})

    # Check recorded acceptance manifest hashes (NIA-F16)
    hash_mismatches: list[str] = []
    manifest_candidates = [
        rdir / '11_validation' / 'acceptance_manifest.json',
        rdir / 'acceptance_manifest.json',
    ]
    for mpath in manifest_candidates:
        if mpath.is_file():
            mdata = json.loads(mpath.read_text(encoding='utf-8'))
            for art_rel, expected_sha in (mdata.get('artifact_hashes') or {}).items():
                art_p = Path(art_rel) if Path(art_rel).is_absolute() else (rdir / art_rel)
                if not art_p.is_file():
                    hash_mismatches.append(f'MISSING_RECORDED_ARTIFACT: {art_rel}')
                else:
                    actual_sha = a89.sha256_file(art_p)
                    if actual_sha != expected_sha:
                        hash_mismatches.append(f'HASH_MISMATCH: {art_rel} expected={expected_sha[:12]} actual={actual_sha[:12]}')

    # Check artifact presence across expected NIA directories
    dir_presence = {
        'standards': (rdir / '01_board_inventory').is_dir() or (rdir / '02_standard_kb').is_dir(),
        'methodology': (rdir / '03_methodology').is_dir(),
        'lifecycle': (rdir / '04_lifecycle').is_dir(),
        'forms': (rdir / '05_forms').is_dir(),
        'audit': (rdir / '06_audit').is_dir(),
        'inspection': (rdir / '07_inspection').is_dir(),
        'cost': (rdir / '08_cost').is_dir(),
        'ops': (rdir / '09_ops').is_dir(),
        'ai': (rdir / '10_ai').is_dir(),
    }

    gate_records: list[dict[str, Any]] = []
    counts = {'PASS': 0, 'FAIL': 0, 'UNVERIFIED': 0, 'NA': 0, 'BLOCKED': 0}

    for gdef in ni_defs:
        gid = gdef['id']
        gcat = gdef['category']
        if gid in explicit_gates:
            g_in = explicit_gates[gid]
            st = str(g_in.get('status') or 'UNVERIFIED').upper()
            ev = g_in.get('evidence') or []
            reason = g_in.get('reason') or ''
            if st == 'PASS' and not ev and not b.get('allow_unlinked_pass', False):
                st = 'UNVERIFIED'
                reason = 'Missing evidence reference for PASS'
        else:
            if gcat in dir_presence and dir_presence[gcat]:
                st = 'UNVERIFIED'
                ev = []
                reason = f'Directory for {gcat} exists; explicit test/hash evidence required for PASS'
            else:
                st = 'UNVERIFIED'
                ev = []
                reason = 'Pending integrated gate verification'

        if hash_mismatches and gid in ('NI47', 'NI48'):
            st = 'FAIL'
            reason = f'NIA-F16 hash mismatch invalidated prior acceptance: {hash_mismatches}'

        if st not in counts:
            st = 'UNVERIFIED'
        counts[st] += 1
        gate_records.append({
            'id': gid,
            'name': gdef['name'],
            'category': gcat,
            'status': st,
            'evidence': ev,
            'reason': reason,
        })

    if hash_mismatches or counts['FAIL'] > 0 or counts['BLOCKED'] > 0:
        release_status = 'RELEASE_BLOCKED'
    elif counts['UNVERIFIED'] > 0:
        release_status = 'ENGINEERING_CANDIDATE' if counts['PASS'] > 0 else 'REVIEW_ONLY'
    else:
        release_status = 'RELEASE_ELIGIBLE' if b.get('human_release_approved') else 'REVIEW_ONLY'

    return {
        'schema': 'apex-nia-release-gate-v71',
        'run_dir': str(rdir),
        'checked_at': _dt.datetime.now(KST).isoformat(),
        'release_status': release_status,
        'total_gates': len(gate_records),
        'counts': counts,
        'hash_mismatches': hash_mismatches,
        'gates': gate_records,
    }


def _write_simple_xlsx(path: Path, sheets: dict[str, list[list[Any]]]) -> None:
    wb = openpyxl.Workbook()
    first = True
    for sh_name, rows in sheets.items():
        if first:
            ws = wb.active
            ws.title = sh_name[:31]
            first = False
        else:
            ws = wb.create_sheet(sh_name[:31])
        for row in rows:
            ws.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path))


def export_nia_domain_packages(nia_root_dir: str | Path, *, run_render_qa: bool = False) -> dict[str, Any]:
    """Generate sample N13 PPTX/HTML and domain XLSX/HWPX artifacts under 06_audit, 09_ops, 10_ai."""
    root = Path(nia_root_dir).resolve()
    d06 = root / '06_audit'
    d09 = root / '09_ops'
    d10 = root / '10_ai'
    for d in (d06, d09, d10, d06 / 'retest_evidence', d09 / 'dr_exercise'):
        d.mkdir(parents=True, exist_ok=True)

    # 1. 06_audit
    cat_aud = compile_control_catalog(project_type='SI_BUILD', ai_enabled=False)
    eval_aud = evaluate_controls(
        {
            'project_type': 'SI_BUILD',
            'evidence': {
                'contract_baseline': {'path': 'contract_baseline.json', 'sha256': 'demo_sha_01'},
                'change_log': {'path': 'change_log.xlsx', 'sha256': 'demo_sha_02'},
                'approved_deliverables': {'path': 'deliverables.xlsx', 'sha256': 'demo_sha_03'},
            },
        },
        catalog=cat_aud,
        role_track='VENDOR_PREP',
    )
    (d06 / 'audit_scope.json').write_text(json.dumps(cat_aud, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    _write_simple_xlsx(d06 / 'checklist.xlsx', {
        'Audit_Checklist': [['control_id', 'domain', 'status', 'missing_evidence']] + [
            [e['control_id'], e['domain'], e['status'], ', '.join(e['missing_evidence'])]
            for e in eval_aud['evaluations']
        ]
    })
    _write_simple_xlsx(d06 / 'vendor_preparation.xlsx', {
        'Vendor_Prep': [['role_track', 'overall_status', 'total_controls', 'evidence_present', 'evidence_missing'],
                        [eval_aud['role_track'], eval_aud['status'], eval_aud['total_controls'], eval_aud['evidence_present_count'], eval_aud['evidence_missing_count']]]
    })
    _write_simple_xlsx(d06 / 'finding_register.xlsx', {
        'Findings': [['finding_id', 'control_id', 'status', 'retest_result', 'human_signoff_required'],
                     ['FND-SAMPLE-01', 'AUD-CTL-02', 'OPEN', 'PENDING', 'YES']]
    })
    _write_simple_xlsx(d06 / 'corrective_action.xlsx', {
        'Corrective_Actions': [['finding_id', 'action_plan', 'status'], ['FND-SAMPLE-01', '통합 연계 시험 로그 제출 예정', 'OPEN']]
    })
    vis_aud = bind_visual_deliverables(
        {
            'domain': 'audit',
            'title': '공공 정보시스템 감리 대응 및 통제 현황',
            'file_stem': 'audit_overview',
            'control_evaluation': eval_aud,
        },
        profile_ids=['D85', 'D136'],
        out_dir=d06,
        run_render_qa=run_render_qa,
    )

    # 2. 09_ops
    ops_pb = build_ops_playbook(
        {'system_id': 'SYS-PORTAL', 'name': '대국민 공공 서비스 포털', 'target_rto_minutes': 120, 'target_rpo_minutes': 15},
        sla_contract={'target_availability_pct': '99.95', 'target_mttr_minutes': 30},
        actual_metrics=None,
    )
    _write_simple_xlsx(d09 / 'stability_control_matrix.xlsx', {
        'Stability_Controls': [['domain_id', 'name', 'law_ref', 'status']] + [
            [d['id'], d['name'], d['law_ref'], 'BASELINE_ONLY'] for d in cat_aud['ops_stability_domains']
        ]
    })
    _write_simple_xlsx(d09 / 'sla.xlsx', {
        'SLA_Baseline': [['metric', 'target', 'actual', 'status'],
                         ['서비스 가용성', ops_pb['sla_evaluation']['target_availability_pct'], 'BASELINE_ONLY', ops_pb['sla_evaluation']['status']]]
    })
    _write_simple_xlsx(d09 / 'preventive_check.xlsx', {
        'Preventive_Check': [['check_id', 'asset_type', 'frequency', 'status']] + [
            [c['check_id'], c['asset_type'], c['frequency'], c['status']] for c in ops_pb['preventive_checks']
        ]
    })
    _write_simple_xlsx(d09 / 'incident_register.xlsx', {
        'Incidents': [['incident_id', 'start_kst', 'end_kst', 'status'], ['INC-SAMPLE-01', 'BASELINE_ONLY', 'BASELINE_ONLY', 'NO_RECORDED_INCIDENT']]
    })
    a85.build_hwpx_document(
        {
            'title': '표준운영절차(SOP) 기준서',
            'subtitle': 'LAW-01 및 REG-03 기반 운영안정성 절차 초안',
            'sections': [
                {'heading': '1. 장애 대응 표준절차', 'paragraphs': ['장애 탐지 시 KST 기준 시각을 기록하고 영향도를 판정한다.']},
                {'heading': '2. 변경 및 배포 절차', 'paragraphs': ['승인된 변경만 점검창 내에서 배포하며 롤백 분기를 유지한다.']},
            ],
        },
        d09 / 'sop.hwpx',
    )
    vis_ops = bind_visual_deliverables(
        {
            'domain': 'ops',
            'title': '정보시스템 운영안정성 및 표준운영절차(SOP)',
            'file_stem': 'sop',
            'ops_playbook': ops_pb,
        },
        profile_ids=['D79', 'D137'],
        out_dir=d09,
        run_render_qa=run_render_qa,
    )

    # 3. 10_ai
    ai_res = evaluate_public_ai_compliance({
        'purpose': '공공 민원 질의응답 보조',
        'target_users': '공무원 및 민원 담당자',
        'non_ai_alternative_review': '규칙 기반 검색 대안과 비교 검토 완료',
        'data_classification': 'INTERNAL',
        'deployment_boundary': 'CLOSED_NETWORK',
        'external_transfer_approved': False,
        'uses_remote_llm_api': False,
        'evaluation_dataset_hash': 'sha256_eval_set_sample',
        'model_id': 'local-gov-llm-v1',
        'version': '1.0.0',
        'provider': 'ON_PREMISE_LOCAL',
        'acceptance_metrics': {'accuracy': '0.89', 'hallucination_rate': '0.03'},
        'fallback': '키워드 검색 전환',
        'risk_controls': '개인정보 마스킹 및 인간 최종 승인',
        'human_approval': '담당 부서 검토 대기',
    })
    (d10 / 'source_version_map.json').write_text(json.dumps({
        'binding_sources': ['REG-12 (2024)', 'AI-02 (2025 2.0)'],
        'draft_not_enforced': ['REG-10 (입안예고)'],
    }, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    (d10 / 'evaluation_contract.json').write_text(json.dumps(ai_res, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    (d10 / 'case_registry.jsonl').write_text(
        json.dumps({'case_id': 'SAMPLE-CASE-01', 'note': '참고 사례이며 타 사업 수행실적 전용 금지'}, ensure_ascii=False) + '\n',
        encoding='utf-8',
    )
    _write_simple_xlsx(d10 / 'assessment_template.xlsx', {
        'Public_AI_Assessment': [['control_id', 'source_id', 'binding_status', 'status']] + [
            [c['control_id'], c['source_id'], c['binding_status'], c['status']] for c in ai_res['binding_checks']
        ]
    })
    vis_ai = bind_visual_deliverables(
        {
            'domain': 'ai',
            'title': '공공 AI 도입 적정성 및 거버넌스 평가',
            'file_stem': 'ai_governance',
            'ai_compliance': ai_res,
        },
        profile_ids=['D91', 'D85'],
        out_dir=d10,
        run_render_qa=run_render_qa,
    )

    return {
        '06_audit': vis_aud,
        '09_ops': vis_ops,
        '10_ai': vis_ai,
    }
