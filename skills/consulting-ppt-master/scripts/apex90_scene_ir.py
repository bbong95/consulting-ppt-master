"""APEX V7.1.0 Unified Scene IR Schema, Builder & Validator (Source -> Claim -> Scene -> Artifact -> Evidence)."""
from __future__ import annotations

import hashlib
import json
from typing import Any

SCHEMA_VERSION = 'apex-scene-ir-v71'

VALID_CLAIM_STATUSES = ('PROPOSAL', 'FACT', 'EXAMPLE', 'PENDING_VENDOR')
VALID_LAYERS = ('L0', 'L1', 'L2', 'L3', 'L4', 'L5', 'L6')
VALID_TEMPLATE_MODES = ('LOCKED_RUN_ONLY', 'MASTER_INHERIT_APPEND', 'APPROVED_RECONSTRUCTION', 'NEW_DECK')
VALID_REVIEW_STATES = ('UNVERIFIED', 'REVIEWED_PASS', 'REVIEWED_FAIL', 'BLOCKED')


def compute_scene_hash(scene: dict[str, Any]) -> str:
    """Compute canonical deterministic SHA-256 over semantic SceneIR content."""
    canonical = json.dumps(scene, ensure_ascii=False, sort_keys=True, separators=(',', ':'))
    return hashlib.sha256(canonical.encode('utf-8')).hexdigest()


def build_scene_ir(
    *,
    project_id: str,
    source_manifest_sha256: str,
    scene_id: str,
    governing_claim_id: str,
    claim_status: str = 'EXAMPLE',
    source_ids: list[str] | None = None,
    requirement_ids: list[str] | None = None,
    evaluation_ids: list[str] | None = None,
    profile_id: str = 'D01',
    pattern_id: str = 'P01',
    archetype: str = 'cover_executive',
    candidate_ids: list[str] | None = None,
    entities: list[dict[str, Any]] | None = None,
    edges: list[dict[str, Any]] | None = None,
    data_sets: list[dict[str, Any]] | None = None,
    asset_roles: list[str] | None = None,
    motion: dict[str, Any] | None = None,
    accessibility: dict[str, Any] | None = None,
    constraints: dict[str, Any] | None = None,
    layers: dict[str, Any] | None = None,
    review_state: str = 'UNVERIFIED',
) -> dict[str, Any]:
    """Construct a canonical V7.1 SceneIR object."""
    scene: dict[str, Any] = {
        'schema': SCHEMA_VERSION,
        'project_id': project_id,
        'source_manifest_sha256': source_manifest_sha256,
        'scene_id': scene_id,
        'governing_claim_id': governing_claim_id,
        'claim_status': claim_status,
        'source_ids': list(source_ids or []),
        'requirement_ids': list(requirement_ids or []),
        'evaluation_ids': list(evaluation_ids or []),
        'profile_id': profile_id,
        'pattern_id': pattern_id,
        'archetype': archetype,
        'candidate_ids': list(candidate_ids or ['C1', 'C2', 'C3']),
        'layers': layers or {
            'L0': 'template_protection',
            'L1': 'text_free_context_art',
            'L2': 'semantic_native_geometry',
            'L3': 'editable_data_chart_table',
            'L4': 'editable_korean_text',
            'L5': 'semantic_motion_interaction',
            'L6': 'provenance_and_audit_trace',
        },
        'entities': list(entities or []),
        'edges': list(edges or []),
        'data_sets': list(data_sets or []),
        'asset_roles': list(asset_roles or ['native_diagram']),
        'motion': motion or {
            'recipe_id': 'M01',
            'intent': 'explain_order',
            'duration_ms': 1400,
            'tracks': [],
            'reduced_motion': 'final_static',
        },
        'accessibility': accessibility or {
            'reading_order': [],
            'text_equivalent': '',
            'contrast_verified': False,
        },
        'constraints': constraints or {
            'layout': '16:9',
            'template_mode': 'NEW_DECK',
        },
        'review_state': review_state,
    }
    scene['scene_sha256'] = compute_scene_hash({k: v for k, v in scene.items() if k != 'scene_sha256'})
    return scene


def validate_scene_ir(scene: dict[str, Any]) -> dict[str, Any]:
    """Strictly validate SceneIR contract, layer separation, editability, and referential integrity."""
    errors: list[str] = []
    required_keys = (
        'schema', 'project_id', 'source_manifest_sha256', 'scene_id', 'governing_claim_id',
        'claim_status', 'profile_id', 'pattern_id', 'archetype', 'entities', 'edges',
        'data_sets', 'motion', 'accessibility', 'constraints', 'review_state',
    )
    for k in required_keys:
        if k not in scene:
            errors.append(f'Missing required SceneIR key: {k}')

    if scene.get('schema') != SCHEMA_VERSION:
        errors.append(f'Unexpected schema: {scene.get("schema")}')
    if scene.get('claim_status') not in VALID_CLAIM_STATUSES:
        errors.append(f'Invalid claim_status: {scene.get("claim_status")}')
    if scene.get('review_state') not in VALID_REVIEW_STATES:
        errors.append(f'Invalid review_state: {scene.get("review_state")}')

    tpl_mode = (scene.get('constraints') or {}).get('template_mode', 'NEW_DECK')
    if tpl_mode not in VALID_TEMPLATE_MODES:
        errors.append(f'Invalid template_mode: {tpl_mode}')

    entity_ids: set[str] = set()
    for ent in scene.get('entities') or []:
        eid = str(ent.get('id', ''))
        if not eid:
            errors.append('Entity missing id')
            continue
        if eid in entity_ids:
            errors.append(f'Duplicate entity id: {eid}')
        entity_ids.add(eid)
        layer = ent.get('layer', 'L4')
        if layer not in VALID_LAYERS:
            errors.append(f'Entity {eid} invalid layer: {layer}')
        if layer in ('L2', 'L3', 'L4') and not ent.get('editable', True):
            errors.append(f'Entity {eid} in {layer} must remain editable')
        if layer == 'L1' and ent.get('contains_text'):
            errors.append(f'Entity {eid} in L1 context art must be text-free')

    for edge in scene.get('edges') or []:
        src = str(edge.get('source', ''))
        tgt = str(edge.get('target', ''))
        if src not in entity_ids or tgt not in entity_ids:
            errors.append(f'Edge references unknown entity: {src} -> {tgt}')

    for ds in scene.get('data_sets') or []:
        if not ds.get('unit'):
            errors.append(f'Dataset {ds.get("id")} missing explicit unit')
        if scene.get('claim_status') == 'EXAMPLE' and not ds.get('example_data', False):
            errors.append(f'Dataset {ds.get("id")} in EXAMPLE scene must mark example_data=True')

    return {
        'valid': len(errors) == 0,
        'scene_id': scene.get('scene_id'),
        'errors': errors,
    }
