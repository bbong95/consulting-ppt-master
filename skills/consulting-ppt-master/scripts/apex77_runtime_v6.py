"""V6.0.0 Offline Standalone HTML Runtime Compiler, Semantic Motion Graph & File:// Verifier.

Closes: P1-03, P1-04, P1-05, P1-09, E07, UPG-071..080, UPG-094.
- Inline-embeds vendored D3 v7.9.2 and Three.js r187 (SHA-256 verified against vendor-v6-manifest.json).
- Zero external network requests (strict CSP connect-src 'none').
- Declarative Semantic Motion Graph with per-slide deterministic unique motion scores.
- 8+ D3 v7 chart types with tooltips and animated data-state morphing.
- Three.js r187 semantic 3D viewer on requires_3d slides with WebGL -> 2D Canvas fallback.
- Real file:// direct browser verification across 1440x900, 1024x768, and 390x844 viewports.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import re
from copy import deepcopy
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, local, save, sha
from apex_platform import find_chromium, is_reparse_link

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent
ASSETS_APEX_DIR = SKILL_ROOT / 'assets' / 'apex'
REFERENCES_DIR = SKILL_ROOT / 'references'
TEMPLATE_HTML_PATH = SCRIPTS_DIR / 'apex77_runtime_v6.html'
MANIFEST_PATH = ASSETS_APEX_DIR / 'vendor-v6-manifest.json'
LUCIAN_V60_PATH = REFERENCES_DIR / 'lucian-v60-registry.json'

SUPPORTED_D3_CHARTS = (
    'bar',
    'line',
    'donut',
    'stacked_column',
    'waterfall',
    'dumbbell',
    'heatmap',
    'bump',
)
EXTENDED_D3_CHARTS = SUPPORTED_D3_CHARTS + ('doughnut', 'column', 'stacked_bar', 'pie', 'area')

ROLE_TRACK_PROFILES: dict[str, dict[str, Any]] = {
    'opening': {'effect': 'fade_rise', 'stagger_ms': 95, 'duration_ms': 560, 'easing': 'cubic-bezier(.22,1,.36,1)'},
    'quantitative': {'effect': 'scale_in', 'stagger_ms': 80, 'duration_ms': 520, 'easing': 'cubic-bezier(.22,1,.36,1)'},
    'timeline': {'effect': 'slide_x', 'stagger_ms': 90, 'duration_ms': 500, 'easing': 'cubic-bezier(.2,.8,.2,1.1)'},
    'composition': {'effect': 'clip_reveal', 'stagger_ms': 85, 'duration_ms': 540, 'easing': 'cubic-bezier(.22,1,.36,1)'},
    'architecture': {'effect': 'stroke_draw', 'stagger_ms': 75, 'duration_ms': 620, 'easing': 'cubic-bezier(.22,1,.36,1)'},
    'failover_scenario': {'effect': 'stroke_draw', 'stagger_ms': 70, 'duration_ms': 580, 'easing': 'cubic-bezier(.22,1,.36,1)'},
    '3d_topology': {'effect': 'scale_in', 'stagger_ms': 100, 'duration_ms': 600, 'easing': 'cubic-bezier(.2,.8,.2,1.15)'},
    'decision': {'effect': 'fade_rise', 'stagger_ms': 65, 'duration_ms': 460, 'easing': 'cubic-bezier(.22,1,.36,1)'},
}


def _safe_json_for_script(obj: Any) -> str:
    """Serialize JSON safely for inline <script> injection without closing tag hazards."""
    raw = json.dumps(obj, ensure_ascii=False, separators=(',', ':'))
    return raw.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')


def _check_no_external_url(val: str, context: str) -> None:
    low = val.strip().lower()
    if low.startswith(('http://', 'https://', '//', 'ws://', 'wss://')):
        raise ValueError(f'External network URL prohibited in offline runtime ({context}): {val}')


def load_verified_vendor_bundles(assets_dir: Path | None = None) -> dict[str, Any]:
    """Load and SHA-256 verify vendored D3 v7.9.2 and Three.js r187 bundles."""
    adir = (assets_dir or ASSETS_APEX_DIR).resolve()
    manifest_file = adir / 'vendor-v6-manifest.json'
    if is_reparse_link(manifest_file) or not manifest_file.is_file():
        raise FileNotFoundError(f'Missing or unsafe vendor manifest: {manifest_file}')
    manifest = json.loads(manifest_file.read_text(encoding='utf-8'))

    d3_path = adir / 'd3.v7.min.js'
    three_path = adir / 'three.min.js'
    for name, fpath in (('d3.v7.min.js', d3_path), ('three.min.js', three_path)):
        if is_reparse_link(fpath) or not fpath.is_file():
            raise FileNotFoundError(f'Missing or unsafe vendored script: {fpath}')
        expected = manifest.get(name, {})
        actual_sha = sha(fpath)
        if actual_sha != expected.get('sha256'):
            raise ValueError(f'Vendor SHA-256 mismatch for {name}: {actual_sha} != {expected.get("sha256")}')
        if fpath.stat().st_size != expected.get('bytes'):
            raise ValueError(f'Vendor byte size mismatch for {name}')

    d3_code = d3_path.read_text(encoding='utf-8')
    three_code = three_path.read_text(encoding='utf-8')
    if '</script' in d3_code.lower() or '</script' in three_code.lower():
        raise ValueError('Vendored JS unexpectedly contains </script> sequence')

    return {
        'd3_version': manifest.get('d3_version', '7.9.2'),
        'three_version': manifest.get('three_version', '0.187.0'),
        'd3_sha256': manifest['d3.v7.min.js']['sha256'],
        'three_sha256': manifest['three.min.js']['sha256'],
        'd3_code': d3_code,
        'three_code': three_code,
    }


def load_lucian_v60_registry(registry_path: Path | None = None) -> dict[str, Any]:
    """Load and validate expanded Lucian v6.0 MIT component registry (10+ components)."""
    rpath = (registry_path or LUCIAN_V60_PATH).resolve()
    if is_reparse_link(rpath) or not rpath.is_file():
        raise FileNotFoundError(f'Missing Lucian registry: {rpath}')
    reg = json.loads(rpath.read_text(encoding='utf-8'))
    comps = reg.get('components', [])
    if len(comps) < 10:
        raise ValueError(f'Lucian v6.0 registry must curate 10+ components, found {len(comps)}')
    for c in comps:
        if c.get('license') != 'MIT':
            raise ValueError(f'Component #{c.get("id")} missing MIT license binding')
    return reg


def infer_semantic_role(slide: dict[str, Any]) -> str:
    """Infer semantic motion role from slide metadata and elements."""
    explicit = slide.get('semantic_role') or slide.get('motion_role')
    if explicit in ROLE_TRACK_PROFILES:
        return explicit
    if slide.get('requires_3d'):
        return '3d_topology'
    if slide.get('dr') or slide.get('scenarios') or slide.get('states'):
        return 'failover_scenario'
    elems = slide.get('elements', [])
    chart_types = [e.get('chart', {}).get('type') for e in elems if e.get('type') == 'chart']
    if any(t in ('donut', 'pie', 'heatmap') for t in chart_types):
        return 'composition'
    if any(t in ('line', 'bump', 'waterfall') for t in chart_types):
        return 'timeline'
    if chart_types:
        return 'quantitative'
    if any(e.get('type') == 'connector' for e in elems):
        return 'architecture'
    return 'opening' if slide.get('index', 0) == 0 else 'decision'


def compute_motion_score(slide: dict[str, Any], slide_index: int) -> dict[str, Any]:
    """Compute a deterministic, per-slide unique semantic motion timeline score (E07, UPG-076, UPG-077)."""
    role = infer_semantic_role({**slide, 'index': slide_index})
    profile = ROLE_TRACK_PROFILES[role]
    elements = slide.get('elements', [])
    slide_id = str(slide.get('id') or f'S{slide_index + 1:02d}')

    # Deterministic per-slide stagger/duration delta so every slide has a distinct choreography score.
    slide_salt = int(hashlib.sha256(f'{slide_index}:{slide_id}:{slide.get("title", "")}'.encode('utf-8')).hexdigest()[:6], 16)
    stagger_ms = profile['stagger_ms'] + (slide_index * 7 + (slide_salt % 17))
    base_dur = profile['duration_ms'] + ((slide_index % 5) * 25)

    tracks: list[dict[str, Any]] = []
    max_end = 0
    for idx, elem in enumerate(elements):
        layer = elem.get('layer', 'semantic')
        if layer == 'master':
            continue
        stage = int(elem.get('stage', min(idx, 8)))
        etype = elem.get('type', 'rect')
        effect = (
            'stroke_draw'
            if etype in ('line', 'connector')
            else 'scale_in'
            if etype in ('rect', 'ellipse', 'chart') and role in ('quantitative', '3d_topology')
            else 'clip_reveal'
            if etype == 'image'
            else profile['effect']
        )
        delay_ms = 30 + stage * stagger_ms + (idx % 3) * 15
        dur_ms = base_dur + (60 if etype in ('line', 'connector') else 0)
        end_ms = delay_ms + dur_ms
        if end_ms > max_end:
            max_end = end_ms
        tracks.append({
            'element_id': elem['id'],
            'stage': stage,
            'delay_ms': delay_ms,
            'duration_ms': dur_ms,
            'effect': effect,
            'easing': profile['easing'],
            'final_opacity': 1.0,
        })

    stages_present = sorted({t['stage'] for t in tracks})
    sig_payload = {
        'slide_id': slide_id,
        'slide_index': slide_index,
        'role': role,
        'stagger_ms': stagger_ms,
        'base_dur': base_dur,
        'tracks': [(t['element_id'], t['stage'], t['delay_ms'], t['duration_ms'], t['effect']) for t in tracks],
    }
    choreo_hash = hashlib.sha256(json.dumps(sig_payload, sort_keys=True).encode('utf-8')).hexdigest()[:16]
    complexity_score = round(len(tracks) * 1.4 + len(stages_present) * 2.5 + max_end / 250.0 + (slide_index + 1) * 0.13, 3)

    return {
        'slide_id': slide_id,
        'slide_index': slide_index,
        'semantic_role': role,
        'tracks': tracks,
        'score': {
            'uniqueness_key': f'{slide_id}:{role}:{choreo_hash}',
            'choreography_hash': choreo_hash,
            'total_duration_ms': max(max_end, base_dur),
            'stagger_ms': stagger_ms,
            'base_duration_ms': base_dur,
            'easing': profile['easing'],
            'track_count': len(tracks),
            'stage_count': len(stages_present),
            'complexity_score': complexity_score,
        },
    }


def _encode_assets(raw_assets: dict[str, Any], asset_root: Path | None) -> dict[str, str]:
    encoded: dict[str, str] = {}
    for key, val in (raw_assets or {}).items():
        if isinstance(val, str):
            _check_no_external_url(val, f'asset:{key}')
            if not val.startswith('data:image/'):
                raise ValueError(f'Inline string asset {key} must be data:image/* URI')
            encoded[key] = val
        elif isinstance(val, dict):
            path_str = val.get('path', '')
            _check_no_external_url(path_str, f'asset:{key}')
            root = (asset_root or SKILL_ROOT).resolve()
            fp = local(root, path_str)
            if val.get('sha256') and sha(fp) != val['sha256']:
                raise ValueError(f'Asset SHA-256 mismatch for {key}')
            ext = fp.suffix.lower().lstrip('.')
            mime = 'jpeg' if ext in ('jpg', 'jpeg') else 'png' if ext == 'png' else ext
            encoded[key] = f'data:image/{mime};base64,' + base64.b64encode(fp.read_bytes()).decode('ascii')
        else:
            raise ValueError(f'Unsupported asset definition for {key}')
    return encoded


def _validate_slide_contents(slide: dict[str, Any]) -> None:
    title = slide.get('title') or slide.get('message') or ''
    notes = slide.get('notes', '')
    for text_field in (title, notes):
        if any(c in text_field for c in DOTS):
            raise ValueError(f'Prohibited middle dot character in slide text: {title!r}')
    for elem in slide.get('elements', []):
        if elem.get('href'):
            _check_no_external_url(str(elem['href']), f'element:{elem.get("id")}')
        txt = elem.get('text', '')
        if txt and any(c in txt for c in DOTS):
            raise ValueError(f'Prohibited middle dot in element {elem.get("id")}')
        if elem.get('type') == 'chart':
            c = elem.get('chart', {})
            ctype = c.get('type')
            if ctype not in EXTENDED_D3_CHARTS:
                raise ValueError(f'Unsupported D3 v7 chart type: {ctype}')
            if any(dot in json.dumps(c, ensure_ascii=False) for dot in DOTS):
                raise ValueError(f'Prohibited middle dot in chart {elem.get("id")}')


def compile_runtime_v6(
    deck: dict[str, Any],
    out_html: Path | str,
    *,
    asset_root: Path | None = None,
    assets_dir: Path | None = None,
    registry_path: Path | None = None,
    template_path: Path | None = None,
) -> dict[str, Any]:
    """Compile a V6 deck or apex-scene-v1 payload into a standalone offline HTML file."""
    tpl_path = (template_path or TEMPLATE_HTML_PATH).resolve()
    if is_reparse_link(tpl_path) or not tpl_path.is_file():
        raise FileNotFoundError(f'Missing runtime template: {tpl_path}')

    vendor = load_verified_vendor_bundles(assets_dir)
    lucian = load_lucian_v60_registry(registry_path)

    raw_slides = deck.get('slides', [])
    if not raw_slides:
        raise ValueError('Deck must contain at least one slide')

    normalized_slides: list[dict[str, Any]] = []
    motion_scores: list[dict[str, Any]] = []
    uniqueness_keys: set[str] = set()

    for idx, raw_slide in enumerate(raw_slides):
        sl = deepcopy(raw_slide)
        sl['id'] = sl.get('id') or f'S{idx + 1:02d}'
        sl['title'] = sl.get('title') or sl.get('message') or f'Slide {idx + 1}'
        _validate_slide_contents(sl)
        mg = sl.get('motion_graph') or compute_motion_score(sl, idx)
        ukey = mg['score']['uniqueness_key']
        if ukey in uniqueness_keys:
            raise ValueError(f'Duplicate motion score uniqueness key detected: {ukey}')
        uniqueness_keys.add(ukey)
        sl['motion_graph'] = mg
        motion_scores.append({'slide_id': sl['id'], **mg['score']})
        normalized_slides.append(sl)

    encoded_assets = _encode_assets(deck.get('assets', {}), asset_root)
    payload = {
        'schema': 'apex-v6-runtime-payload',
        'version': '6.0.0',
        'deck_id': deck.get('deck_id', 'apex-v6-deck'),
        'title': deck.get('title', 'APEX V6.0.0 Presentation'),
        'font': deck.get('font', 'Pretendard'),
        'slides': normalized_slides,
        'assets': encoded_assets,
        'motion_scores': motion_scores,
        'lucian_registry': [{'id': c['id'], 'name': c['name'], 'category': c['category']} for c in lucian['components']],
    }

    template_text = tpl_path.read_text(encoding='utf-8')
    font_css = deck.get('font_css', '')
    out_text = (
        template_text
        .replace('/*__APEX_FONT_CSS__*/', font_css, 1)
        .replace('/*__D3_V7_JS__*/', vendor['d3_code'], 1)
        .replace('/*__THREE_JS__*/', vendor['three_code'], 1)
        .replace('/*__DECK_PAYLOAD_JSON__*/', _safe_json_for_script(payload), 1)
    )

    out_path = Path(out_html).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(out_path.suffix + '.tmp')
    tmp_path.write_text(out_text, encoding='utf-8')
    tmp_path.replace(out_path)

    return {
        'status': 'COMPILED_OFFLINE_V6',
        'html_path': str(out_path),
        'html_sha256': sha(out_path),
        'slide_count': len(normalized_slides),
        'd3_version': vendor['d3_version'],
        'three_version': vendor['three_version'],
        'lucian_components': len(lucian['components']),
        'unique_motion_scores': len(uniqueness_keys),
        'motion_scores': motion_scores,
    }


def build_showcase_deck() -> dict[str, Any]:
    """Build a deterministic multi-slide showcase deck exercising all 8 D3 charts, morphing, 3D & DR failover."""
    return {
        'deck_id': 'apex-v6-showcase',
        'title': '공공 클라우드 DR 고도화 및 성능 아키텍처 제안 (V6.0.0)',
        'font': 'Pretendard',
        'assets': {},
        'slides': [
            {
                'id': 'S01',
                'title': '핵심 목표: 무중단 Active-Active 클라우드 DR 전환',
                'subtitle': 'RTO 15분 이내 및 전 구간 성능 검증 완료',
                'semantic_role': 'opening',
                'notes': '첫 번째 장표입니다. 본 제안의 핵심 목표는 RTO 15분 이내 달성과 무중단 장애 복구입니다. 기존 단일 센터 구조를 이중화 클라우드로 전환합니다.',
                'elements': [
                    {'id': 's1-title', 'layer': 'information', 'type': 'text', 'box': [60, 48, 1160, 64], 'text': '핵심 목표: 무중단 Active-Active 클라우드 DR 전환', 'size': 26, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {'id': 's1-kpi1', 'layer': 'semantic', 'type': 'rect', 'box': [60, 160, 360, 170], 'fill': '#0F2E47', 'stroke': '#38BDF8', 'text': '목표 RTO 15분 이하', 'size': 20, 'bold': True, 'color': '#E0F2FE', 'stage': 1},
                    {'id': 's1-kpi2', 'layer': 'semantic', 'type': 'rect', 'box': [460, 160, 360, 170], 'fill': '#0F2E47', 'stroke': '#5EEAD4', 'text': '목표 RPO 0초 (동기 복제)', 'size': 20, 'bold': True, 'color': '#CCFBF1', 'stage': 2},
                    {'id': 's1-kpi3', 'layer': 'semantic', 'type': 'rect', 'box': [860, 160, 360, 170], 'fill': '#0F2E47', 'stroke': '#F59E0B', 'text': '가용성 99.99% 보장', 'size': 20, 'bold': True, 'color': '#FEF3C7', 'stage': 3},
                    {'id': 's1-flow', 'layer': 'semantic', 'type': 'connector', 'from': 's1-kpi1', 'to': 's1-kpi2', 'from_port': 3, 'to_port': 1, 'directed': True, 'color': '#5EEAD4', 'stage': 4},
                ],
            },
            {
                'id': 'S02',
                'title': '정량 비교: 서비스별 응답시간 개선 (Bar & Morph)',
                'semantic_role': 'quantitative',
                'notes': '두 번째 장표는 서비스별 응답시간 비교입니다. 데이터 상태 전환 버튼으로 전환 전후를 비교할 수 있습니다.',
                'elements': [
                    {'id': 's2-title', 'layer': 'information', 'type': 'text', 'box': [60, 36, 1160, 56], 'text': '정량 비교: 서비스별 응답시간 개선 (Bar & Morph)', 'size': 24, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {
                        'id': 's2-bar',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [60, 110, 560, 520],
                        'stage': 1,
                        'chart': {
                            'type': 'bar',
                            'title': '업무별 응답시간 (ms)',
                            'unit': 'ms',
                            'source_ids': ['SRC-PERF-01'],
                            'categories': ['대민포털', '민원접수', '통합결제', '배치조회'],
                            'series': [{'name': '개선 전', 'values': [420, 360, 290, 510]}, {'name': '개선 후', 'values': [115, 98, 84, 140]}],
                        },
                        'states': [
                            {'id': 'baseline', 'label': '평시 부하', 'series': [{'name': '개선 전', 'values': [420, 360, 290, 510]}, {'name': '개선 후', 'values': [115, 98, 84, 140]}]},
                            {'id': 'peak', 'label': '피크 3배 부하', 'series': [{'name': '개선 전', 'values': [890, 740, 610, 980]}, {'name': '개선 후', 'values': [165, 142, 118, 210]}]},
                        ],
                    },
                    {
                        'id': 's2-stacked',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [660, 110, 560, 520],
                        'stage': 2,
                        'chart': {
                            'type': 'stacked_column',
                            'title': '연도별 인프라 비용 구성',
                            'unit': '억원',
                            'source_ids': ['SRC-COST-01'],
                            'categories': ['2026', '2027', '2028'],
                            'series': [{'name': '클라우드', 'values': [18, 26, 34]}, {'name': '레거시', 'values': [42, 22, 8]}],
                        },
                    },
                ],
            },
            {
                'id': 'S03',
                'title': '추세 및 구성: 월별 가동률 추이 & 예산 비중 (Line & Donut)',
                'semantic_role': 'composition',
                'notes': '세 번째 장표는 월별 가동률 추이와 예산 비중을 도넛 차트로 보여줍니다.',
                'elements': [
                    {'id': 's3-title', 'layer': 'information', 'type': 'text', 'box': [60, 36, 1160, 56], 'text': '추세 및 구성: 월별 가동률 추이 & 예산 비중 (Line & Donut)', 'size': 24, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {
                        'id': 's3-line',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [60, 110, 560, 520],
                        'stage': 1,
                        'chart': {
                            'type': 'line',
                            'title': '분기별 장애 복구 시간 추이',
                            'unit': '분',
                            'source_ids': ['SRC-SLA-01'],
                            'categories': ['1Q', '2Q', '3Q', '4Q'],
                            'series': [{'name': '실제 RTO', 'values': [48, 31, 18, 11]}],
                        },
                    },
                    {
                        'id': 's3-donut',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [660, 110, 560, 520],
                        'stage': 2,
                        'chart': {
                            'type': 'donut',
                            'title': '총사업비 투자 배분',
                            'unit': '억원',
                            'source_ids': ['SRC-BUD-01'],
                            'categories': ['클라우드 코어', 'DR 이중화', '보안 관제', '이관 검증'],
                            'series': [{'name': '예산', 'values': [45, 30, 15, 10]}],
                        },
                    },
                ],
            },
            {
                'id': 'S04',
                'title': '증감 및 격차: TCO 절감 워터폴 & 전후 비교 덤벨',
                'semantic_role': 'timeline',
                'notes': '네 번째 장표는 TCO 증감 요인 워터폴과 지표별 전후 격차 덤벨 차트입니다.',
                'elements': [
                    {'id': 's4-title', 'layer': 'information', 'type': 'text', 'box': [60, 36, 1160, 56], 'text': '증감 및 격차: TCO 절감 워터폴 & 전후 비교 덤벨', 'size': 24, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {
                        'id': 's4-waterfall',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [60, 110, 560, 520],
                        'stage': 1,
                        'chart': {
                            'type': 'waterfall',
                            'title': '연간 TCO 변화 분석',
                            'unit': '억원',
                            'source_ids': ['SRC-TCO-01'],
                            'waterfall_start_is_total': True,
                            'categories': ['현행 TCO', '상면 절감', '자동화 절감', 'DR 투자', '목표 TCO'],
                            'series': [{'name': '금액', 'values': [100, -28, -17, 15, 0]}],
                        },
                    },
                    {
                        'id': 's4-dumbbell',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [660, 110, 560, 520],
                        'stage': 2,
                        'chart': {
                            'type': 'dumbbell',
                            'title': '자동화 성숙도 변화',
                            'unit': '점',
                            'source_ids': ['SRC-MAT-01'],
                            'categories': ['배포 자동화', '장애 탐지', '백업 검증', '보안 감사'],
                            'series': [{'name': 'As-Is', 'values': [42, 55, 38, 60]}, {'name': 'To-Be', 'values': [94, 92, 96, 95]}],
                        },
                    },
                ],
            },
            {
                'id': 'S05',
                'title': '위험 매트릭스 및 순위: 리스크 히트맵 & 우선순위 범프',
                'semantic_role': 'quantitative',
                'notes': '다섯 번째 장표는 영역별 위험도 히트맵과 분기별 우선순위 범프 차트입니다.',
                'elements': [
                    {'id': 's5-title', 'layer': 'information', 'type': 'text', 'box': [60, 36, 1160, 56], 'text': '위험 매트릭스 및 순위: 리스크 히트맵 & 우선순위 범프', 'size': 24, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {
                        'id': 's5-heatmap',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [60, 110, 560, 520],
                        'stage': 1,
                        'chart': {
                            'type': 'heatmap',
                            'title': '구간별 위험 점수 매트릭스',
                            'unit': '점',
                            'source_ids': ['SRC-RISK-01'],
                            'categories': ['웹', 'API', 'DB', '스토리지'],
                            'series': [{'name': '주센터', 'values': [12, 24, 38, 15]}, {'name': 'DR센터', 'values': [8, 14, 20, None]}],
                        },
                    },
                    {
                        'id': 's5-bump',
                        'layer': 'information',
                        'type': 'chart',
                        'box': [660, 110, 560, 520],
                        'stage': 2,
                        'chart': {
                            'type': 'bump',
                            'title': '영역별 성능 순위 변동',
                            'unit': '위',
                            'source_ids': ['SRC-RANK-01'],
                            'categories': ['1단계', '2단계', '3단계'],
                            'series': [{'name': '대민포털', 'values': [3, 2, 1]}, {'name': '내부업무', 'values': [1, 1, 2]}, {'name': '연계허브', 'values': [2, 3, 3]}],
                        },
                    },
                ],
            },
            {
                'id': 'S06',
                'title': '3D 멀티리전 토폴로지 & DR 장애 전환 시뮬레이션',
                'semantic_role': '3d_topology',
                'requires_3d': True,
                'dr': True,
                'notes': '여섯 번째 장표는 Three.js r187 3D 멀티리전 토폴로지와 실시간 DR 장애 전환 시나리오 시뮬레이션입니다.',
                'three_spec': {
                    'title': 'Multi-Region Cloud DR 3D Topology',
                    'description': '3D 멀티리전 클라우드 DR 토폴로지: 화살표 키로 회전하고 +/-로 확대할 수 있습니다.',
                    'auto_rotate': True,
                    'nodes': [
                        {'id': 'gslb', 'label': 'GSLB', 'x': 0.0, 'y': 1.5, 'z': 0.0, 'color': '#5EEAD4'},
                        {'id': 'main_dc', 'label': '주센터', 'x': -1.7, 'y': 0.0, 'z': 0.6, 'color': '#38BDF8'},
                        {'id': 'dr_dc', 'label': 'DR센터', 'x': 1.7, 'y': 0.0, 'z': -0.6, 'color': '#F59E0B'},
                        {'id': 'db_sync', 'label': '동기DB', 'x': 0.0, 'y': -1.3, 'z': 0.0, 'color': '#A78BFA'},
                    ],
                    'links': [
                        ['gslb', 'main_dc', '#38BDF8'],
                        ['gslb', 'dr_dc', '#5EEAD4'],
                        ['main_dc', 'db_sync', '#A78BFA'],
                        ['dr_dc', 'db_sync', '#5EEAD4'],
                    ],
                },
                'scenarios': [
                    {'name': '정상 이중화', 'description': '주센터와 DR센터가 Active-Active로 분산 처리 중입니다.', 'active_edges': ['e-main', 'e-dr'], 'degraded_nodes': []},
                    {'name': '주센터 장애 Failover', 'description': '주센터 장애 감지 후 12초 내 DR센터로 전체 트래픽이 전환되었습니다.', 'active_edges': ['e-dr'], 'degraded_nodes': ['s6-main']},
                    {'name': 'Before / After 비교', 'description': '기존 수동 복구(4시간) 대비 자동 페일오버(12초)를 달성했습니다.', 'active_edges': ['e-main', 'e-dr'], 'degraded_nodes': []},
                ],
                'elements': [
                    {'id': 's6-title', 'layer': 'information', 'type': 'text', 'box': [60, 36, 1160, 56], 'text': '3D 멀티리전 토폴로지 & DR 장애 전환 시뮬레이션', 'size': 24, 'bold': True, 'color': '#F8FAFC', 'stage': 0},
                    {'id': 's6-gslb', 'layer': 'semantic', 'type': 'rect', 'box': [180, 125, 220, 74], 'fill': '#0F2E47', 'stroke': '#5EEAD4', 'text': '전역 로드밸런서 (GSLB)', 'size': 15, 'bold': True, 'color': '#CCFBF1', 'stage': 1},
                    {'id': 's6-main', 'layer': 'semantic', 'type': 'rect', 'box': [70, 310, 200, 120], 'fill': '#123352', 'stroke': '#38BDF8', 'text': '주센터 (Active)', 'size': 15, 'bold': True, 'color': '#E0F2FE', 'drRole': 'primary', 'stage': 2},
                    {'id': 's6-dr', 'layer': 'semantic', 'type': 'rect', 'box': [320, 310, 200, 120], 'fill': '#123A3B', 'stroke': '#5EEAD4', 'text': 'DR센터 (Standby/Active)', 'size': 15, 'bold': True, 'color': '#CCFBF1', 'stage': 3},
                    {'id': 's6-edge-1', 'layer': 'semantic', 'type': 'connector', 'from': 's6-gslb', 'to': 's6-main', 'from_port': 2, 'to_port': 0, 'directed': True, 'route': 'elbow', 'edgeId': 'e-main', 'stage': 4},
                    {'id': 's6-edge-2', 'layer': 'semantic', 'type': 'connector', 'from': 's6-gslb', 'to': 's6-dr', 'from_port': 2, 'to_port': 0, 'directed': True, 'route': 'elbow', 'edgeId': 'e-dr', 'stage': 4},
                ],
            },
        ],
    }


def _allowed_offline_request(url: str, resource_type: str, doc_uri: str) -> bool:
    return url.startswith(('data:', 'blob:', 'about:')) or (resource_type == 'document' and url.split('?')[0].split('#')[0] == doc_uri)


def verify_animation_completion_and_parity(
    html_path: Path | str,
    *,
    chromium: str | None = None,
) -> dict[str, Any]:
    """Verify WAAPI animation execution, completion, and final-frame bounding parity vs reduced-motion (UPG-080)."""
    from playwright.sync_api import sync_playwright

    hp = Path(html_path).resolve()
    uri = hp.as_uri()
    exe = find_chromium(chromium)
    errors: list[str] = []
    slide_reports: list[dict[str, Any]] = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(executable_path=exe, args=['--no-sandbox'])
        try:
            # 1) Static reference snapshot with reduced_motion='reduce'
            ctx_static = browser.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='reduce')
            p_static = ctx_static.new_page()
            p_static.goto(uri, wait_until='load', timeout=20000)
            p_static.wait_for_selector('#view', timeout=5000)
            slide_count = p_static.evaluate('window.__APEX_V6__.getVersionInfo().slides')
            static_boxes: list[dict[str, Any]] = []
            for i in range(slide_count):
                p_static.evaluate(f'window.__APEX_V6__.go({i})')
                p_static.wait_for_timeout(40)
                boxes = p_static.evaluate(
                    "() => [...document.querySelectorAll('#view g[data-id]')].map(g => { const r = g.getBoundingClientRect(); return {id: g.dataset.id, x: r.x, y: r.y, w: r.width, h: r.height, op: Number(getComputedStyle(g).opacity)}; })"
                )
                static_boxes.append({b['id']: b for b in boxes})
            ctx_static.close()

            # 2) Animated run with reduced_motion='no-preference', finishAll(), and parity check
            ctx_anim = browser.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='no-preference')
            p_anim = ctx_anim.new_page()
            p_anim.goto(uri, wait_until='load', timeout=20000)
            p_anim.wait_for_selector('#view', timeout=5000)
            for i in range(slide_count):
                p_anim.evaluate(f'window.__APEX_V6__.go({i})')
                p_anim.wait_for_timeout(40)
                m_before = p_anim.evaluate('window.__APEX_V6__.getMotionState()')
                if m_before['count'] == 0:
                    errors.append(f'S{i + 1}: no WAAPI animations created in animated mode')
                p_anim.evaluate('window.__APEX_V6__.finishAllAnimations()')
                p_anim.wait_for_timeout(30)
                anim_boxes = p_anim.evaluate(
                    "() => [...document.querySelectorAll('#view g[data-id]')].map(g => { const r = g.getBoundingClientRect(); return {id: g.dataset.id, x: r.x, y: r.y, w: r.width, h: r.height, op: Number(getComputedStyle(g).opacity)}; })"
                )
                max_delta = 0.0
                low_op: list[str] = []
                ref = static_boxes[i]
                for ab in anim_boxes:
                    if ab['op'] < 0.99:
                        low_op.append(f"{ab['id']}:{ab['op']}")
                    sb = ref.get(ab['id'])
                    if sb:
                        delta = max(abs(ab['x'] - sb['x']), abs(ab['y'] - sb['y']), abs(ab['w'] - sb['w']), abs(ab['h'] - sb['h']))
                        if delta > max_delta:
                            max_delta = delta
                if low_op:
                    errors.append(f'S{i + 1}: elements did not reach opacity=1 after completion: {low_op}')
                if max_delta > 2.5:
                    errors.append(f'S{i + 1}: final-frame layout parity delta {max_delta:.2f}px > 2.5px')
                slide_reports.append({'slide': i + 1, 'animations': m_before['count'], 'max_delta_px': round(max_delta, 3), 'low_opacity': low_op})
            ctx_anim.close()
        finally:
            browser.close()

    return {
        'status': 'PASS' if not errors else 'FAIL',
        'errors': errors,
        'slides': slide_reports,
    }


def verify_runtime_file_uri(
    html_path: Path | str,
    out_dir: Path | str | None = None,
    *,
    chromium: str | None = None,
    check_presenter: bool = True,
    check_2d_fallback: bool = False,
) -> dict[str, Any]:
    """Real file:// direct Playwright verification across 1440x900, 1024x768, and 390x844 viewports.

    Closes P1-09, UPG-072, UPG-073, UPG-074, UPG-075, UPG-078, UPG-079, UPG-080, UPG-094.
    """
    from playwright.sync_api import sync_playwright

    hp = Path(html_path).resolve()
    if is_reparse_link(hp) or not hp.is_file():
        raise FileNotFoundError(f'HTML artifact missing or symlink: {hp}')
    uri = hp.as_uri()
    out_p = Path(out_dir).resolve() if out_dir else None
    if out_p:
        out_p.mkdir(parents=True, exist_ok=True)

    exe = find_chromium(chromium)
    errors: list[str] = []
    external_reqs: list[str] = []
    console_errors: list[str] = []
    page_errors: list[str] = []
    viewport_results: dict[str, Any] = {}
    screenshots: dict[str, str] = {}
    checks: dict[str, Any] = {}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(executable_path=exe, args=['--no-sandbox'])
        ctx = browser.new_context(offline=True, viewport={'width': 1440, 'height': 900}, reduced_motion='no-preference')
        page = ctx.new_page()
        page.on('request', lambda r: None if _allowed_offline_request(r.url, r.resource_type, uri) else external_reqs.append(r.url))
        page.on('pageerror', lambda e: page_errors.append(str(e)))
        page.on('console', lambda m: console_errors.append(m.text) if m.type == 'error' else None)

        try:
            page.goto(uri, wait_until='load', timeout=25000)
            checks['file_direct_open'] = (page.url == uri and page.url.startswith('file://'))
            if not checks['file_direct_open']:
                errors.append(f'URI mismatch: {page.url} != {uri}')
            page.wait_for_selector('#view', timeout=5000)
            page.evaluate('document.fonts.ready')

            ver = page.evaluate('window.__APEX_V6__.getVersionInfo()')
            checks['d3_version_7_9_2'] = ver.get('d3') == '7.9.2'
            checks['three_revision_187'] = ver.get('three') == '187'
            checks['lucian_10_plus'] = (ver.get('lucianComponents') or 0) >= 10
            if not checks['d3_version_7_9_2']:
                errors.append(f'Unexpected D3 version: {ver.get("d3")}')
            if not checks['three_revision_187']:
                errors.append(f'Unexpected Three.js revision: {ver.get("three")}')
            if not checks['lucian_10_plus']:
                errors.append(f'Lucian components < 10: {ver.get("lucianComponents")}')

            slide_count = int(ver.get('slides') or 0)
            checks['slides_present'] = slide_count >= 1

            # Check 3 viewports across ALL slides
            for vw, vh in ((1440, 900), (1024, 768), (390, 844)):
                page.set_viewport_size({'width': vw, 'height': vh})
                page.wait_for_timeout(60)
                vp_pages: list[dict[str, Any]] = []
                for idx in range(slide_count):
                    page.evaluate(f'window.__APEX_V6__.go({idx})')
                    page.wait_for_timeout(45)
                    metrics = page.evaluate(
                        """() => {
                            const nav = document.getElementById('a77-nav');
                            const view = document.getElementById('view');
                            const nr = nav.getBoundingClientRect();
                            const vr = view.getBoundingClientRect();
                            const horizOk = document.documentElement.scrollWidth <= window.innerWidth + 1;
                            const viewInside = vr.width > 0 && vr.height > 0 && vr.left >= -1 && vr.right <= window.innerWidth + 1 && vr.bottom <= nr.top + 2;
                            const navInside = nr.width > 0 && nr.height > 0 && nr.right <= window.innerWidth + 1 && nr.bottom <= window.innerHeight + 1;
                            const unreachable = [];
                            for (const c of nav.querySelectorAll('button, select, input')) {
                                if (c.hidden || c.disabled || !c.getClientRects().length || getComputedStyle(c).visibility === 'hidden') continue;
                                c.scrollIntoView({block: 'nearest', inline: 'nearest'});
                                const r = c.getBoundingClientRect();
                                const hit = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2);
                                if (!(r.width > 0 && r.height > 0 && r.left >= -1 && r.right <= window.innerWidth + 1 && hit && (hit === c || c.contains(hit)))) {
                                    unreachable.push(c.id || c.tagName);
                                }
                            }
                            const chartCount = document.querySelectorAll('.a77-d3-chart').length;
                            const chartMarks = document.querySelectorAll('.a77-d3-chart .d3-mark, .a77-d3-chart .d3-mark-line').length;
                            const reflowCards = document.querySelectorAll('#a77-reflow-cards .u256-card').length;
                            return {horizOk, viewInside, navInside, unreachable, chartCount, chartMarks, reflowCards};
                        }"""
                    )
                    if not metrics['horizOk']:
                        errors.append(f'{vw}x{vh} S{idx + 1}: horizontal overflow detected')
                    if not metrics['viewInside']:
                        errors.append(f'{vw}x{vh} S{idx + 1}: #view geometry outside main area')
                    if not metrics['navInside']:
                        errors.append(f'{vw}x{vh} S{idx + 1}: #a77-nav outside viewport')
                    if metrics['unreachable']:
                        errors.append(f'{vw}x{vh} S{idx + 1}: unreachable controls {metrics["unreachable"]}')
                    if vw == 390 and metrics['reflowCards'] == 0:
                        errors.append(f'390x844 S{idx + 1}: mobile reflow cards missing')
                    vp_pages.append({'slide': idx + 1, **metrics})

                vp_key = f'{vw}x{vh}'
                viewport_results[vp_key] = vp_pages
                checks[f'viewport_{vp_key}'] = all(
                    p['horizOk'] and p['viewInside'] and p['navInside'] and not p['unreachable']
                    for p in vp_pages
                )
                if out_p:
                    page.evaluate('window.__APEX_V6__.go(0)')
                    page.wait_for_timeout(80)
                    shot = out_p / f'runtime_{vp_key}.png'
                    page.screenshot(path=str(shot))
                    screenshots[vp_key] = str(shot)

            # Desktop interactive checks at 1440x900
            page.set_viewport_size({'width': 1440, 'height': 900})
            page.wait_for_timeout(50)

            # Keyboard navigation: ArrowRight / ArrowLeft / End / Home
            page.evaluate('window.__APEX_V6__.go(0)')
            page.locator('#main-stage').focus()
            page.keyboard.press('ArrowRight')
            page.wait_for_timeout(40)
            checks['keyboard_arrow_next'] = page.evaluate('window.__APEX_V6__.getSlideIndex()') == 1
            page.keyboard.press('ArrowLeft')
            page.wait_for_timeout(40)
            checks['keyboard_arrow_prev'] = page.evaluate('window.__APEX_V6__.getSlideIndex()') == 0
            if slide_count > 1:
                page.keyboard.press('End')
                page.wait_for_timeout(40)
                checks['keyboard_end'] = page.evaluate('window.__APEX_V6__.getSlideIndex()') == slide_count - 1
                page.keyboard.press('Home')
                page.wait_for_timeout(40)
                checks['keyboard_home'] = page.evaluate('window.__APEX_V6__.getSlideIndex()') == 0

            # D3 chart morphing check (if slide with morphable chart exists)
            morph_slide = page.evaluate('(() => { const s = document.querySelectorAll("#jump option").length; for (let i=0; i<s; i++) { window.__APEX_V6__.go(i); if (!document.getElementById("a77-morph-btn").hidden) return i; } return -1; })()')
            if morph_slide >= 0:
                before_state = page.evaluate('window.__APEX_V6__.getChartStates()[0]?.state')
                page.locator('#a77-morph-btn').click()
                page.wait_for_timeout(80)
                after_state = page.evaluate('window.__APEX_V6__.getChartStates()[0]?.state')
                checks['d3_chart_morph'] = (before_state != after_state)
                if not checks['d3_chart_morph']:
                    errors.append(f'D3 chart state did not morph: {before_state} -> {after_state}')

            # Three.js 3D slide & keyboard orbit check
            three_slide = page.evaluate('(() => { const s = document.querySelectorAll("#jump option").length; for (let i=0; i<s; i++) { window.__APEX_V6__.go(i); if (!document.getElementById("a77-3d-overlay").hidden) return i; } return -1; })()')
            if three_slide >= 0:
                st3d = page.evaluate('window.__APEX_V6__.get3DState()')
                checks['three_3d_rendered'] = st3d.get('backend') in ('webgl', 'canvas2d') and page.locator('#a77-3d-stage canvas').count() == 1
                yaw_before = page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw')
                page.locator('#a77-3d-stage').focus()
                page.keyboard.press('ArrowRight')
                page.wait_for_timeout(40)
                yaw_after = page.locator('#a77-3d-stage').get_attribute('data-orbit-yaw')
                checks['three_keyboard_orbit'] = (yaw_before != yaw_after)
                if not checks['three_3d_rendered']:
                    errors.append('Three.js 3D canvas not rendered')
                if not checks['three_keyboard_orbit']:
                    errors.append('Three.js 3D keyboard orbit did not update yaw')

            # Failover / scenario tabs check
            scen_slide = page.evaluate('(() => { const s = document.querySelectorAll("#jump option").length; for (let i=0; i<s; i++) { window.__APEX_V6__.go(i); if (!document.getElementById("a77-scenario-tabs").hidden) return i; } return -1; })()')
            if scen_slide >= 0:
                tabs = page.locator('#a77-scenario-tabs .u204-tab')
                if tabs.count() > 1:
                    tabs.nth(1).click()
                    page.wait_for_timeout(40)
                    checks['scenario_tab_switch'] = tabs.nth(1).get_attribute('aria-selected') == 'true'
                    if not checks['scenario_tab_switch']:
                        errors.append('Scenario tab selection failed')
            if not page.locator('#state').is_hidden():
                page.locator('#state').click()
                page.wait_for_timeout(40)
                checks['dr_failover_toggle'] = '정상 복귀' in (page.locator('#state').text_content() or '')

            # Search modal focus trap & Escape restore
            page.locator('#a77-open').focus()
            page.locator('#a77-open').click()
            page.wait_for_timeout(40)
            dlg_open = page.locator('#a77-search-dialog').evaluate('d => d.open')
            page.locator('#a77-search').fill('__NO_MATCH_999__')
            empty_vis = page.locator('#a77-search-empty').is_visible()
            page.keyboard.press('Escape')
            page.wait_for_timeout(40)
            dlg_closed = not page.locator('#a77-search-dialog').evaluate('d => d.open')
            restored_id = page.evaluate('document.activeElement?.id')
            checks['modal_escape_focus_restore'] = bool(dlg_open and empty_vis and dlg_closed and restored_id == 'a77-open')
            if not checks['modal_escape_focus_restore']:
                errors.append(f'Modal focus restore failed: open={dlg_open}, empty={empty_vis}, closed={dlg_closed}, focus={restored_id}')

            # Theme switch check (Lucian #447)
            page.locator('#a56-theme').click()
            page.wait_for_timeout(30)
            checks['theme_switch'] = page.locator('html').get_attribute('data-theme') == 'light'

            # Motion toggle via M key
            page.locator('#main-stage').focus()
            page.keyboard.press('m')
            page.wait_for_timeout(30)
            checks['motion_key_toggle'] = page.evaluate('!window.__APEX_V6__.getMotionState().motionEnabled')
            page.keyboard.press('m')
            page.wait_for_timeout(30)

            # Dual-window BroadcastChannel Presenter Mode sync
            if check_presenter and slide_count >= 2:
                presenter_page = ctx.new_page()
                presenter_page.on('pageerror', lambda e: page_errors.append(str(e)))
                presenter_page.goto(uri + '?mode=presenter', wait_until='load', timeout=20000)
                presenter_page.wait_for_selector('#a77-presenter-console', timeout=5000)
                page.evaluate('window.__APEX_V6__.go(0)')
                page.wait_for_timeout(50)
                page.locator('#next').click()
                presenter_page.wait_for_timeout(120)
                synced_num = presenter_page.locator('#presenter-slide-num').text_content() or ''
                checks['presenter_broadcast_sync'] = synced_num.startswith('2 /')
                if not checks['presenter_broadcast_sync']:
                    errors.append(f'Presenter mode sync failed: {synced_num!r}')
                if out_p:
                    pshot = out_p / 'presenter_mode.png'
                    presenter_page.screenshot(path=str(pshot))
                    screenshots['presenter'] = str(pshot)
                presenter_page.close()

        except Exception as exc:
            errors.append(f'Playwright verification exception: {exc}')
        finally:
            ctx.close()
            browser.close()

    # Run animation completion & parity verification
    parity = verify_animation_completion_and_parity(hp, chromium=chromium)
    checks['animation_completion_parity'] = parity['status'] == 'PASS'
    if parity['errors']:
        errors.extend(parity['errors'])

    if external_reqs:
        errors.append(f'External network requests attempted: {external_reqs}')
    if console_errors:
        errors.append(f'Console errors: {console_errors}')
    if page_errors:
        errors.append(f'Uncaught page errors: {page_errors}')

    report = {
        'status': 'PASS_FILE_URI_OFFLINE' if not errors else 'BLOCKED',
        'file_uri': uri,
        'html_sha256': sha(hp),
        'checks': checks,
        'viewports': viewport_results,
        'animation_parity': parity,
        'external_requests': external_reqs,
        'console_errors': console_errors,
        'page_errors': page_errors,
        'screenshots': screenshots,
        'errors': errors,
    }
    if out_p:
        save(out_p / 'file_uri_verification_report.json', report)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description='Compile and verify APEX V6.0.0 Offline HTML Runtime.')
    sub = parser.add_subparsers(dest='cmd', required=True)

    c = sub.add_parser('showcase', help='Build showcase V6 HTML and optionally run file:// verification')
    c.add_argument('--out-html', required=True)
    c.add_argument('--verify-dir')

    v = sub.add_parser('verify', help='Verify an existing V6 HTML file directly via file://')
    v.add_argument('html')
    v.add_argument('--out-dir', required=True)

    args = parser.parse_args()
    if args.cmd == 'showcase':
        comp = compile_runtime_v6(build_showcase_deck(), args.out_html)
        res = {'compile': comp}
        if args.verify_dir:
            res['verify'] = verify_runtime_file_uri(args.out_html, args.verify_dir)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if not args.verify_dir or res['verify']['status'] == 'PASS_FILE_URI_OFFLINE' else 2
    else:
        res = verify_runtime_file_uri(args.html, args.out_dir)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['status'] == 'PASS_FILE_URI_OFFLINE' else 2


if __name__ == '__main__':
    raise SystemExit(main())
