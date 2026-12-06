"""Offline unit and integration tests for APEX V7.0.0 Visual Render Bridge (`apex86_visual_bridge.py`)."""
from __future__ import annotations

import contextlib
import io
import json
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from defusedxml.ElementTree import fromstring as safe_xml
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex83_design_profiles as a83  # noqa: E402
import apex86_visual_bridge as vb  # noqa: E402
from apex56_integrity import DOTS, sha  # noqa: E402
from apex_platform import symlink_or_simulated  # noqa: E402


REPO_ROOT = SCRIPTS_DIR.parent.parent.parent
OWNED_FILES = [
    SCRIPTS_DIR / 'apex86_visual_bridge.py',
    SCRIPTS_DIR / 'test_apex86.py',
    REPO_ROOT / 'skills' / 'visual-render-bridge' / 'SKILL.md',
]
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


def _full_9_archetype_specs() -> list[dict]:
    return [
        {
            'archetype': 'cover_executive',
            'title': '공공 클라우드 DR 고도화 제안',
            'subtitle': '무중단 Active-Active 전환 및 4계층 아키텍처',
            'kpis': [
                {'label': '목표 RTO', 'value': '15분 이하'},
                {'label': '목표 RPO', 'value': '0초'},
                {'label': '가용성 목표', 'value': '99.99%'},
                {'label': '품질 게이트', 'value': 'Fail-Closed'},
            ],
        },
        {
            'archetype': 'strategy_pillars',
            'title': '4대 핵심 추진 전략',
            'csf_banner': '원문 요구사항 전수 추적 및 무중단 장애 전환 체계 확립',
            'pillars': [
                {'title': '무중단 전환', 'summary': 'RTO 15분 이하 달성', 'items': ['이중화 구성', '모의훈련 자동화']},
                {'title': '제로트러스트 보안', 'summary': '전 구간 암호화 및 MFA', 'items': ['구간별 망분리', '상시 취약점 점검']},
                {'title': '데이터 거버넌스', 'summary': '표준 메타데이터 정합성', 'items': ['실시간 동기 복제', '품질 검증 자동화']},
            ],
        },
        {
            'archetype': 'architecture_layered',
            'title': '목표 4계층 시스템 아키텍처',
            'layers': [
                {'name': '채널 계층', 'components': ['대민 포털', '모바일 앱', 'API 게이트웨이']},
                {'name': '응용 계층', 'components': ['마이크로서비스', '워크플로우', '연계 허브']},
                {'name': '데이터 계층', 'components': ['이중화 DBMS', '데이터 레이크', 'RAG 인덱스']},
                {'name': '인프라 계층', 'components': ['쿠버네티스', 'Active-Active DR', '통합 관제']},
            ],
        },
        {
            'archetype': 'requirement_bento',
            'title': '핵심 요구사항 상세 대응',
            'requirements': [
                {
                    'req_id': 'SFR-001',
                    'title': '무중단 재해복구 전환 체계 구축',
                    'source_ref': 'RFP 제3장 3.2.1절',
                    'understanding': '주센터 장애 발생 시 15분 이내 DR센터 자동 전환 요구',
                    'strategy': 'Active-Active 기반 GSLB 자동 트래픽 전환 아키텍처 적용',
                    'methodology': '컨테이너 멀티클러스터 페더레이션 및 동기 스토리지 복제',
                    'process': '현황분석 -> 이중화설계 -> 모의훈련 -> 인수검증 단계 수행',
                    'deliverables': 'DR 기본설계서, 장애전환 절차서, 모의훈련 결과서',
                    'rnr': 'PM 총괄, 클라우드 아키텍트 설계, 품질관리팀 독립검증',
                    'verification': '분기별 장애전환 모의훈련 및 목표 RTO/RPO 실측 통과',
                    'evidence': 'RFP 원문 요구사항 추적 매트릭스(RTM) 1대1 매핑 완료',
                }
            ],
        },
        {
            'archetype': 'evaluation_split_chart',
            'title': '평가항목별 배점 및 대응 전략',
            'criteria': [
                {'item': '전략 및 방법론', 'weight': 25, 'focus': '원문 요구사항 전수 대응', 'slide_ref': 'S02-S04'},
                {'item': '기술 및 기능', 'weight': 30, 'focus': '4계층 이중화 설계', 'slide_ref': 'S05-S07'},
                {'item': '성능 및 품질', 'weight': 20, 'focus': '정량 SLA 검증 체계', 'slide_ref': 'S08-S09'},
                {'item': '사업관리', 'weight': 15, 'focus': 'WBS 주공정 및 RAID 통제', 'slide_ref': 'S10-S12'},
                {'item': '보안 및 지원', 'weight': 10, 'focus': 'Zero Trust 및 DR 훈련', 'slide_ref': 'S13'},
            ],
        },
        {
            'archetype': 'wbs_gantt_timeline',
            'title': 'WBS 마스터 일정 및 주공정',
            'tasks': [
                {'id': 'T1', 'name': '착수 및 현황분석', 'es': 0, 'duration_weeks': 3, 'is_critical': True, 'actual_pct': 1.0},
                {'id': 'T2', 'name': '아키텍처 설계', 'es': 3, 'duration_weeks': 4, 'is_critical': True, 'actual_pct': 0.75},
                {'id': 'T3', 'name': '보안 기준 수립', 'es': 4, 'duration_weeks': 3, 'is_critical': False, 'actual_pct': 0.50},
                {'id': 'T4', 'name': '핵심 모듈 구현', 'es': 7, 'duration_weeks': 5, 'is_critical': True, 'actual_pct': 0.25},
                {'id': 'T5', 'name': '통합 시험 및 인수', 'es': 12, 'duration_weeks': 3, 'is_critical': True, 'actual_pct': 0.0},
            ],
            'critical_path': ['T1', 'T2', 'T4', 'T5'],
            'total_duration_weeks': 15,
        },
        {
            'archetype': 'evm_sla_scorecard',
            'title': 'EVM 및 SLA 정량 성과 관리',
            'kpis': [
                {'label': 'SPI', 'value': '1.040', 'status': '정상'},
                {'label': 'CPI', 'value': '1.020', 'status': '정상'},
                {'label': 'SLA 달성률', 'value': '99.6%', 'status': '목표 초과'},
                {'label': '단가 항목', 'value': vb.VENDOR_CONFIRM_TAG, 'status': '분리 관리'},
            ],
            'rows': [
                {'name': '가용성', 'target': '99.95%', 'actual': '99.98%', 'numeric_value': 99.98, 'status': '달성'},
                {'name': 'MTTR', 'target': '15분', 'actual': '11분', 'numeric_value': 11, 'status': '달성'},
                {'name': '취약점 조치', 'target': '100%', 'actual': '100%', 'numeric_value': 100, 'status': '달성'},
                {'name': '백업 검증', 'target': '100%', 'actual': vb.VENDOR_CONFIRM_TAG, 'numeric_value': 95, 'status': '대기'},
            ],
        },
        {
            'archetype': 'raid_matrix_2x2',
            'title': 'RAID 위험 매트릭스 및 완화 방안',
            'items': [
                {'id': 'R-01', 'type': '위험', 'title': '데이터 이관 지연', 'probability': 4, 'impact': 5, 'mitigation': '사전 모의이관 3회 실시', 'verification': '이관 리허설 결과서'},
                {'id': 'R-02', 'type': '위험', 'title': '연계 규격 변경', 'probability': 4, 'impact': 2, 'mitigation': '인터페이스 정의서 조기 동결', 'verification': '통합 연계시험서'},
                {'id': 'I-01', 'type': '이슈', 'title': '테스트 환경 부족', 'probability': 2, 'impact': 4, 'mitigation': '스테이징 컨테이너 자동 배포', 'verification': '환경 점검표'},
                {'id': 'A-01', 'type': '가정', 'title': '유관기관 협조', 'probability': 1, 'impact': 2, 'mitigation': '주간 협의체 운영', 'verification': '주간 회의록'},
            ],
        },
        {
            'archetype': 'evidence_guard_split',
            'title': '원문 검증 및 제안사 확인 필요 항목 분리',
            'verified_items': [
                {'source': 'RFP 3.2', 'title': '4계층 아키텍처 분리 요건', 'detail': '웹, 응용, 데이터, 인프라 계층 분리 명시'},
                {'source': 'RFP 5.1', 'title': '단계별 필수 산출물 목록', 'detail': '설계서, 시험결과서, 매뉴얼 제출 기준'},
            ],
            'unconfirmed_items': [
                {'item': '유사 사업 수행실적 건수', 'reason': '제안사 실적증명서 미제출', 'required_doc': '실적증명서 사본'},
                {'item': '투입인력 등급 및 확정 단가', 'reason': '제안사 확정 견적 미확인', 'required_doc': '인력투입확인서 및 가격제안서'},
            ],
        },
    ]


class TestApex86VisualBridge(unittest.TestCase):
    def test_01_owned_files_lf_nobom_zero_middle_dots(self) -> None:
        for fp in OWNED_FILES:
            self.assertTrue(fp.is_file(), f'missing owned file: {fp}')
            raw = fp.read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'BOM found in {fp}')
            self.assertNotIn(b'\r\n', raw, f'CRLF found in {fp}')
            text = raw.decode('utf-8')
            for dot in DOTS:
                self.assertNotIn(dot, text, f'middle dot {repr(dot)} found in {fp}')

    def test_02_skill_yaml_frontmatter_and_zero_network_imports(self) -> None:
        skill_md = (REPO_ROOT / 'skills' / 'visual-render-bridge' / 'SKILL.md').read_text(encoding='utf-8')
        self.assertTrue(skill_md.startswith('---\nname: visual-render-bridge\n'))
        src = (SCRIPTS_DIR / 'apex86_visual_bridge.py').read_text(encoding='utf-8')
        for mod in ('urllib', 'requests', 'httpx', 'aiohttp', 'http.client', 'socket'):
            self.assertIsNone(re.search(rf'^\s*(?:import|from)\s+{re.escape(mod)}\b', src, re.M), f'network import {mod} prohibited')

    def test_03_archetype_pattern_map_matches_visual_patterns_json(self) -> None:
        self.assertEqual(len(vb.ARCHETYPES), 9)
        patterns = json.loads((REPO_ROOT / 'skills' / 'consulting-ppt-master' / 'references' / 'visual-patterns.json').read_text(encoding='utf-8'))
        valid_ids = {p['id'] for p in patterns['patterns']}
        for arch in vb.ARCHETYPES:
            pid = vb.ARCHETYPE_PATTERN_MAP[arch]['pattern_id']
            self.assertIn(pid, valid_ids, f'{arch} maps to unknown pattern {pid}')

    def test_04_wcag_contrast_safety_never_hardcodes_white_on_light_amber_cyan(self) -> None:
        light_fills = ('#FDE047', '#F59E0B', '#22D3EE', '#38BDF8', '#F8FAFC', '#E2E8F0', '#5EEAD4')
        for fill in light_fills:
            fg = vb.resolve_wcag_text_color(fill, '#FFFFFF')
            self.assertNotEqual(fg, '#FFFFFF', f'Must not pick white on bright fill {fill}')
            self.assertGreaterEqual(a83.contrast_ratio(fg, fill), 4.5, f'WCAG AA failed for {fg} on {fill}')

        pal = vb.normalize_palette({
            'bg': '#FFFFFF',
            'surface': '#F1F5F9',
            'ink': '#0F172A',
            'muted': '#475569',
            'line': '#CBD5E1',
            'accent': '#22D3EE',
            'accent_secondary': '#FDE047',
            'highlight': '#F59E0B',
        }, theme='light')
        self.assertGreaterEqual(a83.contrast_ratio(pal['on_accent'], pal['accent']), 4.5)
        self.assertGreaterEqual(a83.contrast_ratio(pal['on_highlight'], pal['highlight']), 4.5)
        self.assertGreaterEqual(a83.contrast_ratio(pal['on_accent_secondary'], pal['accent_secondary']), 4.5)
        self.assertGreaterEqual(a83.contrast_ratio(pal['accent_on_surface'], pal['surface']), 4.5)

    def test_05_compose_all_9_archetypes_native_ooxml(self) -> None:
        specs = _full_9_archetype_specs()
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'diverse_9.pptx'
            res = vb.compose_diverse_deck_pptx(specs, out_pptx, deck_title='V7 제안 발표 덱')
            self.assertEqual(res['status'], 'PPTX_COMPOSED')
            self.assertEqual(res['slide_count'], 9)
            self.assertEqual(set(res['archetypes_used']), set(vb.ARCHETYPES))

            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 9)
            # Slide 5: evaluation_split_chart has table + BAR_CLUSTERED chart
            s5_charts = [sh.chart for sh in prs.slides[4].shapes if sh.has_chart]
            s5_tables = [sh for sh in prs.slides[4].shapes if sh.has_table]
            self.assertEqual(len(s5_charts), 1)
            self.assertEqual(s5_charts[0].chart_type, XL_CHART_TYPE.BAR_CLUSTERED)
            self.assertEqual(len(s5_tables), 1)

            # Slide 7: evm_sla_scorecard has KPI cards + COLUMN_CLUSTERED chart + table
            s7_charts = [sh.chart for sh in prs.slides[6].shapes if sh.has_chart]
            s7_tables = [sh for sh in prs.slides[6].shapes if sh.has_table]
            self.assertEqual(len(s7_charts), 1)
            self.assertEqual(s7_charts[0].chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)
            self.assertEqual(len(s7_tables), 1)

    def test_06_pretendard_bound_across_latin_ea_cs_slots(self) -> None:
        specs = _full_9_archetype_specs()
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'fonts.pptx'
            vb.compose_diverse_deck_pptx(specs, out_pptx)
            with zipfile.ZipFile(out_pptx, 'r') as zf:
                slide_xmls = [n for n in zf.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)]
                self.assertEqual(len(slide_xmls), 9)
                run_count = 0
                for sname in slide_xmls:
                    root = safe_xml(zf.read(sname))
                    for r_el in root.iter(f'{{{NS_A}}}r'):
                        run_count += 1
                        rpr = r_el.find(f'{{{NS_A}}}rPr')
                        self.assertIsNotNone(rpr)
                        latin_node = rpr.find(f'{{{NS_A}}}latin')
                        self.assertIsNotNone(latin_node, f'missing a:latin in {sname}')
                        self.assertTrue((latin_node.get('typeface') or '').strip())
                        for slot in ('ea', 'cs'):
                            node = rpr.find(f'{{{NS_A}}}{slot}')
                            self.assertIsNotNone(node, f'missing a:{slot} in {sname}')
                            self.assertEqual(node.get('typeface'), 'Pretendard')
                        t_el = r_el.find(f'{{{NS_A}}}t')
                        txt = (t_el.text or '') if t_el is not None else ''
                        for dot in DOTS:
                            self.assertNotIn(dot, txt)
                self.assertGreater(run_count, 50)

            # Explicit heading_font / body_font binding in a:latin while preserving Pretendard in a:ea/a:cs
            custom_font_pptx = Path(td) / 'custom_fonts.pptx'
            vb.compose_diverse_deck_pptx(
                [{
                    'archetype': 'strategy_pillars',
                    'title': 'Typography Heading Test',
                    'typography': {'heading_font': 'Georgia, Pretendard', 'body_font': 'Inter, Pretendard', 'mono_font': 'JetBrains Mono'},
                }],
                custom_font_pptx,
            )
            with zipfile.ZipFile(custom_font_pptx, 'r') as zf:
                root = safe_xml(zf.read('ppt/slides/slide1.xml'))
                latins = {
                    el.get('typeface')
                    for el in root.iter(f'{{{NS_A}}}latin')
                }
                eas = {
                    el.get('typeface')
                    for el in root.iter(f'{{{NS_A}}}ea')
                }
                css = {
                    el.get('typeface')
                    for el in root.iter(f'{{{NS_A}}}cs')
                }
                self.assertIn('Georgia', latins)
                self.assertIn('Inter', latins)
                self.assertEqual(eas, {'Pretendard'})
                self.assertEqual(css, {'Pretendard'})

    def test_07_profile_specs_consumes_palette_typography_and_grammar(self) -> None:
        custom_profiles = {
            'executive_strategy': {
                'id': 'D-TEST',
                'name': 'Custom Amber',
                'theme': 'light',
                'palette': {
                    'bg': '#FFFBEB',
                    'surface': '#FFFFFF',
                    'ink': '#1E293B',
                    'muted': '#475569',
                    'line': '#FCD34D',
                    'accent': '#F59E0B',
                    'accent_secondary': '#22D3EE',
                    'highlight': '#FACC15',
                    'on_accent': '#0F172A',
                    'on_highlight': '#0F172A',
                },
                'typography': {'title_pt': 22, 'body_pt': 11, 'caption_pt': 9.5, 'heading_weight': 'semibold'},
                'visual_grammar': {'grid_columns': 12, 'elevation': 'soft-card', 'border_style': 'rounded-12px', 'chart_style': 'nyt'},
            }
        }
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'custom_profile.pptx'
            res = vb.compose_diverse_deck_pptx(
                [{'archetype': 'strategy_pillars', 'title': '커스텀 프로파일 적용 검증'}],
                out_pptx,
                profile_specs=custom_profiles,
            )
            self.assertEqual(res['profiles_used'], ['D-TEST'])
            prs = Presentation(str(out_pptx))
            rounded_shapes = [
                sh for sh in prs.slides[0].shapes
                if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.ROUNDED_RECTANGLE
            ]
            self.assertGreater(len(rounded_shapes), 0)

    def test_08_requirement_bento_no_cramped_table_no_truncation_auto_pagination(self) -> None:
        long_method = (
            'Kubernetes 멀티클러스터 기반의 액티브 액티브 페더레이션과 동기식 스토리지 복제를 결합하여 '
            '주센터 장애 시 15분 이내 자동 트래픽 전환을 보장한다. '
            '또한 API 게이트웨이 단에서 회로차단기와 적응형 타임아웃을 적용하고, '
            '데이터 계층에서는 변경 데이터 캡처(CDC) 기반 무결성 검증 파이프라인을 상시 가동하여 '
            '전환 직후 데이터 유실률 0건을 객관적 지표로 입증한다. '
            '추가로 분기별 자동화 카오스 엔지니어링 리허설과 감리 점검 기준을 연동하여 운영 신뢰도를 극대화한다.'
        )
        long_verif = (
            '단위시험, 통합시험, 성능부하시험(평시 대비 3배 부하), 보안 취약점 진단, '
            '실전 재해복구 모의훈련 3회 연속 RTO 15분 이내 달성 및 인수시험 체크리스트 100% 충족 여부를 '
            '발주기관 담당자 입회 하에 시험결과보고서로 공식 검증 완료한다.'
        )
        spec = {
            'archetype': 'requirement_bento',
            'title': '요구사항 상세 대응',
            'zone_char_budget': 160,
            'requirements': [
                {
                    'req_id': 'SFR-101',
                    'title': '고신뢰 무중단 재해복구 구현',
                    'understanding': '핵심 대민 업무의 연속성 보장 및 무중단 장애 복구 필수',
                    'strategy': 'Active-Active 이중화 및 자동 페일오버 오케스트레이션',
                    'methodology': long_method,
                    'process': '1단계 현황진단, 2단계 설계, 3단계 이중화구축, 4단계 모의훈련',
                    'deliverables': '아키텍처 설계서, 장애복구 매뉴얼, 모의훈련 결과서',
                    'rnr': 'PM 총괄, 인프라 리더 설계, 품질관리 독립검증',
                    'verification': long_verif,
                    'evidence': 'RFP 제3장 3.2절 원문 추적 1대1 매핑',
                },
                {
                    'req_id': 'SER-201',
                    'title': '제로트러스트 구간 보안 통제',
                    'understanding': '전 구간 동적 인증 및 망간 암호화 전송 의무화',
                    'strategy': '마이크로 세그멘테이션 및 통합 키관리(KMS) 연동',
                    'methodology': 'mTLS 상호인증 및 실시간 이상행위 탐지 정책 적용',
                    'process': '정책정의 -> 경계구축 -> 모의해킹 -> 보안감리',
                    'deliverables': '보안아키텍처 정의서, 취약점 조치 결과서',
                    'rnr': '보안아키텍트, 관제담당자, 정보보호책임자',
                    'verification': '보안성 심의 및 모의침투 테스트 결함 0건 확인',
                    'evidence': 'RFP 제4장 보안요구사항 원문 근거 매핑',
                },
            ],
        }
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'req_bento.pptx'
            res = vb.compose_diverse_deck_pptx([spec], out_pptx)
            self.assertGreaterEqual(res['slide_count'], 3)
            prs = Presentation(str(out_pptx))
            all_text = []
            for sl in prs.slides:
                # No cramped table in requirement_bento
                self.assertEqual([sh for sh in sl.shapes if sh.has_table], [])
                for sh in sl.shapes:
                    if sh.has_text_frame:
                        all_text.append(sh.text_frame.text)
            joined = ' '.join(all_text)
            self.assertIn('SFR-101', joined)
            self.assertIn('SER-201', joined)
            self.assertIn('운영 신뢰도를 극대화한다.', joined)
            self.assertIn('시험결과보고서로 공식 검증 완료한다.', joined)

    def test_09_wbs_gantt_auto_pagination_over_8_tasks(self) -> None:
        tasks = [
            {'id': f'T{i:02d}', 'name': f'공정 작업 {i}', 'es': (i - 1) * 2, 'duration_weeks': 3, 'is_critical': i in (1, 5, 9, 13), 'actual_pct': 0.5}
            for i in range(1, 14)
        ]
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'wbs_paginated.pptx'
            res = vb.compose_diverse_deck_pptx(
                [{'archetype': 'wbs_gantt_timeline', 'title': 'WBS 마스터 일정', 'tasks': tasks, 'total_duration_weeks': 28}],
                out_pptx,
            )
            self.assertEqual(res['slide_count'], 2)
            self.assertIn('(1/2)', res['slides_meta'][0]['title'])
            self.assertIn('(2/2)', res['slides_meta'][1]['title'])

            prs = Presentation(str(out_pptx))
            bars_p1 = [sh for sh in prs.slides[0].shapes if sh.name.startswith('GANTT_BAR_')]
            bars_p2 = [sh for sh in prs.slides[1].shapes if sh.name.startswith('GANTT_BAR_')]
            self.assertEqual(len(bars_p1), 8)
            self.assertEqual(len(bars_p2), 5)
            cp_texts = [sh.text_frame.text for sh in bars_p1 + bars_p2 if '[CP]' in sh.text_frame.text]
            self.assertEqual(len(cp_texts), 4)

    def test_10_raid_matrix_2x2_auto_pagination_and_quadrant_placement(self) -> None:
        items = [
            {'id': f'R-{i:02d}', 'type': '위험', 'title': f'위험 항목 {i}', 'probability': (i % 5) + 1, 'impact': ((i + 2) % 5) + 1, 'mitigation': f'완화조치 {i}', 'verification': f'검증수단 {i}'}
            for i in range(1, 10)
        ]
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'raid.pptx'
            res = vb.compose_diverse_deck_pptx(
                [{'archetype': 'raid_matrix_2x2', 'title': 'RAID 위험 매트릭스', 'items': items}],
                out_pptx,
            )
            self.assertEqual(res['slide_count'], 2)
            self.assertIn('(1/2)', res['slides_meta'][0]['title'])
            self.assertIn('(2/2)', res['slides_meta'][1]['title'])
            prs = Presentation(str(out_pptx))
            quads = [sh for sh in prs.slides[0].shapes if sh.name.startswith('RAID_QUAD_')]
            self.assertEqual(len(quads), 4)
            tbls = [sh for sh in prs.slides[0].shapes if sh.has_table]
            self.assertEqual(len(tbls), 1)
            self.assertEqual(len(tbls[0].table.rows), 7)  # header + 6 rows

    def test_11_evaluation_and_evm_scorecard_pagination_and_native_charts(self) -> None:
        criteria = [{'item': f'평가항목 {i}', 'weight': 10 + i, 'focus': f'대응 {i}', 'slide_ref': f'S{i:02d}'} for i in range(1, 10)]
        metrics = [{'name': f'SLA-{i}', 'target': '99%', 'actual': '99.5%', 'numeric_value': 99.5, 'status': '달성'} for i in range(1, 10)]
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'eval_evm.pptx'
            res = vb.compose_diverse_deck_pptx([
                {'archetype': 'evaluation_split_chart', 'title': '평가 배점', 'criteria': criteria},
                {'archetype': 'evm_sla_scorecard', 'title': 'SLA 스코어카드', 'rows': metrics},
            ], out_pptx)
            self.assertEqual(res['slide_count'], 4)
            prs = Presentation(str(out_pptx))
            self.assertEqual(prs.slides[0].shapes[-1].chart.chart_type if prs.slides[0].shapes[-1].has_chart else [s.chart.chart_type for s in prs.slides[0].shapes if s.has_chart][0], XL_CHART_TYPE.BAR_CLUSTERED)
            self.assertEqual([s.chart.chart_type for s in prs.slides[2].shapes if s.has_chart][0], XL_CHART_TYPE.COLUMN_CLUSTERED)

    def test_12_evidence_guard_split_separates_verified_and_vendor_confirm(self) -> None:
        verified = [{'source': f'RFP-{i}', 'title': f'검증 사실 {i}', 'detail': '근거 확인'} for i in range(1, 7)]
        unconfirmed = [{'item': f'미확인 항목 {i}', 'reason': '증빙 없음', 'required_doc': '실적증명서'} for i in range(1, 7)]
        with tempfile.TemporaryDirectory() as td:
            out_pptx = Path(td) / 'guard.pptx'
            res = vb.compose_diverse_deck_pptx(
                [{'archetype': 'evidence_guard_split', 'title': '증빙 분리 검증', 'verified_items': verified, 'unconfirmed_items': unconfirmed}],
                out_pptx,
            )
            self.assertEqual(res['slide_count'], 2)
            prs = Presentation(str(out_pptx))
            txt = ' '.join(sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame)
            self.assertIn(vb.VENDOR_CONFIRM_TAG, txt)
            self.assertIn('VERIFIED', txt)

    def test_13_customer_template_lock_preserves_master_layouts_logos_and_source_sha(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tpl_path = Path(td) / 'customer_master.pptx'
            tpl = Presentation()
            tpl.slide_width = Inches(13.333333)
            tpl.slide_height = Inches(7.5)
            # Add a logo shape directly to the slide master spTree (preserving corporate logo)
            master_tree = tpl.slide_masters[0].shapes._spTree
            tmp_slide = tpl.slides.add_slide(tpl.slide_layouts[6])
            logo = tmp_slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.2), Inches(0.2), Inches(0.8), Inches(0.4))
            logo.name = 'CUSTOMER_CORP_LOGO'
            logo.text_frame.text = 'CORP'
            master_tree.append(logo._element)
            # Remove helper slide reference cleanly or keep as existing cover
            tmp_slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text_frame.text = 'CUSTOMER EXISTING COVER'
            tpl.save(str(tpl_path))
            tpl_sha_before = sha(tpl_path)

            out_pptx = Path(td) / 'locked_out.pptx'
            res = vb.compose_diverse_deck_pptx(
                [
                    {'archetype': 'strategy_pillars', 'title': '고객 템플릿 기반 전략'},
                    {'archetype': 'wbs_gantt_timeline', 'title': '고객 템플릿 기반 공정표'},
                ],
                out_pptx,
                template_pptx=tpl_path,
            )
            self.assertEqual(sha(tpl_path), tpl_sha_before)
            self.assertTrue(res['template_locked'])
            self.assertEqual(res['template_preserved_slides'], 1)
            self.assertEqual(res['slide_count'], 3)

            out_prs = Presentation(str(out_pptx))
            master_names = [sh.name for sh in out_prs.slide_masters[0].shapes]
            self.assertIn('CUSTOMER_CORP_LOGO', master_names)
            self.assertEqual(out_prs.slides[0].shapes[0].text_frame.text, 'CUSTOMER EXISTING COVER')
            # Appended slides must have zero stray placeholder shapes
            for s_idx in (1, 2):
                self.assertEqual([sh for sh in out_prs.slides[s_idx].shapes if sh.is_placeholder], [])

    def test_14_template_lock_rejects_symlink_reparse_point(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            real_tpl = tdp / 'real.pptx'
            Presentation().save(str(real_tpl))
            link_tpl = tdp / 'link.pptx'
            with symlink_or_simulated(link_tpl, real_tpl):
                with self.assertRaises(FileNotFoundError):
                    vb.compose_diverse_deck_pptx(
                        [{'archetype': 'cover_executive', 'title': '심볼릭 링크 차단 테스트'}],
                        tdp / 'out.pptx',
                        template_pptx=link_tpl,
                    )

    def test_15_audit_fail_closed_when_run_render_false_or_no_libreoffice(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            ppt = tdp / 'deck.pptx'
            vb.compose_diverse_deck_pptx([{'archetype': 'cover_executive', 'title': '감사 테스트'}], ppt)

            r_skip = vb.audit_deck_visual_and_diversity(ppt, tdp / 'aud1', run_render=False)
            self.assertEqual(r_skip['status'], 'STATIC_ONLY_UNVERIFIED')
            self.assertFalse(r_skip['render_executed'])

            with patch.object(vb, 'find_libreoffice', return_value=None):
                r_nolo = vb.audit_deck_visual_and_diversity(ppt, tdp / 'aud2', run_render=True)
                self.assertEqual(r_nolo['status'], 'STATIC_ONLY_UNVERIFIED')
                self.assertFalse(r_nolo['render_executed'])

    def test_16_audit_with_mocked_render_and_visual_qa_pass_vs_fail(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            ppt = tdp / 'deck2.pptx'
            vb.compose_diverse_deck_pptx([
                {'archetype': 'cover_executive', 'title': '표지'},
                {'archetype': 'architecture_layered', 'title': '아키텍처'},
            ], ppt)

            fp_a = ('0' * 128) + ('1' * 128)
            fp_b = ('10' * 128)
            pass_scan = {
                'status': 'SCREEN_PASS_ONLY',
                'critical': [],
                'warnings': [],
                'pages': [
                    {'slide': 1, 'fingerprint': fp_a},
                    {'slide': 2, 'fingerprint': fp_b},
                ],
                'pdf_sha256': 'abc123',
            }

            def fake_render(src_ppt: Path, dst_pdf: Path) -> None:
                dst_pdf.write_bytes(b'%PDF-1.4\n')

            with patch.object(vb, 'find_libreoffice', return_value='soffice'), \
                 patch('apex57_pipeline.render_pdf', side_effect=fake_render), \
                 patch('apex56_visual_qa.scan', return_value=pass_scan):
                res_ok = vb.audit_deck_visual_and_diversity(ppt, tdp / 'ok', run_render=True)
                self.assertEqual(res_ok['status'], 'VISUAL_RENDER_VERIFIED')
                self.assertTrue(res_ok['render_executed'])
                self.assertEqual(res_ok['diversity']['min_hamming_distance'], 128)
                self.assertEqual(res_ok['diversity']['similar_pairs'], [])

            fail_scan = {
                'status': 'BLOCKED',
                'critical': [{'slide': 2, 'type': 'outside_canvas', 'text': 'clipped'}],
                'warnings': [],
                'pages': [
                    {'slide': 1, 'fingerprint': fp_a},
                    {'slide': 2, 'fingerprint': fp_b},
                ],
                'pdf_sha256': 'abc123',
            }
            with patch.object(vb, 'find_libreoffice', return_value='soffice'), \
                 patch('apex57_pipeline.render_pdf', side_effect=fake_render), \
                 patch('apex56_visual_qa.scan', return_value=fail_scan):
                res_bad = vb.audit_deck_visual_and_diversity(ppt, tdp / 'bad', run_render=True)
                self.assertEqual(res_bad['status'], 'VISUAL_RENDER_FAILED')
                self.assertGreater(len(res_bad['errors']), 0)

    def test_17_build_v7_interactive_html_inlines_d3_v792_zero_external_urls(self) -> None:
        specs = _full_9_archetype_specs()
        with tempfile.TemporaryDirectory() as td:
            out_html = Path(td) / 'deck.html'
            res = vb.build_v7_interactive_html({'title': 'APEX V7 HTML 테스트', 'slides': specs}, out_html, mode='proposal')
            self.assertEqual(res['status'], 'HTML_COMPILED_OFFLINE')
            self.assertEqual(res['d3_version'], '7.9.2')
            self.assertEqual(res['external_urls'], 0)

            text = out_html.read_text(encoding='utf-8')
            self.assertIn("connect-src 'none'", text)
            self.assertIn('7.9.2', text)
            from apex77_runtime_v6 import load_verified_vendor_bundles
            d3_code = load_verified_vendor_bundles()['d3_code']
            self.assertIn(d3_code, text)
            non_vendor_html = text.replace(d3_code, '/*VENDOR_D3_VERIFIED*/')
            self.assertIsNone(re.search(r'(?:https?|wss?)://', non_vendor_html, re.I))
            for dot in DOTS:
                self.assertNotIn(dot, text)
            self.assertIn('search-input', text)
            self.assertIn('filter-guard', text)
            self.assertIn('390px', text)
            self.assertIn('1024px', text)

    def test_18_build_v7_interactive_html_rejects_external_urls_and_strips_dots(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            with self.assertRaises(ValueError):
                vb.build_v7_interactive_html(
                    {'title': 'Bad', 'slides': [{'archetype': 'cover_executive', 'title': 'https://evil.example/a.js'}]},
                    Path(td) / 'bad.html',
                )
            dot_title = '클라우드\u00b7보안\u318d전환\u30fb전략'
            out_html = Path(td) / 'clean.html'
            vb.build_v7_interactive_html(
                {'title': dot_title, 'slides': [{'archetype': 'cover_executive', 'title': dot_title}]},
                out_html,
            )
            html_txt = out_html.read_text(encoding='utf-8')
            for dot in DOTS:
                self.assertNotIn(dot, html_txt)

    def test_19_verify_html_3viewports_unavailable_and_fail_closed(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            out_html = tdp / 'v7.html'
            vb.build_v7_interactive_html({'title': 'VP Check', 'slides': _full_9_archetype_specs()[:3]}, out_html)

            with patch('playwright.sync_api.sync_playwright', side_effect=RuntimeError("Executable doesn't exist")):
                rep_unavail = vb.verify_html_3viewports(out_html, tdp / 'vp_unavail')
                self.assertEqual(rep_unavail['status'], 'PLAYWRIGHT_UNAVAILABLE')

            with patch('playwright.sync_api.sync_playwright', side_effect=RuntimeError('Unexpected browser failure')):
                rep_fail = vb.verify_html_3viewports(out_html, tdp / 'vp_fail')
                self.assertEqual(rep_fail['status'], 'PLAYWRIGHT_3VP_FAIL')

    def test_20_cli_subcommands_offline(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            specs_json = tdp / 'specs.json'
            specs_json.write_text(json.dumps({'title': 'CLI 테스트', 'slides': _full_9_archetype_specs()[:3]}, ensure_ascii=False), encoding='utf-8')
            out_pptx = tdp / 'cli.pptx'
            out_html = tdp / 'cli.html'

            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                rc1 = vb.main(['compose-pptx', str(specs_json), '--out-pptx', str(out_pptx), '--deck-title', 'CLI 덱'])
            self.assertEqual(rc1, 0)
            self.assertTrue(out_pptx.is_file())

            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc2 = vb.main(['audit-pptx', str(out_pptx), '--out-dir', str(tdp / 'aud'), '--no-render'])
            self.assertEqual(rc2, 2)
            self.assertEqual(json.loads(buf2.getvalue())['status'], 'STATIC_ONLY_UNVERIFIED')

            buf3 = io.StringIO()
            with contextlib.redirect_stdout(buf3):
                rc3 = vb.main(['build-html', str(specs_json), '--out-html', str(out_html), '--mode', 'proposal'])
            self.assertEqual(rc3, 0)
            self.assertTrue(out_html.is_file())

    def test_21_all_12_chrome_styles_and_6_categories_distinct_ooxml_geometry(self) -> None:
        base_spec = {
            'archetype': 'strategy_pillars',
            'title': '동일 콘텐츠 프로파일별 구조 차별화',
            'governing': '동일 전략 슬라이드가 프로파일 Visual DNA에 따라 다른 기하 구조로 렌더링된다',
            'pillars': [
                {'title': '축 01', 'summary': '아키텍처 전환', 'items': ['이중화 설계', '무중단 이행']},
                {'title': '축 02', 'summary': '보안 거버넌스', 'items': ['제로트러스트', '감사 로그']},
                {'title': '축 03', 'summary': '품질 검증', 'items': ['부하 시험', 'SLA 보증']},
            ],
        }
        eval_spec = {
            'archetype': 'evaluation_split_chart',
            'title': '평가 배점 및 대응',
            'criteria': [
                {'item': '전략', 'weight': 30, 'focus': '원문 근거 100%', 'slide_ref': 'S02'},
                {'item': '기술', 'weight': 40, 'focus': '4계층 이중화', 'slide_ref': 'S03'},
                {'item': '관리', 'weight': 30, 'focus': 'WBS 주공정', 'slide_ref': 'S04'},
            ],
        }

        # Verify all 13 chrome styles render cleanly with distinct OOXML signatures
        all_styles = sorted(vb._CHROME_DEFAULTS.keys())
        self.assertGreaterEqual(len(all_styles), 12)
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            style_sigs: set[tuple] = set()
            for cs in all_styles:
                ppt = tdp / f'chrome_{cs}.pptx'
                s1 = dict(base_spec, visual_dna={'chrome_style': cs})
                s2 = dict(eval_spec, visual_dna={'chrome_style': cs})
                vb.compose_diverse_deck_pptx([s1, s2], ppt)
                prs = Presentation(str(ppt))
                shs = list(prs.slides[0].shapes)
                rect_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.RECTANGLE)
                round_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.ROUNDED_RECTANGLE)
                oval_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.OVAL)
                widths = sorted({round(sh.line.width.pt, 2) for sh in shs if sh.shape_type == 1 and sh.line.fill.type == 1})
                style_sigs.add((len(shs), rect_cnt, round_cnt, oval_cnt, tuple(widths)))

            self.assertGreaterEqual(len(style_sigs), 8)

            # Verify 6 distinct category profiles from catalog: D11, D17, D35, D54, D63, D72
            target_pids = ('D11', 'D17', 'D35', 'D54', 'D63', 'D72')
            cat_sigs: dict[str, dict] = {}
            for pid in target_pids:
                ppt = tdp / f'prof_{pid}.pptx'
                s1 = dict(base_spec, profile=pid)
                s2 = dict(eval_spec, profile=pid)
                vb.compose_diverse_deck_pptx([s1, s2], ppt)
                prs = Presentation(str(ppt))
                shs = list(prs.slides[0].shapes)
                rect_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.RECTANGLE)
                round_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.ROUNDED_RECTANGLE)
                oval_cnt = sum(1 for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.OVAL)
                adjs = sorted({round(float(sh.adjustments[0]), 4) for sh in shs if sh.shape_type == 1 and getattr(sh, 'auto_shape_type', None) == MSO_SHAPE.ROUNDED_RECTANGLE and len(sh.adjustments) > 0})
                widths = sorted({round(sh.line.width.pt, 2) for sh in shs if sh.shape_type == 1 and sh.line.fill.type == 1})
                # Topmost shape width/pos captures header layout difference (e.g. institutional 13.33in band)
                header_dims = tuple((round(sh.left / 914400.0, 2), round(sh.width / 914400.0, 2)) for sh in shs[:3])
                with zipfile.ZipFile(ppt, 'r') as zf:
                    xml_bytes = zf.read('ppt/slides/slide1.xml')
                    root = safe_xml(xml_bytes)
                    latins = sorted({el.get('typeface') for el in root.iter(f'{{{NS_A}}}latin') if el.get('typeface')})
                    eas = {el.get('typeface') for el in root.iter(f'{{{NS_A}}}ea') if el.get('typeface')}
                    self.assertEqual(eas, {'Pretendard'})
                cat_sigs[pid] = {
                    'shape_count': len(shs),
                    'rect_cnt': rect_cnt,
                    'round_cnt': round_cnt,
                    'oval_cnt': oval_cnt,
                    'adjs': adjs,
                    'widths': widths,
                    'header_dims': header_dims,
                    'latins': latins,
                }

            # All 6 profiles must have distinct structural tuples
            geom_tuples = {
                (v['shape_count'], v['rect_cnt'], v['round_cnt'], v['oval_cnt'], tuple(v['widths']), v['header_dims'])
                for v in cat_sigs.values()
            }
            self.assertEqual(len(geom_tuples), 6, f'Expected 6 distinct OOXML geometries: {cat_sigs}')
            # D54 brutalist_frame must have 0 rounded rects and border width >= 2.0pt
            self.assertEqual(cat_sigs['D54']['round_cnt'], 0)
            self.assertGreaterEqual(max(cat_sigs['D54']['widths']), 2.0)
            # D11 institutional_band must have full-width 13.33in header band
            self.assertIn((0.0, 13.33), cat_sigs['D11']['header_dims'])

    def test_22_same_specs_across_6_categories_produce_distinct_visual_hashes(self) -> None:
        target_pids = ('D11', 'D17', 'D35', 'D54', 'D63', 'D72')
        specs = [
            {
                'archetype': 'strategy_pillars',
                'title': '프로파일별 시각 해시 검증',
                'governing': '동일 데이터와 동일 아키타입에서도 6개 카테고리의 시각 지문이 구분된다',
                'profile': pid,
                'pillars': [
                    {'title': '전략 01', 'summary': '표준 아키텍처', 'items': ['이중화', '자동화']},
                    {'title': '전략 02', 'summary': '보안 통제', 'items': ['암호화', '접근제어']},
                    {'title': '전략 03', 'summary': '운영 효율', 'items': ['관제', 'SLA 관리']},
                ],
            }
            for pid in target_pids
        ]
        with tempfile.TemporaryDirectory() as td:
            tdp = Path(td)
            out_pptx = tdp / 'six_profiles.pptx'
            vb.compose_diverse_deck_pptx(specs, out_pptx, deck_title='6 Category Diversity')

            with zipfile.ZipFile(out_pptx, 'r') as zf:
                slide_hashes = {
                    sha_key: vb.sha(out_pptx)
                    for sha_key in ('deck',)
                }
                xml_digests = {
                    i: hash(zf.read(f'ppt/slides/slide{i}.xml'))
                    for i in range(1, 7)
                }
                self.assertEqual(len(set(xml_digests.values())), 6)
                self.assertTrue(slide_hashes['deck'])

            if vb.find_libreoffice():
                aud = vb.audit_deck_visual_and_diversity(out_pptx, tdp / 'aud', run_render=True)
                self.assertEqual(aud['status'], 'VISUAL_RENDER_VERIFIED', f'Audit failed: {aud}')
                self.assertGreater(aud['diversity']['min_hamming_distance'], 0)
                self.assertEqual(aud['diversity']['similar_pairs'], [])
                png_shas = {
                    Path(p['image']).name: vb.sha(Path(p['image']))
                    for p in _load_visual_scan_pages(tdp / 'aud' / 'screens' / 'visual-screen.json')
                }
                self.assertEqual(len(set(png_shas.values())), 6)

    def test_23_interactive_html_binds_visual_dna_per_slide_and_motion_classes(self) -> None:
        mixed_slides = [
            {'archetype': 'cover_executive', 'profile': 'D11', 'title': '공공 표지'},
            {'archetype': 'strategy_pillars', 'profile': 'D17', 'title': '클라우드 전략'},
            {'archetype': 'architecture_layered', 'profile': 'D35', 'title': '아키텍처'},
            {'archetype': 'requirement_bento', 'profile': 'D54', 'title': '요구사항'},
            {'archetype': 'evaluation_split_chart', 'profile': 'D63', 'title': '평가배점'},
            {'archetype': 'wbs_gantt_timeline', 'profile': 'D72', 'title': 'WBS 일정'},
            {'archetype': 'evm_sla_scorecard', 'profile': 'D41', 'title': 'EVM 스코어카드'},
            {'archetype': 'raid_matrix_2x2', 'profile': 'D47', 'title': 'RAID 매트릭스'},
            {'archetype': 'evidence_guard_split', 'profile': 'D29', 'title': '근거 분리'},
        ]
        with tempfile.TemporaryDirectory() as td:
            out_html = Path(td) / 'v7_dna.html'
            res = vb.build_v7_interactive_html(
                {'title': 'Visual DNA HTML 테스트', 'profile': 'D17', 'slides': mixed_slides},
                out_html,
                mode='proposal',
            )
            self.assertEqual(res['status'], 'HTML_COMPILED_OFFLINE')
            self.assertEqual(res['profile_id'], 'D17')
            text = out_html.read_text(encoding='utf-8')

            for css_var in ('--radius:', '--border-w:', '--chrome-style:', '--font-heading:', '--font-body:', '--on-accent:', '--on-highlight:'):
                self.assertIn(css_var, text)

            for m_cls in ('motion-cover', 'motion-pillars', 'motion-architecture', 'motion-bento', 'motion-evaluation', 'motion-gantt', 'motion-scorecard', 'motion-raid', 'motion-evidence'):
                self.assertIn(m_cls, text)

            self.assertIn('applySlideTheme', text)
            self.assertIn('prefers-reduced-motion', text)

            m = re.search(r'<script id="v7-deck-payload" type="application/json">(.*?)</script>', text, re.S)
            self.assertIsNotNone(m)
            payload = json.loads(m.group(1).replace('\\u003c', '<').replace('\\u003e', '>').replace('\\u0026', '&'))
            bgs = {s['palette']['bg'] for s in payload['slides']}
            chromes = {s['visual_dna']['chrome_style'] for s in payload['slides']}
            motions = {s['motion_class'] for s in payload['slides']}
            self.assertGreaterEqual(len(bgs), 7)
            self.assertGreaterEqual(len(chromes), 7)
            self.assertEqual(len(motions), 9)


def _load_visual_scan_pages(scan_json: Path) -> list[dict]:
    data = json.loads(scan_json.read_text(encoding='utf-8'))
    return list(data.get('pages', []))


if __name__ == '__main__':
    unittest.main()
