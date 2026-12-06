"""P0-01 / P0-02 / P0-03 RFP Forensics & Reproduction Tests (T-RFP-001 .. T-RFP-017)."""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import apex80_rfp_proposal_intel as a80


def _synthetic_vertical_card_inventory() -> dict:
    """Synthetic structurally-equivalent inventory mirroring Korean e-Gov RFP vertical card & merged eval tables."""
    units = [
        # Summary count table without individual REQ IDs (mirrors p.30)
        {'source_id': 'S-001', 'text': '발주 단계 | 수행활동 | 사업 유형 | 요구사항 개수', 'cells': ['발주 단계', '수행활동', '사업 유형', '요구사항 개수'], 'section': '4 상세 요구사항', 'location': 'page:30:table:1:row:1', 'table_locator': 'page:30:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-002', 'text': '제안요청서 요구사항 정의단계 | 요구사항 분석 | 컨설팅 요구사항 | 2', 'cells': ['제안요청서 요구사항 정의단계', '요구사항 분석', '컨설팅 요구사항', '●', '－', '2'], 'section': '4 상세 요구사항', 'location': 'page:30:table:1:row:2', 'table_locator': 'page:30:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-003', 'text': '아키텍처 요구사항 | 1', 'cells': ['아키텍처 요구사항', '●', '－', '1'], 'section': '4 상세 요구사항', 'location': 'page:30:table:1:row:3', 'table_locator': 'page:30:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-004', 'text': '합 계 | 3', 'cells': ['합 계', '3'], 'section': '4 상세 요구사항', 'location': 'page:30:table:1:row:4', 'table_locator': 'page:30:table:1', 'origin_type': 'table', 'bullet_level': 0},

        # Vertical card CNR-001 (mirrors p.31)
        {'source_id': 'S-010', 'text': '요구사항 분류 | 컨설팅 요구사항', 'cells': ['요구사항 분류', '컨설팅 요구사항'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:1', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-011', 'text': '요구사항 고유번호 | CNR-001', 'cells': ['요구사항 고유번호', 'CNR-001'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:2', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-012', 'text': '요구사항 명칭 | A-A DR시스템 설계 일반사항', 'cells': ['요구사항 명칭', 'A-A DR시스템 설계 일반사항'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:3', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-013', 'text': '요구사항 상세설명 | 정의 | A-A DR시스템 설계를 위한 방향성 등 일반 사항', 'cells': ['요구사항 상세설명', '정의', 'A-A DR시스템 설계를 위한 방향성 등 일반 사항'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:4', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-014', 'text': '세부내용 | ○ 주센터와 DR센터는 동일 아키텍처로 설계하여야 함 ○ 자동 전환 방안을 설계하여야 함', 'cells': ['세부내용', '○ 주센터와 DR센터는 동일 아키텍처로 설계하여야 함 ○ 자동 전환 방안을 설계하여야 함'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:5', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-015', 'text': '산출 정보 | 아키텍처 설계서, A-A DR이중화 체계 정의서', 'cells': ['산출 정보', '아키텍처 설계서, A-A DR이중화 체계 정의서'], 'section': '1) 컨설팅 요구사항', 'location': 'page:31:table:1:row:6', 'table_locator': 'page:31:table:1', 'origin_type': 'table', 'bullet_level': 0},

        # Vertical card CNR-002 (mirrors p.32)
        {'source_id': 'S-020', 'text': '요구사항 분류 | 컨설팅 요구사항', 'cells': ['요구사항 분류', '컨설팅 요구사항'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:1', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-021', 'text': '요구사항 고유번호 | CNR-002', 'cells': ['요구사항 고유번호', 'CNR-002'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:2', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-022', 'text': '요구사항 명칭 | 정보시스템 현황분석', 'cells': ['요구사항 명칭', '정보시스템 현황분석'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:3', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-023', 'text': '요구사항 상세설명 | 정의 | 전환대상 정보시스템 현황 조사 및 분석', 'cells': ['요구사항 상세설명', '정의', '전환대상 정보시스템 현황 조사 및 분석'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:4', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-024', 'text': '세부내용 | ○ 대상 시스템 조사 계획 수립', 'cells': ['세부내용', '○ 대상 시스템 조사 계획 수립'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:5', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-025', 'text': '산출 정보 | 현황조사 계획서, 현황분석서', 'cells': ['산출 정보', '현황조사 계획서, 현황분석서'], 'section': '1) 컨설팅 요구사항', 'location': 'page:32:table:1:row:6', 'table_locator': 'page:32:table:1', 'origin_type': 'table', 'bullet_level': 0},

        # Vertical card ACR-01 (mirrors p.37)
        {'source_id': 'S-030', 'text': '요구사항 분류 | 아키텍처 요구사항', 'cells': ['요구사항 분류', '아키텍처 요구사항'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:1', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-031', 'text': '요구사항 고유번호 | ACR-01', 'cells': ['요구사항 고유번호', 'ACR-01'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:2', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-032', 'text': '요구사항 명칭 | 클라우드 아키텍처 일반사항', 'cells': ['요구사항 명칭', '클라우드 아키텍처 일반사항'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:3', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-033', 'text': '요구사항 상세설명 | 정의 | 재해복구시스템 구축을 위한 클라우드 아키텍처 일반사항', 'cells': ['요구사항 상세설명', '정의', '재해복구시스템 구축을 위한 클라우드 아키텍처 일반사항'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:4', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-034', 'text': '세부내용 | ○ 아키텍처 전문가를 구성하여 설계 수행', 'cells': ['세부내용', '○ 아키텍처 전문가를 구성하여 설계 수행'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:5', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-035', 'text': '산출 정보 | 클라우드 아키텍처 설계서', 'cells': ['산출 정보', '클라우드 아키텍처 설계서'], 'section': '2) 아키텍처 요구사항', 'location': 'page:37:table:1:row:6', 'table_locator': 'page:37:table:1', 'origin_type': 'table', 'bullet_level': 0},

        # Writing guidelines & constraints (mirrors p.61)
        {'source_id': 'S-040', 'text': '발표자료 1부(발표시간 15분)', 'section': '2 제안서 관련 제출서류', 'location': 'page:61:line:4', 'origin_type': 'body', 'bullet_level': 1},
        {'source_id': 'S-041', 'text': '제안서는 A4용지 200페이지(100장) 이내로 작성을 원칙으로 함 (권고사항)', 'section': '3 제안서 작성 지침 및 유의 사항', 'location': 'page:61:line:7', 'origin_type': 'body', 'bullet_level': 1},
        {'source_id': 'S-042', 'text': '제안요약서(발표자료)는 A4 30쪽(단면, 양면 무관) 이내 작성을 원칙으로 함', 'section': '3 제안서 작성 지침 및 유의 사항', 'location': 'page:61:line:8', 'origin_type': 'body', 'bullet_level': 2},

        # Evaluation method & conversion ratio (mirrors p.67-68)
        {'source_id': 'S-050', 'text': '종합평가점수(100%) = 기술평가(90%) + 입찰가격평가(10%)', 'section': '2 제안서 평가 방법', 'location': 'page:67:line:20', 'origin_type': 'body', 'bullet_level': 1},
        {'source_id': 'S-051', 'text': '나머지 점수를 산술평균한 점수를 90점 만점으로 환산하며 기술평가 분야 배점한도의 85% 이상인 자를 협상적격자로 선정', 'section': '2 제안서 평가 방법', 'location': 'page:68:line:3', 'origin_type': 'body', 'bullet_level': 1},

        # Evaluation tables with merged parent column dropped on subsequent rows (mirrors p.69-70)
        {'source_id': 'S-060', 'text': '평가항목 | 세부평가항목 | 평가기준 | 배점', 'cells': ['평가항목', '세부평가항목', '평가기준', '배점'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:1', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-061', 'text': '전략 및 방법론 (25) | 사업 이해도 | 사업 목표 및 특성에 부합 | 10', 'cells': ['전략 및 방법론 (25)', '사업 이해도', '사업 목표 및 특성에 부합', '10'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:2', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-062', 'text': '추진전략 | 일정과 위험요소를 고려 | 15', 'cells': ['추진전략', '일정과 위험요소를 고려', '15'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:3', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-063', 'text': '수행계획 (75) | 컨설팅 분석 | 환경 및 현황분석 방안 | 40', 'cells': ['수행계획 (75)', '컨설팅 분석', '환경 및 현황분석 방안', '40'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:4', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-064', 'text': '타당성 분석 | 비용 산출 및 경제성 | 35', 'cells': ['타당성 분석', '비용 산출 및 경제성', '35'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:5', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-065', 'text': '합 계 | 100', 'cells': ['합 계', '100'], 'section': '3 제안서 평가 기준', 'location': 'page:69:table:2:row:6', 'table_locator': 'page:69:table:2', 'origin_type': 'table', 'bullet_level': 0},

        {'source_id': 'S-070', 'text': '평가항목 | 세부평가항목 | 평가기준 | 배점', 'cells': ['평가항목', '세부평가항목', '평가기준', '배점'], 'section': '3 제안서 평가 기준', 'location': 'page:70:table:2:row:1', 'table_locator': 'page:70:table:2', 'origin_type': 'table', 'bullet_level': 0},
        {'source_id': 'S-071', 'text': '제안가격 | 제안가격의 적정성(정량평가) | 가격평점(점)=배점×{1-2×(제안가격/제안요청금액 - 95/100)} | 10', 'cells': ['제안가격', '제안가격의 적정성(정량평가)', '가격평점(점)=배점×{1-2×(제안가격/제안요청금액 - 95/100)}', '10'], 'section': '3 제안서 평가 기준', 'location': 'page:70:table:2:row:2', 'table_locator': 'page:70:table:2', 'origin_type': 'table', 'bullet_level': 0},
    ]
    return {'units': units}


class RfpForensicsP0Tests(unittest.TestCase):
    def test_p0_01_vertical_card_and_summary_reconciliation(self) -> None:
        """T-RFP-001..006: Vertical card requirement name/definition/deliverables and count summary table reconciliation."""
        res = a80.analyze_rfp_full(_synthetic_vertical_card_inventory(), source_name='synth.json')
        reqs = res['requirements']
        self.assertEqual(len(reqs), 3)
        r0 = reqs[0]
        self.assertEqual(r0['req_id'], 'CNR-001')
        self.assertEqual(r0['name'], 'A-A DR시스템 설계 일반사항')
        self.assertEqual(r0['definition'], 'A-A DR시스템 설계를 위한 방향성 등 일반 사항')
        self.assertIn('아키텍처 설계서', r0['deliverables'])
        self.assertIn('A-A DR이중화 체계 정의서', r0['deliverables'])

        recon = res['requirement_reconciliation']
        self.assertTrue(recon['has_summary_table'])
        self.assertEqual(recon['summary_count'], 3)
        self.assertEqual(recon['detail_count'], 3)
        self.assertTrue(recon['reconciled'])

    def test_p0_01_summary_mismatch_cannot_pass(self) -> None:
        """T-RFP-004: Missing detail requirement against summary table total must fail reconciliation."""
        inv = _synthetic_vertical_card_inventory()
        # Drop ACR-01 detail rows while summary still declares total 3
        inv['units'] = [u for u in inv['units'] if not u['location'].startswith('page:37:')]
        res = a80.analyze_rfp_full(inv, source_name='mismatch.json')
        recon = res['requirement_reconciliation']
        self.assertTrue(recon['has_summary_table'])
        self.assertEqual(recon['summary_count'], 3)
        self.assertEqual(recon['detail_count'], 2)
        self.assertFalse(recon['reconciled'])

    def test_p0_02_eval_hierarchy_and_tech_price_separation(self) -> None:
        """T-RFP-007..011: Separate technical raw=100 -> converted=90 from price=10; preserve child names."""
        res = a80.analyze_rfp_full(_synthetic_vertical_card_inventory(), source_name='synth.json')
        ev = res['evaluation_criteria']
        tech = [c for c in ev if c.get('evaluation_domain') == 'TECHNICAL' and not c.get('is_subtotal')]
        price = [c for c in ev if c.get('evaluation_domain') == 'PRICE' and not c.get('is_subtotal')]
        self.assertEqual(len(tech), 4)
        self.assertEqual(len(price), 1)
        self.assertEqual(tech[0]['name'], '사업 이해도')
        self.assertEqual(tech[0]['parent_name'], '전략 및 방법론')
        self.assertAlmostEqual(sum(float(c['raw_max_score']) for c in tech), 100.0, places=2)
        self.assertAlmostEqual(sum(float(c['converted_max_score']) for c in tech), 90.0, places=2)
        self.assertAlmostEqual(float(price[0]['raw_max_score']), 10.0, places=2)
        summary = res['evaluation_summary']
        self.assertAlmostEqual(summary['technical_raw_total'], 100.0, places=2)
        self.assertAlmostEqual(summary['technical_converted_total'], 90.0, places=2)
        self.assertAlmostEqual(summary['price_max_score'], 10.0, places=2)
        self.assertAlmostEqual(summary['combined_converted_total'], 100.0, places=2)

    def test_p0_03_volume_limits_with_parenthetical_qualifiers(self) -> None:
        """T-RFP-012..017: Extract 200p(100 sheets) recommended and A4 30p(single/double) principle + 15 min."""
        res = a80.analyze_rfp_full(_synthetic_vertical_card_inventory(), source_name='synth.json')
        wg = res['writing_guidelines']
        self.assertTrue(wg['has_explicit_volume_limit'])
        self.assertEqual(wg['max_presentation_minutes'], 15)
        self.assertEqual(wg['max_pages'], 30)
        self.assertEqual(wg.get('proposal_max_pages'), 200)
        self.assertEqual(wg.get('presentation_max_pages'), 30)
        constraints = res.get('bid_constraints') or []
        targets = {c['target']: c for c in constraints}
        self.assertIn('presentation_summary', targets)
        self.assertEqual(targets['presentation_summary']['value'], 30)
        self.assertEqual(targets['technical_proposal']['value'], 200)
        self.assertEqual(targets['technical_proposal']['enforcement'], 'recommended')

    def test_local_real_rfp_if_configured(self) -> None:
        """Optional local 116-page private RFP check when APEX_LOCAL_REAL_RFP_PDF is provided."""
        rfp_env = os.environ.get('APEX_LOCAL_REAL_RFP_PDF', '').strip()
        if not rfp_env:
            return
        rfp_path = Path(rfp_env)
        if not rfp_path.is_file():
            self.fail(f'Configured APEX_LOCAL_REAL_RFP_PDF not found: {rfp_path}')
        res = a80.analyze_rfp_full(rfp_path)
        self.assertEqual(len(res['requirements']), 49)
        self.assertEqual(res['requirements'][0]['name'], 'A-A DR시스템 설계 일반사항')
        self.assertEqual(res['requirements'][0]['definition'], 'A-A DR시스템 설계를 위한 방향성 등 일반 사항')
        self.assertIn('아키텍처 설계서', res['requirements'][0]['deliverables'])
        recon = res['requirement_reconciliation']
        self.assertTrue(recon['has_summary_table'])
        self.assertEqual(recon['summary_count'], 49)
        self.assertTrue(recon['reconciled'])
        self.assertTrue(res['ocr_required'])
        self.assertIn(77, res['scanned_pages'])
        summary = res['evaluation_summary']
        self.assertEqual(summary['technical_leaf_count'], 19)
        self.assertAlmostEqual(summary['technical_raw_total'], 100.0, places=2)
        self.assertAlmostEqual(summary['technical_converted_total'], 90.0, places=2)
        self.assertAlmostEqual(summary['price_max_score'], 10.0, places=2)
        self.assertEqual(res['writing_guidelines']['max_presentation_minutes'], 15)
        self.assertEqual(res['writing_guidelines']['max_pages'], 30)
        self.assertEqual(res['writing_guidelines'].get('proposal_max_pages'), 200)


if __name__ == '__main__':
    unittest.main()
