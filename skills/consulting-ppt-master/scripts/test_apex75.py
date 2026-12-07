"""Offline deterministic unit tests for apex75_consulting_intel."""
from __future__ import annotations

import io
import struct
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import fitz
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from apex56_integrity import sha
from apex75_consulting_intel import (
    CycleDetectedError,
    HANCOM_2024_EXE,
    allocate_presentation_budget,
    analyze_as_is_to_be,
    build_initiative_dag,
    compare_governing_messages,
    decompose_rfp,
    extract_decision_questions,
    extract_pdf_tables_and_images,
    inspect_office_embedded_safely,
    link_risks_mitigations_verification,
    map_evaluation_criteria,
    polish_korean_consulting_copy,
    score_governing_message,
    validate_bidirectional_traceability,
    validate_opom_slide,
    verify_hancom_windows,
)
from test_apex57 import fixture as hwp_fixture
from test_apex58 import fixture as hwpx_fixture


def _build_ole_cfb_bytes(stream_name: str = 'TestStream', payload: bytes = b'SAFE-OLE-DATA') -> bytes:
    """Minimal valid 512-byte-sector OLE2 CFB binary for read-only olefile testing."""
    FREE = 0xFFFFFFFF
    END = 0xFFFFFFFE
    FAT = 0xFFFFFFFD
    h = bytearray(512)
    h[:8] = bytes.fromhex('d0cf11e0a1b11ae1')
    struct.pack_into('<HHHHH', h, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into('<9I', h, 40, 0, 1, 0, 0, 4096, 1, 1, END, 0)
    struct.pack_into('<109I', h, 76, 3, *([FREE] * 108))

    def entry(name: str, typ: int, left: int = FREE, right: int = FREE, child: int = FREE, start: int = END, size: int = 0) -> bytes:
        e = bytearray(128)
        n = (name + '\0').encode('utf-16le')
        e[:len(n)] = n
        struct.pack_into('<HBBIII', e, 64, len(n), typ, 1, left, right, child)
        struct.pack_into('<IQ', e, 116, start, size)
        return bytes(e)

    directory = (
        entry('Root Entry', 5, child=1, start=2, size=64)
        + entry(stream_name, 2, start=0, size=len(payload))
        + entry('', 0)
        + entry('', 0)
    )
    mini = struct.pack('<128I', END, *([FREE] * 127))
    root_stream = bytearray(512)
    root_stream[:len(payload)] = payload
    fat = struct.pack('<128I', END, END, END, FAT, *([FREE] * 124))
    return bytes(h + directory + mini + root_stream + fat)


class TestApex75ConsultingIntel(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_rfp_decomposer_and_conditions_tracker(self) -> None:
        rfp = '\n'.join([
            'REQ-001 클라우드 DR 목표복구시간(RTO) 2시간 이내를 반드시 준수하여야 한다. 모의훈련 결과서 산출물 제출 및 인수시험 검증을 수행한다.',
            'SFR-001 다중 인증(MFA) 및 접근통제 로그 1년 이상 보관을 지원해야 한다. 보안점검 체크리스트를 제출한다.',
            'PER-001 동시 접속 5,000명 기준 응답시간 500ms 이하를 보장하여야 한다. BMT 테스트로 검증한다.',
            'SER-001 운영 장애 발생 시 30분 이내 초동 대응하여야 한다. 단, 천재지변 및 발주처 승인 점검 시간은 SLA 산정에서 제외한다.',
            '예외: 기존 레거시 Mainframe 연계 구간은 별도 협의 후 2단계 이관한다.',
        ])
        res = decompose_rfp(rfp)
        self.assertEqual(res['requirement_count'], 4)
        self.assertEqual(res['mandatory_count'], 4)
        self.assertEqual(res['condition_exception_count'], 2)
        ids = [r['req_id'] for r in res['requirements']]
        self.assertEqual(ids, ['REQ-001', 'SFR-001', 'PER-001', 'SER-001'])
        self.assertIn('결과서', res['requirements'][0]['deliverables'])
        self.assertIn('인수시험', res['requirements'][0]['verification_methods'])
        self.assertEqual(res['conditions_exceptions'][0]['req_id'], 'SER-001')
        self.assertEqual(res['conditions_exceptions'][0]['category'], 'exclusion')
        self.assertEqual(res['conditions_exceptions'][1]['category'], 'exception')

    def test_evaluation_criteria_mapping(self) -> None:
        criteria = [
            {'id': 'EV-1', 'name': '클라우드 아키텍처 적정성', 'weight': 40, 'keywords': ['아키텍처', '클라우드']},
            {'id': 'EV-2', 'name': '재해복구 및 보안', 'weight': 35, 'keywords': ['재해복구', '보안']},
            {'id': 'EV-3', 'name': '사업관리 및 산출물', 'weight': 25, 'keywords': ['사업관리', '일정']},
        ]
        slides = [
            {'id': 'S1', 'title': '클라우드 목표 아키텍처', 'body': [{'text': '이중화 구성'}]},
            {'id': 'S2', 'title': '재해복구 RTO 전략', 'body': [{'text': '보안 통제 강화'}]},
        ]
        res = map_evaluation_criteria(criteria, slides)
        self.assertEqual(res['status'], 'UNMAPPED_CRITERIA_WARNING')
        self.assertEqual(res['unmapped_criteria'], ['EV-3'])
        self.assertEqual(res['total_weight'], 100.0)

        slides.append({'id': 'S3', 'title': '사업관리 및 일정 계획', 'criteria_ids': ['EV-3']})
        res2 = map_evaluation_criteria(criteria, slides)
        self.assertEqual(res2['status'], 'CRITERIA_MAPPED')
        self.assertEqual(res2['coverage_pct'], 100.0)

    def test_as_is_to_be_structured_delta(self) -> None:
        items = [
            {'dimension': 'RTO', 'as_is': 240, 'to_be': 1, 'unit': 'min', 'to_be_unit': 'h', 'source_ids': ['SRC-1']},
            {'dimension': '연간 장애', 'as_is': 12, 'to_be': 0, 'unit': '건', 'source_ids': ['SRC-2']},
            {'dimension': '인증 방식', 'as_is': '단일 비밀번호', 'to_be': 'FIDO2 다중인증', 'source_ids': ['SRC-3']},
        ]
        res = analyze_as_is_to_be(items)
        self.assertEqual(res['quantitative_count'], 2)
        self.assertEqual(res['deltas'][0]['delta'], '-180')
        self.assertEqual(res['deltas'][0]['pct_change'], '-75.00')
        self.assertEqual(res['deltas'][1]['delta'], '-12')
        self.assertEqual(res['deltas'][2]['state_transition'], '단일 비밀번호 -> FIDO2 다중인증')

    def test_initiative_dag_topological_sort_and_cycle_rejection(self) -> None:
        initiatives = [
            {'id': 'T1', 'name': '네트워크 망분리', 'depends_on': [], 'duration_weeks': 4},
            {'id': 'T2', 'name': '클라우드 랜딩존 구축', 'depends_on': ['T1'], 'duration_weeks': 6},
            {'id': 'T3', 'name': 'DR 자동화', 'depends_on': ['T1'], 'duration_weeks': 3},
            {'id': 'T4', 'name': '모의훈련 검증', 'depends_on': ['T2', 'T3'], 'duration_weeks': 2},
        ]
        dag = build_initiative_dag(initiatives)
        self.assertEqual(dag['waves'], [['T1'], ['T2', 'T3'], ['T4']])
        self.assertEqual(dag['critical_path'], ['T1', 'T2', 'T4'])
        self.assertEqual(dag['total_duration_weeks'], 12.0)

        cyclic = [
            {'id': 'A', 'name': '과제 A', 'depends_on': ['C']},
            {'id': 'B', 'name': '과제 B', 'depends_on': ['A']},
            {'id': 'C', 'name': '과제 C', 'depends_on': ['B']},
        ]
        self.assertRaises(CycleDetectedError, build_initiative_dag, cyclic)

    def test_risk_mitigation_verification_traceability(self) -> None:
        risks = [{'id': 'R1', 'title': '데이터 동기화 지연', 'mitigation_ids': ['M1'], 'source_ids': ['SRC-1']}]
        mitigations = [{'id': 'M1', 'action': '전용선 대역폭 증설', 'verification_ids': ['V1'], 'source_ids': ['SRC-1']}]
        verifications = [{'id': 'V1', 'method': '부하시험 10Gbps 실측'}]
        ok = link_risks_mitigations_verification(risks, mitigations, verifications)
        self.assertEqual(ok['status'], 'TRACEABLE_COMPLETE')
        self.assertEqual(ok['link_count'], 1)

        bad_mit = link_risks_mitigations_verification(risks, [{'id': 'M1', 'action': '증설'}], verifications)
        self.assertEqual(bad_mit['status'], 'BLOCKED_INCOMPLETE_TRACE')
        self.assertEqual(bad_mit['unverified_mitigations'], ['M1'])

        orphan = link_risks_mitigations_verification([{'id': 'R2', 'title': '미대응 위험'}], mitigations, verifications)
        self.assertEqual(orphan['orphan_risks'], ['R2'])

    def test_decision_questions_and_opom_and_governing_message(self) -> None:
        qs = extract_decision_questions(
            'Active-Active vs Active-Standby 중 목표 복구시간 충족 방안 선택은?\n단순 공지 문구입니다.\n클라우드 전환 타당성 검토'
        )
        self.assertEqual(len(qs), 2)
        self.assertEqual(qs[0]['options'], ['Active-Active', 'Active-Standby'])

        good_slide = {
            'id': 'S1',
            'message': 'Active-Standby DR 전환으로 RTO를 240분에서 30분으로 87.5% 단축한다',
            'source_ids': ['SRC-1'],
            'body': [
                {'text': '현행 RTO 240분 대비 30분 목표 달성', 'source_ids': ['SRC-1']},
                {'text': 'Active-Standby 구성으로 비용 40% 절감', 'source_ids': ['SRC-1']},
            ],
        }
        self.assertEqual(validate_opom_slide(good_slide)['status'], 'OPOM_PASS')

        bad_slide = {
            'id': 'S2',
            'message': '첫 번째 결론입니다. 두 번째·결론입니다.',
            'source_ids': [],
            'body': [],
        }
        opom_bad = validate_opom_slide(bad_slide)
        self.assertEqual(opom_bad['status'], 'OPOM_BLOCKED')
        self.assertTrue(len(opom_bad['errors']) >= 3)

        cmp_res = compare_governing_messages(
            '클라우드 전환을 통한 시스템 고도화 방안 및 시너지 극대화',
            'Active-Standby DR 도입으로 RTO를 30분 이하로 단축한다',
            source_ids=['SRC-1'],
            evidence_texts=['Active-Standby DR 도입 시 RTO 30분 이하 달성 가능'],
        )
        self.assertEqual(cmp_res['winner'], 'B')
        self.assertGreater(cmp_res['score_b'], cmp_res['score_a'])

        dot_score = score_governing_message('클라우드·보안 통합 30% 절감', source_ids=['SRC-1'])
        self.assertFalse(dot_score['passed'])

    def test_presentation_budget_and_korean_copy_polish(self) -> None:
        budget = allocate_presentation_budget(
            [
                {'id': 'S1', 'name': '추진배경', 'weight': 20, 'min_slides': 2, 'word_count': 150},
                {'id': 'S2', 'name': '목표모델', 'weight': 50, 'min_slides': 4, 'word_count': 800},
                {'id': 'S3', 'name': '이행계획', 'weight': 30, 'min_slides': 2, 'word_count': 200},
            ],
            total_minutes=15.0,
            pace_minutes_per_slide=1.5,
        )
        self.assertEqual(budget['total_slides'], 10)
        self.assertAlmostEqual(sum(a['minutes'] for a in budget['allocations']), 15.0, places=2)
        self.assertTrue(any('목표모델' in w for w in budget['warnings']))

        raw = '클라우드·보안 전환을 통하여 RTO 30분 이하를 달성하는 것이 가능하다. (계약금액 125억원)'
        polished = polish_korean_consulting_copy(raw, protected_tokens=['RTO 30분 이하', '125억원'])
        self.assertTrue(polished['dots_clean'])
        self.assertTrue(polished['numeric_preserved'])
        self.assertIn('125억원', polished['after'])
        self.assertNotIn('·', polished['after'])

    def test_pdf_tables_and_images_and_safe_office_ole(self) -> None:
        pdf_path = self.root / 'sample.pdf'
        img_buf = io.BytesIO()
        Image.new('RGB', (48, 36), '#167E8B').save(img_buf, format='PNG')
        with fitz.open() as doc:
            p1 = doc.new_page(width=600, height=400)
            for x in (40, 200, 360):
                p1.draw_line((x, 40), (x, 140), color=(0, 0, 0))
            for y in (40, 90, 140):
                p1.draw_line((40, y), (360, y), color=(0, 0, 0))
            for pos, txt in [((50, 70), '구분'), ((210, 70), '수치'), ((50, 120), '가용률'), ((210, 120), '99.95%')]:
                p1.insert_text(pos, txt, fontsize=12)
            p1.insert_image(fitz.Rect(40, 180, 160, 270), stream=img_buf.getvalue())
            p2 = doc.new_page(width=600, height=400)
            for pos, txt in [((50, 60), 'ColA'), ((220, 60), 'ColB'), ((50, 90), 'Row1'), ((220, 90), '100')]:
                p2.insert_text(pos, txt, fontsize=12)
            doc.save(pdf_path)

        pdf_res = extract_pdf_tables_and_images(pdf_path)
        self.assertEqual(len(pdf_res['tables']), 2)
        self.assertEqual(len(pdf_res['image_regions']), 1)

        pptx_path = self.root / 'embedded.pptx'
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = '테스트'
        prs.save(pptx_path)
        ole_bytes = _build_ole_cfb_bytes('Workbook', b'SAFE-OLE-BODY')
        with zipfile.ZipFile(pptx_path, 'a') as z:
            z.writestr('ppt/embeddings/oleObject1.bin', ole_bytes)
            z.writestr('ppt/vbaProject.bin', _build_ole_cfb_bytes('VBA', b'NO-EXEC'))

        off_res = inspect_office_embedded_safely(pptx_path)
        self.assertTrue(off_res['has_vba_macros'])
        self.assertFalse(off_res['macros_executed'])
        ole_cfb = [x for x in off_res['ole_and_embedded'] if x['is_ole_cfb']]
        self.assertEqual(len(ole_cfb), 2)
        self.assertTrue(all(not x['executed'] for x in off_res['ole_and_embedded']))

    def test_bidirectional_traceability_validator(self) -> None:
        inv = {
            'units': [{'id': 'SRC-1', 'text': 'RTO 30분'}, {'id': 'SRC-2', 'text': '참고 문구'}],
            'dispositions': [{'source_id': 'SRC-1', 'status': 'direct'}, {'source_id': 'SRC-2', 'status': 'reference'}],
        }
        claims = [{'id': 'CLM-1', 'source_ids': ['SRC-1'], 'slide_ids': ['S1']}]
        slides = [{'id': 'S1', 'claim_ids': ['CLM-1']}]
        ok = validate_bidirectional_traceability(inv, claims, slides)
        self.assertEqual(ok['status'], 'BIDIRECTIONAL_TRACE_PASS')

        bad = validate_bidirectional_traceability(inv, claims, [{'id': 'S1', 'claim_ids': ['CLM-1', 'CLM-MISSING']}])
        self.assertEqual(bad['status'], 'BLOCKED_TRACE_GAP')
        self.assertTrue(bad['errors'])

    def test_verify_hancom_windows_real_and_timeout_safe(self) -> None:
        hwp_path = self.root / 'doc.hwp'
        hwp_path.write_bytes(hwp_fixture('한컴 2024 검증 문구'))
        hwpx_path = hwpx_fixture(self.root / 'doc.hwpx')
        before_hwp = sha(hwp_path)
        before_hwpx = sha(hwpx_path)

        rep_hwpx = verify_hancom_windows(hwpx_path, out_dir=self.root / 'hancom_out', timeout=15, probe_com=True)
        self.assertEqual(rep_hwpx['source_sha256'], before_hwpx)
        self.assertEqual(rep_hwpx['table_count'], 1)
        self.assertEqual(rep_hwpx['cell_count'], 3)
        self.assertTrue((self.root / 'hancom_out' / 'hancom-verify.json').is_file())
        if HANCOM_2024_EXE.is_file():
            self.assertTrue(rep_hwpx['hancom_2024_exe_exists'])
            self.assertTrue(rep_hwpx['com_probe']['com_available'])
            self.assertFalse(rep_hwpx['com_probe']['timed_out'])

        rep_hwp = verify_hancom_windows(hwp_path, probe_com=False)
        self.assertEqual(rep_hwp['source_sha256'], before_hwp)
        self.assertIn('BodyText/Section0', rep_hwp['container']['ole_streams'])
        self.assertEqual(rep_hwp['text_unit_count'], 1)

        # Verify strict timeout safety never hangs when COM subprocess stalls
        # Exercise timeout propagation without pretending a Windows host is present.
        with patch('apex75_consulting_intel._probe_hancom_com_subprocess', return_value={'com_available': False, 'timed_out': True, 'error': 'timeout'}) as probe:
            t_res = verify_hancom_windows(hwpx_path, timeout=1, probe_com=True)
            if probe.called:
                self.assertTrue(t_res['com_probe']['timed_out'])
            else:
                self.assertFalse(t_res['com_probe']['com_available'])
                self.assertIn('skipped_reason', t_res['com_probe'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
