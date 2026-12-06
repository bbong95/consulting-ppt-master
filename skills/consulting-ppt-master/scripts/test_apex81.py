"""Offline deterministic unit tests for apex81_proposal_kb_builder (Engines 6-10)."""
from __future__ import annotations

import json
import socket
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import docx
import fitz
import openpyxl
import pptx

from apex56_integrity import DOTS
from apex58_hancom import HP, HS
from apex81_proposal_kb_builder import (
    EVIDENCE_CATEGORIES,
    KB_FOLDERS,
    KB_SCHEMA,
    KB_VERSION,
    METHODOLOGY_TYPES,
    TECHNICAL_DOMAINS,
    VENDOR_CONFIRM_TAG,
    ExternalReferenceRegistry,
    attach_law_verification,
    audit_kb_security,
    build_cost_resource_plan,
    build_methodology_plan,
    build_technical_proposal,
    index_proposal_kb,
    init_proposal_kb,
    query_proposal_kb,
    scan_public_repo_leak,
    validate_kb_reuse,
    verify_vendor_evidence,
)
from test_apex57 import fixture as hwp_fixture


def _write_lf(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w', encoding='utf-8', newline='\n') as fh:
        fh.write(text.replace('\r\n', '\n'))


def _sample_rfp(domain: str = 'DR_BCP') -> dict:
    return {
        'domain': domain,
        'project_overview': {
            'project_name': '차세대 재해복구(DR) 체계 고도화 사업',
            'duration_months': 6,
            'budget_krw': 500_000_000,
        },
        'requirements': [
            {
                'req_id': 'REQ-001',
                'name': 'RTO 2시간 및 RPO 15분 달성',
                'definition': '핵심 업무 시스템 장애 시 RTO 2시간 이내, RPO 15분 이내 복구를 지원해야 한다.',
                'source_id': 'SRC-001',
            },
            {
                'req_id': 'REQ-002',
                'name': '유사 사업 수행실적 및 전문인력 투입',
                'definition': '최근 3년 이내 유사 재해복구 구축 수행실적 및 특급 아키텍트 투입 경력을 증빙해야 한다.',
                'source_id': 'SRC-002',
            },
            {
                'req_id': 'SER-001',
                'name': '보안 인증 및 법적 확약 준수',
                'definition': '보안서약서, 청렴계약이행서약서, ISO/ISMS 인증서 사본 및 협력사 기술지원 확약서를 제출해야 한다.',
                'source_id': 'SRC-003',
            },
        ],
        'deliverables': ['착수보고서', 'DR아키텍처설계서', '모의훈련결과보고서', '완료보고서'],
    }


def _collect_strings(obj) -> list[str]:
    out: list[str] = []
    if isinstance(obj, str):
        out.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            out.extend(_collect_strings(v))
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            out.extend(_collect_strings(v))
    return out


class TestApex81ProposalKbBuilder(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_init_proposal_kb_creates_exact_13_folders_manifest_and_gitignore(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        res = init_proposal_kb(kb_dir)
        self.assertEqual(res['schema'], KB_SCHEMA)
        self.assertEqual(res['version'], KB_VERSION)
        self.assertEqual(res['folder_count'], 13)
        self.assertEqual(tuple(res['folders']), KB_FOLDERS)
        self.assertEqual(len(KB_FOLDERS), 13)

        for folder in KB_FOLDERS:
            fdir = kb_dir / folder
            self.assertTrue(fdir.is_dir(), f'missing folder {folder}')
            readme = fdir / 'README.md'
            self.assertTrue(readme.is_file(), f'missing README in {folder}')
            raw = readme.read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'))
            self.assertNotIn(b'\r\n', raw)

        manifest = json.loads((kb_dir / 'kb_manifest.json').read_text(encoding='utf-8'))
        self.assertEqual(manifest['schema'], 'apex-proposal-kb-manifest-v1')
        self.assertEqual(manifest['version'], '6.1.0')
        self.assertFalse(manifest['public_github_allowed'])
        self.assertEqual(len(manifest['folders']), 13)

        gi = (kb_dir / '.gitignore').read_text(encoding='utf-8')
        self.assertIn('*', gi)
        self.assertIn('PROPOSAL_KNOWLEDGE_BASE/', gi)
        self.assertIn('*.xlsx', gi)
        self.assertIn('*단가*', gi)

    def test_02_index_proposal_kb_parses_markdown_and_json_entries(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '02_수행실적' / 'dr_project_2025.md',
            '---\ntitle: "공공기관 DR 센터 구축 실적"\ndomain: DR_BCP\neffective_date: 2025-06-01\nexpiry_date: 2027-06-01\nverified: true\nevidence_doc: "실적증명서_2025.pdf"\n---\n금융 및 공공기관 재해복구 센터 구축 완료 사례\n',
        )
        _write_lf(
            kb_dir / '04_기술역량' / 'replication_engine.json',
            json.dumps({
                'title': '실시간 스토리지 복제 솔루션',
                'domain': 'DR_BCP',
                'effective_date': '2026-01-10',
                'expiry_date': '2027-12-31',
                'verified': True,
                'evidence_doc': 'GS인증서_제2026호',
                'summary': 'RPO 5분 이내 실시간 복제 지원',
            }, ensure_ascii=False),
        )
        idx = index_proposal_kb(kb_dir)
        self.assertTrue(idx['manifest_valid'])
        self.assertEqual(idx['folder_count'], 13)
        self.assertEqual(idx['missing_folders'], [])
        self.assertEqual(idx['entry_count'], 2)
        self.assertEqual(idx['by_folder']['02_수행실적'], 1)
        self.assertEqual(idx['by_folder']['04_기술역량'], 1)

    def test_03_validate_kb_reuse_flags_stale_price_expired_cert_unavailable_staff_and_domain_mismatch(self) -> None:
        ref = '2026-12-05'

        stale_price = {
            'entry_id': 'KB-PRICE-1',
            'folder': '09_가격및산정기준',
            'title': '2025년 노임단가표',
            'domain': 'ALL',
            'effective_date': '2025-01-01',
            'unit_price': 10_000_000,
        }
        r_price = validate_kb_reuse(stale_price, target_domain='DR_BCP', reference_date=ref)
        self.assertFalse(r_price['reusable'])
        self.assertEqual(r_price['status'], 'BLOCKED')
        self.assertIn('STALE_PRICE', [b['code'] for b in r_price['blockers']])

        expired_cert = {
            'entry_id': 'KB-CERT-1',
            'folder': '10_인증및증빙',
            'title': 'ISO 22301 인증서',
            'domain': 'DR_BCP',
            'effective_date': '2023-01-01',
            'expiry_date': '2026-01-01',
        }
        r_cert = validate_kb_reuse(expired_cert, target_domain='DR_BCP', reference_date=ref)
        self.assertFalse(r_cert['reusable'])
        self.assertIn('EXPIRED_ENTRY', [b['code'] for b in r_cert['blockers']])

        unavail_staff = {
            'entry_id': 'KB-STAFF-1',
            'folder': '03_전문인력',
            'title': '홍길동 수석 아키텍트',
            'domain': 'DR_BCP',
            'effective_date': '2026-11-01',
            'staff_status': '타사업투입',
        }
        r_staff = validate_kb_reuse(unavail_staff, target_domain='DR_BCP', reference_date=ref)
        self.assertFalse(r_staff['reusable'])
        self.assertIn('STAFF_UNAVAILABLE', [b['code'] for b in r_staff['blockers']])

        wrong_domain = {
            'entry_id': 'KB-DOM-1',
            'folder': '02_수행실적',
            'title': 'AI 챗봇 구축 실적',
            'domain': 'AI_DATA',
            'effective_date': '2026-06-01',
            'expiry_date': '2028-06-01',
        }
        r_dom = validate_kb_reuse(wrong_domain, target_domain='CLOUD_MIGRATION', reference_date=ref)
        self.assertFalse(r_dom['reusable'])
        self.assertIn('DOMAIN_MISMATCH', [b['code'] for b in r_dom['blockers']])

    def test_04_validate_kb_reuse_approves_fresh_matching_entry_and_flags_past_proposal_adaptation(self) -> None:
        ref = '2026-12-05'
        past_prop = {
            'entry_id': 'KB-PAST-1',
            'folder': '12_과거제안서',
            'title': '2026년 클라우드 전환 제안서',
            'domain': 'CLOUD_MIGRATION',
            'effective_date': '2026-10-01',
            'expiry_date': '2027-10-01',
            'verified': True,
        }
        res = validate_kb_reuse(past_prop, target_domain='CLOUD_MIGRATION', reference_date=ref)
        self.assertTrue(res['reusable'])
        self.assertEqual(res['status'], 'REVIEW_REQUIRED')
        self.assertIn('ADAPTATION_REQUIRED', [w['code'] for w in res['warnings']])

    def test_05_query_proposal_kb_filters_blocked_entries_by_default(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '04_기술역량' / 'valid_dr.md',
            '---\ntitle: "재해복구 자동 전환 솔루션"\ndomain: DR_BCP\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\n재해복구 오케스트레이션 기능\n',
        )
        _write_lf(
            kb_dir / '04_기술역량' / 'expired_dr.md',
            '---\ntitle: "구형 재해복구 솔루션"\ndomain: DR_BCP\neffective_date: 2023-01-01\nexpiry_date: 2025-01-01\nverified: true\n---\n재해복구 구버전\n',
        )
        idx = index_proposal_kb(kb_dir)
        q = query_proposal_kb(idx, '재해복구', target_domain='DR_BCP', reference_date='2026-12-05')
        self.assertEqual(q['total_matched'], 1)
        self.assertEqual(q['blocked_count'], 1)
        self.assertEqual(q['results'][0]['title'], '재해복구 자동 전환 솔루션')

    def test_06_scan_public_repo_leak_clean_when_only_templates_exist_with_gitignore(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(self.root / 'README.md', '# Public Repo\nNo private vendor data here.\n')
        scan = scan_public_repo_leak(self.root)
        self.assertTrue(scan['clean'])
        self.assertEqual(scan['status'], 'PASS')
        self.assertEqual(scan['finding_count'], 0)

    def test_07_scan_public_repo_leak_detects_kb_artifacts_pricing_and_korean_pii(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(kb_dir / '09_가격및산정기준' / '내부단가표.csv', '등급,단가\n특급,12000000\n')
        _write_lf(
            self.root / 'leaked_staff.txt',
            '담당자: 김철수, 주민번호: 900101-1234567, 연락처: 010-9876-5432, 이메일: chulsoo@vendor-secret.co.kr\n',
        )
        scan = scan_public_repo_leak(self.root)
        self.assertFalse(scan['clean'])
        self.assertEqual(scan['status'], 'LEAK_DETECTED')
        types = set(scan['summary_by_type'])
        self.assertIn('KB_PRIVATE_ARTIFACT', types)
        self.assertIn('SENSITIVE_VENDOR_FILE', types)
        self.assertIn('PII_RRN', types)
        self.assertIn('PII_PHONE', types)
        self.assertIn('PII_EMAIL', types)
        # Ensure raw RRN is redacted in output
        serialized = json.dumps(scan, ensure_ascii=False)
        self.assertNotIn('900101-1234567', serialized)

    def test_08_audit_kb_security_blocks_missing_gitignore_and_rrn_pii(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        (kb_dir / '.gitignore').unlink()
        _write_lf(kb_dir / '03_전문인력' / 'staff.md', '---\ntitle: "인력"\neffective_date: 2026-11-01\n---\n주민번호 880505-1234567\n')
        audit = audit_kb_security(kb_dir, reference_date='2026-12-05')
        self.assertEqual(audit['status'], 'BLOCKED')
        self.assertTrue(any('.gitignore' in e for e in audit['errors']))
        self.assertTrue(any('주민등록번호' in e for e in audit['errors']))

    def test_09_external_reference_registry_validation_and_separation(self) -> None:
        reg = ExternalReferenceRegistry()
        rec = reg.register(
            'EXT-01',
            title='행정안전부 전자정부 표준프레임워크 가이드',
            url='https://www.egovframe.go.kr',
            effective_date='2024-05-01',
            version='4.2',
            issuer='행정안전부',
        )
        self.assertEqual(rec['source_layer'], 'EXTERNAL_OFFICIAL_STANDARD')
        self.assertFalse(rec['rfp_origin'])
        with self.assertRaises(ValueError):
            reg.register('BAD', title='', url='https://example.com', effective_date='2026-01-01', version='1.0')
        with self.assertRaises(ValueError):
            reg.register('BAD2', title='문서', url='ftp://bad.example.com', effective_date='2026-01-01', version='1.0')

    def test_10_technical_proposal_dr_bcp_workflow_and_kb_grounding(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '07_표준아키텍처' / 'dr_arch.md',
            '---\ntitle: "재해복구 이중화 표준 아키텍처"\ndomain: DR_BCP\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\nDR_BCP 아키텍처 기술역량 표준\n',
        )
        idx = index_proposal_kb(kb_dir)
        tech = build_technical_proposal(_sample_rfp('DR_BCP'), kb_index=idx, reference_date='2026-12-05')
        self.assertEqual(tech['primary_domain'], 'DR_BCP')
        stages = [s['stage'] for s in tech['domain_designs'][0]['core_workflows']]
        self.assertEqual(stages, ['BIA', 'RTO_RPO_DESIGN', 'REPLICATION_AND_FAILOVER', 'FAILBACK', 'VALIDATION_DRILL'])
        self.assertEqual(len(tech['kb_grounded_capabilities']), 1)
        self.assertEqual(tech['external_references']['source_layer'], 'EXTERNAL_OFFICIAL_STANDARD')
        self.assertTrue(tech['anti_fabrication_guard']['rfp_and_external_refs_separated'])

    def test_11_technical_proposal_supports_all_six_domains(self) -> None:
        for domain in TECHNICAL_DOMAINS:
            with self.subTest(domain=domain):
                res = build_technical_proposal(_sample_rfp(domain))
                self.assertEqual(res['primary_domain'], domain)
                self.assertGreaterEqual(len(res['domain_designs'][0]['architecture_layers']), 3)
                self.assertGreaterEqual(len(res['domain_designs'][0]['core_workflows']), 3)
                self.assertGreaterEqual(len(res['unconfirmed_items']), 1)
                self.assertEqual(res['unconfirmed_items'][0]['tag'], VENDOR_CONFIRM_TAG)

    def test_12_methodology_plan_covers_all_six_project_types_and_required_sections(self) -> None:
        rfp = _sample_rfp('CLOUD_MIGRATION')
        required_keys = {
            'phases', 'wbs', 'r_and_r', 'deliverables_schedule',
            'quality_plan', 'security_plan', 'risk_plan',
            'test_plan', 'training_plan', 'handover_plan',
        }
        for mtype in METHODOLOGY_TYPES:
            with self.subTest(project_type=mtype):
                plan = build_methodology_plan(mtype, rfp)
                self.assertEqual(plan['project_type'], mtype)
                self.assertTrue(required_keys.issubset(plan.keys()))
                self.assertAlmostEqual(plan['wbs_total_share_pct'], 100.0, places=1)
                self.assertGreaterEqual(len(plan['phases']), 4)

    def test_13_methodology_plan_rejects_unknown_project_type(self) -> None:
        with self.assertRaises(ValueError):
            build_methodology_plan('UNKNOWN_PROJECT', {})

    def test_14_verify_vendor_evidence_tags_all_missing_items_when_no_kb(self) -> None:
        ev = verify_vendor_evidence(_sample_rfp('DR_BCP'), kb_index=None)
        self.assertEqual(ev['summary']['verified_count'], 0)
        self.assertEqual(ev['summary']['missing_or_unverified_count'], len(EVIDENCE_CATEGORIES))
        self.assertEqual(ev['summary']['readiness_status'], 'VENDOR_CONFIRMATION_REQUIRED')
        categories = {item['category'] for item in ev['vendor_required_evidence_list']}
        self.assertIn('수행실적', categories)
        self.assertIn('투입인력 및 경력', categories)
        self.assertIn('인증서 및 특허', categories)
        self.assertIn('보유 솔루션 사양', categories)
        self.assertIn('확정 견적', categories)
        self.assertIn('협력사', categories)
        self.assertIn('법적 확약', categories)
        for item in ev['vendor_required_evidence_list']:
            self.assertEqual(item['tag'], VENDOR_CONFIRM_TAG)
            self.assertTrue(item['required_proof_document'])

    def test_15_verify_vendor_evidence_accepts_valid_kb_and_rejects_expired_evidence(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '02_수행실적' / 'valid_ref.md',
            '---\ntitle: "공공 DR 구축 실적"\ndomain: DR_BCP\neffective_date: 2026-06-01\nexpiry_date: 2028-06-01\nverified: true\nevidence_doc: "실적증명서.pdf"\n---\nDR 실적\n',
        )
        _write_lf(
            kb_dir / '10_인증및증빙' / 'expired_iso.md',
            '---\ntitle: "만료된 ISO 인증서"\ndomain: DR_BCP\neffective_date: 2023-01-01\nexpiry_date: 2025-12-31\nverified: true\nevidence_doc: "ISO.pdf"\n---\n만료됨\n',
        )
        idx = index_proposal_kb(kb_dir)
        ev = verify_vendor_evidence(_sample_rfp('DR_BCP'), kb_index=idx, reference_date='2026-12-05')
        verified_cats = {x['category'] for x in ev['verified_evidence_list']}
        missing_by_cat = {x['category']: x for x in ev['vendor_required_evidence_list']}
        self.assertIn('수행실적', verified_cats)
        self.assertIn('인증서 및 특허', missing_by_cat)
        self.assertEqual(missing_by_cat['인증서 및 특허']['status'], 'EXPIRED_OR_INVALID_IN_KB')

    def test_16_cost_resource_plan_never_fabricates_missing_unit_prices(self) -> None:
        rfp = _sample_rfp('SI_BUILD')
        meth = build_methodology_plan('SI_BUILD', rfp)
        cost = build_cost_resource_plan(rfp, meth, kb_index=None)
        self.assertTrue(cost['wbs_alignment_valid'])
        self.assertFalse(cost['all_rates_confirmed'])
        self.assertIsNone(cost['total_cost_krw'])
        self.assertEqual(cost['total_cost_display'], VENDOR_CONFIRM_TAG)
        self.assertEqual(cost['budget_cap_status'], 'PENDING_UNIT_RATES')
        for line in cost['resource_lines']:
            self.assertIsNone(line['unit_rate_krw'])
            self.assertEqual(line['unit_rate_display'], VENDOR_CONFIRM_TAG)

    def test_17_cost_resource_plan_validates_budget_cap_with_verified_kb_rates(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '09_가격및산정기준' / 'rates_2026.json',
            json.dumps({
                'title': '2026년 표준 노임단가 기준',
                'domain': 'ALL',
                'effective_date': '2026-11-01',
                'expiry_date': '2027-06-30',
                'verified': True,
                'evidence_doc': 'SW기술자_단가표_2026.pdf',
                'role_rates': {
                    'PM': 10_000_000,
                    '아키텍트': 10_000_000,
                    '응용/기술PL': 8_000_000,
                    '품질/보안담당': 8_000_000,
                    '인프라/전환담당': 8_000_000,
                },
            }, ensure_ascii=False),
        )
        idx = index_proposal_kb(kb_dir)
        rfp = _sample_rfp('SI_BUILD')
        meth = build_methodology_plan('SI_BUILD', rfp)

        within = build_cost_resource_plan(rfp, meth, kb_index=idx, reference_date='2026-12-05')
        self.assertTrue(within['all_rates_confirmed'])
        self.assertTrue(within['within_budget'])
        self.assertEqual(within['budget_cap_status'], 'WITHIN_BUDGET')
        self.assertIsInstance(within['total_cost_krw'], int)

        low_budget_rfp = _sample_rfp('SI_BUILD')
        low_budget_rfp['project_overview']['budget_krw'] = 10_000_000
        exceeds = build_cost_resource_plan(low_budget_rfp, meth, kb_index=idx, reference_date='2026-12-05')
        self.assertFalse(exceeds['within_budget'])
        self.assertEqual(exceeds['budget_cap_status'], 'EXCEEDS_BUDGET')

    def test_18_cost_resource_plan_ignores_stale_kb_rates(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '09_가격및산정기준' / 'old_rates_2024.json',
            json.dumps({
                'title': '2024년 구 노임단가',
                'domain': 'ALL',
                'effective_date': '2024-01-01',
                'verified': True,
                'role_rates': {'PM': 9_000_000},
            }, ensure_ascii=False),
        )
        idx = index_proposal_kb(kb_dir)
        rfp = _sample_rfp('SI_BUILD')
        meth = build_methodology_plan('SI_BUILD', rfp)
        cost = build_cost_resource_plan(rfp, meth, kb_index=idx, reference_date='2026-12-05')
        self.assertFalse(cost['all_rates_confirmed'])
        self.assertIn('PM', cost['missing_rate_roles'])

    def test_19_zero_middle_dots_in_all_generated_korean_outputs(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_res = init_proposal_kb(kb_dir)
        idx = index_proposal_kb(kb_dir)
        tech = build_technical_proposal(_sample_rfp('AI_DATA'), kb_index=idx)
        meth = build_methodology_plan('AI_DATA', _sample_rfp('AI_DATA'))
        evid = verify_vendor_evidence(_sample_rfp('AI_DATA'), kb_index=idx)
        cost = build_cost_resource_plan(_sample_rfp('AI_DATA'), meth, kb_index=idx)
        audit = audit_kb_security(kb_dir)

        all_texts = []
        for payload in (init_res, idx, tech, meth, evid, cost, audit):
            all_texts.extend(_collect_strings(payload))
        for p in kb_dir.rglob('README.md'):
            all_texts.append(p.read_text(encoding='utf-8'))

        for s in all_texts:
            found = [c for c in DOTS if c in s]
            self.assertEqual(found, [], f'prohibited middle dot found in: {s!r}')

    def test_20_zero_network_calls_offline_enforcement(self) -> None:
        with patch.object(socket, 'create_connection', side_effect=AssertionError('network call forbidden')):
            kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
            init_proposal_kb(kb_dir)
            idx = index_proposal_kb(kb_dir)
            tech = build_technical_proposal(_sample_rfp('SECURITY_ZERO_TRUST'), kb_index=idx)
            meth = build_methodology_plan('PMO', _sample_rfp('SECURITY_ZERO_TRUST'))
            ev = verify_vendor_evidence(_sample_rfp('SECURITY_ZERO_TRUST'), kb_index=idx)
            cost = build_cost_resource_plan(_sample_rfp('SECURITY_ZERO_TRUST'), meth, kb_index=idx)
            scan = scan_public_repo_leak(self.root)
            self.assertEqual(tech['primary_domain'], 'SECURITY_ZERO_TRUST')
            self.assertEqual(meth['project_type'], 'PMO')
            self.assertEqual(ev['summary']['readiness_status'], 'VENDOR_CONFIRMATION_REQUIRED')
            self.assertEqual(cost['budget_cap_status'], 'PENDING_UNIT_RATES')
            self.assertTrue(scan['clean'])

    def test_21_regression_metadata_less_kb_file_is_never_marked_verified(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(kb_dir / '02_수행실적' / 'a.md', '공공 클라우드 전환 15건 수행했다.\n')
        _write_lf(
            kb_dir / '04_기술역량' / 'no_doc.md',
            '---\ntitle: "솔루션"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-10-01\nverified: true\n---\n솔루션 사양\n',
        )
        idx = index_proposal_kb(kb_dir)
        ev = verify_vendor_evidence(_sample_rfp('CLOUD_MIGRATION'), kb_index=idx, reference_date='2026-12-05')
        self.assertEqual(ev['summary']['verified_count'], 0)
        by_cat = {x['category']: x for x in ev['vendor_required_evidence_list']}
        self.assertIn('수행실적', by_cat)
        self.assertEqual(by_cat['수행실적']['tag'], VENDOR_CONFIRM_TAG)
        self.assertEqual(by_cat['보유 솔루션 사양']['status'], 'UNVERIFIED_KB_ENTRY')

    def test_22_regression_shared_folder_does_not_conflate_cert_and_legal_commitment(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '10_인증및증빙' / 'iso27001.md',
            '---\ntitle: "ISO 27001 정보보호 인증서"\ndomain: ALL\neffective_date: 2026-01-01\nexpiry_date: 2028-01-01\nverified: true\nevidence_doc: "iso27001.pdf"\n---\n정보보호 인증\n',
        )
        idx = index_proposal_kb(kb_dir)
        ev = verify_vendor_evidence(_sample_rfp('DR_BCP'), kb_index=idx, reference_date='2026-12-05')
        verified_cats = {x['category'] for x in ev['verified_evidence_list']}
        missing_cats = {x['category'] for x in ev['vendor_required_evidence_list']}
        self.assertIn('인증서 및 특허', verified_cats)
        self.assertIn('법적 확약', missing_cats)

    def test_23_regression_external_refs_avoid_placeholder_dates(self) -> None:
        for dom in ('CLOUD_MIGRATION', 'ISP_ISMP', 'SI_BUILD'):
            tech = build_technical_proposal(_sample_rfp(dom))
            refs = tech['external_references']['references']
            for ref in refs:
                self.assertNotEqual(ref['effective_date'], '2024-01-01')
                if ref['ref_id'].startswith('EXT-STD-EGOV'):
                    self.assertEqual(ref['verification_status'], 'UNVERIFIED_NEEDS_CONFIRMATION')

        dr_tech = build_technical_proposal(_sample_rfp('DR_BCP'))
        self.assertEqual(dr_tech['external_references']['references'][0]['verification_status'], 'VERIFIED_OFFICIAL_STANDARD')

    def test_24_regression_technical_proposal_surfaces_verified_kb_capabilities(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '04_기술역량' / 'cloud_landing_zone.md',
            '---\ntitle: "표준 랜딩존 자동화 모듈"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\nevidence_doc: "제품규격서.pdf"\n---\n컨테이너 및 멀티계정 자동 구성 지원\n',
        )
        _write_lf(
            kb_dir / '02_수행실적' / 'cloud_case.md',
            '---\ntitle: "공공기관 인프라 이전 수행"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-09-01\nexpiry_date: 2027-09-01\nverified: true\nevidence_doc: "실적증명서.pdf"\n---\n무중단 시스템 이전 완료\n',
        )
        idx = index_proposal_kb(kb_dir)
        tech = build_technical_proposal(_sample_rfp('CLOUD_MIGRATION'), kb_index=idx, reference_date='2026-12-05')
        self.assertEqual(len(tech['kb_grounded_capabilities']), 2)
        folders = {x['folder'] for x in tech['kb_grounded_capabilities']}
        self.assertEqual(folders, {'04_기술역량', '02_수행실적'})

    def test_25_read_kb_entry_extracts_real_text_tables_from_pdf_hwpx_hwp_with_sidecar(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)

        # PDF with text + drawn table + <filename>.meta.json sidecar
        pdf_path = kb_dir / '02_수행실적' / 'dr_reference.pdf'
        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((40, 40), '공공기관 재해복구 센터 구축 완료 보고', fontname='korea')
        rows = [['사업명', '복구목표'], ['차세대 DR 구축', 'RTO 90분 달성']]
        for r_i, row in enumerate(rows):
            for c_i, val in enumerate(row):
                rect = fitz.Rect(40 + c_i * 180, 70 + r_i * 30, 40 + (c_i + 1) * 180, 70 + (r_i + 1) * 30)
                page.draw_rect(rect)
                page.insert_text((rect.x0 + 4, rect.y0 + 20), val, fontname='korea')
        doc.save(pdf_path)
        doc.close()
        _write_lf(
            kb_dir / '02_수행실적' / 'dr_reference.pdf.meta.json',
            json.dumps({
                'title': '공공 DR 구축 실적증명',
                'domain': 'DR_BCP',
                'effective_date': '2026-06-01',
                'expiry_date': '2028-06-01',
                'verified': True,
                'evidence_doc': 'dr_reference.pdf',
                'tags': ['재해복구', 'DR'],
            }, ensure_ascii=False),
        )

        # HWPX with table + <stem>.meta.json sidecar
        hwpx_path = kb_dir / '04_기술역량' / 'sync_spec.hwpx'
        body = (
            f'<hs:sec xmlns:hs="{HS}" xmlns:hp="{HP}">'
            '<hp:p><hp:run><hp:t>실시간 스토리지 복제 솔루션 규격</hp:t></hp:run></hp:p>'
            '<hp:p><hp:run><hp:tbl rowCnt="1" colCnt="2">'
            '<hp:tr>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>복제지연</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="0"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '<hp:tc><hp:subList><hp:p><hp:run><hp:t>RPO 5분 이내</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="1"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc>'
            '</hp:tr>'
            '</hp:tbl></hp:run></hp:p>'
            '</hs:sec>'
        )
        with zipfile.ZipFile(hwpx_path, 'w') as z:
            z.writestr('mimetype', 'application/hwp+zip')
            z.writestr('Contents/content.hpf', '<package><manifest><item id="s0" href="Contents/section0.xml"/></manifest><spine><itemref idref="s0"/></spine></package>')
            z.writestr('Contents/section0.xml', body)
        _write_lf(
            kb_dir / '04_기술역량' / 'sync_spec.meta.json',
            json.dumps({
                'title': '실시간 복제 솔루션 사양서',
                'domain': 'DR_BCP',
                'effective_date': '2026-08-01',
                'expiry_date': '2028-08-01',
                'verified': True,
                'evidence_doc': 'sync_spec.hwpx',
            }, ensure_ascii=False),
        )

        # HWP binary
        hwp_path = kb_dir / '05_수행방법론' / 'dr_method.hwp'
        hwp_path.write_bytes(hwp_fixture('모의훈련 표준 절차 및 점검표'))

        idx = index_proposal_kb(kb_dir)
        # Sidecar .meta.json files must NOT be double-counted as separate entries
        self.assertEqual(idx['entry_count'], 3)
        by_name = {e['file_name']: e for e in idx['entries']}

        pdf_entry = by_name['dr_reference.pdf']
        self.assertIn('공공기관 재해복구 센터 구축 완료 보고', pdf_entry['text'])
        self.assertIn('RTO 90분 달성', pdf_entry['text'])
        self.assertTrue(pdf_entry['tables'])
        self.assertTrue(pdf_entry['verified'])
        self.assertEqual(pdf_entry['domain'], 'DR_BCP')

        hwpx_entry = by_name['sync_spec.hwpx']
        self.assertIn('실시간 스토리지 복제 솔루션 규격', hwpx_entry['text'])
        self.assertIn('RPO 5분 이내', hwpx_entry['text'])
        self.assertTrue(hwpx_entry['tables'])
        self.assertTrue(hwpx_entry['verified'])

        hwp_entry = by_name['dr_method.hwp']
        self.assertIn('모의훈련 표준 절차', hwp_entry['text'])
        self.assertFalse(hwp_entry['verified'])

    def test_26_read_kb_entry_extracts_real_text_tables_from_docx_xlsx_pptx(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)

        # DOCX
        docx_path = kb_dir / '10_인증및증빙' / 'isms_cert.docx'
        doc = docx.Document()
        doc.sections[0].header.paragraphs[0].text = '공식 인증 증빙 문서'
        doc.add_paragraph('ISMS-P 정보보호 및 개인정보보호 관리체계 인증 보유')
        tbl = doc.add_table(rows=2, cols=2)
        tbl.cell(0, 0).text = '인증범위'
        tbl.cell(0, 1).text = '인증번호'
        tbl.cell(1, 0).text = '클라우드 대국민 포털'
        tbl.cell(1, 1).text = 'ISMS-P-2026-001'
        doc.save(docx_path)
        _write_lf(
            kb_dir / '10_인증및증빙' / 'isms_cert.docx.meta.json',
            json.dumps({
                'title': 'ISMS-P 인증서 사본',
                'domain': 'ALL',
                'category': 'certifications_patents',
                'effective_date': '2026-01-01',
                'expiry_date': '2028-12-31',
                'verified': True,
                'evidence_doc': 'isms_cert.docx',
            }, ensure_ascii=False),
        )

        # XLSX
        xlsx_path = kb_dir / '09_가격및산정기준' / 'std_rates.xlsx'
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '등급별단가'
        ws.append(['등급', '월단가'])
        ws.append(['특급기술자', 11000000])
        wb.save(xlsx_path)
        _write_lf(
            kb_dir / '09_가격및산정기준' / 'std_rates.meta.json',
            json.dumps({
                'title': '2026 표준 투입 단가표',
                'domain': 'ALL',
                'effective_date': '2026-10-01',
                'expiry_date': '2027-06-30',
                'verified': True,
                'evidence_doc': 'std_rates.xlsx',
                'role': 'PM',
                'unit_price': 11000000,
            }, ensure_ascii=False),
        )

        # PPTX
        pptx_path = kb_dir / '07_표준아키텍처' / 'cloud_ref.pptx'
        prs = pptx.Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = 'CSAP 클라우드 랜딩존 표준 구조'
        tbl_shape = slide.shapes.add_table(2, 2, 100000, 1000000, 5000000, 1200000)
        tbl_shape.table.cell(0, 0).text = '계층'
        tbl_shape.table.cell(0, 1).text = '구성요소'
        tbl_shape.table.cell(1, 0).text = '네트워크'
        tbl_shape.table.cell(1, 1).text = 'IaaS 허브스포크 VPC'
        slide.notes_slide.notes_text_frame.text = 'PaaS 컨테이너 오케스트레이션 연계 포함'
        prs.save(pptx_path)
        _write_lf(
            kb_dir / '07_표준아키텍처' / 'cloud_ref.pptx.meta.json',
            json.dumps({
                'title': '클라우드 랜딩존 참조 아키텍처',
                'domain': 'CLOUD_MIGRATION',
                'effective_date': '2026-09-01',
                'expiry_date': '2027-09-01',
                'verified': True,
                'evidence_doc': 'cloud_ref.pptx',
            }, ensure_ascii=False),
        )

        idx = index_proposal_kb(kb_dir)
        self.assertEqual(idx['entry_count'], 3)
        by_name = {e['file_name']: e for e in idx['entries']}

        self.assertIn('ISMS-P-2026-001', by_name['isms_cert.docx']['text'])
        self.assertTrue(by_name['isms_cert.docx']['tables'])
        self.assertIn('특급기술자', by_name['std_rates.xlsx']['text'])
        self.assertTrue(by_name['std_rates.xlsx']['tables'])
        self.assertIn('CSAP 클라우드 랜딩존 표준 구조', by_name['cloud_ref.pptx']['text'])
        self.assertIn('IaaS 허브스포크 VPC', by_name['cloud_ref.pptx']['text'])
        self.assertIn('PaaS 컨테이너', by_name['cloud_ref.pptx']['text'])
        self.assertTrue(by_name['cloud_ref.pptx']['tables'])

        ev = verify_vendor_evidence(_sample_rfp('DR_BCP'), kb_index=idx, reference_date='2026-12-05')
        verified_cats = {x['category'] for x in ev['verified_evidence_list']}
        self.assertIn('인증서 및 특허', verified_cats)
        self.assertIn('확정 견적', verified_cats)

    def test_27_read_kb_entry_binary_without_sidecar_stays_unverified(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        pdf_path = kb_dir / '02_수행실적' / 'unverified_claim.pdf'
        doc = fitz.open()
        page = doc.new_page()
        page.insert_text((40, 60), '유사 사업 수행실적 12건 보유', fontname='korea')
        doc.save(pdf_path)
        doc.close()

        idx = index_proposal_kb(kb_dir)
        entry = idx['entries'][0]
        self.assertIn('수행실적 12건 보유', entry['text'])
        self.assertFalse(entry['verified'])
        ev = verify_vendor_evidence(_sample_rfp('DR_BCP'), kb_index=idx, reference_date='2026-12-05')
        self.assertEqual(ev['summary']['verified_count'], 0)

    def test_28_query_proposal_kb_korean_domain_synonym_expansion(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)

        docs = [
            ('07_표준아키텍처', 'dr_entry.md', 'DR 및 BCP 전략', 'DR_BCP', 'RTO 1시간 및 RPO 10분 목표 아키텍처'),
            ('07_표준아키텍처', 'cloud_entry.md', 'Cloud CSAP 전환', 'CLOUD_MIGRATION', 'IaaS 및 PaaS 기반 공공 클라우드 전환'),
            ('06_사업관리', 'ito_entry.md', 'ITO 운영 SLA 관리', 'ALL', 'ITSM 프로세스 기반 SLA 준수 체계'),
            ('06_사업관리', 'qa_entry.md', '전자정부 QA 점검', 'ALL', '단계별 QA 품질 점검 및 산출물 검증'),
            ('04_기술역량', 'ai_entry.md', 'LLM MLOps 플랫폼', 'AI_DATA', 'LLM 서빙 및 MLOps 자동화 파이프라인'),
        ]
        for folder, fname, title, dom, body in docs:
            _write_lf(
                kb_dir / folder / fname,
                f'---\ntitle: "{title}"\ndomain: {dom}\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\n{body}\n',
            )
        idx = index_proposal_kb(kb_dir)

        cases = [
            ('재해복구', 'DR_BCP', 'DR 및 BCP 전략'),
            ('클라우드', 'CLOUD_MIGRATION', 'Cloud CSAP 전환'),
            ('유지보수', None, 'ITO 운영 SLA 관리'),
            ('감리', None, '전자정부 QA 점검'),
            ('인공지능', 'AI_DATA', 'LLM MLOps 플랫폼'),
            ('DR', 'DR_BCP', 'DR 및 BCP 전략'),
        ]
        for query, dom, expected_title in cases:
            with self.subTest(query=query):
                res = query_proposal_kb(idx, query, target_domain=dom, reference_date='2026-12-05')
                self.assertGreaterEqual(res['total_matched'], 1, f'expected match for {query!r}')
                titles = [r['title'] for r in res['results']]
                self.assertIn(expected_title, titles)

    def test_29_query_proposal_kb_bm25_idf_and_length_normalization(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)

        _write_lf(
            kb_dir / '07_표준아키텍처' / 'a_concise.md',
            '---\ntitle: "클라우드 표준 가이드"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\n클라우드 전환 핵심 아키텍처\n',
        )
        filler = ' '.join([f'일반문서항목{i}' for i in range(120)])
        _write_lf(
            kb_dir / '07_표준아키텍처' / 'b_verbose.md',
            f'---\ntitle: "일반 인프라 운영 참고서"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\n{filler} 클라우드 관련 단편 언급\n',
        )
        _write_lf(
            kb_dir / '07_표준아키텍처' / 'c_rare_idf.md',
            '---\ntitle: "클라우드 랜딩존 설계"\ndomain: CLOUD_MIGRATION\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\n클라우드 랜딩존 계정 거버넌스\n',
        )
        idx = index_proposal_kb(kb_dir)

        q1 = query_proposal_kb(idx, '클라우드', target_domain='CLOUD_MIGRATION', reference_date='2026-12-05')
        self.assertGreater(q1['results'][0]['match_score'], q1['results'][-1]['match_score'])
        self.assertEqual(q1['results'][-1]['file_name'], 'b_verbose.md')

        q2 = query_proposal_kb(idx, '클라우드 랜딩존', target_domain='CLOUD_MIGRATION', reference_date='2026-12-05')
        self.assertEqual(q2['results'][0]['file_name'], 'c_rare_idf.md')

    def test_30_query_proposal_kb_short_ascii_word_boundary_safety(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        _write_lf(
            kb_dir / '04_기술역량' / 'unrelated_domain.md',
            '---\ntitle: "Domain Email Gateway"\ndomain: ALL\neffective_date: 2026-10-01\nexpiry_date: 2027-10-01\nverified: true\n---\nHandles domain routing and email filtering only.\n',
        )
        idx = index_proposal_kb(kb_dir)
        res = query_proposal_kb(idx, '인공지능', reference_date='2026-12-05')
        self.assertEqual(res['total_matched'], 0)

    def test_31_attach_law_verification_on_registry_preserves_unverified(self) -> None:
        reg = ExternalReferenceRegistry()
        reg.register(
            'EXT-LAW-01',
            title='전자정부법 클라우드 우선 이용 규정',
            url='https://www.law.go.kr',
            effective_date='[시행일 확인 필요]',
            version='[현행 법령 확인 필요]',
            issuer='행정안전부',
            verification_status='UNVERIFIED_NEEDS_CONFIRMATION',
        )
        reg.register(
            'EXT-STD-02',
            title='공공기관 정보시스템 감리 기준',
            url='https://www.mois.go.kr',
            effective_date='[고시일 확인 필요]',
            version='[고시 버전 확인 필요]',
            issuer='행정안전부',
            verification_status='UNVERIFIED_NEEDS_CONFIRMATION',
        )

        updated = reg.attach_law_verification(
            'EXT-LAW-01',
            law_name='전자정부법',
            effective_date='2025-07-08',
            article='제54조의2',
            source_url='https://www.law.go.kr/법령/전자정부법',
            verified_at='2026-12-06T01:00:00Z',
        )
        self.assertEqual(updated['verification_status'], 'VERIFIED_OFFICIAL_LAW')
        self.assertEqual(updated['verification_source'], 'korean-law-node')
        self.assertEqual(updated['law_name'], '전자정부법')
        self.assertEqual(updated['article'], '제54조의2')
        self.assertEqual(updated['effective_date'], '2025-07-08')
        self.assertEqual(reg.get('EXT-STD-02')['verification_status'], 'UNVERIFIED_NEEDS_CONFIRMATION')

    def test_32_attach_law_verification_helper_dict_list_and_validation(self) -> None:
        tech = build_technical_proposal(_sample_rfp('CLOUD_MIGRATION'))
        ext_dict = tech['external_references']
        target_id = ext_dict['references'][0]['ref_id']
        res_dict = attach_law_verification(
            ext_dict,
            target_id,
            law_name='클라우드컴퓨팅 발전 및 이용자 보호에 관한 법률',
            effective_date='2025-01-31',
            article='제20조',
            source_url='https://www.law.go.kr/법령/클라우드컴퓨팅법',
            verified_at='2026-12-06',
        )
        self.assertEqual(res_dict['verification_status'], 'VERIFIED_OFFICIAL_LAW')
        self.assertEqual(ext_dict['references'][0]['verification_status'], 'VERIFIED_OFFICIAL_LAW')

        ref_list: list[dict] = []
        created = attach_law_verification(
            ref_list,
            'EXT-LAW-NEW',
            law_name='개인정보 보호법',
            effective_date='2025-03-13',
            article='제29조',
            source_url='https://www.law.go.kr/법령/개인정보보호법',
            verified_at='2026-12-06',
        )
        self.assertEqual(created['verification_status'], 'VERIFIED_OFFICIAL_LAW')
        self.assertEqual(len(ref_list), 1)

        reg = ExternalReferenceRegistry()
        with self.assertRaises(ValueError):
            attach_law_verification(
                reg,
                'BAD-URL',
                law_name='전자정부법',
                effective_date='2025-07-08',
                article='제1조',
                source_url='ftp://law.go.kr',
                verified_at='2026-12-06',
            )
        with self.assertRaises(ValueError):
            attach_law_verification(
                reg,
                'BAD-DATE',
                law_name='전자정부법',
                effective_date='[미확인]',
                article='제1조',
                source_url='https://www.law.go.kr',
                verified_at='2026-12-06',
            )

    def test_33_audit_kb_security_detects_pii_in_binary_docx_entry(self) -> None:
        kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
        init_proposal_kb(kb_dir)
        staff_docx = kb_dir / '03_전문인력' / 'staff_profile.docx'
        doc = docx.Document()
        doc.add_paragraph('성명: 김투입, 주민등록번호: 900101-1234567')
        doc.save(staff_docx)

        audit = audit_kb_security(kb_dir, reference_date='2026-12-05')
        self.assertEqual(audit['status'], 'BLOCKED')
        self.assertTrue(any('주민등록번호' in e for e in audit['errors']))

    def test_34_zero_middle_dots_offline_and_lf_no_bom_hygiene_v7(self) -> None:
        with patch.object(socket, 'create_connection', side_effect=AssertionError('network call forbidden')):
            kb_dir = self.root / 'PROPOSAL_KNOWLEDGE_BASE'
            init_proposal_kb(kb_dir)
            docx_path = kb_dir / '04_기술역량' / 'ai_platform.docx'
            doc = docx.Document()
            doc.add_paragraph('AI 및 LLM 기반 RAG MLOps 운영 체계')
            doc.save(docx_path)
            _write_lf(
                kb_dir / '04_기술역량' / 'ai_platform.docx.meta.json',
                json.dumps({
                    'title': '인공지능 RAG 플랫폼',
                    'domain': 'AI_DATA',
                    'effective_date': '2026-10-01',
                    'expiry_date': '2027-10-01',
                    'verified': True,
                    'evidence_doc': 'ai_platform.docx',
                }, ensure_ascii=False),
            )
            idx = index_proposal_kb(kb_dir)
            q = query_proposal_kb(idx, '인공지능', target_domain='AI_DATA', reference_date='2026-12-05')
            self.assertEqual(q['total_matched'], 1)
            reg = ExternalReferenceRegistry()
            law = attach_law_verification(
                reg,
                'EXT-LAW-AI',
                law_name='인공지능 발전과 신뢰 기반 조성 등에 관한 기본법',
                effective_date='2026-01-22',
                article='제31조',
                source_url='https://www.law.go.kr/법령/인공지능기본법',
                verified_at='2026-12-06',
            )
            for s in _collect_strings({'q': q, 'law': law}):
                self.assertEqual([c for c in DOTS if c in s], [], f'prohibited middle dot in: {s!r}')

        scripts_dir = Path(__file__).resolve().parent
        for fname in ('apex81_proposal_kb_builder.py', 'test_apex81.py'):
            raw = (scripts_dir / fname).read_bytes()
            self.assertFalse(raw.startswith(b'\xef\xbb\xbf'), f'{fname} must not have UTF-8 BOM')
            self.assertNotIn(b'\r\n', raw, f'{fname} must use LF line endings only')


if __name__ == '__main__':
    unittest.main()
