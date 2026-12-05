"""Offline deterministic tests for apex79_live_ai_orchestrator.py (0 paid API calls)."""
from __future__ import annotations

import base64
import io
import json
import os
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageDraw

from apex79_live_ai_orchestrator import (
    AGENT_ROLES,
    CodexCliVisionCritic,
    ContentAddressedAssetCache,
    CrossProviderVisionCritic,
    DeliveryBlockedError,
    DeliveryController,
    EgressPolicyError,
    HostNativeImageReceiptAdapter,
    ImmutableAuditLedger,
    LedgerTamperError,
    MultiProviderImageAdapter,
    OrchestratorError,
    PIPELINE_STATES,
    ParallelAssetPool,
    PerceptualDedupIndex,
    RoleIsolationError,
    StageDAG,
    StageNode,
    check_egress_allowed,
    compute_perceptual_hash,
    discover_image_models,
    generate_sbom,
    main as cli_main,
    perceptual_hamming_distance,
    run_input_fuzz_suite,
    run_orchestrated_pipeline,
    sanitize_secrets,
    select_independent_critic_provider,
)


def _make_png(color: tuple[int, int, int] = (20, 60, 120), pattern: str = 'solid', size: tuple[int, int] = (512, 512)) -> bytes:
    im = Image.new('RGB', size, color)
    draw = ImageDraw.Draw(im)
    if pattern == 'stripes':
        for x in range(0, size[0], 32):
            draw.rectangle([x, 0, x + 16, size[1]], fill=(240, 240, 240))
    elif pattern == 'diagonal':
        for i in range(0, size[0], 24):
            draw.line([(i, 0), (0, i)], fill=(255, 180, 40), width=6)
    elif pattern == 'blocks':
        draw.rectangle([40, 40, 220, 220], fill=(220, 40, 40))
        draw.rectangle([260, 260, 480, 480], fill=(40, 200, 120))
    buf = io.BytesIO()
    im.save(buf, format='PNG')
    return buf.getvalue()


def _all_passing_gates() -> dict[str, dict]:
    return {f'G{i}': {'status': 'PASS', 'errors': []} for i in range(1, 11)}


class TestApex79Orchestrator(unittest.TestCase):
    def test_01_canonical_9_state_dag_order(self):
        res = run_orchestrated_pipeline({'project': 'demo'})
        self.assertEqual(res['pipeline']['status'], 'PASS')
        self.assertEqual(tuple(res['pipeline']['order']), PIPELINE_STATES)
        self.assertEqual(res['pipeline']['final_state'], 'RELEASE_APPROVED')
        self.assertEqual(res['ledger']['entry_count'], 9)

    def test_02_dag_rejects_cycle(self):
        dag = StageDAG([
            StageNode('A', 'Analyst', ('B',), lambda ctx: {'status': 'PASS'}),
            StageNode('B', 'Builder', ('A',), lambda ctx: {'status': 'PASS'}),
        ])
        with self.assertRaises(OrchestratorError):
            dag.topological_order()

    def test_03_dag_rejects_unknown_dependency(self):
        dag = StageDAG([
            StageNode('A', 'Analyst', ('MISSING',), lambda ctx: {'status': 'PASS'}),
        ])
        with self.assertRaises(OrchestratorError):
            dag.topological_order()

    def test_04_role_isolation_blocks_wrong_role(self):
        bad_actors = {
            'SOURCE_VERIFIED': ('Builder', 'b1'),  # Expected Analyst
            'STORYBOARD_APPROVED': ('Analyst', 'a1'),
            'VISUAL_PLAN_READY': ('ArtDirector', 'art1'),
            'ASSETS_GENERATED': ('ArtDirector', 'art1'),
            'SCENE_COMPILED': ('Builder', 'b1'),
            'DRAFT_RENDERED': ('Builder', 'b1'),
            'QA_AUDITED': ('VisionCritic', 'vc1'),
            'REPAIRED': ('Builder', 'b1'),
            'RELEASE_APPROVED': ('ReleaseAuditor', 'ra1'),
        }
        with self.assertRaises(RoleIsolationError):
            run_orchestrated_pipeline({}, actors=bad_actors)

    def test_05_role_isolation_blocks_producer_self_approval(self):
        same_actor = {
            'SOURCE_VERIFIED': ('Analyst', 'analyst-1'),
            'STORYBOARD_APPROVED': ('Analyst', 'analyst-1'),
            'VISUAL_PLAN_READY': ('ArtDirector', 'shared-actor'),
            'ASSETS_GENERATED': ('ArtDirector', 'shared-actor'),
            'SCENE_COMPILED': ('Builder', 'builder-1'),
            'DRAFT_RENDERED': ('Builder', 'builder-1'),
            'QA_AUDITED': ('VisionCritic', 'shared-actor'),  # Self-approval!
            'REPAIRED': ('Builder', 'builder-1'),
            'RELEASE_APPROVED': ('ReleaseAuditor', 'auditor-1'),
        }
        with self.assertRaises(RoleIsolationError):
            run_orchestrated_pipeline({}, actors=same_actor)

    def test_06_fail_closed_stage_failure_blocks_pipeline(self):
        with self.assertRaises(OrchestratorError):
            run_orchestrated_pipeline(
                {},
                handlers={'QA_AUDITED': lambda ctx: {'status': 'BLOCKED', 'summary': 'vision defect'}},
            )

    def test_07_fail_closed_delivery_blocks_on_failed_gate(self):
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            artifact = td_path / 'deck.pptx'
            artifact.write_bytes(b'PK-demo')
            res = run_orchestrated_pipeline({})
            ledger = ImmutableAuditLedger(entries=res['ledger']['entries'])
            gates = _all_passing_gates()
            gates['G7'] = {'status': 'BLOCKED', 'errors': ['unverified image model']}
            deliver_dir = td_path / 'deliver'
            with self.assertRaises(DeliveryBlockedError):
                DeliveryController.export_deliverable(
                    res['pipeline'], gates, ledger, {'pptx': artifact}, deliver_dir
                )
            self.assertFalse((deliver_dir / 'deck.pptx').exists())

    def test_08_delivery_succeeds_when_all_9_states_and_10_gates_pass(self):
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            artifact = td_path / 'deck.pptx'
            artifact.write_bytes(b'PK-valid-deck')
            deliver_dir = td_path / 'deliver'
            res = run_orchestrated_pipeline(
                {},
                gate_results=_all_passing_gates(),
                artifacts={'pptx': artifact},
                deliver_dir=deliver_dir,
            )
            self.assertEqual(res['delivery']['status'], 'RELEASE_APPROVED')
            self.assertTrue((deliver_dir / 'deck.pptx').is_file())
            self.assertTrue((deliver_dir / 'delivery_manifest.json').is_file())

    def test_09_content_addressed_cache_hit_and_corruption_detection(self):
        with tempfile.TemporaryDirectory() as td:
            cache = ContentAddressedAssetCache(td)
            key = cache.cache_key('cloud dr hero', 'openai', 'gpt-image-1', {'size': '1536x1024'})
            blob = _make_png(pattern='stripes')
            put_res = cache.put(key, blob, {'provider': 'openai', 'api_key': 'sk-secret-must-redact'})
            self.assertFalse(put_res['cache_hit'])
            self.assertEqual(put_res['api_key'], '[REDACTED]')

            hit = cache.get(key)
            self.assertIsNotNone(hit)
            self.assertTrue(hit['cache_hit'])
            self.assertEqual(hit['blob'], blob)

            # Tamper cached binary and confirm integrity error
            Path(hit['cache_path']).write_bytes(b'corrupted-bytes')
            with self.assertRaises(OrchestratorError):
                cache.get(key)

    def test_10_parallel_asset_pool_preserves_order(self):
        pool = ParallelAssetPool(max_workers=4)
        tasks = [(f'slide-{i}', lambda idx=i: {'slide': idx, 'ok': True}) for i in range(1, 9)]
        out = pool.run_tasks(tasks)
        self.assertEqual([x['slide'] for x in out], list(range(1, 9)))

    def test_11_discover_image_models_from_mock_clients(self):
        openai_client = types.SimpleNamespace(
            models=types.SimpleNamespace(list=lambda: [types.SimpleNamespace(id='gpt-image-1'), types.SimpleNamespace(id='gpt-4o')])
        )
        google_client = types.SimpleNamespace(
            models=types.SimpleNamespace(list=lambda: [
                types.SimpleNamespace(name='models/gemini-2.5-flash-image'),
                types.SimpleNamespace(name='models/imagen-3.0-generate-002'),
            ])
        )
        self.assertEqual(discover_image_models('openai', openai_client), ['gpt-image-1'])
        self.assertEqual(
            discover_image_models('google', google_client),
            ['imagen-3.0-generate-002', 'gemini-2.5-flash-image'],
        )

    def test_12_image_adapter_requires_explicit_consent_and_respects_offline(self):
        with tempfile.TemporaryDirectory() as td:
            adapter = MultiProviderImageAdapter(offline_mode=False)
            job = {'job_id': 'hero1', 'provider': 'openai', 'requested_model': 'gpt-image-1', 'prompt': 'test'}
            with self.assertRaises(OrchestratorError):
                adapter.generate_image(job, td, allow_external=False)
            offline_adapter = MultiProviderImageAdapter(offline_mode=True)
            with self.assertRaises(EgressPolicyError):
                offline_adapter.generate_image(job, td, allow_external=True)

    def test_13_openai_mock_image_generation_and_cache_reuse(self):
        png = _make_png(pattern='blocks')
        b64 = base64.b64encode(png).decode('ascii')
        calls = {'n': 0}

        def _gen(**kwargs):
            calls['n'] += 1
            return types.SimpleNamespace(
                id='resp_openai_001',
                model='gpt-image-1',
                data=[types.SimpleNamespace(b64_json=b64)],
            )

        mock_client = types.SimpleNamespace(
            images=types.SimpleNamespace(generate=_gen),
            models=types.SimpleNamespace(list=lambda: [types.SimpleNamespace(id='gpt-image-1')]),
        )
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            cache = ContentAddressedAssetCache(td_path / 'cache')
            ledger = ImmutableAuditLedger()
            adapter = MultiProviderImageAdapter(cache=cache, ledger=ledger)
            job = {'job_id': 'hero_dr', 'provider': 'openai', 'requested_model': 'gpt-image-1', 'prompt': 'Cloud DR topology'}
            r1 = adapter.generate_image(job, td_path / 'run1', allow_external=True, client=mock_client)
            self.assertEqual(r1['confirmed_model'], 'gpt-image-1')
            self.assertEqual(r1['generation_id'], 'resp_openai_001')
            self.assertFalse(r1['cache_hit'])
            self.assertEqual(calls['n'], 1)

            # Second call with same prompt+model hits SHA-256 cache without calling API
            r2 = adapter.generate_image(job, td_path / 'run2', allow_external=True, client=mock_client)
            self.assertTrue(r2['cache_hit'])
            self.assertEqual(calls['n'], 1)

    def test_14_gemini_mock_imagen_and_generate_content(self):
        png = _make_png(pattern='diagonal')
        imagen_client = types.SimpleNamespace(
            models=types.SimpleNamespace(
                list=lambda: [types.SimpleNamespace(name='models/imagen-3.0-generate-002')],
                generate_images=lambda **kw: types.SimpleNamespace(
                    response_id='gem_img_123',
                    generated_images=[types.SimpleNamespace(image=types.SimpleNamespace(image_bytes=png))],
                ),
            )
        )
        flash_client = types.SimpleNamespace(
            models=types.SimpleNamespace(
                list=lambda: [types.SimpleNamespace(name='models/gemini-2.5-flash-image')],
                generate_content=lambda **kw: types.SimpleNamespace(
                    response_id='gem_gc_456',
                    model_version='gemini-2.5-flash-image',
                    candidates=[types.SimpleNamespace(
                        content=types.SimpleNamespace(
                            parts=[types.SimpleNamespace(inline_data=types.SimpleNamespace(data=png))]
                        )
                    )],
                ),
            )
        )
        with tempfile.TemporaryDirectory() as td:
            adapter = MultiProviderImageAdapter()
            r1 = adapter.generate_image(
                {'job_id': 'g1', 'provider': 'google', 'requested_model': 'imagen-3.0-generate-002', 'prompt': 'DR'},
                Path(td) / 'o1',
                allow_external=True,
                client=imagen_client,
            )
            self.assertEqual(r1['generation_id'], 'gem_img_123')
            r2 = adapter.generate_image(
                {'job_id': 'g2', 'provider': 'google', 'requested_model': 'gemini-2.5-flash-image', 'prompt': 'ISP'},
                Path(td) / 'o2',
                allow_external=True,
                client=flash_client,
            )
            self.assertEqual(r2['generation_id'], 'gem_gc_456')

    def test_15_perceptual_hash_dedup_detects_duplicate_and_distinct(self):
        idx = PerceptualDedupIndex(max_hamming=5)
        img1 = _make_png(pattern='stripes')
        img2 = _make_png(pattern='diagonal')
        r1 = idx.check_and_register('a1', img1)
        self.assertFalse(r1['duplicate'])
        r_dup = idx.check_and_register('a1_dup', img1)
        self.assertTrue(r_dup['duplicate'])
        self.assertEqual(r_dup['reason'], 'exact_sha256_match')
        r_diff = idx.check_and_register('a2', img2)
        self.assertFalse(r_diff['duplicate'])
        self.assertGreater(perceptual_hamming_distance(compute_perceptual_hash(img1), compute_perceptual_hash(img2)), 5)

    def test_16_semantic_defect_regeneration_controller(self):
        png1 = _make_png(pattern='stripes')
        png2 = _make_png(pattern='blocks')
        call_prompts = []

        def _gen(**kw):
            call_prompts.append(kw['prompt'])
            blob = png1 if len(call_prompts) == 1 else png2
            return types.SimpleNamespace(
                id=f'req_{len(call_prompts)}',
                model='gpt-image-1',
                data=[types.SimpleNamespace(b64_json=base64.b64encode(blob).decode())],
            )

        mock_client = types.SimpleNamespace(images=types.SimpleNamespace(generate=_gen))

        def _critic(img_path: Path, receipt: dict):
            if receipt['generation_id'] == 'req_1':
                return {
                    'decision': 'REJECT',
                    'defects': [{'category': 'ART', 'description': 'blurry zone labels', 'severity': 'BLOCKER', 'bbox': [0.1, 0.1, 0.5, 0.5]}],
                }
            return {'decision': 'ACCEPT', 'defects': []}

        with tempfile.TemporaryDirectory() as td:
            adapter = MultiProviderImageAdapter()
            out = adapter.regenerate_on_semantic_defect(
                {'job_id': 'regen', 'provider': 'openai', 'requested_model': 'gpt-image-1', 'prompt': 'Cloud DR'},
                td,
                _critic,
                max_attempts=3,
                allow_external=True,
                client=mock_client,
            )
            self.assertEqual(out['status'], 'PASS')
            self.assertEqual(len(out['attempts']), 2)
            self.assertIn('blurry zone labels', call_prompts[1])

    def test_17_cross_provider_vision_blocks_same_provider(self):
        self.assertEqual(select_independent_critic_provider('openai'), 'google')
        self.assertEqual(select_independent_critic_provider('google'), 'openai')
        with tempfile.TemporaryDirectory() as td:
            png = Path(td) / 'slide.png'
            png.write_bytes(_make_png(pattern='blocks'))
            critic = CrossProviderVisionCritic()
            with self.assertRaises(RoleIsolationError):
                critic.critique_slide(
                    image_path=png,
                    expected_claims={'title': 'DR'},
                    generator_provider='openai',
                    critic_provider='openai',
                    allow_external=True,
                )
            with self.assertRaises(RoleIsolationError):
                critic.critique_slide(
                    image_path=png,
                    expected_claims={'title': 'DR'},
                    generator_provider='google',
                    critic_provider='google',
                    allow_external=True,
                )

    def test_18_cross_provider_vision_accepts_independent_mock_responses(self):
        with tempfile.TemporaryDirectory() as td:
            png = Path(td) / 'slide.png'
            png.write_bytes(_make_png(pattern='blocks'))
            ledger = ImmutableAuditLedger()
            critic = CrossProviderVisionCritic(ledger=ledger)

            payload_json = json.dumps({
                'decision': 'ACCEPT',
                'summary': 'Clear Korean typography and source alignment.',
                'defects': [],
                'source_alignment': {'score': 0.96, 'notes': 'All metrics match'},
                'visual_hierarchy': {'score': 0.94, 'notes': 'Strong focal flow'},
            })
            gemini_client = types.SimpleNamespace(
                models=types.SimpleNamespace(
                    list=lambda: [types.SimpleNamespace(name='models/gemini-2.5-flash')],
                    generate_content=lambda **kw: types.SimpleNamespace(
                        text=payload_json,
                        response_id='gem_vis_01',
                        model_version='gemini-2.5-flash',
                    ),
                )
            )
            res = critic.critique_slide(
                image_path=png,
                expected_claims={'title': '공공 클라우드 DR 전환'},
                generator_provider='openai',
                allow_external=True,
                client=gemini_client,
            )
            self.assertEqual(res['critic_provider'], 'google')
            self.assertEqual(res['decision'], 'ACCEPT')
            self.assertEqual(res['request_id'], 'gem_vis_01')
            self.assertEqual(ledger.entries[-1]['actor_role'], 'VisionCritic')

    def test_19_sbom_generator_includes_vendored_d3_three_lucian_pretendard(self):
        skill_root = Path(__file__).resolve().parent.parent
        sbom = generate_sbom(skill_root)
        self.assertEqual(sbom['bomFormat'], 'CycloneDX')
        self.assertEqual(sbom['specVersion'], '1.5')
        names = {(c['name'], c['version']) for c in sbom['components']}
        self.assertIn(('d3', '7.9.2'), names)
        self.assertIn(('three', '0.187.0'), names)
        self.assertTrue(any(c['name'] == 'Pretendard' for c in sbom['components']))
        self.assertTrue(any(c['name'] == 'lucian-uxui' for c in sbom['components']))

    def test_20_input_fuzz_security_suite_blocks_all_7_attacks(self):
        fuzz = run_input_fuzz_suite()
        self.assertEqual(fuzz['status'], 'PASS', f"Unblocked fuzz cases: {fuzz.get('unblocked_cases')}")
        self.assertEqual(fuzz['total_cases'], 7)
        self.assertEqual(fuzz['blocked_count'], 7)

    def test_21_outbound_egress_allowlist_policy(self):
        self.assertEqual(check_egress_allowed('https://api.openai.com/v1/images/generations'), 'api.openai.com')
        self.assertEqual(
            check_egress_allowed('https://generativelanguage.googleapis.com/v1beta/models'),
            'generativelanguage.googleapis.com',
        )
        for bad_url in (
            'http://api.openai.com/v1/models',
            'https://evil.example.com/exfil',
            'https://127.0.0.1/admin',
            'https://localhost:8080/hook',
            'https://user:pass@api.openai.com/v1',
        ):
            with self.assertRaises(EgressPolicyError):
                check_egress_allowed(bad_url)
        with self.assertRaises(EgressPolicyError):
            check_egress_allowed('https://api.openai.com/v1/models', offline_mode=True)

    def test_22_immutable_audit_ledger_hash_chain_and_tamper_detection(self):
        with tempfile.TemporaryDirectory() as td:
            ledger_file = Path(td) / 'ledger.json'
            ledger = ImmutableAuditLedger()
            ledger.append(actor_role='Analyst', actor_id='a1', event_type='INIT', stage='SOURCE_VERIFIED', payload={'ok': True})
            ledger.append(actor_role='Builder', actor_id='b1', event_type='BUILD', stage='SCENE_COMPILED', payload={'slides': 5})
            saved = ledger.save(ledger_file)
            self.assertEqual(saved['entry_count'], 2)

            reloaded = ImmutableAuditLedger.load(ledger_file)
            self.assertTrue(reloaded.verify_chain()['verified'])

            # Tamper payload on disk and ensure load rejects it
            tampered = json.loads(ledger_file.read_text(encoding='utf-8'))
            tampered['entries'][0]['payload']['ok'] = False
            ledger_file.write_text(json.dumps(tampered), encoding='utf-8')
            with self.assertRaises(LedgerTamperError):
                ImmutableAuditLedger.load(ledger_file)

    def test_23_sanitize_secrets_redacts_keys_and_tokens(self):
        with patch.dict(os.environ, {'OPENAI_API_KEY': 'sk-testsecretvalue1234567890'}):
            scrubbed = sanitize_secrets({
                'OPENAI_API_KEY': 'sk-testsecretvalue1234567890',
                'msg': 'Auth failed with Bearer abcdef1234567890 and AIzaSyDummySecretKey1234567890',
                'nested': ['sk-testsecretvalue1234567890'],
            })
            dumped = json.dumps(scrubbed)
            self.assertNotIn('sk-testsecretvalue1234567890', dumped)
            self.assertNotIn('AIzaSyDummySecretKey1234567890', dumped)
            self.assertNotIn('abcdef1234567890', dumped)
            self.assertEqual(scrubbed['OPENAI_API_KEY'], '[REDACTED]')

    def test_24_parallel_pool_invalid_workers_rejected(self):
        with self.assertRaises(OrchestratorError):
            ParallelAssetPool(max_workers=0)
        with self.assertRaises(OrchestratorError):
            ParallelAssetPool(max_workers=32)

    def test_25_cli_sbom_fuzz_egress_ledger_commands(self):
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            sbom_out = td_path / 'sbom.json'
            fuzz_out = td_path / 'fuzz.json'
            led_out = td_path / 'ledger.json'

            self.assertEqual(cli_main(['sbom', '--out', str(sbom_out)]), 0)
            self.assertEqual(cli_main(['fuzz', '--out', str(fuzz_out)]), 0)
            self.assertEqual(cli_main(['egress-check', '--url', 'https://api.openai.com/v1/models']), 0)
            self.assertEqual(cli_main(['egress-check', '--url', 'https://evil.invalid/leak']), 2)

            led = ImmutableAuditLedger()
            led.append(actor_role='ReleaseAuditor', actor_id='ra1', event_type='CHECK', stage='RELEASE_APPROVED', payload={'pass': True})
            led.save(led_out)
            self.assertEqual(cli_main(['verify-ledger', '--ledger', str(led_out)]), 0)

    def test_29_e2e_golden_workspace_and_cost_guard(self):
        from apex79_live_e2e import _create_golden_workspace, run_live_e2e

        with tempfile.TemporaryDirectory() as td:
            ws = Path(td) / 'ws'
            srcs = _create_golden_workspace(ws)
            self.assertTrue(srcs['rfp'].is_file())
            self.assertTrue(srcs['xlsx'].is_file())
            self.assertTrue(srcs['hwpx'].is_file())
            with self.assertRaises(ValueError):
                run_live_e2e(Path(td) / 'out', max_images=3)

    def test_30_e2e_secret_leak_scanner_catches_leaks(self):
        from apex79_live_e2e import _scan_dir_for_secrets

        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            clean_json = d / 'clean.json'
            clean_json.write_text('{"status":"PASS","key":"[REDACTED]"}', encoding='utf-8')
            self.assertEqual(_scan_dir_for_secrets(d), [])

            leaky_json = d / 'leak.json'
            leaky_json.write_text('{"token":"sk-abcdefghijklmnopqrstuvwx123456"}', encoding='utf-8')
            leaks = _scan_dir_for_secrets(d)
            self.assertEqual(len(leaks), 1)
            self.assertIn('leak.json', leaks[0])

    def test_31_host_native_image_receipt_adapter_valid_and_negative_cases(self):
        import hashlib

        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            img1 = d / 'hero1.png'
            img2 = d / 'hero2.png'
            b1 = _make_png(pattern='stripes', size=(640, 512))
            b2 = _make_png(pattern='diagonal', size=(640, 512))
            img1.write_bytes(b1)
            img2.write_bytes(b2)
            sha1 = hashlib.sha256(b1).hexdigest()
            sha2 = hashlib.sha256(b2).hexdigest()

            manifest = {
                'schema': 'apex-host-receipts-v1',
                'provider': 'google-antigravity-host',
                'receipts': [
                    {
                        'schema': 'apex-host-art-v1',
                        'asset_id': 'h1',
                        'provider': 'google-antigravity-host',
                        'tool': 'antigravity-image-generator',
                        'requested_model': 'host-native',
                        'confirmed_model': 'antigravity-host-image-generator',
                        'model_confirmation_basis': 'host receipt',
                        'generation_id': 'host-1',
                        'image': 'hero1.png',
                        'image_sha256': sha1,
                        'width': 640,
                        'height': 512,
                    },
                    {
                        'schema': 'apex-host-art-v1',
                        'asset_id': 'h2',
                        'provider': 'google-antigravity-host',
                        'tool': 'antigravity-image-generator',
                        'requested_model': 'host-native',
                        'confirmed_model': 'antigravity-host-image-generator',
                        'model_confirmation_basis': 'host receipt',
                        'generation_id': 'host-2',
                        'image': 'hero2.png',
                        'image_sha256': sha2,
                        'width': 640,
                        'height': 512,
                    },
                ],
            }
            mpath = d / 'receipts.json'
            mpath.write_text(json.dumps(manifest), encoding='utf-8')
            ledger = ImmutableAuditLedger()
            adapter = HostNativeImageReceiptAdapter(ledger=ledger)
            verified = adapter.load_and_verify(mpath)
            self.assertEqual(len(verified), 2)
            self.assertEqual(verified[0]['image_sha256'], sha1)
            self.assertEqual(ledger.entries[-1]['actor_role'], 'ArtDirector')

            # Reject tampered SHA-256
            bad_m = json.loads(json.dumps(manifest))
            bad_m['receipts'][0]['image_sha256'] = '0' * 64
            (d / 'bad_sha.json').write_text(json.dumps(bad_m), encoding='utf-8')
            with self.assertRaises(OrchestratorError):
                HostNativeImageReceiptAdapter().load_and_verify(d / 'bad_sha.json')

            # Reject low-resolution <512px image
            small_b = _make_png(pattern='blocks', size=(400, 400))
            (d / 'small.png').write_bytes(small_b)
            small_m = {
                'schema': 'apex-host-receipts-v1',
                'provider': 'google-antigravity-host',
                'receipts': [{
                    **manifest['receipts'][0],
                    'image': 'small.png',
                    'image_sha256': hashlib.sha256(small_b).hexdigest(),
                    'width': 400,
                    'height': 400,
                }],
            }
            (d / 'small.json').write_text(json.dumps(small_m), encoding='utf-8')
            with self.assertRaises(OrchestratorError):
                HostNativeImageReceiptAdapter().load_and_verify(d / 'small.json')

            # Reject synthetic/fixture marker
            syn_m = json.loads(json.dumps(manifest))
            syn_m['receipts'][0]['fixture_only'] = True
            (d / 'syn.json').write_text(json.dumps(syn_m), encoding='utf-8')
            with self.assertRaises(OrchestratorError):
                HostNativeImageReceiptAdapter().load_and_verify(d / 'syn.json')

            # Reject perceptual duplicate
            dup_m = {
                'schema': 'apex-host-receipts-v1',
                'provider': 'google-antigravity-host',
                'receipts': [
                    manifest['receipts'][0],
                    {**manifest['receipts'][0], 'asset_id': 'h1_dup', 'generation_id': 'host-dup'},
                ],
            }
            (d / 'dup.json').write_text(json.dumps(dup_m), encoding='utf-8')
            with self.assertRaises(OrchestratorError):
                HostNativeImageReceiptAdapter().load_and_verify(d / 'dup.json')

    def test_32_codex_cli_vision_critic_strips_keys_enforces_cross_provider_and_fails_closed(self):
        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            p1 = d / 's1.png'
            p2 = d / 's2.png'
            p1.write_bytes(_make_png(pattern='stripes'))
            p2.write_bytes(_make_png(pattern='blocks'))

            ledger = ImmutableAuditLedger()
            critic = CodexCliVisionCritic(ledger=ledger)

            # Same-provider family ('openai' or 'openai-codex-cli') must be blocked
            with self.assertRaises(RoleIsolationError):
                critic.critique_slides(
                    slide_inputs=[{'slide': 1, 'image_path': p1, 'expected_claims': {'title': 'T'}}],
                    image_provider='openai',
                    out_dir=d / 'blocked_same',
                )

            captured = {}

            def _mock_runner(cmd, **kwargs):
                captured['cmd'] = cmd
                captured['env'] = kwargs['env']
                out_idx = cmd.index('-o') + 1
                schema_idx = cmd.index('--output-schema') + 1
                schema = json.loads(Path(cmd[schema_idx]).read_text(encoding='utf-8'))
                self.assertFalse(schema['additionalProperties'])
                self.assertEqual(set(schema['required']), set(schema['properties'].keys()))
                Path(cmd[out_idx]).write_text(
                    json.dumps({
                        'decision': 'APPROVE',
                        'summary': 'All slides clear and aligned.',
                        'provider_model': 'gpt-5-codex',
                        'slides': [
                            {'slide': 1, 'decision': 'APPROVE', 'source_alignment_score': 0.98, 'visual_hierarchy_score': 0.95, 'notes': 'Clean', 'defects': []},
                            {'slide': 2, 'decision': 'APPROVE', 'source_alignment_score': 0.97, 'visual_hierarchy_score': 0.94, 'notes': 'Clean', 'defects': []},
                        ],
                    }),
                    encoding='utf-8',
                )
                return types.SimpleNamespace(
                    returncode=0,
                    stdout='{"type":"thread.started","thread_id":"th_codex_123"}\n',
                    stderr='',
                )

            with patch.dict(os.environ, {'OPENAI_API_KEY': 'sk-must-be-stripped', 'GEMINI_API_KEY': 'AIzaMustStrip1234567890'}):
                res = critic.critique_slides(
                    slide_inputs=[
                        {'slide': 1, 'image_path': p1, 'expected_claims': {'title': 'S1'}},
                        {'slide': 2, 'image_path': p2, 'expected_claims': {'title': 'S2'}},
                    ],
                    image_provider='google-antigravity-host',
                    out_dir=d / 'codex_ok',
                    runner=_mock_runner,
                )
            self.assertNotIn('OPENAI_API_KEY', captured['env'])
            self.assertNotIn('GEMINI_API_KEY', captured['env'])
            self.assertEqual(res['decision'], 'APPROVE')
            self.assertEqual(res['request_id'], 'th_codex_123')
            self.assertEqual(res['vision_provider'], 'openai-codex-cli')
            self.assertEqual(ledger.entries[-1]['actor_role'], 'VisionCritic')

            # Reject when decision != APPROVE
            def _reject_runner(cmd, **kwargs):
                out_idx = cmd.index('-o') + 1
                Path(cmd[out_idx]).write_text(
                    json.dumps({
                        'decision': 'REJECT',
                        'summary': 'Overlap detected',
                        'provider_model': 'gpt-5-codex',
                        'slides': [
                            {
                                'slide': 1,
                                'decision': 'REJECT',
                                'source_alignment_score': 0.6,
                                'visual_hierarchy_score': 0.5,
                                'notes': 'Overlap',
                                'defects': [{'category': 'OVERLAP', 'severity': 'BLOCKER', 'description': 'Title overlaps box'}],
                            },
                        ],
                    }),
                    encoding='utf-8',
                )
                return types.SimpleNamespace(returncode=0, stdout='', stderr='')

            with self.assertRaises(OrchestratorError):
                critic.critique_slides(
                    slide_inputs=[{'slide': 1, 'image_path': p1, 'expected_claims': {'title': 'S1'}}],
                    image_provider='google-antigravity-host',
                    out_dir=d / 'codex_reject',
                    runner=_reject_runner,
                )

    def test_26_cross_provider_vision_openai_critiquing_gemini_image(self):
        with tempfile.TemporaryDirectory() as td:
            png = Path(td) / 'slide_gem.png'
            png.write_bytes(_make_png(pattern='diagonal'))
            critic = CrossProviderVisionCritic()
            payload_json = json.dumps({
                'decision': 'ACCEPT',
                'summary': 'Gemini image critiqued independently by OpenAI Vision.',
                'defects': [],
                'source_alignment': {'score': 0.95, 'notes': 'Aligned'},
                'visual_hierarchy': {'score': 0.92, 'notes': 'Clear hierarchy'},
            })
            openai_client = types.SimpleNamespace(
                models=types.SimpleNamespace(list=lambda: [types.SimpleNamespace(id='gpt-4.1-mini')]),
                chat=types.SimpleNamespace(
                    completions=types.SimpleNamespace(
                        create=lambda **kw: types.SimpleNamespace(
                            id='openai_vis_99',
                            model='gpt-4.1-mini',
                            choices=[types.SimpleNamespace(message=types.SimpleNamespace(content=payload_json))],
                        )
                    )
                ),
            )
            res = critic.critique_slide(
                image_path=png,
                expected_claims={'title': '클라우드 DR 목표복구시간 15분'},
                generator_provider='google',
                allow_external=True,
                client=openai_client,
            )
            self.assertEqual(res['critic_provider'], 'openai')
            self.assertEqual(res['provider_model'], 'gpt-4.1-mini')
            self.assertEqual(res['request_id'], 'openai_vis_99')

    def test_27_semantic_regen_exhausted_blocks_cleanly(self):
        png = _make_png(pattern='stripes')
        mock_client = types.SimpleNamespace(
            images=types.SimpleNamespace(
                generate=lambda **kw: types.SimpleNamespace(
                    id='req_fail',
                    model='gpt-image-1',
                    data=[types.SimpleNamespace(b64_json=base64.b64encode(png).decode())],
                )
            )
        )
        always_reject = lambda p, r: {
            'decision': 'REJECT',
            'defects': [{'category': 'SOURCE', 'description': 'wrong metric', 'severity': 'BLOCKER', 'bbox': [0.0, 0.0, 0.5, 0.5]}],
        }
        with tempfile.TemporaryDirectory() as td:
            adapter = MultiProviderImageAdapter()
            out = adapter.regenerate_on_semantic_defect(
                {'job_id': 'regen_fail', 'provider': 'openai', 'requested_model': 'gpt-image-1', 'prompt': 'DR'},
                td,
                always_reject,
                max_attempts=2,
                allow_external=True,
                client=mock_client,
            )
            self.assertEqual(out['status'], 'BLOCKED_MAX_REGEN_ATTEMPTS')
            self.assertEqual(len(out['attempts']), 2)

    def test_28_ledger_detects_seq_gap_and_prev_hash_tamper(self):
        ledger = ImmutableAuditLedger()
        ledger.append(actor_role='Analyst', actor_id='a1', event_type='E1', stage='SOURCE_VERIFIED', payload={'k': 1})
        ledger.append(actor_role='Builder', actor_id='b1', event_type='E2', stage='SCENE_COMPILED', payload={'k': 2})
        entries = ledger.entries
        entries[1]['prev_hash'] = 'f' * 64
        with self.assertRaises(LedgerTamperError):
            ImmutableAuditLedger(entries=entries)


if __name__ == '__main__':
    unittest.main()
