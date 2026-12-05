"""Regression & verification tests for V6.1.0 12-category / 72-profile Design Matrix."""

import ast
import copy
import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

import apex83_design_profiles as a83
import check_design_plan
import studio_theme

SCRIPTS_DIR = Path(__file__).resolve().parent
REFS_DIR = SCRIPTS_DIR.parent / "references"
CATALOG_PATH = REFS_DIR / "design-profiles-catalog.json"
ELITE_PATH = REFS_DIR / "elite-design-profiles.json"

EXPECTED_D01_D10 = {
    "D01": ("Executive Editorial", "임원 판단·제안 핵심", "비대칭 8:4; 대형 제목; 여백", "light"),
    "D02": ("Precision Consulting", "정독·검토·근거", "정밀 12열; 균일 행; 얇은 구분선", "light"),
    "D03": ("Mission Critical", "서비스 연속성·위험", "딥 네이비; 고대비; 집중 강조", "dark"),
    "D04": ("Technical Blueprint", "시스템 경계·기술 관계", "레이어; 배선; 기능별 경계", "light"),
    "D05": ("Data Intelligence", "수치·비교·추세", "정확한 축; 직접 라벨; KPI", "light"),
    "D06": ("Isometric Infrastructure", "공간·인프라 구조", "편집형 면/입체; 연결 범례", "light"),
    "D07": ("Strategic Narrative", "사업 필요성·전환", "대형 판단; 단계별 공개", "light"),
    "D08": ("Bento Intelligence", "종합 전략·범주", "내용량에 따른 모듈; 위계 왜곡 금지", "light"),
    "D09": ("Program Management", "일정·위험·품질", "다중 트랙; 상태·책임 분리", "light"),
    "D10": ("Cinematic Keynote", "표지·간지·마무리", "시각 중심; 간결한 문구; 고대비", "dark"),
}


class TestApex83DesignProfiles(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.catalog = a83.load_catalog()
        cls.elite = json.loads(ELITE_PATH.read_text(encoding="utf-8"))

    def test_01_twelve_categories_and_partition(self):
        cats = a83.list_categories(self.catalog)
        self.assertEqual(len(cats), 12)
        self.assertEqual([c["id"] for c in cats], [f"CAT-{i:02d}" for i in range(1, 13)])
        partition = [pid for c in cats for pid in c["profile_ids"]]
        self.assertEqual(len(partition), 72)
        self.assertEqual(sorted(partition), [f"D{i:02d}" for i in range(1, 73)])
        for c in cats:
            self.assertTrue(c["name"])
            self.assertTrue(c["name_ko"])

    def test_02_seventy_two_unique_profiles_and_schema(self):
        profiles = a83.list_profiles(catalog=self.catalog)
        self.assertEqual(len(profiles), 72)
        self.assertEqual([p["id"] for p in profiles], [f"D{i:02d}" for i in range(1, 73)])
        self.assertEqual(self.catalog["schema"], "apex-design-profiles-v61")
        self.assertEqual(self.catalog["version"], "6.1.0")
        for p in profiles:
            for key in a83.REQUIRED_PROFILE_KEYS:
                self.assertIn(key, p, f"{p['id']} missing {key}")
            self.assertIn(p["theme"], ("light", "dark"))
            for pk in a83.PALETTE_KEYS:
                self.assertTrue(a83.is_valid_hex(p["palette"][pk]), f"{p['id']} bad {pk}")

    def test_03_d01_to_d10_exact_backward_compatibility(self):
        for pid, (name, intent, comp, theme) in EXPECTED_D01_D10.items():
            p_cat = a83.get_profile(pid, self.catalog)
            self.assertEqual((p_cat["name"], p_cat["intent"], p_cat["composition"], p_cat["theme"]), (name, intent, comp, theme))
            p_elite = next(x for x in self.elite["profiles"] if x["id"] == pid)
            self.assertEqual((p_elite["name"], p_elite["intent"], p_elite["composition"], p_elite["theme"]), (name, intent, comp, theme))

    def test_04_elite_json_top_level_backward_compatibility(self):
        for key in ("status", "palette", "canvas", "fonts", "profiles", "schema", "version", "categories"):
            self.assertIn(key, self.elite)
        self.assertEqual(self.elite["version"], "6.1.0")
        self.assertEqual(len(self.elite["categories"]), 12)
        self.assertEqual(len(self.elite["profiles"]), 72)
        self.assertIn("navy", self.elite["palette"])
        self.assertIn("pale_blue", self.elite["palette"])

    def test_05_check_design_plan_compatibility(self):
        rows = [
            {"slide_id": "S01", "pattern": "P01", "profile": "D01", "primary_layout": "8-01", "hero": "H1", "composition": "C1", "source_refs": "SRC-1", "candidate_count": "2", "render_path": "r1.png"},
            {"slide_id": "S02", "pattern": "P04", "profile": "D24", "primary_layout": "8-04", "hero": "H2", "composition": "C2", "source_refs": "SRC-2", "candidate_count": "2", "render_path": "r2.png"},
            {"slide_id": "S03", "pattern": "P52", "profile": "D72", "primary_layout": "8-12", "hero": "H3", "composition": "C3", "source_refs": "SRC-3", "candidate_count": "2", "render_path": "r3.png"},
        ]
        res = check_design_plan.check(rows)
        errors = [i for i in res["issues"] if i["severity"] == "error"]
        self.assertEqual(errors, [])

        bad_rows = [dict(rows[0], profile="D99")]
        bad_res = check_design_plan.check(bad_rows)
        self.assertTrue(any(i["code"] == "INVALID_PROFILE" for i in bad_res["issues"]))

    def test_06_build_gallery_compatibility(self):
        import build_gallery
        self.assertIn("navy", build_gallery.C)
        self.assertEqual(len(build_gallery.PROFILES["profiles"]), 72)
        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "gallery.pptx"
            build_gallery.build(out_pptx)
            self.assertTrue(out_pptx.exists())
            self.assertGreater(out_pptx.stat().st_size, 50_000)

    def test_07_wcag_math_precision(self):
        self.assertAlmostEqual(a83.contrast_ratio("#FFFFFF", "#000000"), 21.0, places=2)
        self.assertAlmostEqual(a83.contrast_ratio("#123456", "#123456"), 1.0, places=2)
        # #767676 on #FFFFFF is the canonical WCAG AA 4.54:1 boundary
        ratio_76 = a83.contrast_ratio("#767676", "#FFFFFF")
        self.assertGreaterEqual(ratio_76, 4.5)
        self.assertLess(ratio_76, 4.6)

    def test_08_all_72_profiles_pass_wcag_aa_contrast(self):
        for p in self.catalog["profiles"]:
            chk = a83.check_profile_contrast(p)
            self.assertTrue(chk["passes_aa"], f"{p['id']} failed AA: {chk['failures']}")
            self.assertGreaterEqual(chk["ratios"]["ink_on_bg"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["ink_on_surface"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["muted_on_bg"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["muted_on_surface"], 4.5, p["id"])

    def test_09_validate_catalog_passes_and_catches_bad_contrast(self):
        res = a83.validate_catalog()
        self.assertTrue(res["valid"], res["errors"])
        self.assertEqual(res["category_count"], 12)
        self.assertEqual(res["profile_count"], 72)
        self.assertEqual(res["contrast_failures"], [])

        with tempfile.TemporaryDirectory() as tmp:
            bad_cat = copy.deepcopy(self.catalog)
            bad_cat["profiles"][15]["palette"]["ink"] = "#CCCCCC"
            bad_cat["profiles"][15]["palette"]["bg"] = "#FFFFFF"
            bad_path = Path(tmp) / "bad-catalog.json"
            bad_path.write_text(json.dumps(bad_cat), encoding="utf-8", newline="\n")
            bad_res = a83.validate_catalog(catalog_path=bad_path)
            self.assertFalse(bad_res["valid"])
            self.assertTrue(any(f["profile_id"] == "D16" for f in bad_res["contrast_failures"]))

    def test_10_all_14_flint_chart_themes_covered(self):
        used_themes = {p["visual_grammar"]["chart_style"] for p in self.catalog["profiles"]}
        for flint in a83.FLINT_CHART_THEMES:
            self.assertIn(flint, used_themes, f"Missing Flint Chart theme: {flint}")

    def test_11_list_filtering_and_lookup(self):
        cat02 = a83.list_profiles(category="CAT-02", catalog=self.catalog)
        self.assertEqual(len(cat02), 6)
        dark = a83.list_profiles(theme="dark", catalog=self.catalog)
        self.assertGreaterEqual(len(dark), 15)
        self.assertTrue(all(p["theme"] == "dark" for p in dark))
        q = a83.list_profiles(query="kubernetes", catalog=self.catalog)
        self.assertTrue(any(p["id"] == "D17" for p in q))
        self.assertEqual(a83.get_profile("d23", self.catalog)["id"], "D23")
        self.assertEqual(a83.get_category("cat-04", self.catalog)["id"], "CAT-04")
        with self.assertRaises(KeyError):
            a83.get_profile("D99", self.catalog)

    def test_12_recommend_profiles_domain_accuracy(self):
        gov = a83.recommend_profiles("공공사업 전자정부 입찰", top_k=3, catalog=self.catalog)
        self.assertEqual(len(gov), 3)
        self.assertTrue(any(r["category_id"] == "CAT-02" for r in gov))

        ai = a83.recommend_profiles("GPU클러스터 AI인프라", top_k=3, catalog=self.catalog)
        self.assertTrue(any(r["id"] == "D24" for r in ai))

        fin = a83.recommend_profiles("핀테크 결제시스템", top_k=3, catalog=self.catalog)
        self.assertTrue(any(r["category_id"] == "CAT-05" for r in fin))

        bio = a83.recommend_profiles("임상시험 제약", top_k=3, catalog=self.catalog)
        self.assertTrue(any(r["category_id"] == "CAT-08" for r in bio))

    def test_13_pair_for_proposal_diversity_and_roles(self):
        paired = a83.pair_for_proposal(
            "공공 클라우드 생성형AI 구축",
            rfp_title="차세대 공공 AI 통합 플랫폼 구축 사업",
            catalog=self.catalog,
        )
        self.assertEqual(paired["schema"], "apex-proposal-design-pairing-v1")
        self.assertTrue(paired["contrast_verified"])
        pids = paired["profile_ids"]
        self.assertEqual(
            set(pids.keys()),
            {"cover_divider", "executive_strategy", "technical_architecture", "data_cost", "program_management"},
        )
        self.assertEqual(len(set(pids.values())), 5)
        self.assertTrue(
            set(paired["roles"]["cover_divider"]["recommended_slide_roles"]) & {"cover", "divider", "closing"}
        )
        self.assertTrue(
            set(paired["roles"]["technical_architecture"]["recommended_slide_roles"])
            & {"architecture", "infrastructure", "system_diagram", "security"}
        )
        self.assertGreaterEqual(len(paired["diversity_summary"]["chart_styles"]), 2)

    def test_14_export_design_md_content(self):
        md = a83.export_design_md("D23", catalog=self.catalog)
        self.assertIn("# DESIGN.md - D23 Claude Warm Intelligence", md)
        self.assertIn("WCAG AA >= 4.5:1", md)
        self.assertIn("`#F5F4ED`", md)
        self.assertIn("### Do", md)
        self.assertIn("### Don't", md)

    def test_15_export_studio_theme_loads_with_studio_theme(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_json = Path(tmp) / "d29-studio.json"
            rc = a83.main(["export-studio-theme", "D29", "--output", str(out_json)])
            self.assertEqual(rc, 0)
            loaded = studio_theme.load_palette(out_json)
            self.assertEqual(set(loaded.keys()), set(studio_theme.ROLES))
            self.assertEqual(loaded["accent"], "533AFD")

    def test_16_cli_subcommands_end_to_end(self):
        for argv in (
            ["categories", "--json"],
            ["list", "--category", "CAT-03", "--json"],
            ["show", "D18", "--json"],
            ["recommend", "스마트팩토리", "--top-k", "3", "--json"],
            ["pair-for-proposal", "핀테크", "--json"],
            ["validate", "--json"],
        ):
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = a83.main(argv)
            self.assertEqual(rc, 0, f"CLI failed for {argv}")
            parsed = json.loads(buf.getvalue())
            self.assertTrue(parsed)

        err_buf = io.StringIO()
        with redirect_stderr(err_buf):
            rc_err = a83.main(["show", "D99"])
        self.assertEqual(rc_err, 1)
        self.assertIn("Unknown design profile ID", err_buf.getvalue())

    def test_17_utf8_no_bom_lf_endings_and_no_middle_dots(self):
        owned_files = [
            CATALOG_PATH,
            ELITE_PATH,
            SCRIPTS_DIR / "apex83_design_profiles.py",
            SCRIPTS_DIR / "test_apex83.py",
        ]
        for path in owned_files:
            raw = path.read_bytes()
            self.assertFalse(raw.startswith(b"\xef\xbb\xbf"), f"BOM found in {path.name}")
            self.assertNotIn(b"\r\n", raw, f"CRLF found in {path.name}")

        for p in self.catalog["profiles"]:
            for dot in a83.MIDDLE_DOT_CHARS:
                self.assertNotIn(dot, p["name_ko"], p["id"])
                self.assertNotIn(dot, p["category_name_ko"], p["id"])
                if p["id"] not in EXPECTED_D01_D10:
                    self.assertNotIn(dot, p["intent"], p["id"])
                    self.assertNotIn(dot, p["composition"], p["id"])
                for rule in p["visual_grammar"]["dos"] + p["visual_grammar"]["donts"]:
                    self.assertNotIn(dot, rule, p["id"])

    def test_18_zero_network_imports_in_apex83(self):
        src = (SCRIPTS_DIR / "apex83_design_profiles.py").read_text(encoding="utf-8")
        tree = ast.parse(src)
        forbidden = {"urllib", "requests", "httpx", "aiohttp", "socket", "http"}
        imported = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                imported.update(alias.name.split(".")[0] for alias in node.names)
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.add(node.module.split(".")[0])
        self.assertEqual(imported & forbidden, set())


if __name__ == "__main__":
    unittest.main(verbosity=2)
