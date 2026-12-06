"""Regression & verification tests for V7.0.0 12-category / 72-profile Design Matrix."""

import ast
import copy
import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from pptx import Presentation

import apex83_design_profiles as a83
import check_design_plan
import studio_theme

SCRIPTS_DIR = Path(__file__).resolve().parent
REFS_DIR = SCRIPTS_DIR.parent / "references"
CATALOG_PATH = REFS_DIR / "design-profiles-catalog.json"
ELITE_PATH = REFS_DIR / "elite-design-profiles.json"
PATTERNS_PATH = REFS_DIR / "visual-patterns.json"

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
        self.assertEqual(self.catalog["schema"], "apex-design-profiles-v70")
        self.assertEqual(self.catalog["version"], "7.0.0")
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
        self.assertEqual(self.elite["schema"], "apex-design-profiles-v70")
        self.assertEqual(self.elite["version"], "7.0.0")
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
            self.assertGreaterEqual(chk["ratios"]["on_accent_on_accent"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["on_highlight_on_highlight"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["accent_on_bg"], 4.5, p["id"])
            self.assertGreaterEqual(chk["ratios"]["accent_on_surface"], 4.5, p["id"])
            self.assertTrue(chk["passes_cvd"], f"{p['id']} failed CVD: {chk['cvd']['failures']}")
            self.assertGreaterEqual(chk["cvd"]["min_delta_e"], a83.CVD_MIN_DELTA_E, p["id"])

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
        self.assertIn("`#F6EFE6`", md)
        self.assertIn("Visual DNA", md)
        self.assertIn("corner_laser", md)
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
            SCRIPTS_DIR / "studio_theme.py",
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

    def test_19_safe_text_color_all_profiles_and_preferred(self):
        for bg in ("#FFFFFF", "#0B1220", "#38BDF8", "#F59E0B", "#6366F1", "#D94600", "#0284C7"):
            fg = a83.safe_text_color(bg)
            self.assertTrue(a83.is_valid_hex(fg))
            self.assertGreaterEqual(a83.contrast_ratio(fg, bg), 4.5, bg)
        # Preferred foreground preserved when compliant, replaced when non-compliant
        self.assertEqual(a83.safe_text_color("#FFFFFF", preferred_fg="#101D35"), "#101D35")
        fallback = a83.safe_text_color("#FFFFFF", preferred_fg="#CCCCCC")
        self.assertGreaterEqual(a83.contrast_ratio(fallback, "#FFFFFF"), 4.5)

    def test_20_check_profile_contrast_enforces_all_six_pairs(self):
        base = copy.deepcopy(a83.get_profile("D01", self.catalog))
        self.assertTrue(a83.check_profile_contrast(base)["passes_aa"])

        no_on_acc = copy.deepcopy(base)
        del no_on_acc["palette"]["on_accent"]
        self.assertFalse(a83.check_profile_contrast(no_on_acc)["passes_aa"])

        bad_on_hi = copy.deepcopy(base)
        bad_on_hi["palette"]["on_highlight"] = bad_on_hi["palette"]["highlight"]
        res_hi = a83.check_profile_contrast(bad_on_hi)
        self.assertFalse(res_hi["passes_aa"])
        self.assertTrue(any("on_highlight_on_highlight" in f for f in res_hi["failures"]))

        bad_muted = copy.deepcopy(base)
        bad_muted["palette"]["muted"] = "#D0D5DD"
        res_muted = a83.check_profile_contrast(bad_muted)
        self.assertFalse(res_muted["passes_aa"])
        self.assertTrue(any("muted_on_bg" in f for f in res_muted["failures"]))

    def test_21_recommended_patterns_valid_and_full_coverage(self):
        patterns_data = json.loads(PATTERNS_PATH.read_text(encoding="utf-8"))
        valid_ids = {p["id"] for p in patterns_data["patterns"]}
        self.assertEqual(len(valid_ids), 60)

        covered = set()
        for p, ep in zip(self.catalog["profiles"], self.elite["profiles"]):
            self.assertEqual(p["id"], ep["id"])
            pats = p["recommended_patterns"]
            self.assertEqual(pats, ep["recommended_patterns"])
            self.assertGreaterEqual(len(pats), 3, p["id"])
            self.assertLessEqual(len(pats), 6, p["id"])
            self.assertEqual(len(set(pats)), len(pats), p["id"])
            self.assertTrue(set(pats) <= valid_ids, p["id"])
            covered.update(pats)
        self.assertEqual(covered, valid_ids)

    def test_22_resolve_profile_render_spec_contract(self):
        required_keys = {
            "profile_id",
            "name",
            "theme",
            "palette",
            "typography",
            "visual_grammar",
            "visual_dna",
            "recommended_patterns",
            "chart_series_colors",
        }
        for p in self.catalog["profiles"]:
            spec = a83.resolve_profile_render_spec(p["id"], catalog=self.catalog)
            self.assertTrue(required_keys <= set(spec.keys()), p["id"])
            self.assertEqual(spec["profile_id"], p["id"])
            self.assertIn("on_accent", spec["palette"])
            self.assertIn("on_highlight", spec["palette"])
            for dk in a83.REQUIRED_VISUAL_DNA_KEYS:
                self.assertIn(dk, spec["visual_dna"], f"{p['id']} missing visual_dna.{dk}")
            for tk in a83.REQUIRED_TYPOGRAPHY_KEYS:
                self.assertTrue(spec["typography"].get(tk), f"{p['id']} missing typography.{tk}")
            self.assertIn("pretendard", spec["typography"]["heading_font"].lower(), p["id"])
            self.assertGreaterEqual(len(spec["chart_series_colors"]), 4, p["id"])
            for col in spec["chart_series_colors"]:
                self.assertTrue(a83.is_valid_hex(col))

    def test_23_build_profile_showcase_html_offline_and_filterable(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_html = Path(tmp) / "showcase.html"
            res = a83.build_profile_showcase_html(out_html, catalog=self.catalog)
            self.assertEqual(res["profile_count"], 72)
            self.assertEqual(res["category_count"], 12)
            self.assertTrue(res["all_aa_passed"])
            raw = out_html.read_bytes()
            self.assertFalse(raw.startswith(b"\xef\xbb\xbf"))
            self.assertNotIn(b"\r\n", raw)
            text = raw.decode("utf-8")
            self.assertNotIn("http://", text)
            self.assertNotIn("https://", text)
            for cid in [f"CAT-{i:02d}" for i in range(1, 13)]:
                self.assertIn(cid, text)
            for pid in ("D01", "D24", "D47", "D72"):
                self.assertIn(pid, text)
            self.assertIn("data-theme=\"light\"", text)
            self.assertIn("data-theme=\"dark\"", text)

    def test_24_build_profile_showcase_pptx_editable_twelve_categories(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "showcase.pptx"
            res = a83.build_profile_showcase_pptx(out_pptx, catalog=self.catalog)
            self.assertEqual(res["slide_count"], 13)
            self.assertEqual(res["profile_count"], 72)
            self.assertEqual(res["category_count"], 12)
            self.assertTrue(out_pptx.exists())
            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 13)
            all_text = "\n".join(
                shape.text_frame.text
                for slide in prs.slides
                for shape in slide.shapes
                if shape.has_text_frame
            )
            for cid in [f"CAT-{i:02d}" for i in range(1, 13)]:
                self.assertIn(cid, all_text)
            for pid in [f"D{i:02d}" for i in range(1, 73)]:
                self.assertIn(pid, all_text)

    def test_25_cli_showcase_subcommand(self):
        with tempfile.TemporaryDirectory() as tmp:
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = a83.main(["showcase", "--out-dir", tmp, "--json"])
            self.assertEqual(rc, 0)
            payload = json.loads(buf.getvalue())
            self.assertEqual(payload["html"]["profile_count"], 72)
            self.assertEqual(payload["pptx"]["slide_count"], 13)
            self.assertTrue((Path(tmp) / "design-profiles-showcase.html").exists())
            self.assertTrue((Path(tmp) / "design-profiles-showcase.pptx").exists())

    def test_26_studio_theme_load_profile_palette_and_legacy_unchanged(self):
        pal_d29 = studio_theme.load_profile_palette("D29")
        self.assertEqual(set(pal_d29.keys()), set(studio_theme.ROLES))
        self.assertEqual(pal_d29["accent"], "533AFD")
        for p in self.catalog["profiles"]:
            loaded = studio_theme.load_profile_palette(p["id"], catalog_path=CATALOG_PATH)
            self.assertEqual(set(loaded.keys()), set(studio_theme.ROLES))
            self.assertEqual(loaded["bg"], p["palette"]["bg"].lstrip("#").upper())
        with self.assertRaises(KeyError):
            studio_theme.load_profile_palette("D99")

        with tempfile.TemporaryDirectory() as tmp:
            legacy_tokens = Path(tmp) / "tokens.json"
            legacy_tokens.write_text(
                json.dumps(
                    {
                        "color": {
                            "bg": "#FFFFFF",
                            "text": "#111827",
                            "text_muted": "#4B5563",
                            "grid": "#E5E7EB",
                            "accent": ["#2563EB", "#0F766E"],
                            "neutral_data": "#64748B",
                            "surface": "#F3F4F6",
                        }
                    }
                ),
                encoding="utf-8",
                newline="\n",
            )
            legacy_pal = studio_theme.load_palette(legacy_tokens)
            self.assertEqual(legacy_pal["accent"], "2563EB")
            self.assertEqual(legacy_pal["hot"], "B54429")

    def test_27_validate_catalog_catches_bad_patterns_and_missing_on_accent(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_cat = copy.deepcopy(self.catalog)
            bad_cat["profiles"][0]["recommended_patterns"] = ["P01", "P99"]
            del bad_cat["profiles"][1]["palette"]["on_accent"]
            bad_path = Path(tmp) / "bad-v70.json"
            bad_path.write_text(json.dumps(bad_cat), encoding="utf-8", newline="\n")
            res = a83.validate_catalog(catalog_path=bad_path)
            self.assertFalse(res["valid"])
            self.assertTrue(any("P99" in err for err in res["errors"]))
            self.assertTrue(any("on_accent" in err for err in res["errors"]))

    def test_28_diversity_metrics_enforced_and_catches_clones(self):
        res = a83.validate_catalog()
        self.assertTrue(res["valid"], res["errors"])
        dm = res["diversity_metrics"]
        self.assertGreaterEqual(dm["unique_bg_colors"], 55)
        self.assertGreaterEqual(dm["unique_accent_colors"], 55)
        self.assertGreaterEqual(dm["unique_chrome_styles"], 12)
        self.assertGreaterEqual(dm["unique_grid_systems"], 6)
        self.assertGreaterEqual(dm["unique_elevation_styles"], 8)
        self.assertGreaterEqual(dm["unique_font_pairings"], 8)
        self.assertEqual(dm["duplicate_bg_accent_chrome_count"], 0)

        with tempfile.TemporaryDirectory() as tmp:
            clone_cat = copy.deepcopy(self.catalog)
            for p in clone_cat["profiles"][10:40]:
                p["palette"]["bg"] = "#FFFFFF"
                p["palette"]["surface"] = "#F4F5F7"
                p["palette"]["ink"] = "#0F172A"
                p["palette"]["muted"] = "#475569"
                p["palette"]["accent"] = "#2563EB"
                p["palette"]["on_accent"] = "#FFFFFF"
                p["visual_grammar"]["elevation"] = "flat-hairline"
                p["visual_dna"]["chrome_style"] = "editorial_bar"
            bad_path = Path(tmp) / "clone-v70.json"
            bad_path.write_text(json.dumps(clone_cat), encoding="utf-8", newline="\n")
            bad_res = a83.validate_catalog(catalog_path=bad_path)
            self.assertFalse(bad_res["valid"])
            self.assertLess(bad_res["diversity_metrics"]["unique_bg_colors"], 55)
            self.assertTrue(any("Diversity threshold failed" in e for e in bad_res["errors"]))

    def test_29_accent_contrast_and_cvd_defects_rejected(self):
        # D22-style bright teal accent on white canvas fails accent_on_bg (< 4.5)
        bad_acc = copy.deepcopy(a83.get_profile("D01", self.catalog))
        bad_acc["palette"]["accent"] = "#5EEAD4"
        bad_acc["palette"]["on_accent"] = "#0B1220"
        res_acc = a83.check_profile_contrast(bad_acc)
        self.assertFalse(res_acc["passes_aa"])
        self.assertTrue(any("accent_on_bg" in f for f in res_acc["failures"]))

        # Red-Green CVD collision under Deuteranopia/Protanopia
        bad_cvd = copy.deepcopy(a83.get_profile("D01", self.catalog))
        bad_cvd["palette"]["accent"] = "#C81E1E"
        bad_cvd["palette"]["accent_secondary"] = "#15803D"
        bad_cvd["palette"]["highlight"] = "#B45309"
        res_cvd = a83.check_profile_contrast(bad_cvd)
        self.assertFalse(res_cvd["passes_cvd"])
        self.assertLess(res_cvd["cvd"]["min_delta_e"], a83.CVD_MIN_DELTA_E)

    def test_30_showcase_html_and_pptx_render_visual_dna(self):
        from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE

        with tempfile.TemporaryDirectory() as tmp:
            out_html = Path(tmp) / "dna-showcase.html"
            out_pptx = Path(tmp) / "dna-showcase.pptx"
            a83.build_profile_showcase_html(out_html, catalog=self.catalog)
            a83.build_profile_showcase_pptx(out_pptx, catalog=self.catalog)

            html_text = out_html.read_text(encoding="utf-8")
            self.assertIn("mini-slide", html_text)
            self.assertIn("corner_laser", html_text)
            self.assertIn("mondrian_signature", html_text)
            self.assertIn("CVD dE", html_text)

            prs = Presentation(str(out_pptx))
            shape_types = set()
            border_widths = set()
            for slide in list(prs.slides)[1:]:
                for shp in slide.shapes:
                    if shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                        shape_types.add(shp.auto_shape_type)
                    if shp.line.width:
                        border_widths.add(round(shp.line.width.pt, 2))
            self.assertIn(MSO_SHAPE.RECTANGLE, shape_types)
            self.assertIn(MSO_SHAPE.ROUNDED_RECTANGLE, shape_types)
            self.assertGreaterEqual(len(border_widths), 4)


if __name__ == "__main__":
    unittest.main(verbosity=2)
