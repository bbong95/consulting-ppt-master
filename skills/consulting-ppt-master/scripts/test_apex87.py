#!/usr/bin/env python3
"""Offline unit test suite for apex87_live_office_embed.py (APEX V7.0.0)."""

from __future__ import annotations

import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import openpyxl
from PIL import Image
import pptx

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex87_live_office_embed as a87  # noqa: E402


def _make_png_bytes(width: int = 320, height: int = 180, color: tuple[int, int, int] = (30, 64, 175)) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (width, height), color).save(buf, format="PNG")
    return buf.getvalue()


class TestM365FitShimAndSanitizer(unittest.TestCase):
    def test_shim_rejects_iframe_case_insensitive(self) -> None:
        with self.assertRaises(ValueError):
            a87.inject_m365_fit_shim('<div><iframe src="local.html"></iframe></div>')
        with self.assertRaises(ValueError):
            a87.inject_m365_fit_shim("<div><IFRAME>bad</IFRAME></div>")

    def test_shim_rejects_external_urls_strict_offline(self) -> None:
        bad_samples = [
            '<script src="https://cdn.example.com/lib.js"></script>',
            '<img src="http://example.com/a.png">',
            '<script>var s = new WebSocket("wss://socket.example.com");</script>',
            '<script src="//cdn.example.com/pkg.js"></script>',
            "<style>.x { background: url(//assets.example.com/bg.png); }</style>",
        ]
        for sample in bad_samples:
            with self.subTest(sample=sample):
                with self.assertRaises(ValueError):
                    a87.inject_m365_fit_shim(sample, strict_offline=True)

    def test_shim_allows_w3c_xmlns_and_js_comments(self) -> None:
        html = (
            "<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>"
            '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="40">'
            '<rect width="100" height="40" fill="#1D4ED8"/></svg>'
            "<script>// local offline comment only\nvar x = 1;</script>"
            "</body></html>"
        )
        out = a87.inject_m365_fit_shim(html, strict_offline=True)
        self.assertIn("m365-fit-stage", out)
        self.assertIn("ResizeObserver", out)

    def test_shim_non_strict_allows_url_but_still_rejects_iframe(self) -> None:
        out = a87.inject_m365_fit_shim('<a href="https://example.com">link</a>', strict_offline=False)
        self.assertIn("m365-fit-stage", out)
        with self.assertRaises(ValueError):
            a87.inject_m365_fit_shim('<iframe src="https://example.com"></iframe>', strict_offline=False)

    def test_shim_injects_stage_resize_observer_and_coord_remap_idempotent(self) -> None:
        once = a87.inject_m365_fit_shim("<div>Hello Office</div>", width=1280, height=720)
        self.assertIn('id="m365-fit-stage"', once)
        self.assertIn("ResizeObserver", once)
        self.assertIn("clientX", once)
        self.assertIn("clientY", once)
        self.assertIn("connect-src 'none'", once)

        twice = a87.inject_m365_fit_shim(once, width=1280, height=720)
        self.assertEqual(twice.count('id="m365-fit-stage"'), 1)
        self.assertEqual(twice.count('id="m365-fit-shim-script"'), 1)


class TestInteractivePptxBuilderAndValidator(unittest.TestCase):
    def test_build_interactive_pptx_multi_slide_fallback_png(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "deck.pptx"
            slides = [
                {"title": "첫 번째 위젯", "html": "<div>Slide One</div>", "notes": "발표자 노트 1"},
                {"title": "두 번째 위젯", "html": "<div>Slide Two</div>", "notes": "발표자 노트 2"},
            ]
            res = a87.build_interactive_pptx(slides, out_pptx, deck_title="임원 보고 덱")
            self.assertTrue(res["validated"])
            self.assertTrue(res["macro_free"])
            self.assertEqual(res["slide_count"], 2)
            self.assertEqual(res["webextension_count"], 2)
            self.assertEqual(res["catalog_id"], "fa000000210")

            val = a87.validate_interactive_pptx(out_pptx)
            self.assertTrue(val["ok"], val["errors"])
            self.assertTrue(val["reopen_ok"])
            self.assertEqual(val["alternate_content_count"], 2)
            self.assertEqual(val["catalog_ids"], ["fa000000210", "fa000000210"])

            prs = pptx.Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 2)
            self.assertEqual(prs.slides[0].notes_slide.notes_text_frame.text, "발표자 노트 1")

            with zipfile.ZipFile(out_pptx, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("ppt/webextensions/webextension1.xml", names)
                self.assertIn("ppt/webextensions/_rels/webextension1.xml.rels", names)
                self.assertIn("ppt/webextensions/webextension2.xml", names)
                self.assertFalse(any("vbaproject" in n.lower() for n in names))
                s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
                self.assertIn("mc:AlternateContent", s1_xml)
                self.assertIn('Requires="we pca"', s1_xml)
                self.assertIn("mc:Fallback", s1_xml)
                self.assertIn("<p:pic>", s1_xml)

    def test_build_interactive_pptx_with_custom_snapshot_png(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            snap_path = Path(tmp) / "snap.png"
            snap_bytes = _make_png_bytes(640, 360)
            snap_path.write_bytes(snap_bytes)
            out_pptx = Path(tmp) / "custom_snap.pptx"

            res = a87.build_interactive_pptx(
                [{"title": "커스텀 스냅샷", "html": "<div>Custom</div>", "snapshot_png": snap_path}],
                out_pptx,
            )
            self.assertTrue(res["validated"])
            with zipfile.ZipFile(out_pptx, "r") as zf:
                self.assertEqual(zf.read("ppt/media/image1.png"), snap_bytes)

    def test_build_interactive_pptx_rejects_unsafe_html(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):
                a87.build_interactive_pptx(
                    [{"html": '<iframe src="evil.html"></iframe>'}],
                    Path(tmp) / "bad.pptx",
                )

    def test_validate_interactive_pptx_catches_tampering(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "valid.pptx"
            a87.build_interactive_pptx([{"html": "<div>Clean</div>"}], out_pptx)

            # 1. Inject fake vbaProject.bin + broken rel + iframe inside webextension
            bad_pptx = Path(tmp) / "tampered.pptx"
            with zipfile.ZipFile(out_pptx, "r") as zin, zipfile.ZipFile(bad_pptx, "w") as zout:
                for name in zin.namelist():
                    data = zin.read(name)
                    if name == "ppt/webextensions/webextension1.xml":
                        text = data.decode("utf-8").replace("Clean", "&lt;iframe src='x'&gt;&lt;/iframe&gt;")
                        data = text.encode("utf-8")
                    elif name == "ppt/slides/_rels/slide1.xml.rels":
                        text = data.decode("utf-8").replace(
                            "</Relationships>",
                            '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/missing.png"/></Relationships>',
                        )
                        data = text.encode("utf-8")
                    zout.writestr(name, data)
                zout.writestr("ppt/vbaProject.bin", b"FAKEVBA")

            val = a87.validate_interactive_pptx(bad_pptx)
            self.assertFalse(val["ok"])
            self.assertFalse(val["macro_free"])
            joined = " | ".join(val["errors"])
            self.assertIn("VBA macro binary", joined)
            self.assertIn("Broken relationship", joined)
            self.assertIn("<iframe>", joined)


class TestInteractiveXlsxBuilderAndValidator(unittest.TestCase):
    def test_chunk_base64_for_excel_plus_bug_guard(self) -> None:
        # Force a '+' right at index 32000 so the 2nd chunk starts with '+' and has > 8000 remaining chars
        payload = ("A" * 32000) + "+" + ("B" * 15000)
        chunks = a87.chunk_base64_for_excel(payload)
        self.assertEqual("".join(chunks), payload)
        self.assertEqual(len(chunks[0]), 32000)
        self.assertTrue(chunks[1].startswith("+"))
        self.assertLessEqual(len(chunks[1]), 8000)
        for ch in chunks:
            self.assertLessEqual(len(ch), 32000)
            if ch.startswith("+"):
                self.assertLessEqual(len(ch), 8000)

    def test_build_interactive_xlsx_from_spec_preserves_formulas_and_chunks(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "model.xlsx"
            spec = {
                "sheets": [
                    {
                        "name": "BudgetModel",
                        "headers": ["항목", "수량", "단가", "금액"],
                        "rows": [
                            ["항목A", 10, 5000, "=B2*C2"],
                            ["합계", "", "", "=SUM(D2:D2)"],
                        ],
                    }
                ]
            }
            widget = a87.render_whatif_goalseek_widget("예산 시뮬레이터", {"volume": 100})
            res = a87.build_interactive_xlsx(spec, widget, out_xlsx)
            self.assertTrue(res["validated"])
            self.assertTrue(res["macro_free"])
            self.assertGreaterEqual(res["very_hidden_chunks"], 1)

            val = a87.validate_interactive_xlsx(out_xlsx)
            self.assertTrue(val["ok"], val["errors"])
            self.assertTrue(val["reopen_ok"])
            self.assertTrue(val["very_hidden_ok"])

            wb = openpyxl.load_workbook(out_xlsx)
            self.assertEqual(wb["BudgetModel"]["D2"].value, "=B2*C2")
            self.assertEqual(wb["BudgetModel"]["D3"].value, "=SUM(D2:D2)")
            self.assertEqual(wb["xlhtml_data"].sheet_state, "veryHidden")

            with zipfile.ZipFile(out_xlsx, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("xl/webextensions/webextension1.xml", names)
                self.assertIn("xl/drawings/drawing1.xml", names)
                dr_xml = zf.read("xl/drawings/drawing1.xml").decode("utf-8")
                self.assertIn("mc:AlternateContent", dr_xml)
                self.assertIn("mc:Fallback", dr_xml)

    def test_build_interactive_xlsx_from_existing_file_preserves_sheets(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base_xlsx = Path(tmp) / "existing.xlsx"
            wb0 = openpyxl.Workbook()
            ws0 = wb0.active
            ws0.title = "MainKPI"
            ws0["A1"] = "Revenue"
            ws0["B1"] = 1200
            ws0["C1"] = "=B1*2"
            ws1 = wb0.create_sheet("Assumptions")
            ws1["A1"] = 0.15
            wb0.save(base_xlsx)

            out_xlsx = Path(tmp) / "embedded.xlsx"
            res = a87.build_interactive_xlsx(base_xlsx, "<div>Excel Widget</div>", out_xlsx)
            self.assertTrue(res["validated"])
            wb_check = openpyxl.load_workbook(out_xlsx)
            self.assertIn("MainKPI", wb_check.sheetnames)
            self.assertIn("Assumptions", wb_check.sheetnames)
            self.assertEqual(wb_check["MainKPI"]["C1"].value, "=B1*2")
            self.assertEqual(wb_check["Assumptions"]["A1"].value, 0.15)

    def test_build_interactive_xlsx_without_very_hidden_chunks(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "no_chunks.xlsx"
            res = a87.build_interactive_xlsx(
                {"rows": [["KPI", 100]]},
                "<div>Lightweight Widget</div>",
                out_xlsx,
                embed_very_hidden_chunks=False,
            )
            self.assertEqual(res["very_hidden_chunks"], 0)
            wb = openpyxl.load_workbook(out_xlsx)
            self.assertNotIn("xlhtml_data", wb.sheetnames)
            val = a87.validate_interactive_xlsx(out_xlsx)
            self.assertTrue(val["ok"], val["errors"])

    def test_validate_interactive_xlsx_catches_oversized_plus_chunk(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = Path(tmp) / "good.xlsx"
            a87.build_interactive_xlsx({"rows": [["A", 1]]}, "<div>OK</div>", out_xlsx)

            bad_xlsx = Path(tmp) / "bad_plus.xlsx"
            wb = openpyxl.load_workbook(out_xlsx)
            wb["xlhtml_data"]["A2"] = "+" + ("A" * 8500)
            # Save via openpyxl preserves xlhtml_data change; keep original webextension zip parts for isolated test
            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            with zipfile.ZipFile(out_xlsx, "r") as zorig, zipfile.ZipFile(buf, "r") as znew, zipfile.ZipFile(bad_xlsx, "w") as zout:
                orig_map = {n: zorig.read(n) for n in zorig.namelist()}
                for n in znew.namelist():
                    if n.startswith("xl/worksheets/sheet"):
                        orig_map[n] = znew.read(n)
                for n, data in orig_map.items():
                    zout.writestr(n, data)

            val = a87.validate_interactive_xlsx(bad_xlsx)
            self.assertFalse(val["ok"])
            self.assertTrue(any("starts with '+'" in e for e in val["errors"]))


class TestInteractiveWidgetsAndStandaloneDeck(unittest.TestCase):
    def test_render_paper_stack_3d_slide_and_wcag_aa(self) -> None:
        bright_profile = {
            "palette": {
                "bg": "#FFFFFF",
                "surface": "#F8FAFC",
                "ink": "#0F172A",
                "muted": "#475569",
                "line": "#CBD5E1",
                "accent": "#38BDF8",
                "accent_secondary": "#0F766E",
                "highlight": "#FACC15",
                "on_accent": "#FFFFFF",  # Intentionally low contrast on #38BDF8 -> must auto-fix to dark!
                "on_highlight": "#FFFFFF",  # Intentionally low contrast on #FACC15 -> must auto-fix to dark!
            }
        }
        html = a87.render_paper_stack_3d_slide(
            title="분기별 사업 성과 3D 스택",
            subtitle="시나리오 전환 및 목표 임계값 비교",
            series_by_scenario={
                "기준안": [{"label": "Q1", "value": 80}, {"label": "Q2", "value": 120}],
                "적극안": [{"label": "Q1", "value": 100}, {"label": "Q2", "value": 160}],
            },
            target_value=140,
            unit="억원",
            profile_spec=bright_profile,
        )
        self.assertIn("perspective: 1100px", html)
        self.assertIn('min="-40" max="40"', html)
        self.assertIn("pointerdown", html)
        self.assertIn("targetInput", html)
        self.assertNotIn("<iframe", html.lower())
        self.assertEqual(a87._scan_offline_html_violations(html, strict_offline=True), [])
        # Check auto-fixed WCAG AA dark foreground on bright yellow highlight
        self.assertIn("--on-highlight: #0B1220;", html)
        for md in a87.MIDDLE_DOT_CHARS:
            self.assertNotIn(md, html)

    def test_render_whatif_goalseek_widget_and_xl_bridge(self) -> None:
        html = a87.render_whatif_goalseek_widget(
            title="목표 달성 What-If 시뮬레이터",
            base_metrics={
                "drivers": [
                    {"id": "vol", "label": "계약 건수", "value": 800, "min": 100, "max": 2000, "step": 50, "weight": 20000, "unit": "건"},
                ]
            },
            target_label="목표 달성액",
            target_value=25000000,
        )
        self.assertIn("goalSeekBtn", html)
        self.assertIn("goal-achieved", html)
        self.assertIn("#042F2E", html)
        self.assertIn("scenarioLogTable", html)
        self.assertIn("window.xl", html)
        self.assertNotIn("<iframe", html.lower())
        self.assertEqual(a87._scan_offline_html_violations(html, strict_offline=True), [])
        for md in a87.MIDDLE_DOT_CHARS:
            self.assertNotIn(md, html)

    def test_compile_standalone_deck_html_shadow_dom_and_keys(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            s1 = a87.render_paper_stack_3d_slide(
                "슬라이드 1",
                "요약",
                {"기준안": [{"label": "M1", "value": 50}]},
                target_value=40,
            )
            s2 = a87.render_whatif_goalseek_widget("슬라이드 2", {"volume": 120})
            out_html = Path(tmp) / "deck.html"
            res = a87.compile_standalone_deck_html(
                [{"html": s1}, {"html": s2}],
                out_html,
                deck_title="단독 실행 덱",
            )
            self.assertEqual(res["slide_count"], 2)
            self.assertEqual(res["iframe_count"], 0)
            content = out_html.read_text(encoding="utf-8")
            self.assertNotIn("<iframe", content.lower())
            self.assertIn("attachShadow", content)
            self.assertIn("ArrowRight", content)
            self.assertIn("ArrowLeft", content)
            self.assertIn("connect-src 'none'", content)
            self.assertIn(":host", content)
            self.assertEqual(a87._scan_offline_html_violations(content, strict_offline=True), [])

    def test_compile_standalone_deck_rejects_external_urls(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):
                a87.compile_standalone_deck_html(
                    [{"html": '<script src="https://evil.example.com/x.js"></script>'}],
                    Path(tmp) / "bad.html",
                )


class TestLtscManifestSnapshotsAndCli(unittest.TestCase):
    def test_emit_ltsc_job_manifest_pphtml_and_xlhtml(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            slides_dir = Path(tmp) / "slides"
            slides_dir.mkdir()
            (slides_dir / "slide_01.html").write_text("<div>Slide 1</div>", encoding="utf-8")
            (slides_dir / "slide_02.html").write_text("<div>Slide 2</div>", encoding="utf-8")

            out_dir = Path(tmp) / "out"
            m_pp = a87.emit_ltsc_job_manifest(slides_dir, out_dir, mode="pphtml")
            self.assertEqual(m_pp["security_policy"], "MACRO_OPT_IN_EXTERNAL_ONLY")
            self.assertFalse(m_pp["macro_binary_generated"])
            self.assertEqual(m_pp["target_toolchain"], "Krocean/PPHTML-BD")
            self.assertEqual(m_pp["entry_count"], 2)
            self.assertTrue((out_dir / "pphtml-job.json").exists())

            m_xl = a87.emit_ltsc_job_manifest(slides_dir, out_dir, mode="xlhtml")
            self.assertEqual(m_xl["target_toolchain"], "Krocean/XLHTML-BD")
            self.assertTrue((out_dir / "xlhtml-job.json").exists())
            self.assertFalse(any(p.suffix == ".bin" for p in out_dir.rglob("*")))

    def test_emit_ltsc_job_manifest_errors(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError):
                a87.emit_ltsc_job_manifest(tmp, tmp, mode="invalid")
            with self.assertRaises(FileNotFoundError):
                a87.emit_ltsc_job_manifest(Path(tmp) / "missing_dir", tmp, mode="pphtml")

    def test_capture_html_snapshots_offline_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            h1 = Path(tmp) / "w1.html"
            h1.write_text("<div>Snapshot Test</div>", encoding="utf-8")
            snap_dir = Path(tmp) / "snaps"
            with mock.patch.dict(sys.modules, {"playwright.sync_api": None}):
                res = a87.capture_html_snapshots([h1], snap_dir)
            self.assertEqual(len(res), 1)
            self.assertEqual(res[0]["status"], "PLAYWRIGHT_UNAVAILABLE")
            self.assertTrue(Path(res[0]["snapshot_png"]).exists())

    def test_cli_main_subcommands(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "showcase"
            rc = a87.main(["showcase-widgets", "--out-dir", str(out_dir)])
            self.assertEqual(rc, 0)
            self.assertTrue((out_dir / "interactive_showcase.pptx").exists())
            self.assertTrue((out_dir / "interactive_showcase.xlsx").exists())
            self.assertTrue((out_dir / "standalone_deck.html").exists())

            self.assertEqual(a87.main(["validate", "--path", str(out_dir / "interactive_showcase.pptx")]), 0)
            self.assertEqual(a87.main(["validate", "--path", str(out_dir / "interactive_showcase.xlsx")]), 0)

            ltsc_out = Path(tmp) / "ltsc"
            self.assertEqual(
                a87.main(["emit-ltsc-job", "--slides-dir", str(out_dir), "--out-dir", str(ltsc_out), "--mode", "pphtml"]),
                0,
            )
            manifest = json.loads((ltsc_out / "pphtml-job.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["security_policy"], "MACRO_OPT_IN_EXTERNAL_ONLY")

            custom_pptx = Path(tmp) / "cli_out.pptx"
            self.assertEqual(
                a87.main(["embed-pptx", "--html", str(out_dir / "paper_stack_3d.html"), "--out-pptx", str(custom_pptx)]),
                0,
            )
            self.assertTrue(custom_pptx.exists())

            custom_xlsx = Path(tmp) / "cli_out.xlsx"
            self.assertEqual(
                a87.main(["embed-xlsx", "--widget-html", str(out_dir / "whatif_goalseek.html"), "--out-xlsx", str(custom_xlsx)]),
                0,
            )
            self.assertTrue(custom_xlsx.exists())

    def test_owned_files_lf_no_bom_zero_middle_dots(self) -> None:
        skills_dir = SCRIPTS_DIR.parent.parent
        owned = [
            SCRIPTS_DIR / "apex87_live_office_embed.py",
            SCRIPTS_DIR / "test_apex87.py",
            skills_dir / "live-office-interactive-embed" / "SKILL.md",
        ]
        for path in owned:
            raw_bytes = path.read_bytes()
            self.assertFalse(raw_bytes.startswith(b"\xef\xbb\xbf"), f"UTF-8 BOM found in {path}")
            self.assertNotIn(b"\r\n", raw_bytes, f"CRLF line ending found in {path}")
            text = raw_bytes.decode("utf-8")
            if path.name != "test_apex87.py":
                for md in a87.MIDDLE_DOT_CHARS:
                    self.assertNotIn(md, text, f"Middle dot {md!r} found in {path}")


if __name__ == "__main__":
    unittest.main()
