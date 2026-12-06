"""Unified CLI entry point for Consulting PPT Master V7.0.0 (backward-compatible with V5.5/V6.0/V6.1)."""
from __future__ import annotations

import argparse
import importlib
import importlib.metadata
import importlib.util
import json
import platform
import subprocess
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent
SCRIPTS = ROOT / "skills" / "consulting-ppt-master" / "scripts"
ASSETS_APEX = ROOT / "skills" / "consulting-ppt-master" / "assets" / "apex"
LEGACY_ENGINE = SCRIPTS / "premium_v55.py"
SELFTEST = SCRIPTS / "apex60_selftest.py"
ACCEPTANCE = SCRIPTS / "apex64_acceptance.py"
RUNTIME_V6 = SCRIPTS / "apex77_runtime_v6.py"
ORCHESTRATOR = SCRIPTS / "apex79_live_ai_orchestrator.py"
LIVE_E2E = SCRIPTS / "apex79_live_e2e.py"
PROPOSAL = SCRIPTS / "apex82_proposal_deliverables_gate.py"
PROFILES = SCRIPTS / "apex83_design_profiles.py"
PM_DELIVERABLES = SCRIPTS / "apex84_pm_deliverables.py"
FORMAL_DOC = SCRIPTS / "apex85_formal_doc_engine.py"
VISUAL_BRIDGE = SCRIPTS / "apex86_visual_bridge.py"
LIVE_OFFICE = SCRIPTS / "apex87_live_office_embed.py"
FORENSIC = SCRIPTS / "apex88_source_forensics.py"
RELEASE = SCRIPTS / "apex89_evidence_gate.py"
MOTION = SCRIPTS / "apex92_motion_runtime.py"
CRITIC = SCRIPTS / "apex93_render_critic.py"
RUNTIME = SCRIPTS / "apex95_runtime_adapters.py"
REFERENCES = ROOT / "skills" / "consulting-ppt-master" / "references"

CORE_PACKAGES: tuple[tuple[str, str], ...] = (
    ("pptx", "python-pptx"),
    ("PIL", "Pillow"),
    ("fitz", "PyMuPDF"),
    ("fontTools", "fonttools"),
    ("lxml", "lxml"),
    ("playwright", "playwright"),
    ("docx", "python-docx"),
    ("defusedxml", "defusedxml"),
    ("numpy", "numpy"),
    ("openpyxl", "openpyxl"),
    ("bs4", "beautifulsoup4"),
    ("olefile", "olefile"),
    ("packaging", "packaging"),
)

OPTIONAL_PACKAGES: tuple[tuple[str, str], ...] = (
    ("openai", "openai"),
    ("google.genai", "google-genai"),
    ("win32com", "pywin32"),
)

VENDORED_ASSETS: tuple[str, ...] = (
    "d3.v3.min.js",
    "d3.v7.min.js",
    "three.min.js",
)


def run_script(script: Path, args: list[str]) -> int:
    if not script.is_file():
        print(f"BLOCKED: engine missing: {script}", file=sys.stderr)
        return 2
    return subprocess.run([sys.executable, str(script), *args]).returncode


def _check_package(import_name: str, dist_name: str) -> dict[str, Any]:
    available = importlib.util.find_spec(import_name) is not None
    version = None
    if available:
        try:
            version = importlib.metadata.version(dist_name)
        except importlib.metadata.PackageNotFoundError:
            version = "installed-version-unknown"
    return {
        "import": import_name,
        "distribution": dist_name,
        "available": available,
        "version": version,
    }


def _check_windows_com() -> dict[str, Any]:
    if sys.platform != "win32":
        return {
            "status": "NOT_APPLICABLE_NON_WINDOWS",
            "available": False,
            "progids": {},
            "fallback_guidance": (
                "Non-Windows host detected; Excel/PowerPoint/Hancom COM is unavailable. "
                "Use LibreOffice soffice for PDF/render QA and pure-Python apex85_formal_doc_engine for .docx/.hwpx."
            ),
        }
    import winreg

    progids: dict[str, bool] = {}
    for progid in ("Excel.Application", "PowerPoint.Application", "HWPFrame.HwpObject"):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid):
                progids[progid] = True
        except OSError:
            progids[progid] = False

    has_pywin32 = importlib.util.find_spec("win32com") is not None
    any_progid = any(progids.values())
    guidance: list[str] = []
    if not has_pywin32:
        guidance.append("Install pywin32 (`pip install pywin32`) to enable COM automation.")
    if not progids.get("Excel.Application"):
        guidance.append("Excel COM unavailable; pm --excel-recalc falls back to LibreOffice or static AST formula audit.")
    if not progids.get("PowerPoint.Application"):
        guidance.append("PowerPoint COM unavailable; visual QA falls back to LibreOffice headless soffice PDF export.")
    if not progids.get("HWPFrame.HwpObject"):
        guidance.append("Hancom HWP COM unavailable; .hwpx build and round-trip verification still run via pure-Python apex85/apex58.")
    return {
        "status": "AVAILABLE" if (has_pywin32 and any_progid) else "PARTIAL_OR_UNAVAILABLE",
        "pywin32_available": has_pywin32,
        "progids": progids,
        "fallback_guidance": " ".join(guidance) if guidance else "All Windows Office/Hancom COM ProgIDs registered.",
    }


def run_doctor(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(
        prog="apex_cli.py doctor",
        description="APEX V7.0.0 preflight environment & fallback diagnostic",
    )
    parser.parse_args(argv)

    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))
    import apex_platform

    core_results = [_check_package(imp, dist) for imp, dist in CORE_PACKAGES]
    missing_core = [row["distribution"] for row in core_results if not row["available"]]
    optional_results = [_check_package(imp, dist) for imp, dist in OPTIONAL_PACKAGES]

    vendored_status = {
        name: (ASSETS_APEX / name).is_file()
        for name in VENDORED_ASSETS
    }
    missing_vendored = [name for name, ok in vendored_status.items() if not ok]

    pretendard_dir = apex_platform.find_pretendard_dir()
    pretendard_count = 0
    if pretendard_dir:
        pretendard_count = len(list(Path(pretendard_dir).glob("Pretendard*.otf"))) + len(
            list(Path(pretendard_dir).glob("Pretendard*.ttf"))
        )
    fallback_kr_font: str | None = None
    try:
        fallback_kr_font = apex_platform.find_korean_font_file()
    except Exception:
        fallback_kr_font = None

    lo_path = apex_platform.find_libreoffice()
    lo_version = None
    if lo_path:
        try:
            cp = subprocess.run([lo_path, "--version"], capture_output=True, text=True, timeout=10)
            if cp.returncode == 0:
                lo_version = (cp.stdout or cp.stderr).strip().splitlines()[0]
        except Exception:
            lo_version = None

    chromium_sys = apex_platform.find_chromium()
    pw_chromium_exe: str | None = None
    pw_chromium_ok = False
    if importlib.util.find_spec("playwright") is not None:
        try:
            from playwright.sync_api import sync_playwright

            with sync_playwright() as pw:
                exe = pw.chromium.executable_path
                pw_chromium_exe = exe
                pw_chromium_ok = bool(chromium_sys or (exe and Path(exe).is_file()))
        except Exception:
            pw_chromium_ok = bool(chromium_sys)
    else:
        pw_chromium_ok = bool(chromium_sys)

    com_info = _check_windows_com()

    optional_warnings: list[str] = []
    if not pretendard_dir:
        optional_warnings.append(
            "Pretendard static font directory not found; PDF typography audit falls back to system Korean font "
            f"({fallback_kr_font or 'none'}). Install Pretendard OTFs or set APEX_PRETENDARD_DIR."
        )
    if not lo_path:
        optional_warnings.append(
            "LibreOffice soffice not found; OOXML/HTML generation works, but --render-qa PDF rendering and LibreOffice recalc are unavailable."
        )
    if not pw_chromium_ok:
        optional_warnings.append(
            "Playwright Chromium binary not found; HTML generation works, but 3-viewport browser QA requires `python -m playwright install chromium`."
        )

    core_ok = (not missing_core) and (not missing_vendored)
    report = {
        "schema": "apex-v7-doctor-v1",
        "version": "7.0.0",
        "status": "CORE_READY" if core_ok else "BLOCKED_CORE_MISSING",
        "python": {
            "version": platform.python_version(),
            "implementation": platform.python_implementation(),
            "platform": platform.platform(),
            "executable": sys.executable,
        },
        "core_packages": core_results,
        "missing_core_packages": missing_core,
        "optional_packages": optional_results,
        "vendored_assets": vendored_status,
        "missing_vendored_assets": missing_vendored,
        "fonts": {
            "pretendard_available": bool(pretendard_dir),
            "pretendard_dir": pretendard_dir,
            "pretendard_file_count": pretendard_count,
            "korean_font_fallback": fallback_kr_font,
            "fallback_guidance": (
                "Pretendard fonts ready."
                if pretendard_dir
                else "Set APEX_PRETENDARD_DIR or place Pretendard*.otf under ~/.agents/fonts/pretendard-14/ for strict PDF font parity."
            ),
        },
        "libreoffice": {
            "available": bool(lo_path),
            "path": lo_path,
            "version": lo_version,
            "fallback_guidance": (
                "LibreOffice headless PDF conversion & recalc ready."
                if lo_path
                else "Install LibreOffice (`soffice`) to enable PPTX/DOCX/HWPX -> PDF rendering and --render-qa."
            ),
        },
        "playwright_chromium": {
            "available": pw_chromium_ok,
            "system_chromium": chromium_sys,
            "playwright_executable": pw_chromium_exe,
            "fallback_guidance": (
                "Playwright Chromium 3-viewport browser QA ready."
                if pw_chromium_ok
                else "Run `python -m playwright install chromium` to enable 1440x900 / 1024x768 / 390x844 browser QA."
            ),
        },
        "windows_com": com_info,
        "optional_warnings": optional_warnings,
    }

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if core_ok else 2


def _ensure_scripts_path() -> None:
    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))


def _lazy_import(module_name: str) -> Any | None:
    """Import a scripts module lazily; print a fail-closed BLOCKED JSON if unavailable."""
    _ensure_scripts_path()
    try:
        return importlib.import_module(module_name)
    except Exception as exc:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        print(
            json.dumps(
                {
                    "status": "BLOCKED_MODULE_UNAVAILABLE",
                    "module": module_name,
                    "error": str(exc),
                },
                ensure_ascii=False,
                indent=2,
            ),
            file=sys.stderr,
        )
        return None


def _read_json_file(path_str: str | None, default: Any = None) -> Any:
    if not path_str:
        return {} if default is None else default
    return json.loads(Path(path_str).read_text(encoding="utf-8-sig"))


def _json_default(obj: Any) -> Any:
    from decimal import Decimal

    if isinstance(obj, Decimal):
        return str(obj)
    if isinstance(obj, Path):
        return str(obj)
    raise TypeError(f"Object of type {type(obj).__name__} is not JSON serializable")


def _emit_json(payload: Any, out_path: str | None = None) -> int:
    text = json.dumps(payload, ensure_ascii=False, indent=2, default=_json_default) + "\n"
    if out_path:
        p = Path(out_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(text, encoding="utf-8", newline="\n")
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stdout.write(text)
    return 0


def run_standards(argv: list[str]) -> int:
    """NIA official board discovery, sync, local verification, and registry status."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py standards",
        description="NIA public standards KB discovery, sync, and verification (apex96)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_disc = sub.add_parser("discover", help="Discover NIA standard boards (99852, 99860, 99953)")
    p_disc.add_argument("--board", action="append", dest="boards", help="Board cbIdx (repeatable)")
    p_disc.add_argument("--live", action="store_true", help="Perform live polite HTTP crawl")
    p_disc.add_argument("--cache-dir", help="Local reference cache directory")
    p_disc.add_argument("--out", help="Optional output JSON path")

    p_sync = sub.add_parser("sync", help="Synchronize posts and attachments for a board")
    p_sync.add_argument("--board-id", required=True, help="NIA board cbIdx (e.g. 99852, 99860)")
    p_sync.add_argument("--max-pages", type=int, default=None, help="Maximum pages to sync")
    p_sync.add_argument("--live", action="store_true", help="Perform live polite HTTP crawl")
    p_sync.add_argument("--cache-dir", help="Local reference cache directory")
    p_sync.add_argument("--out", help="Optional output JSON path")

    p_loc = sub.add_parser("verify-local", help="Verify local NIA/e-Gov reference PDFs and HWP files")
    p_loc.add_argument("--paths-json", help="JSON mapping source IDs (LOC-01..LOC-03) to file paths")
    p_loc.add_argument("--loc-01", help="Path to LOC-01 ISP/ISMP 9th ed. PDF")
    p_loc.add_argument("--loc-02", help="Path to LOC-02 e-Gov PM Plan 2018.12 PDF")
    p_loc.add_argument("--loc-03", help="Path to LOC-03 e-Gov PM Manual V6.0 PDF")
    p_loc.add_argument("--out", help="Optional output JSON path")

    p_stat = sub.add_parser("status", help="Inspect NIA standards registry and project applicability")
    p_stat.add_argument(
        "--registry",
        default=str(REFERENCES / "nia-standards-registry.json"),
        help="Path to nia-standards-registry.json",
    )
    p_stat.add_argument("--project", help="Optional project context JSON for applicability evaluation")
    p_stat.add_argument("--as-of", help="Optional effective date (YYYY-MM-DD) for revision lookup")
    p_stat.add_argument("--source-id", help="Optional source ID for revision lookup")
    p_stat.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex96_public_standard_kb")
    if mod is None:
        return 2

    if args.action == "discover":
        res = mod.discover_boards(board_ids=args.boards, live=args.live, cache_dir=args.cache_dir)
    elif args.action == "sync":
        res = mod.sync_posts(args.board_id, max_pages=args.max_pages, live=args.live, cache_dir=args.cache_dir)
    elif args.action == "verify-local":
        paths_map = _read_json_file(args.paths_json, {})
        for key, val in (("LOC-01", args.loc_01), ("LOC-02", args.loc_02), ("LOC-03", args.loc_03)):
            if val:
                paths_map[key] = val
        res = mod.verify_local_standards(paths_map)
    else:
        reg = _read_json_file(args.registry, {})
        if args.source_id:
            res = mod.resolve_revision(args.source_id, as_of_date=args.as_of, registry=reg)
        elif args.project:
            res = mod.evaluate_applicability(_read_json_file(args.project, {}), registry=reg)
        else:
            res = {
                "status": "REGISTRY_LOADED",
                "registry_path": str(args.registry),
                "source_count": len(reg.get("sources", [])) if isinstance(reg, dict) else len(reg),
                "registry": reg,
            }
    return _emit_json(res, args.out)


def run_public_plan(argv: list[str]) -> int:
    """NIA ISP/ISMP methodology classification, deliverables, requirements, and final review."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-plan",
        description="NIA ISP/ISMP methodology & final review CLI (apex97)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_cls = sub.add_parser("classify", help="Classify ISP vs ISMP methodology with no <20B auto-exemption")
    p_cls.add_argument("--project", required=True, help="Project profile JSON path")
    p_cls.add_argument("--out", help="Optional output JSON path")

    p_ismp = sub.add_parser("ismp", help="Derive ISMP-01..20 activity graph and requirement links")
    p_ismp.add_argument("--project", required=True, help="Project profile JSON path")
    p_ismp.add_argument("--rfp-analysis", help="Optional apex80 RFP analysis JSON path")
    p_ismp.add_argument("--no-cloud-first", action="store_true", help="Disable 2025.12 cloud-first flag")
    p_ismp.add_argument("--out", help="Optional output JSON path")

    p_isp = sub.add_parser("isp", help="Derive ISP-01..17 activity graph and deliverables")
    p_isp.add_argument("--project", required=True, help="Project profile JSON path")
    p_isp.add_argument("--activities", help="Comma-separated selected activity IDs (e.g. ISP-01,ISP-02)")
    p_isp.add_argument("--no-cloud-first", action="store_true", help="Disable 2025.12 cloud-first flag")
    p_isp.add_argument("--out", help="Optional output JSON path")

    p_rev = sub.add_parser("final-review", help="Audit ISP-R01..12 final deliverable review checklist")
    p_rev.add_argument("--bundle", required=True, help="Deliverable bundle JSON path")
    p_rev.add_argument("--project", help="Optional project profile JSON path")
    p_rev.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex97_isp_ismp_methodology")
    if mod is None:
        return 2

    if args.action == "classify":
        res = mod.classify_methodology(_read_json_file(args.project, {}))
    elif args.action == "ismp":
        proj = _read_json_file(args.project, {})
        rfp = _read_json_file(args.rfp_analysis, None) if args.rfp_analysis else None
        res = {
            "graph": mod.build_activity_graph("ISMP", include_cloud_first=not args.no_cloud_first),
            "ismp": mod.derive_ismp_requirements(proj, rfp_analysis=rfp),
        }
    elif args.action == "isp":
        proj = _read_json_file(args.project, {})
        acts = [x.strip() for x in args.activities.split(",") if x.strip()] if args.activities else None
        res = {
            "graph": mod.build_activity_graph("ISP", include_cloud_first=not args.no_cloud_first),
            "isp": mod.derive_isp_deliverables(proj, selected_activities=acts),
        }
    else:
        bundle = _read_json_file(args.bundle, {})
        proj = _read_json_file(args.project, None) if args.project else None
        res = mod.audit_review(bundle, project_profile=proj)
    return _emit_json(res, args.out)


def run_public_lifecycle(argv: list[str]) -> int:
    """NIA e-Gov PM.A01..F03 lifecycle process selection, RACI, baseline freeze, and change impact."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-lifecycle",
        description="NIA 36-process e-Gov lifecycle & baseline change impact CLI (apex98)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_sel = sub.add_parser("select", help="Select applicable PM.A01..PM.F03 lifecycle processes")
    p_sel.add_argument("--project-type", required=True, help="Project type (SI_BUILD, ISP_ISMP, MAINTENANCE_ITO)")
    p_sel.add_argument("--contract-type", help="Contract type")
    p_sel.add_argument("--scale", help="Project scale tier")
    p_sel.add_argument("--out", help="Optional output JSON path")

    p_raci = sub.add_parser("raci", help="Build RACI matrix for selected lifecycle processes")
    p_raci.add_argument("--project-type", default="SI_BUILD", help="Project type if --processes is omitted")
    p_raci.add_argument("--processes", help="Optional selected processes JSON path")
    p_raci.add_argument("--stakeholders", help="Optional stakeholders JSON path")
    p_raci.add_argument("--out", help="Optional output JSON path")

    p_frz = sub.add_parser("freeze", help="Freeze an immutable versioned lifecycle baseline snapshot")
    p_frz.add_argument("--plan", required=True, help="Lifecycle plan JSON path")
    p_frz.add_argument("--baseline-id", required=True, help="Baseline identifier")
    p_frz.add_argument("--approver", help="Human approver identifier")
    p_frz.add_argument("--out", help="Optional output JSON path")

    p_chg = sub.add_parser("change-impact", help="Analyze change request impact & STALE cascade")
    p_chg.add_argument("--baseline", required=True, help="Frozen baseline JSON path")
    p_chg.add_argument("--change", required=True, help="Change request JSON path")
    p_chg.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex98_public_lifecycle")
    if mod is None:
        return 2

    if args.action == "select":
        res = mod.select_processes(args.project_type, contract_type=args.contract_type, scale=args.scale)
    elif args.action == "raci":
        procs = (
            _read_json_file(args.processes, [])
            if args.processes
            else mod.select_processes(args.project_type)
        )
        stakeholders = _read_json_file(args.stakeholders, None) if args.stakeholders else None
        res = mod.build_raci(procs, stakeholders=stakeholders)
    elif args.action == "freeze":
        res = mod.freeze_baseline(
            _read_json_file(args.plan, {}),
            args.baseline_id,
            approver=args.approver,
        )
    else:
        res = mod.impact_change(
            _read_json_file(args.baseline, {}),
            _read_json_file(args.change, {}),
        )
    return _emit_json(res, args.out)


def run_public_form(argv: list[str]) -> int:
    """NIA 28 official forms registry, PII/signature-safe rendering, and layout comparison."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-form",
        description="NIA official form registry, rendering & layout guard CLI (apex99)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_list = sub.add_parser("list", help="List registered FORM-2018-01..28 official forms")
    p_list.add_argument("--category", help="Optional category or process filter")
    p_list.add_argument("--out", help="Optional output JSON path")

    p_ren = sub.add_parser("render", help="Render editable DOCX/HWPX/XLSX form with PII & signature guards")
    p_ren.add_argument("--form-id", required=True, help="Form ID (e.g. FORM-2018-14)")
    p_ren.add_argument("--data", help="Form payload JSON path")
    p_ren.add_argument("--out-dir", required=True, help="Output directory")
    p_ren.add_argument("--formats", default="docx,hwpx,xlsx", help="Comma-separated formats")
    p_ren.add_argument(
        "--mode",
        default="OFFICIAL_NATIVE",
        choices=("CUSTOMER_LOCKED", "OFFICIAL_NATIVE", "RECONSTRUCTED_REFERENCE", "INTERNAL_DRAFT"),
        help="Provenance mode",
    )
    p_ren.add_argument("--out", help="Optional output JSON path")

    p_cmp = sub.add_parser("compare", help="Compare protected layout between original and rendered forms")
    p_cmp.add_argument("--original", required=True, help="Original form file path")
    p_cmp.add_argument("--rendered", required=True, help="Rendered form file path")
    p_cmp.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex99_official_form_engine")
    if mod is None:
        return 2

    if args.action == "list":
        res = mod.list_official_forms(category=args.category)
    elif args.action == "render":
        fmts = tuple(x.strip() for x in args.formats.split(",") if x.strip())
        res = mod.render_form(
            args.form_id,
            _read_json_file(args.data, {}),
            args.out_dir,
            formats=fmts,
            mode=args.mode,
        )
    else:
        res = mod.compare_protected_layout(args.original, args.rendered)
    return _emit_json(res, args.out)


def run_public_audit(argv: list[str]) -> int:
    """Offline 8-format inspection evidence, 5-track audit controls, and SHA-256 retest."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-audit",
        description="NIA inspection evidence (apex100) & 5-track compliance audit CLI (apex102)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_insp = sub.add_parser("inspect", help="Derive acceptance criteria and rank 8-format inspection evidence")
    p_insp.add_argument("--rfp", required=True, help="RFP or contract JSON path")
    p_insp.add_argument("--candidates", nargs="*", default=[], help="Candidate artifact paths")
    p_insp.add_argument("--out", help="Optional output JSON path")

    p_aud = sub.add_parser("audit", help="Evaluate compliance controls across 5 audit role tracks")
    p_aud.add_argument("--artifacts", required=True, help="Project artifacts JSON path")
    p_aud.add_argument("--project-type", default="SI_BUILD", help="Project type")
    p_aud.add_argument(
        "--role-track",
        default="VENDOR_PREP",
        choices=("AUDIT_PROCUREMENT", "AUDITOR_WORKSPACE", "VENDOR_PREP", "OWNER_INSPECTION", "INTERNAL_QA"),
        help="Audit role track",
    )
    p_aud.add_argument("--catalog", help="Optional precompiled control catalog JSON path")
    p_aud.add_argument("--out", help="Optional output JSON path")

    p_ret = sub.add_parser("retest", help="Retest inspection evidence and propagate STALE on hash changes")
    p_ret.add_argument("--previous-report", required=True, help="Previous inspection report JSON path")
    p_ret.add_argument("--updated-files", nargs="+", required=True, help="Updated file paths")
    p_ret.add_argument("--changed-ids", nargs="*", default=None, help="Explicit changed criterion IDs")
    p_ret.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    if args.action == "audit":
        mod = _lazy_import("apex102_compliance_audit")
        if mod is None:
            return 2
        catalog = (
            _read_json_file(args.catalog, {})
            if args.catalog
            else mod.compile_control_catalog(project_type=args.project_type)
        )
        res = mod.evaluate_controls(
            _read_json_file(args.artifacts, {}),
            catalog=catalog,
            role_track=args.role_track,
        )
        return _emit_json(res, args.out)

    mod = _lazy_import("apex100_inspection_evidence")
    if mod is None:
        return 2
    if args.action == "inspect":
        criteria = mod.derive_acceptance_criteria(_read_json_file(args.rfp, {}))
        res = {
            "criteria": criteria,
            "ranked_evidence": mod.rank_evidence(criteria, args.candidates) if args.candidates else [],
        }
    else:
        res = mod.retest(
            _read_json_file(args.previous_report, {}),
            args.updated_files,
            changed_ids=args.changed_ids,
        )
    return _emit_json(res, args.out)


def run_public_cost(argv: list[str]) -> int:
    """Decimal government cost estimation, audit fee calculation, Excel parity, and reconciliation."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-cost",
        description="NIA Decimal cost, audit fee & Excel oracle comparison CLI (apex101)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_est = sub.add_parser("estimate", help="Compute FP/MM/HW cost breakdown using Decimal ratebooks")
    p_est.add_argument("--workload", required=True, help="Workload spec JSON path")
    p_est.add_argument("--ratebook", default=None, help="Ratebook version (e.g. 2026.1) or JSON path")
    p_est.add_argument("--out", help="Optional output JSON path")

    p_fee = sub.add_parser("audit-fee", help="Compute IT system audit fee from project cost and ratebook")
    p_fee.add_argument("--project-cost", required=True, help="Project cost in KRW (Decimal string)")
    p_fee.add_argument("--audit-type", default="THREE_STAGE", help="Audit stage type")
    p_fee.add_argument("--ratebook-version", default="2026.1", help="Ratebook version (2024.5, 2025.1, 2026.1)")
    p_fee.add_argument("--adjustments", help="Optional adjustments JSON path")
    p_fee.add_argument("--out", help="Optional output JSON path")

    p_cmp = sub.add_parser("compare-xlsx", help="Compare NIA audit calculator XLSX against AST/Excel COM")
    p_cmp.add_argument("--workbook", required=True, help="Path to XLSX workbook")
    p_cmp.add_argument("--vectors", help="Optional test vectors JSON path")
    p_cmp.add_argument("--use-excel-com", action="store_true", help="Enable Windows Excel COM recalculation")
    p_cmp.add_argument("--out", help="Optional output JSON path")

    p_rec = sub.add_parser("reconcile", help="Reconcile cost items with strict bucket separation")
    p_rec.add_argument("--items", required=True, help="Cost items JSON path")
    p_rec.add_argument("--budget-cap", default=None, help="Optional budget cap in KRW")
    p_rec.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex101_government_cost_engine")
    if mod is None:
        return 2

    if args.action == "estimate":
        rb = mod.import_ratebook(args.ratebook) if args.ratebook else None
        res = mod.compute_fp_mm_hw(_read_json_file(args.workload, {}), ratebook=rb)
    elif args.action == "audit-fee":
        adj = _read_json_file(args.adjustments, None) if args.adjustments else None
        res = mod.compute_audit_fee(
            args.project_cost,
            audit_type=args.audit_type,
            ratebook_version=args.ratebook_version,
            adjustments=adj,
        )
    elif args.action == "compare-xlsx":
        vecs = _read_json_file(args.vectors, None) if args.vectors else None
        res = mod.compare_audit_workbook(args.workbook, test_vectors=vecs, use_excel_com=args.use_excel_com)
    else:
        res = mod.reconcile_costs(_read_json_file(args.items, []), budget_cap=args.budget_cap)
    return _emit_json(res, args.out)


def run_public_ops(argv: list[str]) -> int:
    """LAW-01 ops playbook, baseline-safe SLA evaluation, Public AI compliance, and N13 visualization."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-ops",
        description="NIA ops stability, SLA, Public AI & N13 visual binding CLI (apex102)",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_pb = sub.add_parser("playbook", help="Build LAW-01 operational stability & DR playbook")
    p_pb.add_argument("--system", required=True, help="System specification JSON path")
    p_pb.add_argument("--sla-contract", help="Optional SLA contract JSON path")
    p_pb.add_argument("--actuals", help="Optional actual metrics JSON path (BASELINE_ONLY if omitted)")
    p_pb.add_argument("--out", help="Optional output JSON path")

    p_sla = sub.add_parser("sla", help="Evaluate SLA contract & measurements with zero-denominator guard")
    p_sla.add_argument("--system", required=True, help="System specification JSON path")
    p_sla.add_argument("--sla-contract", required=True, help="SLA contract JSON path")
    p_sla.add_argument("--actuals", help="Optional actual metrics JSON path")
    p_sla.add_argument("--out", help="Optional output JSON path")

    p_ai = sub.add_parser("ai-check", help="Evaluate Public AI governance (REG-12 / AI-02 vs drafts)")
    p_ai.add_argument("--spec", required=True, help="AI system specification JSON path")
    p_ai.add_argument("--registry", help="Optional source registry JSON path")
    p_ai.add_argument("--out", help="Optional output JSON path")

    p_vis = sub.add_parser("visualize", help="Bind NIA deliverables into N13 D73-D138 PPTX/HTML artifacts")
    p_vis.add_argument("--bundle", required=True, help="NIA bundle JSON path")
    p_vis.add_argument("--profiles", nargs="*", default=None, help="Target profile IDs (e.g. D73 D74)")
    p_vis.add_argument("--out-dir", required=True, help="Output directory for PPTX/HTML")
    p_vis.add_argument("--out", help="Optional output JSON path")

    args = parser.parse_args(argv)
    mod = _lazy_import("apex102_compliance_audit")
    if mod is None:
        return 2

    if args.action in ("playbook", "sla"):
        res = mod.build_ops_playbook(
            _read_json_file(args.system, {}),
            sla_contract=_read_json_file(args.sla_contract, None) if args.sla_contract else None,
            actual_metrics=_read_json_file(args.actuals, None) if args.actuals else None,
        )
    elif args.action == "ai-check":
        reg = _read_json_file(args.registry, None) if args.registry else None
        res = mod.evaluate_public_ai_compliance(_read_json_file(args.spec, {}), source_registry=reg)
    else:
        res = mod.bind_visual_deliverables(
            _read_json_file(args.bundle, {}),
            profile_ids=args.profiles,
            out_dir=args.out_dir,
        )
    return _emit_json(res, args.out)


def run_public_gate(argv: list[str]) -> int:
    """NI01..NI48 release gate verification and 333-ID V7.1.0-nia acceptance validation."""
    parser = argparse.ArgumentParser(
        prog="apex_cli.py public-gate",
        description="NIA NI01..NI48 release gate & 333-ID acceptance CLI",
    )
    sub = parser.add_subparsers(dest="action", required=True)

    p_ver = sub.add_parser("verify", help="Run NI01..NI48 fail-closed release gate verification (apex102)")
    p_ver.add_argument("--run-dir", required=True, help="Run output directory to verify")
    p_ver.add_argument("--bundle", help="Optional bundle JSON path")
    p_ver.add_argument("--out", help="Optional output JSON path")

    p_acc = sub.add_parser("acceptance", help="Validate 333-ID V7.1.0-nia acceptance register (apex64)")
    p_acc.add_argument(
        "--register",
        default=str(REFERENCES / "v71-nia-acceptance-checklist.json"),
        help="Path to v71-nia-acceptance-checklist.json",
    )
    p_acc.add_argument("--version", default="7.1.0-nia-ec", help="Expected register version")
    p_acc.add_argument("--out", required=True, help="Output validation JSON path")

    args = parser.parse_args(argv)
    if args.action == "acceptance":
        mod = _lazy_import("apex64_acceptance")
        if mod is None:
            return 2
        from apex56_integrity import load, save

        reg_path = Path(args.register).resolve()
        result = mod.validate(load(reg_path), reg_path.parent, args.version)
        save(args.out, result)
        _emit_json(result)
        return 2 if result["errors"] or result["unresolved_ids"] else 0

    mod = _lazy_import("apex102_compliance_audit")
    if mod is None:
        return 2
    bundle = _read_json_file(args.bundle, None) if args.bundle else None
    res = mod.verify_release(args.run_dir, bundle=bundle)
    return _emit_json(res, args.out)


NIA_HANDLERS = {
    "standards": run_standards,
    "public-plan": run_public_plan,
    "public-lifecycle": run_public_lifecycle,
    "public-form": run_public_form,
    "public-audit": run_public_audit,
    "public-cost": run_public_cost,
    "public-ops": run_public_ops,
    "public-gate": run_public_gate,
}


def main() -> int:
    if len(sys.argv) == 1 or sys.argv[1] in ("-h", "--help"):
        parser = argparse.ArgumentParser(
            prog="apex_cli.py",
            description="Consulting PPT Master V7.1.0 + NIA Unified CLI",
        )
        sub = parser.add_subparsers(dest="command")
        for name, help_text in (
            ("prepare", "V5.5/V7.0 preflight and infographic workorders"),
            ("build", "Build slide layout candidates"),
            ("select", "Select winning candidate slides"),
            ("audit", "Audit PPTX/HTML deliverables"),
            ("selftest", "Run all 58 V7.1.0 + NIA regression suites"),
            ("accept", "Validate 237/285/333-item acceptance registers"),
            ("runtime-v6", "Compile/verify offline D3 v7.9.2 + Three.js r187 HTML runtime"),
            ("orchestrate", "Run V6.0/V7.0 security/SBOM/fuzz/ledger orchestrator commands"),
            ("live-e2e", "Run full golden E2E pipeline"),
            ("proposal", "Run 15-Engine RFP-to-Proposal package, KB, Red Team & Bid Gate CLI"),
            ("profiles", "Query/validate/export 12-Category 72-Profile & 24-Cat 144-Profile Visual DNA"),
            ("pm", "Generate & validate 3-Track PM Deliverables (SI_BUILD, ISP_ISMP, MAINTENANCE_ITO)"),
            ("doc", "Publish & validate formal MD, DOCX, KS X 6101 HWPX, and PDF documents"),
            ("visual", "Compose 9-archetype PPTX, compile D3 v7.9.2 HTML & run visual/3-viewport QA"),
            ("live-office", "Embed macro-free M365 interactive HTML widgets into PPTX/XLSX & emit LTSC manifests"),
            ("doctor", "Inspect Python, packages, Pretendard, LibreOffice, Playwright Chromium, and COM readiness"),
            ("forensic", "Run V7.1 RFP source forensics and reconciliation audit"),
            ("runtime", "Probe V7.1 local/host runtime adapters and capability boundaries"),
            ("release", "Inspect OOXML/ZIP artifacts and evaluate V7.1 release gate evidence"),
            ("motion", "Build and 5-viewport verify M01-M32 offline semantic motion gallery"),
            ("critic", "Run LibreOffice/PyMuPDF geometry, blank-page, and Pretendard render critic"),
            ("standards", "Discover, sync, and verify NIA public standards & local PDFs (apex96)"),
            ("public-plan", "Classify ISP/ISMP, derive activities & audit ISP-R01..12 review (apex97)"),
            ("public-lifecycle", "Select PM.A01..F03 processes, RACI, freeze & change impact (apex98)"),
            ("public-form", "List, render & layout-compare 28 NIA official forms (apex99)"),
            ("public-audit", "Inspect 8-format evidence, 5-track audit & retest STALE (apex100/102)"),
            ("public-cost", "Estimate Decimal FP/MM/HW, audit fee & Excel oracle parity (apex101)"),
            ("public-ops", "Build LAW-01 ops/SLA playbook, Public AI check & N13 visuals (apex102)"),
            ("public-gate", "Verify NI01..NI48 release gate & 333-ID acceptance register (apex102/64)"),
        ):
            sub.add_parser(name, help=help_text)
        parser.print_help()
        return 0

    cmd, rest = sys.argv[1], sys.argv[2:]
    if cmd == "doctor":
        return run_doctor(rest)
    if cmd in NIA_HANDLERS:
        return NIA_HANDLERS[cmd](rest)

    mapping = {
        "selftest": SELFTEST,
        "accept": ACCEPTANCE,
        "runtime-v6": RUNTIME_V6,
        "orchestrate": ORCHESTRATOR,
        "live-e2e": LIVE_E2E,
        "proposal": PROPOSAL,
        "profiles": PROFILES,
        "pm": PM_DELIVERABLES,
        "doc": FORMAL_DOC,
        "visual": VISUAL_BRIDGE,
        "live-office": LIVE_OFFICE,
        "forensic": FORENSIC,
        "runtime": RUNTIME,
        "release": RELEASE,
        "motion": MOTION,
        "critic": CRITIC,
    }
    if cmd in mapping:
        return run_script(mapping[cmd], rest)
    return run_script(LEGACY_ENGINE, sys.argv[1:])


if __name__ == "__main__":
    raise SystemExit(main())
