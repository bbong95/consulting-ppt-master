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


def main() -> int:
    if len(sys.argv) == 1 or sys.argv[1] in ("-h", "--help"):
        parser = argparse.ArgumentParser(
            prog="apex_cli.py",
            description="Consulting PPT Master V7.0.0 Unified CLI",
        )
        sub = parser.add_subparsers(dest="command")
        for name, help_text in (
            ("prepare", "V5.5/V7.0 preflight and infographic workorders"),
            ("build", "Build slide layout candidates"),
            ("select", "Select winning candidate slides"),
            ("audit", "Audit PPTX/HTML deliverables"),
            ("selftest", "Run all 43 V7.0.0 regression suites"),
            ("accept", "Validate 237-item V7.0.0 acceptance register"),
            ("runtime-v6", "Compile/verify offline D3 v7.9.2 + Three.js r187 HTML runtime"),
            ("orchestrate", "Run V6.0/V7.0 security/SBOM/fuzz/ledger orchestrator commands"),
            ("live-e2e", "Run full golden E2E pipeline"),
            ("proposal", "Run 15-Engine RFP-to-Proposal package, KB, Red Team & Bid Gate CLI"),
            ("profiles", "Query/validate/export 12-Category 72-Profile Visual DNA & WCAG AA Matrix"),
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
        ):
            sub.add_parser(name, help=help_text)
        parser.print_help()
        return 0

    cmd, rest = sys.argv[1], sys.argv[2:]
    if cmd == "doctor":
        return run_doctor(rest)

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
