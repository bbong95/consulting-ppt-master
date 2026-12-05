"""Unified CLI entry point for Consulting PPT Master V6.0.0 (backward-compatible with V5.5)."""
from pathlib import Path
import argparse
import subprocess
import sys

ROOT = Path(__file__).resolve().parent
SCRIPTS = ROOT / "skills" / "consulting-ppt-master" / "scripts"
LEGACY_ENGINE = SCRIPTS / "premium_v55.py"
SELFTEST = SCRIPTS / "apex60_selftest.py"
ACCEPTANCE = SCRIPTS / "apex64_acceptance.py"
RUNTIME_V6 = SCRIPTS / "apex77_runtime_v6.py"
ORCHESTRATOR = SCRIPTS / "apex79_live_ai_orchestrator.py"
LIVE_E2E = SCRIPTS / "apex79_live_e2e.py"


def run_script(script: Path, args: list[str]) -> int:
    if not script.is_file():
        print(f"BLOCKED: engine missing: {script}", file=sys.stderr)
        return 2
    return subprocess.run([sys.executable, str(script), *args]).returncode


def main() -> int:
    if len(sys.argv) == 1 or sys.argv[1] in ("-h", "--help"):
        parser = argparse.ArgumentParser(
            prog="apex_cli.py",
            description="Consulting PPT Master V6.0.0 Unified CLI",
        )
        sub = parser.add_subparsers(dest="command")
        for name, help_text in (
            ("prepare", "V5.5/V6.0 preflight and infographic workorders"),
            ("build", "Build slide layout candidates"),
            ("select", "Select winning candidate slides"),
            ("audit", "Audit PPTX/HTML deliverables"),
            ("selftest", "Run all 35 V6.0.0 regression suites (586 tests)"),
            ("accept", "Validate 182-item V6.0.0 acceptance register"),
            ("runtime-v6", "Compile/verify offline D3 v7.9.2 + Three.js r187 HTML runtime"),
            ("orchestrate", "Run V6.0.0 security/SBOM/fuzz/ledger orchestrator commands"),
            ("live-e2e", "Run full golden E2E pipeline"),
        ):
            sub.add_parser(name, help=help_text)
        parser.print_help()
        return 0

    cmd, rest = sys.argv[1], sys.argv[2:]
    mapping = {
        "selftest": SELFTEST,
        "accept": ACCEPTANCE,
        "runtime-v6": RUNTIME_V6,
        "orchestrate": ORCHESTRATOR,
        "live-e2e": LIVE_E2E,
    }
    if cmd in mapping:
        return run_script(mapping[cmd], rest)
    return run_script(LEGACY_ENGINE, sys.argv[1:])


if __name__ == "__main__":
    raise SystemExit(main())
