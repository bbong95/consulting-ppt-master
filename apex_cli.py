"""Forward premium commands to the unmodified upstream engine."""
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parent
ENGINE = ROOT / "skills" / "consulting-ppt-master" / "scripts" / "premium_v55.py"

def main():
    if not ENGINE.is_file():
        print("BLOCKED: upstream engine missing", file=sys.stderr)
        return 2
    if len(sys.argv) == 1:
        return subprocess.run([sys.executable, str(ENGINE), "--help"]).returncode
    return subprocess.run([sys.executable, str(ENGINE), *sys.argv[1:]]).returncode

if __name__ == "__main__":
    raise SystemExit(main())
