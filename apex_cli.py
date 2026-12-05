"""Host-neutral entry point; forwards to unchanged upstream scripts."""
import argparse
from pathlib import Path
import subprocess
import sys
ROOT = Path(__file__).resolve().parent
SCRIPTS = ROOT / "skills/consulting-ppt-master/scripts"
ROUTES = {"selftest":"apex60_selftest.py","pipeline":"apex57_pipeline.py","preflight":"apex59_preflight.py","premium":"premium_v55.py"}
def main():
    p=argparse.ArgumentParser(description="APEX V6.0.0-rc.1, not final")
    p.add_argument("command",choices=ROUTES)
    p.add_argument("args",nargs=argparse.REMAINDER)
    a=p.parse_args()
    return subprocess.run([sys.executable,str(SCRIPTS/ROUTES[a.command]),*a.args]).returncode
if __name__=="__main__":
    raise SystemExit(main())
