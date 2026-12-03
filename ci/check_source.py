"""Validate source syntax and required original PPTX packages without executing upstream code."""
import ast
import json
import sys
from pathlib import Path
import zipfile

ROOT = Path(__file__).resolve().parents[1]
SKILLS = ROOT / "skills"
ASSETS = SKILLS / "consulting-ppt-master" / "assets"
EXPECTED = {
    "apex/showcase.pptx": 70965,
    "elite-pattern-gallery.pptx": 286411,
    "elite-signature-demo.pptx": 55760,
    "studio-showcase.pptx": 119928,
}


def check():
    errors = []
    for path in sorted([*SKILLS.rglob("*.py"), ROOT / "apex_cli.py",
                        * (ROOT / "tools").rglob("*.py"), Path(__file__)]):
        try:
            ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
        except (OSError, UnicodeError, SyntaxError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")
    for path in sorted([*SKILLS.rglob("*.json"), ROOT / "plugin.json",
                        ROOT / ".codex-plugin/plugin.json"]):
        try:
            json.loads(path.read_text(encoding="utf-8-sig"))
        except (OSError, UnicodeError, ValueError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")
    count = len(list(SKILLS.glob("*/SKILL.md")))
    if count != 31:
        errors.append(f"Expected 31 skills; found {count}")
    print(f"Source syntax and skill inventory: {count} skills; {len(errors)} issue(s).", flush=True)
    for rel, expected_size in EXPECTED.items():
        path = ASSETS / rel
        try:
            if not path.is_file():
                raise ValueError("missing original asset")
            size = path.stat().st_size
            if size != expected_size:
                raise ValueError(f"expected {expected_size} bytes, got {size}")
            with zipfile.ZipFile(path) as z:
                if not {"[Content_Types].xml", "ppt/presentation.xml"}.issubset(z.namelist()):
                    raise ValueError("missing mandatory PPTX package entries")
                if sum(i.file_size for i in z.infolist()) > 100_000_000:
                    raise ValueError("expanded package exceeds safety limit")
                bad = z.testzip()
                if bad:
                    raise ValueError(f"ZIP CRC failure: {bad}")
        except (OSError, ValueError, zipfile.BadZipFile, RuntimeError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")
    for err in errors:
        print(f"ERROR: {err}", file=sys.stderr, flush=True)
    print(f"Static check: {count} skills; {len(errors)} issue(s). Not a runtime or release certification.", flush=True)
    return 2 if errors else 0


if __name__ == "__main__":
    raise SystemExit(check())
