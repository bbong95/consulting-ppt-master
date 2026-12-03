"""Static syntax and migration completeness checks, without executing imported code."""
from pathlib import Path
import ast
import json
import sys

root = Path(__file__).resolve().parents[1]
skills = root / "skills"
errors = []
for path in [*skills.rglob("*.py"), root / "apex_cli.py"]:
    try:
        ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
    except (OSError, UnicodeError, SyntaxError) as exc:
        errors.append(f"{path.relative_to(root)}: {exc}")
for path in [*skills.rglob("*.json"), root / "plugin.json", root / ".codex-plugin/plugin.json"]:
    try:
        json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeError, ValueError) as exc:
        errors.append(f"{path.relative_to(root)}: {exc}")
count = len(list(skills.glob("*/SKILL.md")))
if count != 31:
    errors.append(f"Expected 31 skills; found {count}")
assets = skills / "consulting-ppt-master" / "assets"
missing = [p for p in ("apex/showcase.pptx", "elite-pattern-gallery.pptx", "elite-signature-demo.pptx", "studio-showcase.pptx") if not (assets / p).is_file()]
for p in missing:
    errors.append(f"Missing upstream asset: {p}")
for err in errors:
    print(err, file=sys.stderr)
print(f"Static check: {count} skills; {len(errors)} issue(s). Not a runtime or release certification.")
raise SystemExit(2 if errors else 0)
