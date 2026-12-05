"""Validate V6.0.0 source syntax, 35-skill inventory, 182-item acceptance register, and demo PPTX provenance."""
import ast
import argparse
import hashlib
import json
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILLS = ROOT / "skills"
CORE = SKILLS / "consulting-ppt-master"
ASSETS = CORE / "assets"
SCRIPTS = CORE / "scripts"
REFERENCES = CORE / "references"

EXPECTED = {
    "apex/showcase.pptx": 70965,
    "elite-pattern-gallery.pptx": 286411,
    "elite-signature-demo.pptx": 55760,
    "studio-showcase.pptx": 119928,
}
COUNTS = {
    "apex/showcase.pptx": 7,
    "elite-pattern-gallery.pptx": 60,
    "elite-signature-demo.pptx": 6,
    "studio-showcase.pptx": 18,
}
PROVENANCE = {
    "apex/showcase.pptx": ("apex.py", "assets/apex/demo.json"),
    "elite-pattern-gallery.pptx": ("build_gallery.py", "references/visual-patterns.json"),
    "elite-signature-demo.pptx": ("render_plan.py", "templates/demo-render-plan.json"),
    "studio-showcase.pptx": ("studio.py", "templates/studio-demo.json"),
}


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check(require_original: bool = False) -> int:
    errors = []
    for path in sorted([*SKILLS.rglob("*.py"), ROOT / "apex_cli.py", *(ROOT / "tools").rglob("*.py"), Path(__file__)]):
        try:
            ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
        except (OSError, UnicodeError, SyntaxError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")

    for path in sorted([*SKILLS.rglob("*.json"), ROOT / "plugin.json", ROOT / ".codex-plugin/plugin.json"]):
        try:
            json.loads(path.read_text(encoding="utf-8-sig"))
        except (OSError, UnicodeError, ValueError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")

    for mf in (ROOT / "plugin.json", ROOT / ".codex-plugin/plugin.json"):
        try:
            ver = json.loads(mf.read_text(encoding="utf-8")).get("version")
            if ver != "6.0.0":
                errors.append(f"{mf.relative_to(ROOT)}: expected version 6.0.0, got {ver}")
        except Exception as exc:
            errors.append(f"{mf.relative_to(ROOT)}: {exc}")

    skill_files = sorted(SKILLS.glob("*/SKILL.md"))
    count = len(skill_files)
    if count != 35:
        errors.append(f"Expected 35 skills; found {count}")
    for sf in skill_files:
        raw = sf.read_bytes()
        if raw.startswith(b"\xef\xbb\xbf"):
            errors.append(f"{sf.relative_to(ROOT)}: contains UTF-8 BOM")
        if not raw.startswith(b"---\n") and not raw.startswith(b"---\r\n"):
            errors.append(f"{sf.relative_to(ROOT)}: missing leading YAML frontmatter")

    print(f"Source syntax and skill inventory: {count} skills; {len(errors)} issue(s).", flush=True)

    manifest = ASSETS / "distribution-assets.json"
    records = {}
    if manifest.exists():
        try:
            data = json.loads(manifest.read_text(encoding="utf-8"))
            if data.get("upstream") != "6.0.0":
                raise ValueError(f"invalid distribution upstream version: {data.get('upstream')}")
            records = data["assets"]
            if set(records) != set(EXPECTED):
                raise ValueError("asset inventory mismatch")
        except (OSError, ValueError, KeyError, TypeError) as exc:
            errors.append(f"Invalid asset provenance: {exc}")
            records = {}

    for rel, expected_size in EXPECTED.items():
        path = ASSETS / rel
        try:
            if not path.is_file():
                raise ValueError("missing demo asset")
            size = path.stat().st_size
            if size != expected_size and require_original:
                raise ValueError(f"expected upstream size {expected_size} bytes, got {size}")
            if records and rel in records:
                rec = records[rel]
                engine, src = PROVENANCE[rel]
                if rec.get("sha256") != sha(path) or rec.get("size") != size or rec.get("slides") != COUNTS[rel]:
                    raise ValueError("asset hash/size/slides mismatch against distribution-assets.json")
                for key, ref in (("engine", SCRIPTS / engine), ("input", CORE / src)):
                    if rec.get(key) != ref.relative_to(ROOT).as_posix() or rec.get(key + "_sha256") != sha(ref):
                        raise ValueError(f"{key} provenance mismatch")
                if rel == "studio-showcase.pptx":
                    tokens = CORE / "references/precision-grid-color-subset.json"
                    if rec.get("tokens") != tokens.relative_to(ROOT).as_posix() or rec.get("tokens_sha256") != sha(tokens):
                        raise ValueError("studio palette provenance mismatch")
            with zipfile.ZipFile(path) as z:
                if not {"[Content_Types].xml", "ppt/presentation.xml"}.issubset(z.namelist()):
                    raise ValueError("missing mandatory PPTX package entries")
                if sum(i.file_size for i in z.infolist()) > 100_000_000:
                    raise ValueError("expanded package exceeds safety limit")
                pres = ET.fromstring(z.read("ppt/presentation.xml"))
                ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
                if len(pres.findall("p:sldIdLst/p:sldId", ns)) != COUNTS[rel]:
                    raise ValueError("slide count mismatch")
                bad = z.testzip()
                if bad:
                    raise ValueError(f"ZIP CRC failure: {bad}")
        except (OSError, ValueError, zipfile.BadZipFile, RuntimeError, KeyError, TypeError, ET.ParseError) as exc:
            errors.append(f"{path.relative_to(ROOT)}: {exc}")

    # Validate 182-item V6.0.0 acceptance register & SHA-256 evidence bindings
    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))
    try:
        from apex64_acceptance import validate as validate_register
        reg_path = REFERENCES / "v60-acceptance-checklist.json"
        reg = json.loads(reg_path.read_text(encoding="utf-8"))
        res = validate_register(reg, reg_path.parent, expected_version="6.0.0")
        if res["errors"] or res["unresolved_ids"] or not res["formal_release_eligible"] or res["item_count"] != 182:
            errors.append(f"Acceptance register failed: {res}")
        else:
            print(f"Acceptance register V6.0.0: {res['item_count']}/182 resolved, formal_release_eligible={res['formal_release_eligible']}", flush=True)
    except Exception as exc:
        errors.append(f"Acceptance validation exception: {exc}")

    for err in errors:
        print(f"ERROR: {err}", file=sys.stderr, flush=True)
    print(f"Static check V6.0.0: {count} skills; {len(errors)} issue(s).", flush=True)
    return 2 if errors else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-original", action="store_true", help="Enforce original upstream asset byte sizes.")
    raise SystemExit(check(parser.parse_args().require_original))
