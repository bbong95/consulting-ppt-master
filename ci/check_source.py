"""Validate source syntax and distribution PPTX packages; optional upstream size parity check."""
import ast
import argparse
import hashlib
import xml.etree.ElementTree as ET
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

COUNTS = {"apex/showcase.pptx": 7, "elite-pattern-gallery.pptx": 60,
          "elite-signature-demo.pptx": 6, "studio-showcase.pptx": 18}
PROVENANCE = {
    "apex/showcase.pptx": ("apex.py", "assets/apex/demo.json"),
    "elite-pattern-gallery.pptx": ("build_gallery.py", "references/visual-patterns.json"),
    "elite-signature-demo.pptx": ("render_plan.py", "templates/demo-render-plan.json"),
    "studio-showcase.pptx": ("studio.py", "templates/studio-demo.json"),
}

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def check(require_original=False):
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
    manifest = ASSETS / "distribution-assets.json"
    records = {}
    if manifest.exists():
        try:
            data = json.loads(manifest.read_text(encoding="utf-8"))
            if data["upstream"] != "5.5.0" or data["original_binary_parity"] != "UNVERIFIED":
                raise ValueError("invalid distribution provenance")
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
                raise ValueError("missing original asset")
            size = path.stat().st_size
            if records and rel in records:
                if require_original:
                    raise ValueError("regenerated demo, not original binary")
                rec = records[rel]
                engine, src = PROVENANCE[rel]
                core = SKILLS / "consulting-ppt-master"
                if rec["kind"] != "REGENERATED_DEMO" or rec["sha256"] != sha(path) or rec["size"] != size or rec["slides"] != COUNTS[rel]:
                    raise ValueError("regenerated file does not match manifest")
                for key, ref in (("engine", core / "scripts" / engine), ("input", core / src)):
                    if rec[key] != ref.relative_to(ROOT).as_posix() or rec[key + "_sha256"] != sha(ref):
                        raise ValueError(f"{key} provenance mismatch")
                if rel == "studio-showcase.pptx":
                    tokens = core / "references/precision-grid-color-subset.json"
                    if rec["tokens"] != tokens.relative_to(ROOT).as_posix() or rec["tokens_sha256"] != sha(tokens):
                        raise ValueError("studio palette provenance mismatch")
            elif size != expected_size:
                raise ValueError(f"expected upstream size {expected_size} bytes, got {size}")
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
    for err in errors:
        print(f"ERROR: {err}", file=sys.stderr, flush=True)
    print("Original binary parity: UNVERIFIED; regenerated assets are not original bytes." if records else "Original binary parity: size/structure only; upstream hashes unavailable.")
    print(f"Static check: {count} skills; {len(errors)} issue(s). Not a runtime or release certification.", flush=True)
    return 2 if errors else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-original", action="store_true", help="Reject regenerated demos; check original-size parity, not cryptographic identity.")
    raise SystemExit(check(parser.parse_args().require_original))
