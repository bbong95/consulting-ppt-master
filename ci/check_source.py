"""Validate V6.1.0 source syntax, 39-skill inventory, 207-item acceptance register, 12-category/72-profile catalog, and demo PPTX provenance."""
import ast
import argparse
import collections
import hashlib
import json
import re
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
REQUIRED_REGISTER_IDS = (
    {f"P0-{i:02}" for i in range(1, 11)}
    | {f"P1-{i:02}" for i in range(1, 11)}
    | {f"E{i:02}" for i in range(1, 14)}
    | {f"UPG-{i:03}" for i in range(1, 101)}
    | {
        "VIS-04-14", "VIS-04-28", "VIS-04-44", "VIS-08-47", "VIS-13-44",
        "VIS-14-28", "VIS-14-44", "VIS-15-30", "VIS-23-30", "VIS-28-44",
        "VIS-45-46", "VIS-45-48", "VIS-46-48", "VIS-47-54", "VIS-13-14",
    }
    | {f"FIX-{i:03}" for i in range(1, 6)}
    | {f"RC6-{i:03}" for i in range(1, 9)}
    | {f"RC7-{i:03}" for i in range(1, 4)}
    | {f"RC8-{i:03}" for i in range(1, 5)}
    | {f"RC9-{i:03}" for i in range(1, 4)}
    | {f"RC10-{i:03}" for i in range(1, 4)}
    | {f"RC11-{i:03}" for i in range(1, 5)}
    | {f"RC12-{i:03}" for i in range(1, 5)}
    | {f"V61-{i:03}" for i in range(1, 26)}
)


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def validate_design_catalog_stdlib(cat_path: Path) -> tuple[list[str], int, int]:
    """Pure-stdlib validation of the 12-category / 72-profile design catalog."""
    errors = []
    if not cat_path.is_file():
        return [f"missing design catalog: {cat_path}"], 0, 0
    data = json.loads(cat_path.read_text(encoding="utf-8"))
    if data.get("schema") != "apex-design-profiles-v61":
        errors.append(f"unexpected design catalog schema: {data.get('schema')}")
    if data.get("version") != "6.1.0":
        errors.append(f"unexpected design catalog version: {data.get('version')}")
    cats = data.get("categories", [])
    profs = data.get("profiles", [])
    expected_cats = {f"CAT-{i:02}" for i in range(1, 13)}
    actual_cats = {c.get("id") for c in cats if isinstance(c, dict)}
    if len(cats) != 12 or actual_cats != expected_cats:
        errors.append(f"design catalog categories mismatch: expected 12 (CAT-01..CAT-12), got {len(cats)}")
    expected_profs = {f"D{i:02}" for i in range(1, 73)}
    actual_profs = {p.get("id") for p in profs if isinstance(p, dict)}
    if len(profs) != 72 or actual_profs != expected_profs:
        errors.append(f"design catalog profiles mismatch: expected 72 (D01..D72), got {len(profs)}")
    return errors, len(cats), len(profs)


def validate_register_stdlib(reg_path: Path) -> tuple[list[str], int]:
    """Pure-stdlib validation of the 207-item V6.1.0 acceptance register & SHA-256 bindings."""
    reg = json.loads(reg_path.read_text(encoding="utf-8"))
    errors = []
    if reg.get("schema") != "apex-v6-acceptance-register-v10":
        errors.append(f"unexpected checklist schema: {reg.get('schema')}")
    if reg.get("version") != "6.1.0":
        errors.append(f"unexpected checklist version: {reg.get('version')}")
    rows = reg.get("items", [])
    ids = [r.get("id") for r in rows]
    counts = collections.Counter(ids)
    missing = REQUIRED_REGISTER_IDS - set(ids)
    if missing:
        errors.append(f"missing required IDs: {sorted(missing)}")
    if any(v != 1 for v in counts.values()):
        errors.append("duplicate requirement IDs")
    ref_root = reg_path.parent.resolve()
    for r in rows:
        k = r.get("id", "?")
        st = r.get("state")
        if st not in ("VERIFIED_SCOPE", "RESOLVED_SCREEN"):
            errors.append(f"{k}: unresolved or invalid state for V6.1.0 release: {st}")
        for field in ("requirement", "scope", "acceptance", "remaining", "observed"):
            if not isinstance(r.get(field), str) or not r[field].strip():
                errors.append(f"{k}: missing {field}")
        ev = r.get("evidence", [])
        if not ev:
            errors.append(f"{k}: missing evidence")
        for item in ev:
            rel = item.get("path", "")
            digest = item.get("sha256", "")
            if not isinstance(rel, str) or not rel or "\\" in rel or rel.startswith("/") or ".." in Path(rel).parts:
                errors.append(f"{k}: invalid evidence path {rel!r}")
                continue
            target = (ref_root / rel).resolve()
            try:
                target.relative_to(ref_root)
            except ValueError:
                errors.append(f"{k}: evidence path escapes references dir: {rel!r}")
                continue
            if not target.is_file():
                errors.append(f"{k}: missing evidence file: {rel}")
                continue
            if not re.fullmatch(r"[0-9a-f]{64}", digest) or sha(target) != digest:
                errors.append(f"{k}: evidence sha256 mismatch for {rel}")
    return errors, len(rows)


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
            if ver != "6.1.0":
                errors.append(f"{mf.relative_to(ROOT)}: expected version 6.1.0, got {ver}")
        except Exception as exc:
            errors.append(f"{mf.relative_to(ROOT)}: {exc}")

    skill_files = sorted(SKILLS.glob("*/SKILL.md"))
    count = len(skill_files)
    if count != 39:
        errors.append(f"Expected 39 skills; found {count}")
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
            if data.get("upstream") not in ("6.0.0", "6.1.0"):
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

    cat_errs, cat_count, prof_count = validate_design_catalog_stdlib(REFERENCES / "design-profiles-catalog.json")
    errors.extend(cat_errs)
    if not cat_errs:
        print(f"Design profile catalog V6.1.0: {cat_count} categories, {prof_count} profiles verified.", flush=True)

    reg_path = REFERENCES / "v61-acceptance-checklist.json"
    reg_errs, item_count = validate_register_stdlib(reg_path)
    errors.extend(reg_errs)
    if not reg_errs:
        print(f"Acceptance register V6.1.0: {item_count}/207 resolved, stdlib SHA-256 check passed.", flush=True)

    for err in errors:
        print(f"ERROR: {err}", file=sys.stderr, flush=True)
    print(f"Static check V6.1.0: {count} skills; {len(errors)} issue(s).", flush=True)
    return 2 if errors else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-original", action="store_true", help="Enforce original upstream asset byte sizes.")
    raise SystemExit(check(parser.parse_args().require_original))
