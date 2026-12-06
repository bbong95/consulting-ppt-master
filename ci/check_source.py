"""Validate V7.0.0 source syntax, 42-skill inventory, 237-item acceptance register, 12-category/72-profile Visual DNA catalog, and demo PPTX provenance."""
import ast
import argparse
import collections
import hashlib
import json
import math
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
    | {f"V70-{i:03}" for i in range(1, 31)}
)
REQUIRED_V71_IDS = (
    REQUIRED_REGISTER_IDS
    | {f"A{i:02}" for i in range(1, 37)}
    | {f"DS{i:02}" for i in range(1, 13)}
)
REQUIRED_NIA_IDS = {f"NI{i:02}" for i in range(1, 49)}
REQUIRED_V71_NIA_IDS = REQUIRED_V71_IDS | REQUIRED_NIA_IDS

BASELINE_V70_SKILLS = frozenset({
    "apex-art-direction-studio",
    "apex-art-director",
    "apex-composition-director",
    "apex-data-motion",
    "apex-editorial-refinement",
    "apex-execution-core",
    "apex-image-art-director",
    "apex-infographic-first",
    "apex-korean-copywriting",
    "apex-layered-infographic",
    "apex-lucian-uxui",
    "apex-regression-certification",
    "apex-release-audit",
    "apex-semantic-director",
    "apex-visual-engineering",
    "architecture-visualizer",
    "chart-craft-director",
    "consulting-ppt-master",
    "creative-director",
    "data-storytelling",
    "design-diversity-engine",
    "design-profile-director",
    "diagram-design",
    "dual-render-studio",
    "formal-document-publisher",
    "live-office-interactive-embed",
    "motion-engine",
    "native-vector-engine",
    "pptx-production",
    "pptx-quality-audit",
    "presentation-narrative",
    "project-management-deliverables",
    "proposal-knowledge-base",
    "rfp-proposal-engine",
    "semantic-motion-director",
    "source-storyboard",
    "source-style-adapter",
    "studio-art-direction",
    "studio-release-gate",
    "visual-pattern-engine",
    "visual-qa-engine",
    "visual-render-bridge",
})

NIA_SKILLS = frozenset({
    "public-isp-methodology",
    "public-ismp-methodology",
    "public-project-lifecycle",
    "official-form-registry",
    "deliverable-orchestrator",
    "inspection-evidence-engine",
    "government-cost-estimator",
    "regulatory-compliance-engine",
    "isp-final-review-auditor",
    "contract-change-impact-engine",
})

EXPECTED_SKILLS = BASELINE_V70_SKILLS | NIA_SKILLS
NIA_REFERENCE_CATALOGS = (
    "nia-standards-registry.json",
    "nia-methodology-catalog.json",
    "nia-lifecycle-processes.json",
    "nia-official-forms-registry.json",
    "nia-ratebooks-catalog.json",
    "nia-compliance-controls.json",
)
MIDDLE_DOTS = "\u00b7\u318d\u30fb\u2027\u2219\uff65"

_HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_DEUTERANOPIA_MATRIX = (
    (0.367322, 0.860646, -0.227968),
    (0.280085, 0.672501, 0.047413),
    (-0.011820, 0.042940, 0.968881),
)
_PROTANOPIA_MATRIX = (
    (0.152286, 1.052583, -0.204868),
    (0.114503, 0.786281, 0.099216),
    (-0.003882, -0.048116, 1.051998),
)
DIVERSITY_THRESHOLDS = {
    "unique_bg_colors": 55,
    "unique_accent_colors": 55,
    "unique_chrome_styles": 12,
    "unique_grid_systems": 6,
    "unique_elevation_styles": 8,
    "unique_font_pairings": 8,
}


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _hex_to_srgb_unit(color: str) -> tuple[float, float, float]:
    return int(color[1:3], 16) / 255.0, int(color[3:5], 16) / 255.0, int(color[5:7], 16) / 255.0


def _srgb_to_linear_ch(u: float) -> float:
    return u / 12.92 if u <= 0.04045 else ((u + 0.055) / 1.055) ** 2.4


def _hex_to_linear_rgb(color: str) -> tuple[float, float, float]:
    r, g, b = _hex_to_srgb_unit(color)
    return _srgb_to_linear_ch(r), _srgb_to_linear_ch(g), _srgb_to_linear_ch(b)


def _luminance(color: str) -> float:
    r, g, b = _hex_to_linear_rgb(color)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(fg: str, bg: str) -> float:
    l1, l2 = _luminance(fg), _luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _linear_rgb_to_lab(rgb: tuple[float, float, float]) -> tuple[float, float, float]:
    r, g, b = rgb
    x = (0.4124564 * r + 0.3575761 * g + 0.1804375 * b) / 0.95047
    y = (0.2126729 * r + 0.7151522 * g + 0.0721750 * b) / 1.00000
    z = (0.0193339 * r + 0.1191920 * g + 0.9503041 * b) / 1.08883

    def f(t: float) -> float:
        return t ** (1.0 / 3.0) if t > 0.008856 else (7.787 * t + 16.0 / 116.0)

    fx, fy, fz = f(x), f(y), f(z)
    return (116.0 * fy - 16.0, 500.0 * (fx - fy), 200.0 * (fy - fz))


def _cvd_delta_e(c1: str, c2: str, mat: tuple[tuple[float, float, float], ...]) -> float:
    def sim(lin: tuple[float, float, float]) -> tuple[float, float, float]:
        r, g, b = lin
        return tuple(
            max(0.0, min(1.0, row[0] * r + row[1] * g + row[2] * b))
            for row in mat
        )  # type: ignore[return-value]

    lab1 = _linear_rgb_to_lab(sim(_hex_to_linear_rgb(c1)))
    lab2 = _linear_rgb_to_lab(sim(_hex_to_linear_rgb(c2)))
    return math.sqrt(sum((a - b) ** 2 for a, b in zip(lab1, lab2)))


def validate_design_catalog_stdlib(cat_path: Path) -> tuple[list[str], int, int]:
    """Pure-stdlib validation of the 12-category / 72-profile V7.0.0 Visual DNA catalog."""
    errors = []
    if not cat_path.is_file():
        return [f"missing design catalog: {cat_path}"], 0, 0
    data = json.loads(cat_path.read_text(encoding="utf-8"))
    if data.get("schema") != "apex-design-profiles-v70":
        errors.append(f"unexpected design catalog schema: {data.get('schema')}")
    if data.get("version") != "7.0.0":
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

    bg_set: set[str] = set()
    accent_set: set[str] = set()
    chrome_set: set[str] = set()
    grid_sys_set: set[str] = set()
    elevation_set: set[str] = set()
    font_pairing_set: set[tuple[str, str, str]] = set()
    seen_sig: set[tuple[str, str, str]] = set()

    required_vdna = (
        "chrome_style", "header_layout", "card_style", "corner_radius_pt",
        "border_width_pt", "accent_motif", "grid_system", "bg_motif",
    )
    wcag_pairs = (
        ("ink", "bg"), ("ink", "surface"), ("muted", "bg"), ("muted", "surface"),
        ("on_accent", "accent"), ("on_highlight", "highlight"), ("accent", "bg"), ("accent", "surface"),
    )

    for p in profs:
        pid = p.get("id", "?")
        pal = p.get("palette", {})
        for pk in ("bg", "surface", "ink", "muted", "line", "accent", "accent_secondary", "highlight", "on_accent", "on_highlight"):
            val = pal.get(pk, "")
            if not isinstance(val, str) or not _HEX_RE.fullmatch(val):
                errors.append(f"{pid}: invalid palette[{pk!r}] = {val!r}")
        for fg_k, bg_k in wcag_pairs:
            fg, bg = pal.get(fg_k, ""), pal.get(bg_k, "")
            if _HEX_RE.fullmatch(str(fg)) and _HEX_RE.fullmatch(str(bg)):
                ratio = _contrast_ratio(fg, bg)
                if ratio < 4.5:
                    errors.append(f"{pid}: WCAG AA failure {fg_k}_on_{bg_k}={ratio:.2f} < 4.5")
        acc, sec, hi = pal.get("accent", ""), pal.get("accent_secondary", ""), pal.get("highlight", "")
        if _HEX_RE.fullmatch(str(acc)) and _HEX_RE.fullmatch(str(sec)) and _HEX_RE.fullmatch(str(hi)):
            for m_name, mat in (("deuteranopia", _DEUTERANOPIA_MATRIX), ("protanopia", _PROTANOPIA_MATRIX)):
                for p_name, (c1, c2) in (
                    ("accent_vs_secondary", (acc, sec)),
                    ("accent_vs_highlight", (acc, hi)),
                    ("secondary_vs_highlight", (sec, hi)),
                ):
                    de = _cvd_delta_e(c1, c2, mat)
                    if de < 15.0:
                        errors.append(f"{pid}: CVD {m_name}.{p_name}={de:.2f} < 15.0")
        vdna = p.get("visual_dna", {})
        if not isinstance(vdna, dict):
            errors.append(f"{pid}: missing visual_dna dict")
        else:
            for dk in required_vdna:
                if dk not in vdna:
                    errors.append(f"{pid}: visual_dna missing {dk!r}")
            chrome = str(vdna.get("chrome_style", "")).strip()
            gsys = str(vdna.get("grid_system", "")).strip()
            if chrome:
                chrome_set.add(chrome)
            if gsys:
                grid_sys_set.add(gsys)
            if _HEX_RE.fullmatch(str(pal.get("bg", ""))) and _HEX_RE.fullmatch(str(acc)) and chrome:
                bg_u = pal["bg"].upper()
                acc_u = acc.upper()
                bg_set.add(bg_u)
                accent_set.add(acc_u)
                sig = (bg_u, acc_u, chrome)
                if sig in seen_sig:
                    errors.append(f"{pid}: duplicate (bg, accent, chrome_style) {sig}")
                seen_sig.add(sig)
        vg = p.get("visual_grammar", {})
        if isinstance(vg.get("elevation"), str) and vg["elevation"].strip():
            elevation_set.add(vg["elevation"].strip())
        typo = p.get("typography", {})
        if typo.get("heading_font") and typo.get("body_font") and typo.get("mono_font"):
            font_pairing_set.add((typo["heading_font"], typo["body_font"], typo["mono_font"]))

    metrics = {
        "unique_bg_colors": len(bg_set),
        "unique_accent_colors": len(accent_set),
        "unique_chrome_styles": len(chrome_set),
        "unique_grid_systems": len(grid_sys_set),
        "unique_elevation_styles": len(elevation_set),
        "unique_font_pairings": len(font_pairing_set),
    }
    for key, min_val in DIVERSITY_THRESHOLDS.items():
        if metrics[key] < min_val:
            errors.append(f"design catalog diversity threshold failed: {key}={metrics[key]} < {min_val}")
    return errors, len(cats), len(profs)


def validate_register_stdlib(
    reg_path: Path,
    *,
    expected_schema: str = "apex-v7-acceptance-register-v1",
    expected_version: str = "7.0.0",
    required_ids: set[str] | frozenset[str] = REQUIRED_REGISTER_IDS,
    allowed_states: tuple[str, ...] = ("VERIFIED_SCOPE", "RESOLVED_SCREEN"),
    require_evidence_states: tuple[str, ...] = ("VERIFIED_SCOPE", "RESOLVED_SCREEN"),
    zero_dot_ids: set[str] | frozenset[str] = frozenset(),
) -> tuple[list[str], int]:
    """Pure-stdlib validation of an APEX acceptance register & SHA-256 bindings."""
    if not reg_path.is_file():
        return [f"missing acceptance register: {reg_path}"], 0
    reg = json.loads(reg_path.read_text(encoding="utf-8"))
    errors = []
    if reg.get("schema") != expected_schema:
        errors.append(f"{reg_path.name}: unexpected checklist schema: {reg.get('schema')}")
    if reg.get("version") != expected_version:
        errors.append(f"{reg_path.name}: unexpected checklist version: {reg.get('version')}")
    rows = reg.get("items", [])
    ids = [r.get("id") for r in rows]
    counts = collections.Counter(ids)
    missing = set(required_ids) - set(ids)
    if missing:
        errors.append(f"{reg_path.name}: missing required IDs: {sorted(missing)}")
    if any(v != 1 for v in counts.values()):
        errors.append(f"{reg_path.name}: duplicate requirement IDs")
    ref_root = reg_path.parent.resolve()
    for r in rows:
        k = r.get("id", "?")
        st = r.get("state")
        if st not in allowed_states:
            errors.append(f"{reg_path.name}:{k}: invalid state {st}")
        for field in ("requirement", "scope", "acceptance", "remaining", "observed"):
            val = r.get(field)
            if not isinstance(val, str) or not val.strip():
                errors.append(f"{reg_path.name}:{k}: missing {field}")
            elif k in zero_dot_ids and any(d in val for d in MIDDLE_DOTS):
                errors.append(f"{reg_path.name}:{k}: decorative middle dot in {field}")
        ev = r.get("evidence", [])
        if st in require_evidence_states and not ev:
            errors.append(f"{reg_path.name}:{k}: missing evidence")
        for item in ev:
            rel = item.get("path", "")
            digest = item.get("sha256", "")
            if not isinstance(rel, str) or not rel or "\\" in rel or rel.startswith("/") or ".." in Path(rel).parts:
                errors.append(f"{reg_path.name}:{k}: invalid evidence path {rel!r}")
                continue
            target = (ref_root / rel).resolve()
            try:
                target.relative_to(ref_root)
            except ValueError:
                errors.append(f"{reg_path.name}:{k}: evidence path escapes references dir: {rel!r}")
                continue
            if not target.is_file():
                errors.append(f"{reg_path.name}:{k}: missing evidence file: {rel}")
                continue
            if not re.fullmatch(r"[0-9a-f]{64}", digest) or sha(target) != digest:
                errors.append(f"{reg_path.name}:{k}: evidence sha256 mismatch for {rel}")
    return errors, len(rows)


def _validate_skill_frontmatter(skill_md: Path) -> list[str]:
    errors: list[str] = []
    skill_dir_name = skill_md.parent.name
    raw = skill_md.read_bytes()
    rel = skill_md.relative_to(ROOT).as_posix()
    if raw.startswith(b"\xef\xbb\xbf"):
        errors.append(f"{rel}: contains UTF-8 BOM")
    if not raw.startswith(b"---\n") and not raw.startswith(b"---\r\n"):
        errors.append(f"{rel}: missing leading YAML frontmatter")
        return errors
    text = raw.decode("utf-8")
    end_idx = text.find("\n---", 3)
    if end_idx == -1:
        errors.append(f"{rel}: unterminated YAML frontmatter")
        return errors
    fm = text[4:end_idx]
    name_m = re.search(r"^name:\s*['\"]?([^'\"\r\n]+)['\"]?\s*$", fm, re.M)
    desc_m = re.search(r"^description:\s*(.+)$", fm, re.M)
    if not name_m or name_m.group(1).strip() != skill_dir_name:
        got = name_m.group(1).strip() if name_m else "<missing>"
        errors.append(f"{rel}: frontmatter name {got!r} != directory {skill_dir_name!r}")
    if not desc_m or not desc_m.group(1).strip():
        errors.append(f"{rel}: missing frontmatter description")
    if skill_dir_name in NIA_SKILLS or skill_dir_name == "project-management-deliverables":
        if b"\r\n" in raw:
            errors.append(f"{rel}: contains CRLF line endings")
        if any(d in text for d in MIDDLE_DOTS):
            errors.append(f"{rel}: contains prohibited decorative middle dot")
    return errors


def check(require_original: bool = False, require_nia_catalogs: bool = False) -> int:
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
            if ver != "7.0.0":
                errors.append(f"{mf.relative_to(ROOT)}: expected version 7.0.0, got {ver}")
        except Exception as exc:
            errors.append(f"{mf.relative_to(ROOT)}: {exc}")

    skill_files = sorted(SKILLS.glob("*/SKILL.md"))
    count = len(skill_files)
    actual_skill_names = {sf.parent.name for sf in skill_files}
    if count != len(EXPECTED_SKILLS):
        errors.append(f"Expected {len(EXPECTED_SKILLS)} skills (42 V7.0 + 10 NIA); found {count}")
    missing_base = sorted(BASELINE_V70_SKILLS - actual_skill_names)
    missing_nia = sorted(NIA_SKILLS - actual_skill_names)
    unexpected_skills = sorted(actual_skill_names - EXPECTED_SKILLS)
    if missing_base:
        errors.append(f"Missing baseline V7.0 skills: {missing_base}")
    if missing_nia:
        errors.append(f"Missing NIA V7.1 skills: {missing_nia}")
    if unexpected_skills:
        errors.append(f"Unexpected skill directories: {unexpected_skills}")
    for sf in skill_files:
        errors.extend(_validate_skill_frontmatter(sf))

    print(f"Source syntax and skill inventory: {count} skills; {len(errors)} issue(s).", flush=True)

    manifest = ASSETS / "distribution-assets.json"
    records = {}
    if manifest.exists():
        try:
            data = json.loads(manifest.read_text(encoding="utf-8"))
            if data.get("upstream") not in ("6.0.0", "6.1.0", "7.0.0"):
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
        print(f"Design profile catalog V7.0.0: {cat_count} categories, {prof_count} profiles (Visual DNA + WCAG AA + CVD + diversity) verified.", flush=True)

    reg_path = REFERENCES / "v70-acceptance-checklist.json"
    reg_errs, item_count = validate_register_stdlib(reg_path)
    errors.extend(reg_errs)
    if not reg_errs:
        print(f"Acceptance register V7.0.0: {item_count}/237 resolved, stdlib SHA-256 check passed.", flush=True)

    v71_errs, v71_count = validate_register_stdlib(
        REFERENCES / "v71-acceptance-checklist.json",
        expected_schema="apex-v71-acceptance-register-v1",
        expected_version="7.1.0-ec",
        required_ids=REQUIRED_V71_IDS,
        allowed_states=("VERIFIED_SCOPE", "RESOLVED_SCREEN", "PARTIAL", "BLOCKED_EXTERNAL", "OPEN"),
        require_evidence_states=("VERIFIED_SCOPE", "RESOLVED_SCREEN"),
    )
    errors.extend(v71_errs)
    if not v71_errs:
        print(f"Acceptance register V7.1.0: {v71_count}/285 items, stdlib SHA-256 check passed.", flush=True)

    nia_reg_errs, nia_count = validate_register_stdlib(
        REFERENCES / "v71-nia-acceptance-checklist.json",
        expected_schema="apex-v71-nia-acceptance-register-v1",
        expected_version="7.1.0-nia-ec",
        required_ids=REQUIRED_V71_NIA_IDS,
        allowed_states=("VERIFIED_SCOPE", "RESOLVED_SCREEN", "PARTIAL", "BLOCKED_EXTERNAL", "OPEN"),
        require_evidence_states=("VERIFIED_SCOPE", "RESOLVED_SCREEN"),
        zero_dot_ids=REQUIRED_NIA_IDS,
    )
    errors.extend(nia_reg_errs)
    if not nia_reg_errs:
        print(f"Acceptance register V7.1.0-NIA: {nia_count}/333 items, stdlib SHA-256 check passed.", flush=True)

    nia_contract = REFERENCES / "v71-nia-contract.md"
    if not nia_contract.is_file():
        errors.append("missing references/v71-nia-contract.md")
    else:
        raw_c = nia_contract.read_bytes()
        if raw_c.startswith(b"\xef\xbb\xbf") or b"\r\n" in raw_c:
            errors.append("v71-nia-contract.md: must be UTF-8 no-BOM with LF line endings")
        txt_c = raw_c.decode("utf-8")
        if any(d in txt_c for d in MIDDLE_DOTS):
            errors.append("v71-nia-contract.md: contains prohibited decorative middle dot")

    for doc_name in ("README.md", "DEPLOYMENT_STATUS.md", "AGENTS.md", "GEMINI.md", "CLAUDE.md"):
        dp = ROOT / doc_name
        if not dp.is_file():
            errors.append(f"missing top-level doc: {doc_name}")
        else:
            raw_d = dp.read_bytes()
            if raw_d.startswith(b"\xef\xbb\xbf"):
                errors.append(f"{doc_name}: contains UTF-8 BOM")
            if any(d in raw_d.decode("utf-8") for d in MIDDLE_DOTS):
                errors.append(f"{doc_name}: contains prohibited decorative middle dot")

    present_nia_cats = [name for name in NIA_REFERENCE_CATALOGS if (REFERENCES / name).is_file()]
    if require_nia_catalogs or present_nia_cats:
        for cat_name in NIA_REFERENCE_CATALOGS:
            cp = REFERENCES / cat_name
            if not cp.is_file():
                errors.append(f"missing NIA reference catalog: {cat_name}")
            else:
                try:
                    loaded = json.loads(cp.read_text(encoding="utf-8-sig"))
                    if not isinstance(loaded, (dict, list)) or not loaded:
                        errors.append(f"{cat_name}: must be a non-empty JSON object or array")
                except (OSError, UnicodeError, ValueError) as exc:
                    errors.append(f"{cat_name}: {exc}")
        if not [e for e in errors if any(cn in e for cn in NIA_REFERENCE_CATALOGS)]:
            print(f"NIA reference catalogs: {len(NIA_REFERENCE_CATALOGS)}/{len(NIA_REFERENCE_CATALOGS)} validated.", flush=True)
    else:
        print("NIA reference catalogs: deferred (pre-merge slice; none present yet).", flush=True)

    for err in errors:
        print(f"ERROR: {err}", file=sys.stderr, flush=True)
    print(f"Static check V7.1.0-NIA: {count} skills; {len(errors)} issue(s).", flush=True)
    return 2 if errors else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-original", action="store_true", help="Enforce original upstream asset byte sizes.")
    parser.add_argument("--require-nia-catalogs", action="store_true", help="Fail if any of the 6 NIA reference catalogs is missing.")
    args = parser.parse_args()
    raise SystemExit(check(args.require_original, args.require_nia_catalogs))
