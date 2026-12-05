#!/usr/bin/env python3
"""Topic-categorized 12-category / 72-profile Design Matrix API & CLI (APEX V6.1.0).

100% offline, deterministic, zero network calls.
Provides catalog loading, WCAG 2.1 contrast calculation & verification,
domain-aware profile recommendation, multi-profile proposal deck pairing,
DESIGN.md export, and studio_theme.py-compatible palette export.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "apex-design-profiles-v61"
CATALOG_VERSION = "6.1.0"

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent
DEFAULT_CATALOG_PATH = SKILL_ROOT / "references" / "design-profiles-catalog.json"
DEFAULT_ELITE_PATH = SKILL_ROOT / "references" / "elite-design-profiles.json"

PALETTE_KEYS: tuple[str, ...] = (
    "bg",
    "surface",
    "ink",
    "muted",
    "line",
    "accent",
    "accent_secondary",
    "highlight",
)

REQUIRED_PROFILE_KEYS: tuple[str, ...] = (
    "id",
    "name",
    "name_ko",
    "category_id",
    "category_name",
    "category_name_ko",
    "theme",
    "intent",
    "composition",
    "target_domains",
    "recommended_slide_roles",
    "proposal_sections",
    "palette",
    "typography",
    "visual_grammar",
    "source_lineage",
)

REQUIRED_GRAMMAR_KEYS: tuple[str, ...] = (
    "grid_columns",
    "elevation",
    "border_style",
    "chart_style",
    "dos",
    "donts",
)

FLINT_CHART_THEMES: tuple[str, ...] = (
    "nyt",
    "economist",
    "swiss",
    "nature",
    "mckinsey",
    "datawrapper",
    "powerbi",
    "powerbi-light",
    "pop",
    "cartoon",
    "apple",
    "de-stijl",
    "bbc",
    "material",
)

WCAG_AA_NORMAL_TEXT = 4.5
WCAG_AA_LARGE_TEXT = 3.0
MIDDLE_DOT_CHARS = ("\u00b7", "\u318d", "\u30fb")
_HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")


def is_valid_hex(color: Any) -> bool:
    """Return True if color is a valid 6-digit #RRGGBB hex string."""
    return isinstance(color, str) and bool(_HEX_COLOR_RE.fullmatch(color.strip()))


def normalize_hex(color: str) -> str:
    """Validate and return uppercase #RRGGBB hex string."""
    if not isinstance(color, str):
        raise ValueError(f"Expected hex color string, got {type(color).__name__}")
    cleaned = color.strip()
    if not cleaned.startswith("#"):
        cleaned = f"#{cleaned}"
    if not _HEX_COLOR_RE.fullmatch(cleaned):
        raise ValueError(f"Invalid 6-digit hex color: {color!r}")
    return cleaned.upper()


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    """Convert #RRGGBB hex color into an (R, G, B) tuple in 0..255."""
    norm = normalize_hex(color)
    return int(norm[1:3], 16), int(norm[3:5], 16), int(norm[5:7], 16)


def _srgb_channel_to_linear(channel: int) -> float:
    srgb = channel / 255.0
    if srgb <= 0.04045:
        return srgb / 12.92
    return ((srgb + 0.055) / 1.055) ** 2.4


def relative_luminance(color: str) -> float:
    """Compute WCAG 2.1 relative luminance (0.0 to 1.0) for a #RRGGBB color."""
    r, g, b = hex_to_rgb(color)
    r_lin = _srgb_channel_to_linear(r)
    g_lin = _srgb_channel_to_linear(g)
    b_lin = _srgb_channel_to_linear(b)
    return 0.2126 * r_lin + 0.7152 * g_lin + 0.0722 * b_lin


def contrast_ratio(fg: str, bg: str) -> float:
    """Compute WCAG 2.1 contrast ratio between foreground and background colors."""
    lum_fg = relative_luminance(fg)
    lum_bg = relative_luminance(bg)
    lighter = max(lum_fg, lum_bg)
    darker = min(lum_fg, lum_bg)
    return (lighter + 0.05) / (darker + 0.05)


def check_profile_contrast(profile: dict[str, Any]) -> dict[str, Any]:
    """Check WCAG 2.1 contrast ratios for a single profile palette."""
    palette = profile.get("palette", {})
    ratios: dict[str, float] = {}
    failures: list[str] = []

    for fg_key in ("ink", "muted", "accent"):
        fg_val = palette.get(fg_key, "")
        for bg_key in ("bg", "surface"):
            bg_val = palette.get(bg_key, "")
            pair_name = f"{fg_key}_on_{bg_key}"
            if not is_valid_hex(fg_val) or not is_valid_hex(bg_val):
                failures.append(f"{pair_name}: invalid hex ({fg_val!r} on {bg_val!r})")
                continue
            ratio = round(contrast_ratio(fg_val, bg_val), 2)
            ratios[pair_name] = ratio
            if fg_key == "ink" and ratio < WCAG_AA_NORMAL_TEXT:
                failures.append(f"{pair_name}: {ratio:.2f} < {WCAG_AA_NORMAL_TEXT:.1f}")

    return {
        "profile_id": profile.get("id", ""),
        "ratios": ratios,
        "passes_aa": len(failures) == 0,
        "failures": failures,
    }


def load_catalog(catalog_path: str | Path | None = None) -> dict[str, Any]:
    """Load the 12-category / 72-profile design catalog JSON."""
    path = Path(catalog_path) if catalog_path is not None else DEFAULT_CATALOG_PATH
    return json.loads(path.read_text(encoding="utf-8"))


def list_categories(catalog: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Return the list of 12 topic categories."""
    data = catalog if catalog is not None else load_catalog()
    return list(data.get("categories", []))


def get_category(category_id: str, catalog: dict[str, Any] | None = None) -> dict[str, Any]:
    """Return a category by ID (e.g., CAT-01) or raise KeyError."""
    target = category_id.strip().upper()
    for cat in list_categories(catalog):
        if cat.get("id", "").upper() == target:
            return cat
    raise KeyError(f"Unknown category ID: {category_id!r}")


def list_profiles(
    *,
    category: str | None = None,
    theme: str | None = None,
    query: str | None = None,
    catalog: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Filter profiles by category ID/name, theme (light/dark), or search query."""
    data = catalog if catalog is not None else load_catalog()
    profiles = list(data.get("profiles", []))

    if category:
        cat_norm = category.strip().lower()
        profiles = [
            p
            for p in profiles
            if p.get("category_id", "").lower() == cat_norm
            or cat_norm in p.get("category_name", "").lower()
            or cat_norm in p.get("category_name_ko", "").lower()
        ]

    if theme:
        theme_norm = theme.strip().lower()
        profiles = [p for p in profiles if p.get("theme", "").lower() == theme_norm]

    if query:
        q = query.strip().lower()
        filtered: list[dict[str, Any]] = []
        for p in profiles:
            haystack = " ".join(
                [
                    p.get("id", ""),
                    p.get("name", ""),
                    p.get("name_ko", ""),
                    p.get("category_id", ""),
                    p.get("category_name", ""),
                    p.get("category_name_ko", ""),
                    p.get("intent", ""),
                    p.get("composition", ""),
                    " ".join(p.get("target_domains", [])),
                    " ".join(p.get("recommended_slide_roles", [])),
                    " ".join(p.get("proposal_sections", [])),
                    p.get("visual_grammar", {}).get("chart_style", ""),
                ]
            ).lower()
            if q in haystack:
                filtered.append(p)
        profiles = filtered

    return profiles


def get_profile(profile_id: str, catalog: dict[str, Any] | None = None) -> dict[str, Any]:
    """Return a single design profile by ID (D01..D72) or raise KeyError."""
    data = catalog if catalog is not None else load_catalog()
    target = profile_id.strip().upper()
    for profile in data.get("profiles", []):
        if profile.get("id", "").upper() == target:
            return profile
    raise KeyError(f"Unknown design profile ID: {profile_id!r}")


def _tokenize(text: str) -> list[str]:
    return [tok for tok in re.split(r"[\s,;/|()\[\]·ㆍ・\-_]+", text.lower()) if tok]


def _score_profile(
    profile: dict[str, Any],
    domain: str,
    *,
    theme: str | None = None,
    slide_role: str | None = None,
    proposal_section: str | None = None,
) -> tuple[float, list[str]]:
    tokens = _tokenize(domain)
    domain_lower = domain.strip().lower()
    score = 0.0
    reasons: list[str] = []

    target_domains = [d.lower() for d in profile.get("target_domains", [])]
    cat_text = f"{profile.get('category_name', '')} {profile.get('category_name_ko', '')}".lower()
    name_text = f"{profile.get('name', '')} {profile.get('name_ko', '')}".lower()
    intent_text = f"{profile.get('intent', '')} {profile.get('composition', '')}".lower()

    for td in target_domains:
        if domain_lower and (domain_lower == td or domain_lower in td or td in domain_lower):
            score += 10.0
            reasons.append(f"domain:{td}")
            break

    matched_tokens = 0
    for tok in tokens:
        if len(tok) < 2:
            continue
        if any(tok == td or tok in td for td in target_domains):
            score += 6.0
            matched_tokens += 1
            reasons.append(f"token:{tok}")
        elif tok in cat_text:
            score += 4.5
            matched_tokens += 1
            reasons.append(f"category:{tok}")
        elif tok in name_text:
            score += 3.5
            matched_tokens += 1
            reasons.append(f"name:{tok}")
        elif tok in intent_text:
            score += 2.0
            matched_tokens += 1

    if slide_role:
        sr = slide_role.strip().lower()
        roles = [r.lower() for r in profile.get("recommended_slide_roles", [])]
        if sr in roles:
            score += 5.0
            reasons.append(f"role:{sr}")
        elif any(sr in r or r in sr for r in roles):
            score += 2.5
            reasons.append(f"role_partial:{sr}")

    if proposal_section:
        ps = proposal_section.strip().lower()
        sections = [s.lower() for s in profile.get("proposal_sections", [])]
        if any(ps in s or s in ps for s in sections):
            score += 4.0
            reasons.append(f"section:{ps}")

    if theme:
        if profile.get("theme", "").lower() == theme.strip().lower():
            score += 2.5
            reasons.append(f"theme:{theme}")
        else:
            score -= 3.0

    # Slight deterministic tie-breaker favoring general consulting core if tied at 0
    if matched_tokens == 0 and profile.get("category_id") == "CAT-01":
        score += 0.5

    return round(score, 2), reasons


def recommend_profiles(
    domain: str,
    *,
    theme: str | None = None,
    slide_role: str | None = None,
    proposal_section: str | None = None,
    top_k: int = 5,
    catalog: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Recommend top-k design profiles for a domain, slide role, or proposal section."""
    if top_k <= 0:
        raise ValueError("top_k must be positive")
    data = catalog if catalog is not None else load_catalog()
    scored: list[tuple[float, str, dict[str, Any], list[str]]] = []

    for profile in data.get("profiles", []):
        score, reasons = _score_profile(
            profile,
            domain,
            theme=theme,
            slide_role=slide_role,
            proposal_section=proposal_section,
        )
        scored.append((score, profile["id"], profile, reasons))

    scored.sort(key=lambda item: (-item[0], item[1]))
    results: list[dict[str, Any]] = []
    for score, pid, profile, reasons in scored[:top_k]:
        results.append(
            {
                "id": pid,
                "name": profile["name"],
                "name_ko": profile["name_ko"],
                "category_id": profile["category_id"],
                "category_name": profile["category_name"],
                "theme": profile["theme"],
                "score": score,
                "match_reasons": reasons,
                "profile": profile,
            }
        )
    return results


def _pick_role_profile(
    candidates: list[dict[str, Any]],
    used_ids: set[str],
    preferred_roles: tuple[str, ...],
    preferred_theme: str | None,
    fallback_id: str,
    data: dict[str, Any],
) -> dict[str, Any]:
    """Select the highest-scoring candidate matching a slide role without repeating IDs."""
    pool = [rec for rec in candidates if rec["profile"]["id"] not in used_ids]
    role_matched = [
        rec
        for rec in pool
        if any(
            role in {r.lower() for r in rec["profile"].get("recommended_slide_roles", [])}
            for role in preferred_roles
        )
    ]
    active_pool = role_matched if role_matched else pool

    ranked: list[tuple[float, str, dict[str, Any]]] = []
    for rec in active_pool:
        prof = rec["profile"]
        pid = prof["id"]
        score = float(rec["score"])
        if preferred_theme and prof.get("theme") == preferred_theme:
            score += 6.0
        ranked.append((score, pid, prof))

    if ranked:
        ranked.sort(key=lambda x: (-x[0], x[1]))
        chosen = ranked[0][2]
        used_ids.add(chosen["id"])
        return chosen

    fb = get_profile(fallback_id, data)
    used_ids.add(fb["id"])
    return fb


def pair_for_proposal(
    domain: str,
    *,
    theme_preference: str | None = None,
    rfp_title: str = "",
    catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Select a diverse 5-role multi-profile suite for an RFP proposal & bid deck.

    Roles returned:
      - cover_divider: Cover, section dividers, and closing keynote
      - executive_strategy: Executive summary, win themes, strategic narrative
      - technical_architecture: System blueprint, cloud/AI/domain architecture
      - data_cost: Quantitative KPIs, benchmarks, cost/ROI & budget analysis
      - program_management: WBS, schedule, governance, compliance & risk
    """
    data = catalog if catalog is not None else load_catalog()
    combined_query = f"{domain} {rfp_title}".strip()
    all_ranked = recommend_profiles(combined_query, top_k=72, catalog=data)

    primary_prof = all_ranked[0]["profile"]
    primary_category = get_category(primary_prof["category_id"], data)

    used_ids: set[str] = set()
    cover_theme = "dark" if theme_preference != "light" else "light"
    content_theme = "light" if theme_preference != "dark" else "dark"

    cover_divider = _pick_role_profile(
        all_ranked,
        used_ids,
        ("cover", "divider", "closing"),
        cover_theme,
        "D10" if cover_theme == "dark" else "D07",
        data,
    )
    executive_strategy = _pick_role_profile(
        all_ranked,
        used_ids,
        ("executive_summary", "strategy", "vision"),
        content_theme,
        "D01",
        data,
    )
    technical_architecture = _pick_role_profile(
        all_ranked,
        used_ids,
        ("architecture", "infrastructure", "system_diagram", "security"),
        theme_preference,
        "D04",
        data,
    )
    data_cost = _pick_role_profile(
        all_ranked,
        used_ids,
        ("data_kpi", "roi_cost", "benchmark", "comparison"),
        content_theme,
        "D05",
        data,
    )
    program_management = _pick_role_profile(
        all_ranked,
        used_ids,
        ("roadmap", "governance", "compliance", "gantt", "table_matrix"),
        content_theme,
        "D09",
        data,
    )

    roles = {
        "cover_divider": cover_divider,
        "executive_strategy": executive_strategy,
        "technical_architecture": technical_architecture,
        "data_cost": data_cost,
        "program_management": program_management,
    }
    profile_ids = {role: prof["id"] for role, prof in roles.items()}
    chart_styles = sorted({prof["visual_grammar"]["chart_style"] for prof in roles.values()})

    return {
        "schema": "apex-proposal-design-pairing-v1",
        "domain": domain,
        "rfp_title": rfp_title,
        "primary_category": {
            "id": primary_category["id"],
            "name": primary_category["name"],
            "name_ko": primary_category["name_ko"],
        },
        "profile_ids": profile_ids,
        "roles": roles,
        "contrast_verified": all(check_profile_contrast(p)["passes_aa"] for p in roles.values()),
        "diversity_summary": {
            "unique_profiles": len(set(profile_ids.values())),
            "themes_used": sorted({p["theme"] for p in roles.values()}),
            "chart_styles": chart_styles,
        },
    }


def _check_middle_dots(text: str, location: str, violations: list[str]) -> None:
    for dot in MIDDLE_DOT_CHARS:
        if dot in text:
            violations.append(f"{location} contains middle dot {dot!r}: {text!r}")


def validate_catalog(
    catalog_path: str | Path | None = None,
    elite_path: str | Path | None = None,
) -> dict[str, Any]:
    """Validate 12-category / 72-profile catalog and elite-design-profiles.json compatibility."""
    errors: list[str] = []
    warnings: list[str] = []
    contrast_failures: list[dict[str, Any]] = []

    catalog = load_catalog(catalog_path)
    categories = catalog.get("categories", [])
    profiles = catalog.get("profiles", [])

    if catalog.get("schema") != SCHEMA_VERSION:
        errors.append(f"Unexpected catalog schema: {catalog.get('schema')!r}")
    if catalog.get("version") != CATALOG_VERSION:
        errors.append(f"Unexpected catalog version: {catalog.get('version')!r}")

    if len(categories) != 12:
        errors.append(f"Expected 12 categories, found {len(categories)}")
    if len(profiles) != 72:
        errors.append(f"Expected 72 profiles, found {len(profiles)}")

    expected_cat_ids = [f"CAT-{i:02d}" for i in range(1, 13)]
    actual_cat_ids = [c.get("id") for c in categories]
    if actual_cat_ids != expected_cat_ids:
        errors.append(f"Category IDs mismatch: {actual_cat_ids}")

    cat_map = {c.get("id"): c for c in categories}
    expected_prof_ids = [f"D{i:02d}" for i in range(1, 73)]
    actual_prof_ids = [p.get("id") for p in profiles]
    if actual_prof_ids != expected_prof_ids:
        errors.append(f"Profile IDs must be contiguous D01..D72, found mismatch")

    seen_ids: set[str] = set()
    assigned_from_cats: list[str] = []
    for cat in categories:
        _check_middle_dots(cat.get("name_ko", ""), f"category {cat.get('id')} name_ko", errors)
        assigned_from_cats.extend(cat.get("profile_ids", []))
    if sorted(assigned_from_cats) != expected_prof_ids:
        errors.append("Category profile_ids do not partition D01..D72 cleanly")

    for profile in profiles:
        pid = profile.get("id", "<missing>")
        if pid in seen_ids:
            errors.append(f"Duplicate profile ID: {pid}")
        seen_ids.add(pid)

        for req_key in REQUIRED_PROFILE_KEYS:
            if req_key not in profile:
                errors.append(f"{pid}: missing required key {req_key!r}")

        if profile.get("theme") not in ("light", "dark"):
            errors.append(f"{pid}: invalid theme {profile.get('theme')!r}")

        cid = profile.get("category_id")
        if cid not in cat_map:
            errors.append(f"{pid}: unknown category_id {cid!r}")
        else:
            if profile.get("category_name") != cat_map[cid].get("name"):
                errors.append(f"{pid}: category_name mismatch")
            if profile.get("category_name_ko") != cat_map[cid].get("name_ko"):
                errors.append(f"{pid}: category_name_ko mismatch")

        for list_key in ("target_domains", "recommended_slide_roles", "proposal_sections", "source_lineage"):
            val = profile.get(list_key)
            if not isinstance(val, list) or not val:
                errors.append(f"{pid}: {list_key} must be a non-empty list")

        palette = profile.get("palette", {})
        for pk in PALETTE_KEYS:
            if pk not in palette:
                errors.append(f"{pid}: palette missing {pk!r}")
            elif not is_valid_hex(palette[pk]):
                errors.append(f"{pid}: palette[{pk!r}] invalid hex {palette[pk]!r}")

        contrast = check_profile_contrast(profile)
        if not contrast["passes_aa"]:
            contrast_failures.append(contrast)
            errors.append(f"{pid}: WCAG AA contrast failure: {contrast['failures']}")

        vg = profile.get("visual_grammar", {})
        for gk in REQUIRED_GRAMMAR_KEYS:
            if gk not in vg:
                errors.append(f"{pid}: visual_grammar missing {gk!r}")
        if vg.get("chart_style") not in FLINT_CHART_THEMES:
            warnings.append(f"{pid}: chart_style {vg.get('chart_style')!r} outside Flint 14 themes")

        # Middle dot check (preserve original D01-D10 intent/composition verbatim)
        is_legacy_core = pid in {f"D{i:02d}" for i in range(1, 11)}
        _check_middle_dots(profile.get("name_ko", ""), f"{pid}.name_ko", errors)
        _check_middle_dots(profile.get("category_name_ko", ""), f"{pid}.category_name_ko", errors)
        if not is_legacy_core:
            _check_middle_dots(profile.get("intent", ""), f"{pid}.intent", errors)
            _check_middle_dots(profile.get("composition", ""), f"{pid}.composition", errors)
        for item in vg.get("dos", []) + vg.get("donts", []):
            _check_middle_dots(item, f"{pid}.visual_grammar", errors)

    # Validate elite-design-profiles.json backward compatibility
    e_path = Path(elite_path) if elite_path is not None else DEFAULT_ELITE_PATH
    if e_path.exists():
        elite = json.loads(e_path.read_text(encoding="utf-8"))
        for key in ("status", "palette", "canvas", "fonts", "profiles", "schema", "version", "categories"):
            if key not in elite:
                errors.append(f"elite-design-profiles.json missing top-level key {key!r}")
        if elite.get("version") != CATALOG_VERSION:
            errors.append(f"elite-design-profiles.json version mismatch: {elite.get('version')!r}")
        if len(elite.get("profiles", [])) != 72:
            errors.append(f"elite-design-profiles.json must contain 72 profiles, found {len(elite.get('profiles', []))}")
        if len(elite.get("categories", [])) != 12:
            errors.append(f"elite-design-profiles.json must contain 12 categories")
    else:
        errors.append(f"Missing elite-design-profiles.json at {e_path}")

    return {
        "valid": len(errors) == 0,
        "schema": SCHEMA_VERSION,
        "version": CATALOG_VERSION,
        "category_count": len(categories),
        "profile_count": len(profiles),
        "contrast_checked": len(profiles),
        "contrast_failures": contrast_failures,
        "errors": errors,
        "warnings": warnings,
    }


def export_design_md(profile_id: str, catalog: dict[str, Any] | None = None) -> str:
    """Export a single profile as a structured DESIGN.md specification."""
    profile = get_profile(profile_id, catalog)
    pal = profile["palette"]
    typo = profile["typography"]
    vg = profile["visual_grammar"]
    contrast = check_profile_contrast(profile)

    lines = [
        f"# DESIGN.md - {profile['id']} {profile['name']} ({profile['name_ko']})",
        "",
        f"- **Category**: `{profile['category_id']}` {profile['category_name']} ({profile['category_name_ko']})",
        f"- **Theme Mode**: `{profile['theme']}`",
        f"- **Intent**: {profile['intent']}",
        f"- **Composition**: {profile['composition']}",
        f"- **Flint Chart Style**: `{vg['chart_style']}`",
        "",
        "## Color Tokens & WCAG 2.1 Verification",
        "",
        "| Token | Hex | Role |",
        "| --- | --- | --- |",
        f"| `bg` | `{pal['bg']}` | Slide canvas background |",
        f"| `surface` | `{pal['surface']}` | Card and panel fill |",
        f"| `ink` | `{pal['ink']}` | Primary heading and body text |",
        f"| `muted` | `{pal['muted']}` | Secondary labels and captions |",
        f"| `line` | `{pal['line']}` | Hairlines, grid rules, borders |",
        f"| `accent` | `{pal['accent']}` | Primary signal and chart series 1 |",
        f"| `accent_secondary` | `{pal['accent_secondary']}` | Secondary signal and chart series 2 |",
        f"| `highlight` | `{pal['highlight']}` | Alert, milestone, or focal highlight |",
        "",
        f"- `ink` on `bg`: **{contrast['ratios'].get('ink_on_bg', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `ink` on `surface`: **{contrast['ratios'].get('ink_on_surface', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `muted` on `bg`: **{contrast['ratios'].get('muted_on_bg', 0):.2f}:1**",
        f"- `muted` on `surface`: **{contrast['ratios'].get('muted_on_surface', 0):.2f}:1**",
        "",
        "## Typography & Grid",
        "",
        f"- **Heading Font**: {typo['heading_font']} ({typo['title_pt']}pt / {typo['heading_weight']})",
        f"- **Body Font**: {typo['body_font']} ({typo['body_pt']}pt)",
        f"- **Mono Font**: {typo['mono_font']} ({typo['caption_pt']}pt)",
        f"- **Grid Columns**: {vg['grid_columns']} columns",
        f"- **Elevation**: `{vg['elevation']}`",
        f"- **Border Style**: `{vg['border_style']}`",
        "",
        "## Recommended Slide Roles & Proposal Sections",
        "",
        f"- **Slide Roles**: {', '.join(profile['recommended_slide_roles'])}",
        f"- **Proposal Sections**: {', '.join(profile['proposal_sections'])}",
        f"- **Target Domains**: {', '.join(profile['target_domains'])}",
        "",
        "## Visual Rules",
        "",
        "### Do",
        *[f"- {item}" for item in vg["dos"]],
        "",
        "### Don't",
        *[f"- {item}" for item in vg["donts"]],
        "",
        "## Source Lineage",
        "",
        *[f"- `{src}`" for src in profile["source_lineage"]],
        "",
    ]
    return "\n".join(lines)


def export_studio_theme(profile_id: str, catalog: dict[str, Any] | None = None) -> dict[str, Any]:
    """Export a palette dictionary directly compatible with studio_theme.load_palette()."""
    profile = get_profile(profile_id, catalog)
    pal = profile["palette"]
    return {
        "bg": pal["bg"],
        "ink": pal["ink"],
        "muted": pal["muted"],
        "line": pal["line"],
        "accent": pal["accent"],
        "alt": pal["accent_secondary"],
        "soft": pal["surface"],
        "hot": pal["highlight"],
        "profile_id": profile["id"],
        "name": profile["name"],
        "name_ko": profile["name_ko"],
        "category_id": profile["category_id"],
        "theme": profile["theme"],
        "chart_style": profile["visual_grammar"]["chart_style"],
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="apex83_design_profiles.py",
        description="APEX V6.1.0 12-Category / 72-Profile Design Matrix CLI",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list", help="List design profiles with optional filters")
    p_list.add_argument("--category", help="Filter by category ID (CAT-01..CAT-12) or name")
    p_list.add_argument("--theme", choices=("light", "dark"), help="Filter by theme mode")
    p_list.add_argument("--query", help="Search text across domains, names, and intent")
    p_list.add_argument("--json", action="store_true", help="Output JSON")

    p_cats = sub.add_parser("categories", help="List all 12 topic categories")
    p_cats.add_argument("--json", action="store_true", help="Output JSON")

    p_show = sub.add_parser("show", help="Show full detail for a profile (D01..D72)")
    p_show.add_argument("profile_id", help="Profile ID (e.g., D01, D23)")
    p_show.add_argument("--json", action="store_true", help="Output JSON")

    p_rec = sub.add_parser("recommend", help="Recommend profiles for a target domain")
    p_rec.add_argument("domain", help="Domain or topic query (e.g., 'public cloud AI')")
    p_rec.add_argument("--theme", choices=("light", "dark"), help="Preferred theme mode")
    p_rec.add_argument("--role", help="Preferred slide role (e.g., architecture, cover)")
    p_rec.add_argument("--section", help="Preferred proposal section")
    p_rec.add_argument("--top-k", type=int, default=5, help="Number of profiles to return")
    p_rec.add_argument("--json", action="store_true", help="Output JSON")

    p_pair = sub.add_parser("pair-for-proposal", help="Select a 5-role profile suite for a proposal")
    p_pair.add_argument("domain", help="Target domain or industry")
    p_pair.add_argument("--theme", choices=("light", "dark"), help="Theme preference")
    p_pair.add_argument("--rfp-title", default="", help="Optional RFP project title")
    p_pair.add_argument("--json", action="store_true", help="Output JSON")

    p_val = sub.add_parser("validate", help="Validate 12 categories, 72 profiles, WCAG AA, and compatibility")
    p_val.add_argument("--catalog", type=Path, help="Optional path to design-profiles-catalog.json")
    p_val.add_argument("--elite", type=Path, help="Optional path to elite-design-profiles.json")
    p_val.add_argument("--json", action="store_true", help="Output JSON")

    p_dmd = sub.add_parser("export-design-md", help="Export a profile as DESIGN.md")
    p_dmd.add_argument("profile_id", help="Profile ID (D01..D72)")
    p_dmd.add_argument("--output", type=Path, help="Write output to file (LF, UTF-8)")

    p_st = sub.add_parser("export-studio-theme", help="Export a studio_theme.py-compatible palette JSON")
    p_st.add_argument("profile_id", help="Profile ID (D01..D72)")
    p_st.add_argument("--output", type=Path, help="Write output JSON to file (LF, UTF-8)")

    return parser


def _write_output(text: str, output_path: Path | None) -> None:
    if output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(text.rstrip("\n") + "\n", encoding="utf-8", newline="\n")
    else:
        print(text)


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        return _dispatch_cli(args)
    except (KeyError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


def _dispatch_cli(args: argparse.Namespace) -> int:
    if args.command == "categories":
        cats = list_categories()
        if args.json:
            print(json.dumps(cats, ensure_ascii=False, indent=2))
        else:
            for c in cats:
                print(f"{c['id']} | {c['name']} ({c['name_ko']}) | {len(c['profile_ids'])} profiles")
        return 0

    if args.command == "list":
        profs = list_profiles(category=args.category, theme=args.theme, query=args.query)
        if args.json:
            print(json.dumps(profs, ensure_ascii=False, indent=2))
        else:
            for p in profs:
                print(f"{p['id']} [{p['category_id']}] ({p['theme']}) {p['name']} / {p['name_ko']}")
            print(f"Total: {len(profs)} profiles")
        return 0

    if args.command == "show":
        prof = get_profile(args.profile_id)
        contrast = check_profile_contrast(prof)
        if args.json:
            print(json.dumps({"profile": prof, "contrast": contrast}, ensure_ascii=False, indent=2))
        else:
            print(f"{prof['id']} - {prof['name']} ({prof['name_ko']})")
            print(f"Category: {prof['category_id']} {prof['category_name']} | Theme: {prof['theme']}")
            print(f"Intent: {prof['intent']}")
            print(f"Composition: {prof['composition']}")
            print(f"Contrast: {contrast['ratios']} (AA={contrast['passes_aa']})")
        return 0

    if args.command == "recommend":
        recs = recommend_profiles(
            args.domain,
            theme=args.theme,
            slide_role=args.role,
            proposal_section=args.section,
            top_k=args.top_k,
        )
        if args.json:
            print(json.dumps(recs, ensure_ascii=False, indent=2))
        else:
            for idx, r in enumerate(recs, 1):
                print(f"{idx}. {r['id']} [{r['category_id']}] ({r['theme']}) {r['name']} - score={r['score']}")
        return 0

    if args.command == "pair-for-proposal":
        paired = pair_for_proposal(
            args.domain,
            theme_preference=args.theme,
            rfp_title=args.rfp_title,
        )
        if args.json:
            print(json.dumps(paired, ensure_ascii=False, indent=2))
        else:
            print(f"Primary Category: {paired['primary_category']['id']} {paired['primary_category']['name']}")
            for role, pid in paired["profile_ids"].items():
                prof = paired["roles"][role]
                print(f"  - {role}: {pid} ({prof['name']} / {prof['theme']})")
        return 0

    if args.command == "validate":
        report = validate_catalog(catalog_path=args.catalog, elite_path=args.elite)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if report["valid"] else 1

    if args.command == "export-design-md":
        md = export_design_md(args.profile_id)
        _write_output(md, args.output)
        return 0

    if args.command == "export-studio-theme":
        theme_obj = export_studio_theme(args.profile_id)
        _write_output(json.dumps(theme_obj, ensure_ascii=False, indent=2), args.output)
        return 0

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
