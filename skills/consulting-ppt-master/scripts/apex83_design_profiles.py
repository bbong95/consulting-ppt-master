#!/usr/bin/env python3
"""Topic-categorized 12-category / 72-profile Design Matrix API & CLI (APEX V7.0.0).

100% offline, deterministic, zero network calls.
Provides catalog loading, WCAG 2.1 contrast calculation & verification,
domain-aware profile recommendation, multi-profile proposal deck pairing,
render spec resolution, offline HTML/PPTX showcase generation,
DESIGN.md export, and studio_theme.py-compatible palette export.
"""

from __future__ import annotations

import argparse
import html
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "apex-design-profiles-v70"
CATALOG_VERSION = "7.0.0"

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent
DEFAULT_CATALOG_PATH = SKILL_ROOT / "references" / "design-profiles-catalog.json"
V71_CATALOG_PATH = SKILL_ROOT / "references" / "design-profiles-catalog-v71.json"
DEFAULT_ELITE_PATH = SKILL_ROOT / "references" / "elite-design-profiles.json"
DEFAULT_PATTERNS_PATH = SKILL_ROOT / "references" / "visual-patterns.json"

PALETTE_KEYS: tuple[str, ...] = (
    "bg",
    "surface",
    "ink",
    "muted",
    "line",
    "accent",
    "accent_secondary",
    "highlight",
    "on_accent",
    "on_highlight",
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
    "recommended_patterns",
    "proposal_sections",
    "palette",
    "typography",
    "visual_grammar",
    "visual_dna",
    "source_lineage",
)

REQUIRED_VISUAL_DNA_KEYS: tuple[str, ...] = (
    "chrome_style",
    "header_layout",
    "card_style",
    "corner_radius_pt",
    "border_width_pt",
    "accent_motif",
    "grid_system",
    "bg_motif",
)

REQUIRED_TYPOGRAPHY_KEYS: tuple[str, ...] = (
    "heading_font",
    "body_font",
    "mono_font",
    "title_weight",
    "tracking",
)

DIVERSITY_THRESHOLDS: dict[str, int] = {
    "unique_bg_colors": 55,
    "unique_accent_colors": 55,
    "unique_chrome_styles": 12,
    "unique_grid_systems": 6,
    "unique_elevation_styles": 8,
    "unique_font_pairings": 8,
}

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
CVD_MIN_DELTA_E = 15.0
MIDDLE_DOT_CHARS = ("\u00b7", "\u318d", "\u30fb")
_HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")

# Machado et al. (2009) severity=1.0 linear-sRGB CVD simulation matrices
_DEUTERANOPIA_MATRIX: tuple[tuple[float, float, float], ...] = (
    (0.367322, 0.860646, -0.227968),
    (0.280085, 0.672501, 0.047413),
    (-0.011820, 0.042940, 0.968881),
)
_PROTANOPIA_MATRIX: tuple[tuple[float, float, float], ...] = (
    (0.152286, 1.052583, -0.204868),
    (0.114503, 0.786281, 0.099216),
    (-0.003882, -0.048116, 1.051998),
)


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


def safe_text_color(
    bg_hex: str,
    preferred_fg: str | None = None,
    min_ratio: float = WCAG_AA_NORMAL_TEXT,
) -> str:
    """Return a #RRGGBB foreground color meeting WCAG contrast >= min_ratio on bg_hex."""
    bg = normalize_hex(bg_hex)
    if preferred_fg is not None and str(preferred_fg).strip():
        pref = normalize_hex(preferred_fg)
        if contrast_ratio(pref, bg) >= min_ratio:
            return pref

    white_ratio = contrast_ratio("#FFFFFF", bg)
    dark_ink = "#0B1220"
    dark_ratio = contrast_ratio(dark_ink, bg)

    if white_ratio >= min_ratio and white_ratio >= dark_ratio:
        return "#FFFFFF"
    if dark_ratio >= min_ratio and dark_ratio >= white_ratio:
        return dark_ink
    if white_ratio >= min_ratio:
        return "#FFFFFF"
    if dark_ratio >= min_ratio:
        return dark_ink

    black_ratio = contrast_ratio("#000000", bg)
    if black_ratio >= min_ratio:
        return "#000000"
    return "#FFFFFF" if white_ratio >= black_ratio else "#000000"


def _hex_to_linear_rgb(color: str) -> tuple[float, float, float]:
    r, g, b = hex_to_rgb(color)
    return _srgb_channel_to_linear(r), _srgb_channel_to_linear(g), _srgb_channel_to_linear(b)


def _simulate_cvd_linear(
    lin_rgb: tuple[float, float, float],
    matrix: tuple[tuple[float, float, float], ...],
) -> tuple[float, float, float]:
    return tuple(
        max(0.0, min(1.0, row[0] * lin_rgb[0] + row[1] * lin_rgb[1] + row[2] * lin_rgb[2]))
        for row in matrix
    )  # type: ignore[return-value]


def _linear_rgb_to_lab(lin_rgb: tuple[float, float, float]) -> tuple[float, float, float]:
    r, g, b = (max(0.0, min(1.0, c)) for c in lin_rgb)
    x = (0.4124564 * r + 0.3575761 * g + 0.1804375 * b) / 0.95047
    y = (0.2126729 * r + 0.7151522 * g + 0.0721750 * b) / 1.00000
    z = (0.0193339 * r + 0.1191920 * g + 0.9503041 * b) / 1.08883

    def _f(t: float) -> float:
        return t ** (1.0 / 3.0) if t > 0.008856 else 7.787 * t + 16.0 / 116.0

    fx, fy, fz = _f(x), _f(y), _f(z)
    return (116.0 * fy - 16.0, 500.0 * (fx - fy), 200.0 * (fy - fz))


def cvd_delta_e(color1: str, color2: str, mode: str = "deuteranopia") -> float:
    """Compute CIELAB Delta-E perceptual distance between two colors under CVD simulation."""
    mat = _DEUTERANOPIA_MATRIX if mode == "deuteranopia" else _PROTANOPIA_MATRIX
    lab1 = _linear_rgb_to_lab(_simulate_cvd_linear(_hex_to_linear_rgb(color1), mat))
    lab2 = _linear_rgb_to_lab(_simulate_cvd_linear(_hex_to_linear_rgb(color2), mat))
    return math.sqrt(sum((a - b) ** 2 for a, b in zip(lab1, lab2)))


def check_profile_cvd(
    profile: dict[str, Any],
    min_delta_e: float = CVD_MIN_DELTA_E,
) -> dict[str, Any]:
    """Verify perceptual separation of accent, accent_secondary, and highlight under CVD."""
    palette = profile.get("palette", {})
    acc = palette.get("accent", "")
    sec = palette.get("accent_secondary", "")
    hi = palette.get("highlight", "")
    failures: list[str] = []
    modes: dict[str, Any] = {}

    if not (is_valid_hex(acc) and is_valid_hex(sec) and is_valid_hex(hi)):
        return {
            "passes_cvd": False,
            "min_delta_e": 0.0,
            "modes": {},
            "failures": ["cvd: missing or invalid accent/accent_secondary/highlight hex"],
        }

    overall_min = float("inf")
    for mode in ("deuteranopia", "protanopia"):
        pairs = {
            "accent_vs_secondary": round(cvd_delta_e(acc, sec, mode), 2),
            "accent_vs_highlight": round(cvd_delta_e(acc, hi, mode), 2),
            "secondary_vs_highlight": round(cvd_delta_e(sec, hi, mode), 2),
        }
        mode_min = min(pairs.values())
        overall_min = min(overall_min, mode_min)
        mode_passes = mode_min >= min_delta_e
        modes[mode] = {
            "pairs": pairs,
            "min_delta_e": mode_min,
            "passes": mode_passes,
        }
        for pname, val in pairs.items():
            if val < min_delta_e:
                failures.append(f"{mode}.{pname}: {val:.2f} < {min_delta_e:.1f}")

    return {
        "passes_cvd": len(failures) == 0,
        "min_delta_e": round(overall_min, 2) if overall_min != float("inf") else 0.0,
        "modes": modes,
        "failures": failures,
    }


def check_profile_contrast(profile: dict[str, Any]) -> dict[str, Any]:
    """Check WCAG 2.1 AA contrast ratios and CVD perceptual separation for a profile palette."""
    palette = profile.get("palette", {})
    ratios: dict[str, float] = {}
    failures: list[str] = []

    required_pairs: tuple[tuple[str, str], ...] = (
        ("ink", "bg"),
        ("ink", "surface"),
        ("muted", "bg"),
        ("muted", "surface"),
        ("on_accent", "accent"),
        ("on_highlight", "highlight"),
        ("accent", "bg"),
        ("accent", "surface"),
    )

    for fg_key, bg_key in required_pairs:
        fg_val = palette.get(fg_key, "")
        bg_val = palette.get(bg_key, "")
        pair_name = f"{fg_key}_on_{bg_key}"
        if not is_valid_hex(fg_val) or not is_valid_hex(bg_val):
            failures.append(f"{pair_name}: missing or invalid hex ({fg_val!r} on {bg_val!r})")
            continue
        raw_ratio = contrast_ratio(fg_val, bg_val)
        ratios[pair_name] = round(raw_ratio, 2)
        if raw_ratio < WCAG_AA_NORMAL_TEXT:
            failures.append(f"{pair_name}: {raw_ratio:.2f} < {WCAG_AA_NORMAL_TEXT:.1f}")

    cvd = check_profile_cvd(profile)

    return {
        "profile_id": profile.get("id", ""),
        "ratios": ratios,
        "passes_aa": len(failures) == 0,
        "failures": failures,
        "cvd": cvd,
        "passes_cvd": cvd["passes_cvd"],
    }


def load_catalog(catalog_path: str | Path | None = None, *, include_v71: bool = False) -> dict[str, Any]:
    """Load the 12-category/72-profile V7.0 catalog or opt-in 24-category/144-profile V7.1 catalog."""
    if catalog_path is not None:
        path = Path(catalog_path)
    elif include_v71 and V71_CATALOG_PATH.is_file():
        path = V71_CATALOG_PATH
    else:
        path = DEFAULT_CATALOG_PATH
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


def _load_valid_pattern_ids(patterns_path: Path | None = None) -> set[str]:
    p_path = patterns_path if patterns_path is not None else DEFAULT_PATTERNS_PATH
    if p_path.exists():
        data = json.loads(p_path.read_text(encoding="utf-8"))
        ids = {str(item.get("id", "")).strip() for item in data.get("patterns", []) if item.get("id")}
        if ids:
            return ids
    return {f"P{i:02d}" for i in range(1, 61)}


def validate_catalog(
    catalog_path: str | Path | None = None,
    elite_path: str | Path | None = None,
) -> dict[str, Any]:
    """Validate 12-category / 72-profile catalog, Visual DNA diversity, WCAG AA + CVD, and compatibility."""
    errors: list[str] = []
    warnings: list[str] = []
    contrast_failures: list[dict[str, Any]] = []
    cvd_failures: list[dict[str, Any]] = []

    catalog = load_catalog(catalog_path)
    categories = catalog.get("categories", [])
    profiles = catalog.get("profiles", [])
    valid_patterns = _load_valid_pattern_ids()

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
        errors.append("Profile IDs must be contiguous D01..D72, found mismatch")

    seen_ids: set[str] = set()
    assigned_from_cats: list[str] = []
    for cat in categories:
        _check_middle_dots(cat.get("name_ko", ""), f"category {cat.get('id')} name_ko", errors)
        assigned_from_cats.extend(cat.get("profile_ids", []))
    if sorted(assigned_from_cats) != expected_prof_ids:
        errors.append("Category profile_ids do not partition D01..D72 cleanly")

    bg_set: set[str] = set()
    accent_set: set[str] = set()
    chrome_set: set[str] = set()
    grid_sys_set: set[str] = set()
    grid_col_set: set[int] = set()
    elevation_set: set[str] = set()
    font_pairing_set: set[tuple[str, str, str]] = set()
    seen_bg_acc_chrome: set[tuple[str, str, str]] = set()
    duplicate_bg_acc_chrome_count = 0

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

        for list_key in (
            "target_domains",
            "recommended_slide_roles",
            "recommended_patterns",
            "proposal_sections",
            "source_lineage",
        ):
            val = profile.get(list_key)
            if not isinstance(val, list) or not val:
                errors.append(f"{pid}: {list_key} must be a non-empty list")

        rec_pats = profile.get("recommended_patterns", [])
        if isinstance(rec_pats, list):
            if not (3 <= len(rec_pats) <= 6):
                errors.append(f"{pid}: recommended_patterns must contain 3 to 6 items, found {len(rec_pats)}")
            if len(set(rec_pats)) != len(rec_pats):
                errors.append(f"{pid}: recommended_patterns contains duplicates: {rec_pats}")
            for pat_id in rec_pats:
                if pat_id not in valid_patterns:
                    errors.append(f"{pid}: unknown pattern ID in recommended_patterns: {pat_id!r}")

        palette = profile.get("palette", {})
        for pk in PALETTE_KEYS:
            if pk not in palette:
                errors.append(f"{pid}: palette missing {pk!r}")
            elif not is_valid_hex(palette[pk]):
                errors.append(f"{pid}: palette[{pk!r}] invalid hex {palette[pk]!r}")

        if is_valid_hex(palette.get("bg")):
            bg_set.add(normalize_hex(palette["bg"]))
        if is_valid_hex(palette.get("accent")):
            accent_set.add(normalize_hex(palette["accent"]))

        contrast = check_profile_contrast(profile)
        if not contrast["passes_aa"]:
            contrast_failures.append(contrast)
            errors.append(f"{pid}: WCAG AA contrast failure: {contrast['failures']}")
        if not contrast["passes_cvd"]:
            cvd_failures.append({"profile_id": pid, **contrast["cvd"]})
            errors.append(f"{pid}: CVD perceptual separation failure: {contrast['cvd']['failures']}")

        typo = profile.get("typography", {})
        if not isinstance(typo, dict):
            errors.append(f"{pid}: typography must be a dict")
        else:
            for tk in REQUIRED_TYPOGRAPHY_KEYS:
                tval = typo.get(tk)
                if not isinstance(tval, str) or not tval.strip():
                    errors.append(f"{pid}: typography missing or empty {tk!r}")
            hf = str(typo.get("heading_font") or "")
            bf = str(typo.get("body_font") or "")
            mf = str(typo.get("mono_font") or "")
            if "pretendard" not in hf.lower() or "pretendard" not in bf.lower():
                errors.append(f"{pid}: typography heading_font and body_font must include Pretendard CJK support")
            if hf and bf and mf:
                font_pairing_set.add((hf, bf, mf))

        vg = profile.get("visual_grammar", {})
        for gk in REQUIRED_GRAMMAR_KEYS:
            if gk not in vg:
                errors.append(f"{pid}: visual_grammar missing {gk!r}")
        if vg.get("chart_style") not in FLINT_CHART_THEMES:
            warnings.append(f"{pid}: chart_style {vg.get('chart_style')!r} outside Flint 14 themes")
        if isinstance(vg.get("grid_columns"), int):
            grid_col_set.add(vg["grid_columns"])
        if isinstance(vg.get("elevation"), str) and vg["elevation"].strip():
            elevation_set.add(vg["elevation"].strip())

        vdna = profile.get("visual_dna", {})
        if not isinstance(vdna, dict):
            errors.append(f"{pid}: visual_dna must be a dict")
        else:
            for dk in REQUIRED_VISUAL_DNA_KEYS:
                if dk not in vdna:
                    errors.append(f"{pid}: visual_dna missing {dk!r}")
            for str_k in ("chrome_style", "header_layout", "card_style", "accent_motif", "grid_system", "bg_motif"):
                if not isinstance(vdna.get(str_k), str) or not str(vdna.get(str_k)).strip():
                    errors.append(f"{pid}: visual_dna[{str_k!r}] must be a non-empty string")
            rad = vdna.get("corner_radius_pt")
            if not isinstance(rad, int) or isinstance(rad, bool) or rad < 0:
                errors.append(f"{pid}: visual_dna.corner_radius_pt must be int >= 0, got {rad!r}")
            bw = vdna.get("border_width_pt")
            if not isinstance(bw, (int, float)) or isinstance(bw, bool) or bw <= 0:
                errors.append(f"{pid}: visual_dna.border_width_pt must be > 0, got {bw!r}")

            chrome = str(vdna.get("chrome_style", "")).strip()
            gsys = str(vdna.get("grid_system", "")).strip()
            if chrome:
                chrome_set.add(chrome)
            if gsys:
                grid_sys_set.add(gsys)
            if is_valid_hex(palette.get("bg")) and is_valid_hex(palette.get("accent")) and chrome:
                sig = (normalize_hex(palette["bg"]), normalize_hex(palette["accent"]), chrome)
                if sig in seen_bg_acc_chrome:
                    duplicate_bg_acc_chrome_count += 1
                    errors.append(f"{pid}: duplicate (bg, accent, chrome_style) signature {sig}")
                seen_bg_acc_chrome.add(sig)

        # Middle dot check (preserve original D01-D10 intent/composition verbatim)
        is_legacy_core = pid in {f"D{i:02d}" for i in range(1, 11)}
        _check_middle_dots(profile.get("name_ko", ""), f"{pid}.name_ko", errors)
        _check_middle_dots(profile.get("category_name_ko", ""), f"{pid}.category_name_ko", errors)
        if not is_legacy_core:
            _check_middle_dots(profile.get("intent", ""), f"{pid}.intent", errors)
            _check_middle_dots(profile.get("composition", ""), f"{pid}.composition", errors)
        for item in vg.get("dos", []) + vg.get("donts", []):
            _check_middle_dots(item, f"{pid}.visual_grammar", errors)

    diversity_metrics = {
        "unique_bg_colors": len(bg_set),
        "unique_accent_colors": len(accent_set),
        "unique_chrome_styles": len(chrome_set),
        "unique_grid_systems": len(grid_sys_set),
        "unique_grid_columns": len(grid_col_set),
        "unique_elevation_styles": len(elevation_set),
        "unique_font_pairings": len(font_pairing_set),
        "duplicate_bg_accent_chrome_count": duplicate_bg_acc_chrome_count,
        "thresholds": dict(DIVERSITY_THRESHOLDS),
    }

    for metric_key, min_val in DIVERSITY_THRESHOLDS.items():
        actual_val = int(diversity_metrics[metric_key])
        if actual_val < min_val:
            errors.append(f"Diversity threshold failed: {metric_key}={actual_val} < {min_val}")

    # Validate elite-design-profiles.json backward compatibility
    e_path = Path(elite_path) if elite_path is not None else DEFAULT_ELITE_PATH
    if e_path.exists():
        elite = json.loads(e_path.read_text(encoding="utf-8"))
        for key in ("status", "palette", "canvas", "fonts", "profiles", "schema", "version", "categories"):
            if key not in elite:
                errors.append(f"elite-design-profiles.json missing top-level key {key!r}")
        if elite.get("schema") != SCHEMA_VERSION:
            errors.append(f"elite-design-profiles.json schema mismatch: {elite.get('schema')!r}")
        if elite.get("version") != CATALOG_VERSION:
            errors.append(f"elite-design-profiles.json version mismatch: {elite.get('version')!r}")
        if len(elite.get("profiles", [])) != 72:
            errors.append(f"elite-design-profiles.json must contain 72 profiles, found {len(elite.get('profiles', []))}")
        if len(elite.get("categories", [])) != 12:
            errors.append("elite-design-profiles.json must contain 12 categories")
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
        "cvd_failures": cvd_failures,
        "diversity_metrics": diversity_metrics,
        "errors": errors,
        "warnings": warnings,
    }


def export_design_md(profile_id: str, catalog: dict[str, Any] | None = None) -> str:
    """Export a single profile as a structured DESIGN.md specification."""
    profile = get_profile(profile_id, catalog)
    pal = profile["palette"]
    typo = profile["typography"]
    vg = profile["visual_grammar"]
    vdna = profile.get("visual_dna", {})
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
        f"| `on_accent` | `{pal.get('on_accent', safe_text_color(pal['accent']))}` | Foreground text on accent fills |",
        f"| `on_highlight` | `{pal.get('on_highlight', safe_text_color(pal['highlight']))}` | Foreground text on highlight fills |",
        "",
        f"- `ink` on `bg`: **{contrast['ratios'].get('ink_on_bg', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `ink` on `surface`: **{contrast['ratios'].get('ink_on_surface', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `muted` on `bg`: **{contrast['ratios'].get('muted_on_bg', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `muted` on `surface`: **{contrast['ratios'].get('muted_on_surface', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `on_accent` on `accent`: **{contrast['ratios'].get('on_accent_on_accent', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `on_highlight` on `highlight`: **{contrast['ratios'].get('on_highlight_on_highlight', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `accent` on `bg`: **{contrast['ratios'].get('accent_on_bg', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- `accent` on `surface`: **{contrast['ratios'].get('accent_on_surface', 0):.2f}:1** (WCAG AA >= 4.5:1)",
        f"- CVD Separation (Deuteranopia / Protanopia): **{'PASS' if contrast.get('passes_cvd') else 'FAIL'}** (min Delta-E = {contrast.get('cvd', {}).get('min_delta_e', 0):.1f})",
        "",
        "## Typography, Grid & Visual DNA",
        "",
        f"- **Heading Font**: {typo['heading_font']} ({typo['title_pt']}pt / {typo.get('title_weight', typo['heading_weight'])} / tracking {typo['tracking']})",
        f"- **Body Font**: {typo['body_font']} ({typo['body_pt']}pt)",
        f"- **Mono Font**: {typo['mono_font']} ({typo['caption_pt']}pt)",
        f"- **Grid Columns**: {vg['grid_columns']} columns (`{vdna.get('grid_system', '12-col')}`)",
        f"- **Elevation**: `{vg['elevation']}`",
        f"- **Border Style**: `{vg['border_style']}`",
        f"- **Chrome Style**: `{vdna.get('chrome_style', 'editorial_bar')}` | **Header Layout**: `{vdna.get('header_layout', 'left-accent-bar')}`",
        f"- **Card Style**: `{vdna.get('card_style', 'clean-hairline')}` | **Radius**: `{vdna.get('corner_radius_pt', 2)}pt` | **Border**: `{vdna.get('border_width_pt', 1.0)}pt`",
        f"- **Accent Motif**: `{vdna.get('accent_motif', 'vertical-rule')}` | **BG Motif**: `{vdna.get('bg_motif', 'clean-canvas')}`",
        "",
        "## Recommended Slide Roles & Proposal Sections",
        "",
        f"- **Slide Roles**: {', '.join(profile['recommended_slide_roles'])}",
        f"- **Recommended Patterns**: {', '.join(profile.get('recommended_patterns', []))}",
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


def resolve_profile_render_spec(
    profile_id: str,
    catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Resolve complete render specification for a profile (palette, typography, patterns, chart colors)."""
    profile = get_profile(profile_id, catalog)
    raw_pal = profile["palette"]
    palette = {k: normalize_hex(v) for k, v in raw_pal.items()}
    if "on_accent" not in palette:
        palette["on_accent"] = safe_text_color(palette["accent"])
    if "on_highlight" not in palette:
        palette["on_highlight"] = safe_text_color(palette["highlight"])

    series_candidates = [
        palette["accent"],
        palette["accent_secondary"],
        palette["highlight"],
        palette["muted"],
        palette["ink"],
    ]
    chart_series_colors: list[str] = []
    for color_hex in series_candidates:
        if color_hex not in chart_series_colors:
            chart_series_colors.append(color_hex)

    return {
        "profile_id": profile["id"],
        "name": profile["name"],
        "name_ko": profile["name_ko"],
        "category_id": profile["category_id"],
        "category_name": profile["category_name"],
        "theme": profile["theme"],
        "intent": profile["intent"],
        "composition": profile["composition"],
        "palette": palette,
        "typography": dict(profile["typography"]),
        "visual_grammar": dict(profile["visual_grammar"]),
        "visual_dna": dict(profile.get("visual_dna", {})),
        "recommended_patterns": list(profile.get("recommended_patterns", [])),
        "chart_series_colors": chart_series_colors,
        "contrast": check_profile_contrast({**profile, "palette": palette}),
    }


def build_profile_showcase_html(
    out_html: str | Path,
    *,
    catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Generate a zero-network offline interactive HTML gallery for all 72 profiles."""
    data = catalog if catalog is not None else load_catalog()
    categories = list_categories(data)
    profiles = list_profiles(catalog=data)

    records: list[dict[str, Any]] = []
    all_aa_passed = True
    for prof in profiles:
        spec = resolve_profile_render_spec(prof["id"], data)
        contrast = spec["contrast"]
        if not contrast["passes_aa"]:
            all_aa_passed = False
        records.append(
            {
                "id": prof["id"],
                "name": prof["name"],
                "name_ko": prof["name_ko"],
                "category_id": prof["category_id"],
                "category_name": prof["category_name"],
                "category_name_ko": prof["category_name_ko"],
                "theme": prof["theme"],
                "intent": prof["intent"],
                "composition": prof["composition"],
                "palette": spec["palette"],
                "typography": spec["typography"],
                "visual_grammar": spec["visual_grammar"],
                "visual_dna": spec["visual_dna"],
                "chart_style": spec["visual_grammar"]["chart_style"],
                "recommended_patterns": spec["recommended_patterns"],
                "target_domains": prof.get("target_domains", []),
                "ratios": contrast["ratios"],
                "passes_aa": contrast["passes_aa"],
                "passes_cvd": contrast.get("passes_cvd", True),
                "cvd_min_delta_e": contrast.get("cvd", {}).get("min_delta_e", 0.0),
            }
        )

    cat_buttons = ['<button type="button" class="filter-btn active" data-cat="ALL">ALL (72)</button>']
    for cat in categories:
        cid = html.escape(cat["id"])
        cname = html.escape(cat["name"])
        cnt = len(cat.get("profile_ids", []))
        cat_buttons.append(
            f'<button type="button" class="filter-btn" data-cat="{cid}" title="{cname}">{cid} ({cnt})</button>'
        )

    payload_json = json.dumps(records, ensure_ascii=False).replace("</", "<\\/")
    html_doc = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>APEX V7.0.0 Design Matrix Showcase (72 Profiles)</title>
<style>
  :root {{
    --shell-bg: #0f172a;
    --shell-surface: #1e293b;
    --shell-border: #334155;
    --shell-ink: #f8fafc;
    --shell-muted: #cbd5e1;
    --shell-accent: #38bdf8;
    --shell-on-accent: #0b1220;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 24px;
    font-family: "Pretendard", "Noto Sans CJK KR", "Malgun Gothic", "Segoe UI", system-ui, sans-serif;
    background: var(--shell-bg);
    color: var(--shell-ink);
    line-height: 1.45;
  }}
  .header {{
    max-width: 1480px;
    margin: 0 auto 20px;
    padding: 20px 24px;
    background: var(--shell-surface);
    border: 1px solid var(--shell-border);
    border-radius: 12px;
  }}
  .header h1 {{
    margin: 0 0 6px;
    font-size: 22px;
    font-weight: 700;
  }}
  .sub {{
    margin: 0 0 14px;
    color: var(--shell-muted);
    font-size: 13px;
  }}
  .controls {{
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
    margin-bottom: 12px;
  }}
  .search-input {{
    flex: 1 1 240px;
    padding: 8px 12px;
    border-radius: 8px;
    border: 1px solid var(--shell-border);
    background: #0b1220;
    color: #f8fafc;
    font-size: 13px;
  }}
  .theme-group, .cat-group {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }}
  .filter-btn, .theme-btn {{
    border: 1px solid var(--shell-border);
    background: #0b1220;
    color: var(--shell-muted);
    padding: 6px 10px;
    border-radius: 6px;
    font-size: 12px;
    cursor: pointer;
    font-weight: 600;
  }}
  .filter-btn.active, .theme-btn.active {{
    background: var(--shell-accent);
    color: var(--shell-on-accent);
    border-color: var(--shell-accent);
  }}
  .status-line {{
    margin-top: 10px;
    font-size: 12px;
    color: var(--shell-muted);
  }}
  .grid {{
    max-width: 1480px;
    margin: 0 auto;
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(360px, 1fr));
    gap: 16px;
  }}
  .card {{
    padding: 16px;
    display: flex;
    flex-direction: column;
    gap: 10px;
    border-style: solid;
  }}
  .card-top {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 8px;
  }}
  .badges {{
    display: flex;
    gap: 5px;
    flex-wrap: wrap;
    align-items: center;
    margin-bottom: 4px;
  }}
  .badge {{
    font-size: 10px;
    font-weight: 700;
    padding: 2px 7px;
    border-radius: 999px;
  }}
  .title {{
    margin: 0;
    font-size: 16px;
    font-weight: 700;
  }}
  .subtitle {{
    margin: 0;
    font-size: 12px;
  }}
  .mini-slide {{
    position: relative;
    width: 100%;
    aspect-ratio: 16 / 9;
    overflow: hidden;
    padding: 10px;
    display: flex;
    flex-direction: column;
    gap: 6px;
    border-style: solid;
  }}
  .mini-header {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
    min-height: 20px;
  }}
  .mini-body {{
    flex: 1;
    display: grid;
    gap: 6px;
  }}
  .mini-block {{
    padding: 5px 6px;
    font-size: 10px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    border-style: solid;
  }}
  .dna-meta {{
    font-size: 11px;
    padding: 6px 8px;
    border-style: solid;
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    justify-content: space-between;
  }}
  .swatches {{
    display: grid;
    grid-template-columns: repeat(8, 1fr);
    gap: 4px;
  }}
  .swatch {{
    height: 18px;
    border-radius: 3px;
    border: 1px solid rgba(128,128,128,0.35);
  }}
  .pill-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    align-items: center;
  }}
  .cta-pill {{
    font-size: 10px;
    font-weight: 700;
    padding: 3px 8px;
    border-radius: 4px;
  }}
  .pat-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
    font-size: 11px;
  }}
  .pat-chip {{
    padding: 2px 6px;
    border-radius: 4px;
    font-weight: 600;
  }}
  .contrast-grid {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 4px;
    font-size: 10px;
    font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
  }}
  .ratio-cell {{
    padding: 3px 5px;
    border-radius: 4px;
  }}
</style>
</head>
<body>
  <header class="header">
    <h1>APEX V7.0.0 Visual DNA Design Matrix Showcase</h1>
    <p class="sub">12 Categories / 72 Profiles / True Visual DNA Wireframes / WCAG 2.1 AA + CVD Verified (Zero Network)</p>
    <div class="controls">
      <input id="searchInput" class="search-input" type="search" placeholder="Search ID, chrome_style, grid_system, font, chart_style, domain, or pattern (e.g. D23, corner_laser, bento)..." />
      <div class="theme-group">
        <button type="button" class="theme-btn active" data-theme="all">All Themes</button>
        <button type="button" class="theme-btn" data-theme="light">Light</button>
        <button type="button" class="theme-btn" data-theme="dark">Dark</button>
      </div>
    </div>
    <div class="cat-group" id="catFilters">
      {"".join(cat_buttons)}
    </div>
    <div class="status-line" id="statusLine">Showing 72 of 72 profiles</div>
  </header>
  <main class="grid" id="profileGrid"></main>
<script>
(function() {{
  const PROFILES = {payload_json};
  let activeCat = "ALL";
  let activeTheme = "all";
  let searchQuery = "";

  function srgbToLinear(c) {{
    const s = c / 255.0;
    return s <= 0.04045 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  }}
  function luminance(hex) {{
    const h = hex.replace("#", "");
    const r = srgbToLinear(parseInt(h.slice(0, 2), 16));
    const g = srgbToLinear(parseInt(h.slice(2, 4), 16));
    const b = srgbToLinear(parseInt(h.slice(4, 6), 16));
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }}
  function liveRatio(fg, bg) {{
    const l1 = luminance(fg);
    const l2 = luminance(bg);
    return ((Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05)).toFixed(2);
  }}
  function esc(s) {{
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }}

  function buildMiniSlide(p) {{
    const pal = p.palette;
    const dna = p.visual_dna || {{}};
    const typo = p.typography || {{}};
    const rad = Number(dna.corner_radius_pt || 0);
    const bw = Number(dna.border_width_pt || 1);
    const chrome = dna.chrome_style || "editorial_bar";
    const gsys = dna.grid_system || "12-col";

    let colsCss = "repeat(3, 1fr)";
    if (gsys === "asymmetric-8-4") colsCss = "2fr 1fr";
    else if (gsys === "split-50-50") colsCss = "1fr 1fr";
    else if (gsys === "bento-modular") colsCss = "1.4fr 1fr 1fr";
    else if (gsys === "cockpit-4tile") colsCss = "repeat(4, 1fr)";
    else if (gsys === "mondrian-grid") colsCss = "1.5fr 1fr 0.8fr";
    else if (gsys === "capsule-flow") colsCss = "repeat(3, 1fr)";

    let bgStyle = "background:" + pal.bg + ";";
    if (dna.bg_motif === "technical-dotgrid") {{
      bgStyle = "background-color:" + pal.bg + ";background-image:radial-gradient(" + pal.line + " 1px, transparent 1px);background-size:10px 10px;";
    }} else if (dna.bg_motif === "radial-glow") {{
      bgStyle = "background:radial-gradient(circle at 88% 14%, " + pal.accent + "33 0%, " + pal.bg + " 62%);";
    }} else if (dna.bg_motif === "subtle-ruled" || dna.bg_motif === "ledger-tint") {{
      bgStyle = "background:repeating-linear-gradient(180deg, " + pal.bg + ", " + pal.bg + " 13px, " + pal.line + "30 14px);";
    }} else if (dna.bg_motif === "editorial-split") {{
      bgStyle = "background:linear-gradient(90deg, " + pal.bg + " 56%, " + pal.surface + " 56%);";
    }}

    let headerHtml = "";
    if (chrome === "institutional_band") {{
      headerHtml = '<div class="mini-header" style="background:' + pal.accent + ';color:' + pal.on_accent + ';padding:3px 7px;border-radius:' + Math.min(rad, 4) + 'px">' +
        '<span style="font-size:10px;font-weight:700">' + esc(p.id) + ' GOV BAND</span>' +
        '<span style="font-size:9px;opacity:0.9">' + esc(dna.header_layout) + '</span></div>';
    }} else if (chrome === "financial_ledger") {{
      headerHtml = '<div class="mini-header" style="border-top:2px solid ' + pal.ink + ';border-bottom:1px solid ' + pal.accent + ';padding:3px 2px">' +
        '<span style="font-size:10px;font-weight:700;color:' + pal.ink + '">' + esc(p.id) + ' LEDGER</span>' +
        '<span style="font-size:9px;color:' + pal.accent + '">' + esc(p.chart_style) + '</span></div>';
    }} else if (chrome === "editorial_masthead") {{
      headerHtml = '<div class="mini-header" style="border-bottom:2px solid ' + pal.accent + ';padding-bottom:3px">' +
        '<span style="font-size:11px;font-weight:700;color:' + pal.ink + '">' + esc(p.name) + '</span>' +
        '<span style="font-size:9px;color:' + pal.accent + ';font-weight:700">BRIEF</span></div>';
    }} else if (chrome === "brutalist_frame") {{
      headerHtml = '<div class="mini-header" style="background:' + pal.ink + ';color:' + pal.bg + ';padding:3px 6px;border-left:5px solid ' + pal.accent + '">' +
        '<span style="font-size:10px;font-weight:800">' + esc(p.id) + ' INDUSTRIAL</span>' +
        '<span style="font-size:9px;color:' + pal.bg + '">' + esc(gsys) + '</span></div>';
    }} else if (chrome === "cockpit_hud") {{
      headerHtml = '<div class="mini-header" style="background:' + pal.surface + ';border:1px solid ' + pal.line + ';padding:2px 6px">' +
        '<span style="font-size:9px;font-family:' + esc(typo.mono_font) + ';color:' + pal.accent + '">[HUD:' + esc(p.id) + ']</span>' +
        '<span style="font-size:9px;color:' + pal.highlight + '">LIVE TELEMETRY</span></div>';
    }} else if (chrome === "bento_rounded" || chrome === "clinical_capsule") {{
      headerHtml = '<div class="mini-header">' +
        '<span style="background:' + pal.accent + ';color:' + pal.on_accent + ';padding:2px 8px;border-radius:999px;font-size:9px;font-weight:700">' + esc(p.id) + ' ' + esc(chrome) + '</span>' +
        '<span style="font-size:9px;color:' + pal.muted + '">' + esc(gsys) + '</span></div>';
    }} else if (chrome === "mondrian_signature" || chrome === "aurora_ribbon") {{
      headerHtml = '<div class="mini-header" style="border-bottom:' + bw + 'px solid ' + pal.line + ';padding-bottom:3px">' +
        '<div style="display:flex;gap:3px"><span style="width:14px;height:10px;background:' + pal.accent + ';display:inline-block"></span>' +
        '<span style="width:10px;height:10px;background:' + pal.accent_secondary + ';display:inline-block"></span>' +
        '<span style="width:8px;height:10px;background:' + pal.highlight + ';display:inline-block"></span></div>' +
        '<span style="font-size:9px;font-weight:700;color:' + pal.ink + '">' + esc(chrome) + '</span></div>';
    }} else {{
      headerHtml = '<div class="mini-header" style="border-left:4px solid ' + pal.accent + ';padding-left:6px">' +
        '<span style="font-size:10px;font-weight:700;color:' + pal.ink + '">' + esc(p.name) + '</span>' +
        '<span style="font-size:9px;color:' + pal.accent + ';font-weight:700">' + esc(chrome) + '</span></div>';
    }}

    const blockCount = (gsys === "asymmetric-8-4" || gsys === "split-50-50") ? 2 : (gsys === "cockpit-4tile" ? 4 : 3);
    let blocksHtml = "";
    for (let i = 0; i < blockCount; i++) {{
      const isPrimary = i === 0;
      const bBg = (chrome === "mondrian_signature" && i === 1) ? pal.accent_secondary : (isPrimary ? pal.surface : pal.bg);
      const bInk = (chrome === "mondrian_signature" && i === 1) ? "#FFFFFF" : pal.ink;
      const bBorder = isPrimary ? pal.accent : pal.line;
      const bRad = chrome === "clinical_capsule" ? Math.max(rad, 12) : rad;
      blocksHtml += '<div class="mini-block" style="background:' + bBg + ';color:' + bInk + ';border-color:' + bBorder + ';border-width:' + bw + 'px;border-radius:' + bRad + 'px">' +
        '<div style="font-weight:700;font-size:9px;color:' + (isPrimary ? pal.accent : bInk) + '">' + (isPrimary ? "Governing" : ("Zone " + (i + 1))) + '</div>' +
        '<div style="height:4px;width:' + (isPrimary ? "85%" : "65%") + ';background:' + (i === blockCount - 1 ? pal.highlight : pal.accent_secondary) + ';border-radius:' + Math.min(bRad, 3) + 'px"></div>' +
      '</div>';
    }}

    return '<div class="mini-slide" style="' + bgStyle + 'border-color:' + pal.line + ';border-width:' + bw + 'px;border-radius:' + rad + 'px">' +
      headerHtml +
      '<div class="mini-body" style="grid-template-columns:' + colsCss + '">' + blocksHtml + '</div>' +
    '</div>';
  }}

  function render() {{
    const grid = document.getElementById("profileGrid");
    const q = searchQuery.trim().toLowerCase();
    const filtered = PROFILES.filter(function(p) {{
      if (activeCat !== "ALL" && p.category_id !== activeCat) return false;
      if (activeTheme !== "all" && p.theme !== activeTheme) return false;
      if (q) {{
        const dna = p.visual_dna || {{}};
        const typo = p.typography || {{}};
        const hay = [
          p.id, p.name, p.name_ko, p.category_id, p.category_name, p.category_name_ko,
          p.intent, p.chart_style, dna.chrome_style || "", dna.grid_system || "",
          dna.header_layout || "", dna.card_style || "", typo.heading_font || "",
          p.recommended_patterns.join(" "), p.target_domains.join(" ")
        ].join(" ").toLowerCase();
        if (!hay.includes(q)) return false;
      }}
      return true;
    }});

    const allOk = filtered.every(function(p) {{ return p.passes_aa && p.passes_cvd; }});
    document.getElementById("statusLine").textContent =
      "Showing " + filtered.length + " of " + PROFILES.length + " profiles | WCAG 2.1 AA (8 pairs) + CVD: " + (allOk ? "PASS" : "CHECK");

    grid.innerHTML = filtered.map(function(p) {{
      const pal = p.palette;
      const dna = p.visual_dna || {{}};
      const typo = p.typography || {{}};
      const vg = p.visual_grammar || {{}};
      const rad = Number(dna.corner_radius_pt || 0);
      const bw = Number(dna.border_width_pt || 1);

      const swatchKeys = ["bg", "surface", "ink", "muted", "line", "accent", "accent_secondary", "highlight"];
      const swatches = swatchKeys.map(function(k) {{
        return '<div class="swatch" title="' + k + ': ' + pal[k] + '" style="background:' + pal[k] + '"></div>';
      }}).join("");
      const pats = p.recommended_patterns.map(function(pat) {{
        return '<span class="pat-chip" style="background:' + pal.surface + ';color:' + pal.ink + ';border:1px solid ' + pal.line + '">' + esc(pat) + '</span>';
      }}).join("");

      const rInkBg = liveRatio(pal.ink, pal.bg);
      const rInkSurf = liveRatio(pal.ink, pal.surface);
      const rMutedBg = liveRatio(pal.muted, pal.bg);
      const rMutedSurf = liveRatio(pal.muted, pal.surface);
      const rOnAcc = liveRatio(pal.on_accent, pal.accent);
      const rOnHi = liveRatio(pal.on_highlight, pal.highlight);
      const rAccBg = liveRatio(pal.accent, pal.bg);
      const rAccSurf = liveRatio(pal.accent, pal.surface);

      return '<article class="card" data-id="' + esc(p.id) + '" data-cat="' + esc(p.category_id) + '" data-theme="' + esc(p.theme) + '" data-chrome="' + esc(dna.chrome_style || "") + '" style="background:' + pal.bg + ';color:' + pal.ink + ';border-color:' + pal.line + ';border-width:' + bw + 'px;border-radius:' + Math.max(rad, 4) + 'px;font-family:' + esc(typo.body_font || "Pretendard") + '">' +
        '<div class="card-top">' +
          '<div>' +
            '<div class="badges">' +
              '<span class="badge" style="background:' + pal.accent + ';color:' + pal.on_accent + '">' + esc(p.id) + '</span>' +
              '<span class="badge" style="background:' + pal.surface + ';color:' + pal.ink + ';border:1px solid ' + pal.line + '">' + esc(p.category_id) + '</span>' +
              '<span class="badge" style="background:' + pal.surface + ';color:' + pal.muted + ';border:1px solid ' + pal.line + '">' + esc(p.theme) + '</span>' +
              '<span class="badge" style="background:' + pal.surface + ';color:' + pal.accent + ';border:1px solid ' + pal.line + '">' + esc(dna.chrome_style || "") + '</span>' +
            '</div>' +
            '<h2 class="title" style="color:' + pal.ink + ';font-family:' + esc(typo.heading_font || "Pretendard") + ';letter-spacing:' + esc(typo.tracking || "-0.01em") + '">' + esc(p.name) + '</h2>' +
            '<p class="subtitle" style="color:' + pal.muted + '">' + esc(p.name_ko) + ' | ' + esc(p.chart_style) + ' | ' + esc(vg.elevation || "") + '</p>' +
          '</div>' +
        '</div>' +
        buildMiniSlide(p) +
        '<div class="dna-meta" style="background:' + pal.surface + ';border-color:' + pal.line + ';border-width:1px;border-radius:' + Math.min(rad, 6) + 'px;color:' + pal.ink + '">' +
          '<span>grid: <b>' + esc(dna.grid_system || "") + '</b> (' + esc(vg.grid_columns) + 'c)</span>' +
          '<span>r=' + rad + 'pt bw=' + bw + 'pt</span>' +
          '<span style="font-family:' + esc(typo.mono_font || "monospace") + '">' + esc((typo.heading_font || "").split(",")[0]) + '</span>' +
        '</div>' +
        '<div class="swatches">' + swatches + '</div>' +
        '<div class="pill-row">' +
          '<span class="cta-pill" style="background:' + pal.accent + ';color:' + pal.on_accent + '">on_acc ' + rOnAcc + ':1</span>' +
          '<span class="cta-pill" style="background:' + pal.highlight + ';color:' + pal.on_highlight + '">on_hi ' + rOnHi + ':1</span>' +
          '<span class="cta-pill" style="background:' + pal.surface + ';color:' + pal.ink + ';border:1px solid ' + pal.line + '">CVD dE ' + Number(p.cvd_min_delta_e || 0).toFixed(1) + '</span>' +
        '</div>' +
        '<div class="pat-row">' + pats + '</div>' +
        '<div class="contrast-grid">' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.ink + '">ink/bg ' + rInkBg + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.ink + '">ink/sf ' + rInkSurf + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.muted + '">mut/bg ' + rMutedBg + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.muted + '">mut/sf ' + rMutedSurf + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.accent + '">acc/bg ' + rAccBg + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.accent + '">acc/sf ' + rAccSurf + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.ink + '">on_a ' + rOnAcc + '</div>' +
          '<div class="ratio-cell" style="background:' + pal.surface + ';color:' + pal.ink + '">on_h ' + rOnHi + '</div>' +
        '</div>' +
      '</article>';
    }}).join("");
  }}

  document.getElementById("catFilters").addEventListener("click", function(e) {{
    const btn = e.target.closest(".filter-btn");
    if (!btn) return;
    activeCat = btn.getAttribute("data-cat");
    document.querySelectorAll(".filter-btn").forEach(function(b) {{ b.classList.remove("active"); }});
    btn.classList.add("active");
    render();
  }});
  document.querySelector(".theme-group").addEventListener("click", function(e) {{
    const btn = e.target.closest(".theme-btn");
    if (!btn) return;
    activeTheme = btn.getAttribute("data-theme");
    document.querySelectorAll(".theme-btn").forEach(function(b) {{ b.classList.remove("active"); }});
    btn.classList.add("active");
    render();
  }});
  document.getElementById("searchInput").addEventListener("input", function(e) {{
    searchQuery = e.target.value;
    render();
  }});
  render();
}})();
</script>
</body>
</html>
"""
    out_path = Path(out_html)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(html_doc, encoding="utf-8", newline="\n")
    return {
        "html_path": str(out_path),
        "profile_count": len(profiles),
        "category_count": len(categories),
        "all_aa_passed": all_aa_passed,
        "bytes": out_path.stat().st_size,
    }


def _strip_effect_ref(shape: Any) -> None:
    el = shape._element
    st = el.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if st is not None:
        for child in st:
            if child.tag.endswith("effectRef"):
                child.set("idx", "0")


def _pptx_set_text(
    tf: Any,
    text: str,
    pt_size: float,
    rgb_hex: str,
    *,
    bold: bool = False,
    font_name: str = "Pretendard",
    ea_font: str = "Pretendard",
) -> None:
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Inches, Pt

    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    rgb = RGBColor.from_string(rgb_hex.lstrip("#").upper())
    primary_latin = font_name.split(",")[0].strip() or "Pretendard"
    for idx, line_str in enumerate(str(text).split("\n")):
        para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        para.alignment = PP_ALIGN.LEFT
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        run = para.add_run()
        run.text = line_str
        run.font.name = primary_latin
        run.font.size = Pt(pt_size)
        run.font.bold = bold
        run.font.color.rgb = rgb
        r_pr = run._r.get_or_add_rPr()
        ea = OxmlElement("a:ea")
        ea.set("typeface", ea_font)
        r_pr.append(ea)


def _pptx_shape_kind(radius_pt: int) -> Any:
    from pptx.enum.shapes import MSO_SHAPE

    return MSO_SHAPE.ROUNDED_RECTANGLE if radius_pt > 0 else MSO_SHAPE.RECTANGLE


def _apply_corner_radius(shape: Any, radius_pt: int) -> None:
    if radius_pt > 0 and hasattr(shape, "adjustments") and len(shape.adjustments) > 0:
        shape.adjustments[0] = min(0.18, max(0.02, radius_pt / 90.0))


def _render_mini_slide_wireframe_pptx(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    spec: dict[str, Any],
    *,
    compact: bool,
) -> None:
    """Render profile-specific visual_dna mini-slide wireframe inside a showcase card."""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    pal = spec["palette"]
    dna = spec.get("visual_dna", {})
    typo = spec.get("typography", {})
    chrome = dna.get("chrome_style", "editorial_bar")
    gsys = dna.get("grid_system", "12-col")
    rad = int(dna.get("corner_radius_pt", 2))
    bw = float(dna.get("border_width_pt", 1.0))
    head_font = str(typo.get("heading_font", "Pretendard"))

    # Chrome header geometry inside mini-wireframe
    if chrome == "institutional_band":
        hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.20))
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = RGBColor.from_string(pal["accent"].lstrip("#"))
        hdr.line.fill.background()
        _strip_effect_ref(hdr)
        _pptx_set_text(hdr.text_frame, f"GOV BAND | {gsys}", 6.5 if compact else 7.5, pal["on_accent"], bold=True, font_name=head_font)
    elif chrome == "brutalist_frame":
        hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.20))
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = RGBColor.from_string(pal["ink"].lstrip("#"))
        hdr.line.fill.background()
        _strip_effect_ref(hdr)
        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(0.10), Inches(0.20))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = RGBColor.from_string(pal["accent"].lstrip("#"))
        stripe.line.fill.background()
        _strip_effect_ref(stripe)
        _pptx_set_text(hdr.text_frame, f"  {chrome} | {bw}pt", 6.5 if compact else 7.5, pal["bg"], bold=True, font_name=head_font)
    elif chrome in ("bento_rounded", "clinical_capsule"):
        pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w * 0.56), Inches(0.19))
        pill.fill.solid()
        pill.fill.fore_color.rgb = RGBColor.from_string(pal["accent"].lstrip("#"))
        pill.line.fill.background()
        _strip_effect_ref(pill)
        _apply_corner_radius(pill, 14)
        _pptx_set_text(pill.text_frame, f"{chrome} r={rad}pt", 6.2 if compact else 7.2, pal["on_accent"], bold=True, font_name=head_font)
    elif chrome in ("mondrian_signature", "aurora_ribbon"):
        segs = (
            (pal["accent"], 0.36),
            (pal["accent_secondary"], 0.32),
            (pal["highlight"], 0.32),
        )
        cx = x
        for seg_col, frac in segs:
            sw = w * frac
            blk = slide.shapes.add_shape(_pptx_shape_kind(rad), Inches(cx), Inches(y), Inches(sw - 0.02), Inches(0.16))
            blk.fill.solid()
            blk.fill.fore_color.rgb = RGBColor.from_string(seg_col.lstrip("#"))
            blk.line.color.rgb = RGBColor.from_string(pal["line"].lstrip("#"))
            blk.line.width = Pt(min(bw, 1.5))
            _strip_effect_ref(blk)
            cx += sw
    else:
        bar_w = 0.07 if chrome == "editorial_bar" else 0.14
        bar = slide.shapes.add_shape(_pptx_shape_kind(rad), Inches(x), Inches(y), Inches(bar_w), Inches(0.19))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string(pal["accent"].lstrip("#"))
        bar.line.fill.background()
        _strip_effect_ref(bar)
        htb = slide.shapes.add_textbox(Inches(x + bar_w + 0.04), Inches(y), Inches(w - bar_w - 0.04), Inches(0.19))
        _pptx_set_text(htb.text_frame, f"{chrome} | {gsys}", 6.5 if compact else 7.5, pal["accent"], bold=True, font_name=head_font)

    # Grid columns wireframe boxes
    by = y + 0.24
    bh = max(0.32, h - 0.24)
    if gsys == "asymmetric-8-4":
        col_fracs = [0.64, 0.36]
    elif gsys == "split-50-50":
        col_fracs = [0.50, 0.50]
    elif gsys == "cockpit-4tile":
        col_fracs = [0.25, 0.25, 0.25, 0.25]
    elif gsys == "bento-modular":
        col_fracs = [0.46, 0.27, 0.27]
    elif gsys == "mondrian-grid":
        col_fracs = [0.42, 0.33, 0.25]
    else:
        col_fracs = [0.34, 0.33, 0.33]

    gap = 0.05
    usable_w = w - gap * (len(col_fracs) - 1)
    cx = x
    for idx, frac in enumerate(col_fracs):
        cw = usable_w * frac
        box = slide.shapes.add_shape(_pptx_shape_kind(rad), Inches(cx), Inches(by), Inches(cw), Inches(bh))
        box.fill.solid()
        box_fill = pal["accent_secondary"] if (chrome == "mondrian_signature" and idx == 1) else pal["surface"]
        box_ink = safe_text_color(box_fill) if box_fill != pal["surface"] else pal["muted"]
        box.fill.fore_color.rgb = RGBColor.from_string(box_fill.lstrip("#"))
        box.line.color.rgb = RGBColor.from_string((pal["accent"] if idx == 0 else pal["line"]).lstrip("#"))
        box.line.width = Pt(min(bw, 1.8))
        _strip_effect_ref(box)
        _apply_corner_radius(box, rad)
        if idx == 0:
            label = f"{spec['visual_grammar']['chart_style']}\n{', '.join(spec['recommended_patterns'][:2])}"
            _pptx_set_text(box.text_frame, label, 6.2 if compact else 7.2, box_ink, font_name=head_font)
        cx += cw + gap


def build_profile_showcase_pptx(
    out_pptx: str | Path,
    *,
    catalog: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Generate an editable 12-category / 72-profile PowerPoint showcase with Visual DNA wireframes."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    data = catalog if catalog is not None else load_catalog()
    categories = list_categories(data)

    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: Cover & Category Index
    cover = prs.slides.add_slide(blank)
    cover.background.fill.solid()
    cover.background.fill.fore_color.rgb = RGBColor.from_string("0B1220")

    bar = cover.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.6), Inches(0.12), Inches(0.85))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor.from_string("38BDF8")
    bar.line.fill.background()
    _strip_effect_ref(bar)

    title_box = cover.shapes.add_textbox(Inches(0.85), Inches(0.55), Inches(11.8), Inches(0.95))
    _pptx_set_text(
        title_box.text_frame,
        "APEX V7.0.0 Visual DNA Design Matrix Showcase\n12 Categories / 72 WCAG 2.1 AA + CVD Verified Profiles",
        24,
        "#F8FAFC",
        bold=True,
    )

    sub_box = cover.shapes.add_textbox(Inches(0.85), Inches(1.6), Inches(11.8), Inches(0.45))
    _pptx_set_text(
        sub_box.text_frame,
        "13 Chrome Styles / 8 Grid Systems / 13 Font Pairings / 8 WCAG AA Pairs + Deuteranopia/Protanopia Separation",
        13,
        "#CBD5E1",
    )

    for idx, cat in enumerate(categories):
        col = idx % 3
        row = idx // 3
        cx = 0.6 + col * 4.1
        cy = 2.25 + row * 1.18
        profs_in_cat = list_profiles(category=cat["id"], catalog=data)
        sample_pal = profs_in_cat[0]["palette"]
        card = cover.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(3.9), Inches(1.02))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor.from_string("162238")
        card.line.color.rgb = RGBColor.from_string(sample_pal["accent"].lstrip("#"))
        card.line.width = Pt(1.25)
        _strip_effect_ref(card)
        pids = ", ".join(cat.get("profile_ids", []))
        _pptx_set_text(
            card.text_frame,
            f"{cat['id']} | {cat['name']}\n{cat['name_ko']} ({pids})",
            10.5,
            "#F8FAFC",
            bold=False,
        )

    # Slides 2..13: One slide per category
    for cat in categories:
        slide = prs.slides.add_slide(blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string("F8FAFC")

        profs = list_profiles(category=cat["id"], catalog=data)
        first_dna = profs[0].get("visual_dna", {})

        hdr = slide.shapes.add_textbox(Inches(0.5), Inches(0.24), Inches(12.3), Inches(0.54))
        _pptx_set_text(
            hdr.text_frame,
            f"{cat['id']}  |  {cat['name']}  ({cat['name_ko']})  |  chrome: {first_dna.get('chrome_style', '')}",
            17,
            "#0F172A",
            bold=True,
        )
        desc = slide.shapes.add_textbox(Inches(0.5), Inches(0.74), Inches(12.3), Inches(0.30))
        _pptx_set_text(desc.text_frame, cat.get("description", ""), 10.0, "#475569")

        cols = 5 if len(profs) > 6 else 3
        rows = 2
        margin_x = 0.5
        gap_x = 0.2
        gap_y = 0.2
        card_w = (12.333333 - gap_x * (cols - 1)) / cols
        card_h = (5.95 - gap_y * (rows - 1)) / rows
        start_y = 1.18

        for idx, prof in enumerate(profs):
            spec = resolve_profile_render_spec(prof["id"], data)
            pal = spec["palette"]
            dna = spec.get("visual_dna", {})
            typo = spec.get("typography", {})
            ratios = spec["contrast"]["ratios"]
            rad = int(dna.get("corner_radius_pt", 2))
            bw = float(dna.get("border_width_pt", 1.0))
            head_font = str(typo.get("heading_font", "Pretendard"))

            c_idx = idx % cols
            r_idx = idx // cols
            x = margin_x + c_idx * (card_w + gap_x)
            y = start_y + r_idx * (card_h + gap_y)

            panel = slide.shapes.add_shape(_pptx_shape_kind(rad), Inches(x), Inches(y), Inches(card_w), Inches(card_h))
            panel.fill.solid()
            panel.fill.fore_color.rgb = RGBColor.from_string(pal["bg"].lstrip("#"))
            panel.line.color.rgb = RGBColor.from_string(pal["line"].lstrip("#"))
            panel.line.width = Pt(bw)
            _strip_effect_ref(panel)
            _apply_corner_radius(panel, rad)

            # Card header
            head_tb = slide.shapes.add_textbox(Inches(x + 0.10), Inches(y + 0.08), Inches(card_w - 0.20), Inches(0.52))
            _pptx_set_text(
                head_tb.text_frame,
                f"{prof['id']} {prof['name']}\n{prof['name_ko']} ({prof['theme']})",
                9.8 if cols == 3 else 8.4,
                pal["ink"],
                bold=True,
                font_name=head_font,
            )

            # Visual DNA Mini-Slide Wireframe
            _render_mini_slide_wireframe_pptx(
                slide,
                x + 0.10,
                y + 0.64,
                card_w - 0.20,
                0.86,
                spec,
                compact=(cols > 3),
            )

            # Accent & Highlight pills
            pill_w = (card_w - 0.28) / 2
            acc_pill = slide.shapes.add_shape(
                _pptx_shape_kind(rad),
                Inches(x + 0.10),
                Inches(y + 1.58),
                Inches(pill_w),
                Inches(0.38),
            )
            acc_pill.fill.solid()
            acc_pill.fill.fore_color.rgb = RGBColor.from_string(pal["accent"].lstrip("#"))
            acc_pill.line.fill.background()
            _strip_effect_ref(acc_pill)
            _apply_corner_radius(acc_pill, rad)
            _pptx_set_text(
                acc_pill.text_frame,
                f"ACC {ratios.get('on_accent_on_accent', 0):.1f} / BG {ratios.get('accent_on_bg', 0):.1f}",
                7.6 if cols == 3 else 6.6,
                pal["on_accent"],
                bold=True,
                font_name=head_font,
            )

            hi_pill = slide.shapes.add_shape(
                _pptx_shape_kind(rad),
                Inches(x + 0.18 + pill_w),
                Inches(y + 1.58),
                Inches(pill_w),
                Inches(0.38),
            )
            hi_pill.fill.solid()
            hi_pill.fill.fore_color.rgb = RGBColor.from_string(pal["highlight"].lstrip("#"))
            hi_pill.line.fill.background()
            _strip_effect_ref(hi_pill)
            _apply_corner_radius(hi_pill, rad)
            _pptx_set_text(
                hi_pill.text_frame,
                f"HI {ratios.get('on_highlight_on_highlight', 0):.1f}:1",
                7.6 if cols == 3 else 6.6,
                pal["on_highlight"],
                bold=True,
                font_name=head_font,
            )

            # Swatch strip
            swatch_keys = ("bg", "surface", "ink", "muted", "line", "accent", "accent_secondary", "highlight")
            sw_w = (card_w - 0.20) / len(swatch_keys)
            for s_idx, sk in enumerate(swatch_keys):
                sw = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(x + 0.10 + s_idx * sw_w),
                    Inches(y + 2.04),
                    Inches(sw_w - 0.025),
                    Inches(0.20),
                )
                sw.fill.solid()
                sw.fill.fore_color.rgb = RGBColor.from_string(pal[sk].lstrip("#"))
                sw.line.color.rgb = RGBColor.from_string(pal["line"].lstrip("#"))
                sw.line.width = Pt(0.5)
                _strip_effect_ref(sw)

            # WCAG + Visual DNA Footer
            cvd_min = spec["contrast"].get("cvd", {}).get("min_delta_e", 0.0)
            wcag_tb = slide.shapes.add_textbox(
                Inches(x + 0.10),
                Inches(y + 2.30),
                Inches(card_w - 0.20),
                Inches(0.46),
            )
            _pptx_set_text(
                wcag_tb.text_frame,
                f"{head_font.split(',')[0].strip()} | r={rad}pt bw={bw}pt | AA {'OK' if spec['contrast']['passes_aa'] else 'FAIL'} | CVD dE={cvd_min:.0f}",
                7.5 if cols == 3 else 6.4,
                pal["muted"],
            )

    out_path = Path(out_pptx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {
        "pptx_path": str(out_path),
        "slide_count": len(prs.slides),
        "profile_count": len(data.get("profiles", [])),
        "category_count": len(categories),
        "bytes": out_path.stat().st_size,
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="apex83_design_profiles.py",
        description="APEX V7.0.0 12-Category / 72-Profile & V7.1 24-Category / 144-Profile Design Matrix CLI",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list", help="List design profiles with optional filters")
    p_list.add_argument("--category", help="Filter by category ID (CAT-01..CAT-24) or name")
    p_list.add_argument("--theme", choices=("light", "dark"), help="Filter by theme mode")
    p_list.add_argument("--query", help="Search text across domains, names, and intent")
    p_list.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")
    p_list.add_argument("--json", action="store_true", help="Output JSON")

    p_cats = sub.add_parser("categories", help="List all 12 V7.0 (or 24 with --v71) topic categories")
    p_cats.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")
    p_cats.add_argument("--json", action="store_true", help="Output JSON")

    p_show = sub.add_parser("show", help="Show full detail for a profile (D01..D72, or D01..D144 with --v71)")
    p_show.add_argument("profile_id", help="Profile ID (e.g., D01, D23, D73)")
    p_show.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")
    p_show.add_argument("--json", action="store_true", help="Output JSON")

    p_rec = sub.add_parser("recommend", help="Recommend profiles for a target domain")
    p_rec.add_argument("domain", help="Domain or topic query (e.g., 'public cloud AI')")
    p_rec.add_argument("--theme", choices=("light", "dark"), help="Preferred theme mode")
    p_rec.add_argument("--role", help="Preferred slide role (e.g., architecture, cover)")
    p_rec.add_argument("--section", help="Preferred proposal section")
    p_rec.add_argument("--top-k", type=int, default=5, help="Number of profiles to return")
    p_rec.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")
    p_rec.add_argument("--json", action="store_true", help="Output JSON")

    p_pair = sub.add_parser("pair-for-proposal", help="Select a 5-role profile suite for a proposal")
    p_pair.add_argument("domain", help="Target domain or industry")
    p_pair.add_argument("--theme", choices=("light", "dark"), help="Theme preference")
    p_pair.add_argument("--rfp-title", default="", help="Optional RFP project title")
    p_pair.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")
    p_pair.add_argument("--json", action="store_true", help="Output JSON")

    p_val = sub.add_parser("validate", help="Validate 12 categories, 72 profiles, WCAG AA, and compatibility")
    p_val.add_argument("--catalog", type=Path, help="Optional path to design-profiles-catalog.json")
    p_val.add_argument("--elite", type=Path, help="Optional path to elite-design-profiles.json")
    p_val.add_argument("--json", action="store_true", help="Output JSON")

    p_dmd = sub.add_parser("export-design-md", help="Export a profile as DESIGN.md")
    p_dmd.add_argument("profile_id", help="Profile ID (D01..D72, or D01..D144 with --v71)")
    p_dmd.add_argument("--output", type=Path, help="Write output to file (LF, UTF-8)")
    p_dmd.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")

    p_st = sub.add_parser("export-studio-theme", help="Export a studio_theme.py-compatible palette JSON")
    p_st.add_argument("profile_id", help="Profile ID (D01..D72, or D01..D144 with --v71)")
    p_st.add_argument("--output", type=Path, help="Write output JSON to file (LF, UTF-8)")
    p_st.add_argument("--v71", action="store_true", help="Use extended V7.1 24-category / 144-profile catalog")

    p_sc = sub.add_parser("showcase", help="Generate offline HTML and editable PPTX showcase (72 V7.0 profiles default; 144 V7.1 Atlas with --all)")
    p_sc.add_argument("--out-dir", type=Path, required=True, help="Directory to write showcase HTML and PPTX")
    p_sc.add_argument("--all", action="store_true", help="Include V7.1 24-category / 144-profile Atlas & 60-Pattern Gallery")
    p_sc.add_argument("--render-qa", action="store_true", help="Run real LibreOffice + PyMuPDF render critic on generated PPTX")
    p_sc.add_argument("--json", action="store_true", help="Output JSON")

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
    catalog = load_catalog(include_v71=True) if getattr(args, "v71", False) else None

    if args.command == "categories":
        cats = list_categories(catalog=catalog)
        if args.json:
            print(json.dumps(cats, ensure_ascii=False, indent=2))
        else:
            for c in cats:
                print(f"{c['id']} | {c['name']} ({c['name_ko']}) | {len(c['profile_ids'])} profiles")
        return 0

    if args.command == "list":
        profs = list_profiles(category=args.category, theme=args.theme, query=args.query, catalog=catalog)
        if args.json:
            print(json.dumps(profs, ensure_ascii=False, indent=2))
        else:
            for p in profs:
                print(f"{p['id']} [{p['category_id']}] ({p['theme']}) {p['name']} / {p['name_ko']}")
            print(f"Total: {len(profs)} profiles")
        return 0

    if args.command == "show":
        prof = get_profile(args.profile_id, catalog=catalog)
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
            catalog=catalog,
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
            catalog=catalog,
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
        md = export_design_md(args.profile_id, catalog=catalog)
        _write_output(md, args.output)
        return 0

    if args.command == "export-studio-theme":
        theme_obj = export_studio_theme(args.profile_id, catalog=catalog)
        _write_output(json.dumps(theme_obj, ensure_ascii=False, indent=2), args.output)
        return 0

    if args.command == "showcase":
        out_dir = Path(args.out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        if getattr(args, "all", False):
            import apex91_atlas_builder as a91b

            atlas_res = a91b.build_v71_visual_atlas_and_galleries(
                deliverables_dir=out_dir,
                renders_dir=out_dir / "renders",
                reports_dir=out_dir / "reports",
            )
            summary = {"mode": "v71_all_144_atlas", **atlas_res}
        else:
            html_res = build_profile_showcase_html(out_dir / "design-profiles-showcase.html")
            pptx_res = build_profile_showcase_pptx(out_dir / "design-profiles-showcase.pptx")
            summary = {"html": html_res, "pptx": pptx_res}
            if getattr(args, "render_qa", False):
                import apex93_render_critic as a93

                summary["render_qa"] = a93.render_and_critique_pptx(
                    out_dir / "design-profiles-showcase.pptx",
                    out_dir / "render_qa",
                    dpi=100,
                )
        if args.json:
            print(json.dumps(summary, ensure_ascii=False, indent=2))
        elif getattr(args, "all", False):
            print(f"ATLAS PPTX: {summary['atlas_pptx']} ({summary['atlas_slide_count']} slides)")
        else:
            print(f"HTML: {summary['html']['html_path']} ({summary['html']['profile_count']} profiles)")
            print(f"PPTX: {summary['pptx']['pptx_path']} ({summary['pptx']['slide_count']} slides)")
        return 0

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
