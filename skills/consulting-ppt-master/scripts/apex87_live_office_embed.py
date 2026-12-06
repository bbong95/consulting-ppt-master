#!/usr/bin/env python3
"""Macro-free Live Office Interactive Embed Engine (APEX V7.0.0).

100% clean-room Python + HTML/CSS/SVG/JS module for embedding interactive
HTML5/CSS3/SVG/JS consulting widgets directly inside M365 PowerPoint (.pptx)
and Excel (.xlsx) without VBA macros (zero vbaProject.bin, zero <iframe>,
zero external URLs), plus standalone multi-slide offline HTML decks and opt-in
LTSC job manifests compatible with MIT-licensed Krocean/PPHTML-BD & XLHTML-BD.
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import html as html_lib
import io
import json
import posixpath
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import defusedxml.ElementTree as DefusedET
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw, ImageFont
import pptx
from pptx.util import Emu

SCHEMA_VERSION = "apex-live-office-embed-v70"
M365_CATALOG_ID = "fa000000210"
M365_STORE_NAME = "SDX"
M365_STORE_TYPE = "sdxcatalog"
M365_VERSION = "1.0.0.0"

DEFAULT_WIDTH = 1280
DEFAULT_HEIGHT = 720
EMU_PER_PIXEL = 9525

XL_MAX_CELL_CHARS = 32000
XL_PLUS_SAFE_CHARS = 8000

MIDDLE_DOT_CHARS: tuple[str, ...] = ("\u00b7", "\u318d", "\u30fb")

NS_WE = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_PCA = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_MAIN_XL = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

REL_TYPE_WEBEXTENSION = "http://schemas.microsoft.com/office/2011/relationships/webextension"
REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_TYPE_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
REL_TYPE_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
CT_WEBEXTENSION = "application/vnd.ms-office.webextension+xml"

OFFLINE_CSP_CONTENT = (
    "default-src 'self' 'unsafe-inline' data: blob:; "
    "connect-src 'none'; "
    "img-src 'self' data: blob:; "
    "font-src 'self' data:; "
    "frame-src 'none'; "
    "object-src 'none';"
)

_HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_IFRAME_RE = re.compile(r"<\s*/?\s*iframe\b", re.IGNORECASE)
_XMLNS_W3C_RE = re.compile(
    r"""xmlns(?::[A-Za-z0-9_-]+)?\s*=\s*(["'])http://www\.w3\.org/[^"']+\1""",
    re.IGNORECASE,
)
_EXTERNAL_SCHEME_RE = re.compile(r"(?:https?|wss?)://", re.IGNORECASE)
_PROTOCOL_REL_ATTR_RE = re.compile(
    r"""(?:src|href|action|data|poster|srcset|formaction)\s*=\s*["']?\s*//[A-Za-z0-9.-]+""",
    re.IGNORECASE,
)
_PROTOCOL_REL_CSS_RE = re.compile(r"""url\(\s*["']?\s*//[A-Za-z0-9.-]+""", re.IGNORECASE)
_PROTOCOL_REL_JS_RE = re.compile(
    r"""(["'`])\s*//[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+(?::\d+)?(?:/[^"'`]*)?\1""",
    re.IGNORECASE,
)

_DEFAULT_PALETTE: dict[str, str] = {
    "bg": "#FFFFFF",
    "surface": "#F4F6FA",
    "ink": "#0F172A",
    "muted": "#475569",
    "line": "#CBD5E1",
    "accent": "#1D4ED8",
    "accent_secondary": "#0F766E",
    "highlight": "#D97706",
    "on_accent": "#FFFFFF",
    "on_highlight": "#0B1220",
}


def _strip_middle_dots(text: str) -> str:
    """Remove prohibited Korean middle-dot variants for clean copy."""
    out = text
    for ch in MIDDLE_DOT_CHARS:
        out = out.replace(ch, " ")
    return re.sub(r" {2,}", " ", out)


def _normalize_hex(color: Any, fallback: str) -> str:
    """Return uppercase #RRGGBB hex color or fallback."""
    if not isinstance(color, str):
        return fallback
    cleaned = color.strip()
    if not cleaned.startswith("#"):
        cleaned = f"#{cleaned}"
    if not _HEX_RE.fullmatch(cleaned):
        return fallback
    return cleaned.upper()


def _hex_to_rgb(color: str) -> tuple[int, int, int]:
    norm = _normalize_hex(color, "#000000")
    return int(norm[1:3], 16), int(norm[3:5], 16), int(norm[5:7], 16)


def _srgb_to_linear(channel: int) -> float:
    srgb = channel / 255.0
    if srgb <= 0.04045:
        return srgb / 12.92
    return ((srgb + 0.055) / 1.055) ** 2.4


def _relative_luminance(color: str) -> float:
    r, g, b = _hex_to_rgb(color)
    return 0.2126 * _srgb_to_linear(r) + 0.7152 * _srgb_to_linear(g) + 0.0722 * _srgb_to_linear(b)


def _contrast_ratio(fg: str, bg: str) -> float:
    l1 = _relative_luminance(fg)
    l2 = _relative_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _ensure_aa_on_color(bg_hex: str, candidate_fg: str | None = None) -> str:
    """Return a foreground color guaranteed to achieve >= 4.5:1 WCAG AA contrast on bg_hex."""
    if candidate_fg:
        cand = _normalize_hex(candidate_fg, "#0B1220")
        if _contrast_ratio(cand, bg_hex) >= 4.5:
            return cand
    white_ratio = _contrast_ratio("#FFFFFF", bg_hex)
    dark_ratio = _contrast_ratio("#0B1220", bg_hex)
    return "#FFFFFF" if white_ratio >= dark_ratio else "#0B1220"


def _resolve_profile_colors(profile_spec: dict[str, Any] | None) -> dict[str, Any]:
    """Resolve palette and typography from an optional apex83 profile_spec or flat dict."""
    raw_palette: dict[str, Any] = {}
    typography: dict[str, Any] = {
        "heading_font": "Pretendard",
        "body_font": "Pretendard",
        "mono_font": "JetBrains Mono",
    }
    series_colors: list[str] = [
        _DEFAULT_PALETTE["accent"],
        _DEFAULT_PALETTE["accent_secondary"],
        _DEFAULT_PALETTE["highlight"],
        "#475569",
        "#0F172A",
    ]
    if isinstance(profile_spec, dict):
        if isinstance(profile_spec.get("palette"), dict):
            raw_palette = profile_spec["palette"]
        else:
            raw_palette = profile_spec
        if isinstance(profile_spec.get("typography"), dict):
            typography.update(profile_spec["typography"])
        if isinstance(profile_spec.get("chart_series_colors"), list) and profile_spec["chart_series_colors"]:
            series_colors = [_normalize_hex(c, "#1D4ED8") for c in profile_spec["chart_series_colors"][:6]]

    palette = {
        key: _normalize_hex(raw_palette.get(key), default_val)
        for key, default_val in _DEFAULT_PALETTE.items()
    }
    palette["ink"] = _ensure_aa_on_color(palette["bg"], palette["ink"])
    palette["on_accent"] = _ensure_aa_on_color(palette["accent"], palette.get("on_accent"))
    palette["on_highlight"] = _ensure_aa_on_color(palette["highlight"], palette.get("on_highlight"))
    return {
        "palette": palette,
        "typography": typography,
        "series_colors": series_colors,
    }


def _scan_offline_html_violations(html_str: str, *, strict_offline: bool = True) -> list[str]:
    """Return a list of security/compatibility violations found in an HTML payload."""
    violations: list[str] = []
    if _IFRAME_RE.search(html_str):
        violations.append("Prohibited <iframe> element detected (Mac PowerPoint crash risk)")
    if strict_offline:
        scrubbed = _XMLNS_W3C_RE.sub("", html_str)
        if _EXTERNAL_SCHEME_RE.search(scrubbed):
            violations.append("External http(s):// or ws(s):// URL detected under strict_offline=True")
        if (
            _PROTOCOL_REL_ATTR_RE.search(scrubbed)
            or _PROTOCOL_REL_CSS_RE.search(scrubbed)
            or _PROTOCOL_REL_JS_RE.search(scrubbed)
        ):
            violations.append("Protocol-relative //domain URL detected under strict_offline=True")
    return violations


def inject_m365_fit_shim(
    html_str: str,
    width: int = DEFAULT_WIDTH,
    height: int = DEFAULT_HEIGHT,
    *,
    strict_offline: bool = True,
) -> str:
    """Validate offline HTML safety and inject the M365 responsive stage fit shim.

    - Rejects <iframe> elements (raises ValueError) to prevent Mac PowerPoint crashes.
    - When strict_offline=True, rejects external http://, https://, ws://, wss://,
      or protocol-relative //domain URLs (raises ValueError).
    - Injects CSS transform scaling stage (#m365-fit-stage), ResizeObserver fit loop,
      and logical mouse coordinate remapping (clientX/clientY) inside <head> after
      <meta charset>. Safe to call idempotently.
    """
    if not isinstance(html_str, str) or not html_str.strip():
        raise ValueError("html_str must be a non-empty string")
    if width <= 0 or height <= 0:
        raise ValueError("width and height must be positive integers")

    violations = _scan_offline_html_violations(html_str, strict_offline=strict_offline)
    if violations:
        raise ValueError("; ".join(violations))

    doc = html_str.replace("\r\n", "\n").replace("\r", "\n")

    # Normalize into full HTML5 document if caller passed a fragment.
    if not re.search(r"<\s*html\b", doc, re.IGNORECASE):
        doc = (
            "<!DOCTYPE html>\n"
            '<html lang="ko">\n'
            "<head>\n"
            '<meta charset="utf-8">\n'
            "</head>\n"
            "<body>\n"
            f"{doc}\n"
            "</body>\n"
            "</html>\n"
        )
    else:
        if not re.search(r"<\s*head\b", doc, re.IGNORECASE):
            doc = re.sub(
                r"(<\s*html\b[^>]*>)",
                r"\1\n<head>\n<meta charset=\"utf-8\">\n</head>",
                doc,
                count=1,
                flags=re.IGNORECASE,
            )
        if not re.search(r"<\s*meta\b[^>]*charset", doc, re.IGNORECASE):
            doc = re.sub(
                r"(<\s*head\b[^>]*>)",
                r'\1\n<meta charset="utf-8">',
                doc,
                count=1,
                flags=re.IGNORECASE,
            )
        if not re.search(r"<\s*body\b", doc, re.IGNORECASE):
            doc = re.sub(
                r"(</\s*head\s*>)",
                r"\1\n<body>",
                doc,
                count=1,
                flags=re.IGNORECASE,
            )
            if not re.search(r"</\s*body\s*>", doc, re.IGNORECASE):
                doc = re.sub(
                    r"(</\s*html\s*>)",
                    r"</body>\n\1",
                    doc,
                    count=1,
                    flags=re.IGNORECASE,
                )

    csp_tag = f'<meta http-equiv="Content-Security-Policy" content="{OFFLINE_CSP_CONTENT}">'
    if strict_offline and not re.search(r"Content-Security-Policy", doc, re.IGNORECASE):
        doc = re.sub(
            r"(<\s*meta\b[^>]*charset[^>]*>)",
            rf"\1\n{csp_tag}",
            doc,
            count=1,
            flags=re.IGNORECASE,
        )

    shim_style = (
        f'<style id="m365-fit-shim-style">\n'
        f"html, body {{\n"
        f"  margin: 0;\n"
        f"  padding: 0;\n"
        f"  width: 100%;\n"
        f"  height: 100%;\n"
        f"  overflow: hidden;\n"
        f"}}\n"
        f"#m365-fit-viewport {{\n"
        f"  position: relative;\n"
        f"  width: 100%;\n"
        f"  height: 100%;\n"
        f"  overflow: hidden;\n"
        f"}}\n"
        f"#m365-fit-stage, .m365-fit-stage {{\n"
        f"  position: relative;\n"
        f"  width: {width}px;\n"
        f"  height: {height}px;\n"
        f"  transform-origin: top left;\n"
        f"  will-change: transform;\n"
        f"  box-sizing: border-box;\n"
        f"}}\n"
        f"</style>"
    )

    shim_script = (
        '<script id="m365-fit-shim-script">\n'
        "(function () {\n"
        f"  var LOGICAL_W = {width};\n"
        f"  var LOGICAL_H = {height};\n"
        "  var state = { scale: 1, offsetX: 0, offsetY: 0, width: LOGICAL_W, height: LOGICAL_H };\n"
        "  window.__m365FitState = state;\n"
        "  window.__m365RemapCoords = function (clientX, clientY) {\n"
        "    var stage = document.getElementById('m365-fit-stage');\n"
        "    if (!stage) { return { x: clientX, y: clientY, clientX: clientX, clientY: clientY, scale: 1 }; }\n"
        "    var rect = stage.getBoundingClientRect();\n"
        "    var s = state.scale || (rect.width / LOGICAL_W) || 1;\n"
        "    return {\n"
        "      x: (clientX - rect.left) / s,\n"
        "      y: (clientY - rect.top) / s,\n"
        "      clientX: clientX,\n"
        "      clientY: clientY,\n"
        "      scale: s\n"
        "    };\n"
        "  };\n"
        "  window.__m365StageEvent = function (ev) {\n"
        "    var cx = ev && typeof ev.clientX === 'number' ? ev.clientX : 0;\n"
        "    var cy = ev && typeof ev.clientY === 'number' ? ev.clientY : 0;\n"
        "    return window.__m365RemapCoords(cx, cy);\n"
        "  };\n"
        "  function fitStage() {\n"
        "    var stage = document.getElementById('m365-fit-stage');\n"
        "    if (!stage) { return; }\n"
        "    var vw = window.innerWidth || document.documentElement.clientWidth || LOGICAL_W;\n"
        "    var vh = window.innerHeight || document.documentElement.clientHeight || LOGICAL_H;\n"
        "    var scale = Math.min(vw / LOGICAL_W, vh / LOGICAL_H);\n"
        "    if (!isFinite(scale) || scale <= 0) { scale = 1; }\n"
        "    var offsetX = (vw - LOGICAL_W * scale) / 2;\n"
        "    var offsetY = (vh - LOGICAL_H * scale) / 2;\n"
        "    state.scale = scale;\n"
        "    state.offsetX = offsetX;\n"
        "    state.offsetY = offsetY;\n"
        "    stage.style.transform = 'translate(' + offsetX.toFixed(2) + 'px, ' + offsetY.toFixed(2) + 'px) scale(' + scale.toFixed(6) + ')';\n"
        "    stage.setAttribute('data-scale', scale.toFixed(6));\n"
        "  }\n"
        "  function initFit() {\n"
        "    fitStage();\n"
        "    if (typeof ResizeObserver === 'function') {\n"
        "      var ro = new ResizeObserver(fitStage);\n"
        "      ro.observe(document.documentElement);\n"
        "    }\n"
        "    window.addEventListener('resize', fitStage);\n"
        "  }\n"
        "  if (document.readyState === 'loading') {\n"
        "    document.addEventListener('DOMContentLoaded', initFit);\n"
        "  } else {\n"
        "    initFit();\n"
        "  }\n"
        "})();\n"
        "</script>"
    )

    if 'id="m365-fit-shim-style"' not in doc:
        if re.search(r"<\s*meta\b[^>]*Content-Security-Policy[^>]*>", doc, re.IGNORECASE):
            doc = re.sub(
                r"(<\s*meta\b[^>]*Content-Security-Policy[^>]*>)",
                lambda m: f"{m.group(1)}\n{shim_style}\n{shim_script}",
                doc,
                count=1,
                flags=re.IGNORECASE,
            )
        elif re.search(r"<\s*meta\b[^>]*charset[^>]*>", doc, re.IGNORECASE):
            doc = re.sub(
                r"(<\s*meta\b[^>]*charset[^>]*>)",
                lambda m: f"{m.group(1)}\n{shim_style}\n{shim_script}",
                doc,
                count=1,
                flags=re.IGNORECASE,
            )
        else:
            doc = re.sub(
                r"(<\s*head\b[^>]*>)",
                lambda m: f"{m.group(1)}\n{shim_style}\n{shim_script}",
                doc,
                count=1,
                flags=re.IGNORECASE,
            )

    if 'id="m365-fit-stage"' not in doc and 'class="m365-fit-stage"' not in doc:
        body_open = re.search(r"<\s*body\b[^>]*>", doc, re.IGNORECASE)
        body_close = re.search(r"</\s*body\s*>", doc, re.IGNORECASE)
        if body_open and body_close and body_open.end() <= body_close.start():
            inner = doc[body_open.end():body_close.start()]
            wrapped = (
                f'\n<div id="m365-fit-viewport">\n'
                f'<div id="m365-fit-stage" class="m365-fit-stage" '
                f'data-logical-width="{width}" data-logical-height="{height}">\n'
                f"{inner.strip()}\n"
                f"</div>\n"
                f"</div>\n"
            )
            doc = doc[:body_open.end()] + wrapped + doc[body_close.start():]

    return doc


def _load_pil_font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    """Load a Korean-capable or sans-serif system font for Pillow fallback snapshots."""
    candidates = (
        [
            "C:/Windows/Fonts/malgunbd.ttf",
            "C:/Windows/Fonts/NanumGothicBold.ttf",
            "C:/Windows/Fonts/arialbd.ttf",
            "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ]
        if bold
        else [
            "C:/Windows/Fonts/malgun.ttf",
            "C:/Windows/Fonts/NanumGothic.ttf",
            "C:/Windows/Fonts/arial.ttf",
            "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]
    )
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size=size)
            except OSError:
                continue
    return ImageFont.load_default()


def _render_fallback_snapshot_png(
    title: str,
    subtitle: str = "",
    *,
    width: int = DEFAULT_WIDTH,
    height: int = DEFAULT_HEIGHT,
    accent_hex: str = "#1D4ED8",
    badge_text: str = "APEX V7.0.0 LIVE OFFICE WIDGET",
) -> bytes:
    """Render a crisp HiDPI Pillow fallback PNG snapshot for mc:Fallback / we:snapshot."""
    scale = 2 if width <= 1280 and height <= 720 else 1
    w, h = width * scale, height * scale
    img = Image.new("RGB", (w, h), (248, 250, 252))
    draw = ImageDraw.Draw(img)

    accent_rgb = _hex_to_rgb(accent_hex)
    # Top accent bar & outer card frame
    draw.rectangle([0, 0, w, 14 * scale], fill=accent_rgb)
    pad = 48 * scale
    draw.rounded_rectangle(
        [pad, 52 * scale, w - pad, h - pad],
        radius=18 * scale,
        fill=(255, 255, 255),
        outline=(203, 213, 225),
        width=2 * scale,
    )

    # Header badge
    badge_font = _load_pil_font(15 * scale, bold=True)
    title_font = _load_pil_font(34 * scale, bold=True)
    sub_font = _load_pil_font(18 * scale, bold=False)
    label_font = _load_pil_font(14 * scale, bold=False)

    bx, by = pad + 40 * scale, 96 * scale
    draw.rounded_rectangle([bx, by, bx + 330 * scale, by + 34 * scale], radius=8 * scale, fill=accent_rgb)
    draw.text((bx + 16 * scale, by + 8 * scale), badge_text, fill=(255, 255, 255), font=badge_font)

    safe_title = _strip_middle_dots(title or "Interactive Office Widget")[:64]
    safe_sub = _strip_middle_dots(
        subtitle or "M365 WebExtension (fa000000210) Fallback Snapshot"
    )[:90]
    draw.text((bx, by + 56 * scale), safe_title, fill=(15, 23, 42), font=title_font)
    draw.text((bx, by + 112 * scale), safe_sub, fill=(71, 85, 105), font=sub_font)

    # Crisp executive vector preview bars inside card
    chart_top = by + 180 * scale
    chart_bottom = h - pad - 96 * scale
    chart_left = bx
    chart_right = w - pad - 40 * scale
    draw.rounded_rectangle(
        [chart_left, chart_top, chart_right, chart_bottom],
        radius=12 * scale,
        fill=(244, 246, 250),
        outline=(226, 232, 240),
        width=max(1, scale),
    )

    bar_colors = [accent_rgb, (15, 118, 110), (217, 119, 6), (51, 65, 85), (37, 99, 235)]
    bar_ratios = [0.46, 0.62, 0.78, 0.91, 0.84]
    inner_w = chart_right - chart_left - 120 * scale
    inner_h = chart_bottom - chart_top - 80 * scale
    slot_w = inner_w // len(bar_ratios)
    bar_w = int(slot_w * 0.56)
    base_y = chart_bottom - 40 * scale
    for idx, ratio in enumerate(bar_ratios):
        x0 = chart_left + 60 * scale + idx * slot_w + (slot_w - bar_w) // 2
        y0 = int(base_y - inner_h * ratio)
        draw.rounded_rectangle([x0, y0, x0 + bar_w, base_y], radius=8 * scale, fill=bar_colors[idx % len(bar_colors)])
        draw.text((x0 + 6 * scale, base_y + 10 * scale), f"M{idx + 1}", fill=(71, 85, 105), font=label_font)

    draw.text(
        (bx, h - pad - 54 * scale),
        "Macro-Free M365 Interactive Embed | Static Fallback View (PNG)",
        fill=(100, 116, 139),
        font=label_font,
    )

    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def capture_html_snapshots(
    html_paths: list[str | Path],
    out_dir: str | Path,
    *,
    width: int = DEFAULT_WIDTH,
    height: int = DEFAULT_HEIGHT,
) -> list[dict[str, Any]]:
    """Capture HiDPI PNG snapshots from local HTML files using Playwright Chromium if available.

    Blocks all external network requests during capture; falls back cleanly with
    status='PLAYWRIGHT_UNAVAILABLE' when Playwright is not installed.
    """
    out_root = Path(out_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    results: list[dict[str, Any]] = []
    try:
        from playwright.sync_api import sync_playwright  # type: ignore
    except Exception:
        for idx, p in enumerate(html_paths, 1):
            src = Path(p)
            png_path = out_root / f"snapshot_{idx:02d}.png"
            png_bytes = _render_fallback_snapshot_png(src.stem, "Playwright unavailable fallback", width=width, height=height)
            png_path.write_bytes(png_bytes)
            results.append(
                {
                    "index": idx,
                    "html_path": str(src),
                    "snapshot_png": str(png_path),
                    "status": "PLAYWRIGHT_UNAVAILABLE",
                }
            )
        return results

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox"])
        try:
            context = browser.new_context(viewport={"width": width, "height": height}, device_scale_factor=2)

            def _block_external(route: Any) -> None:
                url = route.request.url.lower()
                if url.startswith("http://") or url.startswith("https://") or url.startswith("ws://") or url.startswith("wss://"):
                    route.abort()
                else:
                    route.continue_()

            context.route("**/*", _block_external)
            for idx, p in enumerate(html_paths, 1):
                src = Path(p).resolve()
                png_path = out_root / f"snapshot_{idx:02d}.png"
                page = context.new_page()
                try:
                    page.goto(src.as_uri(), wait_until="load")
                    page.wait_for_timeout(120)
                    page.screenshot(path=str(png_path), full_page=False)
                    results.append(
                        {
                            "index": idx,
                            "html_path": str(src),
                            "snapshot_png": str(png_path),
                            "status": "CAPTURED",
                        }
                    )
                finally:
                    page.close()
        finally:
            browser.close()
    return results


def _build_webextension_xml(
    shimmed_html: str,
    *,
    snapshot_rid: str = "rId1",
    title: str = "",
    guid_seed: str = "",
) -> bytes:
    """Build M365 we:webextension XML using catalog ID fa000000210."""
    we_guid = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, guid_seed or hashlib.sha256(shimmed_html.encode("utf-8")).hexdigest())).upper() + "}"
    # Encode contentBlockHtml as JSON string so XML attribute whitespace normalization never mutates newlines.
    encoded_html = json.dumps(shimmed_html, ensure_ascii=False)
    encoded_title = json.dumps(_strip_middle_dots(title or "Interactive Widget"), ensure_ascii=False)

    ET.register_namespace("we", NS_WE)
    ET.register_namespace("r", NS_R)
    root = ET.Element(f"{{{NS_WE}}}webextension", {"id": we_guid})
    ET.SubElement(
        root,
        f"{{{NS_WE}}}reference",
        {
            "id": M365_CATALOG_ID,
            "version": M365_VERSION,
            "store": M365_STORE_NAME,
            "storeType": M365_STORE_TYPE,
        },
    )
    ET.SubElement(root, f"{{{NS_WE}}}alternateReferences")
    props = ET.SubElement(root, f"{{{NS_WE}}}properties")
    ET.SubElement(props, f"{{{NS_WE}}}property", {"name": "contentBlockHtml", "value": encoded_html})
    ET.SubElement(props, f"{{{NS_WE}}}property", {"name": "contentBlockTitle", "value": encoded_title})
    ET.SubElement(root, f"{{{NS_WE}}}bindings")
    ET.SubElement(root, f"{{{NS_WE}}}snapshot", {f"{{{NS_R}}}id": snapshot_rid})

    xml_body = ET.tostring(root, encoding="unicode")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml_body).encode("utf-8")


def _build_rels_xml(entries: list[tuple[str, str, str]]) -> bytes:
    """Build an OOXML .rels document from (Id, Type, Target) tuples."""
    ET.register_namespace("", NS_RELS)
    root = ET.Element(f"{{{NS_RELS}}}Relationships")
    for rid, rel_type, target in entries:
        ET.SubElement(root, f"{{{NS_RELS}}}Relationship", {"Id": rid, "Type": rel_type, "Target": target})
    xml_body = ET.tostring(root, encoding="unicode")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml_body).encode("utf-8")


def _update_content_types_xml(ct_bytes: bytes, overrides: list[tuple[str, str]], defaults: list[tuple[str, str]]) -> bytes:
    """Add missing Default extensions and Override part names to [Content_Types].xml."""
    ET.register_namespace("", NS_CT)
    root = DefusedET.fromstring(ct_bytes)
    existing_defaults = {
        el.attrib.get("Extension", "").lower()
        for el in root
        if el.tag.endswith("Default")
    }
    for ext, ctype in defaults:
        if ext.lower() not in existing_defaults:
            ET.SubElement(root, f"{{{NS_CT}}}Default", {"Extension": ext, "ContentType": ctype})
            existing_defaults.add(ext.lower())

    existing_overrides = {
        el.attrib.get("PartName", "")
        for el in root
        if el.tag.endswith("Override")
    }
    for part_name, ctype in overrides:
        norm = part_name if part_name.startswith("/") else f"/{part_name}"
        if norm not in existing_overrides:
            ET.SubElement(root, f"{{{NS_CT}}}Override", {"PartName": norm, "ContentType": ctype})
            existing_overrides.add(norm)

    xml_body = ET.tostring(root, encoding="unicode")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml_body).encode("utf-8")


def _next_rid(rels_root: ET.Element) -> str:
    """Allocate next unused rIdN in an OOXML Relationships element."""
    used_nums: set[int] = set()
    for el in rels_root:
        rid = el.attrib.get("Id", "")
        m = re.fullmatch(r"rId(\d+)", rid)
        if m:
            used_nums.add(int(m.group(1)))
    nxt = 1
    while nxt in used_nums:
        nxt += 1
    return f"rId{nxt}"


def _read_slide_html(item: dict[str, Any]) -> str:
    """Extract raw HTML string from a slide item dict."""
    if "html" in item and item["html"] is not None:
        val = item["html"]
        if isinstance(val, Path):
            return val.read_text(encoding="utf-8")
        return str(val)
    if "html_path" in item and item["html_path"]:
        return Path(item["html_path"]).read_text(encoding="utf-8")
    raise ValueError("Slide item must include 'html' or 'html_path'")


def _read_snapshot_bytes(item: dict[str, Any], *, title: str, subtitle: str, width: int, height: int) -> bytes:
    """Resolve snapshot PNG bytes from item or generate clean Pillow fallback."""
    snap = item.get("snapshot_png")
    if isinstance(snap, (bytes, bytearray)) and len(snap) > 0:
        return bytes(snap)
    if isinstance(snap, (str, Path)) and str(snap).strip():
        p = Path(snap)
        if p.exists():
            return p.read_bytes()
    return _render_fallback_snapshot_png(title=title, subtitle=subtitle, width=width, height=height)


def build_interactive_pptx(
    slide_items: list[dict[str, Any]],
    out_pptx: str | Path,
    *,
    deck_title: str = "",
    width: int = DEFAULT_WIDTH,
    height: int = DEFAULT_HEIGHT,
) -> dict[str, Any]:
    """Build a macro-free M365 interactive .pptx using we:webextension fa000000210.

    Each slide embeds shimmed HTML in ppt/webextensions/webextensionN.xml, binds
    the snapshot image via we:snapshot, wraps <p:pic> in <mc:AlternateContent>,
    updates [Content_Types].xml, and remains reopenable by python-pptx.
    """
    if not slide_items:
        raise ValueError("slide_items must contain at least one slide")

    out_path = Path(out_pptx)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    prs = pptx.Presentation()
    prs.slide_width = Emu(width * EMU_PER_PIXEL)
    prs.slide_height = Emu(height * EMU_PER_PIXEL)
    if deck_title:
        prs.core_properties.title = _strip_middle_dots(deck_title)

    blank_layout = next(
        (lay for lay in prs.slide_layouts if "blank" in (lay.name or "").lower()),
        prs.slide_layouts[-1],
    )

    prepared: list[dict[str, Any]] = []
    for idx, item in enumerate(slide_items, 1):
        raw_html = _read_slide_html(item)
        shimmed_html = inject_m365_fit_shim(raw_html, width=width, height=height, strict_offline=True)
        title = _strip_middle_dots(str(item.get("title") or f"Interactive Slide {idx}"))
        subtitle = _strip_middle_dots(str(item.get("subtitle") or deck_title or "M365 Live Interactive Content"))
        notes = _strip_middle_dots(str(item.get("notes") or ""))
        png_bytes = _read_snapshot_bytes(item, title=title, subtitle=subtitle, width=width, height=height)

        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(io.BytesIO(png_bytes), Emu(0), Emu(0), prs.slide_width, prs.slide_height)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes

        prepared.append(
            {
                "index": idx,
                "title": title,
                "shimmed_html": shimmed_html,
                "png_bytes": png_bytes,
            }
        )

    base_buf = io.BytesIO()
    prs.save(base_buf)
    base_buf.seek(0)
    with zipfile.ZipFile(base_buf, "r") as zin:
        entries: dict[str, bytes] = {name: zin.read(name) for name in zin.namelist()}

    # Ensure zero vbaProject.bin
    for name in list(entries):
        if "vbaproject" in name.lower():
            del entries[name]

    ct_overrides: list[tuple[str, str]] = []
    cx_emu = width * EMU_PER_PIXEL
    cy_emu = height * EMU_PER_PIXEL

    for info in prepared:
        idx = info["index"]
        slide_part = f"ppt/slides/slide{idx}.xml"
        slide_rels_part = f"ppt/slides/_rels/slide{idx}.xml.rels"
        we_part = f"ppt/webextensions/webextension{idx}.xml"
        we_rels_part = f"ppt/webextensions/_rels/webextension{idx}.xml.rels"

        # Parse slide rels to locate the snapshot image target & allocate new rId for webextension
        rels_root = DefusedET.fromstring(entries[slide_rels_part])
        image_target = f"../media/image{idx}.png"
        for rel in rels_root:
            if rel.attrib.get("Type") == REL_TYPE_IMAGE:
                image_target = rel.attrib.get("Target", image_target)
                break

        we_rid = _next_rid(rels_root)
        ET.register_namespace("", NS_RELS)
        ET.SubElement(
            rels_root,
            f"{{{NS_RELS}}}Relationship",
            {
                "Id": we_rid,
                "Type": REL_TYPE_WEBEXTENSION,
                "Target": f"../webextensions/webextension{idx}.xml",
            },
        )
        entries[slide_rels_part] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            + ET.tostring(rels_root, encoding="unicode")
        ).encode("utf-8")

        # Create webextension XML + rels
        entries[we_part] = _build_webextension_xml(
            info["shimmed_html"],
            snapshot_rid="rId1",
            title=info["title"],
            guid_seed=f"slide-{idx}-{info['title']}-{hashlib.sha256(info['shimmed_html'].encode('utf-8')).hexdigest()}",
        )
        entries[we_rels_part] = _build_rels_xml(
            [("rId1", REL_TYPE_IMAGE, image_target)]
        )
        ct_overrides.append((f"/{we_part}", CT_WEBEXTENSION))

        # Wrap <p:pic> in <mc:AlternateContent><mc:Choice Requires="we pca">...</mc:Choice><mc:Fallback><p:pic>...</p:pic></mc:Fallback></mc:AlternateContent>
        sld_str = entries[slide_part].decode("utf-8")
        pic_start = sld_str.find("<p:pic>")
        if pic_start == -1:
            pic_start = sld_str.find("<p:pic ")
        pic_end = sld_str.find("</p:pic>")
        if pic_start == -1 or pic_end == -1:
            raise RuntimeError(f"Expected <p:pic> in {slide_part}")
        pic_end += len("</p:pic>")
        pic_xml = sld_str[pic_start:pic_end]

        existing_ids = [int(m) for m in re.findall(r'id="(\d+)"', sld_str)]
        gf_id = (max(existing_ids) + 1) if existing_ids else (100 + idx)

        alt_content_xml = (
            f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:we="{NS_WE}" xmlns:pca="{NS_PCA}">'
            f'<mc:Choice Requires="we pca">'
            f"<p:graphicFrame>"
            f"<p:nvGraphicFramePr>"
            f'<p:cNvPr id="{gf_id}" name="LiveOfficeWidget{idx}"/>'
            f"<p:cNvGraphicFramePr/>"
            f"<p:nvPr/>"
            f"</p:nvGraphicFramePr>"
            f"<p:xfrm>"
            f'<a:off x="0" y="0"/>'
            f'<a:ext cx="{cx_emu}" cy="{cy_emu}"/>'
            f"</p:xfrm>"
            f"<a:graphic>"
            f'<a:graphicData uri="{NS_WE}">'
            f'<we:webextension r:id="{we_rid}"/>'
            f"</a:graphicData>"
            f"</a:graphic>"
            f"</p:graphicFrame>"
            f"</mc:Choice>"
            f"<mc:Fallback>{pic_xml}</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        entries[slide_part] = (sld_str[:pic_start] + alt_content_xml + sld_str[pic_end:]).encode("utf-8")

    entries["[Content_Types].xml"] = _update_content_types_xml(
        entries["[Content_Types].xml"],
        ct_overrides,
        [("png", "image/png")],
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    validation = validate_interactive_pptx(out_path)
    if not validation["ok"]:
        raise RuntimeError(f"Generated PPTX failed OOXML validation: {validation['errors']}")

    return {
        "schema_version": SCHEMA_VERSION,
        "out_pptx": str(out_path),
        "slide_count": len(prepared),
        "webextension_count": validation["webextension_count"],
        "catalog_id": M365_CATALOG_ID,
        "macro_free": True,
        "validated": True,
    }


def chunk_base64_for_excel(b64_str: str) -> list[str]:
    """Split a Base64 string into Excel-safe chunks.

    - Standard max length is 32000 chars (below Excel's 32,767 cell text limit).
    - Any chunk beginning with '+' is capped at <= 8000 chars to avoid Excel's
      '+ > 8191 chars' Out-of-Memory parser bug.
    """
    if not isinstance(b64_str, str):
        raise ValueError("b64_str must be a string")
    chunks: list[str] = []
    pos = 0
    total = len(b64_str)
    while pos < total:
        limit = XL_PLUS_SAFE_CHARS if b64_str[pos] == "+" else XL_MAX_CELL_CHARS
        chunks.append(b64_str[pos:pos + limit])
        pos += limit
    return chunks


def _populate_workbook_from_spec(spec: dict[str, Any]) -> openpyxl.Workbook:
    """Create an openpyxl Workbook from a structured dict spec, preserving formulas."""
    wb = openpyxl.Workbook()
    sheets = spec.get("sheets")
    if isinstance(sheets, list) and sheets:
        # Remove initial default sheet after creating defined sheets
        default_ws = wb.active
        for idx, sheet_spec in enumerate(sheets):
            name = _strip_middle_dots(str(sheet_spec.get("name") or f"Sheet{idx + 1}"))[:31]
            ws = default_ws if idx == 0 else wb.create_sheet(title=name)
            if idx == 0:
                ws.title = name
            headers = sheet_spec.get("headers")
            if isinstance(headers, list) and headers:
                ws.append([_strip_middle_dots(h) if isinstance(h, str) else h for h in headers])
            rows = sheet_spec.get("rows") or []
            for row in rows:
                if isinstance(row, (list, tuple)):
                    ws.append([_strip_middle_dots(v) if isinstance(v, str) and not v.startswith("=") else v for v in row])
            cells = sheet_spec.get("cells")
            if isinstance(cells, dict):
                for coord, val in cells.items():
                    ws[coord] = _strip_middle_dots(val) if isinstance(val, str) and not val.startswith("=") else val
            col_widths = sheet_spec.get("column_widths")
            if isinstance(col_widths, dict):
                for col_letter, col_w in col_widths.items():
                    ws.column_dimensions[str(col_letter)].width = float(col_w)
    elif isinstance(sheets, dict) and sheets:
        first = True
        for s_name, rows in sheets.items():
            ws = wb.active if first else wb.create_sheet(title=str(s_name)[:31])
            if first:
                ws.title = str(s_name)[:31]
                first = False
            for row in rows or []:
                ws.append(list(row))
    else:
        ws = wb.active
        if spec.get("sheet_name"):
            ws.title = _strip_middle_dots(str(spec["sheet_name"]))[:31]
        for row in spec.get("rows") or [["Metric", "Value"], ["Target", 25000000]]:
            ws.append(list(row))
    return wb


def _resolve_target_sheet_drawing(entries: dict[str, bytes], target_sheet_idx: int) -> tuple[str, str]:
    """Locate the drawing XML and rels paths for a 1-based worksheet index."""
    sheet_rels = f"xl/worksheets/_rels/sheet{target_sheet_idx}.xml.rels"
    if sheet_rels in entries:
        rels_root = DefusedET.fromstring(entries[sheet_rels])
        for rel in rels_root:
            if rel.attrib.get("Type") == REL_TYPE_DRAWING:
                tgt = rel.attrib.get("Target", "")
                if tgt.startswith("/"):
                    drawing_part = tgt.lstrip("/")
                else:
                    drawing_part = posixpath.normpath(posixpath.join("xl/worksheets", tgt))
                d_dir, d_base = posixpath.split(drawing_part)
                drawing_rels = posixpath.join(d_dir, "_rels", f"{d_base}.rels")
                return drawing_part, drawing_rels
    return "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels"


def build_interactive_xlsx(
    base_xlsx_or_spec: str | Path | dict[str, Any],
    widget_html: str,
    out_xlsx: str | Path,
    *,
    snapshot_png: str | Path | None = None,
    embed_very_hidden_chunks: bool = True,
) -> dict[str, Any]:
    """Build a macro-free interactive Excel .xlsx workbook preserving sheets & formulas.

    Injects xl/webextensions/webextension1.xml (fa000000210), wraps the drawing
    anchor in mc:AlternateContent with PNG mc:Fallback, and optionally stores
    Base64 HTML chunks in a veryHidden 'xlhtml_data' sheet (<=32000 chars, or
    <=8000 chars when a chunk starts with '+').
    """
    shimmed_html = inject_m365_fit_shim(widget_html, width=DEFAULT_WIDTH, height=DEFAULT_HEIGHT, strict_offline=True)
    out_path = Path(out_xlsx)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    if isinstance(base_xlsx_or_spec, dict):
        wb = _populate_workbook_from_spec(base_xlsx_or_spec)
        target_sheet_name = base_xlsx_or_spec.get("target_sheet")
    elif isinstance(base_xlsx_or_spec, (str, Path)):
        src_path = Path(base_xlsx_or_spec)
        if not src_path.exists():
            raise FileNotFoundError(f"Base XLSX not found: {src_path}")
        wb = openpyxl.load_workbook(src_path)
        target_sheet_name = None
    else:
        raise TypeError("base_xlsx_or_spec must be a file path or spec dict")

    # Select target visible sheet
    if target_sheet_name and target_sheet_name in wb.sheetnames:
        ws_target = wb[target_sheet_name]
    else:
        visible_sheets = [s for s in wb.worksheets if s.sheet_state == "visible" and s.title != "xlhtml_data"]
        ws_target = visible_sheets[0] if visible_sheets else wb.worksheets[0]

    target_sheet_idx = wb.worksheets.index(ws_target) + 1

    if snapshot_png is not None:
        if isinstance(snapshot_png, (bytes, bytearray)):
            png_bytes = bytes(snapshot_png)
        else:
            png_bytes = Path(snapshot_png).read_bytes()
    else:
        png_bytes = _render_fallback_snapshot_png(
            title="Live Excel Interactive Simulator",
            subtitle="M365 WebExtension (fa000000210) + Formula Bound Model",
        )

    xl_img = XLImage(io.BytesIO(png_bytes))
    xl_img.width = 640
    xl_img.height = 360
    ws_target.add_image(xl_img, "E2")

    chunk_count = 0
    if embed_very_hidden_chunks:
        if "xlhtml_data" in wb.sheetnames:
            del wb["xlhtml_data"]
        ws_data = wb.create_sheet("xlhtml_data")
        ws_data.sheet_state = "veryHidden"
        b64_payload = base64.b64encode(shimmed_html.encode("utf-8")).decode("ascii")
        chunks = chunk_base64_for_excel(b64_payload)
        chunk_count = len(chunks)
        sha = hashlib.sha256(shimmed_html.encode("utf-8")).hexdigest()

        ws_data["A1"] = "XLHTML_B64_CHUNKS"
        ws_data["B1"] = chunk_count
        ws_data["C1"] = sha
        ws_data["D1"] = M365_CATALOG_ID
        for row_idx, chunk in enumerate(chunks, start=2):
            cell = ws_data.cell(row=row_idx, column=1, value=chunk)
            cell.data_type = "s"

    base_buf = io.BytesIO()
    wb.save(base_buf)
    base_buf.seek(0)
    with zipfile.ZipFile(base_buf, "r") as zin:
        entries: dict[str, bytes] = {name: zin.read(name) for name in zin.namelist()}

    for name in list(entries):
        if "vbaproject" in name.lower():
            del entries[name]

    drawing_part, drawing_rels_part = _resolve_target_sheet_drawing(entries, target_sheet_idx)
    if drawing_part not in entries or drawing_rels_part not in entries:
        raise RuntimeError(f"Drawing parts missing for target sheet: {drawing_part}")

    drawing_rels_root = DefusedET.fromstring(entries[drawing_rels_part])
    image_targets = [
        rel.attrib.get("Target", "")
        for rel in drawing_rels_root
        if rel.attrib.get("Type") == REL_TYPE_IMAGE
    ]
    raw_img_target = image_targets[-1] if image_targets else "/xl/media/image1.png"
    norm_img_part = raw_img_target.lstrip("/") if raw_img_target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(drawing_part), raw_img_target)
    )
    we_to_img_rel = posixpath.relpath(norm_img_part, "xl/webextensions")

    we_rid = _next_rid(drawing_rels_root)
    ET.register_namespace("", NS_RELS)
    ET.SubElement(
        drawing_rels_root,
        f"{{{NS_RELS}}}Relationship",
        {
            "Id": we_rid,
            "Type": REL_TYPE_WEBEXTENSION,
            "Target": "../webextensions/webextension1.xml",
        },
    )
    entries[drawing_rels_part] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        + ET.tostring(drawing_rels_root, encoding="unicode")
    ).encode("utf-8")

    we_part = "xl/webextensions/webextension1.xml"
    we_rels_part = "xl/webextensions/_rels/webextension1.xml.rels"
    entries[we_part] = _build_webextension_xml(
        shimmed_html,
        snapshot_rid="rId1",
        title="Excel Live Interactive Widget",
        guid_seed=f"xlsx-{hashlib.sha256(shimmed_html.encode('utf-8')).hexdigest()}",
    )
    entries[we_rels_part] = _build_rels_xml([("rId1", REL_TYPE_IMAGE, we_to_img_rel)])

    # Wrap last anchor (<oneCellAnchor> or <twoCellAnchor>) in drawing XML inside <mc:AlternateContent>
    dr_str = entries[drawing_part].decode("utf-8")
    anchor_matches = list(re.finditer(r"<(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)\b[\s\S]*?</(?:xdr:)?(?:oneCellAnchor|twoCellAnchor)>", dr_str))
    if not anchor_matches:
        raise RuntimeError(f"No drawing anchor found in {drawing_part}")
    last_anchor = anchor_matches[-1]
    anchor_xml = last_anchor.group(0)

    ac_xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:we="{NS_WE}">'
        f'<mc:Choice Requires="we">'
        f'<xdr:twoCellAnchor xmlns:xdr="{NS_XDR}">'
        f"<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        f"<xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        f'<xdr:graphicFrame macro="">'
        f"<xdr:nvGraphicFramePr>"
        f'<xdr:cNvPr id="901" name="ExcelLiveWidget1"/>'
        f"<xdr:cNvGraphicFramePr/>"
        f"</xdr:nvGraphicFramePr>"
        f'<xdr:xfrm><a:off xmlns:a="{NS_A}" x="0" y="0"/><a:ext xmlns:a="{NS_A}" cx="0" cy="0"/></xdr:xfrm>'
        f'<a:graphic xmlns:a="{NS_A}">'
        f'<a:graphicData uri="{NS_WE}">'
        f'<we:webextension xmlns:r="{NS_R}" r:id="{we_rid}"/>'
        f"</a:graphicData>"
        f"</a:graphic>"
        f"</xdr:graphicFrame>"
        f"<xdr:clientData/>"
        f"</xdr:twoCellAnchor>"
        f"</mc:Choice>"
        f"<mc:Fallback>{anchor_xml}</mc:Fallback>"
        f"</mc:AlternateContent>"
    )
    entries[drawing_part] = (
        dr_str[:last_anchor.start()] + ac_xml + dr_str[last_anchor.end():]
    ).encode("utf-8")

    entries["[Content_Types].xml"] = _update_content_types_xml(
        entries["[Content_Types].xml"],
        [(f"/{we_part}", CT_WEBEXTENSION)],
        [("png", "image/png")],
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    validation = validate_interactive_xlsx(out_path)
    if not validation["ok"]:
        raise RuntimeError(f"Generated XLSX failed OOXML validation: {validation['errors']}")

    return {
        "schema_version": SCHEMA_VERSION,
        "out_xlsx": str(out_path),
        "sheet_names": wb.sheetnames,
        "target_sheet": ws_target.title,
        "very_hidden_chunks": chunk_count,
        "catalog_id": M365_CATALOG_ID,
        "macro_free": True,
        "validated": True,
    }


def render_paper_stack_3d_slide(
    title: str,
    subtitle: str,
    series_by_scenario: dict[str, list[dict[str, Any]]],
    *,
    target_value: float,
    unit: str = "억원",
    profile_spec: dict[str, Any] | None = None,
) -> str:
    """Render a clean-room 3D perspective paper-stack KPI/budget/score slide widget.

    Supports -40deg..+40deg rotation slider + pointer drag, scenario toggles,
    live target threshold input, WCAG AA contrast colors, zero <iframe>, and
    zero external URLs.
    """
    if not series_by_scenario:
        raise ValueError("series_by_scenario must contain at least one scenario")

    resolved = _resolve_profile_colors(profile_spec)
    pal = resolved["palette"]
    typo = resolved["typography"]
    series_colors = resolved["series_colors"]

    clean_title = _strip_middle_dots(title)
    clean_subtitle = _strip_middle_dots(subtitle)
    clean_unit = _strip_middle_dots(unit)

    normalized_scenarios: dict[str, list[dict[str, Any]]] = {}
    for s_name, items in series_by_scenario.items():
        clean_sname = _strip_middle_dots(str(s_name))
        norm_items: list[dict[str, Any]] = []
        for idx, pt in enumerate(items):
            lbl = _strip_middle_dots(str(pt.get("label") or pt.get("name") or f"P{idx + 1}"))
            val = float(pt.get("value", 0.0))
            note = _strip_middle_dots(str(pt.get("note") or ""))
            norm_items.append({"label": lbl, "value": val, "note": note})
        normalized_scenarios[clean_sname] = norm_items

    data_json = json.dumps(
        {
            "scenarios": normalized_scenarios,
            "targetValue": float(target_value),
            "unit": clean_unit,
            "colors": series_colors,
            "onAccent": pal["on_accent"],
            "onHighlight": pal["on_highlight"],
            "accent": pal["accent"],
            "highlight": pal["highlight"],
        },
        ensure_ascii=False,
    ).replace("</", "<\\/")

    scenario_names = list(normalized_scenarios.keys())
    scenario_btns = "\n".join(
        f'<button type="button" class="sc-btn{" active" if i == 0 else ""}" data-scenario="{html_lib.escape(name)}">{html_lib.escape(name)}</button>'
        for i, name in enumerate(scenario_names)
    )

    heading_font = html_lib.escape(str(typo.get("heading_font", "Pretendard")))
    body_font = html_lib.escape(str(typo.get("body_font", "Pretendard")))
    mono_font = html_lib.escape(str(typo.get("mono_font", "JetBrains Mono")))

    raw_html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<title>{html_lib.escape(clean_title)}</title>
<style>
:root {{
  --bg: {pal["bg"]};
  --surface: {pal["surface"]};
  --ink: {pal["ink"]};
  --muted: {pal["muted"]};
  --line: {pal["line"]};
  --accent: {pal["accent"]};
  --accent2: {pal["accent_secondary"]};
  --highlight: {pal["highlight"]};
  --on-accent: {pal["on_accent"]};
  --on-highlight: {pal["on_highlight"]};
  --rot-y: -16deg;
}}
* {{ box-sizing: border-box; }}
body {{
  background: var(--bg);
  color: var(--ink);
  font-family: "{body_font}", "Pretendard", "Malgun Gothic", sans-serif;
}}
.slide-shell {{
  width: 1280px;
  height: 720px;
  padding: 36px 44px 28px;
  background: var(--bg);
  color: var(--ink);
  display: flex;
  flex-direction: column;
  gap: 18px;
}}
.hdr {{
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
  border-bottom: 2px solid var(--line);
  padding-bottom: 14px;
}}
.hdr-left h1 {{
  margin: 0 0 6px;
  font-family: "{heading_font}", "Pretendard", sans-serif;
  font-size: 28px;
  font-weight: 800;
  letter-spacing: -0.02em;
  color: var(--ink);
}}
.hdr-left p {{
  margin: 0;
  font-size: 14px;
  color: var(--muted);
}}
.controls-bar {{
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 12px;
  background: var(--surface);
  border: 1px solid var(--line);
  border-radius: 12px;
  padding: 10px 16px;
}}
.sc-group {{
  display: flex;
  gap: 6px;
}}
.sc-btn {{
  border: 1px solid var(--line);
  background: var(--bg);
  color: var(--ink);
  padding: 7px 14px;
  border-radius: 8px;
  font-size: 13px;
  font-weight: 700;
  cursor: pointer;
}}
.sc-btn.active {{
  background: var(--accent);
  color: var(--on-accent);
  border-color: var(--accent);
}}
.ctrl-item {{
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 13px;
  color: var(--ink);
  font-weight: 600;
}}
.ctrl-item input[type="range"] {{
  width: 140px;
  accent-color: var(--accent);
}}
.ctrl-item input[type="number"] {{
  width: 110px;
  padding: 5px 8px;
  border: 1px solid var(--line);
  border-radius: 6px;
  font-family: "{mono_font}", monospace;
  font-size: 13px;
  color: var(--ink);
  background: var(--bg);
}}
.main-grid {{
  flex: 1;
  display: grid;
  grid-template-columns: 1fr 310px;
  gap: 20px;
  min-height: 0;
}}
.stage-card {{
  position: relative;
  background: var(--surface);
  border: 1px solid var(--line);
  border-radius: 16px;
  padding: 20px 24px;
  overflow: hidden;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  cursor: grab;
  user-select: none;
}}
.stage-card:active {{ cursor: grabbing; }}
.perspective-wrap {{
  flex: 1;
  display: flex;
  align-items: center;
  justify-content: center;
  perspective: 1100px;
}}
.stack-3d {{
  position: relative;
  width: 740px;
  height: 360px;
  transform-style: preserve-3d;
  transform: rotateY(var(--rot-y)) rotateX(6deg);
  transition: transform 0.08s ease-out;
  display: flex;
  align-items: flex-end;
  justify-content: space-around;
  padding: 36px 28px 28px;
  background: var(--bg);
  border: 1px solid var(--line);
  border-radius: 14px;
  box-shadow: 10px 14px 0 rgba(15, 23, 42, 0.08), 20px 28px 0 rgba(15, 23, 42, 0.04);
}}
.threshold-line {{
  position: absolute;
  left: 16px;
  right: 16px;
  border-top: 2px dashed var(--highlight);
  pointer-events: none;
  transform: translateZ(26px);
  display: flex;
  justify-content: flex-end;
}}
.threshold-tag {{
  margin-top: -22px;
  padding: 3px 8px;
  border-radius: 6px;
  background: var(--highlight);
  color: var(--on-highlight);
  font-size: 11px;
  font-weight: 800;
  font-family: "{mono_font}", monospace;
}}
.paper-col {{
  position: relative;
  width: 96px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 8px;
  transform-style: preserve-3d;
}}
.paper-slab {{
  width: 78px;
  border-radius: 10px 10px 4px 4px;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: flex-start;
  padding-top: 10px;
  font-weight: 800;
  font-size: 13px;
  font-family: "{mono_font}", monospace;
  transform: translateZ(18px);
  box-shadow: 6px 8px 0 rgba(15, 23, 42, 0.14);
  transition: height 0.25s ease;
}}
.paper-label {{
  font-size: 13px;
  font-weight: 700;
  color: var(--ink);
}}
.summary-rail {{
  background: var(--surface);
  border: 1px solid var(--line);
  border-radius: 16px;
  padding: 20px;
  display: flex;
  flex-direction: column;
  gap: 14px;
}}
.kpi-box {{
  background: var(--bg);
  border: 1px solid var(--line);
  border-radius: 12px;
  padding: 14px;
}}
.kpi-cap {{
  font-size: 12px;
  color: var(--muted);
  font-weight: 700;
}}
.kpi-val {{
  font-size: 26px;
  font-weight: 800;
  font-family: "{mono_font}", monospace;
  color: var(--ink);
  margin-top: 4px;
}}
.status-pill {{
  display: inline-block;
  padding: 6px 12px;
  border-radius: 999px;
  font-size: 12px;
  font-weight: 800;
  background: var(--accent);
  color: var(--on-accent);
}}
.status-pill.hit {{
  background: #065F46;
  color: #FFFFFF;
}}
.detail-list {{
  margin: 0;
  padding: 0;
  list-style: none;
  display: flex;
  flex-direction: column;
  gap: 8px;
  font-size: 13px;
}}
.detail-list li {{
  display: flex;
  justify-content: space-between;
  border-bottom: 1px dashed var(--line);
  padding-bottom: 6px;
}}
</style>
</head>
<body>
<div class="slide-shell">
  <header class="hdr">
    <div class="hdr-left">
      <h1>{html_lib.escape(clean_title)}</h1>
      <p>{html_lib.escape(clean_subtitle)}</p>
    </div>
    <span class="status-pill" id="goalBadge">목표 점검 중</span>
  </header>

  <div class="controls-bar">
    <div class="sc-group" id="scenarioButtons">
      {scenario_btns}
    </div>
    <label class="ctrl-item">
      <span>3D 회전 각도</span>
      <input id="rotSlider" type="range" min="-40" max="40" step="1" value="-16">
      <span id="rotValue">-16°</span>
    </label>
    <label class="ctrl-item">
      <span>목표 임계값 ({html_lib.escape(clean_unit)})</span>
      <input id="targetInput" type="number" step="any" value="{float(target_value):g}">
    </label>
  </div>

  <div class="main-grid">
    <div class="stage-card" id="dragStage" title="좌우 드래그로 3D 각도를 조절하세요">
      <div class="perspective-wrap">
        <div class="stack-3d" id="stack3d">
          <div class="threshold-line" id="thresholdLine">
            <span class="threshold-tag" id="thresholdTag">목표 {float(target_value):,.1f} {html_lib.escape(clean_unit)}</span>
          </div>
        </div>
      </div>
      <div style="font-size: 12px; color: var(--muted);">
        드래그 또는 슬라이더로 -40° ~ +40° 입체 원근을 회전하고 시나리오와 목표 임계값을 실시간 비교합니다.
      </div>
    </div>

    <aside class="summary-rail">
      <div class="kpi-box">
        <div class="kpi-cap">최고 달성치</div>
        <div class="kpi-val" id="peakKpi">0 {html_lib.escape(clean_unit)}</div>
      </div>
      <div class="kpi-box">
        <div class="kpi-cap">목표 대비 달성률</div>
        <div class="kpi-val" id="attainKpi">0%</div>
      </div>
      <ul class="detail-list" id="detailList"></ul>
    </aside>
  </div>
</div>

<script id="paperStackData" type="application/json">{data_json}</script>
<script>
(function () {{
  var cfg = JSON.parse(document.getElementById("paperStackData").textContent);
  var activeScenario = Object.keys(cfg.scenarios)[0];
  var rotSlider = document.getElementById("rotSlider");
  var rotValue = document.getElementById("rotValue");
  var targetInput = document.getElementById("targetInput");
  var stackEl = document.getElementById("stack3d");
  var dragStage = document.getElementById("dragStage");
  var thresholdLine = document.getElementById("thresholdLine");
  var thresholdTag = document.getElementById("thresholdTag");
  var peakKpi = document.getElementById("peakKpi");
  var attainKpi = document.getElementById("attainKpi");
  var goalBadge = document.getElementById("goalBadge");
  var detailList = document.getElementById("detailList");

  function setRotation(deg) {{
    var clamped = Math.max(-40, Math.min(40, Math.round(deg)));
    rotSlider.value = String(clamped);
    rotValue.textContent = clamped + "°";
    stackEl.style.setProperty("--rot-y", clamped + "deg");
    stackEl.style.transform = "rotateY(" + clamped + "deg) rotateX(6deg)";
  }}

  function renderChart() {{
    var series = cfg.scenarios[activeScenario] || [];
    var target = parseFloat(targetInput.value);
    if (!isFinite(target) || target <= 0) {{ target = cfg.targetValue || 1; }}
    var maxVal = Math.max(target * 1.15, 1);
    series.forEach(function (pt) {{
      if (pt.value > maxVal) {{ maxVal = pt.value * 1.1; }}
    }});

    // Remove existing columns
    var oldCols = stackEl.querySelectorAll(".paper-col");
    oldCols.forEach(function (el) {{ el.remove(); }});
    detailList.innerHTML = "";

    var chartHeight = 250;
    var thresholdBottom = Math.max(28, Math.min(310, 28 + (target / maxVal) * chartHeight));
    thresholdLine.style.bottom = thresholdBottom.toFixed(1) + "px";
    thresholdTag.textContent = "목표 " + target.toLocaleString("ko-KR") + " " + cfg.unit;

    var peak = 0;
    series.forEach(function (pt, idx) {{
      if (pt.value > peak) {{ peak = pt.value; }}
      var col = document.createElement("div");
      col.className = "paper-col";

      var slab = document.createElement("div");
      slab.className = "paper-slab";
      var h = Math.max(36, Math.round((pt.value / maxVal) * chartHeight));
      var hit = pt.value >= target;
      var bgColor = hit ? cfg.highlight : cfg.colors[idx % cfg.colors.length];
      var fgColor = hit ? cfg.onHighlight : cfg.onAccent;
      slab.style.height = h + "px";
      slab.style.background = bgColor;
      slab.style.color = fgColor;
      slab.textContent = pt.value.toLocaleString("ko-KR");

      var lbl = document.createElement("div");
      lbl.className = "paper-label";
      lbl.textContent = pt.label;

      col.appendChild(slab);
      col.appendChild(lbl);
      stackEl.appendChild(col);

      var li = document.createElement("li");
      li.innerHTML = "<span>" + pt.label + "</span><strong>" + pt.value.toLocaleString("ko-KR") + " " + cfg.unit + "</strong>";
      detailList.appendChild(li);
    }});

    peakKpi.textContent = peak.toLocaleString("ko-KR") + " " + cfg.unit;
    var pct = target > 0 ? Math.round((peak / target) * 100) : 0;
    attainKpi.textContent = pct + "%";
    if (peak >= target) {{
      goalBadge.textContent = "목표 달성 (" + pct + "%)";
      goalBadge.className = "status-pill hit";
    }} else {{
      goalBadge.textContent = "목표 미달 (" + pct + "%)";
      goalBadge.className = "status-pill";
    }}
  }}

  document.getElementById("scenarioButtons").addEventListener("click", function (ev) {{
    var btn = ev.target.closest(".sc-btn");
    if (!btn) {{ return; }}
    activeScenario = btn.getAttribute("data-scenario");
    document.querySelectorAll(".sc-btn").forEach(function (b) {{
      b.classList.toggle("active", b === btn);
    }});
    renderChart();
  }});

  rotSlider.addEventListener("input", function () {{
    setRotation(parseFloat(rotSlider.value));
  }});

  targetInput.addEventListener("input", renderChart);

  var dragging = false;
  var startX = 0;
  var startRot = -16;
  dragStage.addEventListener("pointerdown", function (ev) {{
    dragging = true;
    var pt = window.__m365StageEvent ? window.__m365StageEvent(ev) : {{ x: ev.clientX }};
    startX = pt.x;
    startRot = parseFloat(rotSlider.value) || 0;
  }});
  window.addEventListener("pointermove", function (ev) {{
    if (!dragging) {{ return; }}
    var pt = window.__m365StageEvent ? window.__m365StageEvent(ev) : {{ x: ev.clientX }};
    var delta = (pt.x - startX) * 0.16;
    setRotation(startRot + delta);
  }});
  window.addEventListener("pointerup", function () {{ dragging = false; }});

  setRotation(-16);
  renderChart();
}})();
</script>
</body>
</html>
"""
    return inject_m365_fit_shim(raw_html, width=DEFAULT_WIDTH, height=DEFAULT_HEIGHT, strict_offline=True)


def _build_whatif_drivers(base_metrics: dict[str, Any]) -> tuple[list[dict[str, Any]], float]:
    """Normalize arbitrary base_metrics dict into interactive slider drivers."""
    raw_drivers = base_metrics.get("drivers")
    fixed_offset = float(base_metrics.get("fixed_cost", 0.0) or 0.0)
    if isinstance(raw_drivers, list) and raw_drivers:
        out: list[dict[str, Any]] = []
        for idx, drv in enumerate(raw_drivers):
            val = float(drv.get("value", 100.0))
            weight = float(drv.get("weight", 1.0))
            d_min = float(drv.get("min", max(0.0, val * 0.2)))
            d_max = float(drv.get("max", max(d_min + 10.0, val * 2.5 if val > 0 else 1000.0)))
            step = float(drv.get("step", max(1.0, round((d_max - d_min) / 100.0, 2))))
            out.append(
                {
                    "id": str(drv.get("id") or f"drv_{idx + 1}"),
                    "label": _strip_middle_dots(str(drv.get("label") or f"항목 {idx + 1}")),
                    "value": val,
                    "min": d_min,
                    "max": d_max,
                    "step": step,
                    "weight": weight,
                    "unit": _strip_middle_dots(str(drv.get("unit") or "")),
                }
            )
        return out, fixed_offset

    # Flat numeric metrics dict fallback
    drivers: list[dict[str, Any]] = []
    for idx, (k, v) in enumerate(base_metrics.items()):
        if isinstance(v, (int, float)) and not isinstance(v, bool) and k != "fixed_cost":
            val = float(v)
            d_min = 0.0 if val >= 0 else val * 2.0
            d_max = max(val * 2.5, 100.0) if val >= 0 else 0.0
            step = max(0.01, round((d_max - d_min) / 100.0, 2))
            drivers.append(
                {
                    "id": str(k),
                    "label": _strip_middle_dots(str(k)),
                    "value": val,
                    "min": d_min,
                    "max": d_max,
                    "step": step,
                    "weight": 1.0,
                    "unit": "",
                }
            )
    if not drivers:
        drivers = [
            {"id": "volume", "label": "계약 건수", "value": 800.0, "min": 100.0, "max": 3000.0, "step": 25.0, "weight": 20000.0, "unit": "건"},
            {"id": "upsell", "label": "추가 단가", "value": 4000000.0, "min": 0.0, "max": 15000000.0, "step": 250000.0, "weight": 1.0, "unit": "원"},
        ]
    return drivers, fixed_offset


def render_whatif_goalseek_widget(
    title: str,
    base_metrics: dict[str, Any],
    *,
    target_label: str = "목표 달성액",
    target_value: float = 25000000,
    profile_spec: dict[str, Any] | None = None,
) -> str:
    """Render an interactive Budget/SLA/EVM What-If & deterministic GoalSeek widget.

    Includes parameter sliders -> live recalculation -> deterministic GoalSeek
    button -> threshold-achieved dark-emerald celebration theme transition ->
    scenario table row append, with optional window.xl bridge auto-detection.
    """
    resolved = _resolve_profile_colors(profile_spec)
    pal = resolved["palette"]
    typo = resolved["typography"]

    clean_title = _strip_middle_dots(title)
    clean_target_label = _strip_middle_dots(target_label)
    drivers, fixed_offset = _build_whatif_drivers(base_metrics)

    payload_json = json.dumps(
        {
            "drivers": drivers,
            "fixedOffset": fixed_offset,
            "targetValue": float(target_value),
            "targetLabel": clean_target_label,
        },
        ensure_ascii=False,
    ).replace("</", "<\\/")

    heading_font = html_lib.escape(str(typo.get("heading_font", "Pretendard")))
    body_font = html_lib.escape(str(typo.get("body_font", "Pretendard")))
    mono_font = html_lib.escape(str(typo.get("mono_font", "JetBrains Mono")))

    raw_html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<title>{html_lib.escape(clean_title)}</title>
<style>
:root {{
  --bg: {pal["bg"]};
  --surface: {pal["surface"]};
  --ink: {pal["ink"]};
  --muted: {pal["muted"]};
  --line: {pal["line"]};
  --accent: {pal["accent"]};
  --on-accent: {pal["on_accent"]};
  --highlight: {pal["highlight"]};
  --on-highlight: {pal["on_highlight"]};
}}
* {{ box-sizing: border-box; }}
body {{
  background: var(--bg);
  color: var(--ink);
  font-family: "{body_font}", "Pretendard", "Malgun Gothic", sans-serif;
}}
.sim-shell {{
  width: 1280px;
  height: 720px;
  padding: 32px 40px;
  background: var(--bg);
  color: var(--ink);
  display: flex;
  flex-direction: column;
  gap: 18px;
  transition: background 0.35s ease, color 0.35s ease;
}}
.sim-shell.goal-achieved {{
  background: #042F2E;
  color: #ECFDF5;
  --surface: #064E3B;
  --ink: #FFFFFF;
  --muted: #A7F3D0;
  --line: #047857;
  --accent: #10B981;
  --on-accent: #022C22;
}}
.sim-hdr {{
  display: flex;
  justify-content: space-between;
  align-items: center;
  border-bottom: 2px solid var(--line);
  padding-bottom: 12px;
}}
.sim-hdr h1 {{
  margin: 0;
  font-family: "{heading_font}", "Pretendard", sans-serif;
  font-size: 26px;
  font-weight: 800;
  color: var(--ink);
}}
.bridge-chip {{
  padding: 6px 12px;
  border-radius: 999px;
  font-size: 12px;
  font-weight: 700;
  border: 1px solid var(--line);
  background: var(--surface);
  color: var(--ink);
}}
.sim-body {{
  flex: 1;
  display: grid;
  grid-template-columns: 520px 1fr;
  gap: 20px;
  min-height: 0;
}}
.panel {{
  background: var(--surface);
  border: 1px solid var(--line);
  border-radius: 16px;
  padding: 20px;
  display: flex;
  flex-direction: column;
  gap: 14px;
}}
.driver-list {{
  display: flex;
  flex-direction: column;
  gap: 12px;
  overflow-y: auto;
}}
.driver-row {{
  background: var(--bg);
  border: 1px solid var(--line);
  border-radius: 10px;
  padding: 10px 12px;
}}
.driver-top {{
  display: flex;
  justify-content: space-between;
  font-size: 13px;
  font-weight: 700;
  margin-bottom: 6px;
}}
.driver-row input[type="range"] {{
  width: 100%;
  accent-color: var(--accent);
}}
.action-row {{
  display: flex;
  gap: 10px;
  margin-top: auto;
}}
.btn-primary {{
  flex: 1;
  padding: 12px 16px;
  border: none;
  border-radius: 10px;
  background: var(--accent);
  color: var(--on-accent);
  font-size: 14px;
  font-weight: 800;
  cursor: pointer;
}}
.btn-secondary {{
  padding: 12px 16px;
  border: 1px solid var(--line);
  border-radius: 10px;
  background: var(--bg);
  color: var(--ink);
  font-size: 14px;
  font-weight: 700;
  cursor: pointer;
}}
.kpi-strip {{
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 12px;
}}
.kpi-card {{
  background: var(--bg);
  border: 1px solid var(--line);
  border-radius: 12px;
  padding: 14px;
}}
.kpi-card .cap {{
  font-size: 12px;
  color: var(--muted);
  font-weight: 700;
}}
.kpi-card .val {{
  font-size: 22px;
  font-weight: 800;
  font-family: "{mono_font}", monospace;
  color: var(--ink);
  margin-top: 6px;
}}
.goal-banner {{
  padding: 10px 14px;
  border-radius: 10px;
  font-size: 14px;
  font-weight: 800;
  background: var(--highlight);
  color: var(--on-highlight);
}}
.sim-shell.goal-achieved .goal-banner {{
  background: #10B981;
  color: #022C22;
}}
.log-wrap {{
  flex: 1;
  overflow-y: auto;
  background: var(--bg);
  border: 1px solid var(--line);
  border-radius: 12px;
  padding: 8px;
}}
table.log-tbl {{
  width: 100%;
  border-collapse: collapse;
  font-size: 12px;
}}
table.log-tbl th, table.log-tbl td {{
  padding: 8px 10px;
  border-bottom: 1px solid var(--line);
  text-align: left;
  color: var(--ink);
}}
table.log-tbl th {{
  font-weight: 800;
  color: var(--muted);
}}
</style>
</head>
<body>
<div class="sim-shell" id="simShell" data-goal-achieved="false">
  <header class="sim-hdr">
    <h1>{html_lib.escape(clean_title)}</h1>
    <span class="bridge-chip" id="bridgeStatus">독립 실행 모드</span>
  </header>

  <div class="sim-body">
    <section class="panel">
      <div style="font-size: 15px; font-weight: 800;">핵심 파라미터 조정 (What-If)</div>
      <div class="driver-list" id="driverList"></div>
      <div class="action-row">
        <button type="button" class="btn-primary" id="goalSeekBtn">GoalSeek 목표 자동 산출</button>
        <button type="button" class="btn-secondary" id="resetBtn">초기화</button>
      </div>
    </section>

    <section class="panel">
      <div class="kpi-strip">
        <div class="kpi-card">
          <div class="cap">현재 예측 결과</div>
          <div class="val" id="currentTotal">0</div>
        </div>
        <div class="kpi-card">
          <div class="cap">{html_lib.escape(clean_target_label)}</div>
          <div class="val" id="targetDisplay">{float(target_value):,.0f}</div>
        </div>
        <div class="kpi-card">
          <div class="cap">목표 대비 차이</div>
          <div class="val" id="gapDisplay">0</div>
        </div>
      </div>

      <div class="goal-banner" id="goalBanner">목표 임계값 도달 여부를 계산 중입니다.</div>

      <div class="log-wrap">
        <table class="log-tbl" id="scenarioLogTable">
          <thead>
            <tr>
              <th>유형</th>
              <th>산출 합계</th>
              <th>달성률</th>
              <th>상태</th>
            </tr>
          </thead>
          <tbody id="scenarioLogBody"></tbody>
        </table>
      </div>
    </section>
  </div>
</div>

<script id="whatifPayload" type="application/json">{payload_json}</script>
<script>
(function () {{
  var cfg = JSON.parse(document.getElementById("whatifPayload").textContent);
  var initialDrivers = cfg.drivers.map(function (d) {{ return Object.assign({{}}, d); }});
  var drivers = cfg.drivers.map(function (d) {{ return Object.assign({{}}, d); }});
  var simShell = document.getElementById("simShell");
  var driverList = document.getElementById("driverList");
  var currentTotalEl = document.getElementById("currentTotal");
  var gapDisplayEl = document.getElementById("gapDisplay");
  var goalBannerEl = document.getElementById("goalBanner");
  var logBodyEl = document.getElementById("scenarioLogBody");
  var bridgeStatusEl = document.getElementById("bridgeStatus");

  var hasXlBridge = (typeof window.xl !== "undefined" && window.xl !== null);
  if (hasXlBridge) {{
    bridgeStatusEl.textContent = "Excel 브리지 연결됨";
  }} else {{
    bridgeStatusEl.textContent = "독립 실행 모드";
  }}

  function computeTotal() {{
    var sum = cfg.fixedOffset || 0;
    for (var i = 0; i < drivers.length; i++) {{
      sum += drivers[i].value * drivers[i].weight;
    }}
    return sum;
  }}

  function appendLogRow(kind, total) {{
    var pct = cfg.targetValue > 0 ? ((total / cfg.targetValue) * 100).toFixed(1) + "%" : "100%";
    var ok = total >= cfg.targetValue;
    var tr = document.createElement("tr");
    tr.innerHTML =
      "<td>" + kind + "</td>" +
      "<td>" + Math.round(total).toLocaleString("ko-KR") + "</td>" +
      "<td>" + pct + "</td>" +
      "<td>" + (ok ? "목표 달성" : "조정 필요") + "</td>";
    logBodyEl.appendChild(tr);
  }}

  function updateDisplay() {{
    var total = computeTotal();
    var gap = total - cfg.targetValue;
    var achieved = total >= cfg.targetValue;
    currentTotalEl.textContent = Math.round(total).toLocaleString("ko-KR");
    gapDisplayEl.textContent = (gap >= 0 ? "+" : "") + Math.round(gap).toLocaleString("ko-KR");
    simShell.classList.toggle("goal-achieved", achieved);
    simShell.setAttribute("data-goal-achieved", achieved ? "true" : "false");
    if (achieved) {{
      goalBannerEl.textContent = "목표 임계값 달성 완료 (에메랄드 테마 전환)";
    }} else {{
      goalBannerEl.textContent = "목표까지 " + Math.abs(Math.round(gap)).toLocaleString("ko-KR") + " 부족합니다";
    }}
    if (hasXlBridge && typeof window.xl.sync === "function") {{
      try {{ window.xl.sync({{ total: total, achieved: achieved, drivers: drivers }}); }} catch (_e) {{}}
    }}
  }}

  function renderSliders() {{
    driverList.innerHTML = "";
    drivers.forEach(function (drv, idx) {{
      var row = document.createElement("div");
      row.className = "driver-row";
      var top = document.createElement("div");
      top.className = "driver-top";
      var lbl = document.createElement("span");
      lbl.textContent = drv.label;
      var valSpan = document.createElement("span");
      valSpan.id = "drvVal_" + idx;
      valSpan.textContent = drv.value.toLocaleString("ko-KR") + (drv.unit ? " " + drv.unit : "");
      top.appendChild(lbl);
      top.appendChild(valSpan);

      var rng = document.createElement("input");
      rng.type = "range";
      rng.min = String(drv.min);
      rng.max = String(drv.max);
      rng.step = String(drv.step);
      rng.value = String(drv.value);
      rng.setAttribute("data-idx", String(idx));
      rng.addEventListener("input", function () {{
        drv.value = parseFloat(rng.value);
        valSpan.textContent = drv.value.toLocaleString("ko-KR") + (drv.unit ? " " + drv.unit : "");
        updateDisplay();
      }});

      row.appendChild(top);
      row.appendChild(rng);
      driverList.appendChild(row);
    }});
  }}

  function runGoalSeek() {{
    var total = computeTotal();
    if (total < cfg.targetValue) {{
      // Deterministic GoalSeek: scale positive-weight drivers toward target within bounds
      for (var iter = 0; iter < 120; iter++) {{
        total = computeTotal();
        if (total >= cfg.targetValue) {{ break; }}
        var deficit = cfg.targetValue - total;
        var progressed = false;
        for (var i = 0; i < drivers.length; i++) {{
          var d = drivers[i];
          if (d.weight > 0 && d.value < d.max) {{
            var neededDelta = deficit / d.weight;
            var stepUp = Math.min(d.max - d.value, Math.max(d.step, neededDelta * 0.55));
            d.value = Math.min(d.max, Math.round((d.value + stepUp) / d.step) * d.step);
            progressed = true;
          }}
        }}
        if (!progressed) {{
          // Extend max cap of primary positive driver deterministically so GoalSeek always converges
          for (var j = 0; j < drivers.length; j++) {{
            if (drivers[j].weight > 0) {{
              var extra = Math.ceil((cfg.targetValue - computeTotal()) / drivers[j].weight);
              drivers[j].max = Math.max(drivers[j].max, drivers[j].value + extra + drivers[j].step);
              drivers[j].value = drivers[j].value + extra;
              break;
            }}
          }}
          break;
        }}
      }}
    }}
    renderSliders();
    updateDisplay();
    appendLogRow("GoalSeek 자동 산출", computeTotal());
  }}

  document.getElementById("goalSeekBtn").addEventListener("click", runGoalSeek);
  document.getElementById("resetBtn").addEventListener("click", function () {{
    drivers = initialDrivers.map(function (d) {{ return Object.assign({{}}, d); }});
    renderSliders();
    updateDisplay();
    appendLogRow("초기 기준값", computeTotal());
  }});

  renderSliders();
  updateDisplay();
  appendLogRow("초기 기준값", computeTotal());
}})();
</script>
</body>
</html>
"""
    return inject_m365_fit_shim(raw_html, width=DEFAULT_WIDTH, height=DEFAULT_HEIGHT, strict_offline=True)


def _extract_head_styles_body_scripts(shimmed_html: str) -> tuple[str, str, list[str]]:
    """Extract CSS styles, body inner markup, and non-shim inline scripts for Shadow DOM deck mounting."""
    styles: list[str] = []
    for m in re.finditer(r"<style\b([^>]*)>([\s\S]*?)</style>", shimmed_html, re.IGNORECASE):
        attrs, css_text = m.group(1), m.group(2)
        if "m365-fit-shim-style" in attrs:
            continue
        # Scope :root, html, and body selectors for Shadow DOM isolation
        scoped_css = re.sub(r"(?:(?<![\w-])(?:html|body)(?![\w-])|:root(?![\w-]))", ":host", css_text)
        styles.append(scoped_css)

    stage_match = re.search(
        r'<div\b[^>]*id=["\']m365-fit-stage["\'][^>]*>([\s\S]*)</div>\s*</div>\s*</body',
        shimmed_html,
        re.IGNORECASE,
    )
    if stage_match:
        body_inner = stage_match.group(1)
    else:
        bm = re.search(r"<body\b[^>]*>([\s\S]*?)</body>", shimmed_html, re.IGNORECASE)
        body_inner = bm.group(1) if bm else shimmed_html

    scripts: list[str] = []
    def _collect_script(match: re.Match[str]) -> str:
        attrs = match.group(1)
        code = match.group(2)
        if "m365-fit-shim-script" in attrs:
            return ""
        if 'type="application/json"' in attrs or "type='application/json'" in attrs:
            return match.group(0)
        scripts.append(code)
        return ""

    body_clean = re.sub(r"<script\b([^>]*)>([\s\S]*?)</script>", _collect_script, body_inner, flags=re.IGNORECASE)
    return "\n".join(styles), body_clean.strip(), scripts


def compile_standalone_deck_html(
    slide_items: list[dict[str, Any]],
    out_html: str | Path,
    *,
    deck_title: str = "",
) -> dict[str, Any]:
    """Compile a standalone 1280x720 multi-slide interactive HTML deck.

    Uses Shadow DOM mounting (ZERO <iframe> elements), keyboard navigation
    (ArrowLeft / ArrowRight / 1..9), ResizeObserver stage scaling, and strict
    offline CSP (connect-src 'none').
    """
    if not slide_items:
        raise ValueError("slide_items must contain at least one slide")

    out_path = Path(out_html)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    clean_deck_title = _strip_middle_dots(deck_title or "APEX Interactive Executive Deck")

    templates_html: list[str] = []
    hosts_html: list[str] = []
    slide_scripts_payload: list[list[str]] = []

    for idx, item in enumerate(slide_items):
        raw_html = _read_slide_html(item)
        shimmed = inject_m365_fit_shim(raw_html, width=DEFAULT_WIDTH, height=DEFAULT_HEIGHT, strict_offline=True)
        css_text, body_html, scripts = _extract_head_styles_body_scripts(shimmed)
        tpl_id = f"slide-tpl-{idx}"
        host_active = " active" if idx == 0 else ""
        templates_html.append(
            f'<template id="{tpl_id}">\n'
            f"<style>\n:host {{ display: block; width: 1280px; height: 720px; position: relative; overflow: hidden; }}\n{css_text}\n</style>\n"
            f"{body_html}\n"
            f"</template>"
        )
        hosts_html.append(f'<div class="slide-host{host_active}" data-slide-index="{idx}"></div>')
        slide_scripts_payload.append(scripts)

    scripts_json = json.dumps(slide_scripts_payload, ensure_ascii=False).replace("</", "<\\/")
    deck_html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="{OFFLINE_CSP_CONTENT}">
<title>{html_lib.escape(clean_deck_title)}</title>
<style>
* {{ box-sizing: border-box; }}
html, body {{
  margin: 0;
  padding: 0;
  width: 100%;
  height: 100%;
  overflow: hidden;
  background: #0F172A;
  font-family: "Pretendard", "Malgun Gothic", sans-serif;
}}
.deck-viewport {{
  position: relative;
  width: 100%;
  height: 100%;
  overflow: hidden;
}}
#deck-stage {{
  position: relative;
  width: 1280px;
  height: 720px;
  transform-origin: top left;
  background: #FFFFFF;
  box-shadow: 0 24px 60px rgba(0, 0, 0, 0.45);
}}
.slide-host {{
  position: absolute;
  inset: 0;
  width: 1280px;
  height: 720px;
  display: none;
}}
.slide-host.active {{
  display: block;
}}
.deck-hud {{
  position: fixed;
  left: 50%;
  bottom: 14px;
  transform: translateX(-50%);
  z-index: 9999;
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 6px 14px;
  border-radius: 999px;
  background: rgba(15, 23, 42, 0.88);
  color: #FFFFFF;
  border: 1px solid rgba(255, 255, 255, 0.18);
  font-size: 13px;
}}
.deck-hud button {{
  border: 1px solid rgba(255, 255, 255, 0.25);
  background: transparent;
  color: #FFFFFF;
  padding: 4px 10px;
  border-radius: 999px;
  cursor: pointer;
  font-weight: 700;
}}
</style>
</head>
<body>
<div class="deck-viewport">
  <div id="deck-stage" data-logical-width="1280" data-logical-height="720">
    {"".join(hosts_html)}
  </div>
</div>
<div class="deck-hud">
  <button type="button" id="prevBtn">이전</button>
  <span id="slideCounter">1 / {len(slide_items)}</span>
  <button type="button" id="nextBtn">다음</button>
</div>
{"".join(templates_html)}
<script id="deckScriptsData" type="application/json">{scripts_json}</script>
<script>
(function () {{
  var total = {len(slide_items)};
  var current = 0;
  var stage = document.getElementById("deck-stage");
  var counterEl = document.getElementById("slideCounter");
  var scriptsBySlide = JSON.parse(document.getElementById("deckScriptsData").textContent);
  var scaleState = {{ scale: 1 }};

  window.__m365StageEvent = function (ev) {{
    var rect = stage.getBoundingClientRect();
    var s = scaleState.scale || (rect.width / 1280) || 1;
    var cx = ev && typeof ev.clientX === "number" ? ev.clientX : 0;
    var cy = ev && typeof ev.clientY === "number" ? ev.clientY : 0;
    return {{ x: (cx - rect.left) / s, y: (cy - rect.top) / s, clientX: cx, clientY: cy, scale: s }};
  }};

  function fitDeck() {{
    var vw = window.innerWidth || document.documentElement.clientWidth || 1280;
    var vh = window.innerHeight || document.documentElement.clientHeight || 720;
    var scale = Math.min(vw / 1280, vh / 720);
    if (!isFinite(scale) || scale <= 0) {{ scale = 1; }}
    scaleState.scale = scale;
    var ox = (vw - 1280 * scale) / 2;
    var oy = (vh - 720 * scale) / 2;
    stage.style.transform = "translate(" + ox.toFixed(2) + "px, " + oy.toFixed(2) + "px) scale(" + scale.toFixed(6) + ")";
  }}

  function mountSlides() {{
    var hosts = document.querySelectorAll(".slide-host");
    hosts.forEach(function (host, idx) {{
      var tpl = document.getElementById("slide-tpl-" + idx);
      var shadow = host.attachShadow({{ mode: "open" }});
      shadow.appendChild(tpl.content.cloneNode(true));
      var docProxy = new Proxy(document, {{
        get: function (target, prop) {{
          if (prop === "getElementById") {{ return function (id) {{ return shadow.getElementById(id); }}; }}
          if (prop === "querySelector") {{ return function (sel) {{ return shadow.querySelector(sel); }}; }}
          if (prop === "querySelectorAll") {{ return function (sel) {{ return shadow.querySelectorAll(sel); }}; }}
          var val = target[prop];
          return typeof val === "function" ? val.bind(target) : val;
        }}
      }});
      var codes = scriptsBySlide[idx] || [];
      codes.forEach(function (code) {{
        var fn = new Function("document", "window", code);
        fn(docProxy, window);
      }});
    }});
  }}

  function showSlide(nextIdx) {{
    current = Math.max(0, Math.min(total - 1, nextIdx));
    document.querySelectorAll(".slide-host").forEach(function (h, i) {{
      h.classList.toggle("active", i === current);
    }});
    counterEl.textContent = (current + 1) + " / " + total;
  }}

  document.getElementById("prevBtn").addEventListener("click", function () {{ showSlide(current - 1); }});
  document.getElementById("nextBtn").addEventListener("click", function () {{ showSlide(current + 1); }});
  window.addEventListener("keydown", function (ev) {{
    if (ev.key === "ArrowRight" || ev.key === "PageDown") {{ showSlide(current + 1); }}
    else if (ev.key === "ArrowLeft" || ev.key === "PageUp") {{ showSlide(current - 1); }}
    else if (/^[1-9]$/.test(ev.key)) {{
      var n = parseInt(ev.key, 10) - 1;
      if (n < total) {{ showSlide(n); }}
    }}
  }});

  if (typeof ResizeObserver === "function") {{
    new ResizeObserver(fitDeck).observe(document.documentElement);
  }}
  window.addEventListener("resize", fitDeck);
  mountSlides();
  fitDeck();
  showSlide(0);
}})();
</script>
</body>
</html>
"""
    violations = _scan_offline_html_violations(deck_html, strict_offline=True)
    if violations:
        raise ValueError("; ".join(violations))

    out_path.write_text(deck_html, encoding="utf-8", newline="\n")
    return {
        "schema_version": SCHEMA_VERSION,
        "out_html": str(out_path),
        "slide_count": len(slide_items),
        "iframe_count": 0,
        "offline_verified": True,
    }


def _decode_content_block_html(raw_val: str) -> str:
    """Decode contentBlockHtml from a we:property value attribute."""
    if not isinstance(raw_val, str):
        return ""
    stripped = raw_val.strip()
    if stripped.startswith('"') and stripped.endswith('"'):
        try:
            decoded = json.loads(stripped)
            if isinstance(decoded, str):
                return decoded
        except json.JSONDecodeError:
            pass
    return raw_val


def _validate_ooxml_common(package_path: str | Path) -> dict[str, Any]:
    """Validate XML well-formedness, relationships, webextensions, and macro-freedom."""
    pkg = Path(package_path)
    errors: list[str] = []
    warnings: list[str] = []
    catalog_ids: list[str] = []
    html_payloads: list[str] = []
    xml_count = 0
    rels_count = 0

    if not pkg.exists():
        return {
            "ok": False,
            "valid": False,
            "errors": [f"File not found: {pkg}"],
            "warnings": [],
            "macro_free": False,
            "webextension_count": 0,
            "catalog_ids": [],
        }

    with zipfile.ZipFile(pkg, "r") as zf:
        names = set(zf.namelist())

        # 1. Macro-free check
        vba_bins = [n for n in names if "vbaproject" in n.lower()]
        if vba_bins:
            errors.append(f"VBA macro binary detected: {vba_bins}")

        # 2. Parse ALL .xml and .rels files via defusedxml
        parsed_docs: dict[str, ET.Element] = {}
        for name in sorted(names):
            low = name.lower()
            if low.endswith(".xml") or low.endswith(".rels"):
                try:
                    raw_bytes = zf.read(name)
                    root = DefusedET.fromstring(raw_bytes)
                    parsed_docs[name] = root
                    if low.endswith(".rels"):
                        rels_count += 1
                    else:
                        xml_count += 1
                except Exception as exc:
                    errors.append(f"XML parse error in {name}: {exc}")

        # 3. Verify 0 broken relationships across all .rels parts
        for rels_name, root in parsed_docs.items():
            if not rels_name.lower().endswith(".rels"):
                continue
            # Owner dir of <dir>/_rels/<file>.rels is <dir> (or "" for _rels/.rels)
            parts = rels_name.split("/")
            if len(parts) >= 2 and parts[-2] == "_rels":
                owner_dir = "/".join(parts[:-2])
            else:
                owner_dir = posixpath.dirname(rels_name)

            for rel in root:
                if not rel.tag.endswith("Relationship"):
                    continue
                target_mode = rel.attrib.get("TargetMode", "")
                target = rel.attrib.get("Target", "")
                if target_mode.lower() == "external":
                    errors.append(f"External relationship forbidden in {rels_name}: {target}")
                    continue
                if not target or target.startswith("#"):
                    continue
                if target.startswith("/"):
                    resolved = target.lstrip("/")
                else:
                    resolved = posixpath.normpath(posixpath.join(owner_dir, target))
                if resolved not in names:
                    errors.append(f"Broken relationship in {rels_name}: {target} -> {resolved}")

        # 4. Content types check
        ct_root = parsed_docs.get("[Content_Types].xml")
        ct_overrides: dict[str, str] = {}
        if ct_root is None:
            errors.append("Missing [Content_Types].xml")
        else:
            for el in ct_root:
                if el.tag.endswith("Override"):
                    ct_overrides[el.attrib.get("PartName", "")] = el.attrib.get("ContentType", "")

        # 5. Inspect webextension XML parts
        we_parts = sorted(n for n in parsed_docs if re.search(r"/webextensions/webextension\d+\.xml$", n))
        if not we_parts:
            errors.append("No webextensionN.xml parts found")

        for we_part in we_parts:
            expected_ct = ct_overrides.get(f"/{we_part}")
            if expected_ct != CT_WEBEXTENSION:
                errors.append(f"Missing or invalid ContentType for /{we_part}: {expected_ct!r}")

            we_root = parsed_docs[we_part]
            refs = [el for el in we_root.iter() if el.tag.endswith("reference")]
            if not refs:
                errors.append(f"Missing we:reference in {we_part}")
            for ref in refs:
                cid = ref.attrib.get("id", "")
                catalog_ids.append(cid)
                if cid != M365_CATALOG_ID:
                    errors.append(f"Unexpected catalog id in {we_part}: {cid!r} (expected {M365_CATALOG_ID!r})")
                if ref.attrib.get("storeType") != M365_STORE_TYPE:
                    errors.append(f"Unexpected storeType in {we_part}: {ref.attrib.get('storeType')!r}")

            snaps = [el for el in we_root.iter() if el.tag.endswith("snapshot")]
            if not snaps:
                errors.append(f"Missing we:snapshot in {we_part}")

            props = [el for el in we_root.iter() if el.tag.endswith("property")]
            html_prop = next((p for p in props if p.attrib.get("name") == "contentBlockHtml"), None)
            if html_prop is None:
                errors.append(f"Missing contentBlockHtml property in {we_part}")
            else:
                decoded = _decode_content_block_html(html_prop.attrib.get("value", ""))
                html_payloads.append(decoded)
                if "m365-fit-stage" not in decoded:
                    errors.append(f"contentBlockHtml in {we_part} missing m365-fit-stage shim")
                v_list = _scan_offline_html_violations(decoded, strict_offline=True)
                for v in v_list:
                    errors.append(f"Security violation in {we_part}: {v}")

    return {
        "ok": len(errors) == 0,
        "valid": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "macro_free": not any("VBA macro binary" in e for e in errors),
        "xml_parsed": xml_count,
        "rels_parsed": rels_count,
        "webextension_count": len(we_parts) if pkg.exists() else 0,
        "catalog_ids": catalog_ids,
        "html_payloads": html_payloads,
        "parsed_docs": parsed_docs if pkg.exists() else {},
    }


def validate_interactive_pptx(pptx_path: str | Path) -> dict[str, Any]:
    """Strictly validate an interactive M365 PPTX package using defusedxml and python-pptx."""
    base = _validate_ooxml_common(pptx_path)
    errors: list[str] = list(base["errors"])
    parsed_docs: dict[str, ET.Element] = base.pop("parsed_docs", {})
    base.pop("html_payloads", None)

    slide_parts = sorted(n for n in parsed_docs if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
    alt_content_count = 0
    for sp in slide_parts:
        s_root = parsed_docs[sp]
        alts = [el for el in s_root.iter() if el.tag == f"{{{NS_MC}}}AlternateContent"]
        if not alts:
            errors.append(f"Missing mc:AlternateContent in {sp}")
        else:
            alt_content_count += len(alts)
            has_choice = any(el.tag == f"{{{NS_MC}}}Choice" and "we" in el.attrib.get("Requires", "") for el in s_root.iter())
            has_fallback_pic = any(
                el.tag == f"{{{NS_MC}}}Fallback" and any(c.tag == f"{{{NS_P}}}pic" for c in el)
                for el in s_root.iter()
            )
            if not has_choice:
                errors.append(f"Missing mc:Choice Requires='we pca' in {sp}")
            if not has_fallback_pic:
                errors.append(f"Missing mc:Fallback <p:pic> in {sp}")

    reopen_ok = False
    slide_count = 0
    if Path(pptx_path).exists():
        try:
            prs = pptx.Presentation(str(pptx_path))
            slide_count = len(prs.slides)
            reopen_ok = True
        except Exception as exc:
            errors.append(f"python-pptx reopen failed: {exc}")

    base["errors"] = errors
    base["ok"] = len(errors) == 0
    base["valid"] = len(errors) == 0
    base["reopen_ok"] = reopen_ok
    base["slide_count"] = slide_count
    base["alternate_content_count"] = alt_content_count
    return base


def validate_interactive_xlsx(xlsx_path: str | Path) -> dict[str, Any]:
    """Strictly validate an interactive M365 XLSX package using defusedxml and openpyxl."""
    base = _validate_ooxml_common(xlsx_path)
    errors: list[str] = list(base["errors"])
    parsed_docs: dict[str, ET.Element] = base.pop("parsed_docs", {})
    base.pop("html_payloads", None)

    drawing_parts = sorted(n for n in parsed_docs if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n))
    if not drawing_parts:
        errors.append("No xl/drawings/drawingN.xml found")
    alt_content_count = 0
    for dp in drawing_parts:
        d_root = parsed_docs[dp]
        alts = [el for el in d_root.iter() if el.tag == f"{{{NS_MC}}}AlternateContent"]
        if alts:
            alt_content_count += len(alts)
    if drawing_parts and alt_content_count == 0:
        errors.append("Missing mc:AlternateContent in xl/drawings/drawing*.xml")

    reopen_ok = False
    sheet_names: list[str] = []
    very_hidden_ok = True
    chunk_count = 0
    if Path(xlsx_path).exists():
        try:
            wb = openpyxl.load_workbook(str(xlsx_path))
            sheet_names = list(wb.sheetnames)
            reopen_ok = True
            if "xlhtml_data" in wb.sheetnames:
                ws_data = wb["xlhtml_data"]
                if ws_data.sheet_state != "veryHidden":
                    very_hidden_ok = False
                    errors.append(f"xlhtml_data sheet_state must be 'veryHidden', got {ws_data.sheet_state!r}")
                chunks: list[str] = []
                for row_idx in range(2, ws_data.max_row + 1):
                    val = ws_data.cell(row=row_idx, column=1).value
                    if val is None:
                        continue
                    sval = str(val)
                    if len(sval) > XL_MAX_CELL_CHARS:
                        errors.append(f"xlhtml_data row {row_idx} exceeds {XL_MAX_CELL_CHARS} chars")
                    if sval.startswith("+") and len(sval) > XL_PLUS_SAFE_CHARS:
                        errors.append(
                            f"xlhtml_data row {row_idx} starts with '+' and exceeds {XL_PLUS_SAFE_CHARS} chars"
                        )
                    chunks.append(sval)
                chunk_count = len(chunks)
                try:
                    rebuilt = base64.b64decode("".join(chunks).encode("ascii")).decode("utf-8")
                    if "m365-fit-stage" not in rebuilt:
                        errors.append("Reassembled xlhtml_data HTML missing m365-fit-stage")
                except Exception as exc:
                    errors.append(f"xlhtml_data Base64 decode error: {exc}")
        except Exception as exc:
            errors.append(f"openpyxl reopen failed: {exc}")

    base["errors"] = errors
    base["ok"] = len(errors) == 0
    base["valid"] = len(errors) == 0
    base["reopen_ok"] = reopen_ok
    base["sheet_names"] = sheet_names
    base["very_hidden_ok"] = very_hidden_ok
    base["very_hidden_chunks"] = chunk_count
    base["alternate_content_count"] = alt_content_count
    return base


def emit_ltsc_job_manifest(
    slides_dir: str | Path,
    out_dir: str | Path,
    *,
    mode: str = "pphtml",
) -> dict[str, Any]:
    """Emit an opt-in LTSC job manifest (pphtml-job.json or xlhtml-job.json).

    Compatible with MIT-licensed Krocean/PPHTML-BD or Krocean/XLHTML-BD external
    workflows under security_policy='MACRO_OPT_IN_EXTERNAL_ONLY'. Generates zero
    VBA binaries.
    """
    norm_mode = mode.strip().lower()
    if norm_mode not in ("pphtml", "xlhtml"):
        raise ValueError(f"Unsupported LTSC manifest mode: {mode!r} (expected 'pphtml' or 'xlhtml')")

    src_dir = Path(slides_dir)
    if not src_dir.exists() or not src_dir.is_dir():
        raise FileNotFoundError(f"slides_dir does not exist: {src_dir}")

    dst_dir = Path(out_dir)
    dst_dir.mkdir(parents=True, exist_ok=True)

    html_files = sorted(
        p for p in src_dir.iterdir() if p.is_file() and p.suffix.lower() in (".html", ".htm")
    )
    if not html_files:
        raise ValueError(f"No .html/.htm files found in {src_dir}")

    entries: list[dict[str, Any]] = []
    for idx, hp in enumerate(html_files, 1):
        raw = hp.read_text(encoding="utf-8")
        shimmed = inject_m365_fit_shim(raw, strict_offline=True)
        entries.append(
            {
                "index": idx,
                "file": hp.name,
                "path": str(hp.resolve()),
                "sha256": hashlib.sha256(shimmed.encode("utf-8")).hexdigest(),
                "bytes": len(shimmed.encode("utf-8")),
                "offline_verified": True,
            }
        )

    manifest_name = "pphtml-job.json" if norm_mode == "pphtml" else "xlhtml-job.json"
    manifest_path = dst_dir / manifest_name
    manifest: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "mode": norm_mode,
        "target_toolchain": "Krocean/PPHTML-BD" if norm_mode == "pphtml" else "Krocean/XLHTML-BD",
        "license": "MIT",
        "security_policy": "MACRO_OPT_IN_EXTERNAL_ONLY",
        "macro_binary_generated": False,
        "catalog_id": M365_CATALOG_ID,
        "slides_dir": str(src_dir.resolve()),
        "out_dir": str(dst_dir.resolve()),
        "entry_count": len(entries),
        "entries": entries,
    }
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    manifest["manifest_path"] = str(manifest_path)
    return manifest


def _run_showcase_widgets(out_dir: str | Path) -> dict[str, Any]:
    """Generate clean-room showcase widgets, standalone HTML deck, PPTX, and XLSX."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    paper_html = render_paper_stack_3d_slide(
        title="차세대 AI 전환 투자 시나리오별 기대 성과",
        subtitle="3D 입체 원근 스택 기반 분기별 누적 성과 및 목표 임계값 시뮬레이션",
        series_by_scenario={
            "보수안": [
                {"label": "1분기", "value": 42},
                {"label": "2분기", "value": 68},
                {"label": "3분기", "value": 95},
                {"label": "4분기", "value": 124},
            ],
            "기준안": [
                {"label": "1분기", "value": 55},
                {"label": "2분기", "value": 89},
                {"label": "3분기", "value": 134},
                {"label": "4분기", "value": 172},
            ],
            "적극안": [
                {"label": "1분기", "value": 72},
                {"label": "2분기", "value": 118},
                {"label": "3분기", "value": 168},
                {"label": "4분기", "value": 215},
            ],
        },
        target_value=150,
        unit="억원",
    )
    whatif_html = render_whatif_goalseek_widget(
        title="프로젝트 목표 달성 What-If 시뮬레이터",
        base_metrics={
            "drivers": [
                {"id": "contracts", "label": "전환 계약 건수", "value": 750, "min": 200, "max": 2500, "step": 25, "weight": 20000, "unit": "건"},
                {"id": "add_on", "label": "부가 서비스 매출", "value": 3500000, "min": 0, "max": 12000000, "step": 250000, "weight": 1, "unit": "원"},
            ],
            "fixed_cost": 0,
        },
        target_label="목표 달성액",
        target_value=25000000,
    )

    paper_path = out / "paper_stack_3d.html"
    whatif_path = out / "whatif_goalseek.html"
    paper_path.write_text(paper_html, encoding="utf-8", newline="\n")
    whatif_path.write_text(whatif_html, encoding="utf-8", newline="\n")

    deck_res = compile_standalone_deck_html(
        [
            {"title": "3D 성과 스택", "html": paper_html},
            {"title": "What-If 목표 시뮬레이터", "html": whatif_html},
        ],
        out / "standalone_deck.html",
        deck_title="APEX V7.0.0 라이브 오피스 쇼케이스",
    )
    pptx_res = build_interactive_pptx(
        [
            {"title": "3D 성과 스택", "html": paper_html, "notes": "좌우 드래그 및 시나리오 버튼 조작 가능"},
            {"title": "What-If 목표 시뮬레이터", "html": whatif_html, "notes": "GoalSeek 버튼으로 목표 달성 검증"},
        ],
        out / "interactive_showcase.pptx",
        deck_title="APEX V7.0.0 라이브 오피스 쇼케이스",
    )
    xlsx_res = build_interactive_xlsx(
        {
            "sheets": [
                {
                    "name": "ExecutiveModel",
                    "headers": ["항목", "수량", "단가", "합계"],
                    "rows": [
                        ["전환 계약", 750, 20000, "=B2*C2"],
                        ["부가 서비스", 1, 3500000, "=B3*C3"],
                        ["총합계", "", "", "=SUM(D2:D3)"],
                    ],
                }
            ]
        },
        whatif_html,
        out / "interactive_showcase.xlsx",
    )
    return {
        "out_dir": str(out),
        "paper_stack_html": str(paper_path),
        "whatif_html": str(whatif_path),
        "standalone_deck": deck_res,
        "pptx": pptx_res,
        "xlsx": xlsx_res,
    }


def build_parser() -> argparse.ArgumentParser:
    """Create CLI argument parser for apex87_live_office_embed."""
    parser = argparse.ArgumentParser(description="APEX V7.0.0 Macro-Free Live Office Interactive Embed CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    p_pptx = sub.add_parser("embed-pptx", help="Build macro-free interactive PPTX from spec JSON or HTML files")
    p_pptx.add_argument("--spec", help="JSON spec file containing list of slide_items or {'slides': [...]}")
    p_pptx.add_argument("--html", nargs="*", help="One or more HTML files to embed as slides")
    p_pptx.add_argument("--out-pptx", required=True, help="Output .pptx file path")
    p_pptx.add_argument("--deck-title", default="", help="Deck title metadata")
    p_pptx.add_argument("--width", type=int, default=DEFAULT_WIDTH)
    p_pptx.add_argument("--height", type=int, default=DEFAULT_HEIGHT)

    p_xlsx = sub.add_parser("embed-xlsx", help="Build macro-free interactive XLSX preserving formulas")
    p_xlsx.add_argument("--base-xlsx", help="Existing .xlsx workbook path")
    p_xlsx.add_argument("--spec", help="JSON workbook spec path (used if --base-xlsx omitted)")
    p_xlsx.add_argument("--widget-html", required=True, help="HTML widget file path")
    p_xlsx.add_argument("--out-xlsx", required=True, help="Output .xlsx file path")
    p_xlsx.add_argument("--snapshot-png", help="Optional fallback snapshot PNG path")
    p_xlsx.add_argument("--no-very-hidden-chunks", action="store_true")

    p_show = sub.add_parser("showcase-widgets", help="Generate clean-room interactive HTML, PPTX, and XLSX showcase")
    p_show.add_argument("--out-dir", required=True, help="Output directory")

    p_val = sub.add_parser("validate", help="Strictly validate interactive PPTX or XLSX OOXML security")
    p_val.add_argument("--path", required=True, help="Path to .pptx or .xlsx")
    p_val.add_argument("--kind", choices=["auto", "pptx", "xlsx"], default="auto")

    p_ltsc = sub.add_parser("emit-ltsc-job", help="Emit opt-in LTSC pphtml-job.json or xlhtml-job.json manifest")
    p_ltsc.add_argument("--slides-dir", required=True, help="Directory of HTML slides/widgets")
    p_ltsc.add_argument("--out-dir", required=True, help="Manifest output directory")
    p_ltsc.add_argument("--mode", choices=["pphtml", "xlhtml"], default="pphtml")
    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI entry point."""
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "embed-pptx":
        items: list[dict[str, Any]] = []
        if args.spec:
            raw = json.loads(Path(args.spec).read_text(encoding="utf-8"))
            items = raw.get("slides", raw.get("slide_items", [])) if isinstance(raw, dict) else list(raw)
        elif args.html:
            items = [{"html_path": p, "title": Path(p).stem} for p in args.html]
        else:
            parser.error("Provide --spec or --html")
        res = build_interactive_pptx(
            items,
            args.out_pptx,
            deck_title=args.deck_title,
            width=args.width,
            height=args.height,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "embed-xlsx":
        widget_html = Path(args.widget_html).read_text(encoding="utf-8")
        if args.base_xlsx:
            base: str | Path | dict[str, Any] = args.base_xlsx
        elif args.spec:
            base = json.loads(Path(args.spec).read_text(encoding="utf-8"))
        else:
            base = {"rows": [["Metric", "Value"], ["Target", 25000000]]}
        res = build_interactive_xlsx(
            base,
            widget_html,
            args.out_xlsx,
            snapshot_png=args.snapshot_png,
            embed_very_hidden_chunks=not args.no_very_hidden_chunks,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "showcase-widgets":
        res = _run_showcase_widgets(args.out_dir)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.command == "validate":
        p = Path(args.path)
        kind = args.kind
        if kind == "auto":
            kind = "xlsx" if p.suffix.lower() == ".xlsx" else "pptx"
        res = validate_interactive_xlsx(p) if kind == "xlsx" else validate_interactive_pptx(p)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["ok"] else 1

    if args.command == "emit-ltsc-job":
        res = emit_ltsc_job_manifest(args.slides_dir, args.out_dir, mode=args.mode)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
