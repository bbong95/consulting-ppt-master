"""APEX V7.1.0 Capability Manifest & Installed Skill/Host Runtime Adapters (`apex95_runtime_adapters.py`).

Classifies local vs remote vs guidance-only capabilities honestly without inventing external results.
"""
from __future__ import annotations

import json
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from apex_platform import find_libreoffice


def probe_runtime_capabilities() -> dict[str, Any]:
    """Probe actual host tools, libraries, fonts, and COM providers cleanly."""
    caps: dict[str, Any] = {
        'schema': 'apex-runtime-capabilities-v71',
        'probed_at': datetime.now(timezone.utc).isoformat(),
        'platform': sys.platform,
        'python_version': sys.version.split()[0],
        'providers': {},
    }

    lo = find_libreoffice()
    caps['providers']['libreoffice'] = {
        'status': 'LOCAL_EXECUTABLE_READY' if lo else 'UNAVAILABLE',
        'path': lo,
    }

    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True, timeout=10000)
            try:
                page = browser.new_page()
                page.set_content("<title>APEX runtime probe</title>", timeout=5000)
                pw_ok = page.title() == "APEX runtime probe"
            finally:
                browser.close()
    except Exception:
        pw_ok = False
    caps['providers']['playwright_chromium'] = {
        'status': 'LOCAL_EXECUTABLE_READY' if pw_ok else 'UNAVAILABLE',
    }

    try:
        import fitz  # noqa: F401
        fitz_ok = True
    except Exception:
        fitz_ok = False
    caps['providers']['pymupdf'] = {'status': 'LOCAL_EXECUTABLE_READY' if fitz_ok else 'UNAVAILABLE'}

    caps['providers']['node_cli'] = {
        'status': 'LOCAL_EXECUTABLE_READY' if shutil.which('node') else 'UNAVAILABLE',
        'path': shutil.which('node'),
    }

    # Check Windows COM registration without hanging or mutating documents
    if sys.platform == 'win32':
        import winreg
        for prog_id, label in (
            ('Excel.Application', 'excel_com'),
            ('PowerPoint.Application', 'powerpoint_com'),
            ('HWPFrame.HwpObject', 'hancom_com'),
        ):
            reg_ok = False
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, f'{prog_id}\\CLSID'):
                    reg_ok = True
            except OSError:
                reg_ok = False
            caps['providers'][label] = {
                'status': 'REGISTERED_NOT_RUNTIME_VERIFIED' if reg_ok else 'UNAVAILABLE',
                'prog_id': prog_id,
            }
    else:
        for label in ('excel_com', 'powerpoint_com', 'hancom_com'):
            caps['providers'][label] = {'status': 'UNSUPPORTED_PLATFORM'}

    # Classify skill/adapter classes cleanly
    caps['adapters'] = {
        'MotionHTMLPresenter': {'mode': 'LOCAL_EXECUTABLE', 'backed_by': 'apex92_motion_runtime.py + d3.v7.min.js + three.min.js'},
        'DesignProfileDirector': {'mode': 'LOCAL_EXECUTABLE', 'backed_by': 'apex91_profile_compiler.py + design-profiles-catalog-v71.json'},
        'RenderCritic': {'mode': 'LOCAL_EXECUTABLE', 'backed_by': 'apex93_render_critic.py + LibreOffice + PyMuPDF'},
        'OfficeRecalc': {'mode': 'LOCAL_EXECUTABLE', 'backed_by': 'apex94_office_recalc.py'},
        'ExternalImageGen': {'mode': 'REMOTE_APPROVAL_OR_HOST_REQUIRED', 'local_fallback': 'Procedural L1 PIL raster generator'},
        'FigmaCanvaRemote': {'mode': 'GUIDANCE_AND_MCP_ON_APPROVAL', 'local_fallback': 'Offline SceneIR + Native OOXML'},
        'M365LiveStoreHost': {'mode': 'UNVERIFIED_EXTERNAL_HOST', 'note': 'OOXML we:webextension schema validated locally; live M365 tenant runtime requires interactive Office login'},
    }
    return caps


if __name__ == '__main__':
    print(json.dumps(probe_runtime_capabilities(), indent=2, ensure_ascii=False))
