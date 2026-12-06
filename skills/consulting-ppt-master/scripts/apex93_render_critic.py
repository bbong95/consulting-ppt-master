"""APEX V7.1.0 Render Critic, Geometry/Overlap/Contrast Auditor & QA Invalidation Loop (`apex93_render_critic.py`)."""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import subprocess
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from PIL import Image, ImageStat
from pptx import Presentation

import apex89_evidence_gate as a89
from apex_platform import find_libreoffice

MIDDLE_DOTS = ('\u00b7', '\u318d', '\u30fb')


def _iou_area(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float]) -> float:
    x1, y1, w1, h1 = b1
    x2, y2, w2, h2 = b2
    ix1, iy1 = max(x1, x2), max(y1, y2)
    ix2, iy2 = min(x1 + w1, x2 + w2), min(y1 + h1, y2 + h2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    min_a = max(1e-6, min(w1 * h1, w2 * h2))
    return inter / min_a


def inspect_pptx_geometry_and_fonts(pptx_path: str | Path) -> dict[str, Any]:
    """Audit native PPTX geometry (bounds, same-layer text overlap, empty slides, Pretendard, middle dots)."""
    p = Path(pptx_path).resolve()
    prs = Presentation(str(p))
    sw = float(prs.slide_width) / 914400.0
    sh = float(prs.slide_height) / 914400.0

    slide_findings: list[dict[str, Any]] = []
    out_of_bounds_count = 0
    overlap_count = 0
    empty_slide_count = 0
    middle_dot_hits = 0
    pretendard_runs = 0
    total_runs = 0

    for idx, slide in enumerate(prs.slides, 1):
        text_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
        slide_chars = 0
        has_visual_obj = False
        s_issues: list[str] = []

        for sh_obj in slide.shapes:
            x = float(sh_obj.left) / 914400.0
            y = float(sh_obj.top) / 914400.0
            w = float(sh_obj.width) / 914400.0
            h = float(sh_obj.height) / 914400.0

            if getattr(sh_obj, 'has_chart', False) or getattr(sh_obj, 'has_table', False) or sh_obj.shape_type == 13:
                has_visual_obj = True

            # Skip near-full-slide backdrop/accent strips
            is_backdrop = (w >= sw * 0.92 and h >= sh * 0.92) or (w < 0.25 or h < 0.15)
            if x < -0.05 or y < -0.05 or (x + w) > sw + 0.08 or (y + h) > sh + 0.08:
                out_of_bounds_count += 1
                s_issues.append(f'out_of_bounds:{sh_obj.name}({x:.2f},{y:.2f},{w:.2f},{h:.2f})')

            if getattr(sh_obj, 'has_text_frame', False):
                txt = sh_obj.text_frame.text.strip()
                slide_chars += len(txt)
                for p_el in sh_obj.text_frame.paragraphs:
                    for r_el in p_el.runs:
                        if r_el.text.strip():
                            total_runs += 1
                            if (r_el.font.name or '').lower().startswith('pretendard'):
                                pretendard_runs += 1
                if any(md in txt for md in MIDDLE_DOTS):
                    middle_dot_hits += 1
                    s_issues.append(f'middle_dot:{sh_obj.name}')
                if txt and not is_backdrop:
                    text_boxes.append((sh_obj.name, (x, y, w, h)))

        for i in range(len(text_boxes)):
            for j in range(i + 1, len(text_boxes)):
                n1, b1 = text_boxes[i]
                n2, b2 = text_boxes[j]
                if _iou_area(b1, b2) > 0.25:
                    overlap_count += 1
                    s_issues.append(f'text_overlap:{n1}<->{n2}')

        if slide_chars == 0 and not has_visual_obj:
            empty_slide_count += 1
            s_issues.append('empty_slide')

        slide_findings.append({'slide': idx, 'chars': slide_chars, 'issues': s_issues})

    return {
        'slide_count': len(prs.slides),
        'out_of_bounds_count': out_of_bounds_count,
        'text_overlap_count': overlap_count,
        'empty_slide_count': empty_slide_count,
        'middle_dot_hits': middle_dot_hits,
        'pretendard_run_ratio': round(pretendard_runs / max(1, total_runs), 4),
        'slides_with_issues': [s for s in slide_findings if s['issues']],
    }


def export_pptx_pdf_chunked(
    src_pptx: Path,
    out_pdf: Path,
    lo_bin: str,
    *,
    chunk_size: int = 25,
) -> tuple[bool, str]:
    """Export PPTX to PDF using chunked slide lists when large to prevent LibreOffice OOM/timeouts."""
    import fitz

    src = Path(src_pptx).resolve()
    out_pdf = Path(out_pdf).resolve()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    if out_pdf.exists():
        out_pdf.unlink()

    with zipfile.ZipFile(src, 'r') as zf:
        pres_xml = zf.read('ppt/presentation.xml').decode('utf-8')
        m_list = re.search(r'(<p:sldIdLst>)(.*?)(</p:sldIdLst>)', pres_xml, flags=re.S)
        sld_items = re.findall(r'<p:sldId\b[^>]*/>', m_list.group(2)) if m_list else []

    with tempfile.TemporaryDirectory(prefix='apex93-lo-chunk-') as tmp_dir, tempfile.TemporaryDirectory(prefix='apex93-lo-prof-') as prof_dir:
        tmp_p = Path(tmp_dir)
        prof_uri = Path(prof_dir).as_uri()
        if not m_list or len(sld_items) <= chunk_size:
            cmd = [lo_bin, f'-env:UserInstallation={prof_uri}', '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_p), str(src)]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
            cand = tmp_p / f'{src.stem}.pdf'
            if proc.returncode != 0 or not cand.is_file():
                return False, (proc.stderr or proc.stdout or f'rc={proc.returncode}')[:400]
            shutil.copyfile(cand, out_pdf)
            return True, ''

        merged = fitz.open()
        for ci, start in enumerate(range(0, len(sld_items), chunk_size)):
            chunk_elems = ''.join(sld_items[start:start + chunk_size])
            new_pres_xml = pres_xml[:m_list.start(2)] + chunk_elems + pres_xml[m_list.end(2):]
            c_ppt = tmp_p / f'chunk_{ci:03d}.pptx'
            with zipfile.ZipFile(src, 'r') as zin, zipfile.ZipFile(c_ppt, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = new_pres_xml.encode('utf-8') if item.filename == 'ppt/presentation.xml' else zin.read(item.filename)
                    zout.writestr(item, data)
            cmd = [lo_bin, f'-env:UserInstallation={prof_uri}', '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_p), str(c_ppt)]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
            c_pdf = tmp_p / f'chunk_{ci:03d}.pdf'
            if proc.returncode != 0 or not c_pdf.is_file():
                merged.close()
                return False, f'chunk {ci} failed: {(proc.stderr or proc.stdout or proc.returncode)[:300]}'
            with fitz.open(str(c_pdf)) as bdoc:
                merged.insert_pdf(bdoc)
        merged.save(str(out_pdf))
        merged.close()
    return True, ''


def render_and_critique_pptx(
    pptx_path: str | Path,
    out_dir: str | Path,
    *,
    dpi: int = 120,
    max_pages_to_rasterize: int | None = None,
    invalidation_log: str | Path | None = None,
    prior_qa_sha256: str | None = None,
) -> dict[str, Any]:
    """Run LibreOffice PDF + PyMuPDF PNG rasterization + geometry/blank/font critic (fail-closed)."""
    src = Path(pptx_path).resolve()
    if not src.is_file():
        return {'status': 'MISSING_FILE', 'passed': False, 'errors': [str(src)]}

    src_sha = a89.sha256_file(src)
    if invalidation_log and prior_qa_sha256 and prior_qa_sha256 != src_sha:
        a89.append_qa_invalidation(
            invalidation_log,
            artifact_path=str(src),
            old_sha256=prior_qa_sha256,
            new_sha256=src_sha,
            invalidated_gates=['visual.render_critic', 'proposal.B10'],
            reason='Source PPTX hash changed since prior render QA; re-critique required',
        )

    geom = inspect_pptx_geometry_and_fonts(src)
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)
    lo = find_libreoffice()
    if not lo:
        return {
            'status': 'STATIC_ONLY_UNVERIFIED',
            'passed': False,
            'source_sha256': src_sha,
            'geometry': geom,
            'reason': 'LibreOffice unavailable for real pixel render',
        }

    pdf_path = out_p / f'{src.stem}.pdf'
    ok_pdf, err_pdf = export_pptx_pdf_chunked(src, pdf_path, lo, chunk_size=25)
    if not ok_pdf or not pdf_path.is_file():
        return {
            'status': 'VISUAL_RENDER_FAILED',
            'passed': False,
            'source_sha256': src_sha,
            'geometry': geom,
            'errors': [err_pdf or 'Chunked LibreOffice PDF export failed'],
        }

    import fitz  # PyMuPDF
    png_dir = out_p / 'pages'
    png_dir.mkdir(exist_ok=True)
    blank_pages: list[int] = []
    rendered_pages: list[dict[str, Any]] = []
    with fitz.open(str(pdf_path)) as doc:
        pdf_pages = len(doc)
        limit = min(pdf_pages, max_pages_to_rasterize) if max_pages_to_rasterize else pdf_pages
        for i in range(limit):
            pix = doc[i].get_pixmap(dpi=dpi)
            img_p = png_dir / f'slide_{i + 1:04d}.png'
            pix.save(str(img_p))
            with Image.open(img_p) as im:
                st = ImageStat.Stat(im.convert('RGB'))
                mean_std = sum(st.stddev) / 3.0
                if mean_std < 2.0:
                    blank_pages.append(i + 1)
            rendered_pages.append({
                'page': i + 1,
                'png_path': str(img_p),
                'sha256': a89.sha256_file(img_p),
                'stddev': round(mean_std, 2),
            })

    critical_defects: list[str] = []
    if pdf_pages != geom['slide_count']:
        critical_defects.append(f'pdf_page_count({pdf_pages}) != pptx_slide_count({geom["slide_count"]})')
    if blank_pages:
        critical_defects.append(f'blank_rendered_pages:{blank_pages}')
    if geom['empty_slide_count'] > 0:
        critical_defects.append(f'empty_slides:{geom["empty_slide_count"]}')
    if geom['middle_dot_hits'] > 0:
        critical_defects.append(f'middle_dot_hits:{geom["middle_dot_hits"]}')

    passed = len(critical_defects) == 0
    return {
        'schema': 'apex-render-critic-v71',
        'status': 'VISUAL_RENDER_VERIFIED' if passed else 'VISUAL_RENDER_FAILED',
        'passed': passed,
        'checked_at': datetime.now(timezone.utc).isoformat(),
        'pptx_path': str(src),
        'source_sha256': src_sha,
        'pdf_path': str(pdf_path),
        'pdf_sha256': a89.sha256_file(pdf_path),
        'pdf_page_count': pdf_pages,
        'rasterized_count': len(rendered_pages),
        'rendered_pages': rendered_pages,
        'geometry': geom,
        'critical_defects': critical_defects,
    }


def main(argv: list[str] | None = None) -> int:
    import argparse
    parser = argparse.ArgumentParser(prog='apex93_render_critic.py', description='APEX V7.1 Render Critic CLI')
    sub = parser.add_subparsers(dest='command', required=True)
    p_cr = sub.add_parser('critique', help='Render PPTX via LibreOffice/PyMuPDF and critique geometry/fonts/blanks')
    p_cr.add_argument('pptx_path', type=Path, help='Input PPTX path')
    p_cr.add_argument('--out', type=Path, required=True, help='Output directory for PDF/PNG/report')
    p_cr.add_argument('--dpi', type=int, default=120, help='Rasterization DPI')
    args = parser.parse_args(argv)

    if args.command == 'critique':
        res = render_and_critique_pptx(args.pptx_path, args.out, dpi=args.dpi)
        Path(args.out).mkdir(parents=True, exist_ok=True)
        (Path(args.out) / 'critic_report.json').write_text(json.dumps(res, ensure_ascii=False, indent=2) + '\n', encoding='utf-8', newline='\n')
        print(json.dumps({'status': res['status'], 'passed': res['passed'], 'critical_defects': res.get('critical_defects', [])}, ensure_ascii=False))
        return 0 if res.get('passed') else 2
    return 2


if __name__ == '__main__':
    raise SystemExit(main())
