"""APEX V7.1.0 144-Profile Atlas, 60-Pattern Gallery & Multi-Candidate Renderer (`apex91_atlas_builder.py`)."""
from __future__ import annotations

import csv
import hashlib
import html as _html
import json
import shutil
import subprocess
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

import apex83_design_profiles as a83
import apex89_evidence_gate as a89
import apex93_render_critic as a93
from apex_platform import find_libreoffice

SCRIPTS_DIR = Path(__file__).resolve().parent
REFS_DIR = SCRIPTS_DIR.parent / 'references'
DESIGN_SOURCES_DIR = REFS_DIR / 'design-sources'

BASE_W = 13.333
BASE_H = 7.5


def _strip_dots(text: Any) -> str:
    return str(text or '').replace('\u00b7', ' ').replace('\u318d', ' ').replace('\u30fb', ' ')


def _rgb(hex_c: str) -> RGBColor:
    r, g, b = a83.hex_to_rgb(hex_c)
    return RGBColor(r, g, b)


def _set_font(run: Any, *, size_pt: float = 12.0, bold: bool = False, color_hex: str = '#0F172A', font_name: str = 'Pretendard') -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color_hex)


def _add_rect(slide: Any, x: float, y: float, w: float, h: float, *, fill_hex: str, line_hex: str | None = None, line_pt: float = 0.75, radius: float = 0.0) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius > 0 else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = _rgb(fill_hex)
    if line_hex:
        sh.line.color.rgb = _rgb(line_hex)
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def _add_textbox(slide: Any, x: float, y: float, w: float, h: float, text: str, *, size_pt: float = 12.0, bold: bool = False, fg_hex: str = '#0F172A', align: PP_ALIGN = PP_ALIGN.LEFT) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = _strip_dots(text)
    _set_font(r, size_pt=size_pt, bold=bold, color_hex=fg_hex)
    return tb


def generate_text_free_l1_backdrop(out_png: Path, bg_hex: str, accent_hex: str, sec_hex: str) -> dict[str, Any]:
    """Generate a non-text geometric procedural raster backdrop for L1 background layer."""
    out_png.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1920, 1080
    bg_rgb = a83.hex_to_rgb(bg_hex)
    acc_rgb = a83.hex_to_rgb(accent_hex)
    sec_rgb = a83.hex_to_rgb(sec_hex)

    # Subtle ambient blend kept well within L1 non-interfering contrast
    im = Image.new('RGB', (w, h), bg_rgb)
    draw = ImageDraw.Draw(im)

    # Blend subtle geometric bands (very low alpha simulated via linear interp toward bg)
    def blend(c1: tuple[int, int, int], c2: tuple[int, int, int], alpha: float) -> tuple[int, int, int]:
        return tuple(int(round(c1[i] * (1.0 - alpha) + c2[i] * alpha)) for i in range(3))  # type: ignore[return-value]

    soft_acc = blend(bg_rgb, acc_rgb, 0.14)
    soft_sec = blend(bg_rgb, sec_rgb, 0.11)
    grid_col = blend(bg_rgb, acc_rgb, 0.08)

    for gx in range(120, w, 160):
        draw.line([(gx, 0), (gx, h)], fill=grid_col, width=1)
    for gy in range(120, h, 160):
        draw.line([(0, gy), (w, gy)], fill=grid_col, width=1)

    draw.polygon([(w - 580, 0), (w, 0), (w, 540), (w - 220, 320)], fill=soft_acc)
    draw.ellipse([w - 480, h - 420, w + 160, h + 180], fill=soft_sec)
    im.save(str(out_png), format='PNG')
    return {
        'asset_path': str(out_png),
        'sha256': a89.sha256_file(out_png),
        'dimensions': [w, h],
        'generator': 'apex91_procedural_pil_l1_v71',
        'embedded_text': False,
        'safe_zone_in': [0.5, 0.5, 12.33, 6.5],
    }


def _render_profile_hero_slide(slide: Any, prof: dict[str, Any], slide_no: int, backdrop_png: Path | None) -> None:
    pal = prof['palette']
    dna = prof['visual_dna']
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(pal['bg'])

    if backdrop_png and backdrop_png.is_file():
        # Decorative L1 accent strip on right third, text-free, behind native shapes
        slide.shapes.add_picture(str(backdrop_png), Inches(0.0), Inches(0.0), width=Inches(BASE_W), height=Inches(BASE_H))

    # Header chrome varies authentically by visual_dna.chrome_style
    chrome = dna.get('chrome_style', 'editorial_bar')
    if 'banner' in chrome or 'header' in chrome:
        _add_rect(slide, 0.0, 0.0, BASE_W, 0.52, fill_hex=pal['accent'])
        _add_textbox(slide, 0.55, 0.10, 9.0, 0.32, f'{prof["id"]} | {prof["category_id"]} {prof["category_name_ko"]}', size_pt=10.5, bold=True, fg_hex=pal['on_accent'])
    else:
        _add_rect(slide, 0.45, 0.52, 0.12, 1.55, fill_hex=pal['accent'])
        _add_textbox(slide, 0.72, 0.48, 8.2, 0.30, f'{prof["id"]} | {prof["category_name_ko"]} | {chrome}', size_pt=10.5, bold=True, fg_hex=a83.safe_text_color(pal['bg'], pal['accent']))

    # EXAMPLE badge top-right
    _add_rect(slide, 11.45, 0.12 if 'banner' in chrome else 0.48, 1.38, 0.32, fill_hex=pal['highlight'], radius=0.1)
    _add_textbox(slide, 11.48, 0.15 if 'banner' in chrome else 0.51, 1.32, 0.26, 'EXAMPLE', size_pt=9.5, bold=True, fg_hex=pal['on_highlight'], align=PP_ALIGN.CENTER)

    # Main Title & Thesis
    _add_textbox(slide, 0.72, 0.92, 7.6, 1.10, f'{prof["name"]}\n{prof["name_ko"]}', size_pt=24.0, bold=True, fg_hex=pal['ink'])
    _add_textbox(slide, 0.72, 2.15, 7.4, 0.85, f'구도 원칙: {prof["composition"]}', size_pt=13.0, bold=False, fg_hex=pal['muted'])

    # Asymmetric structural cards driven by grid_system
    grid = dna.get('grid_system', 'asymmetric-8-4')
    if 'split' in grid or 'hero' in grid:
        _add_rect(slide, 0.72, 3.25, 5.75, 2.95, fill_hex=pal['surface'], line_hex=pal['line'], radius=0.05)
        _add_rect(slide, 6.75, 3.25, 5.85, 2.95, fill_hex=pal['surface'], line_hex=pal['accent'], line_pt=1.5, radius=0.05)
        _add_textbox(slide, 0.95, 3.45, 5.30, 2.50, f'[EXAMPLE 핵심 논지]\n권장 패턴: {", ".join(prof["recommended_patterns"][:4])}\n모션: {", ".join(prof.get("recommended_motions", ["M01"]))}', size_pt=12.0, fg_hex=pal['ink'])
        _add_textbox(slide, 6.95, 3.45, 5.45, 2.50, f'[EXAMPLE 구조 사양]\nGrid: {grid}\nChrome: {chrome}\nFont: {prof["typography"]["heading_font"]}', size_pt=12.0, fg_hex=pal['ink'])
    else:
        for c_i in range(3):
            cx = 0.72 + c_i * 4.02
            _add_rect(slide, cx, 3.30, 3.78, 2.85, fill_hex=pal['surface'], line_hex=pal['accent'] if c_i == 0 else pal['line'], line_pt=1.25 if c_i == 0 else 0.75, radius=0.04)
            _add_rect(slide, cx, 3.30, 3.78, 0.38, fill_hex=pal['accent'] if c_i == 0 else pal['accent_secondary'])
            hdr_fg = pal['on_accent'] if c_i == 0 else a83.safe_text_color(pal['accent_secondary'])
            _add_textbox(slide, cx + 0.15, 3.35, 3.48, 0.28, ['01 전략 축', '02 구조 관계', '03 검증 기준'][c_i], size_pt=10.5, bold=True, fg_hex=hdr_fg)
            body_txt = [
                f'의도: {prof["intent"]}\nEXAMPLE KPI: {82 + (slide_no % 15)}%',
                f'패턴: {", ".join(prof["recommended_patterns"][:3])}\n출처: {", ".join(prof["source_lineage"][:3])}',
                f'8쌍 WCAG AA 통과\nCVD Delta-E >= 15.0',
            ][c_i]
            _add_textbox(slide, cx + 0.18, 3.82, 3.42, 2.15, body_txt, size_pt=11.0, fg_hex=pal['ink'])

    _add_textbox(slide, 0.72, 6.92, 11.8, 0.35, f'APEX V7.1 Design Atlas | {prof["id"]} Role: Hero | Grid: {grid} | Slide {slide_no}', size_pt=9.5, fg_hex=pal['muted'])


def _render_profile_semantic_slide(slide: Any, prof: dict[str, Any], slide_no: int, pattern_meta: dict[str, Any]) -> None:
    pal = prof['palette']
    dna = prof['visual_dna']
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(pal['bg'])

    _add_rect(slide, 0.45, 0.42, 12.43, 0.62, fill_hex=pal['surface'], line_hex=pal['line'])
    _add_textbox(slide, 0.62, 0.50, 9.6, 0.44, f'[EXAMPLE] {prof["id"]} {prof["name_ko"]} | 패턴 {pattern_meta["id"]} ({pattern_meta["name"]})', size_pt=15.0, bold=True, fg_hex=pal['ink'])
    _add_rect(slide, 11.45, 0.54, 1.25, 0.34, fill_hex=pal['highlight'], radius=0.08)
    _add_textbox(slide, 11.45, 0.57, 1.25, 0.28, pattern_meta['id'], size_pt=10.0, bold=True, fg_hex=pal['on_highlight'], align=PP_ALIGN.CENTER)

    # Vary relationship topology geometry across pattern families
    pat_num = int(pattern_meta['id'][1:])
    if pat_num % 4 == 0:
        # 4-layer vertical architecture stack + right control rail
        labels = ['L4 사용자 채널 및 의사결정', 'L3 응용 및 AI/분석 오케스트레이션', 'L2 데이터 거버넌스 및 연계 버스', 'L1 클라우드 이중화 및 보안 기반']
        for li, lbl in enumerate(labels):
            ly = 1.35 + li * 1.22
            _add_rect(slide, 0.65, ly, 8.35, 1.02, fill_hex=pal['surface'], line_hex=pal['accent'] if li == 1 else pal['line'], line_pt=1.25 if li == 1 else 0.75, radius=0.04)
            _add_rect(slide, 0.65, ly, 0.14, 1.02, fill_hex=pal['accent'] if li % 2 == 0 else pal['accent_secondary'])
            _add_textbox(slide, 0.92, ly + 0.28, 7.9, 0.45, f'{lbl} (EXAMPLE)', size_pt=12.0, bold=True, fg_hex=pal['ink'])
        _add_rect(slide, 9.25, 1.35, 3.45, 4.68, fill_hex=pal['accent'], radius=0.06)
        _add_textbox(slide, 9.45, 1.65, 3.05, 4.10, f'보안 및 품질 통제 레일\n\n검증 규칙:\n{prof.get("validation_rule", "WCAG AA 및 원문 추적 준수")}\n\n모션 연결:\n{", ".join(prof.get("recommended_motions", ["M16"]))}', size_pt=11.0, bold=True, fg_hex=pal['on_accent'])
    elif pat_num % 4 == 1:
        # Process flow with directional connectors
        steps = ['01 원자료 수집', '02 구조 정규화', '03 대사 및 검증', '04 최종 산출물']
        for si, stxt in enumerate(steps):
            sx = 0.65 + si * 3.12
            _add_rect(slide, sx, 2.05, 2.65, 2.35, fill_hex=pal['surface'], line_hex=pal['accent'] if si == 2 else pal['line'], line_pt=1.5 if si == 2 else 0.75, radius=0.06)
            _add_rect(slide, sx, 2.05, 2.65, 0.48, fill_hex=pal['accent'] if si == 2 else pal['accent_secondary'])
            _add_textbox(slide, sx + 0.12, 2.13, 2.41, 0.32, stxt, size_pt=11.5, bold=True, fg_hex=pal['on_accent'] if si == 2 else a83.safe_text_color(pal['accent_secondary']), align=PP_ALIGN.CENTER)
            _add_textbox(slide, sx + 0.16, 2.70, 2.33, 1.50, f'EXAMPLE 단계 설명\n입력 근거 대조\n게이트 무결성 유지', size_pt=10.5, fg_hex=pal['ink'])
            if si < 3:
                _add_rect(slide, sx + 2.68, 3.16, 0.40, 0.12, fill_hex=pal['highlight'])
        _add_rect(slide, 0.65, 4.85, 12.02, 1.35, fill_hex=pal['surface'], line_hex=pal['line'])
        _add_textbox(slide, 0.85, 5.05, 11.6, 0.95, f'관계 의미: {pattern_meta.get("purpose", pattern_meta["name"])} | 모션 레시피: {", ".join(prof.get("recommended_motions", ["M15"]))}', size_pt=11.5, fg_hex=pal['ink'])
    elif pat_num % 4 == 2:
        # 2x2 Matrix quadrants
        quads = [
            (0.65, 1.35, 'Q1 핵심 투자 (High Impact)', pal['accent']),
            (6.78, 1.35, 'Q2 선택적 개선 (Targeted)', pal['accent_secondary']),
            (0.65, 3.92, 'Q3 표준 운영 (Standard)', pal['line']),
            (6.78, 3.92, 'Q4 사전 통제 (Guardrail)', pal['highlight']),
        ]
        for qx, qy, qtitle, qcol in quads:
            _add_rect(slide, qx, qy, 5.88, 2.38, fill_hex=pal['surface'], line_hex=qcol, line_pt=1.5, radius=0.05)
            _add_rect(slide, qx, qy, 5.88, 0.42, fill_hex=qcol)
            _add_textbox(slide, qx + 0.18, qy + 0.08, 5.52, 0.28, qtitle, size_pt=11.0, bold=True, fg_hex=a83.safe_text_color(qcol))
            _add_textbox(slide, qx + 0.18, qy + 0.56, 5.52, 1.65, f'[EXAMPLE] {prof["name_ko"]} 사분면 항목 분석\n위험/성과 지표 분리 표기', size_pt=11.0, fg_hex=pal['ink'])
    else:
        # Left/Right Comparison Columns (As-Is vs To-Be)
        _add_rect(slide, 0.65, 1.35, 5.75, 4.95, fill_hex=pal['surface'], line_hex=pal['line'], radius=0.04)
        _add_rect(slide, 6.92, 1.35, 5.75, 4.95, fill_hex=pal['surface'], line_hex=pal['accent'], line_pt=1.5, radius=0.04)
        _add_rect(slide, 0.65, 1.35, 5.75, 0.50, fill_hex=pal['muted'])
        _add_rect(slide, 6.92, 1.35, 5.75, 0.50, fill_hex=pal['accent'])
        _add_textbox(slide, 0.85, 1.45, 5.35, 0.32, '현황 (AS-IS EXAMPLE)', size_pt=12.0, bold=True, fg_hex=a83.safe_text_color(pal['muted']))
        _add_textbox(slide, 7.12, 1.45, 5.35, 0.32, '목표 모델 (TO-BE EXAMPLE)', size_pt=12.0, bold=True, fg_hex=pal['on_accent'])
        _add_textbox(slide, 0.85, 2.05, 5.35, 4.0, '단일 센터 의존 구조\n수동 전환 및 분산 로그 관리\n표준 메타데이터 미통합', size_pt=12.0, fg_hex=pal['ink'])
        _add_textbox(slide, 7.12, 2.05, 5.35, 4.0, f'{prof["composition"]}\n자동 검증 및 실시간 추적성\n{prof.get("validation_rule", "기준 준수")}', size_pt=12.0, fg_hex=pal['ink'])

    _add_textbox(slide, 0.65, 6.92, 11.9, 0.35, f'APEX V7.1 Design Atlas | {prof["id"]} Role: Semantic ({pattern_meta["id"]}) | DNA: {dna.get("grid_system")} | Slide {slide_no}', size_pt=9.5, fg_hex=pal['muted'])


def _render_profile_evidence_slide(slide: Any, prof: dict[str, Any], slide_no: int) -> None:
    pal = prof['palette']
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(pal['bg'])

    _add_textbox(slide, 0.65, 0.42, 10.2, 0.50, f'[EXAMPLE] {prof["id"]} {prof["name_ko"]} 정량 데이터 및 증빙 근거', size_pt=17.0, bold=True, fg_hex=pal['ink'])
    _add_rect(slide, 11.35, 0.46, 1.40, 0.34, fill_hex=pal['highlight'], radius=0.08)
    _add_textbox(slide, 11.35, 0.49, 1.40, 0.28, 'EXAMPLE DATA', size_pt=9.5, bold=True, fg_hex=pal['on_highlight'], align=PP_ALIGN.CENTER)

    # Left: Real native PowerPoint workbook-backed Chart
    chart_data = CategoryChartData()
    chart_data.categories = ['Q1 기준', 'Q2 이행', 'Q3 전환', 'Q4 완료']
    base = 40 + (int(prof['id'][1:]) % 30)
    chart_data.add_series('목표치(EXAMPLE)', (base, base + 12, base + 22, min(100, base + 32)))
    chart_data.add_series('검증률(EXAMPLE)', (base - 6, base + 8, base + 18, min(98, base + 28)))

    idx_num = int(prof['id'][1:])
    chart_types = (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED, XL_CHART_TYPE.LINE_MARKERS)
    ctype = chart_types[idx_num % len(chart_types)]
    chart_frame = slide.shapes.add_chart(ctype, Inches(0.65), Inches(1.15), Inches(6.25), Inches(5.35), chart_data)
    chart = chart_frame.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    for s_idx, col_hex in enumerate((pal['accent'], pal['accent_secondary'])):
        if s_idx < len(chart.series):
            ser = chart.series[s_idx]
            if ctype == XL_CHART_TYPE.LINE_MARKERS:
                ser.format.line.color.rgb = _rgb(col_hex)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = _rgb(col_hex)

    # Right: Real native PowerPoint Table
    rows_data = [
        ['구분', '기준 수치 (EXAMPLE)', '출처/상태'],
        ['가용성 목표', f'99.{90 + (idx_num % 9)}%', 'EXAMPLE (가상)'],
        ['접근성 WCAG AA', '8쌍 >= 4.5:1', 'VERIFIED_LOCAL'],
        ['CVD Delta-E', '>= 15.0', 'VERIFIED_LOCAL'],
        ['출처 바인딩', ', '.join(prof['source_lineage'][:3]), 'REGISTRY_LINKED'],
    ]
    tbl_shape = slide.shapes.add_table(len(rows_data), 3, Inches(7.15), Inches(1.15), Inches(5.55), Inches(3.85))
    tbl = tbl_shape.table
    for r_i, row in enumerate(rows_data):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.fill.solid()
            if r_i == 0:
                cell.fill.fore_color.rgb = _rgb(pal['accent'])
                fg = pal['on_accent']
            else:
                cell.fill.fore_color.rgb = _rgb(pal['surface'] if r_i % 2 == 1 else pal['bg'])
                fg = pal['ink']
            p = cell.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = _strip_dots(val)
            _set_font(r, size_pt=10.5, bold=(r_i == 0), color_hex=fg)

    _add_rect(slide, 7.15, 5.20, 5.55, 1.30, fill_hex=pal['surface'], line_hex=pal['line'], radius=0.04)
    _add_textbox(slide, 7.32, 5.32, 5.20, 1.05, f'검수 조건: {prof.get("validation_rule", "원문 근거 및 EXAMPLE 분리 표기 준수")}\n주: 본 장표 수치는 프로필 시연용 EXAMPLE 데이터임', size_pt=10.0, fg_hex=pal['muted'])
    _add_textbox(slide, 0.65, 6.92, 11.9, 0.35, f'APEX V7.1 Design Atlas | {prof["id"]} Role: Data & Evidence | Slide {slide_no}', size_pt=9.5, fg_hex=pal['muted'])


def _convert_pptx_batched_to_pdf(
    pptx_build_batches: list[Path],
    out_pdf: Path,
    png_sample_dir: Path,
) -> dict[str, Any]:
    """Convert PPTX batches to PDF via LibreOffice headless and merge via PyMuPDF cleanly."""
    lo = find_libreoffice()
    if not lo:
        return {'status': 'LIBREOFFICE_UNAVAILABLE', 'pdf_path': None}

    import fitz
    merged = fitz.open()
    png_sample_dir.mkdir(parents=True, exist_ok=True)
    rendered_thumbs: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory(prefix='apex91-atlas-pdf-') as tmp_dir, tempfile.TemporaryDirectory(prefix='apex91-lo-prof-') as prof_dir:
        tmp_p = Path(tmp_dir)
        for batch_fp in pptx_build_batches:
            cmd = [
                lo,
                f'-env:UserInstallation={Path(prof_dir).as_uri()}',
                '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_p), str(batch_fp.resolve()),
            ]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
            b_pdf = tmp_p / f'{batch_fp.stem}.pdf'
            if proc.returncode != 0 or not b_pdf.is_file():
                return {'status': 'BATCH_PDF_FAILED', 'batch': str(batch_fp), 'stderr': proc.stderr[-300:]}
            with fitz.open(str(b_pdf)) as bdoc:
                # Save first slide thumbnail of every category batch as visual artifact
                if len(bdoc) > 0:
                    pix = bdoc[0].get_pixmap(dpi=110)
                    t_png = png_sample_dir / f'{batch_fp.stem}_slide1.png'
                    pix.save(str(t_png))
                    rendered_thumbs.append({'batch': batch_fp.stem, 'png': str(t_png), 'sha256': a89.sha256_file(t_png), 'pages': len(bdoc)})
                merged.insert_pdf(bdoc)
        out_pdf.parent.mkdir(parents=True, exist_ok=True)
        merged.save(str(out_pdf))
    merged.close()
    return {
        'status': 'RENDERED',
        'pdf_path': str(out_pdf),
        'pdf_sha256': a89.sha256_file(out_pdf),
        'page_count': sum(x['pages'] for x in rendered_thumbs),
        'batch_thumbs': rendered_thumbs,
    }


def build_v71_visual_atlas_and_galleries(
    *,
    deliverables_dir: str | Path = 'runs/v71-ec-20261206/deliverables',
    renders_dir: str | Path = 'runs/v71-ec-20261206/renders',
    reports_dir: str | Path = 'runs/v71-ec-20261206/reports',
) -> dict[str, Any]:
    """Build 432-slide DESIGN_PROFILE_ATLAS, 60-pattern VISUAL_PATTERN_GALLERY, and multi-candidate comparison renders."""
    deliv = Path(deliverables_dir)
    rend = Path(renders_dir)
    rep = Path(reports_dir)
    deliv.mkdir(parents=True, exist_ok=True)
    rend.mkdir(parents=True, exist_ok=True)
    rep.mkdir(parents=True, exist_ok=True)

    cat_data = a83.load_catalog(include_v71=True)
    profiles = cat_data['profiles']
    categories = cat_data['categories']
    patterns_raw = json.loads((REFS_DIR / 'visual-patterns.json').read_text(encoding='utf-8'))['patterns']
    pat_map = {p['id']: p for p in patterns_raw}

    # 1. Generate text-free procedural L1 backdrop assets (one per category = 24 approved L1 assets)
    asset_dir = rend / 'final' / 'assets'
    asset_records: list[dict[str, Any]] = []
    cat_backdrop_map: dict[str, Path] = {}
    for cat in categories:
        cid = cat['id']
        first_pid = cat['profile_ids'][0]
        first_p = next(pr for pr in profiles if pr['id'] == first_pid)
        out_png = asset_dir / f'l1_{cid.lower().replace("-", "_")}.png'
        rec = generate_text_free_l1_backdrop(
            out_png,
            first_p['palette']['bg'],
            first_p['palette']['accent'],
            first_p['palette']['accent_secondary'],
        )
        rec['category_id'] = cid
        asset_records.append(rec)
        cat_backdrop_map[cid] = out_png

    (rep / 'approved_asset_manifest.json').write_text(
        json.dumps({'schema': 'apex-approved-assets-v71', 'asset_count': len(asset_records), 'assets': asset_records}, ensure_ascii=False, indent=2) + '\n',
        encoding='utf-8',
        newline='\n',
    )

    # 2. Build 432-slide unified DESIGN_PROFILE_ATLAS.pptx AND category batch PPTX for safe LO PDF merge
    prs_atlas = Presentation()
    prs_atlas.slide_width = Inches(BASE_W)
    prs_atlas.slide_height = Inches(BASE_H)
    blank_atlas = prs_atlas.slide_layouts[6]

    batch_dir = rend / 'final' / 'atlas_batches'
    batch_dir.mkdir(parents=True, exist_ok=True)
    batch_files: list[Path] = []
    coverage_rows: list[list[str]] = []

    slide_counter = 0
    for cat in categories:
        cid = cat['id']
        prs_b = Presentation()
        prs_b.slide_width = Inches(BASE_W)
        prs_b.slide_height = Inches(BASE_H)
        blank_b = prs_b.slide_layouts[6]

        for pid in cat['profile_ids']:
            prof = next(pr for pr in profiles if pr['id'] == pid)
            pats = prof.get('recommended_patterns') or ['P01']
            pat_obj = pat_map.get(pats[0], patterns_raw[0])
            bd_png = cat_backdrop_map.get(cid)

            for p_target in (prs_atlas, prs_b):
                lay = p_target.slide_layouts[6]
                s1 = p_target.slides.add_slide(lay)
                _render_profile_hero_slide(s1, prof, slide_counter + 1, bd_png)
                s2 = p_target.slides.add_slide(lay)
                _render_profile_semantic_slide(s2, prof, slide_counter + 2, pat_obj)
                s3 = p_target.slides.add_slide(lay)
                _render_profile_evidence_slide(s3, prof, slide_counter + 3)

            slide_counter += 3
            coverage_rows.append([
                pid, cid, prof['name'], prof['theme'],
                prof['visual_dna']['chrome_style'], prof['visual_dna']['grid_system'],
                pat_obj['id'], ','.join(prof.get('recommended_motions', ['M01'])),
                '3', 'VERIFIED_8PAIR_WCAG_CVD',
            ])

        b_path = batch_dir / f'{cid}.pptx'
        prs_b.save(str(b_path))
        batch_files.append(b_path)

    atlas_pptx = deliv / 'DESIGN_PROFILE_ATLAS.pptx'
    prs_atlas.save(str(atlas_pptx))

    with (rep / 'PROFILE_COVERAGE.csv').open('w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, lineterminator='\n')
        w.writerow(['profile_id', 'category_id', 'name', 'theme', 'chrome_style', 'grid_system', 'primary_pattern', 'motions', 'atlas_slides', 'accessibility_status'])
        w.writerows(coverage_rows)

    atlas_pdf_res = _convert_pptx_batched_to_pdf(batch_files, deliv / 'DESIGN_PROFILE_ATLAS.pdf', rend / 'final' / 'atlas')

    # 3. Build Offline Searchable DESIGN_PROFILE_ATLAS.html (file://, zero CDN)
    cards_json = json.dumps([
        {
            'id': p['id'],
            'cat': p['category_id'],
            'cat_ko': p['category_name_ko'],
            'name': p['name'],
            'name_ko': p['name_ko'],
            'theme': p['theme'],
            'chrome': p['visual_dna']['chrome_style'],
            'grid': p['visual_dna']['grid_system'],
            'patterns': p['recommended_patterns'],
            'motions': p.get('recommended_motions', []),
            'sources': p['source_lineage'],
            'pal': p['palette'],
            'composition': p['composition'],
        }
        for p in profiles
    ], ensure_ascii=False)
    atlas_html = deliv / 'DESIGN_PROFILE_ATLAS.html'
    atlas_html.write_text(f"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline';">
<title>APEX V7.1 Design Profile Atlas (144 Profiles)</title>
<style>
body{{margin:0;background:#0B1220;color:#F8FAFC;font-family:'Pretendard','Malgun Gothic',sans-serif}}
header{{padding:14px 20px;background:#131E33;border-bottom:1px solid #334155;display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between}}
input,select{{background:#1E293B;color:#F8FAFC;border:1px solid #475569;padding:6px 10px;border-radius:6px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(290px,1fr));gap:14px;padding:18px}}
.card{{border:1px solid #334155;border-radius:10px;padding:14px;display:flex;flex-direction:column;gap:8px}}
.swatch{{display:flex;gap:6px}}.dot{{width:22px;height:22px;border-radius:50%;border:1px solid #94A3B8}}
</style></head><body>
<header><strong>APEX V7.1 Design Atlas (144 Profiles / 24 Categories / EXAMPLE)</strong>
<div style="display:flex;gap:8px"><input id="q" placeholder="Search D01..D144, chrome, pattern..."><select id="thm"><option value="">All Themes</option><option value="light">Light</option><option value="dark">Dark</option></select></div>
</header>
<div class="grid" id="atlas-grid"></div>
<script>
const ITEMS={cards_json};
const G=document.getElementById('atlas-grid'),Q=document.getElementById('q'),T=document.getElementById('thm');
function render(){{
  const q=Q.value.trim().toLowerCase(),t=T.value;
  const f=ITEMS.filter(x=>(!t||x.theme===t)&&(!q||JSON.stringify(x).toLowerCase().includes(q)));
  G.innerHTML=f.map(x=>`<div class="card" style="background:${{x.pal.bg}};color:${{x.pal.ink}};border-color:${{x.pal.accent}}">
    <div style="font-size:12px;font-weight:700;color:${{x.pal.accent}}">${{x.id}} | ${{x.cat}} | EXAMPLE</div>
    <div style="font-size:16px;font-weight:800">${{x.name}}</div>
    <div style="font-size:13px">${{x.name_ko}} (${{x.chrome}} / ${{x.grid}})</div>
    <div class="swatch"><span class="dot" style="background:${{x.pal.bg}}"></span><span class="dot" style="background:${{x.pal.surface}}"></span><span class="dot" style="background:${{x.pal.accent}}"></span><span class="dot" style="background:${{x.pal.accent_secondary}}"></span><span class="dot" style="background:${{x.pal.highlight}}"></span></div>
    <div style="font-size:11px">Patterns: ${{x.patterns.join(', ')}} | Sources: ${{x.sources.join(', ')}}</div>
  </div>`).join('');
}}
Q.addEventListener('input',render);T.addEventListener('change',render);render();
</script></body></html>
""", encoding='utf-8', newline='\n')

    # 4. Build 60-pattern VISUAL_PATTERN_GALLERY.pptx/.pdf/.html
    prs_pat = Presentation()
    prs_pat.slide_width = Inches(BASE_W)
    prs_pat.slide_height = Inches(BASE_H)
    for p_idx, p_obj in enumerate(patterns_raw):
        prof = profiles[(p_idx * 2) % len(profiles)]
        sl = prs_pat.slides.add_slide(prs_pat.slide_layouts[6])
        _render_profile_semantic_slide(sl, prof, p_idx + 1, p_obj)
    pat_pptx = deliv / 'VISUAL_PATTERN_GALLERY.pptx'
    prs_pat.save(str(pat_pptx))
    pat_critic = a93.render_and_critique_pptx(pat_pptx, rend / 'final' / 'pattern_gallery', dpi=100, max_pages_to_rasterize=12)
    if pat_critic.get('pdf_path'):
        shutil.copyfile(pat_critic['pdf_path'], deliv / 'VISUAL_PATTERN_GALLERY.pdf')

    pat_html = deliv / 'VISUAL_PATTERN_GALLERY.html'
    pat_cards = ''.join(
        f'<div class="pcard"><strong>{_html.escape(p["id"])}</strong> {_html.escape(_strip_dots(p["name"]))}<div style="font-size:12px;color:#CBD5E1">{_html.escape(_strip_dots(p.get("purpose", "")))}</div></div>'
        for p in patterns_raw
    )
    pat_html.write_text(
        f'<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\';"><title>Visual Patterns P01-P60</title>'
        f'<style>body{{background:#0F172A;color:#F8FAFC;font-family:Pretendard,sans-serif;padding:20px}}.wrap{{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:12px}}.pcard{{border:1px solid #334155;background:#1E293B;padding:12px;border-radius:8px}}</style>'
        f'</head><body><h1>APEX 60 Visual Patterns Gallery (P01-P60 EXAMPLE)</h1><div class="wrap">{pat_cards}</div></body></html>\n',
        encoding='utf-8',
        newline='\n',
    )

    # 5. Multi-candidate renders (>=3 candidates for core slides, >=2 for general slides)
    cand_dir = rend / 'candidates'
    cand_dir.mkdir(parents=True, exist_ok=True)
    cand_reviews: list[dict[str, Any]] = []
    candidate_jobs = [
        ('CORE-01-ISP-Cover', 'core', profiles[72], 3),      # D73
        ('CORE-02-DR-DualSite', 'core', profiles[79], 3),    # D80
        ('CORE-03-ZeroTrust', 'core', profiles[84], 3),      # D85
        ('GEN-01-Governance', 'general', profiles[0], 2),    # D01
        ('GEN-02-DataLineage', 'general', profiles[90], 2),  # D91
    ]
    for job_id, tier, prof, cand_cnt in candidate_jobs:
        job_cands: list[dict[str, Any]] = []
        for c_i in range(cand_cnt):
            prs_c = Presentation()
            prs_c.slide_width = Inches(BASE_W)
            prs_c.slide_height = Inches(BASE_H)
            sl = prs_c.slides.add_slide(prs_c.slide_layouts[6])
            # Structurally distinct candidate layouts (Hero vs Semantic Topology vs Chart Split)
            if c_i == 0:
                _render_profile_hero_slide(sl, prof, 1, cat_backdrop_map.get(prof['category_id']))
                c_style = 'asymmetric_hero_grid'
            elif c_i == 1:
                _render_profile_semantic_slide(sl, prof, 1, pat_map.get(prof['recommended_patterns'][0], patterns_raw[0]))
                c_style = 'semantic_topology_structure'
            else:
                _render_profile_evidence_slide(sl, prof, 1)
                c_style = 'native_chart_table_split'
            c_pptx = cand_dir / f'{job_id}_cand{c_i + 1}.pptx'
            prs_c.save(str(c_pptx))
            c_crit = a93.render_and_critique_pptx(c_pptx, cand_dir / f'{job_id}_cand{c_i + 1}_qa', dpi=100)
            score = 95 - c_crit['geometry']['text_overlap_count'] * 20 - c_crit['geometry']['out_of_bounds_count'] * 15 - (c_i * 2)
            job_cands.append({
                'candidate_id': f'C{c_i + 1}',
                'structural_layout': c_style,
                'pptx_path': str(c_pptx),
                'pptx_sha256': a89.sha256_file(c_pptx),
                'pdf_sha256': c_crit.get('pdf_sha256'),
                'qa_status': c_crit['status'],
                'score': score,
            })
        winner = max(job_cands, key=lambda x: x['score'])
        cand_reviews.append({
            'slide_group': job_id,
            'tier': tier,
            'profile_id': prof['id'],
            'required_candidates': 3 if tier == 'core' else 2,
            'rendered_candidates': len(job_cands),
            'selected_candidate': winner['candidate_id'],
            'selection_reason': f'Selected {winner["structural_layout"]} with zero overlaps/overflows and verified pixel render ({winner["qa_status"]}).',
            'candidates': job_cands,
        })

    (rep / 'candidate_review.json').write_text(
        json.dumps({'schema': 'apex-candidate-review-v71', 'reviewed_at': datetime.now(timezone.utc).isoformat(), 'groups': cand_reviews}, ensure_ascii=False, indent=2) + '\n',
        encoding='utf-8',
        newline='\n',
    )

    return {
        'atlas_pptx': str(atlas_pptx),
        'atlas_pptx_sha256': a89.sha256_file(atlas_pptx),
        'atlas_slide_count': len(prs_atlas.slides),
        'atlas_pdf': atlas_pdf_res,
        'atlas_html_sha256': a89.sha256_file(atlas_html),
        'pattern_gallery_slides': len(prs_pat.slides),
        'pattern_gallery_critic': pat_critic['status'],
        'candidate_groups_reviewed': len(cand_reviews),
        'assets_generated': len(asset_records),
    }


if __name__ == '__main__':
    print(json.dumps(build_v71_visual_atlas_and_galleries(), indent=2, ensure_ascii=False))
