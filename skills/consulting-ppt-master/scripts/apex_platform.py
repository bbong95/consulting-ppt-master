"""Cross-platform path, tool, font, link, and symlink-test helpers for Windows/Linux."""
from __future__ import annotations
from contextlib import contextmanager
from pathlib import Path
import os
import shutil
import subprocess
from unittest.mock import patch


def find_libreoffice() -> str | None:
    """Locate LibreOffice headless binary across Linux and Windows."""
    for name in ('libreoffice', 'soffice'):
        found = shutil.which(name)
        if found:
            return found
    for cand in (
        r'C:\Program Files\LibreOffice\program\soffice.com',
        r'C:\Program Files\LibreOffice\program\soffice.exe',
        r'C:\Program Files (x86)\LibreOffice\program\soffice.com',
        r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
    ):
        if Path(cand).is_file():
            return cand
    return None


def find_chromium(explicit: str | None = None) -> str | None:
    """Return explicit Chromium executable or system binary; None falls back to Playwright Chromium."""
    if explicit:
        return explicit
    for cand in ('/usr/bin/chromium', '/usr/bin/chromium-browser', '/usr/bin/google-chrome'):
        if Path(cand).is_file():
            return cand
    for name in ('chromium', 'chromium-browser'):
        found = shutil.which(name)
        if found:
            return found
    return None


def find_pretendard_dir() -> str | None:
    """Resolve local static 14-weight Pretendard/Pretendard JP font directory."""
    env_dir = os.environ.get('APEX_PRETENDARD_DIR')
    if env_dir and Path(env_dir).is_dir():
        return env_dir
    for cand in (
        Path.home() / '.agents' / 'fonts' / 'pretendard-14',
        Path(__file__).resolve().parent.parent / 'assets' / 'fonts',
    ):
        if cand.is_dir() and any(cand.glob('Pretendard*.otf')):
            return str(cand)
    return None


def find_korean_font_file(preferred: str = 'Noto Sans CJK KR') -> str:
    """Find a real Korean-capable static OTF/TTF file across Linux (fc-match) and Windows."""
    fc = shutil.which('fc-match')
    if fc:
        out = subprocess.check_output([fc, '-f', '%{file}', preferred], text=True).strip()
        if out and Path(out).is_file():
            return out
    pdir = find_pretendard_dir()
    if pdir:
        for fn in ('Pretendard-Regular.otf', 'Pretendard-Medium.otf'):
            fp = Path(pdir) / fn
            if fp.is_file():
                return str(fp)
    win_fonts = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts'
    for fn in ('Pretendard-Regular.otf', 'malgun.ttf', 'batang.ttc'):
        fp = win_fonts / fn
        if fp.is_file():
            return str(fp)
    raise FileNotFoundError('No Korean font file found for typography measurement')


def is_reparse_link(path: Path | str) -> bool:
    """Return True if path is a symlink or Windows junction reparse point."""
    p = Path(path)
    if p.is_symlink():
        return True
    is_junc = getattr(p, 'is_junction', None)
    if callable(is_junc) and is_junc():
        return True
    return False


@contextmanager
def symlink_or_simulated(link_path: Path, target_path: Path, target_is_directory: bool = False):
    """Create a real symlink; on unprivileged Windows (WinError 1314), exercise symlink rejection safely."""
    try:
        link_path.symlink_to(target_path, target_is_directory=target_is_directory)
        yield True
    except OSError as exc:
        if getattr(exc, 'winerror', None) != 1314:
            raise
        if target_is_directory:
            link_path.mkdir(exist_ok=True)
        else:
            link_path.write_text('simulated-symlink-target', encoding='utf-8')
        resolved_link = link_path.resolve()
        orig_is_symlink = Path.is_symlink

        def _patched_is_symlink(self_path: Path) -> bool:
            try:
                if self_path == link_path or self_path.resolve() == resolved_link:
                    return True
            except Exception:
                pass
            return orig_is_symlink(self_path)

        with patch.object(Path, 'is_symlink', _patched_is_symlink):
            yield False
