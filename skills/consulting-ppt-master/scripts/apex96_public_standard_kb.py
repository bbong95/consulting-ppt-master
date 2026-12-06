"""APEX V7.1.0 Public Standard Knowledge Base & NIA Acquisition Engine (`apex96_public_standard_kb.py`).

Implements N1-N4, NI01-NI11, and NIA-F01..F06:
- Polite, rate-limited NIA board discovery & full-page sync (`cbIdx=99852`, `cbIdx=99860`, `cbIdx=99953`)
- Content-addressed attachment ingestion with magic-byte, MIME, zip-slip, XXE, and HTML-error quarantine
- Garbled CID-font PDF detection, PNG rendering, OCR recovery, and page reconciliation (e.g. 221 vs 222)
- HWP / HWPX / HWPML 2.1 XML safe parsing and local standard verification
- Strict 6-boolean lifecycle + status enum enforcement, version graph resolution, and fail-closed applicability
"""
from __future__ import annotations

import collections
import csv
import hashlib
import io
import json
import os
import re
import shutil
import sys
import tempfile
import time
import unicodedata
import urllib.parse
import zipfile
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from apex56_integrity import DOTS, norm, safe_zip, sha, stable

__all__ = [
    'SCHEMA_REGISTRY',
    'LIFECYCLE_FIELDS',
    'STATUS_ENUM',
    'AUTHORITY_CLASSES',
    'ALLOWED_HOSTS',
    'DEFAULT_BOARDS',
    'discover_boards',
    'sync_posts',
    'fetch_post_detail',
    'ingest_attachment',
    'index_spans',
    'resolve_revision',
    'evaluate_applicability',
    'recover_garbled_pdf_pages',
    'verify_local_standards',
    'build_source_registry',
    'validate_record_lifecycle',
]

SCHEMA_REGISTRY = 'apex-nia-source-registry-v1'
ENGINE_VERSION = '7.1.0'

LIFECYCLE_FIELDS: tuple[str, ...] = (
    'listed',
    'post_opened',
    'attachment_acquired',
    'full_pages_parsed',
    'review_approved',
    'currency_verified',
)

STATUS_ENUM: tuple[str, ...] = (
    'ACQUIRED',
    'PARSED',
    'VERIFIED',
    'SUPERSEDED',
    'HISTORICAL_REFERENCE',
    'DRAFT_NOT_ENFORCED',
    'BLOCKED_SOURCE_ACCESS',
    'REVIEW_ONLY',
)

AUTHORITY_CLASSES: tuple[str, ...] = (
    'STATUTE',
    'ENFORCEMENT_DECREE',
    'ADMIN_RULE',
    'DIRECTIVE',
    'OFFICIAL_GUIDE',
    'OFFICIAL_EXPLANATION',
    'OFFICIAL_CALCULATOR',
    'REFERENCE_CASE',
    'LEGISLATIVE_DRAFT',
    'HISTORICAL_GUIDELINE',
    'CONTRACT_BASELINE',
)

ALLOWED_HOSTS: frozenset[str] = frozenset({
    'www.nia.or.kr',
    'nia.or.kr',
    'www.law.go.kr',
    'law.go.kr',
    'www.mois.go.kr',
    'mois.go.kr',
})

DEFAULT_BOARDS: dict[str, dict[str, str]] = {
    '99852': {
        'board_id': '99852',
        'name': 'NIA 법령 및 사업 관련규정',
        'list_url': 'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx=99852',
        'domain': 'REGULATION_AND_OPERATION',
    },
    '99860': {
        'board_id': '99860',
        'name': 'NIA 정보시스템 감리자료실',
        'list_url': 'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx=99860',
        'domain': 'AUDIT',
    },
    '99953': {
        'board_id': '99953',
        'name': 'NIA 인공지능 전문자료 연계 게시판',
        'list_url': 'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx=99953',
        'domain': 'PUBLIC_AI',
    },
}

MAX_DOWNLOAD_BYTES = 128 * 1024 * 1024
MAX_ZIP_ENTRIES = 20_000
MAX_ZIP_UNCOMPRESSED = 512 * 1024 * 1024
MAX_ZIP_MEMBER_BYTES = 100 * 1024 * 1024

_DRAFT_TITLE_RE = re.compile(r'(입안\s*예고|개정\s*\(?안\)?|제정\s*\(?안\)?|행정\s*예고|예고)', re.I)
_CORRECTION_TITLE_RE = re.compile(r'(정정|수정\s*공지|재공지)', re.I)
_ARTICLE_RE = re.compile(r'^(제\s*\d+\s*[장절조관](?:의\d+)?|ISP-\d{2}|ISMP-\d{2}|ISP-R\d{2}|PM\.[A-F]\d{2}|\d+(?:\.\d+)+)\s*(.*)$')
_PRINTED_PAGE_RE = re.compile(r'^(?:-\s*)?(\d{1,4})(?:\s*-)?$')

_EXT_EXPECTED_FAMILY: dict[str, str] = {
    '.pdf': 'pdf',
    '.xlsx': 'zip',
    '.xlsm': 'zip',
    '.hwpx': 'zip',
    '.docx': 'zip',
    '.pptx': 'zip',
    '.zip': 'zip',
    '.xls': 'ole_or_zip',
    '.doc': 'ole_or_zip',
    '.ppt': 'ole_or_zip',
    '.hwp': 'hwp_any',
    '.txt': 'text',
    '.csv': 'text',
    '.json': 'text',
    '.xml': 'xml',
}


def _now_iso() -> str:
    return datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def _clean_new_prose(text: str) -> str:
    """Ensure newly authored Korean prose contains zero decorative middle dots."""
    out = str(text or '')
    for ch in DOTS:
        out = out.replace(ch, ', ')
    return re.sub(r'\s{2,}', ' ', out).replace(' ,', ',').strip()


def _parse_date_safe(val: Any) -> date | None:
    if val is None or val == '':
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    m = re.match(r'^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})', s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def _normalize_date_str(val: Any) -> str:
    d = _parse_date_safe(val)
    return d.isoformat() if d is not None else ''


def _default_lifecycle(**overrides: bool) -> dict[str, bool]:
    lc = {k: False for k in LIFECYCLE_FIELDS}
    for k, v in overrides.items():
        if k in lc:
            lc[k] = bool(v)
    return lc


def validate_record_lifecycle(record: dict[str, Any]) -> tuple[bool, list[str]]:
    """Enforce the 6 strict lifecycle booleans and status enum invariants."""
    errors: list[str] = []
    if not isinstance(record, dict):
        return False, ['record must be a dict']

    status = record.get('status')
    if status not in STATUS_ENUM:
        errors.append(f'invalid status: {status!r}')

    auth_cls = record.get('authority_class')
    if auth_cls is not None and auth_cls not in AUTHORITY_CLASSES:
        errors.append(f'invalid authority_class: {auth_cls!r}')

    lc = record.get('lifecycle')
    if not isinstance(lc, dict):
        errors.append('missing lifecycle dict')
        return False, errors

    for field in LIFECYCLE_FIELDS:
        if field not in lc or not isinstance(lc[field], bool):
            errors.append(f'lifecycle.{field} must be a strict bool')

    if errors:
        return False, errors

    if status == 'ACQUIRED' and not lc['attachment_acquired']:
        errors.append('ACQUIRED status requires lifecycle.attachment_acquired=True')
    if status == 'PARSED' and not (lc['attachment_acquired'] and lc['full_pages_parsed']):
        errors.append('PARSED status requires attachment_acquired=True and full_pages_parsed=True')
    if status == 'VERIFIED':
        if not (lc['attachment_acquired'] and lc['full_pages_parsed'] and lc['review_approved'] and lc['currency_verified']):
            errors.append('VERIFIED status requires attachment_acquired, full_pages_parsed, review_approved, currency_verified')
        if record.get('board_id') and not (lc['listed'] and lc['post_opened']):
            errors.append('board-sourced VERIFIED record requires listed=True and post_opened=True')
    if status == 'BLOCKED_SOURCE_ACCESS' and lc['review_approved']:
        errors.append('BLOCKED_SOURCE_ACCESS cannot have review_approved=True')
    if auth_cls == 'LEGISLATIVE_DRAFT' and status == 'VERIFIED':
        errors.append('LEGISLATIVE_DRAFT cannot be VERIFIED as binding current rule')
    if auth_cls == 'HISTORICAL_GUIDELINE' and status == 'VERIFIED':
        errors.append('HISTORICAL_GUIDELINE cannot be VERIFIED as current binding rule')

    return len(errors) == 0, errors


def _validate_official_url(url: str) -> urllib.parse.ParseResult:
    parsed = urllib.parse.urlparse(str(url or '').strip())
    if parsed.scheme.lower() != 'https':
        raise ValueError(f'only HTTPS official URLs are permitted: {url!r}')
    host = (parsed.hostname or '').lower()
    if host not in ALLOWED_HOSTS:
        raise ValueError(f'host not in official allowlist: {host!r}')
    return parsed


def _safe_filename(name: str) -> str:
    base = Path(str(name or 'attachment.bin').replace('\\', '/')).name
    base = unicodedata.normalize('NFC', base).strip()
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', base)
    cleaned = cleaned.strip('. ')
    return cleaned or 'attachment.bin'


def _detect_magic(raw: bytes) -> str:
    if not raw:
        return 'empty'
    head = raw[:512]
    head_l = head.lstrip(b'\xef\xbb\xbf \t\r\n').lower()
    if head.startswith(b'%PDF-'):
        return 'pdf'
    if head.startswith(b'PK\x03\x04') or head.startswith(b'PK\x05\x06'):
        return 'zip'
    if head.startswith(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'):
        return 'ole'
    if head.startswith(b'HWP Document File V3'):
        return 'hwp3'
    if head_l.startswith(b'<?xml') or head_l.startswith(b'<hwpml'):
        if b'<hwpml' in raw[:4096].lower():
            return 'hwpml'
        if b'<html' in head_l or b'<!doctype html' in head_l:
            return 'html'
        return 'xml'
    if head_l.startswith(b'<!doctype html') or head_l.startswith(b'<html') or b'<html' in head_l[:256] or b'<title>' in head_l[:320]:
        return 'html'
    try:
        raw[:4096].decode('utf-8')
        return 'text'
    except UnicodeDecodeError:
        return 'binary'


def _inspect_zip_safety(path: Path) -> dict[str, Any]:
    """Validate ZIP/OOXML/HWPX archive against zip-slip, zip-bomb, symlinks, encryption, and macros."""
    info: dict[str, Any] = {
        'safe': False,
        'entry_count': 0,
        'uncompressed_bytes': 0,
        'has_macros': False,
        'has_external_links': False,
        'entries_sample': [],
        'errors': [],
    }
    try:
        with zipfile.ZipFile(path, 'r') as zf:
            infos = zf.infolist()
            info['entry_count'] = len(infos)
            if len(infos) > MAX_ZIP_ENTRIES:
                info['errors'].append('zip entry count limit exceeded')
                return info
            seen: set[str] = set()
            total_size = 0
            for zi in infos:
                name = zi.filename
                if name in seen:
                    info['errors'].append(f'duplicate zip entry: {name}')
                    return info
                seen.add(name)
                if not name or name.startswith('/') or re.match(r'^[A-Za-z]:', name) or '\\' in name:
                    info['errors'].append(f'unsafe zip entry path: {name}')
                    return info
                parts = name.rstrip('/').split('/')
                if any(q in ('', '.', '..') for q in parts):
                    info['errors'].append(f'zip-slip traversal segment: {name}')
                    return info
                if zi.flag_bits & 1:
                    info['errors'].append(f'encrypted zip entry rejected: {name}')
                    return info
                if ((zi.external_attr >> 16) & 0o170000) == 0o120000:
                    info['errors'].append(f'symlink zip entry rejected: {name}')
                    return info
                if zi.file_size > MAX_ZIP_MEMBER_BYTES:
                    info['errors'].append(f'zip member exceeds max size: {name}')
                    return info
                total_size += zi.file_size
                if total_size > MAX_ZIP_UNCOMPRESSED:
                    info['errors'].append('zip uncompressed size limit exceeded')
                    return info
                low = name.lower()
                if 'vbaproject.bin' in low or low.endswith('.vba'):
                    info['has_macros'] = True
                if low.endswith('.rels'):
                    try:
                        rel_bytes = zf.read(name)
                        if b'TargetMode="External"' in rel_bytes or b"TargetMode='External'" in rel_bytes:
                            info['has_external_links'] = True
                    except Exception:
                        pass
            bad_crc = zf.testzip()
            if bad_crc is not None:
                info['errors'].append(f'corrupt zip CRC at {bad_crc}')
                return info
            info['uncompressed_bytes'] = total_size
            info['entries_sample'] = [zi.filename for zi in infos[:20]]
            info['safe'] = True
            return info
    except zipfile.BadZipFile as exc:
        info['errors'].append(f'bad zip file: {exc}')
        return info


def _validate_xml_xxe_safety(raw: bytes) -> tuple[bool, str]:
    """Reject dangerous DOCTYPE SYSTEM/PUBLIC or ENTITY declarations while allowing benign HWPML nbsp."""
    head = raw[:8192].decode('utf-8', errors='replace')
    if re.search(r'<!(?:DOCTYPE|ENTITY)\b[^>]*(?:SYSTEM|PUBLIC)\b', head, re.I):
        return False, 'XXE external DOCTYPE/ENTITY declaration blocked'
    if re.search(r'<!ENTITY\s+(?!nbsp\b)\w+', head, re.I):
        return False, 'custom XML ENTITY declaration blocked'
    return True, ''


def _extract_hwpml_text(path: Path) -> dict[str, Any]:
    """Safely parse HWPML 2.1 XML documents (including law.go.kr .hwp downloads)."""
    from defusedxml.ElementTree import fromstring

    raw = path.read_bytes()
    ok, err = _validate_xml_xxe_safety(raw)
    if not ok:
        raise ValueError(err)

    text_xml = raw.decode('utf-8-sig', errors='strict')
    # Strip benign HWPML DOCTYPE with nbsp entity so defusedxml forbids DTD safely
    text_xml = re.sub(r'<!DOCTYPE\s+HWPML\s*\[.*?\]>\s*', '', text_xml, count=1, flags=re.S | re.I)
    text_xml = text_xml.replace('&nbsp;', '\u00a0')
    root = fromstring(text_xml.encode('utf-8'))

    paragraphs: list[str] = []
    tables_count = 0
    for el in root.iter():
        tag = el.tag.rsplit('}', 1)[-1]
        if tag == 'TABLE':
            tables_count += 1
        elif tag == 'P':
            pieces = [t for t in el.itertext() if t]
            line = re.sub(r'\s+', ' ', ''.join(pieces)).strip()
            if line:
                paragraphs.append(line)

    return {
        'format': 'HWPML_2.1',
        'paragraph_count': len(paragraphs),
        'table_count': tables_count,
        'paragraphs': paragraphs,
    }


def _polite_http_get_or_post(
    session: Any,
    method: str,
    url: str,
    *,
    data: dict[str, Any] | None = None,
    min_delay: float = 1.05,
    max_retries: int = 3,
    last_req_ts: list[float] | None = None,
    timeout: int = 25,
) -> Any:
    """Polite HTTPS request enforcing allowlist, rate limiting >= 1s, Retry-After, and redirect validation."""
    _validate_official_url(url)
    if last_req_ts is not None and last_req_ts[0] > 0:
        elapsed = time.monotonic() - last_req_ts[0]
        if elapsed < min_delay:
            time.sleep(min_delay - elapsed)

    last_exc: Exception | None = None
    for attempt in range(max_retries):
        try:
            if last_req_ts is not None:
                last_req_ts[0] = time.monotonic()
            if method.upper() == 'POST':
                resp = session.post(url, data=data or {}, timeout=timeout, allow_redirects=True)
            else:
                resp = session.get(url, timeout=timeout, allow_redirects=True)

            # Re-validate final URL after any redirects
            _validate_official_url(resp.url)
            for hist in getattr(resp, 'history', []) or []:
                _validate_official_url(hist.url)

            if resp.status_code in (429, 503):
                ra = resp.headers.get('Retry-After', '').strip()
                wait_s = float(ra) if ra.isdigit() else (min_delay * (2 ** attempt))
                time.sleep(min(wait_s, 15.0))
                continue
            return resp
        except Exception as exc:
            last_exc = exc
            if attempt + 1 < max_retries:
                time.sleep(min_delay * (2 ** attempt))
    if last_exc is not None:
        raise last_exc
    raise RuntimeError(f'request failed after {max_retries} attempts: {url}')


def _parse_nia_board_list_html(html: str, board_id: str, page_index: int) -> dict[str, Any]:
    """Parse NIA BBS List.do HTML into declared counts, total pages, and post entries."""
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, 'html.parser')
    total_count: int | None = None
    num_el = soup.select_one('.board_tit .num, em.num')
    if num_el:
        digits = re.sub(r'[^\d]', '', num_el.get_text())
        if digits:
            total_count = int(digits)

    max_page = 1
    for a in soup.select('a[onclick*="doBbsFPag"]'):
        m = re.search(r'doBbsFPag\((\d+)\)', a.get('onclick') or '')
        if m:
            max_page = max(max_page, int(m.group(1)))

    posts: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    for a in soup.select('a[onclick*="doBbsFView"]'):
        onclick = a.get('onclick') or ''
        m = re.search(r"doBbsFView\(\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'([^']*)'\s*\)", onclick)
        if not m:
            continue
        cb_idx, bc_idx, menu_cd, parent_seq = m.groups()
        key = f'{cb_idx}:{bc_idx}'
        if key in seen_ids:
            continue
        seen_ids.add(key)

        subj_el = a.select_one('.subject')
        title = ''
        has_attachment = False
        if subj_el:
            if subj_el.select_one('.file_icon'):
                has_attachment = True
            # Remove hidden/em icon tags from clone before extracting title text
            subj_copy = BeautifulSoup(str(subj_el), 'html.parser')
            for em in subj_copy.select('em, .hiddenTxt, i.file_icon'):
                em.decompose()
            title = re.sub(r'\s+', ' ', subj_copy.get_text()).strip()
        if not title:
            raw_title_attr = str(a.get('title') or '').strip()
            title = re.sub(r'-첨부파일 있음$', '', raw_title_attr).strip()

        src_ems = [re.sub(r'\s+', ' ', e.get_text()).strip() for e in a.select('.src em')]
        pub_date = _normalize_date_str(src_ems[0]) if src_ems else ''
        views = None
        for em_txt in src_ems[1:]:
            vm = re.search(r'조회수\s*([\d,]+)', em_txt)
            if vm:
                views = int(vm.group(1).replace(',', ''))

        writer_ems = [re.sub(r'\s+', ' ', e.get_text()).strip() for e in a.select('.writer em')]
        author = writer_ems[0] if len(writer_ems) >= 1 else ''
        department = writer_ems[1] if len(writer_ems) >= 2 else ''

        li = a.find_parent('li')
        li_cls = li.get('class', []) if li else []
        is_notice = any('notice' in str(c).lower() for c in li_cls)
        is_draft = bool(_DRAFT_TITLE_RE.search(title))
        is_correction = bool(_CORRECTION_TITLE_RE.search(title))

        posts.append({
            'board_id': str(cb_idx or board_id),
            'bc_idx': str(bc_idx),
            'parent_seq': str(parent_seq),
            'menu_cd': str(menu_cd),
            'unique_key': f'{cb_idx or board_id}:{bc_idx}',
            'page_index': page_index,
            'title': title,
            'publication_date': pub_date,
            'views': views,
            'author': author,
            'department': department,
            'has_attachment_badge': has_attachment,
            'is_notice': is_notice,
            'is_draft': is_draft,
            'is_correction': is_correction,
            'canonical_url': f'https://www.nia.or.kr/site/nia_kor/ex/bbs/View.do?bcIdx={bc_idx}&cbIdx={cb_idx or board_id}',
            'lifecycle': _default_lifecycle(listed=True),
            'status': 'DRAFT_NOT_ENFORCED' if is_draft else 'REVIEW_ONLY',
        })

    return {
        'board_id': str(board_id),
        'page_index': page_index,
        'declared_total_count': total_count,
        'detected_max_page': max_page,
        'posts': posts,
        'raw_html_sha256': hashlib.sha256(html.encode('utf-8', errors='replace')).hexdigest(),
    }


def _parse_nia_post_detail_html(html: str, board_id: str, bc_idx: str) -> dict[str, Any]:
    """Parse NIA View.do page HTML for title, body, attachments, and KOGL rights."""
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, 'html.parser')
    box = soup.select_one('div.detail_type01') or soup.select_one('#sub_contentsArea2') or soup

    title_el = box.select_one('h3, h4, .tit, .subject, .view_tit')
    title = re.sub(r'\s+', ' ', title_el.get_text()).strip() if title_el else ''

    body_el = box.select_one('.view_cont, .con_area, .board_txt, .bbs_con, .txt_area')
    if body_el is None:
        # Clone box and remove file area / sns buttons to capture main body text cleanly
        clone = BeautifulSoup(str(box), 'html.parser')
        for rm in clone.select('.fileNew_area, .sns_area, .btn_area, .page_btn, script, style'):
            rm.decompose()
        body_text = re.sub(r'\n{3,}', '\n\n', clone.get_text('\n', strip=True)).strip()
    else:
        body_text = re.sub(r'\n{3,}', '\n\n', body_el.get_text('\n', strip=True)).strip()

    attachments: list[dict[str, Any]] = []
    seen_dl: set[str] = set()
    for a in box.select('a[href*="Download.do"]'):
        href = str(a.get('href') or '').strip()
        abs_url = urllib.parse.urljoin('https://www.nia.or.kr', href)
        if abs_url in seen_dl:
            continue
        seen_dl.add(abs_url)

        q = urllib.parse.parse_qs(urllib.parse.urlparse(abs_url).query)
        file_no = (q.get('fileNo') or [''])[0]
        raw_txt = re.sub(r'\s+', ' ', a.get_text()).strip()
        fname = re.sub(r'-다운로드$', '', raw_txt).strip()
        if not fname or fname == '다운로드':
            li = a.find_parent('li')
            if li:
                fn_a = li.select_one('.file_nm a')
                if fn_a:
                    fname = re.sub(r'\s+', ' ', fn_a.get_text()).strip()
        attachments.append({
            'board_id': str(board_id),
            'bc_idx': str(bc_idx),
            'file_no': str(file_no),
            'file_name': fname or f'{bc_idx}_{file_no}.bin',
            'download_url': abs_url,
        })

    # Detect KOGL / 공공누리 rights notice if present
    rights = 'PUBLIC_VIEW_CHECK_RIGHTS'
    full_txt = soup.get_text(' ', strip=True)
    if '공공누리' in full_txt or 'kogl' in html.lower():
        m_k = re.search(r'공공누리\s*(?:제)?([1-4])\s*유형', full_txt)
        rights = f'KOGL_TYPE_{m_k.group(1)}' if m_k else 'KOGL_MENTIONED_VERIFY_TYPE'

    return {
        'board_id': str(board_id),
        'bc_idx': str(bc_idx),
        'canonical_url': f'https://www.nia.or.kr/site/nia_kor/ex/bbs/View.do?bcIdx={bc_idx}&cbIdx={board_id}',
        'title': title,
        'body_text': body_text,
        'attachments': attachments,
        'rights': rights,
        'raw_html_sha256': hashlib.sha256(html.encode('utf-8', errors='replace')).hexdigest(),
        'retrieved_at': _now_iso(),
    }


def fetch_post_detail(
    board_id: str,
    bc_idx: str,
    *,
    live: bool = False,
    cache_dir: str | Path | None = None,
    session: Any = None,
    min_delay: float = 1.05,
    last_req_ts: list[float] | None = None,
) -> dict[str, Any]:
    """Fetch or load from cache an individual NIA board post (`View.do`)."""
    bid = str(board_id).strip()
    bci = str(bc_idx).strip()
    cache_path = Path(cache_dir) / 'posts' / f'{bid}_{bci}.json' if cache_dir else None

    if not live:
        if cache_path and cache_path.is_file():
            return json.loads(cache_path.read_text(encoding='utf-8'))
        return {
            'board_id': bid,
            'bc_idx': bci,
            'canonical_url': f'https://www.nia.or.kr/site/nia_kor/ex/bbs/View.do?bcIdx={bci}&cbIdx={bid}',
            'status': 'BLOCKED_SOURCE_ACCESS',
            'error': 'offline mode and no cached post detail found',
            'attachments': [],
        }

    import requests

    sess = session or requests.Session()
    if not sess.headers.get('User-Agent'):
        sess.headers.update({'User-Agent': 'Mozilla/5.0 (compatible; APEX-V71-StandardsBot/1.0)'})
    url = f'https://www.nia.or.kr/site/nia_kor/ex/bbs/View.do?bcIdx={bci}&cbIdx={bid}'
    try:
        resp = _polite_http_get_or_post(sess, 'GET', url, min_delay=min_delay, last_req_ts=last_req_ts)
        if resp.status_code != 200:
            out = {
                'board_id': bid,
                'bc_idx': bci,
                'canonical_url': url,
                'http_status': resp.status_code,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'error': f'HTTP {resp.status_code}',
                'attachments': [],
                'retrieved_at': _now_iso(),
            }
        else:
            out = _parse_nia_post_detail_html(resp.text, bid, bci)
            out['http_status'] = 200
            out['status'] = 'ACQUIRED'
        if cache_path:
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            cache_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding='utf-8')
        return out
    except Exception as exc:
        out = {
            'board_id': bid,
            'bc_idx': bci,
            'canonical_url': url,
            'status': 'BLOCKED_SOURCE_ACCESS',
            'error': str(exc),
            'attachments': [],
            'retrieved_at': _now_iso(),
        }
        if cache_path:
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            cache_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding='utf-8')
        return out


def discover_boards(
    board_ids: list[str] | tuple[str, ...] | None = None,
    live: bool = False,
    cache_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Discover NIA boards and their declared totals/pages (offline-safe unless live=True)."""
    ids = [str(b) for b in (board_ids if board_ids is not None else ('99852', '99860'))]
    boards: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    cache_root = Path(cache_dir) if cache_dir else None

    if not live:
        for bid in ids:
            meta = dict(DEFAULT_BOARDS.get(bid, {
                'board_id': bid,
                'name': f'NIA 게시판 {bid}',
                'list_url': f'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx={bid}',
                'domain': 'GENERAL',
            }))
            cached_file = (cache_root / 'boards' / f'board_{bid}.json') if cache_root else None
            if cached_file and cached_file.is_file():
                loaded = json.loads(cached_file.read_text(encoding='utf-8'))
                meta.update(loaded)
                meta['source_mode'] = 'CACHED_SNAPSHOT'
            else:
                meta['source_mode'] = 'OFFLINE_CATALOG_ONLY'
                meta['declared_total_count'] = None
                meta['total_pages'] = None
            boards.append(meta)
        return {
            'schema': 'apex-nia-board-discovery-v1',
            'live': False,
            'discovered_at': _now_iso(),
            'boards': boards,
            'errors': errors,
        }

    import requests

    sess = requests.Session()
    sess.headers.update({'User-Agent': 'Mozilla/5.0 (compatible; APEX-V71-StandardsBot/1.0)'})
    last_req_ts = [0.0]

    for bid in ids:
        meta = dict(DEFAULT_BOARDS.get(bid, {
            'board_id': bid,
            'name': f'NIA 게시판 {bid}',
            'list_url': f'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx={bid}',
            'domain': 'GENERAL',
        }))
        url = meta['list_url']
        try:
            resp = _polite_http_get_or_post(sess, 'GET', url, last_req_ts=last_req_ts)
            if resp.status_code != 200:
                meta['status'] = 'BLOCKED_SOURCE_ACCESS'
                meta['http_status'] = resp.status_code
                errors.append({'board_id': bid, 'url': url, 'error': f'HTTP {resp.status_code}'})
            else:
                parsed = _parse_nia_board_list_html(resp.text, bid, 1)
                meta['declared_total_count'] = parsed['declared_total_count']
                meta['total_pages'] = parsed['detected_max_page']
                meta['page1_post_count'] = len(parsed['posts'])
                meta['raw_html_sha256'] = parsed['raw_html_sha256']
                meta['retrieved_at'] = _now_iso()
                meta['source_mode'] = 'LIVE_HTTP'
                meta['status'] = 'ACQUIRED'
                if cache_root:
                    bdir = cache_root / 'boards'
                    bdir.mkdir(parents=True, exist_ok=True)
                    (bdir / f'board_{bid}.json').write_text(
                        json.dumps(meta, ensure_ascii=False, indent=2), encoding='utf-8'
                    )
        except Exception as exc:
            meta['status'] = 'BLOCKED_SOURCE_ACCESS'
            meta['error'] = str(exc)
            errors.append({'board_id': bid, 'url': url, 'error': str(exc)})
        boards.append(meta)

    return {
        'schema': 'apex-nia-board-discovery-v1',
        'live': True,
        'discovered_at': _now_iso(),
        'boards': boards,
        'errors': errors,
    }


def _reconcile_board_sync(
    board_id: str,
    declared_total_count: int | None,
    total_pages: int | None,
    pages_fetched: list[int],
    posts: list[dict[str, Any]],
    failures: list[dict[str, Any]],
    previous_snapshot: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build strict NI01/NIA-F01 inventory reconciliation without faking partial coverage."""
    unique_keys = {str(p.get('unique_key') or f"{p.get('board_id')}:{p.get('bc_idx')}") for p in posts}
    collected = len(unique_keys)
    declared = int(declared_total_count) if declared_total_count is not None else None

    if declared is not None and declared > 0:
        coverage_ratio = round(collected / declared, 6)
    elif collected > 0:
        coverage_ratio = 1.0
    else:
        coverage_ratio = 0.0

    mismatch_reasons: list[str] = []
    if declared is None:
        mismatch_reasons.append('공식 게시판 전체 게시물 수를 확인하지 못함')
    elif collected < declared:
        mismatch_reasons.append(f'수집 고유 게시물({collected}건)이 공식 목록 총수({declared}건)보다 적어 전체 수락 차단')
    elif collected > declared:
        mismatch_reasons.append(f'수집 고유 게시물({collected}건)이 공식 목록 총수({declared}건)를 초과하여 대사 필요')

    if total_pages is not None and len(set(pages_fetched)) < total_pages:
        mismatch_reasons.append(f'수집 페이지 수({len(set(pages_fetched))}/{total_pages})가 전체 페이지에 미달함')
    if failures:
        mismatch_reasons.append(f'수집 중 {len(failures)}건의 요청 실패가 발생함')

    ni01_passed = (
        declared is not None
        and collected == declared
        and not failures
        and (total_pages is None or len(set(pages_fetched)) >= total_pages)
    )
    status = 'COMPLETE' if ni01_passed else 'BLOCKED'

    diff_from_previous: dict[str, Any] = {}
    if isinstance(previous_snapshot, dict):
        prev_keys = {
            str(p.get('unique_key') or f"{p.get('board_id')}:{p.get('bc_idx')}")
            for p in previous_snapshot.get('posts', [])
        }
        diff_from_previous = {
            'added_ids': sorted(unique_keys - prev_keys),
            'removed_ids': sorted(prev_keys - unique_keys),
            'unchanged_count': len(unique_keys & prev_keys),
        }

    return {
        'schema': 'apex-nia-inventory-reconciliation-v1',
        'board_id': str(board_id),
        'status': status,
        'ni01_passed': ni01_passed,
        'declared_total_count': declared,
        'collected_unique_count': collected,
        'coverage_ratio': coverage_ratio,
        'total_pages': total_pages,
        'pages_fetched': sorted(set(pages_fetched)),
        'failure_count': len(failures),
        'mismatch_reasons': [_clean_new_prose(r) for r in mismatch_reasons],
        'diff_from_previous': diff_from_previous,
        'reconciled_at': _now_iso(),
    }


def sync_posts(
    board_id: str,
    max_pages: int | None = None,
    live: bool = False,
    cache_dir: str | Path | None = None,
    previous_snapshot: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Synchronize all (or up to max_pages) pages of an NIA board with strict NI01 reconciliation."""
    bid = str(board_id).strip()
    cache_root = Path(cache_dir) if cache_dir else None

    if not live:
        if cache_root:
            snap_file = cache_root / 'snapshots' / f'board_{bid}_latest.json'
            if snap_file.is_file():
                cached = json.loads(snap_file.read_text(encoding='utf-8'))
                posts = list(cached.get('posts', []))
                if max_pages is not None:
                    posts = [p for p in posts if int(p.get('page_index', 1)) <= max_pages]
                pages_fetched = sorted({int(p.get('page_index', 1)) for p in posts})
                recon = _reconcile_board_sync(
                    bid,
                    cached.get('declared_total_count'),
                    cached.get('total_pages'),
                    pages_fetched,
                    posts,
                    list(cached.get('failures', [])),
                    previous_snapshot=previous_snapshot,
                )
                return {
                    'schema': 'apex-nia-board-sync-v1',
                    'board_id': bid,
                    'live': False,
                    'source_mode': 'CACHED_SNAPSHOT',
                    'snapshot_id': cached.get('snapshot_id', f'cache-{bid}'),
                    'declared_total_count': cached.get('declared_total_count'),
                    'total_pages': cached.get('total_pages'),
                    'posts': posts,
                    'failures': list(cached.get('failures', [])),
                    'reconciliation': recon,
                    'synced_at': _now_iso(),
                }
        return {
            'schema': 'apex-nia-board-sync-v1',
            'board_id': bid,
            'live': False,
            'source_mode': 'OFFLINE_NO_CACHE',
            'snapshot_id': f'offline-empty-{bid}',
            'declared_total_count': None,
            'total_pages': None,
            'posts': [],
            'failures': [{'board_id': bid, 'error': 'no cached snapshot available in offline mode'}],
            'reconciliation': _reconcile_board_sync(bid, None, None, [], [], [{'error': 'no cache'}]),
            'synced_at': _now_iso(),
        }

    import requests

    sess = requests.Session()
    sess.headers.update({'User-Agent': 'Mozilla/5.0 (compatible; APEX-V71-StandardsBot/1.0)'})
    last_req_ts = [0.0]

    base_url = f'https://www.nia.or.kr/site/nia_kor/ex/bbs/List.do?cbIdx={bid}'
    all_posts: dict[str, dict[str, Any]] = {}
    pages_fetched: list[int] = []
    seen_page_hashes: set[str] = set()
    failures: list[dict[str, Any]] = []
    declared_total: int | None = None
    total_pages: int | None = None
    snapshot_id = f'nia-{bid}-{datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")}'

    # Fetch page 1 first to learn total_pages and declared_total_count
    page_idx = 1
    while True:
        if max_pages is not None and page_idx > max_pages:
            break
        if total_pages is not None and page_idx > total_pages:
            break
        page_url = base_url if page_idx == 1 else f'{base_url}&pageIndex={page_idx}'
        try:
            resp = _polite_http_get_or_post(sess, 'GET', page_url, last_req_ts=last_req_ts)
            if resp.status_code != 200:
                failures.append({'board_id': bid, 'page_index': page_idx, 'url': page_url, 'error': f'HTTP {resp.status_code}'})
                page_idx += 1
                if total_pages is None:
                    break
                continue
            parsed = _parse_nia_board_list_html(resp.text, bid, page_idx)
            if parsed['declared_total_count'] is not None:
                declared_total = parsed['declared_total_count']
            total_pages = max(total_pages or 1, parsed['detected_max_page'])

            # Infinite loop guard
            if parsed['raw_html_sha256'] in seen_page_hashes:
                failures.append({'board_id': bid, 'page_index': page_idx, 'error': 'duplicate page hash loop detected'})
                break
            seen_page_hashes.add(parsed['raw_html_sha256'])

            new_on_page = 0
            for post in parsed['posts']:
                uk = post['unique_key']
                if uk not in all_posts:
                    all_posts[uk] = post
                    new_on_page += 1
            pages_fetched.append(page_idx)
            if new_on_page == 0 and page_idx > 1:
                break
        except Exception as exc:
            failures.append({'board_id': bid, 'page_index': page_idx, 'url': page_url, 'error': str(exc)})
            if total_pages is None:
                break
        page_idx += 1

    post_list = list(all_posts.values())
    recon = _reconcile_board_sync(
        bid, declared_total, total_pages, pages_fetched, post_list, failures, previous_snapshot=previous_snapshot
    )
    result = {
        'schema': 'apex-nia-board-sync-v1',
        'board_id': bid,
        'live': True,
        'source_mode': 'LIVE_HTTP',
        'snapshot_id': snapshot_id,
        'declared_total_count': declared_total,
        'total_pages': total_pages,
        'posts': post_list,
        'failures': failures,
        'reconciliation': recon,
        'synced_at': _now_iso(),
    }

    if cache_root:
        sdir = cache_root / 'snapshots'
        sdir.mkdir(parents=True, exist_ok=True)
        (sdir / f'{snapshot_id}.json').write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
        (sdir / f'board_{bid}_latest.json').write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')

    return result


def ingest_attachment(
    path_or_url: str | Path,
    metadata: dict[str, Any] | None = None,
    cache_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Safely acquire and content-address an official attachment with magic-byte, zip-slip, XXE, and revision checks."""
    meta = dict(metadata or {})
    raw_input = str(path_or_url).strip()
    is_url = bool(re.match(r'^https?://', raw_input, re.I))
    cache_root = Path(cache_dir) if cache_dir else None
    source_id = str(meta.get('source_id') or '').strip() or f'SRC-{stable(raw_input)[:12]}'
    expected_name = _safe_filename(str(meta.get('filename') or meta.get('file_name') or Path(urllib.parse.urlparse(raw_input).path).name or 'attachment.bin'))
    expected_ext = str(meta.get('expected_ext') or Path(expected_name).suffix).lower()

    raw_bytes = b''
    http_status: int | None = None
    content_type = str(meta.get('content_type') or '')
    canonical_url = str(meta.get('canonical_url') or (raw_input if is_url else ''))

    if is_url:
        try:
            _validate_official_url(raw_input)
        except Exception as exc:
            return {
                'source_id': source_id,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'attachment_acquired': False,
                'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
                'error': str(exc),
                'quarantined': False,
            }
        import requests

        sess = requests.Session()
        sess.headers.update({'User-Agent': 'Mozilla/5.0 (compatible; APEX-V71-StandardsBot/1.0)'})
        if meta.get('referer'):
            sess.headers['Referer'] = str(meta['referer'])
        try:
            resp = _polite_http_get_or_post(sess, 'GET', raw_input, min_delay=float(meta.get('min_delay', 1.05)))
            http_status = resp.status_code
            content_type = str(resp.headers.get('Content-Type') or '')
            cd = str(resp.headers.get('Content-Disposition') or '')
            m_cd = re.search(r"filename\*?=(?:UTF-8'')?\"?([^\";]+)\"?", cd, re.I)
            if m_cd:
                decoded_cd = urllib.parse.unquote(m_cd.group(1).strip())
                if decoded_cd:
                    expected_name = _safe_filename(decoded_cd)
                    if not expected_ext:
                        expected_ext = Path(expected_name).suffix.lower()
            if http_status != 200:
                return {
                    'source_id': source_id,
                    'canonical_url': canonical_url,
                    'http_status': http_status,
                    'status': 'BLOCKED_SOURCE_ACCESS',
                    'attachment_acquired': False,
                    'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
                    'error': f'HTTP {http_status}',
                    'quarantined': False,
                }
            raw_bytes = resp.content
        except Exception as exc:
            return {
                'source_id': source_id,
                'canonical_url': canonical_url,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'attachment_acquired': False,
                'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
                'error': str(exc),
                'quarantined': False,
            }
    else:
        p = Path(raw_input)
        if 'base_dir' in meta:
            base = Path(meta['base_dir']).resolve()
            resolved = (base / p).resolve() if not p.is_absolute() else p.resolve()
            try:
                resolved.relative_to(base)
            except ValueError:
                return {
                    'source_id': source_id,
                    'status': 'BLOCKED_SOURCE_ACCESS',
                    'attachment_acquired': False,
                    'lifecycle': _default_lifecycle(),
                    'error': f'path traversal outside base_dir blocked: {raw_input}',
                    'quarantined': False,
                }
            p = resolved
        if p.is_symlink():
            return {
                'source_id': source_id,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'attachment_acquired': False,
                'lifecycle': _default_lifecycle(),
                'error': f'symlink input blocked: {p}',
                'quarantined': False,
            }
        if not p.is_file():
            return {
                'source_id': source_id,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'attachment_acquired': False,
                'lifecycle': _default_lifecycle(),
                'error': f'file not found: {p}',
                'quarantined': False,
            }
        if p.stat().st_size > MAX_DOWNLOAD_BYTES:
            return {
                'source_id': source_id,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'attachment_acquired': False,
                'lifecycle': _default_lifecycle(),
                'error': 'file size exceeds MAX_DOWNLOAD_BYTES',
                'quarantined': False,
            }
        raw_bytes = p.read_bytes()
        expected_name = _safe_filename(meta.get('filename') or p.name)
        if not expected_ext:
            expected_ext = p.suffix.lower()

    if len(raw_bytes) > MAX_DOWNLOAD_BYTES:
        return {
            'source_id': source_id,
            'status': 'BLOCKED_SOURCE_ACCESS',
            'attachment_acquired': False,
            'lifecycle': _default_lifecycle(),
            'error': 'payload exceeds MAX_DOWNLOAD_BYTES',
            'quarantined': False,
        }

    file_sha = hashlib.sha256(raw_bytes).hexdigest()
    magic_kind = _detect_magic(raw_bytes)
    expected_family = _EXT_EXPECTED_FAMILY.get(expected_ext, '')

    # NIA-F02: HTML error page disguised as binary/office/PDF attachment
    html_ct = 'text/html' in content_type.lower()
    if (magic_kind == 'html' or (html_ct and magic_kind != expected_family)) and expected_ext not in ('.html', '.htm'):
        q_path = ''
        if cache_root:
            qdir = cache_root / 'quarantine' / file_sha
            qdir.mkdir(parents=True, exist_ok=True)
            qp = qdir / f'{expected_name}.quarantine.html'
            qp.write_bytes(raw_bytes)
            q_path = str(qp)
        return {
            'source_id': source_id,
            'canonical_url': canonical_url,
            'filename': expected_name,
            'expected_ext': expected_ext,
            'detected_magic': magic_kind,
            'content_type': content_type,
            'sha256': file_sha,
            'byte_size': len(raw_bytes),
            'status': 'BLOCKED_SOURCE_ACCESS',
            'attachment_acquired': False,
            'quarantined': True,
            'quarantine_path': q_path,
            'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
            'error': 'MIME_MAGIC_MISMATCH_HTML_ERROR_PAGE',
        }

    # Check magic mismatch for known binary types
    mismatch = False
    if expected_family == 'pdf' and magic_kind != 'pdf':
        mismatch = True
    elif expected_family == 'zip' and magic_kind != 'zip':
        mismatch = True
    elif expected_family == 'hwp_any' and magic_kind not in ('ole', 'zip', 'hwpml', 'hwp3'):
        mismatch = True
    elif expected_family == 'ole_or_zip' and magic_kind not in ('ole', 'zip'):
        mismatch = True

    if mismatch:
        q_path = ''
        if cache_root:
            qdir = cache_root / 'quarantine' / file_sha
            qdir.mkdir(parents=True, exist_ok=True)
            qp = qdir / f'{expected_name}.mismatch'
            qp.write_bytes(raw_bytes)
            q_path = str(qp)
        return {
            'source_id': source_id,
            'canonical_url': canonical_url,
            'filename': expected_name,
            'expected_ext': expected_ext,
            'detected_magic': magic_kind,
            'sha256': file_sha,
            'byte_size': len(raw_bytes),
            'status': 'BLOCKED_SOURCE_ACCESS',
            'attachment_acquired': False,
            'quarantined': True,
            'quarantine_path': q_path,
            'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
            'error': f'magic mismatch: expected {expected_family}, detected {magic_kind}',
        }

    # Write to temp path (or content-addressed store) to inspect zip/XXE safety
    stored_path = ''
    deduplicated = False
    with tempfile.NamedTemporaryFile(delete=False, suffix=expected_ext or '.bin') as tmpf:
        tmpf.write(raw_bytes)
        tmp_path = Path(tmpf.name)

    try:
        security_report: dict[str, Any] = {'magic': magic_kind, 'safe': True}
        if magic_kind == 'zip':
            zinfo = _inspect_zip_safety(tmp_path)
            security_report['zip'] = zinfo
            if not zinfo['safe']:
                return {
                    'source_id': source_id,
                    'canonical_url': canonical_url,
                    'filename': expected_name,
                    'sha256': file_sha,
                    'status': 'BLOCKED_SOURCE_ACCESS',
                    'attachment_acquired': False,
                    'quarantined': True,
                    'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
                    'error': '; '.join(zinfo['errors']),
                }
        elif magic_kind in ('xml', 'hwpml'):
            ok_xxe, xxe_err = _validate_xml_xxe_safety(raw_bytes)
            if not ok_xxe:
                return {
                    'source_id': source_id,
                    'canonical_url': canonical_url,
                    'filename': expected_name,
                    'sha256': file_sha,
                    'status': 'BLOCKED_SOURCE_ACCESS',
                    'attachment_acquired': False,
                    'quarantined': True,
                    'lifecycle': _default_lifecycle(listed=bool(meta.get('listed')), post_opened=bool(meta.get('post_opened'))),
                    'error': xxe_err,
                }

        if cache_root:
            cas_dir = cache_root / 'raw' / 'sha256' / file_sha
            cas_dir.mkdir(parents=True, exist_ok=True)
            cas_file = cas_dir / expected_name
            if cas_file.is_file():
                deduplicated = True
            else:
                shutil.copyfile(tmp_path, cas_file)
            stored_path = str(cas_file)
        else:
            stored_path = raw_input if not is_url else ''
    finally:
        tmp_path.unlink(missing_ok=True)

    # NIA-F03: Detect hash change on same URL / source_id and preserve prior revision
    revision_id = f'REV-{file_sha[:12]}'
    version_edges: list[dict[str, Any]] = []
    selection_rationale = '최초 수집 리비전'
    previous_records = list(meta.get('previous_records') or [])

    if cache_root:
        idx_file = cache_root / 'raw' / 'url_revision_index.json'
        idx_data: dict[str, list[dict[str, Any]]] = {}
        if idx_file.is_file():
            try:
                idx_data = json.loads(idx_file.read_text(encoding='utf-8'))
            except Exception:
                idx_data = {}
        lookup_key = canonical_url or source_id
        for prev in idx_data.get(lookup_key, []):
            if prev.get('sha256') and prev.get('sha256') != file_sha:
                previous_records.append(prev)
        entries = idx_data.setdefault(lookup_key, [])
        if not any(e.get('sha256') == file_sha for e in entries):
            entries.append({
                'source_id': source_id,
                'revision_id': revision_id,
                'sha256': file_sha,
                'filename': expected_name,
                'stored_path': stored_path,
                'retrieved_at': _now_iso(),
            })
        idx_file.parent.mkdir(parents=True, exist_ok=True)
        idx_file.write_text(json.dumps(idx_data, ensure_ascii=False, indent=2), encoding='utf-8')

    seen_prev_rev: set[str] = set()
    for prev in previous_records:
        prev_sha = str(prev.get('sha256') or '')
        prev_rev = str(prev.get('revision_id') or (f'REV-{prev_sha[:12]}' if prev_sha else ''))
        if prev_sha and prev_sha != file_sha and prev_rev not in seen_prev_rev:
            seen_prev_rev.add(prev_rev)
            relation = 'CORRECTS' if _CORRECTION_TITLE_RE.search(str(meta.get('title', '') + expected_name)) else 'SUPERSEDES'
            version_edges.append({
                'from_revision': revision_id,
                'to_revision': prev_rev,
                'relation': relation,
                'official_evidence': canonical_url or stored_path,
                'verified_at': _now_iso(),
            })
            selection_rationale = _clean_new_prose(
                f'동일 출처 해시 변경 감지({prev_sha[:8]} -> {file_sha[:8]}), 구버전 {prev_rev} 보존 후 신규 리비전 {revision_id} 생성'
            )

    is_draft = bool(meta.get('is_draft') or _DRAFT_TITLE_RE.search(str(meta.get('title', '') or expected_name)))
    is_historical = bool(meta.get('is_historical') or meta.get('authority_class') == 'HISTORICAL_GUIDELINE')
    status = 'DRAFT_NOT_ENFORCED' if is_draft else ('HISTORICAL_REFERENCE' if is_historical else 'ACQUIRED')

    return {
        'source_id': source_id,
        'revision_id': revision_id,
        'title': str(meta.get('title') or expected_name),
        'authority_class': str(meta.get('authority_class') or ('LEGISLATIVE_DRAFT' if is_draft else 'OFFICIAL_GUIDE')),
        'board_id': str(meta.get('board_id') or ''),
        'post_id': str(meta.get('bc_idx') or meta.get('post_id') or ''),
        'canonical_url': canonical_url,
        'publication_date': _normalize_date_str(meta.get('publication_date')),
        'effective_from': _normalize_date_str(meta.get('effective_from') or meta.get('publication_date')),
        'effective_to': _normalize_date_str(meta.get('effective_to')),
        'retrieved_at': _now_iso(),
        'sha256': file_sha,
        'byte_size': len(raw_bytes),
        'filename': expected_name,
        'media_type': content_type or magic_kind,
        'detected_magic': magic_kind,
        'stored_path': stored_path,
        'deduplicated_by_hash': deduplicated,
        'rights': str(meta.get('rights') or 'PUBLIC_VIEW_CHECK_RIGHTS'),
        'security': security_report,
        'version_edges': version_edges,
        'selection_rationale': _clean_new_prose(selection_rationale),
        'lifecycle': _default_lifecycle(
            listed=bool(meta.get('listed', bool(meta.get('board_id')))),
            post_opened=bool(meta.get('post_opened', bool(canonical_url))),
            attachment_acquired=True,
        ),
        'status': status,
        'attachment_acquired': True,
        'quarantined': False,
    }


def _detect_garbled_text(text: str) -> dict[str, Any]:
    """Detect PUA glyphs, replacement chars, control bytes, or broken CID ToUnicode font mappings."""
    s = str(text or '')
    if not s.strip():
        return {'garbled': False, 'reason': 'empty', 'pua_count': 0, 'ctrl_count': 0, 'hangul_ratio': 0.0}

    non_ws = [c for c in s if not c.isspace()]
    total = len(non_ws)
    if total == 0:
        return {'garbled': False, 'reason': 'empty', 'pua_count': 0, 'ctrl_count': 0, 'hangul_ratio': 0.0}

    pua_count = sum(1 for c in non_ws if (0xE000 <= ord(c) <= 0xF8FF) or ord(c) == 0xFFFD)
    ctrl_count = sum(1 for c in s if ord(c) < 32 and c not in '\n\r\t')
    hangul_count = sum(1 for c in non_ws if (0xAC00 <= ord(c) <= 0xD7A3) or (0x3131 <= ord(c) <= 0x318E))
    ascii_alnum = sum(1 for c in non_ws if ('A' <= c <= 'Z') or ('a' <= c <= 'z') or ('0' <= c <= '9'))
    cjk_ext_count = sum(1 for c in non_ws if (0x2E80 <= ord(c) <= 0x9FFF) or (0xF900 <= ord(c) <= 0xFAFF))

    hangul_ratio = hangul_count / total
    bad_ratio = (pua_count + ctrl_count) / total

    reasons: list[str] = []
    if pua_count >= 3 or (pua_count / total) > 0.03:
        reasons.append('PUA_OR_REPLACEMENT_GLYPHS')
    if ctrl_count >= 3 or (ctrl_count / total) > 0.03:
        reasons.append('CONTROL_CHARACTERS_IN_TEXT_LAYER')
    if total >= 20 and hangul_ratio < 0.08 and (cjk_ext_count / total > 0.15 or (ascii_alnum / total < 0.45 and ctrl_count > 0)):
        reasons.append('CID_TOUNICODE_GARBLED_MAPPING')

    return {
        'garbled': bool(reasons),
        'reason': ','.join(reasons) if reasons else 'clean',
        'pua_count': pua_count,
        'ctrl_count': ctrl_count,
        'hangul_ratio': round(hangul_ratio, 4),
        'bad_ratio': round(bad_ratio, 4),
    }


def _count_pypdf_pages(pdf_path: Path) -> int | None:
    """Return physical page count via optional pypdf when installed, else None."""
    try:
        import pypdf
        return len(pypdf.PdfReader(str(pdf_path)).pages)
    except ImportError:
        return None


def recover_garbled_pdf_pages(
    pdf_path: str | Path,
    out_dir: str | Path | None = None,
    dpi: int = 180,
    *,
    ocr_enabled: bool = True,
    max_render_pages: int | None = None,
) -> dict[str, Any]:
    """Detect garbled CID/PUA pages in PDF, render PNGs, run Korean/English OCR if available, and reconcile page counts."""
    import fitz

    p = Path(pdf_path)
    if not p.is_file():
        raise FileNotFoundError(f'PDF not found: {p}')

    file_sha = sha(p)
    fitz_doc = fitz.open(p)
    try:
        fitz_pages = len(fitz_doc)
        pypdf_pages = _count_pypdf_pages(p)

        render_dir = Path(out_dir) if out_dir else None
        if render_dir:
            render_dir.mkdir(parents=True, exist_ok=True)

        tesseract_bin = shutil.which('tesseract')
        tess_available = bool(tesseract_bin) and ocr_enabled
        if tess_available:
            try:
                import pytesseract
                from PIL import Image
            except Exception:
                tess_available = False

        empty_pages: list[int] = []
        garbled_pages: list[int] = []
        page_records: list[dict[str, Any]] = []
        rendered_count = 0

        for idx, page in enumerate(fitz_doc, 1):
            raw_text = page.get_text('text') or ''
            is_empty = not raw_text.strip()
            if is_empty:
                empty_pages.append(idx)
            diag = _detect_garbled_text(raw_text)
            if diag['garbled']:
                garbled_pages.append(idx)

            rec: dict[str, Any] = {
                'physical_page': idx,
                'is_empty': is_empty,
                'garbled': diag['garbled'],
                'diagnostic': diag,
                'raw_text_sha256': hashlib.sha256(raw_text.encode('utf-8', errors='replace')).hexdigest(),
                'png_path': None,
                'png_sha256': None,
                'ocr_text': None,
                'recovery_status': 'EMPTY_PAGE' if is_empty else ('NEEDS_RENDER_OCR' if diag['garbled'] else 'TEXT_LAYER_CLEAN'),
            }

            should_render = diag['garbled'] and (max_render_pages is None or rendered_count < max_render_pages)
            if should_render:
                pix = page.get_pixmap(dpi=dpi)
                png_bytes = pix.tobytes('png')
                rec['png_sha256'] = hashlib.sha256(png_bytes).hexdigest()
                if render_dir:
                    png_file = render_dir / f'{p.stem}_page_{idx:04d}.png'
                    png_file.write_bytes(png_bytes)
                    rec['png_path'] = str(png_file)
                rendered_count += 1

                if tess_available:
                    try:
                        img = Image.open(io.BytesIO(png_bytes))
                        ocr_txt = pytesseract.image_to_string(img, lang='kor+eng') or ''
                        rec['ocr_text'] = ocr_txt.strip()
                        rec['recovery_status'] = 'OCR_RECOVERED_REVIEW_REQUIRED'
                    except Exception as exc:
                        rec['ocr_error'] = str(exc)
                        rec['recovery_status'] = 'RENDERED_OCR_FAILED_REVIEW_REQUIRED'
                else:
                    rec['recovery_status'] = 'RENDERED_IMAGE_REVIEW_REQUIRED'

            page_records.append(rec)
    finally:
        fitz_doc.close()

    non_empty_count = fitz_pages - len(empty_pages)
    # Check if final physical page is blank (explaining e.g. 221 content vs 222 physical pages)
    trailing_blank = bool(empty_pages and empty_pages[-1] == fitz_pages)
    effective_last_content_page = fitz_pages - 1 if trailing_blank else fitz_pages

    reconciliation = {
        'fitz_physical_pages': fitz_pages,
        'pypdf_physical_pages': pypdf_pages,
        'parser_counts_match': (fitz_pages == pypdf_pages) if pypdf_pages is not None else None,
        'empty_page_count': len(empty_pages),
        'empty_pages': empty_pages,
        'non_empty_pages': non_empty_count,
        'trailing_blank_page': trailing_blank,
        'effective_last_content_page': effective_last_content_page,
        'reconciliation_note': _clean_new_prose(
            f'물리 페이지 {fitz_pages}쪽 중 마지막 {fitz_pages}쪽 공백 여부={trailing_blank}, 유효 본문 끝={effective_last_content_page}쪽, 공백 페이지 {len(empty_pages)}쪽'
        ),
    }

    return {
        'schema': 'apex-nia-pdf-recovery-v1',
        'file_name': p.name,
        'sha256': file_sha,
        'dpi': dpi,
        'physical_pages': fitz_pages,
        'garbled_page_count': len(garbled_pages),
        'garbled_pages': garbled_pages,
        'rendered_page_count': rendered_count,
        'ocr_engine': 'tesseract_kor_eng' if tess_available else 'UNAVAILABLE_RENDER_ONLY',
        'page_reconciliation': reconciliation,
        'pages': page_records,
        'review_approved': False,
        'requires_human_review': bool(garbled_pages),
        'status': 'REVIEW_ONLY' if garbled_pages else 'PARSED',
    }


def index_spans(document_record: dict[str, Any], text_pages: list[Any]) -> dict[str, Any]:
    """Index immutable SourceSpan units across pages/tables with garbled-page gate enforcement."""
    if not isinstance(document_record, dict):
        raise TypeError('document_record must be a dict')

    source_id = str(document_record.get('source_id') or 'SRC-UNKNOWN')
    revision_id = str(document_record.get('revision_id') or f'REV-{stable(source_id)[:12]}')
    spans: list[dict[str, Any]] = []
    garbled_pages: list[int] = []

    for idx, page_item in enumerate(text_pages or [], 1):
        if isinstance(page_item, str):
            phys_page = idx
            printed_page = None
            txt = page_item
            method = 'text_layer'
            tables: list[dict[str, Any]] = []
            explicit_garbled = False
        elif isinstance(page_item, dict):
            phys_page = int(page_item.get('physical_page') or idx)
            printed_page = page_item.get('printed_page')
            txt = str(page_item.get('ocr_text') or page_item.get('text') or '')
            method = str(page_item.get('extraction_method') or ('ocr' if page_item.get('ocr_text') else 'text_layer'))
            tables = list(page_item.get('tables') or [])
            explicit_garbled = bool(page_item.get('garbled', False))
        else:
            continue

        diag = _detect_garbled_text(str(page_item.get('text', '') if isinstance(page_item, dict) else txt))
        has_unrecovered_garble = (explicit_garbled or diag['garbled']) and not (
            isinstance(page_item, dict) and page_item.get('ocr_text') and page_item.get('human_reviewed')
        )
        if explicit_garbled or diag['garbled']:
            garbled_pages.append(phys_page)

        lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        if printed_page is None and lines:
            for cand in (lines[0], lines[-1]):
                pm = _PRINTED_PAGE_RE.match(cand)
                if pm:
                    printed_page = int(pm.group(1))
                    break

        article_ref = ''
        for ln in lines[:10]:
            am = _ARTICLE_RE.match(ln)
            if am:
                article_ref = am.group(1)
                break

        raw_hash = hashlib.sha256(txt.encode('utf-8', errors='replace')).hexdigest()
        span_id = f'SPN-{stable(f"{source_id}:{revision_id}:p{phys_page}:{raw_hash}")[:16]}'
        spans.append({
            'span_id': span_id,
            'source_id': source_id,
            'revision_id': revision_id,
            'physical_page': phys_page,
            'printed_page': printed_page,
            'article_ref': article_ref,
            'table_id': None,
            'row': None,
            'col': None,
            'bbox': page_item.get('bbox') if isinstance(page_item, dict) else None,
            'original_text_hash': raw_hash,
            'text_preview': txt[:240],
            'extraction_method': method,
            'garbled_detected': bool(explicit_garbled or diag['garbled']),
            'review_status': 'REVIEW_REQUIRED' if has_unrecovered_garble else 'INDEXED_UNAPPROVED',
        })

        for t_idx, tbl in enumerate(tables, 1):
            t_id = str(tbl.get('table_id') or f'p{phys_page}-T{t_idx}')
            rows = tbl.get('rows') or []
            for r_idx, row in enumerate(rows):
                row_txt = ' | '.join(str(c or '') for c in (row if isinstance(row, (list, tuple)) else [row]))
                t_hash = hashlib.sha256(row_txt.encode('utf-8')).hexdigest()
                spans.append({
                    'span_id': f'SPN-{stable(f"{source_id}:{revision_id}:{t_id}:r{r_idx}:{t_hash}")[:16]}',
                    'source_id': source_id,
                    'revision_id': revision_id,
                    'physical_page': phys_page,
                    'printed_page': printed_page,
                    'article_ref': article_ref,
                    'table_id': t_id,
                    'row': r_idx,
                    'col': None,
                    'bbox': tbl.get('bbox'),
                    'original_text_hash': t_hash,
                    'text_preview': row_txt[:240],
                    'extraction_method': method,
                    'garbled_detected': bool(explicit_garbled or diag['garbled']),
                    'review_status': 'REVIEW_REQUIRED',
                })

    # NIA-F06: garbled text prevents full approval until restored and reviewed
    all_parsed = len(text_pages) > 0 and not any(
        isinstance(p, dict) and p.get('garbled') and not p.get('ocr_text') for p in (text_pages or [])
    )
    updated_lc = dict(document_record.get('lifecycle') or _default_lifecycle())
    updated_lc['full_pages_parsed'] = bool(all_parsed and not garbled_pages)
    if garbled_pages:
        updated_lc['review_approved'] = False

    next_status = 'REVIEW_ONLY' if garbled_pages else ('PARSED' if updated_lc['attachment_acquired'] and updated_lc['full_pages_parsed'] else document_record.get('status', 'REVIEW_ONLY'))
    if document_record.get('status') in ('HISTORICAL_REFERENCE', 'SUPERSEDED', 'DRAFT_NOT_ENFORCED', 'BLOCKED_SOURCE_ACCESS'):
        next_status = document_record['status']

    return {
        'schema': 'apex-nia-span-index-v1',
        'source_id': source_id,
        'revision_id': revision_id,
        'span_count': len(spans),
        'garbled_pages': garbled_pages,
        'lifecycle': updated_lc,
        'status': next_status,
        'spans': spans,
        'indexed_at': _now_iso(),
    }


def _extract_records_from_registry(registry: Any) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    if registry is None:
        return [], []
    if isinstance(registry, list):
        return [dict(r) for r in registry if isinstance(r, dict)], []
    if isinstance(registry, dict):
        recs = list(registry.get('records') or registry.get('sources') or [])
        edges = list(registry.get('version_graph', {}).get('edges', []) if isinstance(registry.get('version_graph'), dict) else registry.get('version_edges', []))
        return [dict(r) for r in recs if isinstance(r, dict)], [dict(e) for e in edges if isinstance(e, dict)]
    raise TypeError('registry must be None, list, or dict')


def resolve_revision(
    source_id: str,
    as_of_date: str | date | datetime | None = None,
    registry: dict[str, Any] | list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Resolve the active revision of a source_id/family as of as_of_date using version edges and lifecycle rules."""
    ref_date = _parse_date_safe(as_of_date) or datetime.now(timezone.utc).date()
    records, edges = _extract_records_from_registry(registry)

    # Match by exact source_id, base_source_id, family_id, or canonical_url
    candidates = [
        r for r in records
        if str(r.get('source_id', '')) == source_id
        or str(r.get('family_id', '')) == source_id
        or str(r.get('base_source_id', '')) == source_id
    ]
    if not candidates:
        return {
            'schema': 'apex-nia-revision-resolution-v1',
            'source_id': source_id,
            'as_of_date': ref_date.isoformat(),
            'status': 'BLOCKED_SOURCE_ACCESS',
            'active_revision': None,
            'superseded_revisions': [],
            'excluded_revisions': [],
            'version_chain': [],
            'selection_rationale': '등록부에서 대상 출처 ID를 찾을 수 없음',
        }

    # Collect edges connected to candidate revisions
    cand_revs = {str(c.get('revision_id') or '') for c in candidates}
    all_edges = list(edges)
    for c in candidates:
        for e in c.get('version_edges', []) or []:
            if isinstance(e, dict):
                all_edges.append(e)

    superseded_by: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for e in all_edges:
        rel = str(e.get('relation') or '').upper()
        if rel in ('SUPERSEDES', 'CORRECTS'):
            to_rev = str(e.get('to_revision') or '')
            if to_rev:
                superseded_by[to_rev].append(e)

    eligible: list[dict[str, Any]] = []
    excluded: list[dict[str, Any]] = []

    for c in candidates:
        rev_id = str(c.get('revision_id') or '')
        st = str(c.get('status') or '')
        auth_cls = str(c.get('authority_class') or '')
        eff_from = _parse_date_safe(c.get('effective_from') or c.get('publication_date'))
        eff_to = _parse_date_safe(c.get('effective_to'))

        if st == 'DRAFT_NOT_ENFORCED' or auth_cls == 'LEGISLATIVE_DRAFT':
            excluded.append({'revision_id': rev_id, 'reason': 'DRAFT_NOT_ENFORCED', 'record': c})
            continue
        if st == 'BLOCKED_SOURCE_ACCESS':
            excluded.append({'revision_id': rev_id, 'reason': 'BLOCKED_SOURCE_ACCESS', 'record': c})
            continue
        if eff_from and eff_from > ref_date:
            excluded.append({'revision_id': rev_id, 'reason': f'NOT_YET_EFFECTIVE_AS_OF_{ref_date.isoformat()}', 'record': c})
            continue
        if eff_to and eff_to < ref_date:
            excluded.append({'revision_id': rev_id, 'reason': f'EXPIRED_BEFORE_{ref_date.isoformat()}', 'record': c})
            continue
        if st in ('SUPERSEDED', 'HISTORICAL_REFERENCE'):
            excluded.append({'revision_id': rev_id, 'reason': st, 'record': c})
            continue
        if rev_id and rev_id in superseded_by:
            # Check if superseding revision is itself eligible as of ref_date
            sup_from_ids = {str(e.get('from_revision') or '') for e in superseded_by[rev_id]}
            active_newer = [
                x for x in candidates
                if str(x.get('revision_id') or '') in sup_from_ids
                and str(x.get('status') or '') not in ('DRAFT_NOT_ENFORCED', 'BLOCKED_SOURCE_ACCESS')
                and (_parse_date_safe(x.get('effective_from') or x.get('publication_date')) or ref_date) <= ref_date
            ]
            if active_newer:
                excluded.append({'revision_id': rev_id, 'reason': 'SUPERSEDED_OR_CORRECTED_BY_NEWER_REVISION', 'record': c})
                continue
        eligible.append(c)

    if not eligible:
        return {
            'schema': 'apex-nia-revision-resolution-v1',
            'source_id': source_id,
            'as_of_date': ref_date.isoformat(),
            'status': 'NO_ACTIVE_REVISION',
            'active_revision': None,
            'superseded_revisions': [e for e in excluded if 'SUPERSEDED' in e['reason'] or 'HISTORICAL' in e['reason']],
            'excluded_revisions': excluded,
            'version_chain': all_edges,
            'selection_rationale': _clean_new_prose(f'기준일({ref_date.isoformat()}) 기준 유효하고 시행 중인 리비전이 없음'),
        }

    # Sort eligible revisions: VERIFIED > PARSED > ACQUIRED > REVIEW_ONLY, then newest effective/publication date
    rank_map = {'VERIFIED': 4, 'PARSED': 3, 'ACQUIRED': 2, 'REVIEW_ONLY': 1}
    eligible.sort(
        key=lambda r: (
            rank_map.get(str(r.get('status', '')), 0),
            (_parse_date_safe(r.get('effective_from') or r.get('publication_date')) or date.min).toordinal(),
            str(r.get('retrieved_at') or ''),
        ),
        reverse=True,
    )
    active = eligible[0]
    for loser in eligible[1:]:
        excluded.append({'revision_id': loser.get('revision_id'), 'reason': 'OLDER_ELIGIBLE_REVISION', 'record': loser})

    return {
        'schema': 'apex-nia-revision-resolution-v1',
        'source_id': source_id,
        'as_of_date': ref_date.isoformat(),
        'status': 'RESOLVED',
        'active_revision': active,
        'superseded_revisions': [e for e in excluded if 'SUPERSEDED' in e['reason'] or 'HISTORICAL' in e['reason']],
        'excluded_revisions': excluded,
        'version_chain': [e for e in all_edges if e.get('from_revision') in cand_revs or e.get('to_revision') in cand_revs],
        'selection_rationale': _clean_new_prose(
            f"기준일({ref_date.isoformat()}) 기준 활성 리비전 {active.get('revision_id')} ({active.get('status')}) 선택, 구버전 및 예고안 제외"
        ),
    }


def evaluate_applicability(
    project_context: dict[str, Any],
    registry: dict[str, Any] | list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Evaluate fail-closed legal and NIA standard applicability for a project context (NIA-F04/F05)."""
    if not isinstance(project_context, dict):
        raise TypeError('project_context must be a dict')

    org_type = str(project_context.get('org_type') or 'PUBLIC').upper()
    project_type = str(project_context.get('project_type') or 'SI_BUILD').upper()
    as_of = _parse_date_safe(project_context.get('contract_as_of') or project_context.get('as_of_date')) or datetime.now(timezone.utc).date()
    allow_draft_override = bool(project_context.get('human_approved_draft_override', False))
    explicit_contract_incorporation = bool(project_context.get('contract_incorporates_nia', False))

    records, _ = _extract_records_from_registry(registry)

    applicable: list[dict[str, Any]] = []
    conditional_review: list[dict[str, Any]] = []
    excluded_drafts: list[dict[str, Any]] = []
    excluded_historical: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []
    blocked_items: list[dict[str, Any]] = []

    # Private sector safeguard: never auto-enforce public NIA standards unless explicitly contracted
    if org_type == 'PRIVATE' and not explicit_contract_incorporation:
        return {
            'schema': 'apex-nia-applicability-v1',
            'project_context': project_context,
            'as_of_date': as_of.isoformat(),
            'verdict_status': 'NOT_APPLICABLE_PRIVATE_SECTOR',
            'applicable_standards': [],
            'conditional_review_required': [],
            'excluded_drafts': [],
            'excluded_historical': [],
            'conflicts': [],
            'blocked_items': [],
            'summary_note': _clean_new_prose('민간 프로젝트이며 계약상 공공 NIA 기준 편입이 명시되지 않아 공공 기준을 자동 강제하지 않음'),
        }

    # Explicit conflict injection or cross-version check across records
    by_domain: dict[str, list[dict[str, Any]]] = collections.defaultdict(list)
    for rec in records:
        sid = str(rec.get('source_id') or '')
        status = str(rec.get('status') or '')
        auth_cls = str(rec.get('authority_class') or '')
        lc = rec.get('lifecycle') if isinstance(rec.get('lifecycle'), dict) else {}
        domains = [str(d).upper() for d in (rec.get('applicable_domains') or [rec.get('domain') or 'ALL'])]
        eff_from = _parse_date_safe(rec.get('effective_from') or rec.get('publication_date'))
        eff_to = _parse_date_safe(rec.get('effective_to'))

        # NIA-F05: Block legislative drafts / previews from binding enforcement
        if auth_cls == 'LEGISLATIVE_DRAFT' or status == 'DRAFT_NOT_ENFORCED':
            if not allow_draft_override:
                excluded_drafts.append({
                    'source_id': sid,
                    'title': rec.get('title', ''),
                    'decision': 'NOT_EFFECTIVE',
                    'reason': _clean_new_prose('입안예고 또는 개정안 상태이므로 승인 없이 현행 의무 규칙으로 적용 차단'),
                })
                continue

        # Block historical / superseded guidelines (2018, 2021, etc.)
        if auth_cls == 'HISTORICAL_GUIDELINE' or status in ('HISTORICAL_REFERENCE', 'SUPERSEDED') or (eff_to and eff_to < as_of):
            excluded_historical.append({
                'source_id': sid,
                'title': rec.get('title', ''),
                'decision': 'HISTORICAL_REFERENCE_ONLY',
                'reason': _clean_new_prose('과거 버전 또는 폐지 기준이므로 현행 법령 대체 금지'),
            })
            continue

        if status == 'BLOCKED_SOURCE_ACCESS':
            blocked_items.append({
                'source_id': sid,
                'title': rec.get('title', ''),
                'decision': 'BLOCKED_SOURCE_ACCESS',
                'reason': _clean_new_prose('원문 미확보 또는 접근 차단 상태이므로 규칙 자동 적용 불가'),
            })
            continue

        if eff_from and eff_from > as_of:
            excluded_drafts.append({
                'source_id': sid,
                'title': rec.get('title', ''),
                'decision': 'NOT_YET_EFFECTIVE',
                'reason': _clean_new_prose(f'시행 예정일({eff_from.isoformat()})이 사업 기준일({as_of.isoformat()}) 이후임'),
            })
            continue

        # Check explicit conflicts declared on the record (e.g. 2022 guide vs 2024 notice)
        if rec.get('conflicts_with') or rec.get('conflict_status') == 'CONFLICT_PENDING_REVIEW':
            conflicts.append({
                'source_id': sid,
                'conflicts_with': rec.get('conflicts_with', []),
                'decision': 'CONFLICT_PENDING_REVIEW',
                'reason': _clean_new_prose(str(rec.get('conflict_reason') or '상위 또는 최신 고시와 기준 충돌 가능성으로 독립 검토 필요')),
            })
            continue

        # Domain / project_type filtering (unknown != false)
        domain_match = ('ALL' in domains) or (project_type in domains) or any(
            project_type in d or d in project_type for d in domains
        )
        if not domain_match:
            continue

        for d in domains:
            by_domain[d].append(rec)

        # Check completeness of verification booleans
        if not lc.get('currency_verified', False) or not lc.get('review_approved', False) or status == 'REVIEW_ONLY':
            conditional_review.append({
                'source_id': sid,
                'title': rec.get('title', ''),
                'authority_class': auth_cls,
                'decision': 'CONDITIONAL_REVIEW_REQUIRED',
                'missing_checks': [k for k in ('full_pages_parsed', 'review_approved', 'currency_verified') if not lc.get(k, False)],
                'reason': _clean_new_prose('원문 검토 승인 또는 현행성 검증 미완료로 담당자 확인 후 적용 필요'),
            })
        else:
            applicable.append({
                'source_id': sid,
                'revision_id': rec.get('revision_id'),
                'title': rec.get('title', ''),
                'authority_class': auth_cls,
                'decision': 'APPLICABLE',
                'effective_from': eff_from.isoformat() if eff_from else '',
            })

    # Detect cross-record authority conflicts inside same domain (e.g. OFFICIAL_GUIDE older than ADMIN_RULE in AUDIT)
    for dom, dom_recs in by_domain.items():
        admin_dates = [
            (_parse_date_safe(r.get('effective_from') or r.get('publication_date')), r)
            for r in dom_recs if r.get('authority_class') in ('STATUTE', 'ADMIN_RULE')
        ]
        guide_recs = [
            (_parse_date_safe(r.get('effective_from') or r.get('publication_date')), r)
            for r in dom_recs if r.get('authority_class') in ('OFFICIAL_GUIDE', 'OFFICIAL_EXPLANATION')
        ]
        for ad_dt, ad_rec in admin_dates:
            for gd_dt, gd_rec in guide_recs:
                if ad_dt and gd_dt and ad_dt > gd_dt and not gd_rec.get('aligned_with_notice'):
                    conflicts.append({
                        'domain': dom,
                        'older_guide_id': gd_rec.get('source_id'),
                        'newer_law_id': ad_rec.get('source_id'),
                        'decision': 'CONFLICT_PENDING_REVIEW',
                        'reason': _clean_new_prose(
                            f"{gd_rec.get('source_id')}({gd_dt.isoformat()})가 후속 고시 {ad_rec.get('source_id')}({ad_dt.isoformat()}) 이전 기준으로 개정 대조 전 법정 판정 차단"
                        ),
                    })

    if conflicts:
        verdict = 'BLOCKED_CONFLICT_PENDING_REVIEW'
    elif blocked_items:
        verdict = 'PARTIAL_BLOCKED_SOURCE_ACCESS'
    elif conditional_review:
        verdict = 'CONDITIONAL_REVIEW_REQUIRED'
    elif applicable:
        verdict = 'APPLICABLE_VERIFIED'
    else:
        verdict = 'NO_APPLICABLE_VERIFIED_STANDARDS'

    return {
        'schema': 'apex-nia-applicability-v1',
        'project_context': project_context,
        'as_of_date': as_of.isoformat(),
        'verdict_status': verdict,
        'applicable_standards': applicable,
        'conditional_review_required': conditional_review,
        'excluded_drafts': excluded_drafts,
        'excluded_historical': excluded_historical,
        'conflicts': conflicts,
        'blocked_items': blocked_items,
        'evaluated_at': _now_iso(),
    }


def verify_local_standards(
    paths_map: dict[str, str | Path],
    *,
    ocr_out_dir: str | Path | None = None,
    dpi: int = 180,
    max_ocr_pages: int = 10,
) -> dict[str, Any]:
    """Verify local reference PDFs and HWP/HWPX/HWPML files without storing raw private text in tracked JSON."""
    results: dict[str, Any] = {}
    all_ok = True

    for doc_id, raw_path in paths_map.items():
        p = Path(raw_path)
        if not p.is_file():
            all_ok = False
            results[doc_id] = {
                'source_id': doc_id,
                'exists': False,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'error': 'file not found on local filesystem',
            }
            continue

        file_sha = sha(p)
        byte_size = p.stat().st_size
        raw_head = p.read_bytes()[:4096]
        magic = _detect_magic(raw_head)
        ext = p.suffix.lower()

        if ext == '.pdf' and magic == 'pdf':
            import fitz

            doc = fitz.open(p)
            try:
                fitz_pages = len(doc)
                py_pages = _count_pypdf_pages(p)
                empty_pages: list[int] = []
                garbled_pages: list[int] = []
                for idx, page in enumerate(doc, 1):
                    txt = page.get_text('text') or ''
                    if not txt.strip():
                        empty_pages.append(idx)
                    elif _detect_garbled_text(txt)['garbled']:
                        garbled_pages.append(idx)
            finally:
                doc.close()

            trailing_blank = bool(empty_pages and empty_pages[-1] == fitz_pages)
            effective_last = fitz_pages - 1 if trailing_blank else fitz_pages
            entry: dict[str, Any] = {
                'source_id': doc_id,
                'file_name': p.name,
                'exists': True,
                'byte_size': byte_size,
                'sha256': file_sha,
                'format': 'PDF',
                'fitz_physical_pages': fitz_pages,
                'pypdf_physical_pages': py_pages,
                'parser_counts_match': (fitz_pages == py_pages) if py_pages is not None else None,
                'empty_page_count': len(empty_pages),
                'empty_pages': empty_pages,
                'trailing_blank_page': trailing_blank,
                'effective_last_content_page': effective_last,
                'garbled_page_count': len(garbled_pages),
                'garbled_pages_sample': garbled_pages[:20],
                'review_approved': False,
                'status': 'REVIEW_ONLY' if garbled_pages else 'PARSED',
            }
            if garbled_pages and ocr_out_dir is not None:
                rec_dir = Path(ocr_out_dir) / doc_id
                rec = recover_garbled_pdf_pages(p, out_dir=rec_dir, dpi=dpi, max_render_pages=max_ocr_pages)
                entry['ocr_recovery_summary'] = {
                    'rendered_page_count': rec['rendered_page_count'],
                    'ocr_engine': rec['ocr_engine'],
                    'page_reconciliation': rec['page_reconciliation'],
                }
            results[doc_id] = entry

        elif ext in ('.hwp', '.hwpx'):
            if magic == 'hwpml':
                parsed = _extract_hwpml_text(p)
                results[doc_id] = {
                    'source_id': doc_id,
                    'file_name': p.name,
                    'exists': True,
                    'byte_size': byte_size,
                    'sha256': file_sha,
                    'format': parsed['format'],
                    'paragraph_count': parsed['paragraph_count'],
                    'table_count': parsed['table_count'],
                    'review_approved': False,
                    'status': 'PARSED',
                }
            else:
                from apex58_hancom import extract as hancom_extract

                units = hancom_extract(p)
                results[doc_id] = {
                    'source_id': doc_id,
                    'file_name': p.name,
                    'exists': True,
                    'byte_size': byte_size,
                    'sha256': file_sha,
                    'format': 'HWP5_OR_HWPX',
                    'unit_count': len(units),
                    'review_approved': False,
                    'status': 'PARSED',
                }
        else:
            all_ok = False
            results[doc_id] = {
                'source_id': doc_id,
                'file_name': p.name,
                'exists': True,
                'byte_size': byte_size,
                'sha256': file_sha,
                'format': magic,
                'status': 'BLOCKED_SOURCE_ACCESS',
                'error': f'unsupported or mismatched local standard format: ext={ext}, magic={magic}',
            }

    return {
        'schema': 'apex-nia-local-standards-verify-v1',
        'verified_at': _now_iso(),
        'all_files_accessible': all_ok,
        'count': len(results),
        'documents': results,
    }


def build_source_registry(records: list[dict[str, Any]]) -> dict[str, Any]:
    """Validate and compile canonical SourceVersion + VersionEdge registry enforcing lifecycle invariants."""
    if not isinstance(records, list):
        raise TypeError('records must be a list of source dicts')

    normalized: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    validation_errors: list[dict[str, Any]] = []
    seen_rev_keys: set[tuple[str, str]] = set()

    for idx, raw in enumerate(records):
        rec = dict(raw)
        if 'lifecycle' not in rec:
            rec['lifecycle'] = _default_lifecycle(
                listed=bool(rec.get('listed', False)),
                post_opened=bool(rec.get('post_opened', False)),
                attachment_acquired=bool(rec.get('attachment_acquired', False)),
                full_pages_parsed=bool(rec.get('full_pages_parsed', False)),
                review_approved=bool(rec.get('review_approved', False)),
                currency_verified=bool(rec.get('currency_verified', False)),
            )
        if 'status' not in rec:
            rec['status'] = 'REVIEW_ONLY'

        ok, errs = validate_record_lifecycle(rec)
        if not ok:
            validation_errors.append({
                'index': idx,
                'source_id': rec.get('source_id', ''),
                'errors': errs,
            })

        sid = str(rec.get('source_id') or f'SRC-{idx:04d}')
        rid = str(rec.get('revision_id') or f'REV-{stable(sid + ":" + str(rec.get("sha256", "")))[:12]}')
        rec['source_id'] = sid
        rec['revision_id'] = rid
        if (sid, rid) in seen_rev_keys:
            validation_errors.append({
                'index': idx,
                'source_id': sid,
                'errors': [f'duplicate (source_id, revision_id): {(sid, rid)}'],
            })
        seen_rev_keys.add((sid, rid))

        for e in rec.get('version_edges', []) or []:
            if isinstance(e, dict):
                edges.append(dict(e))

        normalized.append(rec)

    by_status = dict(collections.Counter(str(r.get('status')) for r in normalized))
    by_authority = dict(collections.Counter(str(r.get('authority_class') or 'UNCLASSIFIED') for r in normalized))
    lc_counts = {
        f: sum(1 for r in normalized if isinstance(r.get('lifecycle'), dict) and r['lifecycle'].get(f) is True)
        for f in LIFECYCLE_FIELDS
    }

    return {
        'schema': SCHEMA_REGISTRY,
        'version': ENGINE_VERSION,
        'generated_at': _now_iso(),
        'record_count': len(normalized),
        'valid': len(validation_errors) == 0,
        'validation_errors': validation_errors,
        'summary': {
            'by_status': by_status,
            'by_authority_class': by_authority,
            'lifecycle_true_counts': lc_counts,
        },
        'records': normalized,
        'version_graph': {
            'schema': 'apex-nia-version-graph-v1',
            'edge_count': len(edges),
            'edges': edges,
        },
    }
