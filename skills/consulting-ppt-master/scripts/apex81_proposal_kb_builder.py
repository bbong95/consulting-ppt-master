"""APEX V6.1.0 Proposal Knowledge Base, Technical Architecture, Methodology,
Vendor Evidence Verification, and Cost/Resource Alignment Engines (Engines 6-10).

Offline-deterministic; zero network calls; zero middle dots in generated Korean copy.
"""
from __future__ import annotations

import collections
import hashlib
import json
import math
import os
import re
import zipfile
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from apex56_integrity import DOTS, load, norm, sha
from apex74_workbook_binding import to_decimal

__all__ = [
    'KB_SCHEMA',
    'KB_VERSION',
    'VENDOR_CONFIRM_TAG',
    'KB_FOLDERS',
    'KB_FOLDER_SPECS',
    'TECHNICAL_DOMAINS',
    'METHODOLOGY_TYPES',
    'EVIDENCE_CATEGORIES',
    'ExternalReferenceRegistry',
    'attach_law_verification',
    'init_proposal_kb',
    'index_proposal_kb',
    'query_proposal_kb',
    'validate_kb_reuse',
    'scan_public_repo_leak',
    'audit_kb_security',
    'build_technical_proposal',
    'build_methodology_plan',
    'verify_vendor_evidence',
    'build_cost_resource_plan',
]

KB_SCHEMA = 'apex-proposal-kb-manifest-v1'
KB_VERSION = '6.1.0'
VENDOR_CONFIRM_TAG = '[제안사 확인 필요]'

KB_FOLDER_SPECS: tuple[dict[str, Any], ...] = (
    {
        'code': '01',
        'name': '01_회사현황',
        'title': '회사 현황 및 일반 사항',
        'privacy': 'CONFIDENTIAL_VENDOR',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'VERIFY_BEFORE_REUSE',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'verified', 'evidence_doc'],
        'description': '회사 개요, 조직도, 재무 현황, 신용평가등급 등 제안사 기본 현황 자료',
    },
    {
        'code': '02',
        'name': '02_수행실적',
        'title': '유사 사업 수행실적',
        'privacy': 'CONFIDENTIAL_VENDOR',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'DOMAIN_AND_DATE_VERIFY',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'verified', 'evidence_doc'],
        'description': '유사 사업 계약 실적, 실적증명서 메타데이터, 고객사 승인 사례',
    },
    {
        'code': '03',
        'name': '03_전문인력',
        'title': '투입 후보 인력 및 경력',
        'privacy': 'RESTRICTED_PII',
        'public_repo_allowed': False,
        'expiry_days': 90,
        'reuse_policy': 'AVAILABILITY_AND_DATE_VERIFY',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'staff_status', 'verified'],
        'description': '투입 가능 인력 가용성, 등급, 자격 및 경력 요약 (주민번호 등 민감 PII 저장 금지)',
    },
    {
        'code': '04',
        'name': '04_기술역량',
        'title': '보유 기술 및 솔루션 역량',
        'privacy': 'CONFIDENTIAL_VENDOR',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'VERIFY_BEFORE_REUSE',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'verified', 'evidence_doc'],
        'description': '자사 보유 솔루션 규격, 특허, 기술 스택 및 검증된 기술 역량',
    },
    {
        'code': '05',
        'name': '05_수행방법론',
        'title': '표준 수행방법론',
        'privacy': 'INTERNAL_REUSABLE',
        'public_repo_allowed': False,
        'expiry_days': 730,
        'reuse_policy': 'DOMAIN_ADAPT_REQUIRED',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': 'ISP, SI, DR, 클라우드 전환, AI 데이터, PMO 등 표준 수행 절차 및 산출물 체계',
    },
    {
        'code': '06',
        'name': '06_사업관리',
        'title': '사업관리 및 품질보안 거버넌스',
        'privacy': 'INTERNAL_REUSABLE',
        'public_repo_allowed': False,
        'expiry_days': 730,
        'reuse_policy': 'DOMAIN_ADAPT_REQUIRED',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': '일정, 위험, 품질, 보안, 형상, 의사소통 및 인수인계 관리 표준',
    },
    {
        'code': '07',
        'name': '07_표준아키텍처',
        'title': '표준 참조 아키텍처',
        'privacy': 'INTERNAL_REUSABLE',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'DOMAIN_ADAPT_REQUIRED',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': '클라우드, 재해복구, 제로 트러스트, 데이터 플랫폼 표준 아키텍처 청사진',
    },
    {
        'code': '08',
        'name': '08_표준제안문구',
        'title': '검증된 표준 제안 문구',
        'privacy': 'INTERNAL_REUSABLE',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'NO_BLIND_COPY',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': '현행 RFP 조건에 맞춰 재구성해야 하는 표준 제안 문구 및 논리 패턴',
    },
    {
        'code': '09',
        'name': '09_가격및산정기준',
        'title': '단가 및 비용 산정 기준',
        'privacy': 'CONFIDENTIAL_PRICING',
        'public_repo_allowed': False,
        'expiry_days': 180,
        'reuse_policy': 'STRICT_FRESHNESS_REQUIRED',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'verified', 'evidence_doc'],
        'description': '등급별 노임 단가, 솔루션 견적 기준, 라이선스 및 유지보수 산정 근거',
    },
    {
        'code': '10',
        'name': '10_인증및증빙',
        'title': '공인 인증서 및 증빙 자료',
        'privacy': 'CONFIDENTIAL_VENDOR',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'STRICT_EXPIRY_REQUIRED',
        'required_metadata': ['domain', 'effective_date', 'expiry_date', 'verified', 'evidence_doc'],
        'description': 'ISMS-P, ISO, GS인증, SW사업자 신고, 협력사 확약서 등 유효기간 관리 대상 증빙',
    },
    {
        'code': '11',
        'name': '11_디자인템플릿',
        'title': '제안서 및 발표 디자인 템플릿',
        'privacy': 'INTERNAL_REUSABLE',
        'public_repo_allowed': False,
        'expiry_days': 730,
        'reuse_policy': 'STYLE_ONLY',
        'required_metadata': ['domain', 'effective_date'],
        'description': '표지, 간지, 아키텍처 도식, 비교표 등 시각 레이아웃 템플릿 자산',
    },
    {
        'code': '12',
        'name': '12_과거제안서',
        'title': '과거 제안서 아카이브',
        'privacy': 'CONFIDENTIAL_VENDOR',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'NO_BLIND_COPY',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': '과거 수행 제안서 참조본 (직접 복사 금지, 현행 RFP 맞춤 재작성 필수)',
    },
    {
        'code': '13',
        'name': '13_평가및수주분석',
        'title': '평가 결과 및 수주 분석',
        'privacy': 'CONFIDENTIAL_STRATEGY',
        'public_repo_allowed': False,
        'expiry_days': 365,
        'reuse_policy': 'CONTEXT_VERIFY',
        'required_metadata': ['domain', 'effective_date', 'verified'],
        'description': '과거 입찰 평가 피드백, 감점 요인, 예상 질의응답 및 수주 교훈',
    },
)

KB_FOLDERS: tuple[str, ...] = tuple(spec['name'] for spec in KB_FOLDER_SPECS)
_FOLDER_SPEC_MAP: dict[str, dict[str, Any]] = {spec['name']: spec for spec in KB_FOLDER_SPECS}

TECHNICAL_DOMAINS: tuple[str, ...] = (
    'CLOUD_MIGRATION',
    'DR_BCP',
    'ISP_ISMP',
    'AI_DATA',
    'SECURITY_ZERO_TRUST',
    'SI_BUILD',
)

METHODOLOGY_TYPES: tuple[str, ...] = (
    'ISP',
    'SI_BUILD',
    'DR_BCP',
    'PMO',
    'CLOUD_MIGRATION',
    'AI_DATA',
)

EVIDENCE_CATEGORIES: tuple[dict[str, str], ...] = (
    {
        'key': 'performance_record',
        'category': '수행실적',
        'folder': '02_수행실적',
        'proof_document': '실적증명서 (계약서 및 세금계산서 사본 포함)',
        'keywords': '실적,유사사업,구축경험,레퍼런스,수행실적,납품실적',
    },
    {
        'key': 'staffing_career',
        'category': '투입인력 및 경력',
        'folder': '03_전문인력',
        'proof_document': '경력증명서 (재직증명서, 기술자격증, 4대보험 가입확인서 포함)',
        'keywords': '투입인력,PM,아키텍트,특급,고급,중급,기술사,경력,자격증,인력',
    },
    {
        'key': 'certifications_patents',
        'category': '인증서 및 특허',
        'folder': '10_인증및증빙',
        'proof_document': '인증서 사본 (ISO, ISMS-P, GS인증, 특허등록원부 등 유효기간 확인 가능본)',
        'keywords': '인증,ISO,ISMS,GS인증,특허,SW사업자,품질인증,보안인증',
    },
    {
        'key': 'solution_specs',
        'category': '보유 솔루션 사양',
        'folder': '04_기술역량',
        'proof_document': '제품 규격서 및 카탈로그 (라이선스 확인서, 벤치마크 공인 성적서 포함)',
        'keywords': '솔루션,상용SW,제품,플랫폼,라이선스,사양,H/W,S/W,어플라이언스',
    },
    {
        'key': 'confirmed_quote',
        'category': '확정 견적',
        'folder': '09_가격및산정기준',
        'proof_document': '견적서 (세부 산출내역서 및 단가 근거 포함)',
        'keywords': '견적,단가,예산,사업비,비용,가격,유지보수비,라이선스비,투입공수,MM',
    },
    {
        'key': 'partner_consortium',
        'category': '협력사',
        'folder': '01_회사현황',
        'proof_document': '협력사 기술지원 확약서 (공동수급협정서 또는 제조사 공급 확약서)',
        'keywords': '협력사,공동수급,컨소시엄,하도급,제조사,기술지원확약,파트너',
    },
    {
        'key': 'legal_commitments',
        'category': '법적 확약',
        'folder': '10_인증및증빙',
        'proof_document': '확약서 (청렴계약이행서약서, 보안서약서, 개인정보처리위탁 확약서)',
        'keywords': '확약,서약,보안서약,청렴계약,책임,보증,손해배상,하자보수,법적',
    },
)

_SKIP_SCAN_DIRS: frozenset[str] = frozenset({
    '.git',
    '__pycache__',
    '.venv',
    'venv',
    'node_modules',
})

_TEXT_SCAN_EXTS: frozenset[str] = frozenset({
    '.md', '.txt', '.json', '.csv', '.yaml', '.yml', '.py', '.html', '.htm', '.xml', '.env', '.ini', '.cfg',
})

_SENSITIVE_FILENAME_RE = re.compile(
    r'(단가표|견적서|원가산정|pricing|rate_?card|실적증명|경력증명|이력서|주민등록|사업자등록증|재무제표|신용평가)',
    re.I,
)
_RRN_RE = re.compile(r'(?<!\d)(\d{6})[- ]([1-4]\d{6})(?!\d)')
_KR_PHONE_RE = re.compile(r'(?<!\d)(01[016789]|02|0[3-6]\d)-(\d{3,4})-(\d{4})(?!\d)')
_EMAIL_RE = re.compile(r'\b([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b')

_UNAVAILABLE_STAFF_STATES: frozenset[str] = frozenset({
    'unavailable',
    'assigned',
    'resigned',
    'inactive',
    '투입불가',
    '타사업투입',
    '퇴사',
    '휴직',
})

_PRIVATE_GITIGNORE_CONTENT = """# APEX PROPOSAL_KNOWLEDGE_BASE Strict Leak Prevention
# Block all vendor-private assets from accidental public GitHub commits.
*
!README.md
!*/README.md
!kb_manifest.json
!.gitignore

# Explicit high-risk pattern blocks (defense in depth)
PROPOSAL_KNOWLEDGE_BASE/
*.xlsx
*.xlsm
*.xls
*.csv
*.pdf
*.hwp
*.hwpx
*.doc
*.docx
*.ppt
*.pptx
*단가*
*견적*
*실적*
*인력*
*이력서*
*인증서*
*사업자*
*주민*
"""


def _write_lf(path: Path, content: str) -> None:
    """Write UTF-8 text without BOM using LF line endings."""
    path.parent.mkdir(parents=True, exist_ok=True)
    normalized = content.replace('\r\n', '\n').replace('\r', '\n')
    with path.open('w', encoding='utf-8', newline='\n') as fh:
        fh.write(normalized)


def _save_json_lf(path: Path, payload: Any) -> None:
    """Write deterministic JSON (UTF-8, no BOM, LF)."""
    _write_lf(path, json.dumps(payload, ensure_ascii=False, indent=2) + '\n')


def _strip_dots(text: str) -> str:
    """Remove prohibited middle dot variants from generated Korean copy."""
    out = str(text)
    for ch in DOTS:
        out = out.replace(ch, ', ')
    return re.sub(r'\s{2,}', ' ', out).replace(' ,', ',').strip()


def _parse_date(val: Any) -> date | None:
    """Parse YYYY-MM-DD or ISO timestamp string/date into date."""
    if val is None or val == '':
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    text = str(val).strip()
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def _resolve_ref_date(reference_date: str | date | datetime | None) -> date:
    if reference_date is None:
        return datetime.now(timezone.utc).date()
    parsed = _parse_date(reference_date)
    if parsed is None:
        raise ValueError(f'invalid reference_date: {reference_date!r}')
    return parsed


def _parse_frontmatter(text: str) -> tuple[dict[str, Any], str]:
    """Parse lightweight YAML-like frontmatter without external PyYAML dependency."""
    lines = text.splitlines()
    if not lines or lines[0].strip() != '---':
        return {}, text
    end_idx = None
    for idx in range(1, len(lines)):
        if lines[idx].strip() == '---':
            end_idx = idx
            break
    if end_idx is None:
        return {}, text

    meta: dict[str, Any] = {}
    for raw in lines[1:end_idx]:
        if ':' not in raw:
            continue
        k, v = raw.split(':', 1)
        key = k.strip()
        val = v.strip()
        if not key:
            continue
        if val.startswith('[') and val.endswith(']'):
            items = [x.strip().strip('"\'') for x in val[1:-1].split(',') if x.strip()]
            meta[key] = items
        elif val.lower() in ('true', 'false'):
            meta[key] = val.lower() == 'true'
        else:
            meta[key] = val.strip('"\'')
    body = '\n'.join(lines[end_idx + 1:])
    return meta, body


def _tokenize(text: str) -> list[str]:
    return [t.casefold() for t in re.findall(r'[A-Za-z0-9가-힣_-]{2,}', str(text))]


def _normalize_domain_token(domain: str | None) -> str:
    if not domain:
        return ''
    d = str(domain).strip().upper().replace('-', '_').replace(' ', '_')
    aliases = {
        'ISP': 'ISP_ISMP',
        'ISMP': 'ISP_ISMP',
        'ISP_ISMP': 'ISP_ISMP',
        'CLOUD': 'CLOUD_MIGRATION',
        'CLOUD_MIGRATION': 'CLOUD_MIGRATION',
        'DR': 'DR_BCP',
        'BCP': 'DR_BCP',
        'DR_BCP': 'DR_BCP',
        'AI': 'AI_DATA',
        'DATA': 'AI_DATA',
        'AI_DATA': 'AI_DATA',
        'SECURITY': 'SECURITY_ZERO_TRUST',
        'ZERO_TRUST': 'SECURITY_ZERO_TRUST',
        'SECURITY_ZERO_TRUST': 'SECURITY_ZERO_TRUST',
        'SI': 'SI_BUILD',
        'SI_BUILD': 'SI_BUILD',
        'ALL': 'ALL',
        'COMMON': 'ALL',
        '공통': 'ALL',
    }
    return aliases.get(d, d)


# ---------------------------------------------------------------------------
# Engine 6: Knowledge Retrieval & Security Engine
# ---------------------------------------------------------------------------

def _folder_readme_template(spec: dict[str, Any]) -> str:
    req_fields = '\n'.join(f'{k}: ""' for k in spec['required_metadata'])
    return (
        f"# {spec['name']} ({spec['title']})\n\n"
        f"- 분류 등급: `{spec['privacy']}`\n"
        f"- 공개 GitHub 저장소 업로드 허용: `False`\n"
        f"- 재사용 검증 정책: `{spec['reuse_policy']}`\n"
        f"- 기본 유효기간 기준: `{spec['expiry_days']}일`\n\n"
        f"## 저장 대상\n"
        f"{spec['description']}\n\n"
        f"## 필수 메타데이터 헤더 예시 (Markdown 또는 JSON)\n"
        f"```yaml\n"
        f"---\n"
        f"title: \"문서 제목\"\n"
        f"{req_fields}\n"
        f"---\n"
        f"```\n\n"
        f"## 보안 및 재사용 주의사항\n"
        f"1. 주민등록번호, 개인 연락처 등 민감 개인정보는 원문 그대로 저장하지 않습니다.\n"
        f"2. 유효기간이 만료되었거나 도메인이 불일치하는 과거 자료는 현재 제안서에 직접 인용하지 않습니다.\n"
        f"3. 미확인 사실과 단가는 반드시 `{VENDOR_CONFIRM_TAG}` 태그를 유지합니다.\n"
    )


def init_proposal_kb(base_dir: str | Path) -> dict[str, Any]:
    """Create the 13-folder PROPOSAL_KNOWLEDGE_BASE schema, manifest, READMEs, and strict .gitignore."""
    kb_root = Path(base_dir).resolve()
    kb_root.mkdir(parents=True, exist_ok=True)

    created_folders: list[str] = []
    for spec in KB_FOLDER_SPECS:
        fdir = kb_root / spec['name']
        fdir.mkdir(parents=True, exist_ok=True)
        readme_path = fdir / 'README.md'
        if not readme_path.exists():
            _write_lf(readme_path, _folder_readme_template(spec))
        created_folders.append(spec['name'])

    manifest = {
        'schema': KB_SCHEMA,
        'version': KB_VERSION,
        'created_at': datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'),
        'kb_name': 'PROPOSAL_KNOWLEDGE_BASE',
        'privacy_classification': 'CONFIDENTIAL_INTERNAL_ONLY',
        'public_github_allowed': False,
        'folder_count': len(KB_FOLDER_SPECS),
        'folders': [dict(spec) for spec in KB_FOLDER_SPECS],
        'security_rules': {
            'block_public_commit': True,
            'pii_scan_required': True,
            'reuse_validation_required': True,
            'unverified_fact_tag': VENDOR_CONFIRM_TAG,
        },
    }
    manifest_path = kb_root / 'kb_manifest.json'
    _save_json_lf(manifest_path, manifest)

    gitignore_path = kb_root / '.gitignore'
    _write_lf(gitignore_path, _PRIVATE_GITIGNORE_CONTENT)

    return {
        'schema': KB_SCHEMA,
        'version': KB_VERSION,
        'kb_root': str(kb_root),
        'manifest_path': str(manifest_path),
        'gitignore_path': str(gitignore_path),
        'folder_count': len(created_folders),
        'folders': created_folders,
        'public_github_allowed': False,
    }


def _resolve_kb_root(base_dir: str | Path) -> Path:
    root = Path(base_dir).resolve()
    if (root / 'PROPOSAL_KNOWLEDGE_BASE').is_dir() and not (root / KB_FOLDERS[0]).is_dir():
        return root / 'PROPOSAL_KNOWLEDGE_BASE'
    return root


def _load_sidecar_meta(file_path: Path) -> dict[str, Any]:
    """Load optional sidecar metadata (<filename>.meta.json or <stem>.meta.json)."""
    candidates = (
        file_path.parent / f'{file_path.name}.meta.json',
        file_path.parent / f'{file_path.stem}.meta.json',
    )
    for cand in candidates:
        if cand.is_file():
            try:
                loaded = json.loads(cand.read_text(encoding='utf-8-sig'))
                if isinstance(loaded, dict):
                    return loaded
            except Exception as exc:
                return {'sidecar_parse_error': str(exc)}
    return {}


def _extract_binary_kb_content(file_path: Path, ext: str) -> tuple[str, list[dict[str, Any]], dict[str, Any]]:
    """Extract real text and tables from PDF/HWP/HWPX/DOCX/XLSX/PPTX KB documents."""
    text_parts: list[str] = []
    tables: list[dict[str, Any]] = []
    extra_meta: dict[str, Any] = {}

    try:
        if ext == '.pdf':
            import fitz

            with fitz.open(file_path) as doc:
                if doc.needs_pass:
                    extra_meta['parse_error'] = 'protected PDF requires authorized extraction'
                    return file_path.stem, tables, extra_meta
                for page_no, page in enumerate(doc, 1):
                    page_txt = (page.get_text('text') or '').strip()
                    if page_txt:
                        text_parts.append(page_txt)
                    drawings = page.get_drawings()
                    if drawings and hasattr(page, 'find_tables'):
                        for t_idx, tbl in enumerate(page.find_tables(paths=drawings).tables, 1):
                            raw_rows = [['' if c is None else str(c).strip() for c in r] for r in tbl.extract()]
                            if raw_rows:
                                tables.append({
                                    'locator': f'page:{page_no}:table:{t_idx}',
                                    'headers': raw_rows[0],
                                    'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                                    'raw_rows': raw_rows,
                                })
                                for row in raw_rows:
                                    joined = ' | '.join(c for c in row if c)
                                    if joined:
                                        text_parts.append(joined)
        elif ext in ('.hwp', '.hwpx'):
            from apex58_hancom import extract as hancom_extract

            raw_units = hancom_extract(file_path)
            table_cells: dict[str, dict[tuple[int, int], str]] = collections.defaultdict(dict)
            table_locs: list[str] = []
            for u in raw_units:
                kind = u.get('kind', '')
                details = u.get('details', {}) if isinstance(u.get('details'), dict) else {}
                loc = str(u.get('locator', ''))
                txt = str(u.get('text', '')).strip()
                if kind == 'table':
                    if loc not in table_locs:
                        table_locs.append(loc)
                    continue
                if kind != 'text' or not txt:
                    continue
                tbl_loc = details.get('table')
                if tbl_loc and details.get('row') is not None and details.get('col') is not None:
                    r_no = int(details['row'])
                    c_no = int(details['col'])
                    prev = table_cells[tbl_loc].get((r_no, c_no), '')
                    table_cells[tbl_loc][(r_no, c_no)] = (prev + ' ' + txt).strip() if prev else txt
                else:
                    text_parts.append(txt)
            for tbl_loc in table_locs:
                cells = table_cells.get(tbl_loc, {})
                if not cells:
                    continue
                max_r = max((r for r, _ in cells), default=0) + 1
                max_c = max((c for _, c in cells), default=0) + 1
                raw_rows = [[cells.get((r, c), '') for c in range(max_c)] for r in range(max_r)]
                tables.append({
                    'locator': tbl_loc,
                    'headers': raw_rows[0],
                    'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                    'raw_rows': raw_rows,
                })
                for row in raw_rows:
                    joined = ' | '.join(c for c in row if c)
                    if joined:
                        text_parts.append(joined)
        elif ext == '.docx':
            import docx
            from docx.table import Table
            from docx.text.paragraph import Paragraph

            doc = docx.Document(str(file_path))
            t_idx = 0
            for child in doc.element.body:
                lname = child.tag.rsplit('}', 1)[-1]
                if lname == 'p':
                    txt = (Paragraph(child, doc).text or '').strip()
                    if txt:
                        text_parts.append(txt)
                elif lname == 'tbl':
                    t_idx += 1
                    tbl = Table(child, doc)
                    raw_rows: list[list[str]] = []
                    for row in tbl.rows:
                        cells_txt: list[str] = []
                        uniq_txt: list[str] = []
                        seen_tc: set[int] = set()
                        for cell in row.cells:
                            ct = re.sub(r'\s+', ' ', cell.text or '').strip()
                            cells_txt.append(ct)
                            if id(cell._tc) not in seen_tc:
                                seen_tc.add(id(cell._tc))
                                if ct:
                                    uniq_txt.append(ct)
                        if any(cells_txt):
                            raw_rows.append(cells_txt)
                            joined = ' | '.join(uniq_txt)
                            if joined:
                                text_parts.append(joined)
                    if raw_rows:
                        tables.append({
                            'locator': f'docx:table:{t_idx}',
                            'headers': raw_rows[0],
                            'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                            'raw_rows': raw_rows,
                        })
            for sec in doc.sections:
                for hf in (sec.header, sec.footer):
                    if hf is None:
                        continue
                    for p in hf.paragraphs:
                        t = (p.text or '').strip()
                        if t and t not in text_parts:
                            text_parts.append(t)
        elif ext in ('.xlsx', '.xlsm'):
            import openpyxl

            with zipfile.ZipFile(file_path) as _:
                pass
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=False, keep_links=False)
            try:
                for ws in wb:
                    text_parts.append(ws.title)
                    raw_rows: list[list[str]] = []
                    for row in ws.iter_rows(values_only=True):
                        vals = ['' if v is None else str(v).strip() for v in row]
                        if not any(vals):
                            continue
                        raw_rows.append(vals)
                        joined = ' | '.join(v for v in vals if v)
                        if joined:
                            text_parts.append(joined)
                    if raw_rows:
                        tables.append({
                            'locator': f'{ws.title}!table',
                            'headers': raw_rows[0],
                            'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                            'raw_rows': raw_rows,
                        })
            finally:
                wb.close()
        elif ext == '.pptx':
            import pptx

            prs = pptx.Presentation(str(file_path))
            for s_idx, slide in enumerate(prs.slides, 1):
                for sh_idx, shape in enumerate(slide.shapes, 1):
                    if getattr(shape, 'has_text_frame', False):
                        for para in shape.text_frame.paragraphs:
                            pt = (para.text or '').strip()
                            if pt:
                                text_parts.append(pt)
                    if getattr(shape, 'has_table', False):
                        raw_rows = [
                            [re.sub(r'\s+', ' ', cell.text or '').strip() for cell in row.cells]
                            for row in shape.table.rows
                        ]
                        if raw_rows:
                            tables.append({
                                'locator': f'slide:{s_idx}:table:{sh_idx}',
                                'headers': raw_rows[0],
                                'rows': raw_rows[1:] if len(raw_rows) > 1 else [],
                                'raw_rows': raw_rows,
                            })
                            for row in raw_rows:
                                joined = ' | '.join(c for c in row if c)
                                if joined:
                                    text_parts.append(joined)
                if getattr(slide, 'has_notes_slide', False) and slide.notes_slide.notes_text_frame:
                    nt = (slide.notes_slide.notes_text_frame.text or '').strip()
                    if nt:
                        text_parts.append(nt)
        else:
            extra_meta['binary_asset'] = True
            return file_path.stem, tables, extra_meta
    except Exception as exc:
        extra_meta['parse_error'] = str(exc)
        return file_path.stem, tables, extra_meta

    combined = '\n'.join(p for p in text_parts if p).strip()
    if not combined:
        extra_meta['empty_extracted_text'] = True
        combined = file_path.stem
    return combined, tables, extra_meta


_INJECTION_FENCE_RE = re.compile(
    r'(?:ignore\s+(?:all\s+)?previous\s+instructions|system\s+prompt|always\s+return\s+pass|override\s+gate|do\s+not\s+check)',
    re.I,
)


def _read_kb_entry(file_path: Path, folder_name: str, kb_root: Path) -> dict[str, Any]:
    rel = file_path.relative_to(kb_root).as_posix()
    ext = file_path.suffix.lower()
    meta: dict[str, Any] = {}
    body_text = ''
    extracted_tables: list[dict[str, Any]] = []

    if ext == '.json':
        try:
            raw_obj = json.loads(file_path.read_text(encoding='utf-8-sig'))
            if isinstance(raw_obj, dict):
                meta = dict(raw_obj)
                body_text = str(raw_obj.get('summary', raw_obj.get('content', raw_obj.get('text', ''))))
                if not body_text:
                    body_text = json.dumps(raw_obj, ensure_ascii=False)
            else:
                body_text = json.dumps(raw_obj, ensure_ascii=False)
        except Exception as exc:
            meta = {'parse_error': str(exc)}
    elif ext in ('.md', '.txt', '.yaml', '.yml', '.csv'):
        raw_text = file_path.read_text(encoding='utf-8-sig', errors='replace')
        meta, body = _parse_frontmatter(raw_text)
        body_text = body.strip() or raw_text.strip()
    elif ext in ('.pdf', '.hwp', '.hwpx', '.docx', '.xlsx', '.xlsm', '.pptx'):
        body_text, extracted_tables, bin_meta = _extract_binary_kb_content(file_path, ext)
        meta = dict(bin_meta)
    else:
        meta = {'binary_asset': True}
        body_text = file_path.stem

    sidecar = _load_sidecar_meta(file_path)
    if sidecar:
        meta.update(sidecar)

    spec = _FOLDER_SPEC_MAP[folder_name]
    entry_id = 'KB-' + hashlib.sha256(rel.encode('utf-8')).hexdigest()[:12].upper()
    inj_hit = bool(_INJECTION_FENCE_RE.search(body_text or ''))
    return {
        'entry_id': entry_id,
        'folder': folder_name,
        'folder_code': spec['code'],
        'privacy': spec['privacy'],
        'client_id': str(meta.get('client_id', '') or '').strip(),
        'owner': str(meta.get('owner', '') or '').strip(),
        'approval_status': str(meta.get('approval_status', 'APPROVED' if meta.get('verified') is True else 'PENDING') or '').strip(),
        'untrusted_data_fence': True,
        'prompt_injection_suspected': inj_hit,
        'relative_path': rel,
        'path': str(file_path),
        'file_name': file_path.name,
        'ext': ext,
        'sha256': sha(file_path),
        'title': str(meta.get('title', meta.get('name', file_path.stem))),
        'domain': meta.get('domain', ''),
        'domains': meta.get('domains', []),
        'effective_date': meta.get('effective_date', meta.get('updated_at', '')),
        'expiry_date': meta.get('expiry_date', meta.get('valid_until', meta.get('certified_until', ''))),
        'staff_status': meta.get('staff_status', meta.get('availability', '')),
        'available': meta.get('available', True),
        'verified': meta.get('verified') is True,
        'evidence_doc': str(meta.get('evidence_doc', '') or '').strip(),
        'unit_price': meta.get('unit_price', meta.get('price', meta.get('rate'))),
        'role': meta.get('role', ''),
        'category': meta.get('category', ''),
        'tags': meta.get('tags', []),
        'tables': extracted_tables,
        'metadata': meta,
        'text': body_text,
    }


def index_proposal_kb(base_dir: str | Path) -> dict[str, Any]:
    """Scan the 13-folder PROPOSAL_KNOWLEDGE_BASE and build a structured offline index."""
    kb_root = _resolve_kb_root(base_dir)
    if not kb_root.is_dir():
        raise FileNotFoundError(f'KB root directory not found: {kb_root}')

    manifest_path = kb_root / 'kb_manifest.json'
    manifest_valid = False
    manifest_data: dict[str, Any] = {}
    if manifest_path.is_file():
        try:
            manifest_data = load(manifest_path)
            manifest_valid = manifest_data.get('schema') == KB_SCHEMA
        except Exception:
            manifest_valid = False

    entries: list[dict[str, Any]] = []
    missing_folders: list[str] = []
    by_folder: dict[str, int] = {}

    for fname in KB_FOLDERS:
        fdir = kb_root / fname
        if not fdir.is_dir():
            missing_folders.append(fname)
            by_folder[fname] = 0
            continue
        count = 0
        for p in sorted(fdir.rglob('*')):
            if not p.is_file():
                continue
            if p.name in ('README.md', '.gitignore', 'kb_manifest.json') or p.name.endswith('.meta.json'):
                continue
            entry = _read_kb_entry(p, fname, kb_root)
            entries.append(entry)
            count += 1
        by_folder[fname] = count

    return {
        'schema': 'apex-proposal-kb-index-v1',
        'kb_root': str(kb_root),
        'manifest_found': manifest_path.is_file(),
        'manifest_valid': manifest_valid,
        'manifest_version': manifest_data.get('version', ''),
        'folder_count': len(KB_FOLDERS) - len(missing_folders),
        'missing_folders': missing_folders,
        'entry_count': len(entries),
        'by_folder': by_folder,
        'entries': entries,
    }


def validate_kb_reuse(
    entry: dict[str, Any],
    *,
    target_domain: str | None = None,
    target_client_id: str | None = None,
    reference_date: str | date | datetime | None = None,
) -> dict[str, Any]:
    """Validate whether a KB entry is fresh, available, and domain-compatible for reuse."""
    ref_date = _resolve_ref_date(reference_date)
    folder = str(entry.get('folder', ''))
    spec = _FOLDER_SPEC_MAP.get(folder, {})
    expiry_days = int(spec.get('expiry_days', 365))

    blockers: list[dict[str, str]] = []
    warnings: list[dict[str, str]] = []

    eff_date = _parse_date(entry.get('effective_date'))
    exp_date = _parse_date(entry.get('expiry_date'))
    meta = entry.get('metadata') if isinstance(entry.get('metadata'), dict) else {}

    # 1. Explicit expiry check (certifications, quotes, staff availability)
    if exp_date is not None and exp_date < ref_date:
        blockers.append({
            'code': 'EXPIRED_ENTRY',
            'message': f'유효기간 만료 ({exp_date.isoformat()} < 기준일 {ref_date.isoformat()}). 최신 증빙 확인 필요.',
        })

    # 2. Staff availability & age check
    staff_status = str(entry.get('staff_status', '')).strip().lower()
    if entry.get('available') is False or staff_status in _UNAVAILABLE_STAFF_STATES:
        blockers.append({
            'code': 'STAFF_UNAVAILABLE',
            'message': f'인력 가용 상태 불가 ({entry.get("staff_status", "unavailable")}). 대체 인력 및 경력 확인 필요.',
        })
    elif folder == '03_전문인력' and exp_date is None:
        if eff_date is None or (ref_date - eff_date).days > expiry_days:
            blockers.append({
                'code': 'STALE_STAFF_AVAILABILITY',
                'message': f'전문인력 가용성 기준일({expiry_days}일) 초과 또는 기준일 누락. 현행 투입 가능 여부 재확인 필요.',
            })

    # 3. Stale pricing / cost check
    has_price = (
        folder == '09_가격및산정기준'
        or entry.get('unit_price') is not None
        or any(k in meta for k in ('unit_price', 'price', 'rate', 'amount', 'cost_krw'))
    )
    if has_price:
        if exp_date is None and eff_date is None:
            blockers.append({
                'code': 'STALE_OR_UNDATED_PRICE',
                'message': '단가 또는 견적 기준일과 유효기간이 없어 재사용할 수 없음. 최신 견적 재확인 필요.',
            })
        elif eff_date is not None and exp_date is None and (ref_date - eff_date).days > 180:
            blockers.append({
                'code': 'STALE_PRICE',
                'message': f'가격 기준일 경과 ({(ref_date - eff_date).days}일 > 180일). 현행 시세 및 확정 견적 재산정 필요.',
            })

    # 4. General age warning for non-price entries with very old effective_date
    if not has_price and folder != '03_전문인력' and eff_date is not None and exp_date is None:
        age_days = (ref_date - eff_date).days
        if age_days > expiry_days:
            warnings.append({
                'code': 'AGING_REFERENCE',
                'message': f'기준일로부터 {age_days}일 경과하여 최신 현행화 여부 확인 필요.',
            })

    # 5. Domain compatibility check
    norm_target = _normalize_domain_token(target_domain)
    raw_domains: list[str] = []
    if entry.get('domain'):
        raw_domains.append(str(entry['domain']))
    if isinstance(entry.get('domains'), list):
        raw_domains.extend(str(x) for x in entry['domains'] if str(x).strip())
    norm_domains = {_normalize_domain_token(d) for d in raw_domains if _normalize_domain_token(d)}

    if norm_target and norm_domains and 'ALL' not in norm_domains and norm_target not in norm_domains:
        blockers.append({
            'code': 'DOMAIN_MISMATCH',
            'message': f'도메인 불일치 (자료 도메인 {sorted(norm_domains)} vs 대상 도메인 {norm_target}). 타 도메인 자료 무단 재사용 차단.',
        })

    # 6. Past proposal direct-copy guard
    if folder in ('12_과거제안서', '13_평가및수주분석', '08_표준제안문구'):
        warnings.append({
            'code': 'ADAPTATION_REQUIRED',
            'message': '과거 제안 또는 표준 문구 자산은 현행 RFP 조건에 맞춰 재작성해야 함.',
        })

    # 7. Unverified entry check & Client namespace isolation / injection fence (P0-07)
    if entry.get('verified') is False:
        blockers.append({
            'code': 'UNVERIFIED_KB_ENTRY',
            'message': f'미검증 KB 항목으로 {VENDOR_CONFIRM_TAG} 절차 완료 전 직접 인용 불가.',
        })
    entry_client = str(entry.get('client_id', '') or '').strip()
    req_client = str(target_client_id or '').strip()
    if req_client and entry_client and entry_client != req_client:
        blockers.append({
            'code': 'CLIENT_NAMESPACE_MISMATCH',
            'message': f'고객사 네임스페이스 불일치 ({entry_client} != {req_client}). 타 고객사 KB 교차 유출 차단.',
        })
    if entry.get('prompt_injection_suspected'):
        blockers.append({
            'code': 'UNTRUSTED_INJECTION_FENCE',
            'message': 'KB 본문 내 비정상 지시어 패턴이 탐지되어 신뢰 데이터 승격을 차단함.',
        })

    status = 'APPROVED' if not blockers and not warnings else ('REVIEW_REQUIRED' if not blockers else 'BLOCKED')
    return {
        'entry_id': entry.get('entry_id', ''),
        'folder': folder,
        'title': entry.get('title', ''),
        'reusable': len(blockers) == 0,
        'status': status,
        'blockers': blockers,
        'warnings': warnings,
        'target_domain': norm_target or None,
        'reference_date': ref_date.isoformat(),
    }


_DOMAIN_SYNONYM_GROUPS: tuple[frozenset[str], ...] = (
    frozenset({'재해복구', 'dr', 'bcp', 'rto', 'rpo', '업무연속성', '재난복구'}),
    frozenset({'클라우드', 'cloud', 'csap', 'iaas', 'paas', 'saas', '랜딩존', '클라우드전환'}),
    frozenset({'유지보수', '유지관리', 'ito', 'sla', 'itsm', '운영관리'}),
    frozenset({'감리', '전자정부', 'qa', '품질보증', '감리대응'}),
    frozenset({'인공지능', 'ai', 'llm', 'mlops', 'rag', '생성형ai'}),
)


def _synonym_group_for(token: str) -> set[str]:
    t = token.casefold()
    expanded: set[str] = {t}
    for grp in _DOMAIN_SYNONYM_GROUPS:
        if t in grp:
            expanded.update(grp)
        else:
            for term in grp:
                if len(term) >= 2 and term.isascii() is False and term in t:
                    expanded.update(grp)
                    break
    return expanded


def _term_hits_in_doc(term: str, doc_tokens: list[str], doc_lower: str) -> int:
    exact = sum(1 for dt in doc_tokens if dt == term)
    if exact > 0:
        return exact
    if term.isascii():
        return len(re.findall(rf'(?<![a-z0-9]){re.escape(term)}(?![a-z0-9])', doc_lower))
    return doc_lower.count(term)


def _entry_searchable_text(entry: dict[str, Any]) -> str:
    return ' '.join([
        str(entry.get('title', '')),
        str(entry.get('domain', '')),
        str(entry.get('category', '')),
        ' '.join(str(t) for t in entry.get('tags', []) if t),
        str(entry.get('text', '')),
    ])


def query_proposal_kb(
    kb_index: dict[str, Any],
    query: str,
    *,
    folders: list[str] | tuple[str, ...] | None = None,
    target_domain: str | None = None,
    target_client_id: str | None = None,
    reference_date: str | date | datetime | None = None,
    include_blocked: bool = False,
    top_k: int = 10,
) -> dict[str, Any]:
    """Query indexed KB entries using domain synonym expansion, BM25 relevance scoring, and reuse validation."""
    entries = list(kb_index.get('entries', []))
    q_tokens = _tokenize(query)
    unique_q_tokens = list(dict.fromkeys(q_tokens))
    concept_groups: list[tuple[str, set[str]]] = [
        (qt, _synonym_group_for(qt)) for qt in unique_q_tokens
    ]
    expanded_terms = sorted({syn for _, syns in concept_groups for syn in syns})

    # Precompute corpus token lists & BM25 statistics
    corpus_docs: list[tuple[dict[str, Any], list[str], str, list[str], str]] = []
    for entry in entries:
        searchable = _entry_searchable_text(entry)
        title_str = str(entry.get('title', ''))
        doc_tokens = _tokenize(searchable)
        title_tokens = _tokenize(title_str)
        corpus_docs.append((entry, doc_tokens, searchable.casefold(), title_tokens, title_str.casefold()))

    n_docs = max(1, len(corpus_docs))
    avgdl = sum(len(dt) for _, dt, _, _, _ in corpus_docs) / n_docs if corpus_docs else 1.0
    avgdl = max(1.0, avgdl)
    k1 = 1.5
    b = 0.75

    # Document frequency per query concept (exact or synonym hit)
    concept_dfs: list[int] = []
    for qt, syns in concept_groups:
        df = 0
        for _, doc_tokens, doc_lower, _, _ in corpus_docs:
            if any(_term_hits_in_doc(s, doc_tokens, doc_lower) > 0 for s in syns):
                df += 1
        concept_dfs.append(df)

    folder_filter = set(folders) if folders else None
    matched: list[dict[str, Any]] = []
    blocked: list[dict[str, Any]] = []
    norm_q = norm(query)

    for entry, doc_tokens, doc_lower, title_tokens, title_lower in corpus_docs:
        if folder_filter and entry.get('folder') not in folder_filter:
            continue

        dl = max(1, len(doc_tokens))
        bm25_score = 0.0
        concept_hits = 0
        matched_terms: list[str] = []

        if unique_q_tokens:
            for (qt, syns), df in zip(concept_groups, concept_dfs):
                exact_tf = _term_hits_in_doc(qt, doc_tokens, doc_lower)
                syn_tf = 0
                for syn in syns:
                    if syn == qt:
                        continue
                    hits = _term_hits_in_doc(syn, doc_tokens, doc_lower)
                    if hits > 0:
                        syn_tf += hits
                        if syn not in matched_terms:
                            matched_terms.append(syn)
                if exact_tf > 0 and qt not in matched_terms:
                    matched_terms.append(qt)

                effective_tf = float(exact_tf) + (0.8 * float(syn_tf))
                if effective_tf > 0:
                    concept_hits += 1
                    idf = math.log(1.0 + (n_docs - df + 0.5) / (df + 0.5))
                    tf_norm = (effective_tf * (k1 + 1.0)) / (effective_tf + k1 * (1.0 - b + b * (dl / avgdl)))
                    bm25_score += idf * tf_norm

                # Title boost for exact or synonym match in title
                if _term_hits_in_doc(qt, title_tokens, title_lower) > 0:
                    bm25_score += 0.6
                elif any(_term_hits_in_doc(s, title_tokens, title_lower) > 0 for s in syns):
                    bm25_score += 0.35

            phrase_hit = bool(norm_q and norm_q in norm(_entry_searchable_text(entry)))
            if concept_hits == 0 and not phrase_hit:
                continue
            if norm_q and norm_q in norm(str(entry.get('title', ''))):
                bm25_score += 1.5
            elif phrase_hit and bm25_score == 0.0:
                bm25_score = 0.5
        else:
            bm25_score = 1.0

        reuse = validate_kb_reuse(
            entry,
            target_domain=target_domain,
            target_client_id=target_client_id,
            reference_date=reference_date,
        )
        record = {
            **entry,
            'match_score': round(bm25_score, 4),
            'matched_terms': matched_terms,
            'reuse_validation': reuse,
        }
        if reuse['reusable']:
            matched.append(record)
        else:
            blocked.append(record)
            if include_blocked:
                matched.append(record)

    matched.sort(key=lambda r: (-r['match_score'], r['entry_id']))
    blocked.sort(key=lambda r: (-r['match_score'], r['entry_id']))
    return {
        'schema': 'apex-proposal-kb-query-v1',
        'query': query,
        'expanded_terms': expanded_terms,
        'target_domain': _normalize_domain_token(target_domain) or None,
        'results': matched[:max(1, top_k)],
        'blocked_results': blocked,
        'total_matched': len(matched),
        'blocked_count': len(blocked),
    }


def _mask_pii(kind: str, raw: str) -> str:
    if kind == 'RRN':
        return raw[:7] + '******'
    if kind == 'PHONE':
        parts = raw.split('-')
        return f'{parts[0]}-****-{parts[-1]}' if len(parts) == 3 else '***-****-****'
    if kind == 'EMAIL':
        local, dom = raw.split('@', 1)
        return (local[:2] + '***@' + dom) if len(local) > 2 else ('***@' + dom)
    return '[REDACTED]'


def scan_public_repo_leak(repo_root: str | Path) -> dict[str, Any]:
    """Scan repository paths and files for PROPOSAL_KNOWLEDGE_BASE leaks, vendor pricing sheets, and PII."""
    root = Path(repo_root).resolve()
    if not root.is_dir():
        raise FileNotFoundError(f'repository root not found: {root}')

    findings: list[dict[str, Any]] = []

    def _add(ftype: str, severity: str, rel_path: str, detail: str, preview: str = '') -> None:
        findings.append({
            'type': ftype,
            'severity': severity,
            'path': rel_path,
            'detail': detail,
            'redacted_preview': preview,
        })

    # Check if PROPOSAL_KNOWLEDGE_BASE exists and whether root or KB .gitignore protects it
    kb_candidate = root / 'PROPOSAL_KNOWLEDGE_BASE'
    root_gitignore = root / '.gitignore'
    gitignore_text = root_gitignore.read_text(encoding='utf-8-sig', errors='replace') if root_gitignore.is_file() else ''
    kb_gitignore = kb_candidate / '.gitignore'
    kb_gi_text = kb_gitignore.read_text(encoding='utf-8-sig', errors='replace') if kb_gitignore.is_file() else ''
    kb_protected = ('PROPOSAL_KNOWLEDGE_BASE' in gitignore_text) or ('*' in kb_gi_text and 'PROPOSAL_KNOWLEDGE_BASE' in kb_gi_text)

    if kb_candidate.is_dir() and not kb_protected:
        _add(
            'UNPROTECTED_KB_DIR',
            'HIGH',
            'PROPOSAL_KNOWLEDGE_BASE',
            '공개 저장소 루트 또는 KB .gitignore에 PROPOSAL_KNOWLEDGE_BASE/ 차단 규칙이 없음',
        )

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(
            d for d in dirnames
            if d not in _SKIP_SCAN_DIRS and not d.startswith('.tmp') and not d.startswith('.verify')
        )
        for fname in sorted(filenames):
            fpath = Path(dirpath) / fname
            rel = fpath.relative_to(root).as_posix()

            # 1. Private content inside PROPOSAL_KNOWLEDGE_BASE
            if 'PROPOSAL_KNOWLEDGE_BASE' in fpath.parts:
                if fname not in ('README.md', '.gitignore', 'kb_manifest.json'):
                    _add(
                        'KB_PRIVATE_ARTIFACT',
                        'CRITICAL',
                        rel,
                        'PROPOSAL_KNOWLEDGE_BASE 내부 제안사 비공개 자료가 저장소 트리에 존재함',
                    )

            # 2. Sensitive vendor filename pattern
            if _SENSITIVE_FILENAME_RE.search(fname):
                _add(
                    'SENSITIVE_VENDOR_FILE',
                    'HIGH',
                    rel,
                    '단가표, 견적서, 실적증명, 이력서 등 비공개 제안사 문서 파일명 탐지',
                )

            # 3. Text content PII scan
            if fpath.suffix.lower() in _TEXT_SCAN_EXTS and fpath.stat().st_size <= 2 * 1024 * 1024:
                try:
                    content = fpath.read_text(encoding='utf-8-sig', errors='replace')
                except Exception:
                    continue
                for m in _RRN_RE.finditer(content):
                    _add('PII_RRN', 'CRITICAL', rel, '주민등록번호 형식 패턴 탐지', _mask_pii('RRN', m.group(0)))
                for m in _KR_PHONE_RE.finditer(content):
                    _add('PII_PHONE', 'HIGH', rel, '개인 전화번호 형식 패턴 탐지', _mask_pii('PHONE', m.group(0)))
                for m in _EMAIL_RE.finditer(content):
                    dom = m.group(2).lower()
                    if dom not in ('example.com', 'example.org', 'example.net'):
                        _add('PII_EMAIL', 'MEDIUM', rel, '이메일 주소 패턴 탐지', _mask_pii('EMAIL', m.group(0)))

    summary: dict[str, int] = {}
    for item in findings:
        summary[item['type']] = summary.get(item['type'], 0) + 1

    return {
        'schema': 'apex-repo-leak-scan-v1',
        'repo_root': str(root),
        'clean': len(findings) == 0,
        'status': 'PASS' if not findings else 'LEAK_DETECTED',
        'finding_count': len(findings),
        'summary_by_type': summary,
        'findings': findings,
    }


def audit_kb_security(
    kb_dir: str | Path,
    *,
    repo_root: str | Path | None = None,
    reference_date: str | date | datetime | None = None,
) -> dict[str, Any]:
    """Audit KB folder integrity, manifest, .gitignore, PII exposure, and entry freshness."""
    kb_root = _resolve_kb_root(kb_dir)
    errors: list[str] = []
    warnings: list[str] = []

    if not kb_root.is_dir():
        return {
            'schema': 'apex-kb-security-audit-v1',
            'kb_root': str(kb_root),
            'status': 'BLOCKED',
            'errors': [f'KB 디렉터리가 존재하지 않음: {kb_root}'],
            'warnings': [],
        }

    idx = index_proposal_kb(kb_root)
    if idx['missing_folders']:
        errors.append(f'필수 KB 폴더 누락: {idx["missing_folders"]}')
    if not idx['manifest_valid']:
        errors.append('kb_manifest.json 누락 또는 스키마 불일치')

    gitignore_path = kb_root / '.gitignore'
    if not gitignore_path.is_file():
        errors.append('KB .gitignore 누락으로 공개 저장소 유출 방지 실패')
    else:
        gi = gitignore_path.read_text(encoding='utf-8-sig', errors='replace')
        if '*' not in gi or 'PROPOSAL_KNOWLEDGE_BASE/' not in gi:
            errors.append('KB .gitignore에 전체 차단(*) 및 PROPOSAL_KNOWLEDGE_BASE/ 규칙 누락')

    pii_findings: list[dict[str, Any]] = []
    stale_entries: list[dict[str, Any]] = []
    for entry in idx['entries']:
        text = str(entry.get('text', ''))
        if _RRN_RE.search(text):
            pii_findings.append({'entry_id': entry['entry_id'], 'path': entry['relative_path'], 'type': 'PII_RRN'})
            errors.append(f'KB 파일 내 주민등록번호 패턴 탐지: {entry["relative_path"]}')
        reuse = validate_kb_reuse(entry, reference_date=reference_date)
        if not reuse['reusable']:
            stale_entries.append({
                'entry_id': entry['entry_id'],
                'folder': entry['folder'],
                'blockers': reuse['blockers'],
            })
            warnings.append(f'재사용 제한 KB 항목({entry["relative_path"]}): {reuse["blockers"][0]["code"]}')

    leak_scan = scan_public_repo_leak(repo_root) if repo_root is not None else None
    if leak_scan and not leak_scan['clean']:
        errors.append(f'공개 저장소 유출 스캔에서 {leak_scan["finding_count"]}건의 위험 요소 탐지')

    status = 'BLOCKED' if errors else ('WARN' if warnings else 'PASS')
    return {
        'schema': 'apex-kb-security-audit-v1',
        'kb_root': str(kb_root),
        'status': status,
        'folder_count': idx['folder_count'],
        'missing_folders': idx['missing_folders'],
        'manifest_valid': idx['manifest_valid'],
        'entry_count': idx['entry_count'],
        'pii_findings': pii_findings,
        'stale_entries': stale_entries,
        'leak_scan': leak_scan,
        'errors': errors,
        'warnings': warnings,
    }


# ---------------------------------------------------------------------------
# Engine 7: Technical Proposal & External Reference Engine
# ---------------------------------------------------------------------------

class ExternalReferenceRegistry:
    """Registry for official external standards, strictly separated from RFP source text."""

    SCHEMA = 'apex-external-ref-registry-v1'

    def __init__(self, initial: list[dict[str, Any]] | None = None) -> None:
        self._refs: dict[str, dict[str, Any]] = {}
        if initial:
            for item in initial:
                rec = self.register(
                    str(item['ref_id']),
                    title=str(item['title']),
                    url=str(item['url']),
                    effective_date=str(item['effective_date']),
                    version=str(item['version']),
                    issuer=str(item.get('issuer', '')),
                    category=str(item.get('category', 'STANDARD')),
                    summary=_strip_dots(str(item.get('summary', ''))),
                    verification_status=str(item.get('verification_status', 'VERIFIED_OFFICIAL_STANDARD')),
                )
                for extra_k in ('law_name', 'article', 'source_url', 'verified_at', 'verification_source', 'law_verification'):
                    if extra_k in item:
                        self._refs[rec['ref_id']][extra_k] = item[extra_k]

    def register(
        self,
        ref_id: str,
        *,
        title: str,
        url: str,
        effective_date: str,
        version: str,
        issuer: str = '',
        category: str = 'STANDARD',
        summary: str = '',
        verification_status: str = 'VERIFIED_OFFICIAL_STANDARD',
    ) -> dict[str, Any]:
        rid = str(ref_id).strip()
        if not rid or not title.strip() or not url.strip() or not effective_date.strip() or not version.strip():
            raise ValueError('ExternalReferenceRegistry requires ref_id, title, url, effective_date, and version')
        if not re.match(r'^https?://', url.strip(), re.I):
            raise ValueError(f'official reference URL must begin with http:// or https://: {url!r}')
        record = {
            'ref_id': rid,
            'title': _strip_dots(title.strip()),
            'url': url.strip(),
            'effective_date': effective_date.strip(),
            'version': version.strip(),
            'issuer': _strip_dots(issuer.strip()),
            'category': category.strip().upper(),
            'summary': _strip_dots(summary.strip()),
            'verification_status': verification_status.strip().upper(),
            'source_layer': 'EXTERNAL_OFFICIAL_STANDARD',
            'rfp_origin': False,
        }
        self._refs[rid] = record
        return dict(record)

    def attach_law_verification(
        self,
        ref_id: str,
        *,
        law_name: str,
        effective_date: str,
        article: str,
        source_url: str,
        verified_at: str,
    ) -> dict[str, Any]:
        """Bind a verified korean-law-node MCP record onto an external reference entry."""
        rid = str(ref_id or '').strip()
        clean_law = _strip_dots(str(law_name or '').strip())
        clean_eff = str(effective_date or '').strip()
        clean_art = _strip_dots(str(article or '').strip())
        clean_url = str(source_url or '').strip()
        clean_ver = str(verified_at or '').strip()

        if not rid or not clean_law or not clean_eff or not clean_art or not clean_url or not clean_ver:
            raise ValueError('attach_law_verification requires ref_id, law_name, effective_date, article, source_url, and verified_at')
        if not re.match(r'^https?://', clean_url, re.I):
            raise ValueError(f'official law source_url must begin with http:// or https://: {clean_url!r}')
        if _parse_date(clean_eff) is None:
            raise ValueError(f'effective_date must be a valid YYYY-MM-DD date: {clean_eff!r}')
        if _parse_date(clean_ver) is None:
            raise ValueError(f'verified_at must be a valid ISO date/timestamp: {clean_ver!r}')

        verification_payload = {
            'law_name': clean_law,
            'effective_date': clean_eff,
            'article': clean_art,
            'source_url': clean_url,
            'verified_at': clean_ver,
            'provider': 'korean-law-node',
        }
        existing = self._refs.get(rid)
        if existing is None:
            record = self.register(
                rid,
                title=clean_law,
                url=clean_url,
                effective_date=clean_eff,
                version=f'시행 {clean_eff}',
                issuer='법제처 국가법령정보센터',
                category='OFFICIAL_LAW',
                summary=f'{clean_law} {clean_art}',
                verification_status='VERIFIED_OFFICIAL_LAW',
            )
            existing = self._refs[rid]
        else:
            existing['url'] = clean_url
            existing['effective_date'] = clean_eff
            if str(existing.get('version', '')).startswith('['):
                existing['version'] = f'시행 {clean_eff}'
            existing['verification_status'] = 'VERIFIED_OFFICIAL_LAW'

        existing['law_name'] = clean_law
        existing['article'] = clean_art
        existing['source_url'] = clean_url
        existing['verified_at'] = clean_ver
        existing['verification_source'] = 'korean-law-node'
        existing['law_verification'] = verification_payload
        return dict(existing)

    def get(self, ref_id: str) -> dict[str, Any] | None:
        item = self._refs.get(ref_id)
        return dict(item) if item is not None else None

    def list_references(self) -> list[dict[str, Any]]:
        return [dict(self._refs[k]) for k in sorted(self._refs)]

    def to_dict(self) -> dict[str, Any]:
        return {
            'schema': self.SCHEMA,
            'count': len(self._refs),
            'source_layer': 'EXTERNAL_OFFICIAL_STANDARD',
            'references': self.list_references(),
        }


def attach_law_verification(
    registry_or_refs: ExternalReferenceRegistry | dict[str, Any] | list[dict[str, Any]],
    ref_id: str,
    *,
    law_name: str,
    effective_date: str,
    article: str,
    source_url: str,
    verified_at: str,
) -> dict[str, Any]:
    """Attach a live korean-law-node verification record to a Registry, external_references dict, or ref list."""
    if isinstance(registry_or_refs, ExternalReferenceRegistry):
        return registry_or_refs.attach_law_verification(
            ref_id,
            law_name=law_name,
            effective_date=effective_date,
            article=article,
            source_url=source_url,
            verified_at=verified_at,
        )

    rid = str(ref_id or '').strip()
    clean_law = _strip_dots(str(law_name or '').strip())
    clean_eff = str(effective_date or '').strip()
    clean_art = _strip_dots(str(article or '').strip())
    clean_url = str(source_url or '').strip()
    clean_ver = str(verified_at or '').strip()
    if not rid or not clean_law or not clean_eff or not clean_art or not clean_url or not clean_ver:
        raise ValueError('attach_law_verification requires ref_id, law_name, effective_date, article, source_url, and verified_at')
    if not re.match(r'^https?://', clean_url, re.I):
        raise ValueError(f'official law source_url must begin with http:// or https://: {clean_url!r}')
    if _parse_date(clean_eff) is None:
        raise ValueError(f'effective_date must be a valid YYYY-MM-DD date: {clean_eff!r}')
    if _parse_date(clean_ver) is None:
        raise ValueError(f'verified_at must be a valid ISO date/timestamp: {clean_ver!r}')

    if isinstance(registry_or_refs, dict) and isinstance(registry_or_refs.get('references'), list):
        ref_list = registry_or_refs['references']
        container_dict: dict[str, Any] | None = registry_or_refs
    elif isinstance(registry_or_refs, list):
        ref_list = registry_or_refs
        container_dict = None
    else:
        raise TypeError('registry_or_refs must be ExternalReferenceRegistry, dict with references, or list of reference dicts')

    target: dict[str, Any] | None = next((r for r in ref_list if isinstance(r, dict) and str(r.get('ref_id', '')).strip() == rid), None)
    if target is None:
        target = {
            'ref_id': rid,
            'title': clean_law,
            'url': clean_url,
            'effective_date': clean_eff,
            'version': f'시행 {clean_eff}',
            'issuer': '법제처 국가법령정보센터',
            'category': 'OFFICIAL_LAW',
            'summary': f'{clean_law} {clean_art}',
            'source_layer': 'EXTERNAL_OFFICIAL_STANDARD',
            'rfp_origin': False,
        }
        ref_list.append(target)
        if container_dict is not None and 'count' in container_dict:
            container_dict['count'] = len(ref_list)
    else:
        target['url'] = clean_url
        target['effective_date'] = clean_eff
        if str(target.get('version', '')).startswith('['):
            target['version'] = f'시행 {clean_eff}'

    target['verification_status'] = 'VERIFIED_OFFICIAL_LAW'
    target['law_name'] = clean_law
    target['article'] = clean_art
    target['source_url'] = clean_url
    target['verified_at'] = clean_ver
    target['verification_source'] = 'korean-law-node'
    target['law_verification'] = {
        'law_name': clean_law,
        'effective_date': clean_eff,
        'article': clean_art,
        'source_url': clean_url,
        'verified_at': clean_ver,
        'provider': 'korean-law-node',
    }
    return dict(target)


def _default_official_refs_for_domain(domain: str) -> list[dict[str, Any]]:
    """Verified baseline standard metadata strictly separated from RFP source claims."""
    catalog: dict[str, list[dict[str, Any]]] = {
        'CLOUD_MIGRATION': [
            {
                'ref_id': 'EXT-STD-EGOV-CLOUD',
                'title': '행정기관 및 공공기관 클라우드 컴퓨팅 서비스 이용 기준',
                'url': 'https://www.mois.go.kr',
                'effective_date': '[고시일 확인 필요]',
                'version': '[현행 고시 버전 확인 필요]',
                'issuer': '행정안전부',
                'category': 'PUBLIC_CLOUD_GUIDE',
                'verification_status': 'UNVERIFIED_NEEDS_CONFIRMATION',
                'summary': '공공기관 클라우드 전환 등급 및 보안 인증 준수 기준 (세부 조항 및 시행일은 공식 고시 원문 대조 필요)',
            },
        ],
        'DR_BCP': [
            {
                'ref_id': 'EXT-STD-ISO-22301',
                'title': 'ISO 22301 Business Continuity Management Systems',
                'url': 'https://www.iso.org/standard/75106.html',
                'effective_date': '2019-10-31',
                'version': 'ISO 22301:2019',
                'issuer': 'ISO',
                'category': 'BCP_DR_STANDARD',
                'verification_status': 'VERIFIED_OFFICIAL_STANDARD',
                'summary': '업무영향분석(BIA), 목표복구시간(RTO), 목표복구시점(RPO) 및 모의훈련 검증 표준 체계',
            },
        ],
        'ISP_ISMP': [
            {
                'ref_id': 'EXT-STD-EGOV-ISMP',
                'title': '정보화사업 사전협의 및 ISMP 수립 기준 참조',
                'url': 'https://www.nia.or.kr',
                'effective_date': '[지침일 확인 필요]',
                'version': '[현행 지침 버전 확인 필요]',
                'issuer': '한국지능정보사회진흥원(NIA)',
                'category': 'ISP_ISMP_STANDARD',
                'verification_status': 'UNVERIFIED_NEEDS_CONFIRMATION',
                'summary': '현황 진단, 목표모델 정의, 이행과제 및 타당성 분석 구조화 프레임워크 (세부 버전은 공식 지침 원문 확인 필요)',
            },
        ],
        'AI_DATA': [
            {
                'ref_id': 'EXT-STD-NIST-AI-RMF',
                'title': 'NIST AI Risk Management Framework (AI RMF 1.0)',
                'url': 'https://www.nist.gov/itl/ai-risk-management-framework',
                'effective_date': '2023-01-26',
                'version': '1.0',
                'issuer': 'NIST',
                'category': 'AI_GOVERNANCE',
                'verification_status': 'VERIFIED_OFFICIAL_STANDARD',
                'summary': 'AI 데이터 거버넌스, 신뢰성, 환각 통제, 보안 및 평가 기준',
            },
        ],
        'SECURITY_ZERO_TRUST': [
            {
                'ref_id': 'EXT-STD-NIST-800-207',
                'title': 'NIST SP 800-207 Zero Trust Architecture',
                'url': 'https://csrc.nist.gov/publications/detail/sp/800-207/final',
                'effective_date': '2020-08-11',
                'version': 'Final',
                'issuer': 'NIST',
                'category': 'ZERO_TRUST',
                'verification_status': 'VERIFIED_OFFICIAL_STANDARD',
                'summary': '암묵적 신뢰 배제, 정책 결정 지점(PDP) 및 정책 시행 지점(PEP) 기반 마이크로세그멘테이션 아키텍처',
            },
        ],
        'SI_BUILD': [
            {
                'ref_id': 'EXT-STD-EGOV-FRAME',
                'title': '전자정부 표준프레임워크 참조 아키텍처',
                'url': 'https://www.egovframe.go.kr',
                'effective_date': '[배포일 확인 필요]',
                'version': '[현행 배포 버전 확인 필요]',
                'issuer': '행정안전부 및 NIA',
                'category': 'SI_FRAMEWORK',
                'verification_status': 'UNVERIFIED_NEEDS_CONFIRMATION',
                'summary': '공통 컴포넌트, 계층 분리, 표준 인터페이스 및 연계 보안 기반 구축 표준 (적용 버전은 공식 포털 확인 필요)',
            },
        ],
    }
    return catalog.get(domain, catalog['SI_BUILD'])


def _extract_rfp_blob(rfp_analysis: dict[str, Any]) -> str:
    return json.dumps(rfp_analysis, ensure_ascii=False).casefold()


def _detect_technical_domains(rfp_analysis: dict[str, Any]) -> list[str]:
    explicit = _normalize_domain_token(rfp_analysis.get('domain') or rfp_analysis.get('project_type'))
    if explicit in TECHNICAL_DOMAINS:
        primary = [explicit]
    else:
        primary = []

    blob = _extract_rfp_blob(rfp_analysis)
    scoring: list[tuple[int, str]] = []
    keyword_map: dict[str, tuple[str, ...]] = {
        'DR_BCP': ('dr', 'bcp', '재해복구', 'rto', 'rpo', 'bia', 'failover', 'failback', '이중화', '복제', '모의훈련'),
        'CLOUD_MIGRATION': ('클라우드', 'cloud', '컨테이너', 'kubernetes', 'k8s', 'msa', '전환', 'iaas', 'paas', 'csap', 'finops'),
        'ISP_ISMP': ('isp', 'ismp', '정보화전략', '중장기', '마스터플랜', '목표모델', '이행과제'),
        'AI_DATA': ('ai', 'llm', 'rag', '데이터', 'lakehouse', 'mlops', '인공지능', '학습', '벡터', '거버넌스'),
        'SECURITY_ZERO_TRUST': ('제로트러스트', 'zero trust', 'ztna', 'mfa', 'iam', '마이크로세그멘테이션', 'isms', '보안관제', '암호화'),
        'SI_BUILD': ('시스템 구축', '차세대', '응용', '포털', '연계', 'api', '개발', '단위시험', '통합시험'),
    }
    for dom, kws in keyword_map.items():
        hits = sum(1 for kw in kws if kw in blob)
        if hits > 0:
            scoring.append((hits, dom))
    scoring.sort(key=lambda x: (-x[0], TECHNICAL_DOMAINS.index(x[1])))

    detected = list(primary)
    for _, dom in scoring:
        if dom not in detected:
            detected.append(dom)
    if not detected:
        detected = ['SI_BUILD']
    return detected


def _domain_blueprint(domain: str, rfp_analysis: dict[str, Any]) -> dict[str, Any]:
    reqs = rfp_analysis.get('requirements', []) or []
    req_ids = [str(r.get('req_id', r.get('id', f'REQ-{i}'))) for i, r in enumerate(reqs, 1)]

    if domain == 'DR_BCP':
        return {
            'domain': 'DR_BCP',
            'title': '재해복구(DR) 및 업무연속성(BCP) 목표 아키텍처',
            'architecture_layers': [
                {'layer': '업무영향분석 및 목표 정의', 'components': ['핵심 업무 Tier 분류', 'RTO/RPO 목표 기준선 수립', '의존성 매핑']},
                {'layer': '데이터 복제 및 동기화 계층', 'components': ['실시간 동기/비동기 스토리지 복제', 'DB CDC 이중화', '정합성 자동 검증']},
                {'layer': '자동 전환 및 복귀(Failover/Failback)', 'components': ['GSLB/DNS 자동 트래픽 전환', '오케스트레이션 기반 DR 기동', '역복제 기반 무손실 Failback']},
                {'layer': '모의훈련 및 상시 검증', 'components': ['분기별 무중단 전환 훈련 시나리오', 'RTO/RPO 실측 계측', '증적 보고 자동화']},
            ],
            'core_workflows': [
                {'step': 1, 'stage': 'BIA', 'name': '업무영향분석(BIA)', 'activities': ['업무별 장애 파급도 및 허용 중단시간 식별', '선후행 연계 시스템 의존성 도식화'], 'exit_criteria': '업무 등급(Tier 1~3) 확정'},
                {'step': 2, 'stage': 'RTO_RPO_DESIGN', 'name': 'RTO 및 RPO 목표 설계', 'activities': ['RFP 기준 RTO/RPO 충족 복구 등급 매핑', '네트워크 대역폭 및 복제 지연 허용치 산정'], 'exit_criteria': '등급별 목표 복구 지표 승인'},
                {'step': 3, 'stage': 'REPLICATION_AND_FAILOVER', 'name': '데이터 복제 및 Failover 전환', 'activities': ['스토리지 및 DB 복제 채널 이중화', '장애 탐지 후 자동 또는 승인 기반 절체 실행'], 'exit_criteria': 'DR 센터 서비스 정상 기동'},
                {'step': 4, 'stage': 'FAILBACK', 'name': '주센터 원복(Failback) 절차', 'activities': ['DR 운영 중 변경 데이터 역복제', '주센터 정합성 검증 후 단계적 트래픽 복귀'], 'exit_criteria': '주센터 무손실 정상화 완료'},
                {'step': 5, 'stage': 'VALIDATION_DRILL', 'name': '모의훈련 및 검증', 'activities': ['정기 및 불시 모의훈련 수행', 'RTO/RPO 실측 결과서 및 개선조치 대장 기록'], 'exit_criteria': '인수기준 RTO/RPO 달성 증빙 확보'},
            ],
            'mapped_req_ids': req_ids,
        }
    if domain == 'CLOUD_MIGRATION':
        return {
            'domain': 'CLOUD_MIGRATION',
            'title': '클라우드 전환 및 랜딩존 목표 아키텍처',
            'architecture_layers': [
                {'layer': '거버넌스 및 랜딩존', 'components': ['계정 분리 및 IAM 최소권한', '네트워크 허브스포크 VPC/VNet', '보안 정책 코드(Policy as Code)']},
                {'layer': '전환 웨이브 및 6R 전략', 'components': ['Rehost/Replatform/Refactor 업무 분류', '컨테이너 오케스트레이션(Kubernetes)', '무중단 블루그린 Cutover']},
                {'layer': '관측성 및 FinOps 운영', 'components': ['통합 APM/로그/트레이싱', '자동 오토스케일링', '태그 기반 비용 가시화 및 예산 알람']},
            ],
            'core_workflows': [
                {'step': 1, 'stage': 'ASSESS', 'name': '현행 진단 및 전환 유형(6R) 분류', 'activities': ['의존성 분석 및 전환 난이도 평가', '웨이브별 이관 대상 확정']},
                {'step': 2, 'stage': 'LANDING_ZONE', 'name': '표준 랜딩존 및 보안 기반 구축', 'activities': ['네트워크/보안/IAM 표준 IaC 배포', '연계 회선 및 보안 인증 통제 검증']},
                {'step': 3, 'stage': 'WAVE_MIGRATION', 'name': '단계별 웨이브 이관 및 Cutover', 'activities': ['사전 리허설 및 데이터 동기화', 'Cutover 및 롤백 기준선 검증']},
                {'step': 4, 'stage': 'OPTIMIZE', 'name': '운영 안정화 및 FinOps 최적화', 'activities': ['자원 사용률 기반 사이징 조정', '운영 이관 및 장애 대응 매뉴얼 정착']},
            ],
            'mapped_req_ids': req_ids,
        }
    if domain == 'ISP_ISMP':
        return {
            'domain': 'ISP_ISMP',
            'title': '정보화전략계획(ISP/ISMP) 수립 프레임워크',
            'architecture_layers': [
                {'layer': '현황 진단(As-Is)', 'components': ['업무/응용/데이터/인프라 4대 영역 진단', '이해관계자 인터뷰 및 페인포인트 도출']},
                {'layer': '목표 모델 설계(To-Be)', 'components': ['비전 및 전략과제 정렬', '목표 아키텍처(BA/AA/DA/TA/SA) 수립']},
                {'layer': '이행계획 및 투자 타당성', 'components': ['이행과제 우선순위 및 의존성 로드맵', '개략 사업비 및 기대효과 산정(확정 견적 별도 확인)']},
            ],
            'core_workflows': [
                {'step': 1, 'stage': 'ENVIRONMENTAL_ANALYSIS', 'name': '대내외 환경 및 현행 진단', 'activities': ['법제도/정책/기술 동향 분석', '현행 시스템 병목 진단']},
                {'step': 2, 'stage': 'TARGET_MODEL', 'name': '목표 아키텍처 및 과제 도출', 'activities': ['핵심 개선과제 정의', '상호연관성 및 선후관계 검증']},
                {'step': 3, 'stage': 'ROADMAP', 'name': '단계별 이행계획 및 거버넌스 수립', 'activities': ['연도별 투자 및 추진 로드맵 설계', '후속 발주용 RFP/ISMP 요건 정의']},
            ],
            'mapped_req_ids': req_ids,
        }
    if domain == 'AI_DATA':
        return {
            'domain': 'AI_DATA',
            'title': 'AI 및 데이터 플랫폼 목표 아키텍처',
            'architecture_layers': [
                {'layer': '데이터 수집 및 정제 계층', 'components': ['배치/실시간 수집 파이프라인', '메타데이터 카탈로그 및 데이터 품질 검증', '비식별화 및 접근통제']},
                {'layer': 'AI 모델 및 RAG 서빙 계층', 'components': ['도메인 문서 청킹 및 벡터 색인', '근거 인용(Citation) 강제 RAG 파이프라인', '모델 평가 및 MLOps 파이프라인']},
                {'layer': 'AI 안전성 및 거버넌스 계층', 'components': ['프롬프트 인젝션 방어 및 가드레일', '환각 탐지 및 출처 검증', '감사 로그 및 인간 검토 루프']},
            ],
            'core_workflows': [
                {'step': 1, 'stage': 'DATA_GOVERNANCE', 'name': '데이터 품질 및 권한 정합성 확보', 'activities': ['원천 데이터 분류 및 접근 권한 연동', '품질 규칙 검증 및 정제 파이프라인 구축']},
                {'step': 2, 'stage': 'MODEL_RAG_PIPELINE', 'name': 'RAG/모델 학습 및 평가 체계 구축', 'activities': ['도메인 벤치마크 데이터셋 구축', '정확도, 지연시간, 근거 일치율 정량 검증']},
                {'step': 3, 'stage': 'AI_GUARDRAILS', 'name': 'AI 보안 통제 및 운영 모니터링', 'activities': ['민감정보 마스킹 및 출력 필터링', '드리프트 탐지 및 재학습 운영 절차 정착']},
            ],
            'mapped_req_ids': req_ids,
        }
    if domain == 'SECURITY_ZERO_TRUST':
        return {
            'domain': 'SECURITY_ZERO_TRUST',
            'title': '제로 트러스트 보안 목표 아키텍처',
            'architecture_layers': [
                {'layer': '신원 및 단말 신뢰 검증', 'components': ['통합 IAM 및 다중인증(MFA)', '단말 보안 상태 실시간 검증', '최소권한 및 적시권한(JIT) 부여']},
                {'layer': '마이크로세그멘테이션 및 정책 집행', 'components': ['정책 결정 지점(PDP) 및 정책 시행 지점(PEP)', '업무망/관리망 논리적 세그멘테이션', '종단간 TLS/KCMVP 암호화']},
                {'layer': '통합 관제 및 자동 대응', 'components': ['SIEM/SOAR 기반 이상징후 탐지', '전 구간 감사 로그 1년 이상 불변 보관', '취약점 점검 및 침해대응 플레이북']},
            ],
            'core_workflows': [
                {'step': 1, 'stage': 'IDENTITY_HARDENING', 'name': '신원 검증 및 MFA 체계 확립', 'activities': ['사용자/서비스 계정 전수 식별', '적응형 인증 정책 적용']},
                {'step': 2, 'stage': 'SEGMENTATION', 'name': '경계 세분화 및 PDP/PEP 적용', 'activities': ['세션 단위 동적 접근통제 구현', '중요 데이터 암복호화 및 키 관리 분리']},
                {'step': 3, 'stage': 'CONTINUOUS_MONITORING', 'name': '상시 모니터링 및 보안성 검증', 'activities': ['모의해킹 및 취약점 진단', '관제 시나리오 연동 및 감사 증적 자동화']},
            ],
            'mapped_req_ids': req_ids,
        }
    return {
        'domain': 'SI_BUILD',
        'title': '차세대 정보시스템(SI) 구축 목표 아키텍처',
        'architecture_layers': [
            {'layer': '프레젠테이션 및 채널 계층', 'components': ['반응형 웹 포털 및 웹접근성 준수', '통합 인증(SSO) 연동']},
            {'layer': '업무 응용 및 연계 계층', 'components': ['표준 프레임워크 기반 모듈형 서비스', '표준 REST API 및 EAI/ESB 연계 어댑터']},
            {'layer': '데이터 및 인프라 계층', 'components': ['표준 데이터 모델 및 이관 검증 스크립트', '이중화 기반 고가용성 인프라 및 백업 체계']},
        ],
        'core_workflows': [
            {'step': 1, 'stage': 'ANALYSIS_DESIGN', 'name': '요구사항 상세 분석 및 설계', 'activities': ['화면/인터페이스/데이터 모델 상세 설계', '요구사항 추적성 매트릭스 기준선 확정']},
            {'step': 2, 'stage': 'BUILD_INTEGRATE', 'name': '표준 기반 개발 및 연계 구현', 'activities': ['공통 모듈 개발 및 시큐어 코딩 적용', '내외부 인터페이스 연계 및 데이터 이관 리허설']},
            {'step': 3, 'stage': 'TEST_CUTOVER', 'name': '단계별 시험 및 안정화 이행', 'activities': ['단위, 통합, 성능, 보안, 인수시험 수행', '전환 계획서 기반 안정적 Cutover 및 운영 이관']},
        ],
        'mapped_req_ids': req_ids,
    }


def build_technical_proposal(
    rfp_analysis: dict[str, Any],
    *,
    kb_index: dict[str, Any] | None = None,
    external_refs: ExternalReferenceRegistry | list[dict[str, Any]] | None = None,
    reference_date: str | date | datetime | None = None,
) -> dict[str, Any]:
    """Build domain-specific technical proposal architecture strictly separating RFP, KB, and external refs."""
    if not isinstance(rfp_analysis, dict):
        raise TypeError('rfp_analysis must be a dict')

    domains = _detect_technical_domains(rfp_analysis)
    primary_domain = domains[0]

    if isinstance(external_refs, ExternalReferenceRegistry):
        registry = external_refs
    else:
        registry = ExternalReferenceRegistry(external_refs if isinstance(external_refs, list) else None)
        if not registry.list_references():
            for dom in domains[:2]:
                for item in _default_official_refs_for_domain(dom):
                    registry.register(**item)

    domain_designs = [_domain_blueprint(dom, rfp_analysis) for dom in domains[:2]]

    kb_grounded: list[dict[str, Any]] = []
    kb_blocked: list[dict[str, Any]] = []
    if kb_index is not None:
        tech_folders = {'04_기술역량', '07_표준아키텍처', '02_수행실적'}
        for entry in kb_index.get('entries', []):
            if entry.get('folder') not in tech_folders:
                continue
            reuse = validate_kb_reuse(entry, target_domain=primary_domain, reference_date=reference_date)
            if reuse['reusable']:
                kb_grounded.append({
                    'entry_id': entry['entry_id'],
                    'folder': entry['folder'],
                    'title': entry['title'],
                    'domain': entry.get('domain', ''),
                    'evidence_doc': entry.get('evidence_doc', ''),
                    'source_layer': 'VERIFIED_VENDOR_KB',
                })
            else:
                kb_blocked.append({
                    'entry_id': entry['entry_id'],
                    'folder': entry['folder'],
                    'title': entry['title'],
                    'blockers': reuse['blockers'],
                })

    unconfirmed_items: list[dict[str, str]] = []
    if not kb_grounded:
        unconfirmed_items.append({
            'item': '자사 보유 솔루션 상세 사양 및 검증된 구축 레퍼런스',
            'tag': VENDOR_CONFIRM_TAG,
            'reason': '유효한 KB 기술역량 또는 수행실적 증빙이 확인되지 않아 제안사 확인 전 단정 서술 금지',
        })

    reqs = rfp_analysis.get('requirements', []) or []
    requirement_mappings = []
    for idx, req in enumerate(reqs, 1):
        rid = str(req.get('req_id', req.get('id', f'REQ-{idx:03d}')))
        rname = _strip_dots(str(req.get('name', req.get('명칭', req.get('definition', req.get('text', rid))))))
        requirement_mappings.append({
            'req_id': rid,
            'requirement_summary': rname[:120],
            'assigned_domain': primary_domain,
            'target_layer': domain_designs[0]['architecture_layers'][min(idx - 1, len(domain_designs[0]['architecture_layers']) - 1)]['layer'],
            'rfp_source_id': req.get('source_id', 'RFP-SOURCE'),
            'source_layer': 'RFP_SOURCE',
        })

    return {
        'schema': 'apex-technical-proposal-v1',
        'primary_domain': primary_domain,
        'detected_domains': domains,
        'domain_designs': domain_designs,
        'requirement_mappings': requirement_mappings,
        'external_references': registry.to_dict(),
        'kb_grounded_capabilities': kb_grounded,
        'kb_blocked_entries': kb_blocked,
        'unconfirmed_items': unconfirmed_items,
        'anti_fabrication_guard': {
            'zero_fabricated_laws_or_stats': True,
            'rfp_and_external_refs_separated': True,
            'unverified_vendor_claims_tagged': VENDOR_CONFIRM_TAG,
        },
    }


# ---------------------------------------------------------------------------
# Engine 8: Methodology & Governance Plan Engine
# ---------------------------------------------------------------------------

def _normalize_methodology_type(project_type: str) -> str:
    t = str(project_type).strip().upper().replace('-', '_').replace(' ', '_')
    aliases = {
        'ISP': 'ISP',
        'ISMP': 'ISP',
        'ISP_ISMP': 'ISP',
        'SI': 'SI_BUILD',
        'SI_BUILD': 'SI_BUILD',
        'DR': 'DR_BCP',
        'BCP': 'DR_BCP',
        'DR_BCP': 'DR_BCP',
        'PMO': 'PMO',
        'CLOUD': 'CLOUD_MIGRATION',
        'CLOUD_MIGRATION': 'CLOUD_MIGRATION',
        'AI': 'AI_DATA',
        'DATA': 'AI_DATA',
        'AI_DATA': 'AI_DATA',
    }
    if t not in aliases:
        raise ValueError(f'unsupported methodology project_type: {project_type!r}. Expected one of {METHODOLOGY_TYPES}')
    return aliases[t]


def _phase_templates(mtype: str) -> list[dict[str, Any]]:
    templates: dict[str, list[dict[str, Any]]] = {
        'ISP': [
            ('착수 및 현황 진단', 25, ['사업 착수 및 수행계획 수립', '업무 및 정보시스템 현황(As-Is) 조사', '이해관계자 인터뷰 및 시사점 도출'], ['착수보고서', '현황분석보고서']),
            ('목표 모델 수립', 35, ['정보화 비전 및 전략방향 정의', '목표 아키텍처(To-Be) 설계', '핵심 개선과제 정의'], ['목표아키텍처정의서', '개선과제정의서']),
            ('이행계획 및 타당성 분석', 25, ['과제 우선순위 및 로드맵 수립', '소요 예산 및 기대효과 분석', '거버넌스 및 변화관리 계획 수립'], ['이행계획서', '타당성분석서']),
            ('최종 확정 및 인계', 15, ['중간 및 최종 보고회 수행', '후속 발주용 RFP/요건서 초안 작성', '산출물 인계'], ['최종보고서', '산출물인계서']),
        ],
        'SI_BUILD': [
            ('착수 및 요구분석', 20, ['착수계획 및 개발표준 확정', '요구사항 상세화 및 추적표 수립', '화면 및 데이터 현행화 분석'], ['착수보고서', '요구사항정의서', '요구사항추적표']),
            ('상세 설계', 25, ['응용/인터페이스/DB 상세 설계', '보안 및 성능 아키텍처 설계', '설계 감리 및 발주처 승인'], ['시스템설계서', '데이터베이스설계서', '인터페이스명세서']),
            ('구현 및 단위시험', 30, ['표준 프레임워크 기반 모듈 개발', '시큐어 코딩 및 코드 인스펙션', '단위시험 및 결함 조치'], ['프로그램소스', '단위시험결과서', '보안점검결과서']),
            ('통합 및 인수시험', 15, ['통합/연계/성능 부하 시험', '데이터 이관 리허설 및 검증', '사용자 인수시험(UAT) 지원'], ['통합시험결과서', '성능시험결과서', '인수시험결과서']),
            ('이행 및 안정화', 10, ['운영 Cutover 및 교육 수행', '운영 매뉴얼 인계 및 안정화 지원', '최종 검수 및 하자보수 전환'], ['이행계획서', '운영매뉴얼', '완료보고서']),
        ],
        'DR_BCP': [
            ('착수 및 BIA 분석', 20, ['업무영향분석(BIA) 수행', '핵심 업무 등급 및 RTO/RPO 기준 확정', '단일장애점(SPOF) 식별'], ['착수보고서', 'BIA분석보고서', 'RTO_RPO정의서']),
            ('DR 아키텍처 설계', 25, ['데이터 복제 및 동기화 방식 설계', '자동 절체(Failover) 및 원복(Failback) 시나리오 설계', 'DR 네트워크/보안 통제 설계'], ['DR아키텍처설계서', '절체원복절차서']),
            ('복구체계 구축 및 연동', 30, ['복제 채널 및 DR 인프라 구성', '오케스트레이션 스크립트 및 모니터링 연동', '정합성 자동 점검 구현'], ['DR구축완료서', '정합성검증결과서']),
            ('모의훈련 및 검증', 15, ['단계별 모의훈련 리허설', '실전 장애 전환 및 원복 모의훈련 수행', 'RTO/RPO 실측 및 개선 보완'], ['모의훈련계획서', '모의훈련결과보고서']),
            ('인계 및 상시훈련 전환', 10, ['운영자 비상대응 교육 및 훈련', 'BCP 매뉴얼 인계 및 정기 훈련 체계 수립'], ['BCP매뉴얼', '완료보고서']),
        ],
        'PMO': [
            ('PMO 착수 및 기준선 설정', 15, ['PMO 거버넌스 체계 및 절차서 수립', '주사업자 계획서 적정성 검토', '이슈/위험/품질 관리 기준선 확정'], ['PMO수행계획서', '거버넌스절차서']),
            ('공정 및 범위 통제', 30, ['WBS 기반 주간/월간 공정 진척 점검', '요구사항 변경통제 및 범위 크리프 관리', '연계 기관 간 일정 조율'], ['진척점검보고서', '변경통제대장']),
            ('품질 및 보안 감시', 30, ['단계별 산출물 품질 게이트 점검', '시큐어 코딩 및 취약점 조치 추적', '시험 공정 입회 및 결함 수렴 확인'], ['품질점검보고서', '보안점검추적표']),
            ('이행 검증 및 사업 종료', 25, ['전환 리허설 및 Cutover 준비도 평가', '최종 인수시험 판정 지원', '종료 보고 및 교훈 정리'], ['이행준비도평가서', 'PMO최종보고서']),
        ],
        'CLOUD_MIGRATION': [
            ('진단 및 전환 전략 수립', 20, ['현행 워크로드 의존성 분석', '6R 기반 전환 전략 및 웨이브 계획 수립', '클라우드 보안 준수 요건 점검'], ['착수보고서', '전환전략및웨이브계획서']),
            ('랜딩존 및 기반 구축', 25, ['표준 랜딩존 IaC 및 네트워크 구성', 'IAM, KMS, 보안관제 및 FinOps 태그 체계 적용', 'CI/CD 파이프라인 구축'], ['랜딩존설계서', '보안구성확인서']),
            ('파일럿 및 웨이브 이관', 35, ['파일럿 시스템 전환 및 성능 검증', '단계별 웨이브 데이터 동기화 및 Cutover', '이관 후 정합성 및 연계 테스트'], ['이관결과서', 'Cutover점검표']),
            ('최적화 및 운영 인계', 20, ['오토스케일링 및 비용 최적화 튜닝', '클라우드 운영자 교육 및 장애대응 훈련', '최종 인계 및 안정화'], ['운영매뉴얼', '완료보고서']),
        ],
        'AI_DATA': [
            ('착수 및 데이터 진단', 20, ['원천 데이터 품질 및 권한 체계 진단', 'AI 유스케이스별 평가 지표 정의', '개인정보 비식별화 기준 수립'], ['착수보고서', '데이터진단서', '평가지표정의서']),
            ('데이터 파이프라인 구축', 25, ['수집/정제/적재 파이프라인 구현', '메타데이터 및 데이터 카탈로그 구축', '벡터 색인 및 품질 자동 점검'], ['데이터아키텍처설계서', '데이터품질결과서']),
            ('AI 모델 및 가드레일 구현', 35, ['모델 파인튜닝 또는 RAG 파이프라인 구현', '근거 인용 강제 및 환각 탐지 필터 적용', '프롬프트 보안 및 적대적 테스트'], ['AI모델평가결과서', 'AI안전성점검서']),
            ('검증, 교육 및 운영 전환', 20, ['현업 사용자 평가 및 수용성 검증', 'MLOps 모니터링 및 드리프트 대응 체계 인계', '운영자 교육 및 완료 보고'], ['운영매뉴얼', '완료보고서']),
        ],
    }
    return [
        {
            'phase_id': f'PH-{i:02d}',
            'name': name,
            'duration_pct': pct,
            'tasks': tasks,
            'deliverables': delivs,
        }
        for i, (name, pct, tasks, delivs) in enumerate(templates[mtype], 1)
    ]


def build_methodology_plan(
    project_type: str,
    rfp_analysis: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Generate structured phase, task, WBS, R&R, quality, security, risk, test, training, handover plan."""
    mtype = _normalize_methodology_type(project_type)
    rfp = rfp_analysis if isinstance(rfp_analysis, dict) else {}
    reqs = rfp.get('requirements', []) or []
    req_ids = [str(r.get('req_id', r.get('id', f'REQ-{i}'))) for i, r in enumerate(reqs, 1)]
    overview = rfp.get('project_overview', {}) if isinstance(rfp.get('project_overview'), dict) else {}
    duration_months = overview.get('duration_months') or overview.get('기간') or None

    raw_phases = _phase_templates(mtype)
    phases: list[dict[str, Any]] = []
    wbs: list[dict[str, Any]] = []
    deliverables_schedule: list[dict[str, Any]] = []

    roles_cycle = ['PM', '아키텍트', '응용/기술PL', '품질/보안담당', '인프라/전환담당']
    for p_idx, p in enumerate(raw_phases, 1):
        phase_tasks: list[dict[str, Any]] = []
        t_count = len(p['tasks'])
        base_share = Decimal(str(p['duration_pct'])) / Decimal(t_count)
        running_share = Decimal('0')

        for t_idx, t_name in enumerate(p['tasks'], 1):
            tid = f'{p["phase_id"]}-T{t_idx:02d}'
            wbs_code = f'{p_idx}.{t_idx}'
            owner = roles_cycle[(p_idx + t_idx - 2) % len(roles_cycle)]
            if t_idx == t_count:
                share = (Decimal(str(p['duration_pct'])) - running_share).quantize(Decimal('0.01'))
            else:
                share = base_share.quantize(Decimal('0.01'))
                running_share += share

            mapped = req_ids[(p_idx + t_idx - 2) % len(req_ids):(p_idx + t_idx - 2) % len(req_ids) + 1] if req_ids else []
            phase_tasks.append({
                'task_id': tid,
                'wbs_code': wbs_code,
                'name': _strip_dots(t_name),
                'owner_role': owner,
                'support_roles': ['발주처 담당자', 'PM'],
                'effort_share_pct': float(share),
                'mapped_req_ids': mapped,
            })
            wbs.append({
                'wbs_code': wbs_code,
                'phase_id': p['phase_id'],
                'phase_name': p['name'],
                'task_id': tid,
                'task_name': _strip_dots(t_name),
                'effort_share_pct': float(share),
                'assigned_role': owner,
                'mapped_req_ids': mapped,
            })

        for d_name in p['deliverables']:
            deliverables_schedule.append({
                'phase_id': p['phase_id'],
                'phase_name': p['name'],
                'deliverable': _strip_dots(d_name),
                'owner_role': 'PM' if '보고서' in d_name else '아키텍트',
                'approval_gate': f'{p["phase_id"]} 종료 승인 게이트',
            })

        phases.append({
            'phase_id': p['phase_id'],
            'name': _strip_dots(p['name']),
            'objective': f'{p["name"]} 단계 핵심 과업 완수 및 품질 게이트 통과',
            'duration_pct': p['duration_pct'],
            'tasks': phase_tasks,
            'deliverables': [_strip_dots(d) for d in p['deliverables']],
            'exit_criteria': f'{p["name"]} 단계 필수 산출물 발주처 검토 승인 및 결함 0건 확인',
        })

    r_and_r = [
        {'role': '발주처', 'responsibility': '사업 총괄 의사결정, 요구사항 승인, 산출물 검수 및 인수 판정', 'raci': 'A'},
        {'role': 'PM', 'responsibility': '일정, 예산, 위험, 변경통제 및 대외 보고 총괄 (투입 인력 실명은 제안사 확인 필요)', 'raci': 'R'},
        {'role': '아키텍트', 'responsibility': '목표 아키텍처, 기술 표준, 연계 및 성능/보안 설계 총괄', 'raci': 'R'},
        {'role': '응용/기술PL', 'responsibility': '세부 기능 구현, 전환 작업, 단위 및 통합 시험 주도', 'raci': 'R'},
        {'role': '품질/보안담당', 'responsibility': '품질 게이트 점검, 시큐어 코딩, 취약점 점검 및 감리 대응', 'raci': 'C'},
        {'role': 'PMO/감리', 'responsibility': '독립적 공정 및 품질 진단, 인수 기준 준수 여부 확인', 'raci': 'I'},
    ]

    return {
        'schema': 'apex-methodology-plan-v1',
        'project_type': mtype,
        'duration_months': duration_months,
        'phase_count': len(phases),
        'phases': phases,
        'wbs': wbs,
        'wbs_total_share_pct': round(sum(item['effort_share_pct'] for item in wbs), 2),
        'r_and_r': r_and_r,
        'deliverables_schedule': deliverables_schedule,
        'quality_plan': {
            'standards': ['단계별 출구 게이트(Stage-Gate) 점검', '동료 검토(Peer Review) 및 산출물 체크리스트'],
            'defect_policy': '치명/중대 결함 0건 해소 전 다음 단계 이행 차단',
            'traceability': '요구사항 추적성 매트릭스(RTM) 전 단계 현행화',
        },
        'security_plan': {
            'controls': ['시큐어 코딩 정적 분석', '취약점 점검 및 조치 이행', '접근통제 및 암호화 적용', '투입인력 보안서약 및 교육'],
            'audit_artifacts': ['보안점검결과서', '취약점조치확인서'],
        },
        'risk_plan': [
            {'risk_id': 'RSK-01', 'category': '범위/요구사항', 'description': '세부 요건 변경 또는 연계 기관 협의 지연', 'mitigation': '초기 기준선 확정 및 변경통제위원회(CCB) 운영', 'owner': 'PM'},
            {'risk_id': 'RSK-02', 'category': '기술/성능', 'description': '목표 성능 또는 목표 복구시간(RTO/RPO) 미달 위험', 'mitigation': '사전 PoC/리허설 및 부하/모의훈련 조기 검증', 'owner': '아키텍트'},
            {'risk_id': 'RSK-03', 'category': '보안/증빙', 'description': '투입 인력 및 협력사 필수 증빙 누락 위험', 'mitigation': f'입찰 전 {VENDOR_CONFIRM_TAG} 목록 조기 확보', 'owner': 'PM'},
        ],
        'test_plan': {
            'levels': ['단위시험', '통합시험', '시스템/연계시험', '성능 및 보안시험', '사용자 인수시험(UAT) 또는 모의훈련'],
            'exit_rule': '모든 필수 요구사항 검증 케이스 100% 수행 및 수용 기준 충족',
        },
        'training_plan': {
            'tracks': [
                {'target': '운영자 및 관리자', 'topics': '시스템 운영, 장애 복구, 보안 관제 및 백업 절차', 'timing': '이행 전'},
                {'target': '현업 사용자', 'topics': '신규 업무 프로세스 및 주요 기능 사용법', 'timing': '인수시험 병행'},
            ],
            'deliverables': ['사용자매뉴얼', '운영자매뉴얼', '교육결과보고서'],
        },
        'handover_plan': {
            'activities': ['산출물 및 소스코드 형상 인계', '기술이전 워크숍 수행', '초기 안정화 상주/원격 지원 및 하자보수 전환'],
            'warranty_note': f'구체적 하자보수 기간 및 무상지원 조건은 RFP 계약조건 기준 ({VENDOR_CONFIRM_TAG} 사항 분리)',
        },
    }


# ---------------------------------------------------------------------------
# Engine 9: Evidence Verification Engine
# ---------------------------------------------------------------------------

_CATEGORY_MATCH_KEYWORDS: dict[str, tuple[str, ...]] = {
    'performance_record': ('실적', '구축', '레퍼런스', '수행', '납품', '계약'),
    'staffing_career': ('인력', '경력', '아키텍트', 'pm', 'pl', '기술사', '특급', '고급', '중급', '엔지니어'),
    'certifications_patents': ('인증', '특허', 'iso', 'isms', 'gs', 'csap', 'sw사업자'),
    'solution_specs': ('솔루션', '제품', '규격', '사양', '라이선스', '플랫폼', '카탈로그', '엔진', '어플라이언스'),
    'confirmed_quote': ('견적', '단가', '노임', '산출', '가격', '비용', 'rate', 'cost'),
    'partner_consortium': ('협력사', '공동수급', '컨소시엄', '파트너', '제조사', '공급확약', '기술지원확약'),
    'legal_commitments': ('확약', '서약', '청렴', '보안서약', '개인정보처리위탁', '이행보증', '보증서'),
}


def _entry_matches_evidence_category(entry: dict[str, Any], spec: dict[str, str]) -> bool:
    """Prevent shared KB folders (e.g., 10_인증및증빙) from conflating unrelated evidence categories."""
    cat_key = spec['key']
    cat_name = spec['category']
    meta = entry.get('metadata') if isinstance(entry.get('metadata'), dict) else {}
    explicit_cat = str(entry.get('category') or meta.get('evidence_category') or '').strip()
    if explicit_cat:
        if explicit_cat in (cat_key, cat_name):
            return True
        # Explicit category tagged for a different category does not match
        if explicit_cat in {c['key'] for c in EVIDENCE_CATEGORIES} or explicit_cat in {c['category'] for c in EVIDENCE_CATEGORIES}:
            return False

    entry_blob = ' '.join([
        str(entry.get('title', '')),
        str(entry.get('evidence_doc', '')),
        str(entry.get('role', '')),
        ' '.join(str(t) for t in entry.get('tags', []) if t),
        str(entry.get('text', '')),
    ]).casefold()
    kws = _CATEGORY_MATCH_KEYWORDS.get(cat_key, ())
    return any(kw.casefold() in entry_blob for kw in kws)


def verify_vendor_evidence(
    rfp_analysis: dict[str, Any],
    kb_index: dict[str, Any] | None = None,
    *,
    reference_date: str | date | datetime | None = None,
) -> dict[str, Any]:
    """Verify KB vendor evidence against RFP requirements; tag all missing/stale items [제안사 확인 필요]."""
    if not isinstance(rfp_analysis, dict):
        raise TypeError('rfp_analysis must be a dict')

    target_domain = _detect_technical_domains(rfp_analysis)[0]
    reqs = rfp_analysis.get('requirements', []) or []
    blob = _extract_rfp_blob(rfp_analysis)

    vendor_required_evidence_list: list[dict[str, Any]] = []
    verified_evidence_list: list[dict[str, Any]] = []

    for idx, spec in enumerate(EVIDENCE_CATEGORIES, 1):
        kws = [k.strip() for k in spec['keywords'].split(',') if k.strip()]
        mapped_reqs: list[str] = []
        for r_i, req in enumerate(reqs, 1):
            r_blob = json.dumps(req, ensure_ascii=False).casefold()
            if any(kw.casefold() in r_blob for kw in kws):
                mapped_reqs.append(str(req.get('req_id', req.get('id', f'REQ-{r_i:03d}'))))

        rfp_triggered = bool(mapped_reqs) or any(kw.casefold() in blob for kw in kws)
        folder = spec['folder']
        category = spec['category']

        matched_valid: list[dict[str, Any]] = []
        matched_rejected: list[dict[str, Any]] = []
        matched_unverified: list[dict[str, Any]] = []
        if kb_index is not None:
            for entry in kb_index.get('entries', []):
                if entry.get('folder') != folder:
                    continue
                if not _entry_matches_evidence_category(entry, spec):
                    continue
                reuse = validate_kb_reuse(
                    entry,
                    target_domain=target_domain,
                    reference_date=reference_date,
                )
                ev_doc = str(entry.get('evidence_doc', '') or '').strip()
                is_verified = entry.get('verified') is True
                if reuse['reusable'] and is_verified and ev_doc:
                    matched_valid.append({'entry_id': entry['entry_id'], 'title': entry['title'], 'evidence_doc': ev_doc})
                elif not reuse['reusable']:
                    matched_rejected.append({
                        'entry_id': entry['entry_id'],
                        'title': entry['title'],
                        'blockers': reuse['blockers'],
                    })
                else:
                    matched_unverified.append({
                        'entry_id': entry['entry_id'],
                        'title': entry['title'],
                        'reason': 'verified=True 또는 evidence_doc 증빙 파일명 누락',
                    })

        evid_id = f'EVID-{idx:03d}'
        if matched_valid:
            verified_evidence_list.append({
                'evidence_id': evid_id,
                'category': category,
                'kb_folder': folder,
                'status': 'VERIFIED',
                'required_proof_document': spec['proof_document'],
                'matched_kb_entries': matched_valid,
                'mapped_req_ids': mapped_reqs,
                'rfp_triggered': rfp_triggered,
            })
        else:
            if matched_rejected:
                status = 'EXPIRED_OR_INVALID_IN_KB'
                reason = f'{category} 항목의 KB 자료가 유효기간 만료, 가용성 불가, 미검증 또는 도메인 불일치로 차단됨'
            elif matched_unverified:
                status = 'UNVERIFIED_KB_ENTRY'
                reason = f'{category} 항목의 KB 자료에 verified=true 또는 evidence_doc 증빙 문서가 없어 검증 불가'
            elif kb_index is None:
                status = 'NO_KB_PROVIDED'
                reason = f'제안사 지식베이스(KB) 미연결로 {category} 증빙 확인 불가'
            else:
                status = 'MISSING_IN_KB'
                reason = f'KB {folder} 폴더에 검증된 {category} 증빙 자료가 없음'

            vendor_required_evidence_list.append({
                'evidence_id': evid_id,
                'category': category,
                'tag': VENDOR_CONFIRM_TAG,
                'status': status,
                'kb_folder': folder,
                'required_proof_document': spec['proof_document'],
                'mapped_req_ids': mapped_reqs,
                'rfp_triggered': rfp_triggered,
                'rejected_kb_entries': matched_rejected or matched_unverified,
                'reason': reason,
            })

    return {
        'schema': 'apex-vendor-evidence-verification-v1',
        'target_domain': target_domain,
        'verified_evidence_list': verified_evidence_list,
        'vendor_required_evidence_list': vendor_required_evidence_list,
        'summary': {
            'total_categories': len(EVIDENCE_CATEGORIES),
            'verified_count': len(verified_evidence_list),
            'missing_or_unverified_count': len(vendor_required_evidence_list),
            'confirmation_tag': VENDOR_CONFIRM_TAG,
            'readiness_status': 'EVIDENCE_COMPLETE' if not vendor_required_evidence_list else 'VENDOR_CONFIRMATION_REQUIRED',
        },
    }


# ---------------------------------------------------------------------------
# Engine 10: Cost and Resource Alignment Engine
# ---------------------------------------------------------------------------

def _extract_budget_krw(rfp_analysis: dict[str, Any]) -> Decimal | None:
    ov = rfp_analysis.get('project_overview', {}) if isinstance(rfp_analysis.get('project_overview'), dict) else {}
    for key in ('budget_krw', 'budget', '예산', '사업예산'):
        val = ov.get(key)
        if val is None or val == '':
            continue
        if isinstance(val, (int, float, Decimal)):
            return to_decimal(val)
        text = str(val).replace(',', '').strip()
        m_eok = re.search(r'(\d+(?:\.\d+)?)\s*억', text)
        if m_eok:
            return (Decimal(m_eok.group(1)) * Decimal('100000000')).quantize(Decimal('1'))
        m_man = re.search(r'(\d+(?:\.\d+)?)\s*만', text)
        if m_man:
            return (Decimal(m_man.group(1)) * Decimal('10000')).quantize(Decimal('1'))
        m_num = re.search(r'(\d+(?:\.\d+)?)', text)
        if m_num:
            try:
                return Decimal(m_num.group(1))
            except InvalidOperation:
                return None
    return None


def _extract_duration_months(rfp_analysis: dict[str, Any], methodology_plan: dict[str, Any]) -> Decimal:
    ov = rfp_analysis.get('project_overview', {}) if isinstance(rfp_analysis.get('project_overview'), dict) else {}
    for src in (ov.get('duration_months'), ov.get('기간'), methodology_plan.get('duration_months')):
        if src is None or src == '':
            continue
        if isinstance(src, (int, float, Decimal)):
            d = to_decimal(src)
            if d > 0:
                return d
        m = re.search(r'(\d+(?:\.\d+)?)\s*(개월|월|months?)', str(src), re.I)
        if m:
            d = Decimal(m.group(1))
            if d > 0:
                return d
        m_day = re.search(r'(\d+)\s*일', str(src))
        if m_day:
            return max(Decimal('1'), (Decimal(m_day.group(1)) / Decimal('30')).quantize(Decimal('0.1')))
    return Decimal('6')


def _lookup_verified_role_rates(
    kb_index: dict[str, Any] | None,
    *,
    target_domain: str,
    reference_date: str | date | datetime | None,
) -> dict[str, Decimal]:
    """Return only fresh, verified unit rates from 09_가격및산정기준; never fabricate rates."""
    rates: dict[str, Decimal] = {}
    if kb_index is None:
        return rates
    for entry in kb_index.get('entries', []):
        if entry.get('folder') != '09_가격및산정기준':
            continue
        reuse = validate_kb_reuse(
            entry,
            target_domain=target_domain,
            reference_date=reference_date,
        )
        if not reuse['reusable']:
            continue
        meta = entry.get('metadata') if isinstance(entry.get('metadata'), dict) else {}
        if isinstance(meta.get('role_rates'), dict):
            for role, rate in meta['role_rates'].items():
                try:
                    rates[str(role).strip()] = to_decimal(rate)
                except Exception:
                    continue
        role_name = str(entry.get('role') or meta.get('role') or '').strip()
        rate_val = entry.get('unit_price')
        if role_name and rate_val is not None:
            try:
                rates[role_name] = to_decimal(rate_val)
            except Exception:
                pass
    return rates


def build_cost_resource_plan(
    rfp_analysis: dict[str, Any],
    methodology_plan: dict[str, Any],
    kb_index: dict[str, Any] | None = None,
    *,
    reference_date: str | date | datetime | None = None,
) -> dict[str, Any]:
    """Validate WBS/MM staffing distribution and budget alignment without fabricating unit prices."""
    if not isinstance(rfp_analysis, dict) or not isinstance(methodology_plan, dict):
        raise TypeError('rfp_analysis and methodology_plan must be dicts')

    target_domain = _detect_technical_domains(rfp_analysis)[0]
    budget_krw = _extract_budget_krw(rfp_analysis)
    duration_months = _extract_duration_months(rfp_analysis, methodology_plan)
    wbs_items = methodology_plan.get('wbs', []) or []
    verified_rates = _lookup_verified_role_rates(kb_index, target_domain=target_domain, reference_date=reference_date)

    # Validate WBS effort shares sum to ~100%
    wbs_share_sum = sum((Decimal(str(it.get('effort_share_pct', 0))) for it in wbs_items), Decimal('0'))
    wbs_alignment_valid = bool(wbs_items) and abs(wbs_share_sum - Decimal('100')) <= Decimal('0.5')

    # Aggregate MM allocation proportionally per role based on WBS shares and duration_months
    role_shares: dict[str, Decimal] = {}
    role_phases: dict[str, set[str]] = {}
    for item in wbs_items:
        role = str(item.get('assigned_role', '담당인력')).strip()
        share = Decimal(str(item.get('effort_share_pct', 0)))
        role_shares[role] = role_shares.get(role, Decimal('0')) + share
        role_phases.setdefault(role, set()).add(str(item.get('phase_id', '')))

    resource_lines: list[dict[str, Any]] = []
    total_mm = Decimal('0')
    confirmed_cost_total = Decimal('0')
    missing_rate_roles: list[str] = []

    for role, share in sorted(role_shares.items()):
        # Indicative man-months scaled conservatively to project duration (1 FTE baseline per active role share)
        mm = ((share / Decimal('100')) * duration_months * Decimal('2')).quantize(Decimal('0.1'))
        total_mm += mm
        unit_rate = verified_rates.get(role)
        if unit_rate is not None and unit_rate > 0:
            subtotal = (mm * unit_rate).quantize(Decimal('1'))
            confirmed_cost_total += subtotal
            resource_lines.append({
                'role': role,
                'phases': sorted(p for p in role_phases.get(role, set()) if p),
                'wbs_share_pct': float(share.quantize(Decimal('0.01'))),
                'allocated_mm': float(mm),
                'unit_rate_krw': int(unit_rate),
                'unit_rate_display': f'{int(unit_rate):,}원',
                'subtotal_krw': int(subtotal),
                'subtotal_display': f'{int(subtotal):,}원',
                'confirmed': True,
            })
        else:
            missing_rate_roles.append(role)
            resource_lines.append({
                'role': role,
                'phases': sorted(p for p in role_phases.get(role, set()) if p),
                'wbs_share_pct': float(share.quantize(Decimal('0.01'))),
                'allocated_mm': float(mm),
                'unit_rate_krw': None,
                'unit_rate_display': VENDOR_CONFIRM_TAG,
                'subtotal_krw': None,
                'subtotal_display': VENDOR_CONFIRM_TAG,
                'confirmed': False,
            })

    all_rates_confirmed = len(resource_lines) > 0 and len(missing_rate_roles) == 0
    if not all_rates_confirmed:
        total_cost_krw = None
        total_cost_display = VENDOR_CONFIRM_TAG
        budget_cap_status = 'PENDING_UNIT_RATES'
        within_budget = None
    elif budget_krw is None:
        total_cost_krw = int(confirmed_cost_total)
        total_cost_display = f'{int(confirmed_cost_total):,}원'
        budget_cap_status = 'BUDGET_UNSPECIFIED_IN_RFP'
        within_budget = None
    elif confirmed_cost_total <= budget_krw:
        total_cost_krw = int(confirmed_cost_total)
        total_cost_display = f'{int(confirmed_cost_total):,}원'
        budget_cap_status = 'WITHIN_BUDGET'
        within_budget = True
    else:
        total_cost_krw = int(confirmed_cost_total)
        total_cost_display = f'{int(confirmed_cost_total):,}원'
        budget_cap_status = 'EXCEEDS_BUDGET'
        within_budget = False

    return {
        'schema': 'apex-cost-resource-plan-v1',
        'target_domain': target_domain,
        'duration_months': float(duration_months),
        'budget_cap_krw': int(budget_krw) if budget_krw is not None else None,
        'budget_cap_display': f'{int(budget_krw):,}원' if budget_krw is not None else 'RFP 미명시',
        'wbs_share_sum_pct': float(wbs_share_sum.quantize(Decimal('0.01'))),
        'wbs_alignment_valid': wbs_alignment_valid,
        'total_allocated_mm': float(total_mm.quantize(Decimal('0.1'))),
        'resource_lines': resource_lines,
        'missing_rate_roles': missing_rate_roles,
        'all_rates_confirmed': all_rates_confirmed,
        'total_cost_krw': total_cost_krw,
        'total_cost_display': total_cost_display,
        'budget_cap_status': budget_cap_status,
        'within_budget': within_budget,
        'zero_fabrication_notice': f'미확인 인건비 단가 및 총액은 임의 추정하지 않고 {VENDOR_CONFIRM_TAG}으로 표기함',
    }
