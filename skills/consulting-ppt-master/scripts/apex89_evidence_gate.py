"""APEX V7.1.0 P0-04 / P0-07 Fail-Closed Evidence Gate & ZIP/Security Engine."""
from __future__ import annotations

import datetime as _dt
import hashlib
import json
import os
import posixpath
import re
import zipfile
from pathlib import Path
from typing import Any

from defusedxml import ElementTree as DefusedET

VALID_STATES = ('PASS', 'FAIL', 'UNVERIFIED', 'NA', 'BLOCKED')
EXECUTABLE_SUFFIXES = ('.exe', '.dll', '.bat', '.cmd', '.ps1', '.vbs', '.js', '.hta', '.scr', '.msi', '.jar')
MACRO_MEMBERS = ('vbaproject.bin', 'vbadata.xml')


def sha256_file(path: str | Path) -> str:
    p = Path(path)
    h = hashlib.sha256()
    with p.open('rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def is_reparse_or_symlink(path: Path) -> bool:
    """Inspect path components before resolving to block symlink/junction escapes."""
    cur = path
    for part in [cur, *cur.parents]:
        try:
            if part.is_symlink():
                return True
            if hasattr(os, 'lstat') and part.exists():
                st = os.lstat(part)
                if getattr(st, 'st_file_attributes', 0) & 0x400:  # FILE_ATTRIBUTE_REPARSE_POINT
                    return True
        except OSError:
            continue
    return False


def safe_inspect_zip(
    archive_path: str | Path,
    *,
    max_files: int = 25000,
    max_uncompressed_bytes: int = 512 * 1024 * 1024,
    max_ratio: float = 100.0,
) -> dict[str, Any]:
    """Fail-closed ZIP / OOXML / HWPX archive safety & integrity inspector."""
    raw_p = Path(archive_path)
    findings: list[dict[str, Any]] = []
    if is_reparse_or_symlink(raw_p):
        return {
            'safe': False,
            'path': str(raw_p),
            'findings': [{'code': 'SYMLINK_OR_REPARSE', 'severity': 'CRITICAL', 'detail': str(raw_p)}],
            'members': [],
        }
    if not raw_p.is_file():
        return {
            'safe': False,
            'path': str(raw_p),
            'findings': [{'code': 'MISSING_ARCHIVE', 'severity': 'CRITICAL', 'detail': str(raw_p)}],
            'members': [],
        }

    members: list[str] = []
    seen_lower: dict[str, str] = {}
    total_uncompressed = 0

    try:
        with zipfile.ZipFile(raw_p, 'r') as zf:
            bad = zf.testzip()
            if bad is not None:
                findings.append({'code': 'CORRUPT_ZIP_CRC', 'severity': 'CRITICAL', 'detail': bad})
            infos = zf.infolist()
            if len(infos) > max_files:
                findings.append({'code': 'ZIP_TOO_MANY_FILES', 'severity': 'CRITICAL', 'detail': f'{len(infos)} > {max_files}'})
            for zi in infos:
                name = zi.filename
                members.append(name)
                # Zip-slip / absolute / backslash normalization check
                norm_name = posixpath.normpath(name.replace('\\', '/'))
                if name.startswith(('/', '\\')) or ':' in name.split('/')[0] or norm_name.startswith('..') or '/../' in f'/{name}/':
                    findings.append({'code': 'ZIP_SLIP_PATH', 'severity': 'CRITICAL', 'detail': name})
                low = name.lower()
                if low in seen_lower and seen_lower[low] != name:
                    findings.append({'code': 'ZIP_CASE_COLLISION', 'severity': 'HIGH', 'detail': f'{seen_lower[low]} vs {name}'})
                seen_lower[low] = name

                # Symlink inside ZIP (unix mode 0120000)
                unix_mode = (zi.external_attr >> 16) & 0o170000
                if unix_mode == 0o120000:
                    findings.append({'code': 'ZIP_SYMLINK_MEMBER', 'severity': 'CRITICAL', 'detail': name})

                # Encryption flag
                if zi.flag_bits & 0x1:
                    findings.append({'code': 'ZIP_ENCRYPTED_MEMBER', 'severity': 'CRITICAL', 'detail': name})

                total_uncompressed += zi.file_size
                if total_uncompressed > max_uncompressed_bytes:
                    findings.append({'code': 'ZIP_BOMB_SIZE', 'severity': 'CRITICAL', 'detail': f'{total_uncompressed} > {max_uncompressed_bytes}'})
                    break
                if zi.compress_size > 0 and (zi.file_size / zi.compress_size) > max_ratio and zi.file_size > 1_000_000:
                    findings.append({'code': 'ZIP_BOMB_RATIO', 'severity': 'CRITICAL', 'detail': f'{name} ratio={zi.file_size / zi.compress_size:.1f}'})

                base = posixpath.basename(low)
                if base in MACRO_MEMBERS or low.endswith(EXECUTABLE_SUFFIXES):
                    findings.append({'code': 'MACRO_OR_EXECUTABLE_MEMBER', 'severity': 'CRITICAL', 'detail': name})
                if low.endswith(('.zip', '.7z', '.rar', '.tar', '.gz')):
                    findings.append({'code': 'NESTED_ARCHIVE_MEMBER', 'severity': 'HIGH', 'detail': name})

                if low.endswith(('.xml', '.rels', '.hpf')):
                    try:
                        raw_xml = zf.read(name)
                        root = DefusedET.fromstring(raw_xml)
                        if low.endswith('.rels'):
                            for elem in root.iter():
                                if str(elem.get('TargetMode', '')).lower() == 'external':
                                    tgt = str(elem.get('Target', ''))
                                    findings.append({'code': 'EXTERNAL_RELATIONSHIP', 'severity': 'CRITICAL', 'detail': f'{name} -> {tgt}'})
                    except Exception as xexc:
                        findings.append({'code': 'XML_OR_XXE_ERROR', 'severity': 'CRITICAL', 'detail': f'{name}: {xexc}'})
    except Exception as exc:
        findings.append({'code': 'ZIP_OPEN_OR_PARSE_ERROR', 'severity': 'CRITICAL', 'detail': str(exc)})

    return {
        'safe': len(findings) == 0,
        'path': str(raw_p),
        'sha256': sha256_file(raw_p),
        'member_count': len(members),
        'total_uncompressed_bytes': total_uncompressed,
        'findings': findings,
        'members': members,
    }


def make_evidence_record(
    *,
    run_id: str,
    gate_id: str,
    status: str,
    mandatory: bool = True,
    applicability_reason: str | None = None,
    input_refs: list[dict[str, str]] | None = None,
    artifact_refs: list[dict[str, str]] | None = None,
    source_commit: str | None = None,
    contract_sha256: str | None = None,
    environment_fingerprint: str | None = None,
    command: str | None = None,
    exit_code: int | None = None,
    started_at: str | None = None,
    finished_at: str | None = None,
    observations: list[str] | None = None,
    reviewer: str | None = None,
    independent_review_evidence: dict[str, Any] | None = None,
    blocking_reasons: list[str] | None = None,
) -> dict[str, Any]:
    """Create a canonical fail-closed V7.1 evidence record."""
    norm_status = status if status in VALID_STATES else 'UNVERIFIED'
    reasons = list(blocking_reasons or [])

    if norm_status == 'NA' and not applicability_reason:
        norm_status = 'FAIL'
        reasons.append('NA status requires non-empty applicability_reason')

    # Verify all artifact SHA-256 digests exist and match disk
    verified_artifacts: list[dict[str, str]] = []
    for ref in (artifact_refs or []):
        rp = Path(ref.get('path', ''))
        expected = str(ref.get('sha256', '')).lower()
        if not rp.is_file() or not re.fullmatch(r'[0-9a-f]{64}', expected):
            if norm_status == 'PASS':
                norm_status = 'FAIL'
            reasons.append(f'Missing artifact or invalid sha256: {rp}')
            continue
        actual = sha256_file(rp)
        if actual != expected:
            if norm_status == 'PASS':
                norm_status = 'FAIL'
            reasons.append(f'Artifact hash mismatch (STALE/TAMPERED): {rp}')
        verified_artifacts.append({'path': str(rp), 'sha256': actual})

    if norm_status == 'PASS' and reasons:
        norm_status = 'FAIL'

    return {
        'schema_version': 'apex-v71-evidence-1',
        'run_id': run_id,
        'gate_id': gate_id,
        'status': norm_status,
        'mandatory': bool(mandatory),
        'applicability_reason': applicability_reason,
        'input_refs': list(input_refs or []),
        'artifact_refs': verified_artifacts,
        'source_commit': source_commit,
        'contract_sha256': contract_sha256,
        'environment_fingerprint': environment_fingerprint,
        'command': command,
        'exit_code': exit_code,
        'started_at': started_at or _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'finished_at': finished_at or _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'observations': list(observations or []),
        'reviewer': reviewer,
        'independent_review_evidence': independent_review_evidence,
        'blocking_reasons': reasons,
    }


def append_qa_invalidation(
    invalidation_log: str | Path,
    *,
    artifact_path: str,
    old_sha256: str | None,
    new_sha256: str | None,
    invalidated_gates: list[str],
    reason: str,
) -> dict[str, Any]:
    """Append an invalidation event whenever an artifact changes after prior QA."""
    entry = {
        'timestamp': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'artifact_path': artifact_path,
        'old_sha256': old_sha256,
        'new_sha256': new_sha256,
        'invalidated_gates': list(invalidated_gates),
        'reason': reason,
    }
    lp = Path(invalidation_log)
    lp.parent.mkdir(parents=True, exist_ok=True)
    with lp.open('a', encoding='utf-8') as f:
        f.write(json.dumps(entry, ensure_ascii=False) + '\n')
    return entry


def build_namespaced_gate_map(
    *,
    g_gates: dict[str, dict[str, Any]],
    b_gates: dict[str, dict[str, Any]],
    pm_gates: dict[str, dict[str, Any]] | None = None,
    formal_gates: dict[str, dict[str, Any]] | None = None,
    runtime_gates: dict[str, dict[str, Any]] | None = None,
    security_findings: list[dict[str, Any]] | None = None,
    legacy_visual_gates: dict[str, dict[str, Any]] | None = None,
) -> dict[str, dict[str, Any]]:
    """Aggregate distinct gate namespaces without colliding V6 visual G1..G10 and proposal G1..G10."""
    ns: dict[str, dict[str, Any]] = {}

    for i in range(1, 11):
        gk = f'G{i}'
        lv = (legacy_visual_gates or {}).get(gk)
        ns[f'legacy.visual.{gk}'] = dict(lv) if lv else {'status': 'UNVERIFIED', 'detail': f'Legacy visual {gk} not evaluated in this run'}
        if gk in g_gates:
            ns[f'proposal.{gk}'] = dict(g_gates[gk])
        bk = f'B{i}'
        if bk in b_gates:
            ns[f'proposal.{bk}'] = dict(b_gates[bk])

    for pk, pv in (pm_gates or {}).items():
        ns[f'pm.{pk}'] = dict(pv)
    for fk, fv in (formal_gates or {}).items():
        ns[f'formal.{fk}'] = dict(fv)
    for rk, rv in (runtime_gates or {}).items():
        ns[f'runtime.{rk}'] = dict(rv)

    sec_issues = list(security_findings or [])
    ns['security.S1'] = {
        'status': 'PASS' if len(sec_issues) == 0 else 'FAIL',
        'detail': 'OOXML/ZIP safety & leak scan' if len(sec_issues) == 0 else f'{len(sec_issues)} security/ZIP findings',
        'findings_count': len(sec_issues),
    }
    return ns


def evaluate_release_eligibility(evidence_records: list[dict[str, Any]]) -> dict[str, Any]:
    """Compute final release verdict (`RELEASE_ELIGIBLE`, `REVIEW_ONLY`, `RELEASE_BLOCKED`)."""
    if not evidence_records:
        return {
            'verdict': 'RELEASE_BLOCKED',
            'release_eligible': False,
            'mandatory_total': 0,
            'passed': 0,
            'failed': 0,
            'unverified': 0,
            'blocked': 0,
            'na': 0,
            'blocking_gate_ids': ['NO_EVIDENCE_RECORDS'],
        }

    counts = {s: 0 for s in VALID_STATES}
    blocking: list[str] = []
    review_only_gaps: list[str] = []

    for rec in evidence_records:
        st = rec.get('status', 'UNVERIFIED')
        if st not in counts:
            st = 'UNVERIFIED'
        counts[st] += 1
        if rec.get('mandatory', True):
            if st in ('FAIL', 'BLOCKED'):
                blocking.append(str(rec.get('gate_id')))
            elif st == 'UNVERIFIED':
                review_only_gaps.append(str(rec.get('gate_id')))
            elif st == 'NA' and not rec.get('applicability_reason'):
                blocking.append(str(rec.get('gate_id')))

    if blocking:
        verdict = 'RELEASE_BLOCKED'
    elif review_only_gaps:
        verdict = 'REVIEW_ONLY'
    else:
        verdict = 'RELEASE_ELIGIBLE'

    return {
        'verdict': verdict,
        'release_eligible': verdict == 'RELEASE_ELIGIBLE',
        'mandatory_total': sum(1 for r in evidence_records if r.get('mandatory', True)),
        'passed': counts['PASS'],
        'failed': counts['FAIL'],
        'unverified': counts['UNVERIFIED'],
        'blocked': counts['BLOCKED'],
        'na': counts['NA'],
        'blocking_gate_ids': blocking,
        'unverified_gate_ids': review_only_gaps,
    }


def main(argv: list[str] | None = None) -> int:
    import argparse
    parser = argparse.ArgumentParser(prog='apex89_evidence_gate.py', description='APEX V7.1 Fail-Closed Release & OOXML Security Gate CLI')
    sub = parser.add_subparsers(dest='command', required=True)
    p_ver = sub.add_parser('verify', help='Inspect OOXML packages in directory and evaluate gate evidence records')
    p_ver.add_argument('--dir', type=Path, required=True, help='Package/artifact directory to inspect')
    p_ver.add_argument('--out', type=Path, help='Optional output JSON path')
    args = parser.parse_args(argv)

    if args.command == 'verify':
        pkg_dir = args.dir.resolve()
        zip_results: list[dict[str, Any]] = []
        records: list[dict[str, Any]] = []
        for ext in ('*.pptx', '*.docx', '*.xlsx', '*.hwpx'):
            for fp in sorted(pkg_dir.rglob(ext)):
                zres = safe_inspect_zip(fp)
                zip_results.append({'path': str(fp), **zres})
                detail = '; '.join(f'{f.get("code")}:{f.get("detail")}' for f in zres.get('findings', [])) or 'Safe OOXML ZIP'
                records.append(make_evidence_record(
                    run_id='cli-verify',
                    gate_id=f'security.zip.{fp.name}',
                    status='PASS' if zres.get('safe') else 'FAIL',
                    artifact_refs=[{'path': str(fp), 'sha256': sha256_file(fp)}],
                    observations=[detail],
                ))
        if not records:
            records.append(make_evidence_record(
                run_id='cli-verify',
                gate_id='security.zip.none',
                status='UNVERIFIED',
                observations=[f'No OOXML artifacts found in {pkg_dir}'],
            ))
        verdict = evaluate_release_eligibility(records)
        report = {'schema': 'apex-release-verify-v71', 'dir': str(pkg_dir), 'zip_checks': zip_results, 'verdict': verdict}
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8', newline='\n')
        print(json.dumps(verdict, ensure_ascii=False))
        return 0 if verdict['verdict'] != 'RELEASE_BLOCKED' else 2
    return 2


if __name__ == '__main__':
    raise SystemExit(main())
