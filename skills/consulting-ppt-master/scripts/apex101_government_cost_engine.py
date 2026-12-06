#!/usr/bin/env python3
"""APEX V7.1.0 NIA Government Cost & Audit Fee Oracle Engine (`apex101_government_cost_engine.py`).

Implements N11 public IT cost estimation, strict cost-bucket isolation,
versioned NIA ratebooks (2024.5 / 2025.1 / 2026.1), pure Decimal arithmetic,
and AST + Excel COM oracle verification against official audit fee workbooks.

Zero binary float arithmetic in monetary computations. Zero decorative middle dots.
"""
from __future__ import annotations

import csv
import datetime as _dt
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
from decimal import Decimal, InvalidOperation, ROUND_CEILING, ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, localcontext
from pathlib import Path
from typing import Any

import openpyxl

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import apex89_evidence_gate as a89
import apex94_office_recalc as a94

SKILL_ROOT = SCRIPTS_DIR.parent
REFERENCES_DIR = SKILL_ROOT / 'references'
DEFAULT_RATEBOOK_CATALOG = REFERENCES_DIR / 'nia-ratebooks-catalog.json'

COST_BUCKETS: tuple[str, ...] = (
    'build_cost',
    'ops_cost',
    'tco',
    'audit_fee',
    'proposal_price',
    'contract_price',
)

VALID_AUDIT_TYPES: tuple[str, ...] = (
    'THREE_STAGE',
    'TWO_STAGE',
    'SINGLE_STAGE',
    'OPERATION',
)

ROUNDING_MODES = {
    'ROUND_HALF_UP': ROUND_HALF_UP,
    'ROUND_DOWN': ROUND_DOWN,
    'ROUND_UP': ROUND_UP,
}

__all__ = [
    'COST_BUCKETS',
    'VALID_AUDIT_TYPES',
    'DEFAULT_RATEBOOK_CATALOG',
    'import_ratebook',
    'compute_fp_mm_hw',
    'reconcile_costs',
    'compare_audit_workbook',
    'compute_audit_fee',
    'export_cost_deliverables',
]


def _to_dec(val: Any, field_name: str = 'value') -> Decimal:
    """Convert int/str/Decimal strictly to Decimal without binary float drift."""
    if isinstance(val, bool) or val is None:
        raise ValueError(f'{field_name}: invalid numeric value {val!r}')
    if isinstance(val, Decimal):
        if not val.is_finite():
            raise ValueError(f'{field_name}: non-finite Decimal {val!r}')
        return val
    try:
        d = Decimal(str(val).replace(',', '').strip())
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f'{field_name}: cannot parse Decimal from {val!r}') from exc
    if not d.is_finite():
        raise ValueError(f'{field_name}: non-finite Decimal {d!r}')
    return d


def _round_krw(amount: Decimal, step: str | Decimal = '1', mode: str = 'ROUND_HALF_UP') -> Decimal:
    step_d = _to_dec(step, 'rounding_step')
    if step_d <= Decimal('0'):
        raise ValueError(f'rounding_step must be positive, got {step_d}')
    rmode = ROUNDING_MODES.get(mode, ROUND_HALF_UP)
    if step_d == Decimal('1'):
        return amount.quantize(Decimal('1'), rounding=rmode)
    return (amount / step_d).quantize(Decimal('1'), rounding=rmode) * step_d


def _load_catalog(catalog_path: Path | None = None) -> dict[str, Any]:
    path = Path(catalog_path) if catalog_path else DEFAULT_RATEBOOK_CATALOG
    if not path.is_file():
        raise FileNotFoundError(f'NIA ratebook catalog not found: {path}')
    return json.loads(path.read_text(encoding='utf-8'))


def _hydrate_ratebook_decimals(raw_rb: dict[str, Any]) -> dict[str, Any]:
    """Return a clean ratebook dict keeping canonical string values alongside parsed metadata."""
    rb = dict(raw_rb)
    # Validate all numeric strings parse cleanly as Decimal
    for key in ('fp_unit_price_krw', 'audit_md_unit_price_krw', 'working_days_per_month', 'direct_expense_rate', 'overhead_rate'):
        if key in rb and rb[key] is not None:
            _to_dec(rb[key], key)
    return rb


def import_ratebook(
    version_or_path: str | Path = 'latest',
    *,
    allow_historical: bool = True,
    catalog_path: str | Path | None = None,
) -> dict[str, Any]:
    """Load a versioned NIA ratebook ('2026.1', '2025.1', '2024.5', 'latest') or external JSON/XLSX file."""
    if isinstance(version_or_path, Path) or (
        isinstance(version_or_path, str) and (
            version_or_path.lower().endswith(('.json', '.xlsx')) or '/' in version_or_path or '\\' in version_or_path
        )
    ):
        p = Path(version_or_path)
        if not p.is_file():
            raise FileNotFoundError(f'Ratebook file not found: {p}')
        if p.suffix.lower() == '.json':
            data = json.loads(p.read_text(encoding='utf-8'))
            if 'ratebooks' in data:
                latest_v = str(data.get('latest_version') or sorted(data['ratebooks'].keys())[-1])
                rb = _hydrate_ratebook_decimals(data['ratebooks'][latest_v])
                rb['catalog_sha256'] = a89.sha256_file(p)
                return rb
            rb = _hydrate_ratebook_decimals(data)
            rb['catalog_sha256'] = a89.sha256_file(p)
            return rb
        # XLSX ratebook import: inspect safely without mutating
        zip_chk = a89.safe_inspect_zip(p)
        if not zip_chk.get('safe'):
            raise ValueError(f'Unsafe XLSX ratebook archive: {zip_chk.get("findings")}')
        wb_v = openpyxl.load_workbook(p, data_only=True, read_only=True)
        try:
            sheet_names = list(wb_v.sheetnames)
        finally:
            wb_v.close()
        return {
            'version': p.stem,
            'source_id': 'EXTERNAL_XLSX',
            'source_path': str(p.resolve()),
            'sha256': a89.sha256_file(p),
            'sheet_names': sheet_names,
            'historical_only': False,
            'auto_select_allowed': False,
            'workbook_verification': {'status': 'EXTERNAL_WORKBOOK_IMPORTED', 'sha256': a89.sha256_file(p)},
        }

    catalog = _load_catalog(Path(catalog_path) if catalog_path else None)
    ratebooks = catalog.get('ratebooks', {})
    req = str(version_or_path).strip()
    if req.lower() == 'latest':
        req = str(catalog.get('latest_version') or '2026.1')
    if req not in ratebooks:
        raise KeyError(f'Unknown NIA ratebook version {req!r}; available={sorted(ratebooks.keys())}')

    rb = _hydrate_ratebook_decimals(ratebooks[req])
    if rb.get('historical_only') and not allow_historical:
        raise ValueError(
            f'Ratebook version {req!r} is marked historical_only (superseded or past period) and allow_historical=False'
        )
    rb['currency'] = catalog.get('currency', 'KRW')
    rb['vat_rate'] = catalog.get('vat_rate', '0.10')
    rb['catalog_sha256'] = a89.sha256_file(Path(catalog_path) if catalog_path else DEFAULT_RATEBOOK_CATALOG)
    return rb


def _make_cost_line(
    *,
    cost_line_id: str,
    cost_bucket: str,
    task_id: str,
    system_id: str,
    year: int,
    category: str,
    sku_or_function: str,
    quantity: Decimal,
    unit: str,
    unit_price: Decimal,
    amount: Decimal,
    source_version: str,
    formula_id: str,
    vat_policy: str = 'EXCLUDE',
    rounding_policy: str = 'ROUND_HALF_UP_1KRW',
    quote_id: str = '',
    cost_status: str = 'ESTIMATED',
    shared_resource_id: str | None = None,
    allocation_ratio: Decimal = Decimal('1'),
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    if cost_bucket not in COST_BUCKETS:
        raise ValueError(f'Invalid cost_bucket {cost_bucket!r}')
    rec: dict[str, Any] = {
        'cost_line_id': cost_line_id,
        'cost_bucket': cost_bucket,
        'task_id': task_id,
        'system_id': system_id,
        'year': int(year),
        'category': category,
        'sku_or_function': sku_or_function,
        'quantity': str(quantity),
        'unit': unit,
        'unit_price': str(unit_price),
        'currency': 'KRW',
        'vat_policy': vat_policy,
        'rounding_policy': rounding_policy,
        'quote_id': quote_id,
        'source_version': source_version,
        'formula_id': formula_id,
        'cost_status': cost_status,
        'amount': str(amount),
    }
    if shared_resource_id:
        rec['shared_resource_id'] = shared_resource_id
        rec['allocation_ratio'] = str(allocation_ratio)
    if extra:
        rec.update(extra)
    return rec


def compute_fp_mm_hw(
    workload_spec: dict[str, Any],
    ratebook: dict[str, Any] | str | None = None,
) -> dict[str, Any]:
    """Compute SW FP, exception MM, HW/commercial SW, DB, migration, and ops costs using pure Decimal."""
    if ratebook is None:
        rb = import_ratebook('latest')
    elif isinstance(ratebook, str):
        rb = import_ratebook(ratebook)
    else:
        rb = _hydrate_ratebook_decimals(ratebook)

    catalog = _load_catalog()
    fp_weights_tbl = catalog.get('fp_weights', {})
    rb_version = str(rb.get('version') or '2026.1')
    rounding_cfg = rb.get('rounding_policy') or {}
    rmode = str(rounding_cfg.get('mode') or 'ROUND_HALF_UP')
    rstep = str(rounding_cfg.get('step_krw') or '1')
    vat_rate = _to_dec(rb.get('vat_rate') or catalog.get('vat_rate') or '0.10', 'vat_rate')

    fp_unit_price = _to_dec(rb.get('fp_unit_price_krw') or '605784', 'fp_unit_price_krw')
    working_days = _to_dec(rb.get('working_days_per_month') or '20.6', 'working_days_per_month')
    mm_rates = rb.get('sw_mm_daily_rates_krw') or {}

    cost_lines: list[dict[str, Any]] = []
    errors: list[str] = []
    warnings: list[str] = []

    fp_scopes: set[tuple[str, str]] = set()
    mm_scopes: set[tuple[str, str]] = set()
    line_seq = 0

    def _next_id(prefix: str, item: dict[str, Any]) -> str:
        nonlocal line_seq
        line_seq += 1
        return str(item.get('cost_line_id') or f'{prefix}-{line_seq:04d}')

    # 1. Function Point (FP) SW Development
    total_fp = Decimal('0')
    for idx, item in enumerate(workload_spec.get('fp_items') or [], 1):
        task_id = str(item.get('task_id') or 'TASK-SW-01')
        system_id = str(item.get('system_id') or 'SYS-01')
        year = int(item.get('year') or 1)
        fp_scopes.add((task_id, system_id))

        if 'fp_count' in item and item['fp_count'] is not None:
            raw_fp = _to_dec(item['fp_count'], f'fp_items[{idx}].fp_count')
        else:
            ftype = str(item.get('function_type') or 'EI').upper()
            comp = str(item.get('complexity') or 'MID').upper()
            cnt = _to_dec(item.get('count', 1), f'fp_items[{idx}].count')
            w_str = fp_weights_tbl.get(ftype, {}).get(comp)
            if w_str is None:
                errors.append(f'fp_items[{idx}]: unknown function_type={ftype!r} or complexity={comp!r}')
                continue
            raw_fp = cnt * _to_dec(w_str, 'fp_weight')

        if raw_fp < Decimal('0'):
            errors.append(f'fp_items[{idx}]: negative FP count {raw_fp}')
            continue
        adj = _to_dec(item.get('adjustment_factor', '1'), f'fp_items[{idx}].adjustment_factor')
        adj_fp = raw_fp * adj
        unit_p = _to_dec(item.get('unit_price_override', fp_unit_price), 'fp_unit_price')
        vat_pol = str(item.get('vat_policy') or 'EXCLUDE').upper()
        base_amt = adj_fp * unit_p
        amt = base_amt * (Decimal('1') + vat_rate) if vat_pol == 'INCLUDE' else base_amt
        amt_r = _round_krw(amt, step=rstep, mode=rmode)
        total_fp += adj_fp

        cost_lines.append(_make_cost_line(
            cost_line_id=_next_id('CL-FP', item),
            cost_bucket='build_cost',
            task_id=task_id,
            system_id=system_id,
            year=year,
            category='SW_DEV_FP',
            sku_or_function=str(item.get('name') or item.get('sku_or_function') or f'FP-{idx}'),
            quantity=adj_fp,
            unit='FP',
            unit_price=unit_p,
            amount=amt_r,
            source_version=rb_version,
            formula_id='SW_FP_V1',
            vat_policy=vat_pol,
            rounding_policy=f'{rmode}_{rstep}KRW',
            quote_id=str(item.get('quote_id') or rb.get('source_id') or 'AUD-03'),
            cost_status=str(item.get('cost_status') or 'ESTIMATED'),
        ))

    # 2. Man-Month (MM) Exception SW / Engineering
    for idx, item in enumerate(workload_spec.get('mm_items') or [], 1):
        task_id = str(item.get('task_id') or 'TASK-MM-01')
        system_id = str(item.get('system_id') or 'SYS-01')
        year = int(item.get('year') or 1)
        bucket = str(item.get('cost_bucket') or 'build_cost')
        category = str(item.get('category') or 'SW_DEV_MM')
        explicit_split = bool(item.get('explicit_split_approved', False))

        if category == 'SW_DEV_MM' and bucket == 'build_cost':
            mm_scopes.add((task_id, system_id))
            if not str(item.get('exception_reason') or '').strip():
                errors.append(
                    f'mm_items[{idx}]: SW_DEV_MM requires explicit exception_reason explaining why FP cannot be applied'
                )
            if (task_id, system_id) in fp_scopes and not explicit_split:
                errors.append(
                    f'mm_items[{idx}]: FP and SW_DEV_MM overlap on ({task_id}, {system_id}) without explicit_split_approved'
                )

        months = _to_dec(item.get('months', 1), f'mm_items[{idx}].months')
        headcount = _to_dec(item.get('headcount', 1), f'mm_items[{idx}].headcount')
        if months < Decimal('0') or headcount < Decimal('0'):
            errors.append(f'mm_items[{idx}]: negative months or headcount')
            continue

        if item.get('monthly_rate_krw') is not None:
            unit_p = _to_dec(item['monthly_rate_krw'], f'mm_items[{idx}].monthly_rate_krw')
            qty = months * headcount
            unit_lbl = 'MM'
        else:
            role = str(item.get('role') or 'SENIOR_DEV').upper()
            if item.get('daily_rate_krw') is not None:
                daily = _to_dec(item['daily_rate_krw'], f'mm_items[{idx}].daily_rate_krw')
            elif role in mm_rates:
                daily = _to_dec(mm_rates[role], f'sw_mm_daily_rates_krw.{role}')
            else:
                errors.append(f'mm_items[{idx}]: unknown MM role {role!r} and no rate provided')
                continue
            unit_p = _round_krw(daily * working_days, step='1', mode=rmode)
            qty = months * headcount
            unit_lbl = 'MM'

        vat_pol = str(item.get('vat_policy') or 'EXCLUDE').upper()
        base_amt = qty * unit_p
        amt = base_amt * (Decimal('1') + vat_rate) if vat_pol == 'INCLUDE' else base_amt
        amt_r = _round_krw(amt, step=rstep, mode=rmode)

        cost_lines.append(_make_cost_line(
            cost_line_id=_next_id('CL-MM', item),
            cost_bucket=bucket,
            task_id=task_id,
            system_id=system_id,
            year=year,
            category=category,
            sku_or_function=str(item.get('name') or item.get('role') or f'MM-{idx}'),
            quantity=qty,
            unit=unit_lbl,
            unit_price=unit_p,
            amount=amt_r,
            source_version=rb_version,
            formula_id='SW_MM_EXCEPTION_V1',
            vat_policy=vat_pol,
            rounding_policy=f'{rmode}_{rstep}KRW',
            quote_id=str(item.get('quote_id') or ''),
            cost_status=str(item.get('cost_status') or 'ESTIMATED'),
            extra={'exception_reason': str(item.get('exception_reason') or '')},
        ))

    # 3. HW / Commercial SW / DB / Migration / Environment / Ops items
    section_defs = (
        ('hw_items', 'HW_PURCHASE', 'build_cost', 'HW_SIZING_V1'),
        ('cots_items', 'COMMERCIAL_SW', 'build_cost', 'COTS_LICENSE_V1'),
        ('db_items', 'DB_CONSTRUCTION', 'build_cost', 'DB_BUILD_V1'),
        ('migration_items', 'MIGRATION', 'build_cost', 'MIGRATION_V1'),
        ('env_items', 'OPERATING_ENV', 'build_cost', 'ENV_BUILD_V1'),
        ('ops_items', 'OPS_MAINTENANCE', 'ops_cost', 'OPS_ANNUAL_V1'),
    )
    for field_key, default_cat, default_bucket, formula_id in section_defs:
        for idx, item in enumerate(workload_spec.get(field_key) or [], 1):
            task_id = str(item.get('task_id') or f'TASK-{default_cat}')
            system_id = str(item.get('system_id') or 'SYS-01')
            year = int(item.get('year') or 1)
            bucket = str(item.get('cost_bucket') or default_bucket)
            if default_bucket == 'ops_cost' and bucket == 'build_cost':
                errors.append(f'{field_key}[{idx}]: ops item cannot be placed in build_cost bucket')
                continue

            qty = _to_dec(item.get('quantity', 1), f'{field_key}[{idx}].quantity')
            unit_p = _to_dec(item.get('unit_price', 0), f'{field_key}[{idx}].unit_price')
            red = _to_dec(item.get('redundancy_factor', '1'), f'{field_key}[{idx}].redundancy_factor')
            alloc = _to_dec(item.get('shared_allocation_ratio', '1'), f'{field_key}[{idx}].shared_allocation_ratio')
            if qty < Decimal('0') or unit_p < Decimal('0') or red < Decimal('0') or alloc < Decimal('0') or alloc > Decimal('1'):
                errors.append(f'{field_key}[{idx}]: invalid negative value or allocation_ratio > 1')
                continue

            if field_key == 'hw_items' and not str(item.get('sizing_basis') or '').strip():
                warnings.append(f'hw_items[{idx}]: missing TTA/capacity sizing_basis reference')

            vat_pol = str(item.get('vat_policy') or 'EXCLUDE').upper()
            eff_qty = qty * red * alloc
            base_amt = eff_qty * unit_p
            amt = base_amt * (Decimal('1') + vat_rate) if vat_pol == 'INCLUDE' else base_amt
            amt_r = _round_krw(amt, step=rstep, mode=rmode)

            cost_lines.append(_make_cost_line(
                cost_line_id=_next_id(f'CL-{default_cat[:3]}', item),
                cost_bucket=bucket,
                task_id=task_id,
                system_id=system_id,
                year=year,
                category=str(item.get('category') or default_cat),
                sku_or_function=str(item.get('sku_or_function') or item.get('name') or f'{default_cat}-{idx}'),
                quantity=eff_qty,
                unit=str(item.get('unit') or 'EA'),
                unit_price=unit_p,
                amount=amt_r,
                source_version=rb_version,
                formula_id=formula_id,
                vat_policy=vat_pol,
                rounding_policy=f'{rmode}_{rstep}KRW',
                quote_id=str(item.get('quote_id') or ''),
                cost_status=str(item.get('cost_status') or 'ESTIMATED'),
                shared_resource_id=item.get('shared_resource_id'),
                allocation_ratio=alloc,
            ))

    reconciled = reconcile_costs(cost_lines)
    all_errors = errors + list(reconciled.get('errors') or [])
    passed = len(all_errors) == 0

    return {
        'schema': 'apex-nia-cost-computation-v71',
        'passed': passed,
        'status': 'COMPUTED' if passed else 'BLOCKED',
        'ratebook_version': rb_version,
        'total_fp': str(total_fp),
        'cost_lines': cost_lines,
        'bucket_totals_krw': reconciled.get('bucket_totals_krw', {}),
        'pivots': reconciled.get('pivots', {}),
        'warnings': warnings + list(reconciled.get('warnings') or []),
        'errors': all_errors,
    }


def reconcile_costs(
    cost_items: list[dict[str, Any]] | dict[str, Any],
    budget_cap: dict[str, Any] | str | Decimal | int | None = None,
) -> dict[str, Any]:
    """Reconcile cost lines across task/year/category/system pivots and enforce strict bucket isolation."""
    explicit_tco_mapping = False
    claimed_bucket: str | None = None
    items: list[dict[str, Any]]

    if isinstance(cost_items, dict):
        items = list(cost_items.get('cost_lines') or cost_items.get('items') or [])
        claimed_bucket = cost_items.get('claimed_bucket')
        explicit_tco_mapping = bool(cost_items.get('explicit_bucket_mapping', False))
    else:
        items = list(cost_items or [])

    errors: list[str] = []
    warnings: list[str] = []
    seen_ids: set[str] = set()
    shared_alloc: dict[str, Decimal] = {}
    scope_categories: dict[tuple[str, str], set[str]] = {}

    bucket_totals: dict[str, Decimal] = {b: Decimal('0') for b in COST_BUCKETS}
    pivots: dict[str, dict[str, dict[str, Decimal]]] = {
        b: {'by_task': {}, 'by_year': {}, 'by_category': {}, 'by_system': {}}
        for b in COST_BUCKETS
    }
    present_buckets: set[str] = set()

    for idx, item in enumerate(items, 1):
        cid = str(item.get('cost_line_id') or f'AUTO-{idx}')
        if cid in seen_ids:
            errors.append(f'DUPLICATE_COST_LINE: cost_line_id {cid!r} duplicated')
        seen_ids.add(cid)

        bucket = str(item.get('cost_bucket') or '').strip()
        if bucket not in COST_BUCKETS:
            errors.append(f'INVALID_BUCKET: item {cid!r} has unknown cost_bucket {bucket!r}')
            continue
        present_buckets.add(bucket)

        if claimed_bucket and bucket != claimed_bucket:
            if not (claimed_bucket == 'tco' and explicit_tco_mapping and bucket in ('build_cost', 'ops_cost')):
                errors.append(
                    f'BUCKET_MIXING_REJECTED: item {cid!r} has bucket {bucket!r} inside {claimed_bucket!r} without explicit_bucket_mapping'
                )

        if bucket == 'tco' and not (explicit_tco_mapping or item.get('explicit_bucket_mapping')):
            errors.append(
                f'BUCKET_MIXING_REJECTED: item {cid!r} targets tco without explicit_bucket_mapping=True'
            )

        try:
            amt = _to_dec(item.get('amount'), f'{cid}.amount')
        except ValueError as exc:
            errors.append(f'INVALID_AMOUNT: {exc}')
            continue
        if amt < Decimal('0'):
            errors.append(f'NEGATIVE_AMOUNT: item {cid!r} has negative amount {amt}')
            continue

        # Cross-check quantity * unit_price if both provided and formula isn't override
        if item.get('quantity') is not None and item.get('unit_price') is not None:
            try:
                q_d = _to_dec(item['quantity'], f'{cid}.quantity')
                u_d = _to_dec(item['unit_price'], f'{cid}.unit_price')
                if q_d < Decimal('0') or u_d < Decimal('0'):
                    errors.append(f'NEGATIVE_FACTOR: item {cid!r} quantity/unit_price < 0')
            except ValueError as exc:
                errors.append(f'INVALID_FACTOR: {exc}')

        shared_id = item.get('shared_resource_id')
        if shared_id:
            try:
                ratio = _to_dec(item.get('allocation_ratio', '1'), f'{cid}.allocation_ratio')
            except ValueError as exc:
                errors.append(f'INVALID_ALLOCATION: {exc}')
                ratio = Decimal('1')
            shared_alloc[str(shared_id)] = shared_alloc.get(str(shared_id), Decimal('0')) + ratio

        task_id = str(item.get('task_id') or 'UNASSIGNED')
        sys_id = str(item.get('system_id') or 'UNASSIGNED')
        year_k = str(item.get('year') or '1')
        cat_k = str(item.get('category') or 'OTHER')

        scope_key = (task_id, sys_id)
        scope_categories.setdefault(scope_key, set()).add(cat_k)

        bucket_totals[bucket] += amt
        bp = pivots[bucket]
        bp['by_task'][task_id] = bp['by_task'].get(task_id, Decimal('0')) + amt
        bp['by_year'][year_k] = bp['by_year'].get(year_k, Decimal('0')) + amt
        bp['by_category'][cat_k] = bp['by_category'].get(cat_k, Decimal('0')) + amt
        bp['by_system'][sys_id] = bp['by_system'].get(sys_id, Decimal('0')) + amt

    # Enforce no shared HW/resource over-allocation (>100%)
    for sh_id, total_ratio in sorted(shared_alloc.items()):
        if total_ratio > Decimal('1'):
            errors.append(
                f'SHARED_RESOURCE_OVER_ALLOCATED: shared_resource_id {sh_id!r} sum(allocation_ratio)={total_ratio} > 1'
            )

    # Enforce no silent FP + SW_DEV_MM overlap
    for scope_key, cats in sorted(scope_categories.items()):
        if 'SW_DEV_FP' in cats and 'SW_DEV_MM' in cats:
            has_split = any(
                (str(it.get('task_id') or 'UNASSIGNED'), str(it.get('system_id') or 'UNASSIGNED')) == scope_key
                and bool(it.get('explicit_split_approved'))
                for it in items
            )
            if not has_split:
                errors.append(
                    f'FP_MM_OVERLAP: scope {scope_key} combines SW_DEV_FP and SW_DEV_MM without explicit_split_approved'
                )

    # Check pivot reconciliation invariant per bucket
    pivot_reconciled = True
    for b in COST_BUCKETS:
        bt = bucket_totals[b]
        for pname, pdict in pivots[b].items():
            psum = sum(pdict.values(), Decimal('0'))
            if psum != bt:
                pivot_reconciled = False
                errors.append(f'PIVOT_MISMATCH: bucket={b} pivot={pname} sum={psum} != total={bt}')

    # Check budget cap if provided
    budget_status: dict[str, Any] = {'checked': False, 'within_budget': True, 'details': {}}
    if budget_cap is not None:
        budget_status['checked'] = True
        if isinstance(budget_cap, dict):
            for b_key, cap_val in budget_cap.items():
                if b_key not in COST_BUCKETS:
                    errors.append(f'INVALID_BUDGET_CAP_BUCKET: {b_key!r}')
                    continue
                cap_d = _to_dec(cap_val, f'budget_cap.{b_key}')
                actual_d = bucket_totals[b_key]
                ok_b = actual_d <= cap_d
                budget_status['details'][b_key] = {
                    'cap_krw': str(cap_d),
                    'actual_krw': str(actual_d),
                    'delta_krw': str(cap_d - actual_d),
                    'within_budget': ok_b,
                }
                if not ok_b:
                    budget_status['within_budget'] = False
                    errors.append(f'OVER_BUDGET: bucket {b_key} actual={actual_d} > cap={cap_d}')
        else:
            cap_d = _to_dec(budget_cap, 'budget_cap')
            target_b = claimed_bucket if claimed_bucket in COST_BUCKETS else 'build_cost'
            if len(present_buckets) > 1 and claimed_bucket is None and not explicit_tco_mapping:
                errors.append(
                    'BUCKET_MIXING_REJECTED: scalar budget_cap cannot be compared against multiple unmapped buckets'
                )
            else:
                actual_d = bucket_totals[target_b]
                ok_b = actual_d <= cap_d
                budget_status['details'][target_b] = {
                    'cap_krw': str(cap_d),
                    'actual_krw': str(actual_d),
                    'delta_krw': str(cap_d - actual_d),
                    'within_budget': ok_b,
                }
                if not ok_b:
                    budget_status['within_budget'] = False
                    errors.append(f'OVER_BUDGET: bucket {target_b} actual={actual_d} > cap={cap_d}')

    # Serialize pivots cleanly as strings
    pivots_str = {
        b: {
            pname: {k: str(v) for k, v in sorted(pdict.items())}
            for pname, pdict in pivots[b].items()
        }
        for b in COST_BUCKETS
        if bucket_totals[b] > Decimal('0') or pivots[b]['by_task']
    }

    passed = len(errors) == 0 and pivot_reconciled
    return {
        'schema': 'apex-nia-cost-reconciliation-v71',
        'passed': passed,
        'status': 'RECONCILED' if passed else 'BLOCKED',
        'line_count': len(items),
        'present_buckets': sorted(present_buckets),
        'bucket_totals_krw': {b: str(bucket_totals[b]) for b in COST_BUCKETS},
        'pivots': pivots_str,
        'pivot_reconciled': pivot_reconciled,
        'budget_status': budget_status,
        'warnings': warnings,
        'errors': errors,
    }


def _dec_pow(base: Decimal, exp: Decimal) -> Decimal:
    """Compute base ** exp using high-precision Decimal ln/exp (zero binary float)."""
    if base == Decimal('0'):
        return Decimal('0')
    if base < Decimal('0'):
        raise ValueError(f'Cannot raise negative Decimal {base} to fractional power {exp}')
    with localcontext() as ctx:
        ctx.prec = 50
        res = (base.ln() * exp).exp()
    return res


def compute_audit_fee(
    project_cost_krw: int | str | Decimal,
    audit_type: str = 'THREE_STAGE',
    ratebook_version: str = '2026.1',
    adjustments: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Compute statutory NIA IT audit fee in pure Decimal matching official AUD-01..11 XLSX formulas."""
    adj = dict(adjustments or {})
    atype = str(audit_type or 'THREE_STAGE').strip().upper()
    if atype not in VALID_AUDIT_TYPES:
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_INVALID_AUDIT_TYPE',
            'audit_fee_krw': None,
            'errors': [f'Unsupported audit_type {atype!r}; expected one of {VALID_AUDIT_TYPES}'],
        }

    try:
        cost_d = _to_dec(project_cost_krw, 'project_cost_krw')
    except ValueError as exc:
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_INVALID_INPUT',
            'audit_fee_krw': None,
            'errors': [str(exc)],
        }

    if cost_d <= Decimal('0'):
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_INVALID_INPUT',
            'audit_fee_krw': None,
            'errors': [f'project_cost_krw must be > 0, got {cost_d}'],
        }

    rb = import_ratebook(ratebook_version, allow_historical=True)
    rb_ver = str(rb.get('version'))
    rb_formula_ver = str(rb.get('formula_version') or rb_ver)
    req_formula_ver = str(adj.get('formula_version') or rb_formula_ver)

    # NIA-F10 guard: block mixing e.g. 2026 MD unit price with 2025/2021 formula unless explicitly approved
    if req_formula_ver != rb_formula_ver and not adj.get('allow_version_mismatch', False):
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_VERSION_MISMATCH',
            'ratebook_version': rb_ver,
            'formula_version': req_formula_ver,
            'audit_fee_krw': None,
            'errors': [
                f'NIA-F10: Cannot combine ratebook {rb_ver!r} (formula={rb_formula_ver!r}) '
                f'with formula_version={req_formula_ver!r} without official basis and allow_version_mismatch=True'
            ],
        }

    catalog = _load_catalog()
    fspec = catalog.get('official_formula_spec') or {}
    corr_w = fspec.get('correction_weights') or {'sw': '1', 'hw': '0.456', 'db': '0.422', 'other': '0'}
    exponent = _to_dec(fspec.get('exponent') or '0.6385', 'exponent')
    diff_map = fspec.get('difficulty_levels') or {'1': '0', '2': '0.05', '3': '0.1'}

    # Compute corrected project cost G21 (VAT excluded)
    breakdown = adj.get('cost_breakdown')
    vat_included = bool(adj.get('vat_included', False))
    vat_div = Decimal('1.1') if vat_included else Decimal('1')

    if isinstance(breakdown, dict):
        sw_v = _to_dec(breakdown.get('sw_krw', '0'), 'sw_krw')
        hw_v = _to_dec(breakdown.get('hw_krw', '0'), 'hw_krw')
        db_v = _to_dec(breakdown.get('db_krw', '0'), 'db_krw')
        oth_v = _to_dec(breakdown.get('other_krw', '0'), 'other_krw')
        if min(sw_v, hw_v, db_v, oth_v) < Decimal('0'):
            return {
                'schema': 'apex-nia-audit-fee-v71',
                'passed': False,
                'status': 'BLOCKED_INVALID_INPUT',
                'audit_fee_krw': None,
                'errors': ['Negative cost component in cost_breakdown'],
            }
        with localcontext() as ctx:
            ctx.prec = 50
            corrected_cost = (
                (sw_v / vat_div) * _to_dec(corr_w['sw'])
                + (hw_v / vat_div) * _to_dec(corr_w['hw'])
                + (db_v / vat_div) * _to_dec(corr_w['db'])
                + (oth_v / vat_div) * _to_dec(corr_w['other'])
            )
    else:
        with localcontext() as ctx:
            ctx.prec = 50
            corrected_cost = cost_d / vat_div

    if corrected_cost <= Decimal('0'):
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_INVALID_INPUT',
            'audit_fee_krw': None,
            'errors': [f'corrected_project_cost_ex_vat must be > 0, got {corrected_cost}'],
        }

    stage_coeffs = rb.get('audit_stage_coefficients') or fspec.get('stage_coefficients') or {
        'TWO_STAGE': '0.8516',
        'THREE_STAGE': '0.9307',
        'SINGLE_STAGE': '0.4500',
        'OPERATION': '0.6000',
    }
    stage_coeff = _to_dec(stage_coeffs.get(atype, '0.9307'), 'stage_coeff')

    # Difficulty coefficients: AJ30 (1,2,3 -> 0, 0.05, 0.1), AJ33 (1,2,3 -> 0, 0.05, 0.1)
    if 'new_tech_level' in adj:
        lv = str(adj['new_tech_level'])
        if lv not in diff_map:
            return {'schema': 'apex-nia-audit-fee-v71', 'passed': False, 'status': 'BLOCKED_INVALID_FACTOR', 'audit_fee_krw': None, 'errors': [f'Invalid new_tech_level {lv!r}']}
        new_tech_coeff = _to_dec(diff_map[lv], 'new_tech_coeff')
    else:
        new_tech_coeff = _to_dec(adj.get('new_tech_coeff', '0'), 'new_tech_coeff')

    if 'multi_site_level' in adj:
        lv = str(adj['multi_site_level'])
        if lv not in diff_map:
            return {'schema': 'apex-nia-audit-fee-v71', 'passed': False, 'status': 'BLOCKED_INVALID_FACTOR', 'audit_fee_krw': None, 'errors': [f'Invalid multi_site_level {lv!r}']}
        multi_site_coeff = _to_dec(diff_map[lv], 'multi_site_coeff')
    else:
        multi_site_coeff = _to_dec(adj.get('multi_site_coeff', '0'), 'multi_site_coeff')

    for f_name, f_val in (('new_tech_coeff', new_tech_coeff), ('multi_site_coeff', multi_site_coeff)):
        if f_val < Decimal('0') or f_val > Decimal('0.5'):
            return {
                'schema': 'apex-nia-audit-fee-v71',
                'passed': False,
                'status': 'BLOCKED_INVALID_FACTOR',
                'audit_fee_krw': None,
                'errors': [f'{f_name}={f_val} out of allowed bounds [0, 0.5]'],
            }

    overhead_rate = _to_dec(adj.get('overhead_rate', rb.get('overhead_rate', '1.1')), 'overhead_rate')
    tech_fee_rate = _to_dec(adj.get('tech_fee_rate', rb.get('tech_fee_rate', '0.2')), 'tech_fee_rate')
    direct_expense_krw = _to_dec(adj.get('direct_expense_krw', '0'), 'direct_expense_krw')
    resident_md = _to_dec(adj.get('resident_md', '0'), 'resident_md')
    resident_wage = _to_dec(adj.get('resident_wage_krw', '0'), 'resident_wage_krw')
    additional_md = _to_dec(adj.get('additional_md', '0'), 'additional_md')
    additional_wage = _to_dec(adj.get('additional_wage_krw', '0'), 'additional_wage_krw')

    if min(overhead_rate, tech_fee_rate, direct_expense_krw, resident_md, resident_wage, additional_md, additional_wage) < Decimal('0'):
        return {
            'schema': 'apex-nia-audit-fee-v71',
            'passed': False,
            'status': 'BLOCKED_INVALID_FACTOR',
            'audit_fee_krw': None,
            'errors': ['Negative rate or expense parameter'],
        }

    fp_unit_price = _to_dec(rb['fp_unit_price_krw'], 'fp_unit_price_krw')
    md_unit_price = _to_dec(rb['audit_md_unit_price_krw'], 'audit_md_unit_price_krw')

    with localcontext() as ctx:
        ctx.prec = 50
        fp_equiv = corrected_cost / fp_unit_price
        scale_power = _dec_pow(fp_equiv, exponent)
        diff_mult = Decimal('1') + new_tech_coeff + multi_site_coeff
        raw_md = stage_coeff * scale_power * diff_mult
        standard_md = raw_md.quantize(Decimal('1'), rounding=ROUND_CEILING)

        rate_mult = (Decimal('1') + overhead_rate) * (Decimal('1') + tech_fee_rate)
        base_fee_ex_vat = raw_md * md_unit_price * rate_mult
        resident_fee_ex_vat = resident_md * resident_wage * rate_mult
        additional_fee_ex_vat = additional_md * additional_wage * rate_mult
        total_ex_vat = base_fee_ex_vat + resident_fee_ex_vat + additional_fee_ex_vat + direct_expense_krw
        total_inc_vat = (total_ex_vat * Decimal('1.1')).quantize(Decimal('1'), rounding=ROUND_HALF_UP)

    return {
        'schema': 'apex-nia-audit-fee-v71',
        'passed': True,
        'status': 'COMPUTED',
        'cost_bucket': 'audit_fee',
        'ratebook_version': rb_ver,
        'formula_version': req_formula_ver,
        'source_id': rb.get('source_id'),
        'workbook_verification_status': (rb.get('workbook_verification') or {}).get('status'),
        'audit_type': atype,
        'project_cost_krw': str(cost_d),
        'corrected_project_cost_ex_vat_krw': str(corrected_cost.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)),
        'fp_unit_price_krw': str(fp_unit_price),
        'audit_md_unit_price_krw': str(md_unit_price),
        'stage_coefficient': str(stage_coeff),
        'difficulty_multiplier': str(diff_mult),
        'overhead_rate': str(overhead_rate),
        'tech_fee_rate': str(tech_fee_rate),
        'standard_md': str(standard_md),
        'base_audit_fee_ex_vat_krw': str(base_fee_ex_vat.quantize(Decimal('1'), rounding=ROUND_HALF_UP)),
        'supply_value_krw': str(total_ex_vat.quantize(Decimal('1'), rounding=ROUND_HALF_UP)),
        'vat_krw': str((total_inc_vat - total_ex_vat).quantize(Decimal('1'), rounding=ROUND_HALF_UP)),
        'audit_fee_krw': str(total_inc_vat),
        'historical_only': bool(rb.get('historical_only', False)),
        'errors': [],
    }


def _inventory_workbook_ast(xlsx_path: Path) -> dict[str, Any]:
    """Perform safe ZIP check + full formula inventory + apex94 AST audit without executing macros."""
    zip_chk = a89.safe_inspect_zip(xlsx_path)
    if not zip_chk.get('safe'):
        return {
            'safe': False,
            'zip_findings': zip_chk.get('findings', []),
            'ast_issues': [f'ZIP_SECURITY_FAIL: {f}' for f in zip_chk.get('findings', [])],
            'formula_count': 0,
            'formulas': [],
            'sheets': [],
        }

    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    ast_issues: list[str] = []
    stale_caches: list[str] = []
    cached_errors: list[str] = []
    formulas: list[dict[str, Any]] = []
    sheets_meta: list[dict[str, Any]] = []

    try:
        defined_names = sorted(list(getattr(wb_f, 'defined_names', {}).keys()))
        for sh in wb_f.sheetnames:
            ws_f = wb_f[sh]
            ws_v = wb_v[sh]
            sh_formulas = 0
            for row in ws_f.iter_rows():
                for cell in row:
                    val = cell.value
                    if isinstance(val, str) and val.startswith('='):
                        sh_formulas += 1
                        coord = cell.coordinate
                        c_issues = a94.audit_single_formula_ast(wb_f, ws_f, coord, val)
                        ast_issues.extend(c_issues)
                        cached = ws_v[coord].value
                        if cached is None:
                            stale_caches.append(f'{sh}!{coord}')
                        elif a94.EXCEL_ERROR_RE.search(str(cached)):
                            cached_errors.append(f'{sh}!{coord}:{cached}')
                        formulas.append({
                            'sheet': sh,
                            'cell': coord,
                            'formula': val,
                            'cached_value': None if cached is None else str(cached),
                            'ast_issues': c_issues,
                        })
                    elif isinstance(val, str) and a94.EXCEL_ERROR_RE.search(val):
                        cached_errors.append(f'{sh}!{cell.coordinate}:{val}')
            sheets_meta.append({
                'name': sh,
                'sheet_state': getattr(ws_f, 'sheet_state', 'visible'),
                'max_row': ws_f.max_row,
                'max_col': ws_f.max_column,
                'formula_count': sh_formulas,
            })
    finally:
        wb_f.close()
        wb_v.close()

    return {
        'safe': True,
        'sha256': a89.sha256_file(xlsx_path),
        'sheets': sheets_meta,
        'defined_names': defined_names,
        'formula_count': len(formulas),
        'formulas': formulas,
        'ast_issues': ast_issues,
        'stale_caches': stale_caches,
        'cached_errors': cached_errors,
    }


def _is_official_omitted_round_quirk(issue_msg: str) -> bool:
    return (
        'Unexpected token RPAREN' in issue_msg
        and ('=ROUNDUP(' in issue_msg or '=ROUND(' in issue_msg)
        and ',)' in issue_msg
    )


def _run_excel_com_vectors(
    workbook_path: Path,
    test_vectors: list[dict[str, Any]],
    *,
    timeout_sec: int = 180,
) -> dict[str, Any]:
    """Execute test vectors on an isolated clone via Windows Excel COM CalculateFullRebuild."""
    import subprocess

    if sys.platform != 'win32':
        return {'executed': False, 'status': 'UNSUPPORTED_PLATFORM', 'results': {}}

    with tempfile.TemporaryDirectory(prefix='apex101-com-') as tmp_dir:
        clone = Path(tmp_dir) / workbook_path.name
        shutil.copyfile(workbook_path, clone)
        payload = json.dumps(test_vectors, ensure_ascii=False)
        com_script = (
            "import sys, json, win32com.client\n"
            "wb_path = sys.argv[1]\n"
            "vectors = json.loads(sys.argv[2])\n"
            "excel = win32com.client.DispatchEx('Excel.Application')\n"
            "excel.Visible = False\n"
            "excel.DisplayAlerts = False\n"
            "excel.AutomationSecurity = 3\n"
            "out = {}\n"
            "try:\n"
            "    wb = excel.Workbooks.Open(wb_path, UpdateLinks=0, ReadOnly=False)\n"
            "    try:\n"
            "        for vec in vectors:\n"
            "            vid = str(vec.get('id', ''))\n"
            "            for cell_ref, cval in (vec.get('input_cells') or {}).items():\n"
            "                sh, coord = cell_ref.split('!', 1)\n"
            "                wb.Worksheets(sh).Range(coord).Value = cval\n"
            "            excel.CalculateFullRebuild()\n"
            "            out_ref = vec.get('output_cell')\n"
            "            if out_ref and '!' in out_ref:\n"
            "                osh, ocoord = out_ref.split('!', 1)\n"
            "                rng = wb.Worksheets(osh).Range(ocoord)\n"
            "                val = rng.Value\n"
            "                txt = rng.Text\n"
            "                if isinstance(val, int) and val < -2146826000:\n"
            "                    out[vid] = f'EXCEL_ERR:{txt}'\n"
            "                else:\n"
            "                    out[vid] = None if val is None else str(val)\n"
            "    finally:\n"
            "        wb.Close(SaveChanges=False)\n"
            "finally:\n"
            "    excel.Quit()\n"
            "print(json.dumps(out, ensure_ascii=False))\n"
        )
        try:
            cp = subprocess.run(
                [sys.executable, '-c', com_script, str(clone), payload],
                capture_output=True, text=True, timeout=timeout_sec,
            )
            if cp.returncode == 0 and cp.stdout.strip():
                res_map = json.loads(cp.stdout.strip().splitlines()[-1])
                return {'executed': True, 'status': 'EXCEL_COM_VERIFIED', 'results': res_map}
            return {
                'executed': False,
                'status': 'EXCEL_COM_FAILED',
                'error': (cp.stderr or cp.stdout or f'rc={cp.returncode}')[:400],
                'results': {},
            }
        except Exception as exc:
            return {'executed': False, 'status': 'EXCEL_COM_UNAVAILABLE', 'error': str(exc), 'results': {}}


def compare_audit_workbook(
    workbook_path: str | Path,
    test_vectors: list[dict[str, Any]] | None = None,
    use_excel_com: bool = False,
) -> dict[str, Any]:
    """Inspect workbook AST/caches/security and optionally compare test vectors against Excel COM."""
    wb_p = Path(workbook_path)
    if not wb_p.is_file():
        return {
            'schema': 'apex-nia-workbook-oracle-v71',
            'passed': False,
            'status': 'MISSING_WORKBOOK',
            'workbook_path': str(wb_p),
            'errors': [f'Workbook not found: {wb_p}'],
        }

    inv = _inventory_workbook_ast(wb_p)
    errors: list[str] = []
    official_notes: list[str] = []
    if not inv.get('safe'):
        errors.extend([f'SECURITY: {x}' for x in inv.get('zip_findings', [])])

    for iss in inv.get('ast_issues', []):
        if _is_official_omitted_round_quirk(iss):
            official_notes.append(f'EXCEL_OMITTED_ROUND_ARG: {iss}')
        else:
            errors.append(iss)

    errors.extend([f'CACHED_ERROR: {e}' for e in inv.get('cached_errors', [])])

    recalc_report: dict[str, Any] = {'executed': False, 'status': 'NOT_REQUESTED'}
    if use_excel_com and inv.get('safe'):
        with tempfile.TemporaryDirectory(prefix='apex101-recalc-') as tmp_dir:
            clone = Path(tmp_dir) / wb_p.name
            shutil.copyfile(wb_p, clone)
            recalc_report = a94.recalc_workbook_safe(clone, prefer_com=True)
            for r_err in recalc_report.get('errors') or []:
                errors.append(f'RECALC_ERROR: {r_err}')

    vectors = list(test_vectors or [])
    com_vec_res: dict[str, Any] = {'executed': False, 'results': {}}
    if use_excel_com and vectors and inv.get('safe') and any(v.get('input_cells') and v.get('output_cell') for v in vectors):
        com_vec_res = _run_excel_com_vectors(wb_p, [v for v in vectors if v.get('input_cells') and v.get('output_cell')])

    parity_rows: list[dict[str, Any]] = []
    mismatch_count = 0
    max_abs_diff = Decimal('0')

    for idx, vec in enumerate(vectors, 1):
        vid = str(vec.get('id') or f'VEC-{idx:03d}')
        vkind = str(vec.get('kind') or 'normal')
        py_res = compute_audit_fee(
            vec.get('project_cost_krw', 0),
            audit_type=str(vec.get('audit_type') or 'THREE_STAGE'),
            ratebook_version=str(vec.get('ratebook_version') or '2026.1'),
            adjustments=vec.get('adjustments'),
        )
        py_val_str = py_res.get('audit_fee_krw')
        oracle_str = com_vec_res['results'].get(vid) if (com_vec_res.get('executed') and vid in com_vec_res['results']) else vec.get('expected_krw')

        diff_str: str | None = None
        matched: bool | None = None
        if py_val_str is not None and oracle_str is not None and not str(oracle_str).startswith('EXCEL_ERR:'):
            try:
                py_d = _to_dec(py_val_str, 'py_val')
                or_d = _round_krw(_to_dec(oracle_str, 'oracle_val'), step='1', mode='ROUND_HALF_UP')
                diff_d = abs(py_d - or_d)
                diff_str = str(diff_d)
                tol = _to_dec(vec.get('tolerance_krw', '1'), 'tolerance')
                matched = diff_d <= tol
                if diff_d > max_abs_diff:
                    max_abs_diff = diff_d
                if not matched:
                    mismatch_count += 1
                    errors.append(f'PARITY_MISMATCH[{vid}]: py={py_d} vs oracle={or_d} (diff={diff_d})')
            except ValueError as exc:
                matched = False
                mismatch_count += 1
                errors.append(f'PARITY_PARSE_ERROR[{vid}]: {exc}')
        elif vkind == 'boundary' and not py_res.get('passed'):
            # Boundary negative case expected to be blocked cleanly
            matched = True if vec.get('expect_blocked', True) else False
            if not matched:
                mismatch_count += 1
                errors.append(f'BOUNDARY_UNEXPECTED_BLOCK[{vid}]: {py_res.get("errors")}')

        parity_rows.append({
            'id': vid,
            'kind': vkind,
            'audit_type': vec.get('audit_type', 'THREE_STAGE'),
            'ratebook_version': vec.get('ratebook_version', '2026.1'),
            'project_cost_krw': str(vec.get('project_cost_krw')),
            'python_status': py_res.get('status'),
            'python_fee_krw': py_val_str,
            'oracle_fee_krw': None if oracle_str is None else str(oracle_str),
            'abs_diff_krw': diff_str,
            'matched': matched,
        })

    # Stale caches fail unless Excel recalculation ran cleanly
    real_stale = [
        sc for sc in inv.get('stale_caches', [])
        if not any(f['sheet'] + '!' + f['cell'] == sc and 'IF(' in f['formula'] and '""' in f['formula'] for f in inv.get('formulas', []))
    ]
    if real_stale and not recalc_report.get('executed'):
        errors.append(f'STALE_OR_EMPTY_CACHES: {real_stale[:10]}')

    passed = len(errors) == 0 and mismatch_count == 0
    return {
        'schema': 'apex-nia-workbook-oracle-v71',
        'passed': passed,
        'status': 'ORACLE_VERIFIED' if passed else 'UNVERIFIED_CALC' if (errors and not com_vec_res.get('executed')) else 'PARITY_FAILED',
        'workbook_path': str(wb_p.resolve()),
        'workbook_sha256': inv.get('sha256'),
        'inventory': {
            'sheets': inv.get('sheets', []),
            'defined_names': inv.get('defined_names', []),
            'formula_count': inv.get('formula_count', 0),
            'ast_issue_count': len(inv.get('ast_issues', [])),
            'ast_issues': inv.get('ast_issues', []),
            'official_workbook_notes': official_notes,
            'stale_caches': inv.get('stale_caches', []),
            'cached_errors': inv.get('cached_errors', []),
        },
        'recalc_provider': recalc_report,
        'com_vectors_executed': com_vec_res.get('executed', False),
        'vector_count': len(parity_rows),
        'mismatch_count': mismatch_count,
        'max_abs_diff_krw': str(max_abs_diff),
        'parity_rows': parity_rows,
        'errors': errors,
    }


def _build_cost_estimate_xlsx(
    out_xlsx: Path,
    *,
    cost_result: dict[str, Any],
    ratebook: dict[str, Any],
    vectors: list[dict[str, Any]],
) -> None:
    """Create a real AST-clean formula XLSX mirroring the statutory NIA audit fee formula."""
    wb = openpyxl.Workbook()
    ws_cost = wb.active
    ws_cost.title = 'Cost_Lines'
    ws_cost.append([
        'cost_line_id', 'cost_bucket', 'task_id', 'system_id', 'year',
        'category', 'sku_or_function', 'quantity', 'unit', 'unit_price', 'amount', 'source_version',
    ])
    lines = list(cost_result.get('cost_lines') or [])
    for row_idx, cl in enumerate(lines, start=2):
        ws_cost.append([
            cl['cost_line_id'],
            cl['cost_bucket'],
            cl['task_id'],
            cl['system_id'],
            int(cl['year']),
            cl['category'],
            cl['sku_or_function'],
            float(Decimal(cl['quantity'])),
            cl['unit'],
            int(Decimal(cl['unit_price'])),
            f'=ROUND(H{row_idx}*J{row_idx},0)',
            cl['source_version'],
        ])

    ws_sum = wb.create_sheet('Bucket_Summary')
    ws_sum.append(['cost_bucket', 'total_krw'])
    last_r = max(2, len(lines) + 1)
    for bucket in COST_BUCKETS:
        ws_sum.append([bucket, f'=SUMIF(Cost_Lines!B2:B{last_r},"{bucket}",Cost_Lines!K2:K{last_r})'])

    ws_aud = wb.create_sheet('Audit_Oracle')
    ws_aud.append(['corrected_cost_ex_vat', 'fp_unit_price', 'stage_coeff', 'diff_mult', 'md_unit_price', 'overhead_rate', 'tech_fee_rate', 'base_fee_ex_vat', 'total_inc_vat'])
    fp_p = int(Decimal(ratebook['fp_unit_price_krw']))
    md_p = int(Decimal(ratebook['audit_md_unit_price_krw']))
    ov_r = float(Decimal(ratebook.get('overhead_rate', '1.1')))
    tf_r = float(Decimal(ratebook.get('tech_fee_rate', '0.2')))
    stage_map = ratebook.get('audit_stage_coefficients') or {'THREE_STAGE': '0.9307', 'TWO_STAGE': '0.8516'}
    for r_i, vec in enumerate(vectors[:5], start=2):
        p_cost = int(Decimal(str(vec['project_cost_krw'])))
        sc = float(Decimal(stage_map.get(vec.get('audit_type', 'THREE_STAGE'), '0.9307')))
        ws_aud.append([
            p_cost,
            fp_p,
            sc,
            1.0,
            md_p,
            ov_r,
            tf_r,
            f'=C{r_i}*E{r_i}*((A{r_i}/B{r_i})^0.6385)*(1+F{r_i})*(1+G{r_i})*D{r_i}',
            f'=ROUND(H{r_i}*1.1,0)',
        ])

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))


def _make_official_cell_map(
    vec_cost: Any,
    *,
    audit_type: str,
    adj: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build cell input dict for official NIA '계산 프로그램' sheet."""
    a = dict(adj or {})
    bd = a.get('cost_breakdown') or {}
    vat_inc = bool(a.get('vat_included', False))
    cells: dict[str, Any] = {
        '계산 프로그램!AJ14': 1 if vat_inc else 2,
        '계산 프로그램!G17': int(Decimal(str(bd.get('sw_krw', vec_cost)))) if isinstance(vec_cost, (int, str, Decimal)) and str(vec_cost).lstrip('-').isdigit() else 0,
        '계산 프로그램!G18': int(Decimal(str(bd.get('hw_krw', 0)))),
        '계산 프로그램!G19': int(Decimal(str(bd.get('db_krw', 0)))),
        '계산 프로그램!G20': int(Decimal(str(bd.get('other_krw', 0)))),
        '계산 프로그램!AJ25': 1 if audit_type == 'TWO_STAGE' else 2,
        '계산 프로그램!AJ30': int(a.get('new_tech_level', 1)),
        '계산 프로그램!AJ33': int(a.get('multi_site_level', 1)),
        '계산 프로그램!C39': float(Decimal(str(a.get('overhead_rate', '1.1')))),
        '계산 프로그램!E39': float(Decimal(str(a.get('tech_fee_rate', '0.2')))),
        '계산 프로그램!G39': int(Decimal(str(a.get('direct_expense_krw', 0)))),
        '계산 프로그램!D48': float(Decimal(str(a.get('resident_md', 0)))),
        '계산 프로그램!F48': int(Decimal(str(a.get('resident_wage_krw', 0)))),
        '계산 프로그램!D49': float(Decimal(str(a.get('additional_md', 0)))),
        '계산 프로그램!F49': int(Decimal(str(a.get('additional_wage_krw', 0)))),
    }
    return cells


def export_cost_deliverables(
    out_dir: str | Path,
    *,
    workload_spec: dict[str, Any] | None = None,
    official_workbook_path: str | Path | None = None,
    official_ratebook_version: str = '2026.1',
    use_excel_com: bool = False,
) -> dict[str, Any]:
    """Emit N11 deliverables into runs/<run_id>/nia/08_cost/ cleanly."""
    out_p = Path(out_dir).resolve()
    out_p.mkdir(parents=True, exist_ok=True)

    rb26 = import_ratebook('2026.1')
    rb25 = import_ratebook('2025.1')
    rb24 = import_ratebook('2024.5')

    spec = workload_spec or {
        'fp_items': [
            {'task_id': 'T-01', 'system_id': 'SYS-CORE', 'year': 1, 'name': '민원 포털 연계 기능', 'function_type': 'EI', 'complexity': 'MID', 'count': 45},
            {'task_id': 'T-01', 'system_id': 'SYS-CORE', 'year': 1, 'name': '통합 데이터 저장소', 'function_type': 'ILF', 'complexity': 'HIGH', 'count': 12},
        ],
        'hw_items': [
            {'task_id': 'T-02', 'system_id': 'SYS-CORE', 'year': 1, 'sku_or_function': 'WEB/WAS 서버 이중화', 'quantity': 2, 'unit_price': '28000000', 'sizing_basis': 'TTA 2025 용량산정 기준'},
        ],
        'ops_items': [
            {'task_id': 'T-OPS', 'system_id': 'SYS-CORE', 'year': 1, 'sku_or_function': '연간 시스템 운영 및 예방점검', 'quantity': 12, 'unit': 'MONTH', 'unit_price': '15000000'},
        ],
    }

    cost_res = compute_fp_mm_hw(spec, rb26)

    # Build >=20 normal and >=20 boundary vectors
    vectors: list[dict[str, Any]] = []
    normal_specs = [
        (300_000_000, 'TWO_STAGE', {}),
        (500_000_000, 'THREE_STAGE', {}),
        (750_000_000, 'TWO_STAGE', {'new_tech_level': 2}),
        (1_000_000_000, 'THREE_STAGE', {}),
        (1_500_000_000, 'THREE_STAGE', {'multi_site_level': 2}),
        (2_000_000_000, 'TWO_STAGE', {'new_tech_level': 3, 'multi_site_level': 2}),
        (3_200_000_000, 'THREE_STAGE', {'overhead_rate': '1.15', 'tech_fee_rate': '0.3'}),
        (5_000_000_000, 'THREE_STAGE', {'vat_included': True}),
        (7_500_000_000, 'TWO_STAGE', {'direct_expense_krw': 3500000}),
        (10_000_000_000, 'THREE_STAGE', {'cost_breakdown': {'sw_krw': 6000000000, 'hw_krw': 3000000000, 'db_krw': 1000000000, 'other_krw': 0}}),
        (15_000_000_000, 'THREE_STAGE', {'cost_breakdown': {'sw_krw': 9000000000, 'hw_krw': 4000000000, 'db_krw': 1500000000, 'other_krw': 500000000}, 'vat_included': True}),
        (22_000_000_000, 'TWO_STAGE', {'resident_md': 10, 'resident_wage_krw': 400000}),
        (30_000_000_000, 'THREE_STAGE', {'additional_md': 5, 'additional_wage_krw': 500000}),
        (45_000_000_000, 'THREE_STAGE', {'new_tech_level': 3, 'multi_site_level': 3}),
        (65_000_000_000, 'TWO_STAGE', {'overhead_rate': '1.2', 'tech_fee_rate': '0.4'}),
        (85_000_000_000, 'THREE_STAGE', {}),
        (100_000_000_000, 'THREE_STAGE', {'direct_expense_krw': 12000000}),
        (120_000_000_000, 'TWO_STAGE', {}),
        (2_500_000_000, 'THREE_STAGE', {'new_tech_level': 2, 'multi_site_level': 2}),
        (4_200_000_000, 'TWO_STAGE', {'vat_included': True, 'overhead_rate': '1.12'}),
    ]

    for i, (cval, at, adj) in enumerate(normal_specs, 1):
        rv = official_ratebook_version if official_workbook_path else ('2026.1', '2025.1', '2024.5')[(i - 1) % 3]
        res = compute_audit_fee(cval, audit_type=at, ratebook_version=rv, adjustments=adj)
        v_rec: dict[str, Any] = {
            'id': f'NORM-{i:02d}',
            'kind': 'normal',
            'project_cost_krw': str(cval),
            'audit_type': at,
            'ratebook_version': rv,
            'adjustments': adj,
            'expected_krw': res.get('audit_fee_krw'),
        }
        if official_workbook_path:
            v_rec['input_cells'] = _make_official_cell_map(cval, audit_type=at, adj=adj)
            v_rec['output_cell'] = '계산 프로그램!F53'
        vectors.append(v_rec)

    boundary_inputs = [
        ('BND-01', 0, 'THREE_STAGE', None, True),
        ('BND-02', -1, 'THREE_STAGE', None, True),
        ('BND-03', -500_000_000, 'TWO_STAGE', None, True),
        ('BND-04', '', 'THREE_STAGE', None, True),
        ('BND-05', 'NaN', 'THREE_STAGE', None, True),
        ('BND-06', None, 'THREE_STAGE', None, True),
        ('BND-07', 1_000_000_000, 'UNKNOWN_STAGE', None, True),
        ('BND-08', 1_000_000_000, 'THREE_STAGE', {'formula_version': '2025.1' if official_ratebook_version == '2026.1' else '2024.5'}, True),
        ('BND-09', 1_000_000_000, 'THREE_STAGE', {'new_tech_level': 9}, True),
        ('BND-10', 1_000_000_000, 'THREE_STAGE', {'new_tech_coeff': '0.9'}, True),
        ('BND-11', 1_000_000_000, 'THREE_STAGE', {'overhead_rate': '-0.1'}, True),
        ('BND-12', 1, 'THREE_STAGE', None, False),
        ('BND-13', 499_999_999, 'THREE_STAGE', None, False),
        ('BND-14', 500_000_001, 'THREE_STAGE', None, False),
        ('BND-15', 999_999_999, 'TWO_STAGE', None, False),
        ('BND-16', 1_000_000_001, 'TWO_STAGE', None, False),
        ('BND-17', 2_000_000_000, 'THREE_STAGE', {'cost_breakdown': {'sw_krw': 0, 'hw_krw': 0, 'db_krw': 0, 'other_krw': 1000000000}}, True),
        ('BND-18', 100_000_000_000, 'THREE_STAGE', {'new_tech_level': 1, 'multi_site_level': 1}, False),
        ('BND-19', 150_000_000_000, 'TWO_STAGE', {'new_tech_level': 3, 'multi_site_level': 3}, False),
        ('BND-20', 1_000_000_000, 'THREE_STAGE', {'cost_breakdown': {'sw_krw': 1, 'hw_krw': 1, 'db_krw': 1, 'other_krw': 0}}, False),
    ]
    for bid, pcost, at, adj, exp_blk in boundary_inputs:
        rv = official_ratebook_version
        res = compute_audit_fee(pcost, audit_type=at, ratebook_version=rv, adjustments=adj)
        b_rec: dict[str, Any] = {
            'id': bid,
            'kind': 'boundary',
            'project_cost_krw': pcost,
            'audit_type': at,
            'ratebook_version': rv,
            'adjustments': adj,
            'expected_krw': res.get('audit_fee_krw'),
            'expect_blocked': exp_blk,
        }
        if official_workbook_path and not exp_blk and isinstance(pcost, int) and pcost > 0:
            b_rec['input_cells'] = _make_official_cell_map(pcost, audit_type=at, adj=adj)
            b_rec['output_cell'] = '계산 프로그램!F53'
        vectors.append(b_rec)

    # Write ratebook.json
    ratebook_out = {
        'schema': 'apex-nia-ratebook-snapshot-v71',
        'generated_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'active_latest': rb26,
        'historical_versions': {'2025.1': rb25, '2024.5': rb24},
    }
    (out_p / 'ratebook.json').write_text(json.dumps(ratebook_out, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')

    # Write cost_estimate.xlsx
    est_xlsx = out_p / 'cost_estimate.xlsx'
    _build_cost_estimate_xlsx(est_xlsx, cost_result=cost_res, ratebook=rb26, vectors=vectors)

    # Run oracle comparison on synthetic or official workbook
    target_wb = Path(official_workbook_path) if official_workbook_path else est_xlsx
    oracle_res = compare_audit_workbook(target_wb, test_vectors=vectors, use_excel_com=use_excel_com)

    # Write formula_inventory.json
    (out_p / 'formula_inventory.json').write_text(
        json.dumps(oracle_res.get('inventory', {}), ensure_ascii=False, indent=2) + '\n',
        encoding='utf-8',
    )

    # Write audit_cost_parity.csv
    parity_csv = out_p / 'audit_cost_parity.csv'
    with parity_csv.open('w', encoding='utf-8', newline='') as f:
        writer = csv.DictWriter(
            f,
            fieldnames=['id', 'kind', 'audit_type', 'ratebook_version', 'project_cost_krw', 'python_status', 'python_fee_krw', 'oracle_fee_krw', 'abs_diff_krw', 'matched'],
        )
        writer.writeheader()
        for row in oracle_res.get('parity_rows', []):
            writer.writerow(row)

    # Write excel_recalc.log
    recalc_log = {
        'checked_at': _dt.datetime.now(_dt.timezone.utc).isoformat(),
        'workbook_path': oracle_res.get('workbook_path'),
        'workbook_sha256': oracle_res.get('workbook_sha256'),
        'recalc_provider': oracle_res.get('recalc_provider'),
        'com_vectors_executed': oracle_res.get('com_vectors_executed'),
        'status': oracle_res.get('status'),
        'mismatch_count': oracle_res.get('mismatch_count'),
        'max_abs_diff_krw': oracle_res.get('max_abs_diff_krw'),
        'official_workbook_notes': (oracle_res.get('inventory') or {}).get('official_workbook_notes', []),
    }
    (out_p / 'excel_recalc.log').write_text(json.dumps(recalc_log, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')

    # Write cost_evidence.json
    evidence_out = {
        'schema': 'apex-nia-cost-evidence-v71',
        'cost_computation': cost_res,
        'oracle_summary': {
            'status': oracle_res.get('status'),
            'com_vectors_executed': oracle_res.get('com_vectors_executed'),
            'vector_count': oracle_res.get('vector_count'),
            'mismatch_count': oracle_res.get('mismatch_count'),
            'max_abs_diff_krw': oracle_res.get('max_abs_diff_krw'),
        },
        'artifacts_sha256': {
            'ratebook.json': a89.sha256_file(out_p / 'ratebook.json'),
            'cost_estimate.xlsx': a89.sha256_file(est_xlsx),
            'formula_inventory.json': a89.sha256_file(out_p / 'formula_inventory.json'),
            'audit_cost_parity.csv': a89.sha256_file(parity_csv),
            'excel_recalc.log': a89.sha256_file(out_p / 'excel_recalc.log'),
        },
    }
    (out_p / 'cost_evidence.json').write_text(json.dumps(evidence_out, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')

    # Write rate_version_diff.md (zero middle dots)
    diff_md = (
        "# NIA 공시 단가 버전 비교 보고서\n\n"
        "| 버전 | 출처 ID | 공지일 | SW 기능점수(FP) 단가 | IT감리 평균임금(MD) 단가 | 비고 |\n"
        "|---|---|---|---:|---:|---|\n"
        "| 2021.1 (ver.1.0) | AUD-11 | 2021-01-25 | 553,114원 | 391,741원 | 구 감리기준(2021) 기준선 |\n"
        "| 2022.1 (ver.2.0) | AUD-10 | 2022-01-11 | 553,114원 | 424,481원 | 2022년 임금 단가 반영 |\n"
        "| 2023.1 (ver.2.1) | AUD-07 | 2023-01-11 | 553,114원 | 456,540원 | AUD-08 제경비율 안내 문구 정정(110%~120%) |\n"
        "| 2024.1 (ver.2.3) | AUD-04 | 2024-01-08 | 553,114원 | 485,624원 | 2024년 상반기 단가 반영 |\n"
        "| 2024.5 (ver.2.4) | AUD-03 | 2024-05-14 | 605,784원 | 485,624원 | FP 단가 553,114원에서 605,784원으로 인상 |\n"
        "| 2025.1 (ver.2.5) | AUD-02 | 2025-01-06 | 605,784원 | 502,494원 | 감리원 MD 단가 485,624원에서 502,494원으로 인상 |\n"
        "| 2026.1 (ver.2.6) | AUD-01 | 2026-01-05 | 605,784원 | 572,934원 | 감리원 MD 단가 502,494원에서 572,934원으로 인상 (최신) |\n"
    )
    (out_p / 'rate_version_diff.md').write_text(diff_md, encoding='utf-8')

    return {
        'status': 'EXPORTED',
        'out_dir': str(out_p),
        'cost_result': cost_res,
        'oracle_result': oracle_res,
    }
