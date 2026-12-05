"""Explicit Excel workbook cell-to-chart binding, exact Decimal unit conversion,
8-type semantic chart selection, zero/negative/missing guards, and OOXML
Pretendard chart typography patching.

All data conversions use exact Decimal/Fraction arithmetic; unsupported cross-family
or ambiguous conversions raise UnitConversionError instead of approximating.
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import re
import shutil
import subprocess
import tempfile
import zipfile
from decimal import Decimal, InvalidOperation, localcontext
from fractions import Fraction
from pathlib import Path
from typing import Any

from defusedxml.ElementTree import fromstring as safe_fromstring
from lxml import etree as E

from apex56_charts import PALETTE
from apex56_integrity import DOTS, safe_zip, sha
from apex56_scene import render as render_scene
from apex_platform import find_libreoffice

__all__ = [
    'CHART_TYPES_8',
    'NATIVE_OOXML_TYPES',
    'VECTOR_TYPES',
    'WorkbookBindingError',
    'UnitConversionError',
    'ChartValidationError',
    'to_decimal',
    'convert_unit',
    'convert_series_units',
    'verify_unit_consistency',
    'cell_source_id',
    'extract_workbook_cells',
    'bind_workbook_cells_to_chart',
    'verify_workbook_chart_binding',
    'verify_pptx_chart_bindings',
    'choose_chart_for_relationship',
    'validate_chart_data',
    'patch_chart_typography',
    'patch_pptx_charts_typography',
    'render_8_chart_deck',
    'verify_8_chart_pdf_pretendard',
]

CHART_TYPES_8: tuple[str, ...] = (
    'bar',
    'line',
    'donut',
    'stacked_column',
    'waterfall',
    'dumbbell',
    'heatmap',
    'bump',
)
NATIVE_OOXML_TYPES: tuple[str, ...] = ('bar', 'line', 'donut', 'stacked_column')
VECTOR_TYPES: tuple[str, ...] = ('waterfall', 'dumbbell', 'heatmap', 'bump')
SHARE_NO_NEGATIVE_TYPES: frozenset[str] = frozenset(
    ('donut', 'doughnut', 'pie', 'stacked_column', 'stacked_bar', 'treemap')
)

C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

# Exact unit conversion families (base factor in exact Decimal).
# Note: '%' (rate) and '%p' (percentage-point delta) are kept in separate
# families so rate vs delta are never conflated, while both convert cleanly to/from 'bp'.
_UNIT_FAMILIES: dict[str, dict[str, Decimal]] = {
    'krw': {
        '원': Decimal('1'),
        '천원': Decimal('1000'),
        '백만원': Decimal('1000000'),
        '억원': Decimal('100000000'),
        '조원': Decimal('1000000000000'),
    },
    'percent_rate': {
        '%': Decimal('100'),
        'bp': Decimal('1'),
    },
    'percent_delta': {
        '%p': Decimal('100'),
        'bp': Decimal('1'),
    },
    'storage_si': {
        'KB': Decimal('1000'),
        'MB': Decimal('1000000'),
        'GB': Decimal('1000000000'),
        'TB': Decimal('1000000000000'),
    },
    'storage_iec': {
        'KiB': Decimal(1024),
        'MiB': Decimal(1024**2),
        'GiB': Decimal(1024**3),
        'TiB': Decimal(1024**4),
    },
    'time': {
        'ms': Decimal('1'),
        's': Decimal('1000'),
        'min': Decimal('60000'),
        'h': Decimal('3600000'),
    },
    'count_case': {'건': Decimal('1'), '천건': Decimal('1000'), '만건': Decimal('10000')},
    'count_person': {'명': Decimal('1'), '천명': Decimal('1000'), '만명': Decimal('10000')},
    'count_item': {'개': Decimal('1'), '천개': Decimal('1000'), '만개': Decimal('10000')},
    'count_unit': {'대': Decimal('1')},
    'count_round': {'회': Decimal('1')},
    'count_set': {'식': Decimal('1')},
    'count_kind': {'종': Decimal('1')},
    'count_sheet': {'장': Decimal('1')},
}


class WorkbookBindingError(ValueError):
    """Raised when workbook extraction, binding, or tamper verification fails."""


class UnitConversionError(ValueError):
    """Raised when unit conversion is unsupported, non-exact, or invalid."""


class ChartValidationError(ValueError):
    """Raised when chart structure, values, or semantics violate invariants."""


def _canonical_json(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def _is_nan_or_inf(value: Any) -> bool:
    if isinstance(value, float):
        return not math.isfinite(value)
    if isinstance(value, Decimal):
        return not value.is_finite()
    return False


def to_decimal(value: Any) -> Decimal:
    """Convert int/Decimal/str/finite-float to exact Decimal; reject bool, None, NaN, Inf."""
    if isinstance(value, bool) or value is None:
        raise ChartValidationError(f'missing or boolean value cannot be coerced to Decimal: {value!r}')
    if _is_nan_or_inf(value):
        raise ChartValidationError(f'non-finite numeric value rejected: {value!r}')
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    if isinstance(value, str):
        cleaned = value.strip().replace(',', '')
        if not cleaned:
            raise ChartValidationError('empty numeric string rejected')
        try:
            d = Decimal(cleaned)
        except InvalidOperation as exc:
            raise ChartValidationError(f'invalid numeric string: {value!r}') from exc
        if not d.is_finite():
            raise ChartValidationError(f'non-finite numeric string: {value!r}')
        return d
    raise ChartValidationError(f'unsupported numeric type: {type(value).__name__}')


def _clean_decimal(d: Decimal) -> Decimal:
    if d == 0:
        return Decimal('0')
    norm = d.normalize()
    # Avoid scientific notation like 1E+3 when integer representation is exact.
    sign, digits, exp = norm.as_tuple()
    if isinstance(exp, int) and exp > 0:
        return Decimal((sign, digits + (0,) * exp, 0))
    return norm


def _find_shared_family(from_unit: str, to_unit: str) -> dict[str, Decimal]:
    if not isinstance(from_unit, str) or not isinstance(to_unit, str):
        raise UnitConversionError('units must be strings')
    fu = from_unit.strip()
    tu = to_unit.strip()
    if not fu or not tu:
        raise UnitConversionError('empty unit string is unsupported')
    for table in _UNIT_FAMILIES.values():
        if fu in table and tu in table:
            return table
    raise UnitConversionError(f'unsupported unit conversion: {from_unit!r} -> {to_unit!r}')


def convert_unit(
    value: Any,
    from_unit: str,
    to_unit: str,
    *,
    exact_only: bool = False,
    precision: int = 28,
) -> Decimal:
    """Convert value between units in the same supported family using exact Decimal/Fraction math."""
    dec = to_decimal(value)
    fu = from_unit.strip() if isinstance(from_unit, str) else ''
    tu = to_unit.strip() if isinstance(to_unit, str) else ''
    table = _find_shared_family(fu, tu)
    if fu == tu:
        return _clean_decimal(dec)
    ratio = Fraction(table[fu]) / Fraction(table[tu])
    frac = Fraction(dec) * ratio
    # Check whether frac has a terminating base-10 expansion (denominator = 2^a * 5^b).
    den = frac.denominator
    while den % 2 == 0:
        den //= 2
    while den % 5 == 0:
        den //= 5
    if exact_only and den != 1:
        raise UnitConversionError(
            f'non-terminating exact decimal conversion for {value} {from_unit} -> {to_unit}'
        )
    with localcontext() as ctx:
        ctx.prec = max(28, precision)
        res = (dec * table[fu]) / table[tu]
    return _clean_decimal(res)


def convert_series_units(
    values: list[Any],
    from_unit: str,
    to_unit: str,
    *,
    allow_none: bool = False,
    exact_only: bool = False,
) -> list[Decimal | None]:
    """Convert a sequence of values, preserving 0 and optionally None (never fabricating 0)."""
    out: list[Decimal | None] = []
    for v in values:
        if v is None:
            if not allow_none:
                raise ChartValidationError('missing value (None) rejected without substituting 0')
            out.append(None)
        else:
            out.append(convert_unit(v, from_unit, to_unit, exact_only=exact_only))
    return out


def verify_unit_consistency(records: list[dict[str, Any]], expected_unit: str) -> dict[str, Any]:
    """Verify all records either share expected_unit or convert cleanly within the same family."""
    converted: list[dict[str, Any]] = []
    errors: list[str] = []
    for idx, rec in enumerate(records):
        unit = rec.get('unit')
        val = rec.get('value')
        if not isinstance(unit, str) or not unit.strip():
            errors.append(f'record[{idx}]: missing unit')
            continue
        if val is None or _is_nan_or_inf(val):
            errors.append(f'record[{idx}]: missing or non-finite value')
            continue
        try:
            cval = convert_unit(val, unit, expected_unit)
            converted.append({**rec, 'original_value': str(to_decimal(val)), 'original_unit': unit, 'value': cval, 'unit': expected_unit})
        except (UnitConversionError, ChartValidationError) as exc:
            errors.append(f'record[{idx}]: {exc}')
    return {
        'status': 'UNIT_CONSISTENT' if not errors else 'BLOCKED_UNIT_MISMATCH',
        'expected_unit': expected_unit,
        'records': converted,
        'errors': errors,
    }


def cell_source_id(workbook_ref: str, workbook_sha256: str, sheet: str, address: str) -> str:
    """Generate deterministic per-cell Source ID prefixed with SRC-CELL-."""
    payload = f'{workbook_ref}\0{workbook_sha256}\0{sheet}!{address.upper()}'
    digest = hashlib.sha256(payload.encode('utf-8')).hexdigest()[:20]
    return f'SRC-CELL-{digest}'


def _normalize_address(addr: str) -> str:
    cleaned = addr.replace('$', '').strip().upper()
    if not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,6}', cleaned):
        raise WorkbookBindingError(f'invalid cell address: {addr!r}')
    return cleaned


def _serialize_cell_value(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, Decimal)):
        return str(_clean_decimal(to_decimal(val)))
    if isinstance(val, float):
        if not math.isfinite(val):
            return None
        return str(_clean_decimal(Decimal(str(val))))
    return str(val)


def extract_workbook_cells(workbook_path: str | Path) -> dict[str, Any]:
    """Read-only extraction of all non-empty cells from an Excel workbook (.xlsx/.xlsm)."""
    import openpyxl

    path = Path(workbook_path).resolve()
    if not path.is_file():
        raise WorkbookBindingError(f'workbook not found: {path}')
    with safe_zip(path):
        pass
    file_hash = sha(path)
    cells: dict[tuple[str, str], dict[str, Any]] = {}

    wb_raw = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
    wb_val = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        sheets = list(wb_raw.sheetnames)
        for sname in sheets:
            ws_raw = wb_raw[sname]
            ws_val = wb_val[sname]
            if ws_raw.max_row and ws_raw.max_column and ws_raw.max_row * ws_raw.max_column > 2_000_000:
                raise WorkbookBindingError(f'worksheet bounding box too large: {sname}')
            for r_raw, r_val in zip(ws_raw.iter_rows(), ws_val.iter_rows()):
                for c_raw, c_val in zip(r_raw, r_val):
                    raw_v = c_raw.value
                    cached_v = c_val.value
                    if raw_v is None and cached_v is None:
                        continue
                    addr = _normalize_address(c_raw.coordinate)
                    is_formula = c_raw.data_type == 'f' or (isinstance(raw_v, str) and raw_v.startswith('='))
                    effective = cached_v if is_formula else raw_v
                    sid = cell_source_id(path.name, file_hash, sname, addr)
                    cells[(sname, addr)] = {
                        'source_id': sid,
                        'sheet': sname,
                        'address': addr,
                        'cell_type': c_raw.data_type,
                        'formula_present': is_formula,
                        'formula': str(raw_v) if is_formula else None,
                        'raw_value': _serialize_cell_value(raw_v),
                        'effective_value': _serialize_cell_value(effective),
                        'numeric': isinstance(effective, (int, float, Decimal)) and not isinstance(effective, bool) and not _is_nan_or_inf(effective),
                    }
    finally:
        wb_raw.close()
        wb_val.close()

    if sha(path) != file_hash:
        raise WorkbookBindingError('workbook changed during extraction')
    return {
        'workbook_path': str(path),
        'workbook_name': path.name,
        'workbook_sha256': file_hash,
        'sheets': sheets,
        'cells': cells,
    }


def _parse_cell_ref(ref: str | tuple[str, str], default_sheet: str) -> tuple[str, str]:
    if isinstance(ref, tuple) and len(ref) == 2:
        return str(ref[0]), _normalize_address(str(ref[1]))
    s = str(ref).strip()
    if '!' in s:
        sh, addr = s.rsplit('!', 1)
        sh = sh.strip("'")
        return sh, _normalize_address(addr)
    return default_sheet, _normalize_address(s)


def _chart_type_canonical(chart_type: str) -> str:
    t = str(chart_type or '').strip().lower()
    if t == 'doughnut':
        return 'donut'
    return t


def _to_json_number(val: Decimal) -> int | float:
    cleaned = _clean_decimal(val)
    if cleaned == cleaned.to_integral_value():
        return int(cleaned)
    return float(cleaned)


def validate_chart_data(chart: dict[str, Any], *, allow_missing_gap: bool = False) -> dict[str, Any]:
    """Validate 8-type chart payload: preserve 0 & allowed negatives, block invalid negatives & missing values."""
    if not isinstance(chart, dict):
        raise ChartValidationError('chart must be a dict')
    t = _chart_type_canonical(chart.get('type', ''))
    if t not in CHART_TYPES_8:
        raise ChartValidationError(f'unsupported chart type: {chart.get("type")!r}; expected one of {CHART_TYPES_8}')
    unit = chart.get('unit')
    if not isinstance(unit, str) or not unit.strip():
        raise ChartValidationError('explicit unit string required')
    source_ids = chart.get('source_ids')
    if not isinstance(source_ids, list) or not source_ids or not all(isinstance(x, str) and x.strip() for x in source_ids):
        raise ChartValidationError('non-empty source_ids required')
    cats = chart.get('categories')
    if not isinstance(cats, list) or not (1 <= len(cats) <= 100) or not all(isinstance(c, str) and c.strip() for c in cats):
        raise ChartValidationError('non-empty string categories required')
    if len(set(cats)) != len(cats):
        raise ChartValidationError('duplicate category names are not allowed')
    series = chart.get('series')
    if not isinstance(series, list) or not (1 <= len(series) <= 20):
        raise ChartValidationError('1..20 series required')

    if any(c in json.dumps(chart, ensure_ascii=False) for c in DOTS):
        raise ChartValidationError('prohibited middle dot in chart text or labels')

    if t == 'donut' and len(series) != 1:
        raise ChartValidationError('donut chart requires exactly 1 series')
    if t == 'waterfall':
        if len(series) != 1:
            raise ChartValidationError('waterfall chart requires exactly 1 series')
        if chart.get('waterfall_start_is_total') is not True:
            raise ChartValidationError('waterfall chart requires waterfall_start_is_total=True')
    if t == 'dumbbell' and len(series) != 2:
        raise ChartValidationError('dumbbell chart requires exactly 2 series')
    if t == 'bump' and len(cats) < 2:
        raise ChartValidationError('bump chart requires at least 2 categories (periods)')

    normalized_series: list[dict[str, Any]] = []
    for s in series:
        sname = s.get('name')
        vals = s.get('values')
        if not isinstance(sname, str) or not sname.strip():
            raise ChartValidationError('series name required')
        if not isinstance(vals, list) or len(vals) != len(cats):
            raise ChartValidationError(f'series {sname!r} length must match categories ({len(cats)})')
        cleaned_vals: list[int | float | None] = []
        for idx, v in enumerate(vals):
            if v is None or _is_nan_or_inf(v):
                if allow_missing_gap and t in ('line', 'heatmap') and v is None:
                    cleaned_vals.append(None)
                    continue
                raise ChartValidationError(
                    f'missing or non-finite value at {sname!r}[{idx}] ({v!r}); missing values cannot be fabricated as 0'
                )
            dec = to_decimal(v)
            if t in SHARE_NO_NEGATIVE_TYPES and dec < 0:
                raise ChartValidationError(
                    f'negative value {dec} invalid for {t} chart (composition/stacked shares cannot be negative)'
                )
            if t == 'bump':
                if dec != dec.to_integral_value() or not (1 <= int(dec) <= 20):
                    raise ChartValidationError(f'bump chart requires integer rank in 1..20, got {dec}')
            cleaned_vals.append(_to_json_number(dec))
        normalized_series.append({'name': sname, 'values': cleaned_vals})

    if t == 'donut':
        total = sum(v for v in normalized_series[0]['values'] if v is not None)
        if total <= 0:
            raise ChartValidationError('donut chart requires positive total > 0')

    out = {**chart, 'type': t, 'series': normalized_series}
    return out


def bind_workbook_cells_to_chart(
    workbook_path: str | Path,
    chart_type: str,
    title: str,
    unit: str,
    category_cells: list[str | tuple[str, str]],
    series_defs: list[dict[str, Any]],
    *,
    sheet: str | None = None,
    target_unit: str | None = None,
    waterfall_start_is_total: bool = False,
    allow_missing_gap: bool = False,
) -> dict[str, Any]:
    """Bind exact Excel workbook cells directly to a validated chart specification."""
    wb = extract_workbook_cells(workbook_path)
    default_sheet = sheet or wb['sheets'][0]
    if default_sheet not in wb['sheets']:
        raise WorkbookBindingError(f'sheet not found in workbook: {default_sheet}')

    cell_bindings: list[dict[str, Any]] = []
    source_ids: list[str] = []

    def take_cell(ref: str | tuple[str, str], role: str) -> dict[str, Any]:
        sh, addr = _parse_cell_ref(ref, default_sheet)
        cell = wb['cells'].get((sh, addr))
        if cell is None:
            raise WorkbookBindingError(f'missing/empty bound cell {sh}!{addr} for {role}')
        if cell['source_id'] not in source_ids:
            source_ids.append(cell['source_id'])
        return cell

    categories: list[str] = []
    for idx, cref in enumerate(category_cells):
        c = take_cell(cref, f'category[{idx}]')
        label = c['effective_value']
        if label is None or not str(label).strip():
            raise WorkbookBindingError(f'empty category label at {c["sheet"]}!{c["address"]}')
        categories.append(str(label))
        cell_bindings.append({
            'source_id': c['source_id'],
            'sheet': c['sheet'],
            'address': c['address'],
            'role': f'category[{idx}]',
            'raw_value': c['raw_value'],
            'effective_value': c['effective_value'],
            'bound_value': str(label),
            'formula_present': c['formula_present'],
            'formula': c['formula'],
        })

    out_unit = target_unit or unit
    series_out: list[dict[str, Any]] = []
    for s_idx, sdef in enumerate(series_defs):
        if 'name_cell' in sdef:
            nc = take_cell(sdef['name_cell'], f'series[{s_idx}].name')
            sname = str(nc['effective_value'] or '')
            cell_bindings.append({
                'source_id': nc['source_id'],
                'sheet': nc['sheet'],
                'address': nc['address'],
                'role': f'series[{s_idx}].name',
                'raw_value': nc['raw_value'],
                'effective_value': nc['effective_value'],
                'bound_value': sname,
                'formula_present': nc['formula_present'],
                'formula': nc['formula'],
            })
        else:
            sname = str(sdef.get('name', '')).strip()
        if not sname:
            raise WorkbookBindingError(f'series[{s_idx}] missing name')

        src_unit = sdef.get('unit', unit)
        refs = sdef.get('cells', [])
        if len(refs) != len(categories):
            raise WorkbookBindingError(f'series {sname!r} cell count ({len(refs)}) != categories ({len(categories)})')
        raw_decimals: list[Decimal | None] = []
        for c_idx, vref in enumerate(refs):
            sh, addr = _parse_cell_ref(vref, default_sheet)
            c = wb['cells'].get((sh, addr))
            if c is None:
                if allow_missing_gap and _chart_type_canonical(chart_type) in ('line', 'heatmap'):
                    raw_decimals.append(None)
                    continue
                raise WorkbookBindingError(f'missing cell {sh}!{addr} for {sname!r}[{c_idx}]; cannot fabricate 0')
            if c['source_id'] not in source_ids:
                source_ids.append(c['source_id'])
            eff = c['effective_value']
            if eff is None:
                if allow_missing_gap and _chart_type_canonical(chart_type) in ('line', 'heatmap'):
                    raw_decimals.append(None)
                    continue
                raise WorkbookBindingError(f'empty cell value at {sh}!{addr}; cannot fabricate 0')
            dec = to_decimal(eff)
            converted = convert_unit(dec, src_unit, out_unit) if src_unit != out_unit else _clean_decimal(dec)
            raw_decimals.append(converted)
            cell_bindings.append({
                'source_id': c['source_id'],
                'sheet': c['sheet'],
                'address': c['address'],
                'role': f'series[{s_idx}].value[{c_idx}]',
                'raw_value': c['raw_value'],
                'effective_value': c['effective_value'],
                'bound_value': str(converted),
                'source_unit': src_unit,
                'bound_unit': out_unit,
                'formula_present': c['formula_present'],
                'formula': c['formula'],
            })
        series_out.append({'name': sname, 'values': [None if x is None else _to_json_number(x) for x in raw_decimals]})

    chart_spec: dict[str, Any] = {
        'type': _chart_type_canonical(chart_type),
        'title': title,
        'unit': out_unit,
        'source_ids': source_ids,
        'categories': categories,
        'series': series_out,
    }
    if chart_spec['type'] == 'waterfall':
        chart_spec['waterfall_start_is_total'] = bool(waterfall_start_is_total)
    validated_chart = validate_chart_data(chart_spec, allow_missing_gap=allow_missing_gap)

    binding_body = {
        'schema': 'apex-workbook-chart-binding-v1',
        'workbook_path': wb['workbook_path'],
        'workbook_name': wb['workbook_name'],
        'workbook_sha256': wb['workbook_sha256'],
        'chart': validated_chart,
        'cell_bindings': cell_bindings,
    }
    binding_body['binding_sha256'] = hashlib.sha256(_canonical_json(binding_body).encode('utf-8')).hexdigest()
    return binding_body


def verify_workbook_chart_binding(workbook_path: str | Path, binding: dict[str, Any]) -> dict[str, Any]:
    """Verify workbook SHA-256 integrity and detect cell tamper or chart cache divergence."""
    errors: list[str] = []
    divergences: list[dict[str, Any]] = []
    wb = extract_workbook_cells(workbook_path)

    expected_sha = binding.get('workbook_sha256')
    tampered_sha = wb['workbook_sha256'] != expected_sha
    if tampered_sha:
        errors.append(f'workbook SHA-256 mismatch: expected {expected_sha}, got {wb["workbook_sha256"]}')

    chart = binding.get('chart', {})
    cats = chart.get('categories', [])
    series = chart.get('series', [])

    for b in binding.get('cell_bindings', []):
        key = (b['sheet'], b['address'])
        current = wb['cells'].get(key)
        if current is None:
            divergences.append({'sheet': b['sheet'], 'address': b['address'], 'reason': 'bound cell missing'})
            errors.append(f'bound cell missing: {b["sheet"]}!{b["address"]}')
            continue
        # Verify deterministic Source ID against expected workbook hash and current workbook hash.
        if not tampered_sha and current['source_id'] != b['source_id']:
            errors.append(f'Source ID mismatch at {b["sheet"]}!{b["address"]}')
        if current['effective_value'] != b['effective_value']:
            divergences.append({
                'sheet': b['sheet'],
                'address': b['address'],
                'expected': b['effective_value'],
                'actual': current['effective_value'],
                'reason': 'cell value changed in workbook',
            })
            errors.append(f'workbook cell changed at {b["sheet"]}!{b["address"]}: {b["effective_value"]} -> {current["effective_value"]}')
        # Also verify chart cache matches bound_value!
        role = b.get('role', '')
        m_cat = re.fullmatch(r'category\[(\d+)\]', role)
        m_val = re.fullmatch(r'series\[(\d+)\]\.value\[(\d+)\]', role)
        if m_cat:
            idx = int(m_cat.group(1))
            if idx >= len(cats) or str(cats[idx]) != str(b['bound_value']):
                divergences.append({'role': role, 'expected': b['bound_value'], 'actual': cats[idx] if idx < len(cats) else None, 'reason': 'chart category cache divergence'})
                errors.append(f'chart category cache divergence at {role}')
        elif m_val:
            si, ci = int(m_val.group(1)), int(m_val.group(2))
            actual_val = series[si]['values'][ci] if si < len(series) and ci < len(series[si]['values']) else None
            if actual_val is None or to_decimal(actual_val) != to_decimal(b['bound_value']):
                divergences.append({'role': role, 'expected': b['bound_value'], 'actual': actual_val, 'reason': 'chart series cache divergence'})
                errors.append(f'chart series cache divergence at {role}: bound={b["bound_value"]}, chart={actual_val}')

    status = 'WORKBOOK_TAMPERED' if tampered_sha else ('CACHE_DIVERGENCE' if divergences else ('BINDING_VERIFIED' if not errors else 'BLOCKED'))
    return {
        'status': status,
        'workbook_sha256': wb['workbook_sha256'],
        'expected_sha256': expected_sha,
        'divergences': divergences,
        'errors': errors,
    }


def _extract_chart_xml_cache(xml_bytes: bytes) -> dict[str, Any]:
    root = safe_fromstring(xml_bytes)
    categories: list[str] = []
    series: list[dict[str, Any]] = []
    for ser in root.iter(f'{{{C_NS}}}ser'):
        name_el = ser.find(f'./{{{C_NS}}}tx//{{{C_NS}}}strCache/{{{C_NS}}}pt/{{{C_NS}}}v')
        if name_el is None:
            name_el = ser.find(f'./{{{C_NS}}}tx/{{{C_NS}}}v')
        sname = name_el.text if name_el is not None and name_el.text is not None else ''
        if not categories:
            cat_pts = sorted(
                ser.findall(f'./{{{C_NS}}}cat//{{{C_NS}}}strCache/{{{C_NS}}}pt'),
                key=lambda el: int(el.get('idx', '0')),
            )
            categories = [(pt.findtext(f'{{{C_NS}}}v') or '') for pt in cat_pts]
        val_pts = sorted(
            ser.findall(f'./{{{C_NS}}}val//{{{C_NS}}}numCache/{{{C_NS}}}pt'),
            key=lambda el: int(el.get('idx', '0')),
        )
        vals = [(pt.findtext(f'{{{C_NS}}}v') or '') for pt in val_pts]
        series.append({'name': sname, 'values': vals})
    return {'categories': categories, 'series': series}


def verify_pptx_chart_bindings(
    pptx_path: str | Path,
    *,
    workbook_path: str | Path | None = None,
    bindings: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Verify PPTX embedded chart XML caches against embedded workbooks and optional source bindings."""
    from apex72_source_objects import office_objects

    pptx = Path(pptx_path).resolve()
    ledger = office_objects(pptx)
    cache_checks = [u['details'] for u in ledger['units'] if u['kind'] == 'office_chart_cache_check']
    errors: list[str] = []
    divergences: list[dict[str, Any]] = []

    for chk in cache_checks:
        if chk['status'] in ('MISMATCH', 'FORMULA_DIFFERENCE_REVIEW'):
            errors.append(f'{chk["chart_part"]}: embedded chart cache mismatch ({chk["status"]})')
            divergences.append(chk)

    chart_caches: dict[str, dict[str, Any]] = {}
    with safe_zip(pptx) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r'ppt/charts/chart\d+\.xml', name):
                chart_caches[name] = _extract_chart_xml_cache(z.read(name))

    if bindings:
        if workbook_path is not None:
            for idx, b in enumerate(bindings):
                res = verify_workbook_chart_binding(workbook_path, b)
                if res['errors']:
                    errors.extend(f'binding[{idx}]: {e}' for e in res['errors'])
                    divergences.extend(res['divergences'])
        chart_list = [chart_caches[k] for k in sorted(chart_caches, key=lambda name: int(re.search(r'(\d+)\.xml$', name).group(1)))]
        native_idx = 0
        for idx, b in enumerate(bindings):
            chart = b.get('chart', {})
            if chart.get('type') not in NATIVE_OOXML_TYPES:
                continue
            if native_idx >= len(chart_list):
                errors.append(f'binding[{idx}]: missing native PPTX chart XML')
                native_idx += 1
                continue
            xml_cache = chart_list[native_idx]
            native_idx += 1
            if xml_cache['categories'] != chart.get('categories', []):
                errors.append(f'binding[{idx}]: PPTX chart XML category cache divergence')
                divergences.append({'binding_index': idx, 'kind': 'category_cache', 'xml': xml_cache['categories'], 'bound': chart.get('categories')})
            for si, ser in enumerate(chart.get('series', [])):
                xml_vals = xml_cache['series'][si]['values'] if si < len(xml_cache['series']) else []
                if len(xml_vals) != len(ser['values']) or any(
                    to_decimal(xv) != to_decimal(bv) for xv, bv in zip(xml_vals, ser['values'])
                ):
                    errors.append(f'binding[{idx}].series[{si}]: PPTX chart XML numeric cache divergence')
                    divergences.append({'binding_index': idx, 'series': si, 'xml': xml_vals, 'bound': ser['values']})

    return {
        'status': 'CHART_BINDINGS_VERIFIED' if not errors else 'CACHE_DIVERGENCE',
        'pptx_sha256': sha(pptx),
        'native_chart_count': len(chart_caches),
        'embedded_cache_checks': len(cache_checks),
        'divergences': divergences,
        'errors': errors,
    }


def choose_chart_for_relationship(
    records: list[dict[str, Any]] | dict[str, Any],
    relation_hint: str | None = None,
) -> dict[str, Any]:
    """Automatically select the optimal chart among the 8 data-relationship types."""
    hint = (relation_hint or '').strip().lower()
    if isinstance(records, dict):
        series = records.get('series', [])
        categories = records.get('categories', [])
    else:
        categories = [str(r.get('category', r.get('label', f'Item {i}'))) for i, r in enumerate(records, 1)]
        # Infer series structure from list of record dicts.
        if records and 'series' in records[0] and isinstance(records[0]['series'], dict):
            snames = list(records[0]['series'].keys())
            series = [{'name': k, 'values': [r['series'][k] for r in records]} for k in snames]
        elif records and ('before' in records[0] and 'after' in records[0]):
            series = [
                {'name': 'Before', 'values': [r['before'] for r in records]},
                {'name': 'After', 'values': [r['after'] for r in records]},
            ]
        else:
            series = [{'name': 'Value', 'values': [r.get('value') for r in records]}]

    all_vals = [v for s in series for v in s.get('values', []) if v is not None]
    if not all_vals or any(_is_nan_or_inf(v) for v in all_vals):
        raise ChartValidationError('cannot choose chart for empty or non-finite values')
    has_negative = any(to_decimal(v) < 0 for v in all_vals)
    all_int_ranks = (
        len(categories) >= 2
        and len(series) >= 1
        and all(to_decimal(v) == to_decimal(v).to_integral_value() and 1 <= int(to_decimal(v)) <= 20 for v in all_vals)
    )

    chosen: str | None = None
    reason = ''
    rejected: list[str] = []

    if any(k in hint for k in ('bump', 'rank', 'ranking', '순위')):
        if not all_int_ranks:
            raise ChartValidationError('rank/bump chart requires integer rank values 1..20 and >=2 periods')
        chosen = 'bump'
        reason = 'rank transition across periods matches bump chart'
    elif any(k in hint for k in ('waterfall', 'bridge', '증감', '변동분', '차이분해')):
        chosen = 'waterfall'
        reason = 'cumulative bridge/delta breakdown matches waterfall chart'
    elif any(k in hint for k in ('dumbbell', 'gap', 'before_after', '전후', '격차')):
        if len(series) != 2:
            raise ChartValidationError('dumbbell chart requires exactly 2 comparison series (before/after)')
        chosen = 'dumbbell'
        reason = 'two-point gap/before-after comparison matches dumbbell chart'
    elif any(k in hint for k in ('heatmap', 'matrix', 'intensity', '밀도', '매트릭스', '분포표')):
        chosen = 'heatmap'
        reason = '2D intensity/matrix comparison matches heatmap chart'
    elif any(k in hint for k in ('stacked', '누적', '구성추이', 'part_to_whole_time')):
        if has_negative:
            raise ChartValidationError('stacked_column blocked: negative values invalid for stacked composition')
        chosen = 'stacked_column'
        reason = 'multi-category part-to-whole comparison matches stacked_column'
    elif any(k in hint for k in ('donut', 'share', 'composition', 'proportion', '비중', '구성비', '점유율')):
        if has_negative:
            raise ChartValidationError('donut blocked: negative values invalid for share/composition')
        if len(series) > 1 or len(categories) > 6:
            chosen = 'stacked_column'
            reason = 'multi-series or >6 categories composition fits stacked_column better than donut'
            rejected.append('donut: >1 series or >6 slices reduces readability')
        else:
            chosen = 'donut'
            reason = 'single-series non-negative share (<=6 slices) matches donut'
    elif any(k in hint for k in ('line', 'trend', 'time_series', 'timeseries', '추이', '시계열', '추세')):
        chosen = 'line'
        reason = 'temporal trend series matches line chart'
    elif any(k in hint for k in ('bar', 'compare', 'comparison', '비교', '항목')):
        chosen = 'bar'
        reason = 'categorical magnitude comparison matches bar chart'
    else:
        # Automatic structural fallback without explicit hint.
        if len(series) >= 3 and len(categories) >= 3:
            chosen = 'heatmap' if has_negative else 'stacked_column'
            reason = 'multi-series matrix/composition selected structurally'
        elif len(series) == 2:
            chosen = 'dumbbell'
            reason = 'two-series paired comparison selected structurally'
        elif has_negative:
            chosen = 'waterfall' if len(categories) >= 3 else 'bar'
            reason = 'negative values present; share/stacked excluded in favor of signed chart'
            rejected.append('donut/stacked_column: negative values disallowed')
        elif len(categories) <= 5 and all(to_decimal(v) >= 0 for v in all_vals) and sum(to_decimal(v) for v in all_vals) == Decimal('100'):
            chosen = 'donut'
            reason = 'non-negative 100%-sum single series matches donut'
        else:
            chosen = 'bar'
            reason = 'default categorical comparison matches bar chart'

    return {
        'chart_type': chosen,
        'native_ooxml': chosen in NATIVE_OOXML_TYPES,
        'reason': reason,
        'rejected_alternatives': rejected,
        'has_negative': has_negative,
    }


def _ensure_rpr_fonts(rpr: E._Element, typeface: str) -> None:
    for tag in ('latin', 'ea', 'cs'):
        q = f'{{{A_NS}}}{tag}'
        el = rpr.find(q)
        if el is None:
            el = E.SubElement(rpr, q)
        el.set('typeface', typeface)


def _ensure_txpr(
    parent: E._Element,
    typeface: str,
    *,
    sz: int = 1000,
    insert_before: tuple[str, ...] = (),
) -> E._Element:
    txpr = parent.find(f'{{{C_NS}}}txPr')
    if txpr is None:
        txpr = E.Element(f'{{{C_NS}}}txPr')
        if insert_before:
            idx = next(
                (i for i, ch in enumerate(parent) if ch.tag.rsplit('}', 1)[-1] in insert_before),
                None,
            )
            if idx is not None:
                parent.insert(idx, txpr)
            else:
                parent.append(txpr)
        else:
            parent.append(txpr)
    for req_tag in ('bodyPr', 'lstStyle'):
        if txpr.find(f'{{{A_NS}}}{req_tag}') is None:
            E.SubElement(txpr, f'{{{A_NS}}}{req_tag}')
    p = txpr.find(f'{{{A_NS}}}p')
    if p is None:
        p = E.SubElement(txpr, f'{{{A_NS}}}p')
    ppr = p.find(f'{{{A_NS}}}pPr')
    if ppr is None:
        ppr = E.Element(f'{{{A_NS}}}pPr')
        p.insert(0, ppr)
    defrpr = ppr.find(f'{{{A_NS}}}defRPr')
    if defrpr is None:
        defrpr = E.SubElement(ppr, f'{{{A_NS}}}defRPr')
        defrpr.set('sz', str(sz))
    _ensure_rpr_fonts(defrpr, typeface)
    for r in p.findall(f'{{{A_NS}}}r'):
        rpr = r.find(f'{{{A_NS}}}rPr')
        if rpr is None:
            rpr = E.Element(f'{{{A_NS}}}rPr')
            r.insert(0, rpr)
        _ensure_rpr_fonts(rpr, typeface)
    end_rpr = p.find(f'{{{A_NS}}}endParaRPr')
    if end_rpr is not None:
        _ensure_rpr_fonts(end_rpr, typeface)
    return txpr


def patch_chart_xml_element(root: E._Element, typeface: str = 'Pretendard') -> E._Element:
    """Explicitly write a:latin, a:ea, and a:cs typeface across all OOXML chart text scopes."""
    # 1. ChartSpace default text properties
    _ensure_txpr(root, typeface, sz=1000, insert_before=('externalData', 'printSettings', 'userShapes', 'extLst'))
    # 2. Chart title & axis titles
    for title in root.findall(f'.//{{{C_NS}}}title'):
        for r in title.findall(f'.//{{{A_NS}}}r'):
            rpr = r.find(f'{{{A_NS}}}rPr')
            if rpr is None:
                rpr = E.Element(f'{{{A_NS}}}rPr')
                r.insert(0, rpr)
            _ensure_rpr_fonts(rpr, typeface)
        for p in title.findall(f'.//{{{A_NS}}}p'):
            ppr = p.find(f'{{{A_NS}}}pPr')
            if ppr is None:
                ppr = E.Element(f'{{{A_NS}}}pPr')
                p.insert(0, ppr)
            defrpr = ppr.find(f'{{{A_NS}}}defRPr')
            if defrpr is None:
                defrpr = E.SubElement(ppr, f'{{{A_NS}}}defRPr')
            _ensure_rpr_fonts(defrpr, typeface)
            end_rpr = p.find(f'{{{A_NS}}}endParaRPr')
            if end_rpr is not None:
                _ensure_rpr_fonts(end_rpr, typeface)
    # 3. Category / Value / Date / Series axes
    for ax_tag in ('catAx', 'valAx', 'dateAx', 'serAx'):
        for ax in root.findall(f'.//{{{C_NS}}}{ax_tag}'):
            _ensure_txpr(
                ax,
                typeface,
                sz=1000,
                insert_before=('crossAx', 'crosses', 'crossesAt', 'auto', 'lblAlgn', 'lblOffset', 'extLst'),
            )
    # 4. Legend
    for leg in root.findall(f'.//{{{C_NS}}}legend'):
        _ensure_txpr(leg, typeface, sz=1000, insert_before=('overlay', 'extLst'))
    # 5. Data labels (group & individual)
    for dl in root.findall(f'.//{{{C_NS}}}dLbls'):
        _ensure_txpr(
            dl,
            typeface,
            sz=900,
            insert_before=(
                'dLblPos', 'showLegendKey', 'showVal', 'showCatName',
                'showSerName', 'showPercent', 'showBubbleSize', 'separator',
                'showLeaderLines', 'extLst',
            ),
        )
    for dl in root.findall(f'.//{{{C_NS}}}dLbl'):
        _ensure_txpr(
            dl,
            typeface,
            sz=900,
            insert_before=('dLblPos', 'showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'extLst'),
        )
    return root


def patch_chart_typography(chart_or_part: Any, typeface: str = 'Pretendard') -> None:
    """Patch a python-pptx Chart object or lxml chartSpace element with explicit a:latin/a:ea/a:cs."""
    if hasattr(chart_or_part, '_element'):
        patch_chart_xml_element(chart_or_part._element, typeface=typeface)
    elif isinstance(chart_or_part, E._Element):
        patch_chart_xml_element(chart_or_part, typeface=typeface)
    else:
        raise TypeError('expected python-pptx Chart or lxml Element')


def patch_pptx_charts_typography(
    pptx_path: str | Path,
    out_path: str | Path | None = None,
    typeface: str = 'Pretendard',
) -> dict[str, Any]:
    """Patch all ppt/charts/chart*.xml parts inside a PPTX archive cleanly."""
    src = Path(pptx_path).resolve()
    dst = Path(out_path).resolve() if out_path else src
    patched_parts: list[str] = []

    with tempfile.NamedTemporaryFile(prefix='.apex74-patch-', suffix='.pptx', dir=dst.parent, delete=False) as tf:
        tmp = Path(tf.name)
    try:
        with safe_zip(src) as zin, zipfile.ZipFile(tmp, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
            parser = E.XMLParser(resolve_entities=False, load_dtd=False, no_network=True, remove_blank_text=False)
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if re.fullmatch(r'ppt/charts/chart\d+\.xml', info.filename):
                    root = E.fromstring(raw, parser=parser)
                    patch_chart_xml_element(root, typeface=typeface)
                    raw = E.tostring(root, encoding='UTF-8', xml_declaration=True)
                    patched_parts.append(info.filename)
                zout.writestr(info, raw)
        shutil.move(str(tmp), str(dst))
    finally:
        tmp.unlink(missing_ok=True)
    return {'pptx_path': str(dst), 'typeface': typeface, 'patched_charts': patched_parts, 'sha256': sha(dst)}


def render_8_chart_deck(
    charts: list[dict[str, Any]],
    out_dir: str | Path,
    *,
    typeface: str = 'Pretendard',
) -> dict[str, Any]:
    """Render all 8 chart types to PPTX (native OOXML for 4 types + vector for 4 types) with Pretendard."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.util import Inches, Pt
    from pptx.oxml.xmlchemy import OxmlElement

    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    validated = [validate_chart_data(c) for c in charts]

    prs = Presentation()
    prs.slide_width = Inches(1280 / 96)
    prs.slide_height = Inches(720 / 96)

    native_map = {
        'bar': XL_CHART_TYPE.BAR_CLUSTERED,
        'line': XL_CHART_TYPE.LINE_MARKERS,
        'donut': XL_CHART_TYPE.DOUGHNUT,
        'stacked_column': XL_CHART_TYPE.COLUMN_STACKED,
    }

    for idx, c in enumerate(validated, 1):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        title_box = sl.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(11.8), Inches(0.6))
        p = title_box.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = c.get('title', f'차트 {idx}: {c["type"]}')
        run.font.name = typeface
        run.font.size = Pt(20)
        run.font.bold = True
        rp = run._r.get_or_add_rPr()
        for tag in ('a:ea', 'a:cs'):
            el = OxmlElement(tag)
            el.set('typeface', typeface)
            rp.append(el)

        t = c['type']
        if t in native_map:
            cd = CategoryChartData()
            cd.categories = c['categories']
            for s in c['series']:
                cd.add_series(s['name'], s['values'])
            ch = sl.shapes.add_chart(
                native_map[t], Inches(0.6), Inches(1.0), Inches(11.6), Inches(5.9), cd
            ).chart
            ch.has_title = True
            ch.chart_title.text_frame.text = f'{c.get("title", t)} ({c["unit"]})'
            ch.has_legend = len(c['series']) > 1 or t == 'donut'
            if ch.has_legend:
                ch.legend.position = XL_LEGEND_POSITION.TOP
            if t != 'donut':
                try:
                    ch.value_axis.has_title = True
                    ch.value_axis.axis_title.text_frame.text = c['unit']
                    ch.category_axis.has_title = True
                    ch.category_axis.axis_title.text_frame.text = '구분'
                except (AttributeError, ValueError):
                    pass
            for s_i, ser in enumerate(ch.series):
                try:
                    ser.format.fill.solid()
                    ser.format.fill.fore_color.rgb = RGBColor.from_string(PALETTE[s_i % len(PALETTE)][1:])
                    ser.format.line.color.rgb = RGBColor.from_string(PALETTE[s_i % len(PALETTE)][1:])
                    if t == 'donut':
                        for p_i, pt in enumerate(ser.points):
                            pt.format.fill.solid()
                            pt.format.fill.fore_color.rgb = RGBColor.from_string(PALETTE[p_i % len(PALETTE)][1:])
                except (AttributeError, ValueError):
                    pass
            try:
                ch.plots[0].has_data_labels = True
            except (AttributeError, ValueError):
                pass
            patch_chart_typography(ch, typeface=typeface)
        else:
            # Render vector chart via apex56_scene primitives (every text gets a:latin, a:ea, a:cs = typeface)
            from apex56_scene import chart_primitives, font_text, fill_line, ppt_box, suppress_theme_effects
            from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

            elem = {
                'id': f'chart-{idx}',
                'type': 'chart',
                'layer': 'semantic',
                'box': [60.0, 100.0, 1140.0, 560.0],
                'chart': c,
                'editability': 'vector',
            }
            for m in chart_primitives(elem):
                mt = m['type']
                sh = None
                if mt == 'text':
                    sh = sl.shapes.add_textbox(*ppt_box(m['box']))
                    font_text(sh, m, typeface)
                elif mt in ('rect', 'ellipse'):
                    sh = sl.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE if mt == 'rect' else MSO_SHAPE.OVAL,
                        *ppt_box(m['box']),
                    )
                    fill_line(sh, m)
                elif mt == 'line':
                    sh = sl.shapes.add_connector(
                        MSO_CONNECTOR.STRAIGHT,
                        *ppt_box([m['x1'], m['y1'], m['x2'], m['y2']]),
                    )
                    sh.line.color.rgb = RGBColor.from_string(m.get('color', '#617B8A').lstrip('#'))
                    sh.line.width = Pt(m.get('width', 1.2))
                elif mt == 'polygon':
                    pts = [(Inches(px / 96), Inches(py / 96)) for px, py in m['points']]
                    fb = sl.shapes.build_freeform(*pts[0])
                    fb.add_line_segments(pts[1:], close=True)
                    sh = fb.convert_to_shape()
                    fill_line(sh, m)
                if sh is not None:
                    suppress_theme_effects(sh)

    pptx_path = out / 'charts_8types.pptx'
    prs.save(pptx_path)
    return {
        'pptx_path': str(pptx_path),
        'pptx_sha256': sha(pptx_path),
        'slide_count': len(validated),
        'chart_types': [c['type'] for c in validated],
    }


def verify_8_chart_pdf_pretendard(
    charts: list[dict[str, Any]],
    out_dir: str | Path,
    *,
    typeface: str = 'Pretendard',
) -> dict[str, Any]:
    """Render 8 chart types to PPTX -> LibreOffice PDF and verify Pretendard (zero Noto Sans CJK) on every page."""
    import fitz

    lo = find_libreoffice()
    if not lo:
        raise RuntimeError('LibreOffice not installed')
    out = Path(out_dir).resolve()
    rendered = render_8_chart_deck(charts, out, typeface=typeface)
    pptx_path = Path(rendered['pptx_path'])
    pdf_path = out / 'charts_8types.pdf'
    prof = out / 'lo_profile'
    prof.mkdir(parents=True, exist_ok=True)
    proc = subprocess.run(
        [lo, f'-env:UserInstallation={prof.as_uri()}', '--headless', '--convert-to', 'pdf', '--outdir', str(out), str(pptx_path)],
        capture_output=True,
        text=True,
        timeout=180,
    )
    if proc.returncode != 0 or not pdf_path.is_file():
        raise RuntimeError(f'LibreOffice PDF render failed: {proc.stderr[-1000:]}')

    pages: list[dict[str, Any]] = []
    errors: list[str] = []
    with fitz.open(pdf_path) as doc:
        if len(doc) != len(charts):
            errors.append(f'PDF page count {len(doc)} != {len(charts)}')
        for i, (page, chart) in enumerate(zip(doc, charts), 1):
            trace_fonts = sorted({t.get('font', '') for t in page.get_texttrace() if t.get('font')})
            embedded_fonts = sorted({re.sub(r'^[A-Z]{6}\+', '', x[3]) for x in page.get_fonts()})
            bad_trace = [f for f in trace_fonts if not f.startswith(typeface)]
            bad_embed = [f for f in embedded_fonts if not f.startswith(typeface)]
            if not trace_fonts or bad_trace or bad_embed:
                errors.append(
                    f'Page {i} ({chart["type"]}): unexpected font trace={trace_fonts}, embedded={embedded_fonts}'
                )
            pages.append({
                'page': i,
                'chart_type': chart['type'],
                'trace_fonts': trace_fonts,
                'embedded_fonts': embedded_fonts,
                'pass': bool(trace_fonts) and not bad_trace and not bad_embed,
            })
    return {
        'status': 'PRETENDARD_8CHART_PDF_PASS' if not errors else 'BLOCKED_FONT_FALLBACK',
        'pptx_path': str(pptx_path),
        'pdf_path': str(pdf_path),
        'pdf_sha256': sha(pdf_path),
        'pages': pages,
        'errors': errors,
    }
