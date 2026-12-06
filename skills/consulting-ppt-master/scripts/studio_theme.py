"""Validated color adapter for a local design-diversity tokens.json or normalized palette.
Does not execute imported prompts, download code, or override an approved brand.
"""
from __future__ import annotations
import re, json
from pathlib import Path
ROLES=('bg','ink','muted','line','accent','alt','soft','hot')
DEFAULT_CATALOG_PATH=Path(__file__).resolve().parent.parent/'references'/'design-profiles-catalog.json'
def hexcolor(v):
    if not isinstance(v,str) or not re.fullmatch(r'#?[0-9a-fA-F]{6}',v): raise ValueError(f'Invalid solid color {v!r}')
    return v.lstrip('#').upper()
def load_palette(path):
    obj=json.loads(Path(path).read_text(encoding='utf-8'))
    if all(k in obj for k in ROLES):return {k:hexcolor(obj[k]) for k in ROLES}
    c=obj['color'];a=c['accent'];a=a[0] if isinstance(a,list) else a
    return {k:hexcolor(v) for k,v in {'bg':c['bg'],'ink':c['text'],'muted':c['text_muted'],'line':c['grid'],'accent':a,'alt':c['neutral_data'],'soft':c['surface'],'hot':c.get('negative','#B54429')}.items()}
def load_profile_palette(profile_id: str, catalog_path: str | Path | None = None) -> dict[str, str]:
    """Load the 8 studio_theme ROLES for a design profile ID (D01..D72)."""
    path = Path(catalog_path) if catalog_path is not None else DEFAULT_CATALOG_PATH
    catalog = json.loads(path.read_text(encoding='utf-8'))
    target = str(profile_id).strip().upper()
    for profile in catalog.get('profiles', []):
        if str(profile.get('id', '')).strip().upper() == target:
            pal = profile.get('palette', {})
            return {
                'bg': hexcolor(pal['bg']),
                'ink': hexcolor(pal['ink']),
                'muted': hexcolor(pal['muted']),
                'line': hexcolor(pal['line']),
                'accent': hexcolor(pal['accent']),
                'alt': hexcolor(pal['accent_secondary']),
                'soft': hexcolor(pal['surface']),
                'hot': hexcolor(pal['highlight']),
            }
    raise KeyError(f'Unknown design profile ID: {profile_id!r}')
