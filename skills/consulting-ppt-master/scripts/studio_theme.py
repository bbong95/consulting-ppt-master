"""Validated color adapter for a local design-diversity tokens.json or normalized palette.
Does not execute imported prompts, download code, or override an approved brand.
"""
import re, json
from pathlib import Path
ROLES=('bg','ink','muted','line','accent','alt','soft','hot')
def hexcolor(v):
    if not isinstance(v,str) or not re.fullmatch(r'#?[0-9a-fA-F]{6}',v): raise ValueError(f'Invalid solid color {v!r}')
    return v.lstrip('#').upper()
def load_palette(path):
    obj=json.loads(Path(path).read_text(encoding='utf-8'))
    if all(k in obj for k in ROLES):return {k:hexcolor(obj[k]) for k in ROLES}
    c=obj['color'];a=c['accent'];a=a[0] if isinstance(a,list) else a
    return {k:hexcolor(v) for k,v in {'bg':c['bg'],'ink':c['text'],'muted':c['text_muted'],'line':c['grid'],'accent':a,'alt':c['neutral_data'],'soft':c['surface'],'hot':c.get('negative','#B54429')}.items()}
