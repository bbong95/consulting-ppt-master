"""Pretendard local font resolution and weight contract; no downloads or silent fallback in premium mode."""
import os,re,hashlib,functools
from pathlib import Path
from fontTools.ttLib import TTFont
from PIL import ImageFont
WEIGHTS={100:'Thin',300:'Light',400:'Regular',500:'Medium',600:'SemiBold',700:'Bold',900:'Black'}
ROLE_WEIGHTS={'hero':900,'title':700,'section':600,'label':500,'body':400,'source':300,'display_accent':100}
FAMILIES=('Pretendard','Pretendard JP')

def language(text,default='ko'):
    # Kanji alone cannot determine language. Explicit per-element locale overrides this heuristic.
    return 'ja' if re.search(r'[\u3040-\u30ff]',text) else default

def weight_for(size,bold=False,role=None):
    if role in ROLE_WEIGHTS:return ROLE_WEIGHTS[role]
    return 900 if bold and size>=42 else 700 if bold and size>=26 else 600 if bold and size>=19 else 500 if bold else 300 if size<=11 else 400

@functools.lru_cache(maxsize=4)
def inventory(directory):
    root=Path(directory);found={};issues=[]
    if not root.is_dir():return found,['APEX_PRETENDARD_DIR must name a local directory with official static fonts']
    for p in sorted(root.rglob('*')):
        if p.suffix.lower() not in ('.ttf','.otf'):continue
        try:
            with TTFont(p,lazy=True) as f:
                n=f['name']; family=n.getDebugName(16) or n.getDebugName(1) or ''; full=n.getDebugName(4) or ''; ps=n.getDebugName(6) or '';weight=int(f['OS/2'].usWeightClass);cmap=f.getBestCmap() or {}
                if family not in FAMILIES or weight not in WEIGHTS or 'fvar' in f:continue
                probe='가나다ABC123' if family=='Pretendard' else '日本語あいうABC123'
                if not all(ord(ch) in cmap for ch in probe):continue
                key=(family,weight)
                if key in found:continue
                found[key]={'path':str(p),'family':family,'office_face':n.getDebugName(1) or full,'full_name':full,'postscript':ps,'weight':weight,'sha256':hashlib.sha256(p.read_bytes()).hexdigest()}
        except Exception:continue
    for fam in FAMILIES:
        for w in WEIGHTS:
            if (fam,w) not in found:issues.append(f'missing actual static face: {fam} {WEIGHTS[w]} ({w})')
    return found,issues

def preflight_fonts(directory=None):
    directory=directory or os.environ.get('APEX_PRETENDARD_DIR','');a,issues=inventory(str(Path(directory).resolve()) if directory else '/__apex_fonts_missing__')
    return {'status':'FONT_FILES_PASS' if not issues else 'BLOCKED_FONT_FILES','faces':list(a.values()),'errors':issues,'note':'Font metadata and sample glyph coverage checked. Actual OS installation, PDF embedding, and browser font rendering require separate verification. Font binaries are not bundled.'}

def face(text,size,bold=False,role=None,lang=None):
    if not os.environ.get('APEX_PREMIUM_FONT'):return None
    inv,issues=inventory(str(Path(os.environ.get('APEX_PRETENDARD_DIR','/__apex_fonts_missing__')).resolve()))
    if issues:raise ValueError('; '.join(issues))
    fam='Pretendard JP' if (lang or language(text,os.environ.get('APEX_LOCALE','ko')))=='ja' else 'Pretendard';w=weight_for(size,bold,role)
    v=inv[(fam,w)]
    with TTFont(v['path'],lazy=True) as f:
        cmap=f.getBestCmap() or {};missing=[c for c in set(text) if not c.isspace() and ord(c) not in cmap]
    if missing:raise ValueError(f'{fam} missing glyphs: {missing[:8]}')
    return v

def css_local(directory=None):
    r=preflight_fonts(directory)
    if r['errors']:raise ValueError('; '.join(r['errors']))
    import json
    return '\n'.join('@font-face{font-family:'+json.dumps(x['family'])+';font-weight:'+str(x['weight'])+';src:local('+json.dumps(x['full_name'])+'),local('+json.dumps(x['postscript'])+');font-display:block;}' for x in r['faces'])
