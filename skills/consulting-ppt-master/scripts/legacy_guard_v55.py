"""CLI guard, not an OS sandbox. Imported low-level render functions remain reusable."""
import sys,json
from pathlib import Path

def guard():
    args=sys.argv
    if '--explicit-legacy' in args:
        i=args.index('--explicit-legacy')
        if i+1<len(args) and args[i+1] in ('CLASSIC','EDUCATION','PARTIAL','LAB'):
            mode=args[i+1];del args[i:i+2]
            print('LEGACY/INTERNAL ONLY:',mode,'; not a premium infographic delivery',file=sys.stderr);return
    if '--premium-custom-brief' in args:
        i=args.index('--premium-custom-brief')
        if i+1<len(args):
            from premium_v55 import preflight,load,require_fonts
            p=Path(args[i+1]).resolve();r=preflight(load(p),p.parent)
            if r['status']=='INTERNAL_BUILD_ALLOWED' and not require_fonts()['errors']:
                del args[i:i+2];print('PREMIUM CUSTOM INTERNAL ONLY: output audit and render/critique required',file=sys.stderr);return
            print(json.dumps(r,ensure_ascii=False),file=sys.stderr)
    raise SystemExit('BLOCKED: use premium_v55.py prepare/build/select; explicit legacy or preflight-bound custom only')
