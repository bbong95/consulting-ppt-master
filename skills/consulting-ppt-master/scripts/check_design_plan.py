#!/usr/bin/env python3
"""Validate a CSV design plan. Heuristic warnings, not a visual quality verdict."""
from pathlib import Path
import argparse,csv,json
ROOT=Path(__file__).resolve().parent.parent
P={r['id'] for r in json.loads((ROOT/'references/visual-patterns.json').read_text())['patterns']}; D={r['id'] for r in json.loads((ROOT/'references/elite-design-profiles.json').read_text())['profiles']}; L={f'8-{n:02}' for n in range(1,22)}
def check(rows):
    issues=[]; seen=set()
    def warn(i,code,msg,severity='warning'): issues.append({'slide_id':i,'code':code,'message':msg,'severity':severity})
    for j,r in enumerate(rows):
        i=r.get('slide_id','');
        if not i or i in seen: warn(i,'DUP_ID','missing or duplicate slide_id','error')
        seen.add(i)
        for key,opts in [('pattern',P),('profile',D),('primary_layout',L)]:
            if r.get(key) not in opts: warn(i,'INVALID_'+key.upper(),'unrecognized ID','error')
        for k in ['hero','composition','source_refs']:
            if not r.get(k,'').strip(): warn(i,'MISSING_'+k.upper(),f'{k} not recorded','error')
        target=3 if r.get('signature','').lower() in ('true','yes','1','y') else 2
        try: n=int(r.get('candidate_count','0'))
        except ValueError: n=0
        if n<target: warn(i,'CANDIDATE_COUNT',f'{n} < {target}; actual candidates must be logged')
        if j>=2:
            for k in ['pattern','composition']:
                if r.get(k) and all(q.get(k)==r.get(k) for q in rows[j-2:j]) and not r.get('repeat_exception','').strip(): warn(i,'REPEAT_'+k.upper(),'3 consecutive identical values; inspect full deck or document intentional comparison')
        if not r.get('render_path','').strip(): warn(i,'NO_RENDER_PATH','render evidence not recorded')
    return {'slides':len(rows),'issues':issues,'scope':'design-plan metadata only; no visual or content pass'}
if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('plan',type=Path); ap.add_argument('--output',type=Path); a=ap.parse_args()
    with a.plan.open(encoding='utf-8-sig',newline='') as f: result=check(list(csv.DictReader(f)))
    t=json.dumps(result,ensure_ascii=False,indent=2); print(t)
    if a.output: a.output.write_text(t+'\n',encoding='utf-8')
    raise SystemExit(1 if any(x['severity']=='error' for x in result['issues']) else 0)
