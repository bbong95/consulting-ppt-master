"""G10 structural screening: evidence records and render/test linkage. Not an aesthetic judge."""
import argparse,json,sys,hashlib
from pathlib import Path

def audit(d,root):
 errors=[];missing=[]
 slides=d.get('slides',[]);n=d.get('slide_count',0)
 if not isinstance(n,int) or n<1 or sorted([s.get('slide',-1) for s in slides])!=list(range(1,n+1)):errors.append('missing/duplicate slide records')
 for s in slides:
  for k in ('source','layout','claim','visual_anchor'):
   if not str(s.get(k,'')).strip():errors.append(f"slide {s.get('slide')}: missing {k}")
  if s.get('fit_flags'):errors.append(f"slide {s.get('slide')}: unresolved fit estimates")
 for name in ['pptx','html','pdf']:
  a=d.get('artifacts',{}).get(name,{})
  try:
   rel=Path(a.get('path',''));p=(root/rel).resolve();p.relative_to(root.resolve())
   if rel.is_absolute() or not p.is_file() or hashlib.sha256(p.read_bytes()).hexdigest()!=a.get('sha256'):raise ValueError('invalid artifact')
  except (ValueError,TypeError,OSError):errors.append(name+' evidence missing/hash mismatch/outside root')
 for k in ['source_trace_review','semantic_relationship_review','image_label_anchor_review','independent_full_render_review','core_candidate_comparison','browser_execution','all_prior_gates']:
  if d.get('checks',{}).get(k)!='PASS':missing.append(k)
 return {'schema':'apex-semantic-v5.1','structure':'PASS' if not errors else 'FAIL','verdict':'RELEASE_ELIGIBLE' if not errors and not missing else 'BLOCKED','errors':errors,'unverified':missing,'limitation':'Records/fit and file hash checks do not establish aesthetic or semantic truth.'}
if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('evidence');p.add_argument('--output',required=True);a=p.parse_args();f=Path(a.evidence);r=audit(json.loads(f.read_text()),f.parent);Path(a.output).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(r);sys.exit(0 if r['verdict']=='RELEASE_ELIGIBLE' else 2)
