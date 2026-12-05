#!/usr/bin/env python3
"""Image asset evidence gate. Byte integrity and declared use; not independent model authentication."""
import argparse, hashlib, json, base64, re
from pathlib import Path
from PIL import Image
from release_gate_v41 import read_pptx,sha

def evaluate(m,root):
 errors=[]
 def need(ok,msg):
  if not ok: errors.append(msg)
 def file(obj,label):
  try:
   p=(root/obj['path']).resolve();p.relative_to(root.resolve());need(p.is_file() and sha(p)==obj['sha256'],label+' hash mismatch');return p if p.is_file() else None
  except Exception:errors.append(label+' missing/invalid path');return None
 need(m.get('schema')=='apex-image-v4.2','invalid schema')
 ppt=file(m.get('pptx',{}),'pptx');html=file(m.get('html',{}),'html') if m.get('html_required',True) else None
 try: pinfo=read_pptx(ppt) if ppt else None
 except Exception: pinfo=None;errors.append('PPTX unreadable')
 embeds=set()
 if html:
  for enc in re.findall(r'data:image/[^;\s"\']+;base64,([A-Za-z0-9+/=]+)',html.read_text(errors='replace')):
   try: embeds.add(hashlib.sha256(base64.b64decode(enc,validate=True)).hexdigest())
   except Exception: pass
 policy=m.get('model_routing');policy_valid=True
 if 'model_routing' in m:
  try:
   from apex70_models import validate_policy
   validate_policy(policy)
  except Exception as e:errors.append('invalid model routing: '+str(e));policy_valid=False
 assets=m.get('assets',[]);core=m.get('image_core_slides',[]);used=set();ids=set();derived=set()
 need(isinstance(core,list) and len(set(core))>=3,'at least 3 distinct image core slides required')
 need(len(assets)>=3,'at least 3 generated assets required')
 for a in assets:
  label=str(a.get('asset_id','?'));need(label!='?' and label not in ids,label+' duplicate/missing asset id');ids.add(label)
  need(bool(a.get('generation_id')) and bool(a.get('tool')),label+' missing generation identity')
  requested=a.get('requested_model');actual=a.get('verified_model')
  if policy is not None and policy_valid:
   try:
    from apex70_models import generation_record
    need(generation_record(policy,{**a,'confirmed_model':actual,'model_confirmation_basis':a.get('model_evidence')}),label+' routed model record unverified')
   except Exception as e:errors.append(label+' '+str(e))
  elif policy_valid:
   need(requested in ('gpt-image-2.5-sunburst','gpt-image-2.5-flare'),label+' legacy requested model invalid')
   need(actual==requested and bool(a.get('model_evidence')),label+' exact legacy model not verified')
  original=file(a.get('original',{}),label+' original');rend=file(a.get('derived',{}),label+' derived')
  for k,p in [('original',original),('derived',rend)]:
   if p:
    try:
     with Image.open(p) as im:im.verify()
     with Image.open(p) as im:need(list(im.size)==a[k].get('pixels') and min(im.size)>=500,label+' '+k+' resolution invalid')
    except Exception:errors.append(label+' unreadable '+k)
  if rend:
   h=sha(rend);need(h not in derived,label+' duplicate rendered asset');derived.add(h)
   if html:need(h in embeds,label+' HTML image byte hash not found')
   for i in a.get('slides',[]):
    used.add(i);need(type(i)==int and pinfo is not None and 1<=i<=len(pinfo['slides']) and any(x['sha256']==h for x in pinfo['slides'][i-1]['pics']),label+' not embedded in claimed slide '+str(i))
  need(a.get('visual_review')=='PASS' and bool(a.get('review_evidence')),label+' visual review not passed')
  need(bool(a.get('role')) and bool(a.get('transformation')),label+' role/transformation missing')
 need(set(core).issubset(used),'image core slides not covered')
 return {'status':'BLOCKED' if errors else 'RELEASE_ELIGIBLE','errors':errors,'observed':{'assets':len(assets),'image_core_slides':sorted(used),'embedded_html_images':len(embeds),'exact_model_verified':sum(a.get('verified_model')==a.get('requested_model') and bool(a.get('model_evidence')) for a in assets)}}
if __name__=='__main__':
 ap=argparse.ArgumentParser();ap.add_argument('manifest');ap.add_argument('--output',required=True);a=ap.parse_args();p=Path(a.manifest).resolve();r=evaluate(json.loads(p.read_text()),p.parent);Path(a.output).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(json.dumps(r,ensure_ascii=False));raise SystemExit(2 if r['errors'] else 0)
