#!/usr/bin/env python3
"""Composition-first QA. Checks manifest geometry and text-vs-background contrast risk;
professional reference parity and semantic review remain separately required.
"""
import argparse,json,math,hashlib,sys
from pathlib import Path
from PIL import Image
import numpy as np

def area(r):return max(0,r[2]-r[0])*max(0,r[3]-r[1])
def intersect(a,b):return (max(a[0],b[0]),max(a[1],b[1]),min(a[2],b[2]),min(a[3],b[3]))
def box(e):return (96*e['x'],96*e['y'],96*(e['x']+e['w']),96*(e['y']+e['h']))
def lum(rgb):
 a=np.asarray(rgb,dtype=float)/255.;a=np.where(a<=.04045,a/12.92,((a+.055)/1.055)**2.4);return a@np.array([.2126,.7152,.0722])
def rgb(c):return tuple(bytes.fromhex(c.lstrip('#')))
def ratio(a,b):return (np.maximum(a,b)+.05)/(np.minimum(a,b)+.05)
def validate_window(v,w,h):
 return all(isinstance(v.get(k),(int,float)) and math.isfinite(v[k]) for k in ('x','y','w','h')) and v['w']>0 and v['h']>0 and v['x']>=0 and v['y']>=0 and v['x']+v['w']<=w+.01 and v['y']+v['h']<=h+.01

def evaluate(m,root,review=None):
 errors=[];risk=[];stats=[];c={x['slide']:x for x in m.get('composition',[])}
 if len(c)!=len(m.get('slides',[])):errors.append('composition plan missing or duplicated')
 for i,sc in enumerate(m.get('slides',[]),1):
  plan=c.get(i);es=sc.get('elements',[])
  if not plan or not es:errors.append(f'{i}: missing plan/elements');continue
  first=es[0];h=720 if first.get('y',0)==0 else 542;y0=0 if h==720 else 136.32
  windows=plan.get('art_windows',[])
  if not windows:errors.append(f'{i}: no registered artwork window')
  for v in windows:
   if not validate_window(v,1280,h):errors.append(f'{i}: invalid artwork window')
   if 'crop' in v and (len(v['crop'])!=4 or not (0<=v['crop'][0]<v['crop'][2]<=1 and 0<=v['crop'][1]<v['crop'][3]<=1)):errors.append(f'{i}: invalid source crop')
  try:
   path=root/m['assets'][first['asset']];im=Image.open(path).convert('RGB').resize((1280,h));arr=np.asarray(im)
  except Exception as e:errors.append(f'{i}: asset unavailable {e}');continue
  if first.get('type')!='img' or first.get('id')!='artwork':errors.append(f'{i}: background not independent first layer')
  text=[]
  for k,e in enumerate(es[1:],1):
   if not e.get('text') or e.get('type')=='line':continue
   b=box(e);text.append((e,b));w=b[2]-b[0];hh=b[3]-b[1];
   if w<=0 or hh<=0 or b[0]<-.2 or b[1]<-.2 or b[2]>1280.2 or b[3]>720.2:errors.append(f'{i}:{e.get("id")}: text geometry outside slide');continue
   # Estimate contrast on the actual backplate, accounting for containing opaque native fills.
   fill=e.get('fill')
   if not fill:
    for prev in reversed(es[1:k]):
     if prev.get('type') in ('rect','circle') and prev.get('fill') and prev.get('fillAlpha',100)>=95:
      pb=box(prev)
      if area(intersect(b,pb))>=.97*area(b):fill=prev['fill'];break
   if fill:sample=np.array([rgb(fill)])
   else:
    x1=max(0,int(b[0]+w*.12));x2=min(1280,int(b[2]-w*.12));yy1=max(0,int(b[1]-y0+hh*.25));yy2=min(h,int(b[3]-y0-hh*.25));sample=arr[yy1:yy2:3,x1:x2:3].reshape(-1,3) if x2>x1 and yy2>yy1 else np.empty((0,3))
   if sample.size:
    cr=float(np.quantile(ratio(lum(rgb(e.get('color','FFFFFF'))),lum(sample)),.15));target=3.0 if e.get('size',16)>=18 else 4.5
    if cr<target:risk.append({'slide':i,'id':e.get('id'),'text':e['text'],'estimated_p15_contrast':round(cr,2),'target':target,'review_required':True})
  for j,(e,b) in enumerate(text):
   for f,d in text[j+1:]:
    # Intended shared shape backgrounds are not counted; overlapping actual text boxes are a review warning.
    overlap=area(intersect(b,d))/max(1,min(area(b),area(d)))
    if overlap>.20:risk.append({'slide':i,'id':e.get('id'),'other':f.get('id'),'text':e['text'],'overlap_fraction':round(overlap,2),'review_required':True})
  stats.append({'slide':i,'pattern':plan.get('pattern'),'artwork_windows':len(windows),'native_text_elements':len(text)})
 review=review or {};missing=[k for k in ['reference_comparison','all_slide_full_size_review','independent_visual_review','core_candidate_comparison','post_fix_full_render'] if review.get(k)!='PASS']
 # A structure pass never certifies a polished appearance; warnings require an explicit professional assessment.
 return {'schema':'apex-composition-v5.0','structure':'PASS' if not errors else 'FAIL','verdict':'RELEASE_ELIGIBLE' if not errors and not risk and not missing else 'BLOCKED','errors':errors,'contrast_overlap_review_flags':risk,'unmet_professional_checks':missing,'slides':stats,'limitation':'Estimated contrast and rectangle intersection are screening, not glyph measurement or aesthetic certification.'}
if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('manifest');p.add_argument('--review');p.add_argument('--output',required=True);a=p.parse_args();f=Path(a.manifest);r=evaluate(json.loads(f.read_text()),f.parent,json.loads(Path(a.review).read_text()) if a.review else None);Path(a.output).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(r['structure'],r['verdict'],len(r['errors']),len(r['contrast_overlap_review_flags']),r['unmet_professional_checks']);sys.exit(0 if r['verdict']=='RELEASE_ELIGIBLE' else 2)
