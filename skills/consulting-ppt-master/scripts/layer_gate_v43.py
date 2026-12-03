#!/usr/bin/env python3
"""APEX 4.3 structural layered-output gate. No aesthetic or model certification."""
import argparse,base64,hashlib,json,math,sys
from pathlib import Path
from pptx import Presentation
from PIL import Image
from layered_scene_v43 import read_html

def sha(b):return hashlib.sha256(b).hexdigest()
def audit(manifest,pptx,html,browser=None):
 m=json.loads(Path(manifest).read_text());root=Path(manifest).parent;err=[];details=[]
 def req(v,s):
  if not v:err.append(s)
 p=Presentation(pptx);old=Presentation(root/m['source_pptx']);hs,ha,_=read_html(html)
 req(len(p.slides)==len(old.slides)==len(hs)==len(m['slides']),'slide count mismatch')
 req(p.slide_width==old.slide_width and p.slide_height==old.slide_height,'canvas changed')
 for i,(sl,src,sc,hsc) in enumerate(zip(p.slides,old.slides,m['slides'],hs),1):
  q=list(sl.shapes);s=list(src.shapes);first=sc['elements'][0];asset=first['asset'];path=root/m['assets'][asset];h=sha(path.read_bytes());ims=[x for x in q if x.name=='LAYER_'+asset];req(len(ims)==1,f'{i}: missing/duplicate independent background')
  if ims:
   x=ims[0];req(sha(x.image.blob)==h,f'{i}: PPTX background hash mismatch');req(abs(x.width/914400-first['w'])<.002 and abs(x.height/914400-first['h'])<.002,f'{i}: background geometry mismatch')
   with Image.open(path) as im:req(abs((im.width/im.height)/(first['w']/first['h'])-1)<.005,f'{i}: background aspect mismatch')
  try:req(sha(base64.b64decode(ha[asset].split(',',1)[1]))==h,f'{i}: HTML background hash mismatch')
  except Exception:err.append(f'{i}: missing HTML asset')
  hbg=[x for x in hsc['elements'] if x.get('id')=='artwork'];req(len(hbg)==1 and hbg[0].get('asset')==asset,f'{i}: HTML layer mismatch')
  orig_ids={x.shape_id:x for x in q if not x.name.startswith(('LAYER_','EDITABLE_'))};changed=[]
  for j in sc['keep']:
   x=s[j];y=orig_ids.get(x.shape_id)
   if y is None or x._element.xml!=y._element.xml:changed.append(x.name)
   if x.shape_type==13 and y is not None:req(sha(x.image.blob)==sha(y.image.blob),f'{i}: protected picture bytes changed {x.name}')
  req(not changed,f'{i}: protected shapes changed {changed}')
  text_count=sum(1 for x in q if x.has_text_frame and x.text.strip());req(text_count>0,f'{i}: no editable text')
  native_map={x.name.removeprefix('EDITABLE_'):x for x in q if x.name.startswith('EDITABLE_')}; expected={e['id']:e for e in sc['elements'][1:]};he={e.get('id'):e for e in hsc['elements'] if e.get('id') in expected};req(set(native_map)==set(expected)==set(he),f'{i}: native/HTML object ID mismatch')
  for id,e in expected.items():
   x=native_map.get(id);hh=he.get(id,{})
   if x is None:continue
   if e.get('text'):req(x.has_text_frame and x.text==e['text']==hh.get('text'),f'{i}:{id} text mismatch')
   if e['type']=='chart':req(x.has_chart and list(x.chart.series[0].values)==e['values']==hh.get('values') and [str(c.label) for c in x.chart.plots[0].categories]==e['categories']==hh.get('categories'),f'{i}:{id} chart data mismatch')
   if e['type']!='line':req(x.left>=-100 and x.top>=-100 and x.left+x.width<=p.slide_width+200 and x.top+x.height<=p.slide_height+200,f'{i}:{id} out of bounds')
  details.append({'slide':i,'background':asset,'sha256':h,'editable_text_objects':text_count,'new_native_objects':len(native_map),'protected_shapes':len(sc['keep']),'protected_changed':changed,'stage_count':len(sc.get('stages',[]))})
 if browser:
  b=json.loads(Path(browser).read_text());req(b.get('slide_count')==len(p.slides),'browser slide count mismatch');req(not b.get('js_errors'),'browser JS errors');req(not b.get('network_requests'),'browser external requests');req(all(not x.get('overflow') for x in b.get('slides',[])) and len(b.get('slides',[]))==len(p.slides),'browser overflow or incomplete browser checks');req(b.get('focus_dim') and b.get('keyboard_next') and b.get('keyboard_home'),'browser focus/navigation failed')
 else:err.append('browser evidence absent')
 return {'schema':'apex-layer-v4.3','verdict':'BLOCKED' if err else 'STRUCTURE_PASS','errors':err,'slides':details,'limitation':'Structure and evidence consistency only. V4.1/V4.2 gates and professional review remain mandatory.'}
if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('manifest');p.add_argument('--pptx',required=True);p.add_argument('--html',required=True);p.add_argument('--browser');p.add_argument('--output',required=True);a=p.parse_args();r=audit(a.manifest,a.pptx,a.html,a.browser);Path(a.output).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(r['verdict'],len(r['errors']),r['errors']);sys.exit(2 if r['errors'] else 0)
