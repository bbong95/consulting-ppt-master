"""Conservative local text-fit repair for explicitly adjustable review-only scene elements.
Does not modify content, coordinates outside allowed region, protected elements or image assets.
"""
import copy, math, subprocess, shutil, tempfile, re
from pathlib import Path
from PIL import ImageFont
from apex56_integrity import load,save,sha
from apex_platform import find_korean_font_file
from apex56_scene import render,validate_scene

def measure(text,font_path,size,box):
 # 96 dpi scene coordinates; account for renderer's 1.05 line-height and margin.
 font=ImageFont.truetype(font_path,round(size*4/3));w=max(1,box[2]-12);rows=[]
 for para in text.split('\n'):
  line=''
  for word in para.split(' '):
   candidate=(line+' '+word).strip()
   if font.getlength(candidate)<=w:line=candidate
   elif not line:return False
   else:
    rows.append(line);line=word
    if font.getlength(line)>w:return False
  rows.append(line)
 return len(rows)*size*4/3*1.13<=box[3]-8

def fits_in(b,r):return b[0]>=r[0] and b[1]>=r[1] and b[0]+b[2]<=r[0]+r[2]+.001 and b[1]+b[3]<=r[1]+r[3]+.001

def repair(scene,font_path):
 sc=copy.deepcopy(scene);changes=[];unresolved=[]
 for s in sc['slides']:
  for e in s['elements']:
   if e.get('type')!='text' or not e.get('text'):continue
   if measure(e['text'],font_path,e['size'],e['box']):continue
   rule=e.get('repair') or {}
   if e.get('protected') or rule.get('allow') is not True:unresolved.append({'slide':s['id'],'id':e['id'],'reason':'nonadjustable text fit'});continue
   before=copy.deepcopy(e);region=rule.get('region',e['box']);from apex56_scene import box_ok
   if not box_ok(region) or not fits_in(e['box'],region):unresolved.append({'slide':s['id'],'id':e['id'],'reason':'invalid repair region'});continue
   # Enlarge only into a declared safe region; avoid collision with other text, chart or foreground shapes.
   def collide(b):
    for q in s['elements']:
     if q is e or q.get('id')==e['id'] or q.get('layer') in ('master','composition','art') or not q.get('box'):continue
     a=q['box'];w=min(b[0]+b[2],a[0]+a[2])-max(b[0],a[0]);h=min(b[1]+b[3],a[1]+a[3])-max(b[1],a[1]);
     if w>1 and h>1:return True
    return False
   options=[e['box'],[e['box'][0],e['box'][1],region[0]+region[2]-e['box'][0],region[1]+region[3]-e['box'][1]]];minsize=rule.get('min_size',e['size']);minsize=max(14,minsize);found=None
   for size in range(int(e['size']),math.ceil(minsize)-1,-1):
    for box in options:
     if fits_in(box,region) and not collide(box) and measure(e['text'],font_path,size,box):found=(size,box);break
    if found:break
   if found:
    e['size'],e['box']=found;changes.append({'slide':s['id'],'id':e['id'],'before':{'size':before['size'],'box':before['box']},'after':{'size':e['size'],'box':e['box']},'text_unchanged':before['text']==e['text']})
   else:unresolved.append({'slide':s['id'],'id':e['id'],'reason':'no safe local fit; redesign or split slide'})
 return sc,changes,unresolved

def run(spec,out,font_path):
 spec=Path(spec).resolve();out=Path(out).resolve();scene=load(spec);validate_scene(scene,spec.parent)
 if scene.get('template_lock'):raise ValueError('locked template cannot use reference scene repair')
 fc=shutil.which('fc-match')
 if fc:
  if Path(subprocess.check_output([fc,'-f','%{file}',scene['font']],text=True).strip()).resolve()!=Path(font_path).resolve():raise ValueError('actual renderer font file could not be matched; no repair')
 else:
  fp=Path(font_path).resolve()
  if not fp.is_file():raise ValueError('actual renderer font file could not be matched; no repair')
  from fontTools.ttLib import TTFont
  with TTFont(fp,lazy=True):pass
 sc,changes,unresolved=repair(scene,font_path);out.mkdir(parents=True,exist_ok=False)
 # Keep exact asset paths bound to original local files by copying inside a new project.
 from apex56_integrity import local
 for a in sc['assets'].values():
  f=local(spec.parent,a['path']);dest=out/'assets'/sha(f);dest=dest.with_suffix(f.suffix);dest.parent.mkdir(exist_ok=True);shutil.copyfile(f,dest);a['path']=dest.relative_to(out).as_posix()
 candidate=out/'candidate.json';save(candidate,sc);result={'status':'BLOCKED' if unresolved else 'REVIEW_ONLY','changes':changes,'unresolved':unresolved,'source_sha256':sha(spec),'candidate_sha256':sha(candidate),'font_sha256':sha(font_path)}
 if not unresolved:
  rr=render(candidate,out/'render');from apex57_pipeline import render_pdf
  ppt=out/'render/scene_REVIEW_ONLY.pptx';pdf=out/'render/actual.pdf';render_pdf(ppt,pdf);from apex56_visual_qa import scan
  result['visual']=scan(pdf,out/'screens');from apex59_scene_contract import audit
  from apex56_integrity import output_text_check
  from apex56_browser_qa import inspect
  html=out/'render/scene_REVIEW_ONLY_ux.html';expected=[[e['text'] for e in s['elements'] if e.get('text')] for s in sc['slides']];result['structure']=audit(candidate,ppt,html);result['text']=output_text_check(ppt,pdf,expected);result['browser_content_only']=inspect(html,expected,content_only=True);result['status']='BLOCKED' if result['visual']['critical'] or result['structure']['errors'] or result['text']['errors'] or result['browser_content_only']['errors'] else 'REVIEW_ONLY_POST_REPAIR';result['render']=rr;result['release_eligible']=False;result['unresolved_visual_warnings']=len(result['visual']['warnings'])
 save(out/'repair-report.json',result);return result

if __name__=='__main__':
 import argparse,sys
 a=argparse.ArgumentParser();a.add_argument('scene');a.add_argument('--out',required=True);a.add_argument('--font-file',required=True);x=a.parse_args()
 try:r=run(x.scene,x.out,x.font_file);print(r['status']);sys.exit(2 if r['status']=='BLOCKED' else 0)
 except Exception as e:print('BLOCKED: '+str(e));sys.exit(2)
