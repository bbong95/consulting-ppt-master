"""Strict structural parity for generated reference scenes. No locked-template or aesthetic claim.
Checks geometry, source IDs, duplicates, object-local text, HTML exact regenerated payload,
and native connector endpoints. Older baseline checks remain mandatory.
"""
import argparse, json, re, tempfile, math, hashlib
from pathlib import Path
from apex56_integrity import load,save,sha,norm
from apex56_scene import validate_scene,chart_primitives,crop_box,render_html,render_pptx
from apex60_package import snapshot, differences
from apex56_uxui import augment
from apex56_scene_audit import audit as legacy_audit
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from lxml import etree

def payload(raw):
 m=re.search(r'const pages=(.*?),font=',raw,re.S)
 if not m:raise ValueError('missing HTML scene payload')
 p=json.loads(m.group(1))
 if not isinstance(p,list):raise ValueError('invalid HTML scene payload')
 return p

def actual_box(shape):return [float(getattr(shape,k))/9525 for k in ('left','top','width','height')]
def same_box(a,b,tol=.12):return len(a)==len(b) and all(math.isclose(x,y,rel_tol=0,abs_tol=tol) for x,y in zip(a,b))
def audit(spec,pptx,html):
 spec=Path(spec);sc=load(spec);assets=validate_scene(sc,spec.resolve().parent);pptx=Path(pptx);html=Path(html);errors=[];rows=[]
 # Bounded package safety scan precedes any third-party OOXML or workbook parser.
 # Also bind the actual file digest across the complete audit.
 before=sha(pptx)
 try:actual_package=snapshot(pptx)
 except Exception as ex:
  return {'status':'BLOCKED','errors':['package preflight failed: '+str(ex)],'pages':[],'scene_sha256':sha(spec),'pptx_sha256':before,'html_sha256':sha(html),'limits':'Package rejected before OOXML object parsing.'}
 try:old=legacy_audit(spec,pptx,html);errors.extend(old['errors'])
 except Exception as ex:errors.append('baseline audit failed: '+str(ex))
 try:
  actual=html.read_bytes();pages=payload(actual.decode('utf-8'))
  with tempfile.TemporaryDirectory() as td:
   f=Path(td)/'generated.html';render_html(sc,assets,f);expected=payload(f.read_text(encoding='utf-8'));aug=Path(td)/'augmented.html';augment(f,aug)
   if actual not in (f.read_bytes(),aug.read_bytes()):errors.append('HTML full runtime mismatch against regenerated trusted HTML')
   regenerated=Path(td)/'regenerated.pptx';render_pptx(sc,assets,regenerated);errors.extend(differences(snapshot(regenerated),actual_package))
  if pages!=expected:errors.append('HTML payload mismatch against independent regeneration of source scene')
  prs=Presentation(pptx)
  if not same_box([prs.slide_width/9525,prs.slide_height/9525],sc['canvas']):errors.append('PPTX canvas mismatch')
  if len(prs.slides)!=len(sc['slides']):errors.append('PPTX page count mismatch')
  for i,(s,sl) in enumerate(zip(sc['slides'],prs.slides),1):
   found=list(sl.shapes);by={x.name:x for x in found};ex=[]
   if len(by)!=len(found):errors.append(f'S{i} duplicate PPTX object names')
   for e in s['elements']:
    if e['type']=='chart' and e.get('editability','native')=='vector':ex+=chart_primitives(e)
    else:ex.append(e)
   ids=[e['id'] for e in ex];extra=set(by)-set(ids);missing=set(ids)-set(by)
   if len(set(ids))!=len(ids) or missing or extra:errors.append(f'S{i} object inventory mismatch, missing={sorted(missing)}, extra={sorted(extra)}')
   for e in ex:
    k=e['id'];sh=by.get(k)
    if sh is None:continue
    def err(s):errors.append(f'S{i}/{k}: {s}')
    if e.get('box'):
     b=e['box'];b=crop_box(assets[e['asset']],b,e.get('fit','contain'))[0] if e['type']=='image' else b
     if not same_box(actual_box(sh),b):err('geometry mismatch')
    if e.get('text') and (not sh.has_text_frame or sh.text!=e['text']):err('object-local text mismatch')
    if e['type']=='connector':
     st=sh._element.xpath('.//a:stCxn');en=sh._element.xpath('.//a:endCxn')
     if not st or not en or st[0].get('idx')!=str(e['from_port']) or en[0].get('idx')!=str(e['to_port']):err('connector port mismatch')
     ar=sh._element.xpath('.//a:tailEnd');actual=bool(ar and ar[0].get('type') not in ('none',None));
     if actual!=e['directed']:err('connector direction mismatch')
    if e['type']=='image' and sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
     _,c=crop_box(assets[e['asset']],e['box'],e.get('fit','contain'))
     if not same_box([sh.crop_left,sh.crop_top,sh.crop_right,sh.crop_bottom],c,tol=.0001):err('crop mismatch')
    if e['type']=='chart' and e['chart']['type']=='scatter':
     from openpyxl import load_workbook
     from io import BytesIO
     w=load_workbook(BytesIO(sh.chart.part.chart_workbook.xlsx_part.blob),read_only=True,data_only=True)
     try:
      # Read every referenced formula from chart cache. Formula range must be local to embedded workbook.
      for ser,expected_ser in zip(sh.chart.series,e['chart']['series']):
       for tag,vals in [('xVal',[v[0] for v in expected_ser['points']]),('yVal',[v[1] for v in expected_ser['points']])]:
        refs=ser._element.xpath(f'.//c:{tag}//c:numRef/c:f')
        if len(refs)!=1:err('missing scatter workbook formula');continue
        name,cellrange=refs[0].text.rsplit('!',1);name=name.strip("'");
        if name not in w.sheetnames or not re.fullmatch(r'\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+',cellrange):err('unsafe/invalid scatter workbook range');continue
        actual=[x.value for row in w[name][cellrange.replace('$','')] for x in row]
        if len(actual)!=len(vals) or any(type(x) not in (int,float) or not math.isclose(x,y,rel_tol=1e-10,abs_tol=1e-10) for x,y in zip(actual,vals)):err('scatter workbook data mismatch')
     finally:w.close()
   rows.append({'slide':i,'objects':len(ex)})
 except Exception as ex:errors.append('strict audit failed: '+str(ex))
 if sha(pptx)!=before:errors.append('PPTX changed during audit')
 return {'status':'BLOCKED' if errors else 'STRUCTURAL_PARITY_ONLY','errors':errors,'pages':rows,'scene_sha256':sha(spec),'pptx_sha256':sha(pptx),'html_sha256':sha(html),'limits':'Strict source scene structural parity, not independent source meaning, native Office playback, visual correctness, or template certification.'}
if __name__=='__main__':
 p=argparse.ArgumentParser();p.add_argument('scene');p.add_argument('pptx');p.add_argument('html');p.add_argument('--output',required=True);a=p.parse_args();r=audit(a.scene,a.pptx,a.html);save(a.output,r);print(r['status']);raise SystemExit(2 if r['errors'] else 0)
