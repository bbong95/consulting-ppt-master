"""Direct scene to PPTX native object and chart cache inspection; no semantic claim certification."""
from pathlib import Path
from apex56_integrity import load,sha,local,norm
from apex56_scene import validate_scene,chart_primitives
from apex60_package import snapshot
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from lxml import etree
import json,math,re,zipfile,io

def audit(spec,pptx,html):
 p=Path(spec).resolve();scene=load(p);assets=validate_scene(scene,p.parent);errors=[];rows=[]
 try:snapshot(pptx)
 except Exception as ex:return {'status':'BLOCKED','errors':['package preflight failed: '+str(ex)],'pages':[]}
 prs=Presentation(pptx)
 raw=Path(html).read_text(encoding='utf-8');match=re.search(r'const pages=(.*?),font=',raw,re.S)
 if not match:return {'status':'BLOCKED','errors':['HTML scene data not found']}
 try:pages=json.loads(match.group(1))
 except Exception:return {'status':'BLOCKED','errors':['HTML scene data malformed']}
 if len(scene['slides'])!=len(prs.slides) or len(pages)!=len(prs.slides):errors.append('slide count mismatch')
 def equal(a,b):return len(a)==len(b) and all(x is None and y is None or x is not None and y is not None and math.isclose(float(x),float(y),rel_tol=1e-10,abs_tol=1e-10) for x,y in zip(a,b))
 for i,(s,sl,pg) in enumerate(zip(scene['slides'],prs.slides,pages),1):
  shapes={x.name:x for x in sl.shapes};checked=[];svg=etree.fromstring(('<svg xmlns="http://www.w3.org/2000/svg">'+pg['svg']+'</svg>').encode());hids={x.get('data-id') for x in svg.iter() if x.get('data-id')};ht=' '.join(svg.itertext())
  for e in s['elements']:
   k=e['id'];t=e['type'];x=shapes.get(k)
   def err(m):errors.append(f'S{i}/{k}: {m}')
   if k not in hids:err('HTML object ID missing')
   if t=='chart' and e.get('editability','native')=='vector':
    for m in chart_primitives(e):
     sh=shapes.get(m['id'])
     if sh is None or m['id'] not in hids:err('editable chart mark missing '+m['id']);continue
     if m.get('text') and (not sh.has_text_frame or sh.text!=m['text'] or norm(m['text']) not in norm(ht)):err('vector chart label mismatch '+m['id'])
    checked.append({'id':k,'type':'vector_chart','marks':len(chart_primitives(e))});continue
   if x is None:err('PPTX object missing');continue
   if e.get('text') and (not x.has_text_frame or x.text!=e['text'] or norm(e['text']) not in norm(ht)):err('editable text mismatch')
   if t=='image' and (x.shape_type!=MSO_SHAPE_TYPE.PICTURE or sha(assets[e['asset']])!=__import__('hashlib').sha256(x.image.blob).hexdigest()):err('image bytes mismatch')
   if t=='connector':
    ns={'a':'http://schemas.openxmlformats.org/drawingml/2006/main'};a=x._element.xpath('.//a:stCxn');b=x._element.xpath('.//a:endCxn');target=shapes.get(e['to']);src=shapes.get(e['from']);
    if not a or not b or not src or not target or a[0].get('id')!=str(src.shape_id) or b[0].get('id')!=str(target.shape_id):err('native connector not bound to intended nodes')
   if t=='chart':
    if not x.has_chart:err('native chart missing');continue
    c=e['chart'];ser=x.chart.series
    if len(ser)!=len(c['series']):err('series count mismatch')
    for v,exp in zip(ser,c['series']):
     if v.name!=exp['name']:err('series name mismatch')
     if c['type']!='scatter' and not equal(list(v.values),exp['values']):err('series values mismatch')
     if c['type']=='scatter':
      # X/Y caches are XML native data, not assumed from series labels.
      for tag,expected in [('xVal',[p[0] for p in exp['points']]),('yVal',[p[1] for p in exp['points']])]:
       vals=[float(q.text) for q in v._element.xpath(f'.//c:{tag}//c:numCache/c:pt/c:v')];
       if not equal(vals,expected):err(tag+' cache mismatch')
    if c['type']!='scatter':
     cats=[str(z.label) for z in x.chart.plots[0].categories]
     if cats!=c['categories']:err('category labels mismatch')
    # Workbook payload must be present, and is separately inspected via Office format.
    try:
     from openpyxl import load_workbook
     part=x.chart.part.chart_workbook.xlsx_part;wb=load_workbook(io.BytesIO(part.blob),read_only=True,data_only=True);values=list(wb.active.values);wb.close()
     if c['type']!='scatter':
      for j,exp in enumerate(c['series'],1):
       if not equal([row[j] for row in values[1:1+len(exp['values'])]],exp['values']):err('embedded workbook values mismatch')
       if values[0][j]!=exp['name']:err('embedded workbook series name mismatch')
      if [row[0] for row in values[1:1+len(c['categories'])]]!=c['categories']:err('embedded workbook category mismatch')
     else:checked.append({'id':k,'warning':'scatter workbook present; X/Y cache checked, workbook cell layout not compared'})
    except Exception as ex:err('embedded workbook unreadable '+str(ex))
   checked.append({'id':k,'type':t})
  rows.append({'slide':i,'objects':checked})
 return {'status':'BLOCKED' if errors else 'STRUCTURAL_PASS_ONLY','errors':errors,'pages':rows,'pptx_sha256':sha(pptx),'html_sha256':sha(html),'limits':'Native cache and supported workbook data verified; HTML marks inspected by ID and text. Actual appearance and every numeric visual encoding still require review.'}
