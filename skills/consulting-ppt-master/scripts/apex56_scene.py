"""Unified 7-layer scene graph reference renderer. All actual outputs are REVIEW_ONLY.
The baseline premium preflight and existing gates are still required before production.
"""
from __future__ import annotations
from pathlib import Path
import argparse,base64,html,json,math,re,io,hashlib
from apex56_integrity import load,save,sha,local,DOTS
from apex56_charts import validate as validate_chart,compile as chart_marks,NATIVE
from PIL import Image
W,H=1280,720
LAYERS={'master':1,'composition':2,'art':3,'semantic':4,'information':5,'motion':6,'interaction':7}
COL=re.compile(r'^#[0-9a-fA-F]{6}$')

def check(cond,msg):
 if not cond:raise ValueError(msg)
def color(x,default='#FFFFFF'):
 x=x or default;check(bool(COL.fullmatch(x)),'color must be #RRGGBB');return x.upper()
def coord(v):return type(v) in (int,float) and math.isfinite(v)
def box_ok(b):return isinstance(b,list) and len(b)==4 and all(coord(x) for x in b) and b[0]>=0 and b[1]>=0 and b[2]>0 and b[3]>0 and b[0]+b[2]<=W+.001 and b[1]+b[3]<=H+.001

def valid_sources(ids):return isinstance(ids,list) and bool(ids) and all(isinstance(x,str) and x.strip() for x in ids) and len(ids)==len(set(ids))

def validate_scene(sc,root):
 check(sc.get('schema')=='apex-scene-v1','invalid unified scene schema');check(sc.get('canvas')==[W,H],'16:9 canvas must be 1280x720');check(isinstance(sc.get('slides'),list) and len(sc['slides'])>0,'at least one slide required');check(isinstance(sc.get('assets'),dict),'asset map required');check(isinstance(sc.get('font'),str) and 0<len(sc['font'])<=100 and not any(ord(c)<32 or c in '<>\";{}' for c in sc['font']),'invalid font family')
 assets={}
 for k,a in sc['assets'].items():
  p=local(root,a['path']);check(sha(p)==a['sha256'],'asset hash mismatch');check(bool(a.get('source')) and bool(a.get('role')),'asset provenance required')
  with Image.open(p) as im:check(im.format in ('JPEG','PNG') and min(im.size)>=64 and max(im.size)<=8192 and im.width*im.height<=32_000_000,'unsupported asset dimensions');im.verify()
  assets[k]=p
 ids=set()
 for i,s in enumerate(sc['slides'],1):
  check(s.get('id') and s['id'] not in ids,'duplicate or missing slide ID');ids.add(s['id']);check(isinstance(s.get('message'),str) and s['message'].strip() and isinstance(s.get('notes',''),str) and valid_sources(s.get('source_ids')),'message, notes and unique source IDs required');check(not any(c in s['message'] or c in s.get('notes','') for c in DOTS),'prohibited middle dot in message or notes');elements=s.get('elements',[]);check(isinstance(elements,list) and 0<len(elements)<=2000,'element count must be 1..2000');eids=set();by={}
  for e in elements:
   id=e.get('id');check(isinstance(id,str) and 0<len(id)<=128 and id not in eids,'duplicate/missing element id');eids.add(id);by[id]=e
   check(e.get('layer') in LAYERS,'missing layer');t=e.get('type');check(t in ('text','rect','ellipse','image','connector','chart','polygon','line'),'unsupported element type')
   if t not in ('connector','polygon','line'):check(box_ok(e.get('box')),'invalid element box '+str(id))
   if 'align' in e:check(e['align'] in ('left','center','right'),'invalid alignment')
   if 'bold' in e:check(type(e['bold']) is bool,'bold must be boolean')
   for prop in ('margin','width'):
    if prop in e:check(coord(e[prop]) and 0<=e[prop]<=100,'invalid '+prop)
   for prop in ('color','fill','stroke'):
    if e.get(prop) is not None:color(e[prop])
   if t in ('text','rect','ellipse'):
    text=e.get('text','');check(isinstance(text,str) and not any(c in text for c in DOTS),'prohibited middle dot');check(not text or (coord(e.get('size')) and 10<=e['size']<=240),'font size must be explicit >=10pt');check(not text or bool(e.get('source_ids')),'text not source bound')
   if t=='image':check(e.get('asset') in assets,'image asset not registered');check(e.get('fit','contain') in ('cover','contain'),'invalid image fit');check(e['layer'] in ('master','art','composition'),'image layer invalid')
   if t=='chart':validate_chart(e['chart']);check(not any(c in json.dumps(e['chart'],ensure_ascii=False) for c in DOTS),'prohibited middle dot in chart data or label');check(set(e['chart']['source_ids'])<=set(s['source_ids']),'unbound chart');check(e.get('editability','native') in ('native','vector'),'invalid chart editability');check(e.get('editability','native')!='native' or e['chart']['type'] in NATIVE,'unsupported native chart; explicit vector required')
   if t=='line':check(all(coord(e.get(k)) for k in ('x1','y1','x2','y2')) and all(0<=e[k]<=W for k in ('x1','x2')) and all(0<=e[k]<=H for k in ('y1','y2')),'invalid line or outside canvas')
   if t=='polygon':check(len(e.get('points',[]))>=3 and all(len(p)==2 and all(coord(v) for v in p) and 0<=p[0]<=W and 0<=p[1]<=H for p in e['points']),'invalid polygon')
   if 'source_ids' in e:check(valid_sources(e['source_ids']) and set(e['source_ids'])<=set(s['source_ids']),'unbound/invalid element source')
   if 'stage' in e:check(type(e['stage']) is int and 0<=e['stage']<=40,'invalid stage')
  for e in elements:
   if e['type']=='connector':
    check(e.get('from') in by and e.get('to') in by and e['from']!=e['to'],'unknown connector endpoint');check(by[e['from']]['type'] in ('rect','ellipse') and by[e['to']]['type'] in ('rect','ellipse'),'connector endpoint must be native node');check(type(e.get('directed')) is bool,'explicit connector direction required');check(bool(e.get('source_ids')),'connector not source bound')
    check(e.get('from_port') in (0,1,2,3) and e.get('to_port') in (0,1,2,3),'explicit node port required')
  check(any(e.get('text')==s['message'] for e in elements),'governing message must be editable visible text')
 return assets

def chart_primitives(e):
 x,y,w,h=e['box'];out=[]
 for j,m in enumerate(chart_marks(e['chart'])):
  q=dict(m);q.update(id=e['id']+'-mark-'+str(j),layer=e['layer'],stage=e.get('stage',0),source_ids=e['chart']['source_ids'])
  if q['type']=='line':q.update(x1=x+q['x1']*w,x2=x+q['x2']*w,y1=y+q['y1']*h,y2=y+q['y2']*h)
  elif q['type']=='polygon':q['points']=[(x+a*w,y+b*h) for a,b in q['points']]
  else:
   bx=x+q.pop('x')*w;by=y+q.pop('y')*h;bw=q.pop('w')*w;bh=q.pop('h')*h;q['box']=[bx,by,bw,bh]
  out.append(q)
 return sorted(out,key=lambda q:q['type']=='text')

def font_text(sh,e,face):
 from pptx.util import Pt
 from pptx.enum.text import PP_ALIGN,MSO_ANCHOR
 from pptx.dml.color import RGBColor
 from pptx.oxml.xmlchemy import OxmlElement
 tf=sh.text_frame;tf.clear();tf.word_wrap=True;tf.margin_left=tf.margin_right=Pt(e.get('margin',1));tf.margin_top=tf.margin_bottom=Pt(0);tf.vertical_anchor=MSO_ANCHOR.MIDDLE
 for i,t in enumerate(e.get('text','').split('\n')):
  p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}.get(e.get('align','left'),PP_ALIGN.LEFT);p.space_before=Pt(0);p.space_after=Pt(0);p.line_spacing=1.0;r=p.add_run();r.text=t;r.font.name=face;r.font.size=Pt(round(e.get('size',14)));r.font.bold=bool(e.get('bold'));r.font.color.rgb=RGBColor.from_string(color(e.get('color'),'#173447')[1:]);rp=r._r.get_or_add_rPr()
  for tag in ('a:ea','a:cs'):
   z=OxmlElement(tag);z.set('typeface',face);rp.append(z)

def ppt_box(b):
 from pptx.util import Inches
 return [Inches(v/96) for v in b]
def suppress_theme_effects(sh):
 # Office theme effectRef may cause LibreOffice to rasterize shadows after text.
 # Make the absence of effects explicit for generated objects only.
 from pptx.oxml.xmlchemy import OxmlElement
 from pptx.oxml.ns import qn
 root=sh._element
 style=root.find(qn('p:style'))
 if style is not None:
  for item in style:
   if item.tag==qn('a:effectRef'):item.set('idx','0')
 sp=root.find(qn('p:spPr'))
 if sp is not None:
  for tag in ('a:effectLst','a:effectDag'):
   for item in list(sp.findall(qn(tag))):sp.remove(item)
  sp.append(OxmlElement('a:effectLst'))

def fill_line(sh,e):
 from pptx.dml.color import RGBColor
 from pptx.util import Pt
 if e.get('fill'):sh.fill.solid();sh.fill.fore_color.rgb=RGBColor.from_string(color(e['fill'])[1:])
 else:sh.fill.background()
 if e.get('stroke'):sh.line.color.rgb=RGBColor.from_string(color(e['stroke'])[1:]);sh.line.width=Pt(e.get('width',1))
 else:sh.line.fill.background()
def crop_box(p,b,fit):
 with Image.open(p) as im:iw,ih=im.size
 x,y,w,h=b;r=iw/ih;target=w/h
 if fit=='contain':aw=min(w,h*r);ah=aw/r;return [x+(w-aw)/2,y+(h-ah)/2,aw,ah],(0,0,0,0)
 return b,((1-target/r)/2 if r>target else 0,(1-r/target)/2 if r<target else 0,(1-target/r)/2 if r>target else 0,(1-r/target)/2 if r<target else 0)
def add_chart(sl,e,font):
 from pptx.chart.data import CategoryChartData,XyChartData
 from pptx.enum.chart import XL_CHART_TYPE,XL_LABEL_POSITION,XL_LEGEND_POSITION
 from pptx.util import Pt
 from pptx.dml.color import RGBColor
 from apex56_charts import PALETTE
 c=e['chart'];t=c['type'];mapping={'bar':'BAR_CLUSTERED','column':'COLUMN_CLUSTERED','stacked_bar':'BAR_STACKED','stacked_column':'COLUMN_STACKED','line':'LINE_MARKERS','area':'AREA','scatter':'XY_SCATTER','pie':'PIE','doughnut':'DOUGHNUT','radar':'RADAR_MARKERS'}
 if t=='scatter':
  data=XyChartData()
  for s in c['series']:
   ser=data.add_series(s['name']);[ser.add_data_point(x,y) for x,y in s['points']]
 else:
  data=CategoryChartData();data.categories=c['categories'];[data.add_series(s['name'],s['values']) for s in c['series']]
 chart=sl.shapes.add_chart(getattr(XL_CHART_TYPE,mapping[t]),*ppt_box(e['box']),data).chart;chart.has_title=False;chart.has_legend=len(c['series'])>1 or t in ('pie','doughnut')
 if chart.has_legend:chart.legend.position=XL_LEGEND_POSITION.TOP;chart.legend.font.name=font;chart.legend.font.size=Pt(10)
 if t not in ('pie','doughnut'):
  try:
   chart.value_axis.tick_labels.font.name=font;chart.value_axis.tick_labels.font.size=Pt(10);chart.category_axis.tick_labels.font.name=font;chart.category_axis.tick_labels.font.size=Pt(10)
   if t not in ('scatter','radar') and c['unit']:
    chart.value_axis.has_title=True;chart.value_axis.axis_title.text_frame.text=c['unit']
    from pptx.oxml.xmlchemy import OxmlElement
    for para in chart.value_axis.axis_title.text_frame.paragraphs:
     para.font.name=font;para.font.size=Pt(10);para.font.bold=False
     for run in para.runs:
      run.font.name=font;run.font.size=Pt(10);run.font.bold=False
      rp=run._r.get_or_add_rPr()
      for tag in ('a:ea','a:cs'):
       el=OxmlElement(tag);el.set('typeface',font);rp.append(el)
   if t in ('bar','stacked_bar'):chart.category_axis.reverse_order=True
  except (AttributeError,ValueError):pass
 for i,s in enumerate(chart.series):
  try:
   s.format.fill.solid();s.format.fill.fore_color.rgb=RGBColor.from_string(PALETTE[i%len(PALETTE)][1:]);s.format.line.color.rgb=RGBColor.from_string(PALETTE[i%len(PALETTE)][1:]);s.format.line.width=Pt(1.7)
   if t in ('pie','doughnut'):
    for j,p in enumerate(s.points):p.format.fill.solid();p.format.fill.fore_color.rgb=RGBColor.from_string(PALETTE[j%len(PALETTE)][1:])
  except (AttributeError,ValueError):pass
 if t in ('bar','column','line','pie','doughnut'):
  try:plot=chart.plots[0];plot.has_data_labels=True;plot.data_labels.font.name=font;plot.data_labels.font.size=Pt(10);plot.data_labels.number_format='#,##0.##'
  except (AttributeError,ValueError):pass
 return chart

def render_pptx(sc,assets,out):
 from pptx import Presentation
 from pptx.util import Inches,Pt
 from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
 from pptx.dml.color import RGBColor
 from pptx.oxml.xmlchemy import OxmlElement
 prs=Presentation();prs.slide_width=Inches(W/96);prs.slide_height=Inches(H/96);font=sc['font'];chart_manifest=[]
 for si,s in enumerate(sc['slides'],1):
  sl=prs.slides.add_slide(prs.slide_layouts[6]);nodes={};deferred=[]
  elements=sorted(s['elements'],key=lambda e:LAYERS[e['layer']]);expanded=[]
  for e in elements:
   if e['type']=='chart':
    chart_manifest.append({'slide':si,'id':e['id'],'editability':e.get('editability','native'),'data':e['chart']})
    if e.get('editability','native')=='vector':expanded+=chart_primitives(e)
    else:expanded.append(e)
   else:expanded.append(e)
  for e in expanded:
   t=e['type'];sh=None
   if t=='connector':deferred.append(e);continue
   if t=='chart':add_chart(sl,e,font);sh=sl.shapes[-1]
   elif t=='image':
    p=assets[e['asset']];b,crop=crop_box(p,e['box'],e.get('fit','contain'));sh=sl.shapes.add_picture(str(p),*ppt_box(b));sh.crop_left,sh.crop_top,sh.crop_right,sh.crop_bottom=crop
   elif t=='text':sh=sl.shapes.add_textbox(*ppt_box(e['box']));font_text(sh,e,font)
   elif t in ('rect','ellipse'):
    sh=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE if t=='rect' else MSO_SHAPE.OVAL,*ppt_box(e['box']));fill_line(sh,e)
    if e.get('text'):font_text(sh,e,font)
   elif t=='line':sh=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*ppt_box([e['x1'],e['y1'],e['x2'],e['y2']]));sh.line.color.rgb=RGBColor.from_string(color(e.get('color'),'#617B8A')[1:]);sh.line.width=Pt(e.get('width',1))
   elif t=='polygon':
    pts=[(Inches(x/96),Inches(y/96)) for x,y in e['points']];fb=sl.shapes.build_freeform(*pts[0]);fb.add_line_segments(pts[1:],close=True);sh=fb.convert_to_shape();fill_line(sh,e)
   if sh is not None:
    suppress_theme_effects(sh);sh.name=e['id'];nodes[e['id']]=sh
  for e in deferred:
   a,b=nodes[e['from']],nodes[e['to']];cn=sl.shapes.add_connector(MSO_CONNECTOR.ELBOW if e.get('route')=='elbow' else MSO_CONNECTOR.STRAIGHT,0,0,Inches(1),Inches(1));cn.begin_connect(a,e['from_port']);cn.end_connect(b,e['to_port']);cn.name=e['id'];suppress_theme_effects(cn);cn.line.color.rgb=RGBColor.from_string(color(e.get('color'),'#31788C')[1:]);cn.line.width=Pt(e.get('width',1.5));ln=cn._element.spPr.get_or_add_ln()
   if e['directed']:z=OxmlElement('a:tailEnd');z.set('type','triangle');ln.append(z)
   # Place connectors below node elements but above background/art, as intended.
   tree=cn._element.getparent();tree.remove(cn._element);first_semantic=next((x for x in expanded if LAYERS[x['layer']]>=4 and x['id'] in nodes),None)
   if first_semantic:idx=tree.index(nodes[first_semantic['id']]._element);tree.insert(idx,cn._element)
   else:tree.append(cn._element)
  sl.notes_slide.notes_text_frame.text='\n'.join([s.get('notes',''),'SOURCE: '+', '.join(s['source_ids'])]+['CHART '+x['id']+': '+json.dumps(x['data'],ensure_ascii=False) for x in chart_manifest if x['slide']==si])
 prs.save(out);return chart_manifest

def render_html(sc,assets,out):
 # SVG markup is independently generated from the same scene; no screenshot deck.
 encoded={};esc=html.escape
 for k,p in assets.items():
  with Image.open(p) as im:fmt=im.format.lower()
  encoded[k]='data:image/'+fmt+';base64,'+base64.b64encode(p.read_bytes()).decode()
 def text(e):
  x,y,w,h=e['box'];align=e.get('align','left');j={'left':'flex-start','center':'center','right':'flex-end'}.get(align,'flex-start');return f'<foreignObject x="{x}" y="{y}" width="{w}" height="{h}"><div xmlns="http://www.w3.org/1999/xhtml" class="textnode" style="font-size:{e.get("size",14)*4/3}px;color:{color(e.get("color"),"#173447")};font-weight:{700 if e.get("bold") else 400};justify-content:{j};text-align:{align}">{esc(e.get("text",""))}</div></foreignObject>'
 def elem(e,by):
  t=e['type'];g='';attrs=f'data-id="{esc(e["id"],quote=True)}" data-stage="{e.get("stage",0)}" data-type="{t}" data-layer="{e["layer"]}"' 
  if t=='text':g=text(e)
  elif t in ('rect','ellipse'):
   x,y,w,h=e['box'];f=color(e['fill']) if e.get('fill') else 'none';s=color(e['stroke']) if e.get('stroke') else 'none';g=(f'<rect x="{x}" y="{y}" width="{w}" height="{h}"' if t=='rect' else f'<ellipse cx="{x+w/2}" cy="{y+h/2}" rx="{w/2}" ry="{h/2}"')+f' fill="{f}" stroke="{s}"/>';g+=text(e) if e.get('text') else ''
  elif t=='image':
   x,y,w,h=e['box'];g=f'<image x="{x}" y="{y}" width="{w}" height="{h}" preserveAspectRatio="xMidYMid {"slice" if e.get("fit")=="cover" else "meet"}" href="{encoded[e["asset"]]}"/>'
  elif t=='line':g=f'<line x1="{e["x1"]}" y1="{e["y1"]}" x2="{e["x2"]}" y2="{e["y2"]}" stroke="{color(e.get("color"),"#31788C")}" stroke-width="{e.get("width",1)*4/3}"/>'
  elif t=='polygon':g='<polygon points="'+' '.join(f'{x},{y}' for x,y in e['points'])+f'" fill="{color(e.get("fill"),"#FFFFFF")}" stroke="{color(e["stroke"]) if e.get("stroke") else "none"}"/>'
  elif t=='connector':
   def port(n,i):x,y,w,h=n['box'];return [(x+w/2,y),(x,y+h/2),(x+w/2,y+h),(x+w,y+h/2)][i]
   a,b=port(by[e['from']],e['from_port']),port(by[e['to']],e['to_port']);path=f'M {a[0]} {a[1]} L {b[0]} {b[1]}' if e.get('route')!='elbow' else f'M {a[0]} {a[1]} H {(a[0]+b[0])/2} V {b[1]} H {b[0]}';g=f'<path d="{path}" fill="none" stroke="{color(e.get("color"),"#31788C")}" stroke-width="{e.get("width",1.5)*4/3}"'+(' marker-end="url(#arrow)"' if e['directed'] else '')+'/>'
  elif t=='chart':g=''.join(elem(m,by) for m in chart_primitives(e))
  return f'<g {attrs}>{g}</g>'
 from apex62_interactive import payload as interactive_payload
 pages=[]
 for s in sc['slides']:
  by={e['id']:e for e in s['elements']};elements=sorted(s['elements'],key=lambda e:(LAYERS[e['layer']],0 if e['type']=='connector' else 1));pages.append({'title':s['message'],'svg':'<defs><marker id="arrow" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto"><path d="M0 0 L8 4 L0 8Z" fill="#31788C"/></marker></defs>'+''.join(elem(e,by) for e in elements),'notes':s.get('notes',''),'interactive_charts':interactive_payload(s['elements'])})
 template=Path(__file__).with_name('apex56_scene_runtime.html').read_text(encoding='utf-8');safe=json.dumps(pages,ensure_ascii=False).replace('<','\\u003c').replace('>','\\u003e').replace('&','\\u0026');template=template.replace('__SCENE_JSON__',safe).replace('__FONT_JSON__',json.dumps(sc['font']).replace('<','\\u003c'));Path(out).write_text(template,encoding='utf-8')

def render(spec,out):
 p=Path(spec).resolve();sc=load(p);assets=validate_scene(sc,p.parent);out=Path(out).resolve();check(not out.exists(),'output directory must be new');out.mkdir(parents=True);ppt=out/'scene_REVIEW_ONLY.pptx';h=out/'scene_REVIEW_ONLY.html';cm=render_pptx(sc,assets,ppt);render_html(sc,assets,h)
 from apex56_uxui import augment
 augment(h,out/'scene_REVIEW_ONLY_ux.html');save(out/'chart_manifest.json',cm);from apex59_scene_contract import audit
 review=audit(p,ppt,out/'scene_REVIEW_ONLY_ux.html');save(out/'scene-object-audit.json',review)
 r={'status':'BLOCKED' if review['errors'] else 'REVIEW_ONLY','scene_sha256':sha(p),'pptx_sha256':sha(ppt),'html_sha256':sha(out/'scene_REVIEW_ONLY_ux.html'),'charts':len(cm),'limits':'New reference renderer is not premium release-approved. No automatic visual critique, no locked-template import, no model attestation, no D3 migration claim. Apply baseline G1-G10 and actual production review.'};save(out/'report.json',r);return r
if __name__=='__main__':
 a=argparse.ArgumentParser();a.add_argument('scene');a.add_argument('--out',required=True);x=a.parse_args();print(json.dumps(render(x.scene,x.out),ensure_ascii=False))
