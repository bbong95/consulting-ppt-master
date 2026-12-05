"""APEX 4.3 layered scene renderer. Source PPTX/HTML and manifest are explicit inputs.
Preserves declared template shapes; creates editable content objects and an independent D3 HTML.
Requires python-pptx, Pillow. This is a coordinate renderer, not an automatic designer.
"""
import argparse,base64,json,io,os,hashlib,re,zipfile,copy
from lxml import etree
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE,XL_LABEL_POSITION,XL_LEGEND_POSITION
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

def read_html(path):
 s=Path(path).read_text(); start=s.index('const SCENES=')+len('const SCENES='); scenes,n=json.JSONDecoder().raw_decode(s[start:]); a=s.index('ASSETS=',start+n)+7; assets,n2=json.JSONDecoder().raw_decode(s[a:]); d3=s[s.index('<script>')+8:s.index('</script>')]; return scenes,assets,d3

def rgb(c): return RGBColor.from_string(c.lstrip('#'))
def geometry(e):return tuple(Inches(e[k]) for k in ['x','y','w','h'])
def set_text(sh,e):
 tf=sh.text_frame;tf.clear();tf.margin_left=tf.margin_right=Inches(e.get('margin',0));tf.margin_top=tf.margin_bottom=0;tf.word_wrap=True;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
 for i,txt in enumerate(e.get('text','').split('\n')):
  p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}.get(e.get('align'),PP_ALIGN.LEFT);p.space_before=Pt(0);p.space_after=Pt(0);p.line_spacing=1.0;r=p.add_run();r.text=txt;r.font.name=e.get('office_face','NanumBarunGothic');r.font.size=Pt(int(e.get('size',16)));r.font.bold=(e.get('font_weight')==700 and e.get('office_face')==e.get('font_family')) if e.get('office_face') else e.get('bold',False);r.font.color.rgb=rgb(e.get('color','FFFFFF'));r._r.get_or_add_rPr().append(OxmlElement('a:ea'));r._r.rPr[-1].set('typeface',e.get('office_face','NanumBarunGothic'));cs=OxmlElement('a:cs');cs.set('typeface',r.font.name);r._r.rPr.append(cs)

def shape(sl,e,assets):
 if os.environ.get('APEX_PREMIUM_FONT') and e.get('text') and not e.get('office_face'):
  from typography_v55 import face
  f=face(e['text'],e.get('size',16),e.get('bold',False),e.get('font_role'),e.get('lang'));e.update(font_family=f['family'],font_weight=f['weight'],office_face=f['office_face'],font_full_name=f['full_name'])
 typ=e['type']; s=None
 if typ=='img':
  data=base64.b64decode(assets[e['asset']].split(',',1)[1]);s=sl.shapes.add_picture(io.BytesIO(data),*geometry(e));s.name='LAYER_'+e['asset'];s._element.nvPicPr.cNvPr.set('descr','텍스트 없는 개념 이미지 배경; 핵심 정보는 별도 편집형 객체')
 elif typ=='line':
  s=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*[Inches(e[k]) for k in ['x1','y1','x2','y2']]);s.line.color.rgb=rgb(e['color']);s.line.width=Pt(e.get('width',1.4));
 elif typ=='chart':
  from apex61_legacy_chart import chart_contract
  cc=chart_contract(e)
  data=CategoryChartData();data.categories=e['categories'];data.add_series(cc['series_name'],e['values']);s=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,*geometry(e),data);c=s.chart;c.has_legend=False;c.has_title=False;c.chart_style=10;c.value_axis.minimum_scale=0;c.value_axis.maximum_scale=cc['max'];c.value_axis.major_unit=cc['major_unit'];c.value_axis.tick_labels.font.size=Pt(9);c.category_axis.tick_labels.font.size=Pt(12);c.category_axis.reverse_order=True;c.category_axis.tick_labels.font.name='Pretendard' if os.environ.get('APEX_PREMIUM_FONT') else 'NanumBarunGothic';c.value_axis.tick_labels.font.name=c.category_axis.tick_labels.font.name;c.category_axis.tick_labels.font.color.rgb=rgb('243C54');c.value_axis.tick_labels.font.color.rgb=rgb('526B80');c.plots[0].gap_width=45;c.plots[0].has_data_labels=True;c.plots[0].data_labels.position=XL_LABEL_POSITION.OUTSIDE_END;c.plots[0].data_labels.font.name=c.category_axis.tick_labels.font.name;c.plots[0].data_labels.font.size=Pt(12);c.plots[0].data_labels.font.bold=True;c.plots[0].data_labels.number_format=cc['number_format'];c.series[0].format.fill.solid();c.series[0].format.fill.fore_color.rgb=rgb('0B739C');c.series[0].format.line.fill.background()
 elif typ in ['rect','circle','text','chevron']:
  if typ=='text':s=sl.shapes.add_textbox(*geometry(e))
  else:
   s=sl.shapes.add_shape({'rect':MSO_SHAPE.ROUNDED_RECTANGLE if e.get('r') else MSO_SHAPE.RECTANGLE,'circle':MSO_SHAPE.OVAL,'chevron':MSO_SHAPE.CHEVRON}[typ],*geometry(e));
   if e.get('fill'):
    s.fill.solid();s.fill.fore_color.rgb=rgb(e['fill'])
    if 'fillAlpha' in e:
     sf=s._element.spPr.solidFill;cl=sf[0];alpha=OxmlElement('a:alpha');alpha.set('val',str(round(e['fillAlpha']*1000)));cl.append(alpha)
   else:s.fill.background()
   if e.get('stroke'):s.line.color.rgb=rgb(e['stroke']);s.line.width=Pt(e.get('strokeWidth',1))
   else:s.line.fill.background()
   if typ=='rect' and e.get('r'):
    try:s.adjustments[0]=min(.18,e['r'])
    except Exception:pass
  if e.get('text'):set_text(s,e)
 else: raise ValueError(typ)
 if typ!='img':s.name='EDITABLE_'+e.get('id',typ)
 return s

def restore_master_bytes(source,target):
 """Restore only source master/layout/theme XML whose canonical XML and relationship mappings match.
 No changes are made to semantic differences; downstream G1 catches those.
 """
 target=Path(target);temp=target.with_suffix('.mastertmp.pptx');restored=[]
 def relpath(n):
  q=Path(n);return str(q.parent/'_rels'/(q.name+'.rels'))
 def canonical(z,n):return etree.tostring(etree.fromstring(z.read(n)),method='c14n')
 def relset(z,n):return sorted(tuple(sorted(e.attrib.items())) for e in etree.fromstring(z.read(n)))
 with zipfile.ZipFile(source) as src,zipfile.ZipFile(target) as dst,zipfile.ZipFile(temp,'w',compression=zipfile.ZIP_DEFLATED) as out:
  for entry in dst.infolist():
   n=entry.filename;data=dst.read(n)
   if re.fullmatch(r'ppt/(slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+|theme/theme\d+)\.xml',n) and n in src.namelist() and canonical(src,n)==canonical(dst,n):
    rp=relpath(n);same=(rp not in src.namelist() and rp not in dst.namelist()) or (rp in src.namelist() and rp in dst.namelist() and relset(src,rp)==relset(dst,rp))
    if same:data=src.read(n);restored.append(n)
   out.writestr(entry,data)
 os.replace(temp,target);return restored

def main(manifest,pptx,html):
 m=json.loads(Path(manifest).read_text());base=Path(manifest).parent;orig,assets,d3=read_html(base/m['source_html']);p=Presentation(base/m['source_pptx']);scenes=[]
 for name,path in m['assets'].items():
  b=(base/path).read_bytes();assets[name]='data:image/'+('jpeg' if path.lower().endswith(('.jpg','.jpeg')) else 'png')+';base64,'+base64.b64encode(b).decode()
 if len(p.slides)!=len(m['slides']):raise ValueError('slide count mismatch')
 for i,(sl,plan) in enumerate(zip(p.slides,m['slides'])):
  old=list(sl.shapes); keep=plan['keep']; retained=[old[j] for j in keep];
  for j,s in enumerate(old):
   if j not in keep:s._element.getparent().remove(s._element)
  if plan.get('source_override'):
   for sh in retained:
    if sh.has_text_frame and sh.text.startswith('근거:'):
     p0=sh.text_frame.paragraphs[0];p0.runs[0].text='근거: '+plan['source_override'];
     for rr in list(p0.runs)[1:]:rr.text=''
  new=[]
  for e in plan['elements']:
   sh=shape(sl,e,assets);new.append(sh)
  # background is separately replaceable; place behind all protected content but above original body fill if necessary.
  bg=new[0]; tree=sl.shapes._spTree; tree.remove(bg._element);index=plan.get('bg_insert',0); target=retained[index]._element if index<len(retained) else new[1]._element;target.addprevious(bg._element)
  # native fade transition (static slide content remains intact); playback verification separate.
  try:
   root=sl._element; oldtrans=root.find('{http://schemas.openxmlformats.org/presentationml/2006/main}transition')
   if oldtrans is not None:root.remove(oldtrans)
   tr=OxmlElement('p:transition');tr.set('spd','med');tr.append(OxmlElement('p:fade'));root.append(tr)
  except Exception:pass
  hkeep=plan.get('html_keep',keep); origels=[orig[i]['elements'][j] for j in hkeep]; origels=copy.deepcopy(origels)
  if plan.get('source_override'):
   for e in origels:
    if (e.get('text') or '').startswith('근거:'):e['text']='근거: '+plan['source_override']
  origels.insert(index,plan['elements'][0]); els=origels+plan['elements'][1:];scenes.append({**{k:v for k,v in orig[i].items() if k!='elements'},'elements':els,'stages':plan.get('stages',[]),'pattern':plan.get('pattern',''),'dr':plan.get('dr',False),'dr_config':plan.get('dr_config')})
 p.save(pptx);restore_master_bytes(base/m['source_pptx'],pptx)
 # Only embed used assets; native SVG/D3 renderer, no rendered slide screenshots.
 used={e['asset'] for sc in scenes for e in sc['elements'] if e['type']=='img'};assets={k:v for k,v in assets.items() if k in used}; template=Path(__file__).with_name('layered_runtime_v55.html' if os.environ.get('APEX_PREMIUM_FONT') else 'layered_runtime_v51.html').read_text(); Path(html).write_text(template.replace('/*__APEX_FONT_CSS__*/',__import__('typography_v55').css_local() if os.environ.get('APEX_PREMIUM_FONT') else '').replace('/*__D3__*/',d3).replace('/*__SCENES__*/',json.dumps(scenes,ensure_ascii=False)).replace('/*__ASSETS__*/',json.dumps(assets)),encoding='utf-8')
if __name__=='__main__':
 from legacy_guard_v55 import guard
 guard()
 a=argparse.ArgumentParser();a.add_argument('manifest');a.add_argument('--pptx',required=True);a.add_argument('--html',required=True);x=a.parse_args();main(x.manifest,x.pptx,x.html)
