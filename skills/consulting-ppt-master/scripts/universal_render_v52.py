"""Verified-source editorial rendering. Does not replace locked-template renderer or release audit."""
import argparse,base64,json,re,hashlib
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pptx.oxml.xmlchemy import OxmlElement
from semantic_scene_v51 import Scene,NAVY,WHITE
from layered_scene_v51 import shape
from editorial_scene_v52 import compile_editorial,check_spec,check_elements
from evidence_v52 import verify,local,digest,require

def safe_json(data):return json.dumps(data,ensure_ascii=False).replace('<','\\u003c').replace('>','\\u003e').replace('&','\\u0026').replace('\u2028','\\u2028').replace('\u2029','\\u2029')

def render(brief,out_pptx,out_html,d3):
    p=Path(brief);b=json.loads(p.read_text());proof=verify(b,p.parent)
    if proof['errors']:raise ValueError('; '.join(proof['errors']))
    if b.get('template_lock'):raise ValueError('locked template must use explicit protected mapping; do not recreate')
    assets={};specs=b.get('slides',[]);require(specs and b.get('title'),'document title/slides required')
    for k,a in b.get('assets',{}).items():
        f=local(p.parent,a['path']);require(a.get('source') and a.get('role') and a.get('sha256')==digest(f),'asset metadata/hash missing')
        with Image.open(f) as im:
            require(im.format in ('JPEG','PNG'),'asset must be PNG/JPEG');mime='jpeg' if im.format=='JPEG' else 'png';ratio=im.width/im.height
        assets[k]='data:image/'+mime+';base64,'+base64.b64encode(f.read_bytes()).decode();a['actual_aspect']=ratio
    prs=Presentation();prs.slide_width=Inches(1280/96);prs.slide_height=Inches(720/96);scenes=[];audit=[];evidence={e['id']:e for e in b['evidence']}
    for i,raw in enumerate(specs,1):
        sp=dict(raw);sp['sources']=[f"{evidence[e]['file']} / {evidence[e]['locator']['kind']} {evidence[e]['locator']['index']}" for e in sp['evidence_ids']];check_spec(sp)
        if sp['layout']=='feature':
            a=b['assets'][sp['asset']];sp['asset_aspect']=a['actual_aspect']
        els,q=compile_editorial(sp);s=Scene(sp.get('dark',False));s.rect(0,0,1280,720,'081F36' if s.dark else 'F3F8FB');s.rect(0,0,1280,136,NAVY);s.text(40,15,1200,26,b.get('section',''),12,'A4D9EC',True);s.text(40,42,1200,84,sp['title'],31,WHITE,True,min_size=24)
        src=' / '.join(sp['evidence_ids']);s.text(40,665,1140,30,'SOURCE  '+src,11,s.muted,min_size=10);s.text(1180,665,60,30,f'{i:02}',14,s.ink,True,'right');content=s.elements+els
        for j,e in enumerate(content):
            e['id']=f's{i:03}-{j:03}'
            if e['type']=='img':
                ar=b['assets'][e['asset']]['actual_aspect'];require(abs((e['w']/e['h'])/ar-1)<.01,'image distortion')
        check_elements(content);flags=q['fit_flags']+s.fit_flags
        if flags:raise ValueError(f'slide {i} text fit: redesign, split or shorten supported text: {flags}')
        sl=prs.slides.add_slide(prs.slide_layouts[6]);
        for e in content:
            sh=shape(sl,e,assets)
            if e["type"] in ("rect","circle","chevron","line"):
                # Explicit flat artwork; avoid unwanted default theme shadow or bevel.
                sppr=sh._element.spPr; existing=sppr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst")
                if existing is None:sppr.append(OxmlElement("a:effectLst"))
                style=sh._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
                if style is not None:
                    ref=style.find("{http://schemas.openxmlformats.org/drawingml/2006/main}effectRef")
                    if ref is not None:ref.set("idx","0")
        notes=sp.get('notes','')+'\n청중 판단: '+sp['decision']+'\n근거: '+' / '.join(sp['sources']);sl.notes_slide.notes_text_frame.text=notes
        stages=sp.get('stages') or [x.get('title',str(j+1)) for j,x in enumerate(sp.get('items',[]))];stages=list(stages);max_stage=max([e.get('stage',-1) for e in content],default=-1)
        while len(stages)<=max_stage:stages.append(sp.get('output','검토 결과') if len(stages)==max_stage else '항목 '+str(len(stages)+1))
        scenes.append(dict(title=sp['title'],note=notes,elements=content,stages=stages,pattern=sp['layout'],dr=False));audit.append(dict(slide=i,layout=sp['layout'],evidence_ids=sp['evidence_ids'],fit_flags=flags,element_count=len(content)))
    prs.save(out_pptx);runtime=Path(__file__).with_name('layered_runtime_v51.html').read_text();lib=Path(d3).read_text();require('d3' in lib and len(lib)>50000,'actual D3 bundle required');Path(out_html).write_text(runtime.replace('/*__D3__*/',lib).replace('/*__SCENES__*/',safe_json(scenes)).replace('/*__ASSETS__*/',safe_json(assets)),encoding='utf8')
    return dict(verdict='DRAFT',source_proof=proof,slides=audit,pptx_sha256=digest(out_pptx),html_sha256=digest(out_html),limitations=['structural/source checks only; actual full render and G1–G10 release checks required'])
if __name__=='__main__':
    from legacy_guard_v55 import guard
    guard()
    a=argparse.ArgumentParser();a.add_argument('brief');a.add_argument('--pptx',required=True);a.add_argument('--html',required=True);a.add_argument('--d3',default=str(Path(__file__).parent.parent/'assets/apex/d3.v3.min.js'));a.add_argument('--audit',required=True);x=a.parse_args();r=render(x.brief,x.pptx,x.html,x.d3);Path(x.audit).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(r['verdict'],len(r['slides']),'slides')
