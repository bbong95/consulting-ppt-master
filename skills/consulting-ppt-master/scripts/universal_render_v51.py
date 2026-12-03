"""Standalone source-bound, topic-independent PPTX + embedded SVG/D3 HTML compiler.
The host agent must analyze uploaded inputs and construct a verified brief first.
Use the template-preserving renderer for locked customer master documents.
"""
import argparse,base64,json,math,hashlib
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches
from semantic_scene_v51 import Scene,compile_brief,NAVY,INK,WHITE,ICE
from layered_scene_v51 import shape

def render(brief,output_pptx,output_html,d3_path):
    brief=Path(brief);p=json.loads(brief.read_text(encoding='utf8')); assets={};checks=[]; scenes=[]
    if p.get('template_lock'):raise ValueError('locked master requires explicit source mapping through layered_scene_v51.py')
    if not p.get('title') or not p.get('slides'):raise ValueError('document title and slides required')
    for k,info in p.get('assets',{}).items():
        if not info.get('source') or not info.get('role'):raise ValueError('asset source and role required: '+k)
        f=brief.parent/info['path'];data=f.read_bytes();assets[k]='data:image/'+('jpeg' if f.suffix.lower() in ('.jpg','.jpeg') else 'png')+';base64,'+base64.b64encode(data).decode()
    prs=Presentation();prs.slide_width=Inches(1280/96);prs.slide_height=Inches(720/96)
    for i,spec in enumerate(p['slides'],1):
        elems,audit=compile_brief(spec);source=' / '.join(str(v) for v in spec['sources']);s=Scene(spec.get('dark',False));s.rect(0,0,1280,720,'081F36' if s.dark else 'F3F8FB');s.rect(0,0,1280,136,NAVY);s.text(40,15,1200,26,p.get('section',''),12,'A4D9EC',True);s.text(40,45,1200,76,spec['title'],32,WHITE,True,min_size=25);s.text(40,666,1140,30,'근거: '+source,11,s.muted,min_size=9);s.text(1180,666,60,30,f'{i:02}',14,s.ink,True,'right');content=s.elements+elems
        checks.append({'slide':i,'layout':spec['layout'],'sources':spec['sources'],'fit_flags':audit['fit_flags']+s.fit_flags})
        slide=prs.slides.add_slide(prs.slide_layouts[6]);
        for e in content:shape(slide,e,assets)
        slide.notes_slide.notes_text_frame.text=spec.get('notes','')+'\n근거: '+source
        scenes.append({'title':spec['title'],'note':spec.get('notes',''),'elements':content,'stages':spec.get('stages',[]),'pattern':spec['layout'],'dr':False})
    prs.save(output_pptx);runtime=Path(__file__).with_name('layered_runtime_v51.html').read_text(encoding='utf8');d3=Path(d3_path).read_text(encoding='utf8');Path(output_html).write_text(runtime.replace('/*__D3__*/',d3).replace('/*__SCENES__*/',json.dumps(scenes,ensure_ascii=False)).replace('/*__ASSETS__*/',json.dumps(assets)),encoding='utf8');return checks
if __name__=='__main__':
    from legacy_guard_v55 import guard
    guard()
    a=argparse.ArgumentParser();a.add_argument('brief');a.add_argument('--pptx',required=True);a.add_argument('--html',required=True);a.add_argument('--d3',default=str(Path(__file__).parent.parent/'assets/apex/d3.v3.min.js'));a.add_argument('--audit',required=True);x=a.parse_args();r=render(x.brief,x.pptx,x.html,x.d3);Path(x.audit).write_text(json.dumps(r,ensure_ascii=False,indent=2));print('DRAFT',len(r),'slides',sum(len(c['fit_flags']) for c in r),'estimated fit flags')
