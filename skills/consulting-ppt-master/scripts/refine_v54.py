"""Build actual relation-preserving candidate decks; render and screen them.
All candidate decks remain DRAFT. No artificial aesthetics scores or release approval.
"""
import argparse,copy,hashlib,json,os,shutil,subprocess,tempfile,re,base64
from pathlib import Path
import fitz
from pptx import Presentation
from pptx.util import Inches
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image,ImageOps,ImageDraw
from editorial_scene_v54 import FAMILIES,THEMES,scene_for,validate_graph
from visual_screen_v54 import paint_order_risks
from editorial_scene_v52 import check_elements
from evidence_v52 import verify,digest,norm,local
from layered_scene_v51 import shape
from universal_render_v52 import safe_json

def check_visible(page,expected):
    actual=norm(page.get_text());return [x for x in expected if norm(x) not in actual]

def candidate_specs(spec):
    if spec.get('layout') not in FAMILIES:raise ValueError('relation not supported by automatic search; supply three custom scenes')
    if spec['layout']=='formula' and not spec.get('output'):raise ValueError('additive result required')
    return FAMILIES[spec['layout']]

def remove_effect(sh,e):
    if e['type'] not in ('rect','circle','line','chevron'):return
    sppr=sh._element.spPr
    if sppr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst') is None:sppr.append(OxmlElement('a:effectLst'))
    style=sh._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}style')
    if style is not None:
        ref=style.find('{http://schemas.openxmlformats.org/drawingml/2006/main}effectRef')
        if ref is not None:ref.set('idx','0')

def run(brief,out,theme='editorial',d3=None,lo='libreoffice'):
    brief=Path(brief).resolve();out=Path(out).resolve();out.mkdir(parents=True,exist_ok=True)
    b=json.loads(brief.read_text());proof=verify(b,brief.parent)
    if proof['errors']:raise ValueError('source binding: '+str(proof['errors']))
    if b.get('template_lock'):raise ValueError('locked master: render with protected-coordinate path; do not regenerate')
    if theme not in THEMES:raise ValueError('unknown theme')
    if not b.get('slides'):raise ValueError('no slides')
    assets={};asset_ratios={}
    for key,a in b.get('assets',{}).items():
        f=local(brief.parent,a['path'])
        if a.get('sha256')!=digest(f) or not a.get('role') or not a.get('source'):raise ValueError('asset provenance incomplete')
        with Image.open(f) as im:
            if im.format not in ('PNG','JPEG'):raise ValueError('unsupported image')
            mime='png' if im.format=='PNG' else 'jpeg';asset_ratios[key]=im.width/im.height
        assets[key]='data:image/'+mime+';base64,'+base64.b64encode(f.read_bytes()).decode()
    prs=Presentation();prs.slide_width=Inches(1280/96);prs.slide_height=Inches(720/96);scenes=[];entries=[]
    for i,sp in enumerate(b['slides'],1):
        variants=candidate_specs(sp);sp=dict(sp)
        is_graph=sp['layout'] in ('network','hierarchy','cycle')
        if is_graph:validate_graph(sp)
        if sp.get('asset'):
            if sp['asset'] not in assets or not sp.get('asset_caption'):raise ValueError('asset role/caption required')
            sp['asset_aspect']=asset_ratios[sp['asset']]
        for v in variants:
            s=scene_for(sp,theme,v);t=THEMES[theme]
            s.text(48,675,1100,22,'SOURCE  '+' / '.join(sp['evidence_ids']),10,t['muted'],min_size=10)
            s.text(1172,675,60,22,f'{i:02}',12,t['muted'],True,'right',min_size=11)
            check_elements(s.elements)
            if s.fit_flags:
                entries.append(dict(source_slide=i,variant=v,status='REJECTED_BEFORE_RENDER',fit_flags=s.fit_flags));continue
            slide=prs.slides.add_slide(prs.slide_layouts[6]);expected=[]
            for j,e in enumerate(s.elements):
                e['id']=f's{i:03}-{v}-{j:03}';sh=shape(slide,e,assets);remove_effect(sh,e)
                if e['type']=='text' and e.get('text'):expected.append(e['text'])
            stages=[e['label'] for e in sp['edges']] if is_graph else [a['title'] for a in sp['items']]
            if sp['layout']=='formula':stages.append(sp['output'])
            note='검증용 디자인 후보 / '+v+'\n'+sp['decision']+'\n'+sp.get('notes','')
            if is_graph:
                note+='\n노드: '+ ' / '.join(a['title']+': '+a.get('detail','') for a in sp['items'])
                note+='\n상태: '+ ' / '.join(st['name']+': '+st['description']+' ('+', '.join(st['active_edges'])+')' for st in sp.get('states',[]))
            slide.notes_slide.notes_text_frame.text=note
            scenes.append(dict(title=sp['title'],note=note,elements=s.elements,stages=stages,pattern=sp['layout'],dr=False,states=sp.get('states',[]) if is_graph else []))
            entries.append(dict(source_slide=i,variant=v,status='RENDER_PENDING',page=len(prs.slides),expected=expected,element_count=len(s.elements)))
    if not scenes:raise ValueError('no renderable candidates; revise source-bound brief')
    ppt=out/'candidates.pptx';html=out/'candidates.html';pdf=out/'candidates.pdf';prs.save(ppt)
    root=Path(__file__).resolve().parent;d3=Path(d3) if d3 else root.parent/'assets/apex/d3.v3.min.js';lib=d3.read_text(encoding='utf8')
    if len(lib)<50000 or 'd3' not in lib:raise ValueError('D3 bundle invalid')
    runtime=(root/('layered_runtime_v55.html' if os.environ.get('APEX_PREMIUM_FONT') else 'layered_runtime_v54.html')).read_text(encoding='utf8');
    if os.environ.get('APEX_PREMIUM_FONT'):
        from typography_v55 import css_local
        runtime=runtime.replace('/*__APEX_FONT_CSS__*/',css_local())
    html.write_text(runtime.replace('/*__D3__*/',lib).replace('/*__SCENES__*/',safe_json(scenes)).replace('/*__ASSETS__*/',safe_json(assets)),encoding='utf8')
    # A real renderer must exist, and a failure blocks screening rather than silently using a mock.
    lo=lo if lo and lo!='libreoffice' else (__import__('apex_platform').find_libreoffice() or lo)
    if not shutil.which(lo) and not Path(str(lo)).is_file():raise RuntimeError('LibreOffice unavailable; host render required')
    pdf.unlink(missing_ok=True)
    with tempfile.TemporaryDirectory() as prof:
        r=subprocess.run([lo,'-env:UserInstallation='+Path(prof).as_uri(),'--headless','--convert-to','pdf','--outdir',str(out),str(ppt)],capture_output=True,text=True,timeout=180)
        if r.returncode or not pdf.is_file():raise RuntimeError('render failed: '+r.stdout+r.stderr)
    rows=[]
    with fitz.open(pdf) as doc:
        if len(doc)!=len(scenes):raise ValueError('render page count mismatch')
        for e in entries:
            if 'page' not in e:continue
            p=doc[e['page']-1];f=out/f"slide-{e['source_slide']:03}-{e['variant']}.png";p.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False).save(f)
            expected=e.pop('expected');missing=check_visible(p,expected);risks=paint_order_risks(p)
            if os.environ.get('APEX_PREMIUM_FONT'):
                names=sorted({sp['font'] for bl in p.get_text('dict')['blocks'] if 'lines' in bl for ln in bl['lines'] for sp in ln['spans'] if sp.get('text','').strip()});bad=[name for name in names if 'Pretendard' not in name]
                if bad:missing.append('ACTUAL_FONT_FALLBACK: '+str(bad))
            e.update(status='RENDER_TEXT_PASS' if not missing and not risks else 'RENDER_TEXT_BLOCKED',missing_text=missing,paint_order_risks=risks,render_file=f.name,sha256=digest(f),checked_text_count=len(expected));rows.append((e,f))
    # Contact sheet assembled from actual PDF rasterizations, not pre-render mockups.
    thumb_w=640;thumb_h=360;grid=Image.new('RGB',(3*thumb_w+40, len(b['slides'])*(thumb_h+44)+20),'#E6EBEF');draw=ImageDraw.Draw(grid)
    for e,f in rows:
        slot=list(FAMILIES[b['slides'][e['source_slide']-1]['layout']]).index(e['variant']);x=10+slot*(thumb_w+10);y=10+(e['source_slide']-1)*(thumb_h+44);draw.text((x,y),f"S{e['source_slide']:02} / {e['variant']} / {e['status']}",fill='#19384B');im=Image.open(f).convert('RGB');im.thumbnail((thumb_w,thumb_h));grid.paste(im,(x,y+22))
    grid.save(out/'contact-sheet.jpg',quality=92)
    groups=[]
    for i in range(1,len(b['slides'])+1):
        valid=[e['variant'] for e in entries if e['source_slide']==i and e['status']=='RENDER_TEXT_PASS'];groups.append(dict(slide=i,render_pass=valid,eligible_for_visual_review=len(valid)>=3,selected=None))
    report=dict(verdict='DRAFT_VISUAL_REVIEW_REQUIRED',source_proof=proof,theme=theme,brief_sha256=digest(brief),source_file_hashes={e['file']:e['sha256'] for e in b['evidence']},groups=groups,candidates=entries,files={p.name:digest(p) for p in (ppt,html,pdf)},limits=['text extraction does not prove visual legibility, image semantics or aesthetics','selection and G1–G10 must be independently verified','supports nine layouts; graph nodes/edges/scenarios are authored inputs, not automatically inferred; paint-order checks flag only fully covered spans'])
    (out/'refinement-report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8');return report

if __name__=='__main__':
    from legacy_guard_v55 import guard
    guard()
    p=argparse.ArgumentParser();p.add_argument('brief');p.add_argument('--out',required=True);p.add_argument('--theme',choices=list(THEMES),default='editorial');p.add_argument('--d3');p.add_argument('--lo',default='libreoffice');x=p.parse_args();r=run(x.brief,x.out,x.theme,x.d3,x.lo);print(r['verdict'],r['groups'])
