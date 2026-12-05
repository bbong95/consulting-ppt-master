"""Strict cross-gate evidence checks. Never certifies identity or model provenance.
Legacy gates still run. Reference fixtures cannot qualify as a native file/browser release.
"""
from pathlib import Path
import base64,hashlib,math,collections,re,tempfile
from apex56_integrity import sha,load,save
from apex_platform import find_chromium, is_reparse_link

def need(ok,msg):
    if not ok:raise ValueError(msg)

def input_file(root,name):
    root=Path(root).resolve();need(isinstance(name,str) and name and '\\' not in name and not re.match(r'^[A-Za-z]:',name),'invalid evidence path')
    p=Path(name);need(not p.is_absolute() and '..' not in p.parts,'evidence path must be relative and contained');f=root/p
    for q in [f,*f.parents]:
        if q==root:break
        if is_reparse_link(q):raise ValueError('symlink evidence rejected')
    f=f.resolve();f.relative_to(root);need(f.is_file(),'missing evidence file: '+name);return f

def image_hash(path):
    from PIL import Image
    with Image.open(path) as im:need(im.format in ('PNG','JPEG'),'invalid rendered image');im.verify()
    return sha(path)

def verify_pdf_screen(pdf,visual,run_root):
    """Reproduce the actual PDF screen. A hash of an unrelated image is not render evidence.
    Replay with the same current renderer and compare pixel bytes and the complete risk inventory.
    """
    from apex56_visual_qa import scan
    from PIL import Image
    root=Path(run_root).resolve();before=sha(pdf)
    need(visual.get('pdf_sha256')==before,'visual PDF hash mismatch')
    with tempfile.TemporaryDirectory(prefix='apex64-pdf-replay-') as td:
        current=scan(pdf,Path(td))
        old=visual.get('pages',[]);new=current['pages']
        need(len(old)==len(new) and len(new)>0,'visual page count mismatch')
        for a,b in zip(old,new):
            need(a.get('slide')==b['slide'],'visual page order mismatch')
            path=Path(a['image']);need(path.is_absolute(),'visual image must have absolute path');path=path.absolute();path.relative_to(root)
            f=input_file(root,path.relative_to(root).as_posix())
            need(image_hash(f)==a['sha256'],'visual image file hash mismatch')
            with Image.open(f) as im, Image.open(b['image']) as actual:
                x=im.convert('RGB');y=actual.convert('RGB')
                need(x.size==y.size and x.tobytes()==y.tobytes(),'render pixels do not match actual PDF: '+str(b['slide']))
            for k in ('fonts','span_count','image_count','fingerprint'):
                need(a.get(k)==b[k],'visual metadata mismatch: '+k)
        for k in ('warnings','critical','status'):
            need(visual.get(k)==current[k],'visual risk inventory differs from fresh PDF replay: '+k)
        need(not current['critical'],'fresh PDF has critical risks')
    need(sha(pdf)==before,'PDF changed during replay')
    return {'status':'PDF_PIXEL_REPLAY_PASS_ONLY','pdf_sha256':before,'pages':len(new),'warning_count':len(current['warnings'])}

def reject_fixture_records(records):
    """Reject explicitly marked synthetic evidence, even if its legacy structural gate passes.
    Absence of the marker is NOT authentication of a real reviewer or model.
    """
    def walk(v):
        if isinstance(v,dict):
            need(not any(v.get(k) is True for k in ('fixture_only','synthetic','test_only')),'synthetic evidence cannot authorize release')
            for x in v.values():walk(x)
        elif isinstance(v,list):
            for x in v:walk(x)
    for record in records:walk(record)


def screen_binding(screen,artifacts,run_root):
    hashes={k:sha(p) for k,p in artifacts.items()}
    need(screen.get('artifacts')==hashes and not screen.get('errors'),'stale or failed final screen')
    v=screen.get('visual',{});need(v.get('pdf_sha256')==hashes['pdf'] and not v.get('critical'),'PDF screen stale or critical')
    b=screen.get('browser',{});need(b.get('html_sha256')==hashes['html'] and b.get('status')=='BROWSER_SCREEN_PASS_ONLY' and b.get('checks',{}).get('file_direct_open') is True and not b.get('errors') and not b.get('external_requests') and not b.get('js_errors'),'actual direct browser verification required; content-only not accepted')
    output=screen.get('output',{});need(output.get('pptx_sha256')==hashes['pptx'] and output.get('pdf_sha256')==hashes['pdf'] and not output.get('errors'),'actual output text check stale or failed')
    from pptx import Presentation
    import fitz
    n=len(Presentation(artifacts['pptx']).slides)
    with fitz.open(artifacts['pdf']) as d:need(len(d)==n and n>0,'actual PDF/PPTX page mismatch')
    pages=v.get('pages',[]);need([p.get('slide') for p in pages]==list(range(1,n+1)),'incomplete render screen pages')
    need([p.get('slide') for p in b.get('pages',[])]==list(range(1,n+1)) and all(not p.get('missing') and p.get('overflow')==0 for p in b['pages']),'incomplete final browser pages')
    need([p.get('slide') for p in output.get('pages',[])]==list(range(1,n+1)) and all(not p.get('missing') and not p.get('dots') for p in output['pages']),'incomplete actual text check')
    pagehashes=[];root=Path(run_root).resolve()
    for p in pages:
        f=Path(p['image']);need(f.is_absolute() and not is_reparse_link(f),'invalid screen image path');f.resolve().relative_to(root);need(image_hash(f)==p['sha256'],'actual render image changed');pagehashes.append(p['sha256'])
    verify_pdf_screen(artifacts['pdf'],v,root)
    from apex65_provenance import verify_pptx_pdf
    verify_pptx_pdf(artifacts['pptx'],artifacts['pdf'])
    return hashes,pagehashes

def specialist_contract(review,hashes,pagehashes):
    need(review.get('artifact_hashes')==hashes,'review final hashes mismatch')
    for k in ('semantic_review','office_editability_review','visual_review'):
        need(review.get(k)=='PASS','specialist explicit PASS required: '+k)
    need([p.get('render_sha256') for p in sorted(review.get('pages',[]),key=lambda x:x.get('slide',0))]==pagehashes,'specialist render hashes mismatch')

def manifest_assets(m,root):
    need(isinstance(m.get('assets'),dict),'asset map required')
    return {k:sha(input_file(root,v)) for k,v in m['assets'].items()}

def layer_composition_binding(layer_path,composition_path,pptx,html):
    """Bind G9's entire scene and asset bytes to G8 and actual final layer objects.
    Strict for the supported legacy layered contract. Other production schemas need an adapter;
    never silently pass them with an unrelated G8/G9 manifest.
    """
    from layered_scene_v43 import read_html
    from pptx import Presentation
    l=load(layer_path);c=load(composition_path);lr=Path(layer_path).parent;cr=Path(composition_path).parent
    lp=input_file(lr,l.get('source_pptx'));lh=input_file(lr,l.get('source_html'))
    source=Presentation(lp);p=Presentation(pptx);oldsc,_,_=read_html(lh);hs,ha,_=read_html(html)
    la=manifest_assets(l,lr);ca=manifest_assets(c,cr);need(la==ca,'G8/G9 asset bytes mismatch')
    ls=l.get('slides',[]);cs=c.get('slides',[]);need(len(ls)==len(cs)==len(p.slides)==len(hs)==len(source.slides)==len(oldsc) and len(ls)>0,'G8/G9 final slide count mismatch')
    need([x.get('slide') for x in sorted(c.get('composition',[]),key=lambda x:x.get('slide',0))]==list(range(1,len(ls)+1)),'G9 composition slide coverage incomplete')
    for i,(a,b,sl,old,hsc,osc) in enumerate(zip(ls,cs,p.slides,source.slides,hs,oldsc),1):
        es=a.get('elements',[]);need(es and es==b.get('elements'),'G8/G9 scene geometry/data mismatch: '+str(i))
        ids=[e.get('id') for e in es];need(all(isinstance(k,str) and k for k in ids) and len(set(ids))==len(ids),'duplicate/missing scene IDs')
        keep=a.get('keep');hk=a.get('html_keep',keep);idx=a.get('bg_insert',0)
        for seq,n in ((keep,len(old.shapes)),(hk,len(osc['elements']))):need(isinstance(seq,list) and all(type(k) is int and 0<=k<n for k in seq) and len(set(seq))==len(seq),'invalid protected indexes')
        need(type(idx) is int and 0<=idx<=len(hk),'invalid background insert')
        planned=[osc['elements'][j] for j in hk];planned.insert(idx,es[0]);planned+=es[1:]
        need(planned==hsc.get('elements'),'actual HTML scene differs from G8 original+overlay: '+str(i))
        # Exact ordered inventory: reject extra or duplicate editable objects and undeclared protected shapes.
        protected=[old.shapes[j].name for j in keep];need(keep==sorted(keep),'protected PPTX order must be explicit original order')
        protected.insert(idx,'LAYER_'+es[0]['asset']);expected_names=protected+['EDITABLE_'+e['id'] for e in es[1:]]
        need(collections.Counter(s.name for s in sl.shapes)==collections.Counter(expected_names),'undeclared, missing or duplicate actual PPTX shapes: '+str(i))
        need([s.name for s in sl.shapes]==expected_names,'actual PPTX paint/layer order mismatch: '+str(i))
        for e in es:
            name='LAYER_'+e['asset'] if e['type']=='img' else 'EDITABLE_'+e['id'];matches=[s for s in sl.shapes if s.name==name];need(len(matches)==1,'ambiguous actual shape '+name);s=matches[0]
            if e['type']!='line':
                need(all(math.isclose(getattr(s,k)/914400,float(e[q]),rel_tol=0,abs_tol=.002) for k,q in [('left','x'),('top','y'),('width','w'),('height','h')]),'actual PPTX geometry mismatch: '+name)
            else:
                need(all(hasattr(s,k) and math.isclose(getattr(s,k)/914400,float(e[q]),rel_tol=0,abs_tol=.002) for k,q in [('begin_x','x1'),('begin_y','y1'),('end_x','x2'),('end_y','y2')]),'actual PPTX line geometry mismatch: '+name)
            if e.get('text'):need(s.has_text_frame and s.text==e['text'],'actual text mismatch: '+name)
            if e['type']=='img':
                need(e['asset'] in la and hashlib.sha256(s.image.blob).hexdigest()==la[e['asset']],'actual PPTX image mismatch');need(hashlib.sha256(base64.b64decode(ha[e['asset']].split(',',1)[1],validate=True)).hexdigest()==la[e['asset']],'actual HTML image mismatch')
    return {'status':'CROSS_GATE_BINDING_PASS_ONLY','slide_count':len(ls),'asset_hashes':la,'source_hashes':{'pptx':sha(lp),'html':sha(lh)}}

def composition_review_contract(review,hashes,pagehashes):
    need(review.get('artifact_hashes')==hashes and review.get('render_sha256s')==pagehashes,'G9 professional review not bound to current final renders')
    for k in ('reference_comparison','all_slide_full_size_review','independent_visual_review','core_candidate_comparison','post_fix_full_render'):
        need(review.get(k)=='PASS','G9 review incomplete: '+k)

def fresh_layer_browser(html,output,content_only=False):
    """Actual final HTML replay, not supplied boolean records. Direct open is mandatory for release.
    Content-only mode is a separate diagnostic and deliberately cannot authorize a release.
    """
    from playwright.sync_api import sync_playwright
    from layered_scene_v43 import read_html
    p=Path(html).resolve();before=sha(p);scenes,_,_=read_html(p);errors=[];net=[];rows=[];focus=[];keyboard_next=False;keyboard_home=False;direct=False
    with sync_playwright() as pw:
        b=pw.chromium.launch(executable_path=find_chromium(),args=['--no-sandbox']);ctx=b.new_context(offline=True,viewport={'width':1280,'height':850},reduced_motion='reduce');page=ctx.new_page();page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:net.append(r.url) if not (r.url.startswith(('data:','blob:','about:')) or (not content_only and r.url==p.as_uri() and r.resource_type=='document')) else None)
        try:
            if content_only:page.set_content(p.read_text(encoding='utf8'),wait_until='load',timeout=20000)
            else:page.goto(p.as_uri(),wait_until='load',timeout=20000);direct=page.url==p.as_uri();need(direct,'not the exact file URI')
            page.wait_for_selector('#view',timeout=5000);page.evaluate('document.fonts.ready');need(page.locator('#jump option').count()==len(scenes),'slide count mismatch')
            for i,s in enumerate(scenes):
                page.select_option('#jump',str(i));body=page.locator('#view').text_content();from apex56_integrity import norm
                missing=[e['text'] for e in s.get('elements',[]) if e.get('text') and norm(e['text']) not in norm(body)];overflow=page.locator('#view .textnode').evaluate_all('(xs)=>xs.some(x=>x.scrollHeight>x.clientHeight+2||x.scrollWidth>x.clientWidth+2)');rows.append({'slide':i+1,'overflow':overflow,'missing':missing})
                if s.get('stages') and len({e.get('stage') for e in s.get('elements',[]) if 'stage' in e})>1:
                    page.locator('#focus').click();dim=page.locator('#view g[data-stage]').evaluate_all('(xs)=>xs.some(x=>x.getAttribute("data-stage")!==""&&Number(getComputedStyle(x).opacity)<0.5)');focus.append(dim)
            page.select_option('#jump','0');page.locator('#next').focus();page.keyboard.press('ArrowRight');keyboard_next=page.locator('#jump').input_value()==str(min(1,len(scenes)-1));page.keyboard.press('Home');keyboard_home=page.locator('#jump').input_value()=='0'
        except Exception as e:errors.append(str(e))
        finally:ctx.close();b.close()
    if sha(p)!=before:errors.append('HTML changed during browser verification')
    if len(rows)!=len(scenes) or any(x['overflow'] or x['missing'] for x in rows):errors.append('incomplete browser content/overflow check')
    if not focus or not all(focus) or not keyboard_next or not keyboard_home:errors.append('focus or keyboard test incomplete')
    if net:errors.append('external network requests attempted')
    r={'status':'BLOCKED' if errors else 'CONTENT_LOAD_SCREEN_ONLY' if content_only else 'LAYER_BROWSER_DIRECT_PASS_ONLY','html_sha256':before,'slide_count':len(scenes),'slides':rows,'js_errors':errors,'network_requests':net,'focus_dim':bool(focus) and all(focus),'keyboard_next':keyboard_next,'keyboard_home':keyboard_home,'file_direct_open':direct,'release_eligible':False};save(output,r);return r
