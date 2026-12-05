"""Mandatory premium production entrypoint. Fail closed before creating a review deck.
Host image calls are external; verified file/record binding is not model attestation.
A review-only deck never implies release eligibility. Existing G1–G10 remain mandatory.
"""
from pathlib import Path
import os, argparse, base64, collections, hashlib, json, math, re, shutil, subprocess, tempfile, sys, zipfile
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import fitz
from evidence_v52 import verify, digest, local, norm
from layered_scene_v51 import read_html
from editorial_scene_v54 import FAMILIES
from art_workorder_v54 import make_orders

MODEL='gpt-image-2.5-sunburst'
ART_ROLES={'cover','opening','closing','visual_explainer'}
ROLES=ART_ROLES|{'analysis','technical','precision_data','section','appendix'}
MODES={'generated','native','data'}
DATA_LAYOUTS={'matrix','chart','ledger','comparison','table','custom_data'}
MIN_ART_SHARE=.30  # premium default; exact-data exceptions excluded from denominator
MIN_ART_AREA=.12   # visible picture bounding box, not proof of pixel visibility
MIN_ART_EDGE=512

def fail(ok,msg):
    if not ok: raise ValueError(msg)
def load(p): return json.loads(Path(p).read_text(encoding='utf-8'))
def save(p,d):
    p=Path(p);p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps(d,ensure_ascii=False,indent=2),encoding='utf-8')
def validstr(x):return isinstance(x,str) and bool(x.strip())
def sha_bytes(x):return hashlib.sha256(x).hexdigest()
def bbox_ok(a):return isinstance(a,list) and len(a)==4 and all(type(v) in (int,float) and math.isfinite(v) for v in a) and a[0]>=0 and a[1]>=0 and a[2]>0 and a[3]>0 and a[0]+a[2]<=1.000001 and a[1]+a[3]<=1.000001

def plan_check(b,root):
    """Require a deliberate visual plan on EVERY slide, before any renderer is invoked."""
    proof=verify(b,root); errors=list(proof['errors']);slides=b.get('slides',[])
    if not isinstance(slides,list) or not slides:return {'errors':errors+['no slides'],'source_proof':proof,'required':[],'min_generated':0}
    required=[];eligible=[];roles=[];keys=[]
    for i,s in enumerate(slides,1):
        v=s.get('visual',{}); role=v.get('role');mode=v.get('mode');layout=s.get('layout');roles.append(role)
        if role not in ROLES or mode not in MODES:errors.append(f'S{i}: visual role/mode missing or invalid');continue
        for k in ('relationship','focal_message','design_reason','motion_intent'):
            if not validstr(v.get(k)):errors.append(f'S{i}: missing visual.{k}')
        if not bbox_ok(v.get('information_zone')):errors.append(f'S{i}: invalid normalized information zone')
        if mode=='data':
            if role not in {'precision_data','appendix','analysis'} or layout not in DATA_LAYOUTS or not validstr(v.get('precision_reason')) or role in ART_ROLES:errors.append(f'S{i}: unsupported precise-data exemption')
        else:eligible.append(i)
        if layout=='feature' and mode!='generated':errors.append(f'S{i}: feature layout requires actual generated art binding')
        if role in ART_ROLES and mode!='generated':errors.append(f'S{i}: required generated infographic cannot be exempted')
        if mode=='native' and (not validstr(v.get('native_reason')) or not validstr(v.get('native_relation'))):errors.append(f'S{i}: native visual rationale and actual relationship required')
        if mode=='generated':
            required.append(i);key=v.get('asset_key');keys.append(key)
            if not validstr(key) or s.get('asset')!=key or not validstr(s.get('asset_caption')) or not validstr(s.get('image_intent')):errors.append(f'S{i}: generated visual must bind slide asset, caption, and image intent')
            if not bbox_ok(v.get('art_zone')):errors.append(f'S{i}: invalid art zone')
            items=s.get('items',[])
            anchors=[it.get('anchor') for it in items]
            if len(anchors)<2 or any(not isinstance(a,list) or len(a)!=2 or any(type(t) not in (int,float) or not math.isfinite(t) or not .06<=t<=.94 for t in a) for a in anchors):errors.append(f'S{i}: generated art requires at least two semantic label anchors')
            if any(not it.get('title') or not it.get('detail') or not it.get('evidence_ids') or not set(it['evidence_ids'])<=set(s.get('evidence_ids',[])) for it in items):errors.append(f'S{i}: unbound artwork label')
    # Explicit long-form source appendix and precise-data slides are the only count exemptions.
    # The cover and closing cannot be silently reclassified to defeat the visual default.
    if len(slides)>=3 and (roles[0] not in {'cover','opening'} or roles[-1] not in {'closing','appendix'}):errors.append('deck requires an explicit visual opening and closing (appendix may follow closing)')
    if len(slides)>=3 and roles[-1]=='appendix' and 'closing' not in roles:errors.append('closing missing before appendix')
    if len(slides)>=3 and roles[0] in {'cover','opening'} and 1 not in required:errors.append('opening image missing')
    min_generated=math.ceil(len(eligible)*MIN_ART_SHARE)
    # Data-only mode is a separate explicit user mode, not a premium fallback.
    if not eligible:errors.append('all-data deck is not a premium infographic deck; use explicitly requested precision-only mode')
    if len(required)<min_generated:errors.append(f'generated visual coverage {len(required)}/{len(eligible)} < {min_generated} required; redesign visual plan')
    if len(set(str(k) for k in keys))!=len(keys):errors.append('distinct core art assets required; duplicate planned asset keys')
    return {'errors':errors,'source_proof':proof,'required':required,'eligible':eligible,'min_generated':min_generated,'policy':'PREMIUM_INFOGRAPHIC'}

def check_asset(a,key,root,policy=None):
    f=local(root,a['path']); fail(a.get('sha256')==digest(f),f'{key}: asset hash mismatch')
    fail(validstr(a.get('source')) and validstr(a.get('role')),f'{key}: asset source/role missing')
    with Image.open(f) as im:
        fail(im.format in ('PNG','JPEG') and min(im.size)>=MIN_ART_EDGE,f'{key}: invalid format or resolution')
        size=list(im.size);im.verify()
    # Machine-readable host record is required; must be bound to the exact consumed bytes.
    rp=local(root,a['generation_record']);fail(a.get('generation_record_sha256')==digest(rp),f'{key}: generation record hash mismatch')
    r=load(rp)
    for field in ('tool','generation_id','requested_model','confirmed_model','model_confirmation_basis','reviewer','critique','visual_role'):
        fail(validstr(r.get(field)),f'{key}: generation record {field} missing')
    fail(r.get('image_sha256')==a['sha256'] and r.get('visual_role')==a['role'],f'{key}: generation record not bound to image bytes/role')
    if policy is not None:
        from apex70_models import generation_record
        verified=generation_record(policy,r)
    else:
        fail(r['requested_model']==MODEL,f'{key}: wrong legacy requested model')
        fail(r['confirmed_model'] in (MODEL,'UNKNOWN'),f'{key}: unauthorized substitute model')
        verified=r['confirmed_model']==MODEL
    fail(r.get('review')=='ACCEPT' and r.get('anchor_review')=='PASS' and r.get('text_free_review')=='PASS',f'{key}: actual image/anchor/text-free review not complete')
    # An UNKNOWN model can be inspected internally but must never be exported as compliant.
    return {'key':key,'sha256':a['sha256'],'size':size,'generation_id':r['generation_id'],'model_verified_record':verified,'confirmed_model':r['confirmed_model'],'requested_model':r['requested_model'],'provider':r.get('provider'),'tool':r['tool'],'provider_response_sha256':r.get('provider_response_sha256'),'record_sha256':digest(rp)}

def preflight(b,root):
    p=plan_check(b,root); missing=[];records=[];errors=list(p['errors']);hashes=[];policy=b.get('model_routing')
    if 'model_routing' in b:
        try:
            from apex70_models import validate_policy
            validate_policy(policy)
        except Exception as ex:errors.append('invalid model routing: '+str(ex))
    for i in p['required']:
        s=b['slides'][i-1];key=s['visual'].get('asset_key')
        try:
            a=b.get('assets',{}).get(key);fail(isinstance(a,dict),f'{key}: no actual asset')
            rec=check_asset(a,key,root,policy);rec['slide']=i;records.append(rec);hashes.append(rec['sha256'])
        except Exception as ex:missing.append({'slide':i,'asset_key':key,'reason':str(ex)})
    if len(hashes)!=len(set(hashes)):errors.append('duplicate generated image bytes across required slides')
    if len({r['generation_id'] for r in records})!=len(records):errors.append('duplicate generation invocation IDs')
    unknown=[r['slide'] for r in records if not r['model_verified_record']]
    status='BLOCKED_PLAN' if errors else 'WAITING_FOR_ACTUAL_IMAGE_GENERATION' if missing else 'INTERNAL_BUILD_ALLOWED'
    return dict(status=status,model_routing=policy,legacy_model_compatibility=policy is None,errors=errors,missing=missing,required=p['required'],eligible=p['eligible'],min_generated=p['min_generated'],assets=records,model_unverified_slides=unknown,source_proof=p['source_proof'],limitations='Host generation metadata and visual review must be genuine; record validation is not independent model attestation.')

def require_fonts():
    from typography_v55 import preflight_fonts
    r=preflight_fonts()
    if r["errors"]:return r
    os.environ["APEX_PREMIUM_FONT"]="1"
    return r

def prepare(brief,output):
    bp=Path(brief).resolve();b=load(bp);p=preflight(b,bp.parent)
    orders=[]
    if not p['errors']:
        work=make_orders(b,bp.parent);ids={i['slide'] for i in p['missing']};orders=[x for x in work['orders'] if x['slide'] in ids]
    p['host_image_orders']=orders;p['brief_sha256']=digest(bp)
    from typography_v55 import preflight_fonts
    p['font_preflight']=preflight_fonts()
    save(output,p);return p

def flatten(shapes):
    for s in shapes:
        # Group-local coordinates may differ from slide coordinates. For area tests,
        # only top-level picture placement is accepted (grouped art requires custom inspection).
        if s.shape_type==MSO_SHAPE_TYPE.GROUP:
            for x,_ in flatten(s.shapes):yield x,True
        else:yield s,False

def slide_inventory(sl,W,H):
    pic=[];txt=[];font_records=[];rect=[];lines=0;charts=0;tables=0;groups=0
    for sh,grouped in flatten(sl.shapes):
        if sh.has_text_frame and sh.text.strip():
            txt.append(sh.text)
            runs=[r for para in sh.text_frame.paragraphs for r in para.runs if r.text.strip()]
            pts=[float(r.font.size.pt) if r.font.size is not None else None for r in runs]
            font_records.append({'text':sh.text,'min_pt':min(pts) if pts and all(x is not None for x in pts) else None,'faces':[r.font.name for r in runs]})
        if sh.has_chart:charts+=1
        if sh.has_table:tables+=1
        if sh.shape_type==MSO_SHAPE_TYPE.LINE:lines+=1
        if sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
            image=sh.image; x,y,w,h=[float(v) for v in (sh.left,sh.top,sh.width,sh.height)]
            # Compute intersection with canvas; small logos and off-canvas decoration do not count.
            vis=max(0,min(x+w,W)-max(x,0))*max(0,min(y+h,H)-max(y,0))/(W*H)
            pic.append(dict(sha256=sha_bytes(image.blob),area=round(vis,6),grouped=grouped,width=image.size[0],height=image.size[1],name=sh.name,crop=[sh.crop_left,sh.crop_top,sh.crop_right,sh.crop_bottom]))
        elif sh.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE:
            # Repeated card-like medium rectangles, ignoring full backgrounds and thin rules.
            try: name=sh.auto_shape_type.name
            except Exception:name=''
            w,h=sh.width/W,sh.height/H
            if not grouped and name in ('RECTANGLE','ROUNDED_RECTANGLE') and .09<=w<=.65 and .07<=h<=.60:rect.append((round(w,2),round(h,2)))
    repeated=max(collections.Counter(rect).values(),default=0)
    art=[p for p in pic if not p['grouped'] and p['area']>=MIN_ART_AREA and min(p['width'],p['height'])>=MIN_ART_EDGE]
    # Heuristic risk only: technical diagrams may legitimately use rectangles.
    risk=not art and not charts and not tables and lines<2 and repeated>=3 and len(txt)>=5
    return dict(pictures=pic,significant_art=art,text_count=len(txt),texts=txt,font_records=font_records,native_charts=charts,native_tables=tables,connectors=lines,repeated_equal_rectangles=repeated,basic_card_risk=risk)

def scan_deck(pptx):
    prs=Presentation(str(pptx));W,H=prs.slide_width,prs.slide_height
    return [dict(slide=i,**slide_inventory(s,W,H)) for i,s in enumerate(prs.slides,1)]

def html_inventory(path):
    scenes,assets,d3=read_html(path);fail(len(d3)>50000 and 'd3' in d3,'D3 bundle not found')
    out=[]
    for i,s in enumerate(scenes,1):
        art=[]
        for e in s.get('elements',[]):
            if e.get('type')!='img':continue
            data=assets.get(e.get('asset'),'');fail(re.match(r'^data:image/(png|jpeg);base64,',data) is not None,'non-embedded art')
            blob=base64.b64decode(data.split(',',1)[1],validate=True);x,y,w,h=(e[k] for k in ('x','y','w','h'));area=max(0,min(x+w,1280/96)-max(x,0))*max(0,min(y+h,720/96)-max(y,0))/((1280/96)*(720/96))
            art.append({'sha256':sha_bytes(blob),'area':round(area,6),'asset':e['asset']})
        out.append({'slide':i,'art':art,'stages':s.get('stages',[]),'states':s.get('states',[]),'texts':[e.get('text','') for e in s.get('elements',[]) if e.get('text')],'font_records':[{'text':e['text'],'min_pt':e.get('size'),'faces':[e.get('font_family')],'weight':e.get('font_weight')} for e in s.get('elements',[]) if e.get('text')],'motion_elements':sum('stage' in e or e.get('type')=='chart' or e.get('edgeId') is not None for e in s.get('elements',[]))})
    return out

def audit_outputs(pptx,brief=None,html=None,page_map=None):
    """Inspect actual delivered slide picture bytes, not the declared number of assets."""
    rows=scan_deck(pptx);errors=[];p=None;hr=None
    if html:
        if brief and 'APEXMotion' not in Path(html).read_text(encoding='utf8'):errors.append('new motion runtime missing')
        try:hr=html_inventory(html)
        except Exception as ex:errors.append(f'HTML independent scene audit failed: {ex}')
    if brief:
        bp=Path(brief).resolve();b=load(bp);p=preflight(b,bp.parent)
        if p['status']!='INTERNAL_BUILD_ALLOWED':errors.append('preflight not ready: '+p['status'])
        expected={r['slide']:r for r in p['assets']};mapping=page_map or list(range(1,len(b['slides'])+1))
        if len(rows)!=len(mapping) or (hr is not None and len(hr)!=len(rows)):errors.append('PPTX/HTML slide count mismatch')
        for j,(r,i) in enumerate(zip(rows,mapping)):
            r['source_slide']=i;spec=b['slides'][i-1];v=spec.get('visual',{});r['visual_mode']=v.get('mode')
            if any(not z.get('faces') or any(not isinstance(f,str) or not f.startswith('Pretendard') for f in z['faces']) for z in r['font_records']):errors.append(f'page {j+1}/S{i}: non-Pretendard or implicit font in editable runs')
            if hr is not None and j<len(hr) and any(z.get('faces',[None])[0] not in ('Pretendard','Pretendard JP') or z.get('weight') not in (100,300,400,500,600,700,900) for z in hr[j]['font_records']):errors.append(f'page {j+1}/S{i}: HTML explicit font family/weight missing')
            def font_ok(records,text,minimum):
                return any(norm(text) in norm(z['text']) and z['min_pt'] is not None and z['min_pt']>=minimum for z in records)
            if not font_ok(r['font_records'],spec['title'],24):errors.append(f'page {j+1}/S{i}: title missing or below explicit 24pt minimum')
            if hr is not None and j<len(hr):
                if not font_ok(hr[j]['font_records'],spec['title'],24):errors.append(f'page {j+1}/S{i}: HTML title missing or below 24pt')
                if v.get('mode')!='data' and (not hr[j]['stages'] or not hr[j]['motion_elements']):errors.append(f'page {j+1}/S{i}: no staged visual motion')
            if v.get('mode')=='native' and spec.get('layout') in ('network','hierarchy','cycle','pipeline','trace') and r['connectors']<2:errors.append(f'page {j+1}/S{i}: native relational diagram lacks connections')
            if i in p['required']:
                exp=expected.get(i,{}).get('sha256')
                if not exp or not any(a['sha256']==exp for a in r['significant_art']):errors.append(f'page {j+1}/S{i}: required generated image not actually embedded at meaningful size')
                if hr is not None and j<len(hr) and not any(a['sha256']==exp and a['area']>=MIN_ART_AREA for a in hr[j]['art']):errors.append(f'page {j+1}/S{i}: required generated image missing in HTML')
                # Core factual labels must remain actual editable text, not baked into pictures.
                full=norm(' '.join(r['texts']));ht=norm(' '.join(hr[j]['texts'])) if hr is not None and j<len(hr) else None
                for it in b['slides'][i-1].get('items',[]):
                    if not font_ok(r['font_records'],it['title'],14) or (hr is not None and j<len(hr) and not font_ok(hr[j]['font_records'],it['title'],14)):errors.append(f'page {j+1}/S{i}: editable art label missing or below 14pt: {it["title"]}')
                if hr is not None and j<len(hr) and (not hr[j]['stages'] or not hr[j]['motion_elements']):errors.append(f'page {j+1}/S{i}: semantic HTML motion elements missing')
        # At least three successive unillustrated repeated-card pages outside precision data are a redesign trigger.
        streak=0
        for r in rows:
            streak=streak+1 if r['basic_card_risk'] and r.get('visual_mode')!='data' else 0
            if streak>=3:errors.append(f'page {r["slide"]}: repeated basic card composition (3+ consecutive pages); redesign')
    else:
        errors.append('no source-bound premium visual plan; cannot approve')
        if not any(r['significant_art'] for r in rows):errors.append('no meaningful image on any slide; premium infographic deck blocked')
    # Avoid exposing full presentation text in audit output; preserve counts and detected risks.
    for r in rows:r.pop('texts',None);r.pop('font_records',None)
    return {'status':'BLOCKED' if errors else 'VISUAL_STRUCTURE_PASS_INTERNAL_ONLY','errors':errors,'slide_count':len(rows),'picture_count':sum(len(r['pictures']) for r in rows),'slides_with_significant_art':sum(bool(r['significant_art']) for r in rows),'card_risk_pages':[r['slide'] for r in rows if r['basic_card_risk']],'slides':rows,'model_unverified_slides':p['model_unverified_slides'] if p else [],'pptx_sha256':digest(pptx),'html_sha256':digest(html) if html else None,'limits':'No aesthetic, source entailment, actual pixel visibility, browser, or release certification. Actual independent render/critique and G1–G10 remain required.'}

def build(brief,out,theme='editorial',d3=None,lo='libreoffice'):
    """Guard before calling old renderer; render only in temporary staging. No output deck on failure."""
    bp=Path(brief).resolve();b=load(bp);out=Path(out).resolve();fail(not out.exists(),'output directory must be new; stale outputs prohibited')
    p=preflight(b,bp.parent);p['brief_sha256']=digest(bp)
    if p['status']!='INTERNAL_BUILD_ALLOWED':return p
    fonts=require_fonts()
    if fonts['errors']:return {'status':'BLOCKED_FONT_FILES','font_preflight':fonts,'preflight':p}
    fail(not b.get('template_lock'),'locked template: use original-preserving custom path with this preflight and output audit; do not recreate')
    for i,s in enumerate(b['slides'],1):
        fail(s.get('layout') in FAMILIES,f'S{i}: auto candidate layout unsupported; custom scene required')
        if i in p['required']:fail(s['layout']=='feature',f'S{i}: generated visual needs feature candidates or a custom anchored scene, never plain shape fallback')
    out.parent.mkdir(parents=True,exist_ok=True)
    lo=lo if lo and lo!='libreoffice' else (__import__('apex_platform').find_libreoffice() or lo)
    from refine_v54 import run
    with tempfile.TemporaryDirectory(prefix='apex55-private-',dir=out.parent) as tmp:
        t=Path(tmp);report=run(bp,t,theme,d3,lo)
        entries=sorted([x for x in report['candidates'] if 'page' in x],key=lambda x:x['page'])
        mapping=[e['source_slide'] for e in entries];a=audit_outputs(t/'candidates.pptx',bp,t/'candidates.html',mapping)
        if a['errors'] or any(not g['eligible_for_visual_review'] for g in report['groups']):return {'status':'BLOCKED_RENDER_OR_ART','errors':a['errors'],'groups':report['groups'],'preflight':p}
        save(t/'premium-preflight.json',p);save(t/'premium-candidate-audit.json',a)
        # The output is a private review directory, not a user-facing final presentation.
        shutil.copytree(t,out)
    return {'status':'INTERNAL_CANDIDATES_READY','directory':str(out),'preflight':p,'candidate_audit':a}

def choose(brief,root,selection,out,lo='libreoffice'):
    bp=Path(brief).resolve();b=load(bp);p=preflight(b,bp.parent);out=Path(out).resolve();root=Path(root).resolve()
    fail(not out.exists(),'output directory must be new')
    if p['status']!='INTERNAL_BUILD_ALLOWED':return p
    fonts=require_fonts()
    if fonts['errors']:return {'status':'BLOCKED_FONT_FILES','font_preflight':fonts,'preflight':p}
    lo=lo if lo and lo!='libreoffice' else (__import__('apex_platform').find_libreoffice() or lo)
    saved=load(root/'premium-preflight.json');fail(saved['brief_sha256']==digest(bp),'stale premium preflight')
    report=load(root/'refinement-report.json');entries=sorted([e for e in report['candidates'] if 'page' in e],key=lambda e:e['page']);a=audit_outputs(root/'candidates.pptx',bp,root/'candidates.html',[e['source_slide'] for e in entries]);fail(not a['errors'],'candidate art audit failed: '+str(a['errors']))
    from select_v54 import select
    from visual_screen_v54 import paint_order_risks
    out.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='apex55-selection-',dir=out.parent) as tmp:
        t=Path(tmp);ppt=t/'selected_REVIEW_ONLY.pptx';html=t/'selected_REVIEW_ONLY.html';pdf=t/'selected_REVIEW_ONLY.pdf';r=select(root,selection,ppt,html,bp)
        a=audit_outputs(ppt,bp,html);fail(not a['errors'],'selected art audit failed: '+str(a['errors']))
        fail(shutil.which(lo),'actual LibreOffice renderer required')
        with tempfile.TemporaryDirectory() as prof:
            result=subprocess.run([lo,'-env:UserInstallation='+Path(prof).as_uri(),'--headless','--convert-to','pdf','--outdir',str(t),str(ppt)],capture_output=True,text=True,timeout=180)
            fail(result.returncode==0 and pdf.is_file(),'selected render failed')
        selected=Presentation(ppt);screens=[]
        with fitz.open(pdf) as doc:
            fail(len(doc)==len(selected.slides),'selected PDF count mismatch')
            for i,page in enumerate(doc):
                fonts_seen=sorted(set(span['font'] for block in page.get_text('dict')['blocks'] if 'lines' in block for line in block['lines'] for span in line['spans'] if span.get('text','').strip()));fail(all('Pretendard' in name for name in fonts_seen),f'S{i+1}: rendered PDF fallback font: {fonts_seen}');full=norm(page.get_text());inv=slide_inventory(selected.slides[i],selected.slide_width,selected.slide_height)
                missing=[txt for txt in inv['texts'] if norm(txt) not in full]
                risks=paint_order_risks(page);f=t/f'slide-{i+1:03}.png';page.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False).save(f)
                raster_area=max([abs(fitz.Rect(z['bbox']) & page.rect)/abs(page.rect) for z in page.get_image_info() if min(z.get('width',0),z.get('height',0))>=MIN_ART_EDGE] or [0])
                screens.append({'slide':i+1,'render':f.name,'sha256':digest(f),'missing_text':missing,'paint_order_risks':risks,'largest_rendered_raster_area':raster_area})
                if i+1 in p['required']:fail(raster_area>=MIN_ART_AREA-.005,f'S{i+1}: mandatory raster art not found in PDF render')
                fail(not missing and not risks,f'S{i+1}: actual selected render screen failed')
        verdict='REVIEW_ONLY_MODEL_UNVERIFIED' if p['model_unverified_slides'] else 'REVIEW_ONLY_PENDING_FINAL_CRITIQUE_AND_G1_G10'
        result={'status':verdict,'audit':a,'render_checks':screens,'pdf_sha256':digest(pdf),'selection':r,'limit':'Do not provide as normal completed output. Actual final visual critique, browser tests, model evidence and G1–G10 are required.'};save(t/'premium-selection-report.json',result);shutil.copytree(t,out)
    return result

def cli():
    ap=argparse.ArgumentParser();sub=ap.add_subparsers(dest='action',required=True)
    q=sub.add_parser('prepare');q.add_argument('brief');q.add_argument('--report',required=True)
    q=sub.add_parser('build');q.add_argument('brief');q.add_argument('--out',required=True);q.add_argument('--report',required=True);q.add_argument('--theme',default='editorial');q.add_argument('--d3');q.add_argument('--lo',default='libreoffice')
    q=sub.add_parser('select');q.add_argument('brief');q.add_argument('candidates');q.add_argument('selection');q.add_argument('--out',required=True);q.add_argument('--report',required=True);q.add_argument('--lo',default='libreoffice')
    q=sub.add_parser('audit');q.add_argument('pptx');q.add_argument('--brief');q.add_argument('--html');q.add_argument('--report',required=True)
    x=ap.parse_args()
    try:
        if x.action=='prepare':r=prepare(x.brief,x.report)
        elif x.action=='build':r=build(x.brief,x.out,x.theme,x.d3,x.lo)
        elif x.action=='select':r=choose(x.brief,x.candidates,x.selection,x.out,x.lo)
        else:r=audit_outputs(x.pptx,x.brief,x.html)
    except Exception as ex:r={'status':'BLOCKED_EXCEPTION','errors':[str(ex)]}
    save(x.report,r);print(r['status']);return 0 if r['status'] in {'INTERNAL_BUILD_ALLOWED','INTERNAL_CANDIDATES_READY','VISUAL_STRUCTURE_PASS_INTERNAL_ONLY'} or r['status'].startswith('REVIEW_ONLY') else 2
if __name__=='__main__':sys.exit(cli())
