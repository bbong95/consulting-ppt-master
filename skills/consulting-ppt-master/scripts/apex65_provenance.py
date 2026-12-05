"""Conservative source/copy binding and actual PPTX -> PDF replay.
Only structural evidence; neither review identity nor semantic correctness is certified.
"""
from pathlib import Path
import collections, tempfile, hashlib, json, os
from apex56_integrity import norm, sha, load, save, copy_check
from apex63_release import need, input_file

# All human-authored display/notes fields in the supported V5.5 editorial families.
# Source and trace are bound before production, not inferred from unrelated slide evidence.
def fields(slide):
    out={}
    def take(k,v):
        if v not in (None,''):
            need(isinstance(v,str),'unsupported authored field type: '+k)
            out[k]=v
    for k in ('title','decision','conclusion','kicker','notes','asset_caption','output','hub'):
        take(k,slide.get(k))
    for i,it in enumerate(slide.get('items',[]),1):
        for k in ('title','detail','period'):
            take(f'items.{i}.{k}',it.get(k))
    for i,it in enumerate(slide.get('edges',[]),1):take(f'edges.{i}.label',it.get('label'))
    for i,it in enumerate(slide.get('states',[]),1):
        for k in ('name','description'):take(f'states.{i}.{k}',it.get(k))
    return out


def field_roles(slide):
    """Fields destined for the PDF canvas and fields destined for presenter notes.
    Graph detail and scenario text live in notes in the current premium renderer.
    Unsupported extra fields are not silently accepted as rendered content.
    """
    f=fields(slide);graph=slide.get('layout') in ('network','hierarchy','cycle')
    note_fields={k for k in f if k in ('decision','notes') or (graph and (k.startswith('states.') or (k.startswith('items.') and k.endswith('.detail'))))}
    return ({k:v for k,v in f.items() if k not in note_fields},{k:v for k,v in f.items() if k in note_fields})


def verify_authored_output(brief,pptx,raw_html):
    from apex56_integrity import ppt_texts
    from layered_scene_v51 import read_html
    rows=ppt_texts(pptx);scenes,_,_=read_html(raw_html);slides=brief['slides'];need(len(rows)==len(scenes)==len(slides)>0,'authored output page count mismatch')
    checked=[]
    for i,(row,scene,slide) in enumerate(zip(rows,scenes,slides),1):
        visible,notes=field_roles(slide);pt=[norm(t) for t in row['text']];ht=[norm(e.get('text','')) for e in scene['elements']]
        for k,v in visible.items():
            need(norm(v) in pt and norm(v) in ht,f'S{i}/{k}: authored canvas field missing from actual editable PPTX or HTML')
        for k,v in notes.items():
            need(norm(v) in norm(row['notes']) and norm(v) in norm(scene.get('note','')),f'S{i}/{k}: authored note missing from actual PPTX or HTML')
        checked.append({'slide':i,'visible_fields':len(visible),'note_fields':len(notes)})
    return {'status':'AUTHORED_OUTPUT_BINDING_PASS_ONLY','pages':checked}


def locator_matches(unit,locator):
    """Do not permit repeated text elsewhere in the same file to substitute a location."""
    kind=locator.get('kind');loc=unit['locator'];index=locator.get('index')
    if kind in ('inventory_unit','hancom_unit'):return locator.get('locator')==loc
    if kind=='line' and loc.startswith('line:'):
        try:return type(index) is int and index<=int(loc[5:])<=locator.get('end',index)
        except (TypeError,ValueError):return False
    if kind=='page':return loc==f'page:{index}'
    if kind=='cell':return loc==f"{locator.get('sheet')}!{locator.get('address')}"
    if kind=='hwp_record':return loc==f"BodyText/Section{locator.get('section')}:record:{index}"
    # Paragraph/slide/spine locators do not encode exact raw inventory offsets.
    # Migrate them to inventory_unit rather than guessing.
    return False


def source_copy_binding(brief,inventory,trace,copy_records,root,brief_root):
    from evidence_v52 import verify
    errors=[];result=[]
    try:
        need(not inventory['blockers'],'source inventory has unresolved blockers')
        proof=verify(brief,brief_root);need(not proof['errors'],'source quote verification failed: '+str(proof['errors']))
        by={u['id']:u for u in inventory['units']};need(len(by)==len(inventory['units']),'duplicate source inventory IDs')
        ev={e['id']:e for e in brief['evidence']};by_copy={(x['slide'],x['field']):x for x in copy_records}
        need(len(by_copy)==len(copy_records),'duplicate copy records')
        by_trace={x['source_id']:x for x in trace};need(len(by_trace)==len(trace) and set(by_trace)==set(by),'incomplete/duplicate trace inventory')
        used=collections.defaultdict(set);direct=collections.defaultdict(set);expected=set()
        for i,s in enumerate(brief['slides'],1):
            allowed=set(s.get('evidence_ids',[]));need(allowed and allowed<=set(ev),'slide missing verified evidence')
            visible,note_fields=field_roles(s)
            for field,value in {**visible,**note_fields}.items():
                expected.add((i,field));rec=by_copy.get((i,field));need(isinstance(rec,dict),f'S{i}/{field}: missing source-bound copy record')
                need(norm(rec.get('after',''))==norm(value),f'S{i}/{field}: final field mismatch')
                refs=rec.get('source_refs');need(isinstance(refs,list) and refs,f'S{i}/{field}: exact source_refs required')
                seen=set();quotes=[];ids=[]
                for ref in refs:
                    sid,eid,q=ref.get('source_id'),ref.get('evidence_id'),ref.get('quote');need(sid in by and eid in allowed and isinstance(q,str) and q.strip(),f'S{i}/{field}: invalid source/evidence/quote reference')
                    need((sid,eid,norm(q)) not in seen,'duplicate source quote reference');seen.add((sid,eid,norm(q)))
                    u,e=by[sid],ev[eid];need(not u.get('review_required'),'opaque/visual source cannot be used as literal quote')
                    need(input_file(root,u['file'])==input_file(brief_root,e['file']) and u['sha256']==e['sha256'],'source and evidence file mismatch')
                    need(locator_matches(u,e['locator']),'evidence locator does not match source unit; use inventory_unit for exact offsets')
                    need(norm(q) in norm(u['text']) and norm(q) in norm(e['quote']),'copy excerpt not found in both verified source unit and evidence quote')
                    quotes.append(q);ids.append(sid);used[sid].add(i)
                    if field in visible and norm(value)==norm(u['text']):direct[sid].add(i)
                need(norm(rec.get('before',''))==norm('\n'.join(quotes)),f'S{i}/{field}: before must equal ordered source excerpts')
                need(rec.get('derived_numbers',False) is False,'derived numeric values require separate deterministic calculation proof; not supported by this path')
                cr=copy_check(rec['before'],rec['after'],rec.get('protected',[]),False);need(not cr['errors'],f'S{i}/{field}: '+str(cr['errors']))
                need(rec.get('review_status')=='ACCEPT' and isinstance(rec.get('semantic_review'),str) and rec['semantic_review'].strip(),f'S{i}/{field}: explicit semantic review required')
                result.append({'slide':i,'field':field,'source_ids':ids,'before_sha256':hashlib.sha256(rec['before'].encode()).hexdigest(),'after_sha256':hashlib.sha256(value.encode()).hexdigest(),'warnings':cr['warnings']})
        need(set(by_copy)==expected,'copy field inventory contains omitted or undeclared fields')
        for sid,t in by_trace.items():
            planned=set(t.get('slides',[]));actual=used.get(sid,set());state=t.get('status')
            if state in ('direct','partial','appendix'):
                need(planned==actual,'trace slide mapping differs from actual authored-field references: '+sid)
                if state=='direct':need(direct.get(sid,set())==planned,'direct trace missing literal full visible field: '+sid)
            else:need(not actual and not planned,'excluded/reference source cannot have slide content mapping: '+sid)
        for f in inventory['sources']:need(sha(input_file(root,f['path']))==f['sha256'],'source changed during binding')
    except Exception as e:errors.append(str(e))
    return {'status':'BLOCKED' if errors else 'SOURCE_COPY_BINDING_PASS_ONLY','errors':errors,'field_count':len(result),'fields':result,'limits':'Literal evidence, trace and numeric integrity only. Semantic entailment, reviewer identity, and visual source completeness require independent review.'}


def safe_render_input(pptx):
    from apex60_package import snapshot
    from apex56_integrity import safe_zip
    from defusedxml.ElementTree import fromstring
    snapshot(pptx)
    with safe_zip(pptx) as z:
        for name in z.namelist():
            lower=name.casefold()
            need(not lower.startswith('ppt/activex/'),'ActiveX forbidden for unattended rendering')
            if lower.startswith('ppt/embeddings/') and not lower.endswith('/'):
                need(lower.endswith('.xlsx'),'opaque or executable embedded object requires supervised isolated review')
            if lower.endswith('.rels'):
                for rel in fromstring(z.read(name)):
                    typ=rel.get('Type','').casefold()
                    need(not any(t in typ for t in ('oleobject','activex','vbaproject','attachedtemplate')),'active relationship forbidden for unattended rendering')


def pdf_page_signature(page):
    import fitz
    pix=page.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False)
    return {'box':list(page.rect),'rotation':page.rotation,'size':[pix.width,pix.height],
            'pixels':hashlib.sha256(pix.samples).hexdigest(),
            'text':hashlib.sha256(page.get_text().encode()).hexdigest(),
            'fonts':sorted(set(t.get('font','') for t in page.get_texttrace()))}


def verify_pptx_pdf(pptx,pdf):
    """Render actual current PPTX in fresh LibreOffice process. Compare every PDF page.
    Reject unrelated PDFs even if an attacker has rehashed them and their screenshots.
    """
    import fitz
    from apex57_pipeline import render_pdf
    pptx,pdf=Path(pptx).resolve(),Path(pdf).resolve();before={'pptx':sha(pptx),'pdf':sha(pdf)}
    safe_render_input(pptx)
    with tempfile.TemporaryDirectory(prefix='apex65-pptx-replay-') as t:
        fresh=Path(t)/'actual.pdf';render_pdf(pptx,fresh)
        with fitz.open(pdf) as a,fitz.open(fresh) as b:
            need(len(a)==len(b) and len(a)>0,'PPTX replay page count mismatch')
            pages=[]
            for i,(x,y) in enumerate(zip(a,b),1):
                sx,sy=pdf_page_signature(x),pdf_page_signature(y)
                need(sx==sy,'PDF not identical to actual PPTX replay on slide '+str(i))
                pages.append({'slide':i,**sx})
    need({'pptx':sha(pptx),'pdf':sha(pdf)}==before,'artifact changed during PPTX replay')
    return {'status':'PPTX_PDF_REPLAY_PASS_ONLY','artifact_hashes':before,'pages':pages,'limits':'Same installed renderer, exact pixels/text/font names; no native Windows Office certification.'}


def verify_premium_selection(brief,candidates,selection,pptx,html,raw_html):
    """Re-select from preserved candidate package with trusted runtime, and recompare both formats.
    Does not substitute for original protected-template G8/G9 or independent review.
    """
    from select_v54 import select
    from apex60_package import compare
    from apex56_uxui import augment
    from typography_v55 import preflight_fonts
    from premium_v55 import preflight, audit_outputs
    brief,candidates,selection,pptx,html,raw_html=map(Path,(brief,candidates,selection,pptx,html,raw_html))
    pre=preflight(load(brief),brief.parent);need(pre.get('status')=='INTERNAL_BUILD_ALLOWED','premium preflight failed on replay')
    need(not load(brief).get('template_lock'),'premium replay requires unlocked candidate path')
    need(not preflight_fonts()['errors'],'actual local Pretendard font files required')
    before={k:sha(p) for k,p in [('brief',brief),('selection',selection),('pptx',pptx),('html',html),('raw_html',raw_html)]}
    previous=os.environ.get('APEX_PREMIUM_FONT');os.environ['APEX_PREMIUM_FONT']='1'
    try:
        with tempfile.TemporaryDirectory(prefix='apex65-selection-replay-') as t:
            t=Path(t);p=t/'selected.pptx';h=t/'selected.html';u=t/'ux.html'
            r=select(candidates,selection,p,h,brief);augment(h,u)
            need(not compare(p,pptx),'selected PPTX package differs from trusted replay')
            need(h.read_bytes()==raw_html.read_bytes(),'selected HTML runtime differs from trusted replay')
            need(u.read_bytes()==html.read_bytes(),'selected augmented HTML differs from trusted replay')
    finally:
        if previous is None:os.environ.pop('APEX_PREMIUM_FONT',None)
        else:os.environ['APEX_PREMIUM_FONT']=previous
    need({k:sha(p) for k,p in [('brief',brief),('selection',selection),('pptx',pptx),('html',html),('raw_html',raw_html)]}==before,'selected artifacts changed during replay')
    a=audit_outputs(pptx,brief,html);need(not a['errors'],'premium structural audit failed: '+str(a['errors']))
    authored=verify_authored_output(load(brief),pptx,raw_html)
    return {'status':'PREMIUM_SELECTION_REPLAY_PASS_ONLY','authored_fields':authored,'artifact_hashes':before,'selected_pages':r['selected_pages'],'model_unverified_slides':pre['model_unverified_slides'],'limits':'Trusted local selection and package replay only. Real model provenance, G8/G9 full unlocked adapter and independent approval remain mandatory.'}
