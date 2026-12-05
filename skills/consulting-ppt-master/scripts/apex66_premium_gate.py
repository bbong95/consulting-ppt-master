"""Unlocked premium G8/G9 adapter. Actual candidate render and selected object evidence.
Never certifies model identity, aesthetic quality or a human reviewer.
"""
import base64,collections,hashlib,math,io
from pathlib import Path
from apex56_integrity import sha,load,save
from apex63_release import need,input_file
from apex65_provenance import verify_pptx_pdf,verify_premium_selection
from apex57_pipeline import digest_tree
from layered_scene_v51 import read_html
from editorial_scene_v52 import check_elements
from pptx import Presentation
from PIL import Image
import fitz

def digest_json(v):
    import json
    return hashlib.sha256(json.dumps(v,sort_keys=True,ensure_ascii=False,separators=(',',':'),allow_nan=False).encode()).hexdigest()

def candidate_pixels(candidates,brief):
    """All three candidates per slide must actually occur in the replayed PDF."""
    root=Path(candidates).resolve();before=digest_tree(root)
    report=load(input_file(root,'refinement-report.json'));ppt=input_file(root,'candidates.pptx');pdf=input_file(root,'candidates.pdf');html=input_file(root,'candidates.html')
    need(report.get('brief_sha256')==sha(brief),'candidate brief stale')
    need(all(report['files'].get(p.name)==sha(p) for p in (ppt,pdf,html)),'candidate artifact stale')
    replay=verify_pptx_pdf(ppt,pdf);scenes,_,_=read_html(html);n=len(load(brief)['slides']);rows=report['candidates'];groups=collections.defaultdict(list)
    need(len(rows)==3*n and all(r.get('status')=='RENDER_TEXT_PASS' and r.get('render_file') for r in rows),'three passed actual candidates required per slide')
    need(sorted(r['page'] for r in rows)==list(range(1,len(rows)+1)) and len(scenes)==len(rows),'candidate page mapping mismatch')
    with fitz.open(pdf) as d:
        for r in rows:
            i=r['page'];s=r['source_slide'];need(type(i) is int and type(s) is int and 1<=s<=n,'candidate source mapping invalid');path=input_file(root,r['render_file']);need(sha(path)==r['sha256'],'candidate image hash mismatch')
            pix=d[i-1].get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False)
            with Image.open(path) as im:
                im=im.convert('RGB');need(im.size==(pix.width,pix.height) and im.tobytes()==pix.samples,'candidate image not actual PDF page: '+str(i))
            groups[s].append({'variant':r['variant'],'page':i,'pixel_sha256':hashlib.sha256(pix.samples).hexdigest(),'scene_sha256':digest_json(scenes[i-1])})
    need(set(groups)==set(range(1,n+1)),'candidate groups incomplete')
    for s,g in groups.items():need(len(g)==3 and len({x['variant'] for x in g})==len({x['pixel_sha256'] for x in g})==len({x['scene_sha256'] for x in g})==3,'candidate variety incomplete: '+str(s))
    need(digest_tree(root)==before,'candidate tree changed during replay')
    return {'candidate_tree_sha256':digest_json(before),'candidate_pdf_sha256':sha(pdf),'groups':dict(groups),'candidate_pages':len(rows),'replay':replay['status']}

def ordered_scene(pptx,html):
    """Compare actual native object inventory with the complete selected HTML scene."""
    p=Presentation(pptx);scenes,assets,_=read_html(html);need(len(p.slides)==len(scenes)>0,'scene page count mismatch')
    need(abs(p.slide_width/p.slide_height-16/9)<.001,'not 16:9')
    rows=[]
    for i,(slide,sc) in enumerate(zip(p.slides,scenes),1):
        es=sc['elements'];check_elements(es);ids=[e.get('id') for e in es];need(all(isinstance(x,str) and x for x in ids) and len(set(ids))==len(ids),'invalid scene IDs')
        names=['LAYER_'+e['asset'] if e['type']=='img' else 'EDITABLE_'+e['id'] for e in es]
        need([s.name for s in slide.shapes]==names,'native object order or inventory mismatch: '+str(i))
        text_count=0;images=[];charts=0
        for e,s in zip(es,slide.shapes):
            typ=e['type']
            if typ=='line':pairs=(('begin_x','x1'),('begin_y','y1'),('end_x','x2'),('end_y','y2'))
            else:pairs=(('left','x'),('top','y'),('width','w'),('height','h'))
            need(all(hasattr(s,k) and math.isclose(getattr(s,k)/914400,e[v],rel_tol=0,abs_tol=.002) for k,v in pairs),'native geometry mismatch: '+s.name)
            if e.get('text'):
                need(s.has_text_frame and s.text==e['text'],'editable text mismatch: '+s.name);text_count+=1
            if typ=='img':
                data=assets.get(e['asset'],'');need(data.startswith(('data:image/png;base64,','data:image/jpeg;base64,')),'nonembedded image')
                b=base64.b64decode(data.split(',',1)[1],validate=True);need(s.image.blob==b,'image byte mismatch');need(all(abs(x)<.001 for x in (s.crop_left,s.crop_top,s.crop_right,s.crop_bottom)),'unexpected image crop')
                with Image.open(io.BytesIO(b)) as im:need(abs((s.width/s.height)/(im.width/im.height)-1)<.005,'image aspect ratio changed')
                images.append({'asset':e['asset'],'sha256':hashlib.sha256(b).hexdigest(),'box':[e[k] for k in ('x','y','w','h')]})
            if typ=='chart':
                need(s.has_chart and len(s.chart.series)==1,'native chart missing or extra series');need(list(s.chart.series[0].values)==e['values'] and [str(c.label) for c in s.chart.plots[0].categories]==e['categories'],'native chart data mismatch');charts+=1
        need(text_count>0,'no editable native text')
        rows.append({'slide':i,'scene_sha256':digest_json(sc),'objects':len(es),'editable_text':text_count,'native_charts':charts,'art_windows':images})
    return rows

def build_contract(brief,candidates,selection,pptx,html,raw_html,pdf):
    """Generate deterministic, evidence-bound review work orders; no PASS declaration."""
    paths={k:Path(p).resolve() for k,p in [('brief',brief),('selection',selection),('pptx',pptx),('html',html),('raw_html',raw_html),('pdf',pdf)]};before={k:sha(p) for k,p in paths.items()}
    need(not load(brief).get('template_lock'),'locked template must use protected legacy route')
    r=verify_premium_selection(brief,candidates,selection,pptx,html,raw_html)
    candidates_result=candidate_pixels(candidates,brief);pages=ordered_scene(pptx,raw_html)
    need(len(pages)==len(r['selected_pages']),'selected page mapping mismatch')
    # Full selected PPTX -> PDF replay is also mandatory before the review manifests are emitted.
    verify_pptx_pdf(pptx,pdf)
    need({k:sha(p) for k,p in paths.items()}==before,'selected evidence changed')
    base={'artifact_hashes':{k:before[k] for k in ('pptx','html','pdf')},'brief_sha256':before['brief'],'selection_sha256':before['selection'],'raw_html_sha256':before['raw_html'],'candidate_tree_sha256':candidates_result['candidate_tree_sha256'],'candidate_pdf_sha256':candidates_result['candidate_pdf_sha256'],'selected_pages':r['selected_pages'],'candidate_pages':candidates_result['candidate_pages'],'model_unverified_slides':r['model_unverified_slides'],'pages':pages}
    return {'g8':{'schema':'apex66-premium-layer-v1',**base},'g9':{'schema':'apex66-premium-composition-v1',**base},'status':'PREMIUM_GATE_WORKORDER_ONLY','release_eligible':False}

def verify_contract(manifests,context,ppt,html,pdf):
    expected=build_contract(context['brief'],context['candidates'],context['selection'],ppt,html,context['raw_html'],pdf)
    for k in ('g8','g9'):need(load(manifests[k])==expected[k],k+' premium manifest does not match actual replay')
    return expected

def check_browser(browser,n):
    need(browser.get('status')=='LAYER_BROWSER_DIRECT_PASS_ONLY' and browser.get('file_direct_open') is True and not browser.get('js_errors') and not browser.get('network_requests'),'actual direct premium browser verification required')
    need(browser.get('slide_count')==n and len(browser.get('slides',[]))==n and all(not x.get('overflow') and not x.get('missing') for x in browser['slides']),'premium browser page verification incomplete')
    need(browser.get('keyboard_next') and browser.get('keyboard_home') and browser.get('focus_dim'),'premium focus/navigation verification incomplete')

if __name__=='__main__':
    import argparse,sys
    p=argparse.ArgumentParser(description=__doc__)
    for x in ('brief','candidates','selection','pptx','html','raw_html','pdf'):p.add_argument('--'+x.replace('_','-'),required=True)
    p.add_argument('--out',required=True);a=p.parse_args()
    try:
        r=build_contract(a.brief,a.candidates,a.selection,a.pptx,a.html,a.raw_html,a.pdf);o=Path(a.out);o.mkdir(parents=True,exist_ok=False)
        for k in ('g8','g9'):save(o/(k+'.json'),r[k])
        print(r['status'])
    except Exception as e:print('BLOCKED: '+str(e));sys.exit(2)
