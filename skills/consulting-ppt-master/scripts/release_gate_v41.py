#!/usr/bin/env python3
"""APEX 4.1 fail-closed release verifier. Evidence integrity, not aesthetic certification."""
import argparse, hashlib, json, math, re, sys, zipfile
from pathlib import Path
from xml.etree import ElementTree as E
from collections import Counter
P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS={'p':P,'a':A,'r':R}
BASE_CHECKS={'source_trace','claims_evidence','logic_review','full_render_review','text_clipping_overlap','korean_glyphs','editability_review','design_critique','fix_rerender','final_visual_review'}
BID_CHECKS={'evaluation_coverage','rehearsal','content_separation'}
HTML_CHECKS={'browser_execution','offline_network_zero','d3_data_binding','slide_navigation','motion_toggle','reduced_motion','final_frame_parity','html_overflow','html_native_dom'}
LOCK_CHECKS={'template_protected_review','logo_render_review'}
def sha(p):
    h=hashlib.sha256()
    with open(p,'rb') as f:
        for b in iter(lambda:f.read(1048576),b''): h.update(b)
    return h.hexdigest()
def finite(x): return isinstance(x,(int,float)) and not isinstance(x,bool) and math.isfinite(x)
def rels(z,part):
    from posixpath import dirname,basename,normpath,join
    name=join(dirname(part),'_rels',basename(part)+'.rels')
    if name not in z.namelist(): return {}
    return {x.get('Id'): (x.get('Target','').lstrip('/') if x.get('Target','').startswith('/') else normpath(join(dirname(part),x.get('Target','')))) for x in E.fromstring(z.read(name)) if x.get('TargetMode')!='External'}
def read_pptx(p):
    with zipfile.ZipFile(p) as z:
        if z.testzip(): raise ValueError('corrupt OOXML')
        doc=E.fromstring(z.read('ppt/presentation.xml')); sz=doc.find('p:sldSz',NS)
        w,h=int(sz.get('cx')),int(sz.get('cy')); rr=rels(z,'ppt/presentation.xml'); slides=[]
        for entry in doc.findall('p:sldIdLst/p:sldId',NS):
            part=rr[entry.get('{'+R+'}id')]; root=E.fromstring(z.read(part)); sr=rels(z,part); pics=[]; texts=[]; native=0
            for sp in root.findall('.//p:sp',NS):
                t=' '.join(n.text or '' for n in sp.findall('.//a:t',NS)); texts.append(t); native+=bool(t)
            native+=len(root.findall('.//p:graphicFrame',NS))+len(root.findall('.//p:cxnSp',NS))
            for pic in root.findall('.//p:pic',NS):
                blip=pic.find('.//a:blip',NS); xf=pic.find('p:spPr/a:xfrm',NS)
                if blip is None or xf is None: continue
                rel=blip.get('{'+R+'}embed'); off=xf.find('a:off',NS); ext=xf.find('a:ext',NS)
                if rel not in sr or off is None or ext is None: continue
                crop=pic.find('p:blipFill/a:srcRect',NS)
                pics.append({'sha256':hashlib.sha256(z.read(sr[rel])).hexdigest(),'x':int(off.get('x')),'y':int(off.get('y')),'w':int(ext.get('cx')),'h':int(ext.get('cy')),'rot':int(xf.get('rot',0)),'flipH':xf.get('flipH','0'),'flipV':xf.get('flipV','0'),'crop':{k:int(crop.get(k,0)) if crop is not None else 0 for k in ('l','t','r','b')}})
            slides.append({'part':part,'native':native,'texts':texts,'pics':pics})
        protected={n:hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if re.fullmatch(r'ppt/(slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+|theme/theme\d+)\.xml',n)}
        return {'width':w,'height':h,'slides':slides,'master_parts':protected}
def gate(m,root):
    errors=[]; observed={}; verified={}
    def need(ok,msg):
        if not ok: errors.append(msg)
    def artifact(a,label):
        if not isinstance(a,dict) or not isinstance(a.get('path'),str) or not a.get('path') or not re.fullmatch(r'[0-9a-f]{64}',str(a.get('sha256',''))): errors.append(label+': missing path/hash'); return None
        try:
            p=(root/a['path']).resolve(); p.relative_to(root.resolve()); actual=sha(p)
            if actual!=a['sha256'] or not p.stat().st_size: errors.append(label+': hash mismatch or empty'); return None
            return p
        except Exception as e: errors.append(label+': inaccessible: '+str(e)); return None
    need(m.get('schema')=='apex-release-v4.1','schema invalid')
    scope=m.get('scope',{}); bid=scope.get('bid_win'); lock=scope.get('template_lock'); html=scope.get('html');
    need(all(type(x) is bool for x in (bid,lock,html)),'scope flags must be explicit boolean')
    need(isinstance(scope.get('basis'),str) and bool(scope.get('basis','').strip()),'scope basis missing')
    artifacts=m.get('artifacts',{}); roles={'pptx','pdf','trace','design_plan','qa_report'}|({'html'} if html else set())|({'qa_notes'} if bid else set())
    for role in roles: verified[role]=artifact(artifacts.get(role),role)
    actual_paths=[str(x) for x in verified.values() if x]; need(len(set(actual_paths))==len(actual_paths),'artifact roles must be distinct files')
    ppt=None; n=0
    if verified.get('pptx'):
        try:
            ppt=read_pptx(verified['pptx']); n=len(ppt['slides']); observed['slide_count']=n
            need(n>0,'empty PPTX'); need(n==m.get('slide_count'),'slide count mismatch')
            aspect=scope.get('aspect_ratio'); need(finite(aspect) and aspect>0 and abs(ppt['width']/ppt['height']/aspect-1)<0.001,'aspect ratio mismatch')
            need(all(s['native']>0 for s in ppt['slides']),'slide missing editable text/graphic objects')
            for i,s in enumerate(ppt['slides'],1):
                for pic in s['pics']:
                    if pic['w']>=.95*ppt['width'] and pic['h']>=.95*ppt['height']:
                        need(i in m.get('full_bleed_asset_exceptions',[]) and s['native']>=1,f'slide {i}: full-slide raster requires declared original asset exception')
        except Exception as e: errors.append('PPTX parse: '+str(e))
    if verified.get('pdf'):
        try:
            import fitz
            with fitz.open(verified['pdf']) as doc: need(len(doc)==n and n>0,'PDF page count mismatch')
        except Exception as e: errors.append('PDF actual page check unavailable: '+str(e))
    final_hashes={k:artifacts[k]['sha256'] for k in ('pptx','pdf','html') if k in artifacts and verified.get(k)}
    req=BASE_CHECKS|(BID_CHECKS if bid else set())|(HTML_CHECKS if html else set())|(LOCK_CHECKS if lock else set())
    for k in sorted(req):
        c=m.get('checks',{}).get(k,{})
        need(c.get('status')=='PASS',k+': not PASS'); need(isinstance(c.get('method'),str) and bool(c['method'].strip()),k+': missing method')
        need(c.get('final_hashes')==final_hashes,k+': stale/missing final hashes')
        artifact(c.get('evidence'),k+' evidence')
    need(isinstance(m.get('defects'),list),'defect register missing')
    for d in m.get('defects',[]): need(d.get('state')=='CLOSED' and bool(d.get('retest')), 'unclosed/unretested defect: '+str(d.get('id')))
    core=m.get('core_slides',[]); need(isinstance(core,list) and bool(core) and all(type(i) is int and 1<=i<=n for i in core) and len(core)==len(set(core)),'core slide selection missing/invalid')
    for i in core:
        candidates=m.get('candidates',{}).get(str(i),[]); seen=set(); layouts=set(); selected=0
        need(len(candidates)>=3,f'slide {i}: <3 rendered candidates')
        for c in candidates:
            p=artifact(c.get('render'),f'candidate {i}')
            if p:
                try:
                    from PIL import Image
                    with Image.open(p) as im: im.verify()
                    seen.add(sha(p))
                except Exception as e: errors.append(f'slide {i}: candidate image invalid: {e}')
            signature=c.get('layout_signature'); need(isinstance(signature,str) and bool(signature.strip()),f'slide {i}: missing layout signature'); layouts.add(str(signature))
            need(bool(c.get('review')),f'slide {i}: candidate review missing'); selected+=c.get('selected') is True
        need(len(seen)>=3 and len(layouts)>=3 and selected==1,f'slide {i}: candidate duplicate, insufficient layout variety or selection invalid')
    if bid:
        b=m.get('bid',{}); duration=b.get('duration_seconds'); reserve=b.get('reserve_fraction'); times=b.get('slide_seconds',[])
        need(finite(duration) and duration>0 and finite(reserve) and 0<=reserve<1,'bid time budget missing/invalid')
        need(len(times)==n and all(finite(x) and x>0 for x in times),'slide timing missing/invalid')
        if finite(duration) and finite(reserve) and all(finite(x) for x in times): need(sum(times)<=duration*(1-reserve)+.001,'presentation over time budget')
        ev=b.get('evaluation_items',[]); need(bool(ev),'evaluation items missing')
        for e in ev: need(bool(e.get('id')) and finite(e.get('weight')) and e['weight']>=0 and bool(e.get('message')) and bool(e.get('source')) and bool(e.get('slides')) and all(type(i) is int and 1<=i<=n for i in e['slides']),'evaluation item unmapped: '+str(e.get('id')))
        need(len({e.get('id') for e in ev})==len(ev),'duplicate evaluation item ID')
        total=b.get('evaluation_total'); need(finite(total) and all(finite(e.get('weight')) for e in ev) and abs(sum(e['weight'] for e in ev)-total)<.001,'evaluation weights total mismatch')
        need(b.get('detail_appendix_slides')==0,'detail appendix in presentation')
    if lock:
        lk=m.get('template',{}); sources=lk.get('sources',[]); need(bool(sources),'template sources missing')
        original=[]
        for s in sources:
            p=artifact(s,'template source')
            if p:
                try: original.append(read_pptx(p))
                except Exception as e: errors.append('template parse: '+str(e))
        if ppt:
            if lk.get('master_policy')=='exact':
                output_hash=set(ppt['master_parts'].values()); need(bool(original) and all(set(t['master_parts'].values())<=output_hash for t in original),'master/layout/theme hashes missing or changed')
            elif lk.get('master_policy')=='authorized_reflow': need(bool(lk.get('change_authorization')) and bool(lk.get('change_scope')),'reflow authorization missing')
            else: errors.append('master policy absent')
            checks=lk.get('protected_pictures',[]); need(bool(checks) or bool(lk.get('no_protected_pictures_basis')),'protected picture manifest absent')
            for c in checks:
                try:
                    src=original[c['template_index']]['slides'][c['source_slide']-1]['pics'][c['source_picture_index']]; tgt=c['target_slide']; matches=[x for x in ppt['slides'][tgt-1]['pics'] if x['sha256']==src['sha256']]; expected=c['expected_count']
                    need(type(expected) is int and expected>0 and len(matches)==expected,f'slide {tgt}: protected picture hash/count mismatch')
                    for x in matches:
                        need(src['h']>0 and x['h']>0 and abs((x['w']/x['h'])/(src['w']/src['h'])-1)<=.001,f'slide {tgt}: protected picture ratio changed')
                        need(all(x[k]==src[k] for k in ('crop','rot','flipH','flipV')),f'slide {tgt}: protected picture crop/rotation changed')
                        if lk['master_policy']=='exact': need(all(x[k]==src[k] for k in ('x','y','w','h')),f'slide {tgt}: protected picture position/size changed')
                except Exception as e: errors.append('protected picture reference invalid: '+str(e))
    if html and verified.get('html'):
        try:
            s=verified['html'].read_text(encoding='utf-8'); need(bool(re.search(r'<(?:svg|canvas)\b|createElementNS\s*\(|append\([\'\"]svg',s,re.I)),'HTML independent vector/canvas evidence absent')
            need(not re.search(r'<(?:script|link|img)\b[^>]*(?:src|href)\s*=\s*[\'\"](?:https?:)?//',s,re.I),'HTML external static resource')
            need('d3' in s.lower(),'D3 code missing')
        except Exception as e: errors.append('HTML read: '+str(e))
    return {'verdict':'BLOCKED' if errors else 'RELEASE_ELIGIBLE','error_count':len(errors),'errors':errors,'observed':observed,'final_hashes':final_hashes,'limitation':'Evidence integrity and structural checks only; no automatic semantic, aesthetic or bid-success certification.'}
def main():
    ap=argparse.ArgumentParser();ap.add_argument('evidence',type=Path);ap.add_argument('--output',type=Path);args=ap.parse_args()
    try: result=gate(json.loads(args.evidence.read_text(encoding='utf-8')),args.evidence.resolve().parent)
    except Exception as e: result={'verdict':'BLOCKED','error_count':1,'errors':['invalid evidence: '+str(e)]}
    out=json.dumps(result,ensure_ascii=False,indent=2);print(out)
    if args.output: args.output.write_text(out+'\n',encoding='utf-8')
    return 0 if result['verdict']=='RELEASE_ELIGIBLE' else 2
if __name__=='__main__': sys.exit(main())
