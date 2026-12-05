"""Strict text-only edits of fixed customer PPTX templates.
No changes to layout, shapes, master relationships, fonts, artwork, slide count,
notes, workbook, animation or metadata. Explicit source-bound run allowlist.
This is a REVIEW_ONLY path, not proof of native Office visual fidelity.
"""
from pathlib import Path
from lxml import etree as E
from zipfile import ZipFile
from tempfile import NamedTemporaryFile, TemporaryDirectory
from collections import Counter
import argparse, hashlib, os, re
from apex56_integrity import safe_zip,sha,load,save,DOTS
from apex65_provenance import safe_render_input
P='http://schemas.openxmlformats.org/presentationml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
NS={'p':P,'a':A}
XML='{http://www.w3.org/XML/1998/namespace}'
Q=lambda ns,name:'{'+ns+'}'+name
OWNERS={Q(P,'sp'),Q(P,'graphicFrame'),Q(P,'cxnSp'),Q(P,'pic'),Q(P,'grpSp')}
SLIDE=re.compile(r'ppt/slides/slide[1-9]\d*\.xml\Z')

def need(ok,msg):
    if not ok:raise ValueError(msg)
def parse(b):
    parser=E.XMLParser(resolve_entities=False,load_dtd=False,no_network=True,remove_blank_text=False,strip_cdata=False)
    root=E.fromstring(b,parser=parser);need(not root.getroottree().docinfo.doctype,'DTD forbidden');return root

def digest(b):return hashlib.sha256(b).hexdigest()
def owner(t):return next((x for x in t.iterancestors() if x.tag in OWNERS),None)
def owner_id(x):
    # Non-visual ID of this object, not a nested child's ID.
    nv=x.find('./*/p:cNvPr',NS)
    need(nv is not None and re.fullmatch(r'[1-9]\d*',nv.get('id','')),'missing or invalid shape ID')
    return int(nv.get('id'))
def slots(root):
    ids=[owner_id(x) for x in root.iter() if x.tag in OWNERS]
    need(len(ids)==len(set(ids)),'duplicate shape IDs')
    result={};indices=Counter()
    for t in root.iter(Q(A,'t')):
        x=owner(t)
        if x is None:continue
        sid=owner_id(x);indices[sid]+=1
        # Fields are generated data, never overwrite. SmartArt/embedded parts are not slide text runs.
        if t.getparent().tag==Q(A,'r') and x.tag in (Q(P,'sp'),Q(P,'graphicFrame'),Q(P,'cxnSp')):
            result[(sid,indices[sid])]=t
    return result

def inventory(source):
    source=Path(source);before=sha(source);safe_render_input(source);rows=[]
    with safe_zip(source) as z:
        for n in sorted(z.namelist()):
            if not SLIDE.fullmatch(n):continue
            root=parse(z.read(n));rows.extend({'part':n,'shape_id':sid,'run_index':i,'old':t.text or ''} for (sid,i),t in slots(root).items())
    need(sha(source)==before,'source changed during inventory')
    return {'schema':'apex-locked-text-inventory-v1','source_sha256':before,'slots':rows,'limits':'Select explicitly approved existing runs only; no automatic approval.'}

def changes(source,plan):
    need(plan.get('schema')=='apex-locked-text-plan-v1' and plan.get('source_sha256')==sha(source),'invalid plan/source hash')
    need(plan.get('template_lock') is True,'explicit template lock required')
    rr=plan.get('replacements');need(isinstance(rr,list) and 0<len(rr)<=10000,'invalid replacement list')
    groups={};seen=set()
    for r in rr:
        n,sid,i=r.get('part'),r.get('shape_id'),r.get('run_index')
        need(isinstance(n,str) and SLIDE.fullmatch(n) and type(sid) is int and sid>0 and type(i) is int and i>0,'invalid run identity')
        key=(n,sid,i);need(key not in seen,'duplicate approved run');seen.add(key)
        old,new=r.get('old'),r.get('new');need(isinstance(old,str) and isinstance(new,str) and old!=new and len(new)<=20000,'invalid replacement')
        need(not any(ord(c)<32 for c in new) and not any(c in DOTS for c in new),'control character or forbidden separator')
        need(new==new.strip() or (old!=old.strip()),'new edge whitespace requires explicit layout revision')
        groups.setdefault(n,[]).append(r)
    return groups

def expected_part(data,rows):
    root=parse(data);index=slots(root)
    for r in rows:
        t=index.get((r['shape_id'],r['run_index']));need(t is not None,'approved run not found or noneditable field')
        need((t.text or '')==r['old'],'stale original run text')
        t.text=r['new']
    return E.tostring(root,encoding='UTF-8',xml_declaration=True)

def verify(source,output,plan):
    source,output=Path(source),Path(output);need(source.resolve()!=output.resolve(),'output cannot be source');before=(sha(source),sha(output));safe_render_input(source);safe_render_input(output);groups=changes(source,plan);untouched=[];edited=[]
    with safe_zip(source) as a,safe_zip(output) as b:
        names=set(a.namelist());need(names==set(b.namelist()),'package part inventory changed');need(set(groups)<=names,'approved slide part missing')
        for n in sorted(names):
            x,y=a.read(n),b.read(n)
            if n in groups:
                expected=expected_part(x,groups[n]);need(y==expected,'unapproved XML change in '+n);edited.append({'part':n,'source_sha256':digest(x),'result_sha256':digest(y),'replacements':len(groups[n])})
            else:
                need(x==y,'protected part changed: '+n);untouched.append({'part':n,'sha256':digest(x)})
    need(before==(sha(source),sha(output)),'file changed during verification')
    return {'status':'LOCKED_TEXT_STRUCTURE_PASS_ONLY','source_sha256':before[0],'output_sha256':before[1],'edited_parts':edited,'protected_parts':untouched,'protected_part_count':len(untouched),'edit_count':sum(x['replacements'] for x in edited),'release_eligible':False,'limits':'Exact deterministic package replay of authorized slide text runs only. No claim of source semantics, text fitting, Windows rendering or independent approval.'}

def edit(source,plan,output):
    source,output=Path(source),Path(output);need(source.resolve()!=output.resolve() and not output.exists() and not output.is_symlink(),'output must be new');need(output.parent.is_dir(),'output parent missing');safe_render_input(source);groups=changes(source,plan);before=sha(source)
    tmp=None
    try:
        with NamedTemporaryFile(prefix='.apex-locked-',suffix='.pptx',dir=output.parent,delete=False) as f:tmp=Path(f.name)
        with safe_zip(source) as src,ZipFile(tmp,'w') as dst:
            need(set(groups)<=set(src.namelist()),'approved slide part missing')
            for info in src.infolist():
                n=info.filename;b=src.read(info);dst.writestr(info,expected_part(b,groups[n]) if n in groups else b)
        result=verify(source,tmp,plan);need(sha(source)==before,'source changed during edit')
        # Atomic no-overwrite publish; fails if a concurrent writer already created output.
        os.link(tmp,output);need(sha(output)==result['output_sha256'],'published output mismatch');return result
    finally:
        if tmp is not None:tmp.unlink(missing_ok=True)

def render_review(source,output,plan):
    """Real local PDF verification; same renderer, not native Office certification."""
    from apex57_pipeline import render_pdf
    from apex65_provenance import pdf_page_signature
    from apex56_integrity import norm
    from release_gate_v41 import read_pptx
    import fitz
    source,output=Path(source).resolve(),Path(output).resolve();bound=verify(source,output,plan)
    groups=changes(source,plan);order=[s['part'] for s in read_pptx(source)['slides']];need(set(groups)<=set(order),'edit part not mapped to a slide')
    pages=[];errors=[]
    with TemporaryDirectory(prefix='apex-locked-render-') as t:
        a,b=Path(t)/'original.pdf',Path(t)/'edited.pdf';render_pdf(source,a);render_pdf(output,b)
        with fitz.open(a) as x,fitz.open(b) as y:
            need(len(x)==len(y)==len(order),'rendered page count mismatch')
            for i,(p,q,n) in enumerate(zip(x,y,order),1):
                sx,sy=pdf_page_signature(p),pdf_page_signature(q);changed=n in groups
                missing=[r['new'] for r in groups.get(n,[]) if r['new'] and norm(r['new']) not in norm(q.get_text())]
                if not changed and sx!=sy:errors.append('unapproved visual change on slide '+str(i))
                if missing:errors.append('approved text not visible in PDF on slide '+str(i))
                pages.append({'slide':i,'edited':changed,'identical':sx==sy,'original':sx,'edited_signature':sy,'missing_text_count':len(missing)})
    need(bound['source_sha256']==sha(source) and bound['output_sha256']==sha(output),'files changed during render review')
    return {'status':'BLOCKED' if errors else 'LOCKED_TEXT_RENDER_REVIEW_ONLY','source_sha256':bound['source_sha256'],'output_sha256':bound['output_sha256'],'pages':pages,'errors':errors,'unmodified_pages':sum(not p['edited'] for p in pages),'unmodified_pages_identical':sum(not p['edited'] and p['identical'] for p in pages),'release_eligible':False,'limits':'Same local PDF renderer. Replacement presence and unedited page equality only. Edited-page readability, overlap, text fit and native Office review remain required.'}

def main():
    p=argparse.ArgumentParser(description=__doc__);sub=p.add_subparsers(dest='cmd',required=True)
    for name in ('inventory','edit','verify','render-review'):
        s=sub.add_parser(name);s.add_argument('source');s.add_argument('--report',required=True)
        if name!='inventory':s.add_argument('--plan',required=True);s.add_argument('--output',required=True)
    a=p.parse_args();report=Path(a.report)
    try:
        forbidden=[Path(a.source)] + ([Path(a.plan),Path(a.output)] if a.cmd!='inventory' else [])
        need(not report.exists() and not report.is_symlink() and all(report.resolve()!=x.resolve() for x in forbidden),'report must be a new separate file')
        r=inventory(a.source) if a.cmd=='inventory' else (edit(a.source,load(a.plan),a.output) if a.cmd=='edit' else render_review(a.source,a.output,load(a.plan)) if a.cmd=='render-review' else verify(a.source,a.output,load(a.plan)));save(report,r);print(r.get('status',r['schema'] if 'schema' in r else 'REVIEW_ONLY'));return 2 if r.get('errors') else 0
    except Exception as e:print('BLOCKED: '+str(e));return 2
if __name__=='__main__':raise SystemExit(main())
