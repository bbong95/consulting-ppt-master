"""Review-bound selection of actual rendered candidates. Never marks FINAL."""
import argparse,json,os
from pathlib import Path
from pptx import Presentation
from layered_scene_v51 import read_html
from evidence_v52 import digest,local,verify
from universal_render_v52 import safe_json

def select(root,selection,pptx,html,brief):
    root=Path(root);r=json.loads((root/'refinement-report.json').read_text());sel=json.loads(Path(selection).read_text());p=local(root,'candidates.pptx');h=local(root,'candidates.html')
    bp=Path(brief).resolve();b=json.loads(bp.read_text());proof=verify(b,bp.parent)
    if proof['errors'] or digest(bp)!=r.get('brief_sha256'):raise ValueError('brief or source evidence changed')
    for f in (p,h,local(root,'candidates.pdf')):
        if digest(f)!=r['files'][f.name]:raise ValueError('stale candidate deck')
    chosen=[];choices=sel.get('selections',[]);reviews=sel.get('reviews',[])
    expected={(a['source_slide'],a['variant']):a for a in r['candidates'] if a.get('render_file')}
    if len(reviews)!=len(expected) or {(a['slide'],a['variant']) for a in reviews}!=set(expected):raise ValueError('review of every rendered candidate required')
    for review in reviews:
        e=expected[(review['slide'],review['variant'])]
        if not review.get('reviewer') or not review.get('critique') or review.get('verdict') not in ('ACCEPT','REJECT') or review.get('render_sha256')!=e['sha256'] or digest(local(root,e['render_file']))!=e['sha256']:raise ValueError('missing critique or stale candidate')
    accepted={(a['slide'],a['variant']) for a in reviews if a['verdict']=='ACCEPT'}
    if sorted(x['slide'] for x in choices)!=[g['slide'] for g in r['groups']]:raise ValueError('one selection per original slide required')
    for x in sorted(choices,key=lambda x:x['slide']):
        g=next(a for a in r['groups'] if a['slide']==x['slide']);e=next((a for a in r['candidates'] if a['source_slide']==x['slide'] and a['variant']==x['variant']),None)
        if (x['slide'],x['variant']) not in accepted or not g['eligible_for_visual_review'] or not e or e['status']!='RENDER_TEXT_PASS' or not x.get('reason') or not x.get('reviewer'):raise ValueError('candidate review/three render passes missing')
        if digest(local(root,e['render_file']))!=e['sha256'] or x.get('render_sha256')!=e['sha256']:raise ValueError('stale visual review')
        chosen.append(e['page']-1)
    if Path(pptx).resolve()==p.resolve() or Path(html).resolve()==h.resolve():raise ValueError('do not overwrite candidate evidence')
    prs=Presentation(p);ids=prs.slides._sldIdLst
    for i in range(len(ids)-1,-1,-1):
        if i not in chosen:
            node=ids[i];prs.part.drop_rel(node.rId);ids.remove(node)
    prs.save(pptx);scenes,assets,d3=read_html(h);runtime=Path(__file__).with_name('layered_runtime_v55.html' if os.environ.get('APEX_PREMIUM_FONT') else 'layered_runtime_v54.html').read_text();
    if os.environ.get('APEX_PREMIUM_FONT'):
        from typography_v55 import css_local
        runtime=runtime.replace('/*__APEX_FONT_CSS__*/',css_local())
    Path(html).write_text(runtime.replace('/*__D3__*/',d3).replace('/*__SCENES__*/',safe_json([scenes[i] for i in chosen])).replace('/*__ASSETS__*/',safe_json(assets)),encoding='utf8')
    return dict(verdict='DRAFT_RE_RENDER_REQUIRED',selected_pages=[i+1 for i in chosen],pptx_sha256=digest(pptx),html_sha256=digest(html),limitations='Selection proof does not replace final deck render or G1–G10.')
if __name__=='__main__':
    from legacy_guard_v55 import guard
    guard()
    p=argparse.ArgumentParser();p.add_argument('root');p.add_argument('selection');p.add_argument('--brief',required=True);p.add_argument('--pptx',required=True);p.add_argument('--html',required=True);a=p.parse_args();print(json.dumps(select(a.root,a.selection,a.pptx,a.html,a.brief),ensure_ascii=False))
