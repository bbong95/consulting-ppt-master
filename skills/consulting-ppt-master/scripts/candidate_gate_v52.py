"""Candidate image evidence checks. Does not claim visual distinctness or aesthetics automatically."""
import json,argparse,sys,hashlib
from pathlib import Path
from PIL import Image,ImageOps
from evidence_v52 import digest,local

def ahash(path):
    with Image.open(path) as im:
        if im.width<640 or im.height<360:raise ValueError('candidate below 640×360')
        px=list(ImageOps.grayscale(im).resize((16,16)).getdata());avg=sum(px)/len(px);return tuple(x>avg for x in px)
def audit(d,root):
    err=[];checks=[]
    for g in d.get('core_slides',[]):
        c=g.get('candidates',[]);hashes=[];ph=[];layouts=[]
        if len(c)<3 or sum(bool(x.get('selected')) for x in c)!=1:err.append(f"slide {g.get('slide')}: candidate count/selection")
        for a in c:
            try:
                p=local(root,a['file']);h=digest(p)
                if h!=a.get('sha256'):raise ValueError('hash mismatch')
                if not a.get('layout') or not a.get('review'):raise ValueError('missing design rationale')
                hashes.append(h);ph.append(ahash(p));layouts.append(a['layout'])
            except Exception as ex:err.append(str(ex))
        if len(set(hashes))!=len(hashes) or len(set(layouts))!=len(layouts):err.append('duplicate render or layout signature')
        for i in range(len(ph)):
            for j in range(i):
                if sum(a!=b for a,b in zip(ph[i],ph[j]))<10:err.append('near-identical luminance composition; independent review required')
        checks.append({'slide':g.get('slide'),'render_count':len(hashes)})
    if not checks:err.append('no core slide candidates')
    return {'verdict':'STRUCTURAL_PASS' if not err else 'BLOCKED','errors':err,'groups':checks,'limit':'Perceptual hash heuristic only; not semantic or design approval.'}
if __name__=='__main__':
    a=argparse.ArgumentParser();a.add_argument('evidence');a.add_argument('--output',required=True);v=a.parse_args();p=Path(v.evidence);r=audit(json.loads(p.read_text()),p.parent);Path(v.output).write_text(json.dumps(r,ensure_ascii=False,indent=2));print(r);sys.exit(0 if not r['errors'] else 2)
