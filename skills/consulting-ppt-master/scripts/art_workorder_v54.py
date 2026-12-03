"""Evidence-bound image generation/revision work orders for a host image tool.
This script never calls or impersonates an image model; no network or API credentials.
"""
import argparse,json,math
from pathlib import Path
from PIL import Image
from evidence_v52 import verify,digest,local,require

def make_orders(brief,root):
    proof=verify(brief,root);require(not proof['errors'],'source evidence failed')
    orders=[]
    for i,s in enumerate(brief.get('slides',[]),1):
        intent=s.get('image_intent');feature=s.get('layout')=='feature'
        if not intent and not feature:continue
        role=intent or s.get('asset_caption');require(isinstance(role,str) and role.strip(),'meaningful art role required')
        anchors=[]
        for it in s.get('items',[]):
            if 'anchor' not in it:continue
            a=it['anchor'];require(isinstance(a,list) and len(a)==2 and all(type(v) in (float,int) and math.isfinite(v) and 0<=v<=1 for v in a),'invalid planned art anchor');require(it.get('evidence_ids') and set(it['evidence_ids'])<=set(s['evidence_ids']),'unbound art anchor');anchors.append({'subject':it['title'],'relative_xy':a,'evidence_ids':it['evidence_ids']})
        orders.append({'slide':i,'status':'WAITING_HOST_GENERATOR','requested_model':'gpt-image-2.5-sunburst','claim':s['title'],'art_role':role,'evidence_ids':s['evidence_ids'],'visual_subjects':anchors,'generation_brief':'Generate a text-free concept artwork for '+role+'. Compose the named subjects around the planned normalized anchors; keep distinct silhouettes and readable whitespace. Do not invent technical relations, quantities, measured results, badges, actual facility depictions or institutional logos. No letters, labels or embedded slide UI. Preserve original aspect ratio; all factual labels and technical connections remain editable overlays. The actual image must be visually reviewed and anchors corrected after generation.','provenance_required':['tool','requested_model','confirmed_model','model_confirmation_basis','generation_id','sha256','file','reviewer','review','anchor_review'],'revision_limit':3})
    return {'status':'WORK_ORDERS_ONLY','orders':orders,'source_proof':proof,'limitation':'Host must actually invoke an available image generator and verify model and result. Orders do not create an image or confirm exact model.'}

def intake(order,record,root):
    require(record.get('review') in ('ACCEPT','REJECT'),'explicit actual visual review required');require(record.get('reviewer') and record.get('generation_id') and record.get('tool') and record.get('critique'),'missing provenance or actual critique')
    f=local(root,record['file']);require(record.get('sha256')==digest(f),'image hash mismatch')
    with Image.open(f) as im:require(im.format in ('PNG','JPEG') and min(im.size)>=512,'invalid image format/resolution');size=list(im.size)
    if record['review']=='REJECT':
        n=record.get('attempt',1);require(type(n)==int and 1<=n<=order['revision_limit'],'invalid attempt')
        return {'status':'REVISE_WITH_HOST' if n<order['revision_limit'] else 'BLOCKED_REVISION_LIMIT','attempt':n,'generation_brief':order['generation_brief']+' Correct the following visually observed defects without changing the verified claim: '+record['critique'],'previous_image_sha256':record['sha256'],'size':size}
    verified=record.get('confirmed_model')==order['requested_model'] and bool(record.get('model_confirmation_basis'))
    anchor_review=record.get('anchor_review')=='PASS' or not order.get('visual_subjects')
    return {'status':'ASSET_RECORD_PASS' if verified and anchor_review else 'BLOCKED_MODEL_OR_ANCHOR_UNVERIFIED','size':size,'confirmed_model':record.get('confirmed_model','UNKNOWN'),'limitation':'Record validation only. Model identity must be backed by real host metadata, not self-declared. G7 and all existing gates remain mandatory.'}
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('brief');ap.add_argument('--output',required=True);a=ap.parse_args();p=Path(a.brief);o=make_orders(json.loads(p.read_text()),p.parent);Path(a.output).write_text(json.dumps(o,ensure_ascii=False,indent=2));print(o['status'],len(o['orders']))
