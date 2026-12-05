"""Actual PDF render screening. Flags risks rather than claiming aesthetic certainty."""
from pathlib import Path
import math
from apex56_integrity import sha,norm,save
from PIL import Image
import numpy as np

def scan(pdf,out):
 import fitz
 out=Path(out);out.mkdir(parents=True,exist_ok=True);pages=[];critical=[];warnings=[]
 def area(r):return max(0,r.get_area())
 def overlap(a,b):return area(a&b)/max(area(a),1e-6)
 def lum(c):
  v=np.array(c,dtype=float)/255;v=np.where(v<=.04045,v/12.92,((v+.055)/1.055)**2.4);return float(v@[.2126,.7152,.0722])
 with fitz.open(pdf) as d:
  for i,p in enumerate(d,1):
   px=p.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False);f=out/f'slide-{i:03}.png';px.save(f);im=Image.open(f).convert('RGB');a=np.asarray(im);sx=a.shape[1]/p.rect.width;sy=a.shape[0]/p.rect.height
   spans=p.get_texttrace();drawings=p.get_drawings();images=p.get_image_info();covers=[];sp=[]
   for z in drawings:
    if 'f' in z.get('type','') and (z.get('fill_opacity') or 0)>.95:covers.append((z.get('seqno',-1),fitz.Rect(z['rect']),'vector'))
   # get_bboxlog exposes the paint order of image operations; geometry is a risk estimate.
   for seq,z in enumerate(p.get_bboxlog()):
    if z[0]=='fill-image':covers.append((seq,fitz.Rect(z[1]),'raster'))
   for z in spans:
    if not z.get('chars'):continue
    r=fitz.Rect(z['bbox']);s=''.join(chr(c[0]) for c in z['chars'] if 0<=c[0]<=0x10ffff);seq=z['seqno'];sp.append((r,s,seq));
    if '\ufffd' in s or '\u25a1' in s:warnings.append({'slide':i,'type':'possible_missing_glyph','text':s})
    if overlap(r,p.rect)<.97:critical.append({'slide':i,'type':'outside_canvas','text':s,'bbox':list(r)})
    for cs,cr,ct in covers:
     ov=overlap(r,cr)
     if cs>seq and ov>.08:
      item={'slide':i,'type':'possible_occlusion','text':s,'cover_type':ct,'overlap_fraction':round(ov,3),'bbox':list(r)}
      # Bounding box is not a real alpha mask: even a full rect may be a nonrectangular path.
      warnings.append(item);break
    # Conservative contrast proxy: sample around the glyph box, not the foreground strokes.
    if z.get('colorspace')==3 and isinstance(z.get('color'),tuple) and len(z['color'])==3:
     c=z['color'];fg=lum(np.array(c)*255);x0=max(0,int(r.x0*sx));x1=min(a.shape[1],int(r.x1*sx));y0=max(0,int(r.y0*sy));y1=min(a.shape[0],int(r.y1*sy));ring=[]
     for yy in (y0-2,y1+1):
      if 0<=yy<a.shape[0] and x1>x0:ring.extend(a[yy,x0:x1:3])
     if ring:
      bg=lum(np.median(ring,axis=0));ratio=(max(fg,bg)+.05)/(min(fg,bg)+.05);limit=3 if z.get('size',0)>=18 else 4.5
      if ratio<limit:warnings.append({'slide':i,'type':'contrast_proxy','text':s,'ratio':round(ratio,2),'limit':limit})
   for j,(r,s,seq) in enumerate(sp):
    for q,t,other in sp[j+1:]:
     if seq!=other and overlap(r,q)>.25 and overlap(q,r)>.25:warnings.append({'slide':i,'type':'span_overlap','first':s,'second':t})
   gray=np.asarray(im.convert('L').resize((16,16)));h=tuple((gray>gray.mean()).flatten().tolist());pages.append({'slide':i,'image':str(f),'sha256':sha(f),'fonts':sorted(set(z.get('font','') for z in spans)),'span_count':len(spans),'image_count':len(images),'fingerprint':''.join('1' if x else '0' for x in h)})
 for j,p in enumerate(pages):
  for q in pages[j+1:]:
   dist=sum(a!=b for a,b in zip(p['fingerprint'],q['fingerprint']))
   if dist<=8:warnings.append({'type':'similar_layout_or_content','slides':[p['slide'],q['slide']],'perceptual_distance':dist})
 result={'status':'BLOCKED' if critical else 'REVIEW_REQUIRED' if warnings else 'SCREEN_PASS_ONLY','critical':critical,'warnings':warnings,'pages':pages,'pdf_sha256':sha(pdf),'limitations':'Geometry/paint order and sampled contrast are conservative risk screens, not true alpha visibility, OCR, semantic or aesthetic certification. Every page and warning requires actual independent review.'};save(out/'visual-screen.json',result);return result
