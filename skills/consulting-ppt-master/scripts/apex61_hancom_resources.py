"""Read-only HWP/HWPX resource ledger. Byte and raster integrity, not native layout.
본 제품은 한컴의 HWP 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.
"""
import argparse, hashlib, io, json, re, warnings
from pathlib import Path
from PIL import Image
from apex58_hancom import Package,extract,tag,ns,require
from apex57_hwp import CFB,decompress,MAX
from apex56_integrity import sha,save
LIMIT=512*1024*1024

def raster(b):
 try:
  with warnings.catch_warnings():
   warnings.simplefilter('error',Image.DecompressionBombWarning)
   with Image.open(io.BytesIO(b)) as im:
    if im.format not in ('PNG','JPEG','GIF','BMP','TIFF','WEBP'):return None
    if im.width*im.height>32_000_000:return None
    meta={'format':im.format,'width':im.width,'height':im.height,'frames':getattr(im,'n_frames',1)};im.verify()
   return meta
 except (OSError,ValueError,Image.DecompressionBombError,Image.DecompressionBombWarning):return None

def ledger(path):
 p=Path(path);before=sha(p);units=extract(p);rows=[];total=0;tags={};refs=[]
 def append(n,b,kind,try_raster=False,raw_deflate=False):
  nonlocal total
  total+=len(b);require(total<=LIMIT,'resource ledger expanded size limit')
  r={'locator':n,'kind':kind,'size':len(b),'sha256':hashlib.sha256(b).hexdigest(),'review_required':True}
  if try_raster:
   m=raster(b);encoding='stored'
   if not m and raw_deflate:
    try:
     decoded=decompress(b);m=raster(decoded);encoding='raw-deflate'
     if m:r['decoded_sha256']=hashlib.sha256(decoded).hexdigest()
    except (ValueError, OSError):pass
    except Exception as e:
     import zlib
     if not isinstance(e,zlib.error):raise
   if m:r.update(raster=m,encoding=encoding)
   else:r['decode_status']='UNSUPPORTED_OR_NOT_RASTER_REVIEW_REQUIRED'
  rows.append(r)
 if p.suffix.lower()=='.hwp':
  require(p.stat().st_size<=MAX,'oversized HWP');c=CFB(p.read_bytes())
  for n in sorted(c.paths):
   if c.paths[n][0]!=2:continue
   kind='binary' if n.startswith('BinData/') else 'script' if n.startswith('Scripts/') else 'stream'
   append(n,c.stream(n),kind,kind=='binary',kind=='binary')
 else:
  pkg=Package(p)
  try:
   hpf=pkg.xml('Contents/content.hpf');manifest={}
   for e in hpf.iter():
    if tag(e)=='item':
     key=e.get('id');href=e.get('href','');manifest[key]=None if e.get('isEmbeded')=='0' or re.match(r'^[a-zA-Z]+:',href) else pkg.target(href)
   for n in sorted(pkg.names):
    if n.endswith('/'):continue
    b=pkg.z.read(n);kind='binary' if n.startswith('BinData/') else 'script' if n.startswith('Scripts/') else 'xml' if n.lower().endswith(('.xml','.hpf')) else 'member'
    append(n,b,kind,kind=='binary')
    if kind=='xml':
     root=pkg.xml(n);c={}
     for i,e in enumerate(root.iter()):
      k=e.tag;c[k]=c.get(k,0)+1
      for a,v in e.attrib.items():
       if a.rsplit('}',1)[-1]=='binaryItemIDRef':refs.append({'member':n,'element_index':i,'reference_id':v,'target':manifest.get(v),'resolved':v in manifest and manifest[v] is not None})
     tags[n]=c
  finally:pkg.close()
 require(sha(p)==before,'source changed during ledger')
 return {'schema':'apex-hancom-resource-ledger-v1','source_sha256':before,'format':p.suffix.lower()[1:],'members':rows,'xml_tag_inventory':tags,'binary_references':refs,'unit_count':len(units),'status':'RESOURCE_INVENTORY_REVIEW_REQUIRED','native_layout_verified':False,'limits':'All reachable member bytes are hashed. Raster header/verification is not a native Hancom rendering. Formulas, OLE, unknown controls, relationships and page layout need independent review.'}
if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('source');a.add_argument('--output',required=True);x=a.parse_args();save(x.output,ledger(x.source))
