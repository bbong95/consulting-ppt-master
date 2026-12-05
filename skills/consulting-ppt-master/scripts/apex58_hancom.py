"""HWP/HWPX read-only structural source inventory; no document scripts executed.
본 제품은 한컴의 HWP 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.
Source: https://notice.hancom.com/support/downloadCenter/hwpOwpml
HWPX package: https://tech.hancom.com/hwpxformat/
Unknown controls and binary objects remain explicitly review-required. No layout equivalence claim.
"""
from pathlib import Path,PurePosixPath
import argparse,collections,hashlib,json,posixpath,re,struct,zipfile
from defusedxml.ElementTree import fromstring
from apex57_hwp import CFB,decompress,records,text_record,extract as legacy_hwp,MAX
HP='http://www.hancom.co.kr/hwpml/2011/paragraph'
HS='http://www.hancom.co.kr/hwpml/2011/section'
LIMIT=512*1024*1024

def require(ok,msg):
 if not ok:raise ValueError(msg)
def tag(e):return e.tag.rsplit('}',1)[-1]
def ns(e):return e.tag.split('}',1)[0][1:] if e.tag.startswith('{') else ''
def sha(b):return hashlib.sha256(b).hexdigest()
def unit(loc,kind,text='',review=False,**meta):return {'locator':loc,'kind':kind,'text':text,'review_required':review,'details':meta}
def uint(v,label):
 require(isinstance(v,str) and re.fullmatch(r'[0-9]+',v) is not None,label+' missing/invalid');n=int(v);require(n<=100000,label+' too large');return n

def grid(rows,cols,cells):
 """Sweep row intervals instead of allocating row_count * col_count matrix."""
 require(0<rows<=100000 and 0<cols<=100000 and len(cells)<=100000,'invalid/oversized table')
 events=collections.defaultdict(list)
 for i,c in enumerate(cells):
  r,k,rs,cs=c
  require(0<=r<rows and 0<=k<cols and rs>=1 and cs>=1 and r+rs<=rows and k+cs<=cols,'cell out of table bounds')
  events[r].append((1,i,k,k+cs));events[r+rs].append((-1,i,k,k+cs))
 active={};prev=0;full=True
 for y,ev in sorted(events.items()):
  if y>prev:
   end=0
   for a,b in sorted(active.values()):
    require(a>=end,'overlapping table cells');full=full and a==end;end=b
   full=full and end==cols
  for op,i,a,b in ev:
   if op==-1:active.pop(i,None)
   else:active[i]=(a,b)
  prev=y
 require(not active,'invalid table coverage events');return bool(full and prev==rows)

class Package:
 def __init__(self,p):
  self.z=zipfile.ZipFile(p);self.names=set();size=0
  try:
   for i in self.z.infolist():
    n=i.filename;parts=n.rstrip('/').split('/');require(n not in self.names and n and not n.startswith('/') and not re.match(r'^[A-Za-z]:',n) and '\\' not in n and all(x not in ('','.','..') for x in parts),'unsafe or duplicate ZIP entry');require(not i.flag_bits&1 and ((i.external_attr>>16)&0o170000)!=0o120000,'encrypted or symbolic-link ZIP member unsupported');require(i.file_size<=128*1024*1024,'oversize ZIP member');size+=i.file_size;self.names.add(n)
   require(len(self.names)<=20000 and size<=LIMIT,'ZIP limits exceeded')
   require('mimetype' in self.names and self.z.read('mimetype').strip()==b'application/hwp+zip','not an HWPX package')
   require('Contents/content.hpf' in self.names,'HWPX manifest missing')
   require(not any(n.lower().endswith('encryption.xml') for n in self.names),'encrypted package unsupported')
  except Exception:self.z.close();raise
 def close(self):self.z.close()
 def xml(self,n):
  r=fromstring(self.z.read(n));require(sum(1 for _ in r.iter())<=2_000_000,'XML node limit exceeded');return r
 def target(self,href):
  require(isinstance(href,str) and href and not any(x in href for x in ('\\','?', '#','%',':')) and not href.startswith('/'),'external/invalid manifest href')
  # Support producer root-relative paths and OPF-relative paths, never escape the package.
  candidates={posixpath.normpath(x) for x in (href,posixpath.join('Contents',href))};valid={n for n in candidates if n in self.names and not n.startswith('../') and not n.endswith('/')};require(len(valid)==1,'missing or ambiguous package target: '+href);return valid.pop()

def extract_hwpx(path):
 pkg=Package(path)
 try:
  hpf=pkg.xml('Contents/content.hpf');manifest={};out=[];spine=[]
  for e in hpf.iter():
   if tag(e)=='item':
    key=e.get('id');require(key and key not in manifest,'missing/duplicate manifest id');href=e.get('href','')
    if e.get('isEmbeded')=='0' or re.match(r'^[a-zA-Z]+:',href):
     manifest[key]=None;out.append(unit('manifest:'+key,'external_resource',review=True,href=href));continue
    manifest[key]=pkg.target(href)
   elif tag(e)=='itemref':spine.append(e.get('idref'))
  require(len(set(spine))==len(spine) and all(i in manifest for i in spine),'invalid manifest spine')
  section_files={n for n in pkg.names if re.fullmatch(r'Contents/section\d+\.xml',n)}
  ordered=[manifest[i] for i in spine if manifest[i] in section_files];require(bool(ordered) and len(set(ordered))==len(ordered) and set(ordered)==section_files,'section/spine mismatch')
  objects={'pic':'image','equation':'equation','ole':'embedded','oleObject':'embedded','chart':'chart','shape':'visual','rect':'visual','ellipse':'visual','line':'visual','polygon':'visual','arc':'visual','curve':'visual','container':'visual','textart':'visual','video':'embedded','connectLine':'visual'}
  notes={'footNote':'footnote','endNote':'endnote','header':'header','footer':'footer','caption':'caption','drawText':'textbox','hiddenComment':'comment'}
  controls={'fieldBegin','fieldEnd','bookmark','hyperlink','autoNum','newNum','compose','dutmal','markpenBegin','markpenEnd','formObject','button','checkButton','radioButton','comboBox','edit','listBox'}
  for section in ordered:
   root=pkg.xml(section);require(tag(root)=='sec' and ns(root)==HS,'invalid HWPX section namespace')
   def content(e):
    chunks=[e.text or '']
    for child in e:
     t=tag(child)
     if t in ('lineBreak','br'):chunks.append('\n')
     elif t=='tab':chunks.append('\t')
     elif t in ('fwSpace','nbSpace'):chunks.append(' ')
     elif t=='hyphen':chunks.append('-')
     else:
      # Any unknown inline object is separately reviewed; don't silently treat its semantics as text.
      chunks.append(child.text or '')
     chunks.append(child.tail or '')
    return ''.join(chunks)
   def walk(e,loc,ctx,depth=0):
    require(depth<=128,'XML depth limit');t=tag(e);context=dict(ctx);actual_ns=ns(e)
    if t=='tbl' and actual_ns==HP:
     rows=uint(e.get('rowCnt'),'rowCnt');cols=uint(e.get('colCnt'),'colCnt');cells=[]
     for tr in e:
      if tag(tr)!='tr':continue
      for tc in tr:
       if tag(tc)!='tc':continue
       ad=next((x for x in tc if tag(x)=='cellAddr'),None);sp=next((x for x in tc if tag(x)=='cellSpan'),None);require(ad is not None and sp is not None,'missing cell geometry');cells.append((uint(ad.get('rowAddr'),'rowAddr'),uint(ad.get('colAddr'),'colAddr'),uint(sp.get('rowSpan'),'rowSpan'),uint(sp.get('colSpan'),'colSpan')))
     full=grid(rows,cols,cells);out.append(unit(loc,'table',review=True,rows=rows,cols=cols,cell_count=len(cells),full_grid=full,parent_cell=ctx.get('cell')));context={'table':loc,'rows':rows,'cols':cols,'container':ctx.get('container','body')}
    elif t=='tc' and actual_ns==HP:
     require('table' in ctx,'orphan cell');ad=next((x for x in e if tag(x)=='cellAddr'),None);sp=next((x for x in e if tag(x)=='cellSpan'),None);require(ad is not None and sp is not None,'missing cell geometry');row,col,rs,cs=(uint(ad.get('rowAddr'),'rowAddr'),uint(ad.get('colAddr'),'colAddr'),uint(sp.get('rowSpan'),'rowSpan'),uint(sp.get('colSpan'),'colSpan'));context.update(cell=loc,row=row,col=col,row_span=rs,col_span=cs);out.append(unit(loc,'cell',review=True,**context))
    elif t in notes and actual_ns==HP:
     context['container']=notes[t];context['container_locator']=loc;out.append(unit(loc,notes[t],review=True,**ctx))
    elif t=='p' and actual_ns==HP:
     # Keep one paragraph unit, with run text joined in original order. Nested cells/notes are traversed separately.
     chunks=[]
     for child in e:
      if tag(child)=='run' and ns(child)==HP:
       for q in child:
        if tag(q)=='t' and ns(q)==HP:chunks.append(content(q))
     text=''.join(chunks)
     if text.strip():out.append(unit(loc,'text',text,False,**context))
    elif t in objects and actual_ns==HP:out.append(unit(loc,objects[t],review=True,**ctx))
    elif t=='img':
     ref=e.get('binaryItemIDRef');target=manifest.get(ref);require(ref and ref in manifest,'unresolved image reference');out.append(unit(loc,'image_ref',review=True,binary_id=ref,package_member=target,**ctx))
    elif t in controls and actual_ns==HP:out.append(unit(loc,'control',review=True,control=t,**ctx))
    elif t=='t' and actual_ns==HP:
     for j,x in enumerate(e):
      if tag(x) not in ('lineBreak','br','tab','fwSpace','nbSpace','hyphen'):out.append(unit(loc+f'/inline[{j+1}]','control',review=True,control=tag(x),**ctx))
     return
    counts=collections.Counter()
    for child in e:
     k=tag(child);counts[k]+=1;walk(child,loc+'/'+k+'['+str(counts[k])+']',context,depth+1)
   walk(root,section,{'container':'body'});out.append(unit(section+':layout-review','visual',review=True))
  for n in sorted(pkg.names):
   if n.startswith(('BinData/','Scripts/')) and not n.endswith('/'):
    b=pkg.z.read(n);out.append(unit(n,'embedded',review=True,byte_sha256=sha(b),size=len(b),executable=n.startswith('Scripts/')))
   elif n in ('Contents/header.xml','settings.xml','Contents/content.hpf','version.xml'):
    b=pkg.z.read(n);out.append(unit(n,'metadata',review=True,byte_sha256=sha(b),size=len(b)))
  require(len({u['locator'] for u in out})==len(out),'duplicate unit locator');return out
 finally:pkg.close()

def extract_hwp(path):
 # Retain all previous parser blockers and all native text locators. Add checked table geometry and context.
 legacy=legacy_hwp(path);by={u['locator']:u for u in legacy};c=CFB(Path(path).read_bytes());h=c.stream('FileHeader');compressed=bool(struct.unpack_from('<I',h,36)[0]&1);out=[];total=0
 for name in sorted((n for n in c.paths if re.fullmatch(r'BodyText/Section\d+',n)),key=lambda n:int(n.split('Section')[-1])):
  raw=c.stream(name);raw=decompress(raw) if compressed else raw;total+=len(raw);require(total<=MAX,'HWP expanded size limit');tables=[];contexts=[]
  def finish(t):
   if t['table'] is not None:
    t['table']['details']['full_grid']=grid(t['rows'],t['cols'],t['cells']);t['table']['details']['cell_count']=len(t['cells'])
  for idx,t,l,b in records(raw):
   loc=f'{name}:record:{idx}'
   while tables and l<=tables[-1]['level']:finish(tables.pop())
   while contexts and l<=contexts[-1][0]:contexts.pop()
   if t==71 and len(b)>=4:
    code=b[:4]
    if code==b' lbt':tables.append({'level':l,'table':None,'cells':[],'cell':None,'rows':0,'cols':0,'control':loc})
    elif code in (b'  nf',b'  ne',b'daeh',b'toof'):contexts.append((l,{b'  nf':'footnote',b'  ne':'endnote',b'daeh':'header',b'toof':'footer'}[code],loc))
   if tables and l==tables[-1]['level']+1:
    tab=tables[-1]
    if t==77:
     require(len(b)>=8 and tab['table'] is None,'invalid HWP table header');rows,cols=struct.unpack_from('<HH',b,4);require(rows and cols,'invalid HWP table dimensions');tab.update(rows=rows,cols=cols);u=unit(loc+':tag:77','table',review=True,rows=rows,cols=cols,control_locator=tab['control']);tab['table']=u;out.append(u);by.pop(u['locator'],None)
    elif t==72 and tab['table'] is not None:
     # 47-byte observed modern Hancom list header variant: cell coordinates follow 8-byte prefix.
     # Other variants and captions are not guessed; retain original review record.
     if len(b)==47:
      col,row,cs,rs=struct.unpack_from('<HHHH',b,8);require(0<=row<tab['rows'] and 0<=col<tab['cols'] and rs and cs,'invalid HWP cell geometry');tab['cells'].append((row,col,rs,cs));u=unit(loc+':tag:72','cell',review=True,table=tab['table']['locator'],row=row,col=col,row_span=rs,col_span=cs);tab['cell']=u['locator'];out.append(u);by.pop(u['locator'],None)
     else:tab['cell']=None
   if t==67 and loc in by:
    old=by.pop(loc);meta={'container':contexts[-1][1] if contexts else 'body'}
    if contexts:meta['container_locator']=contexts[-1][2]
    if tables and tables[-1]['table'] is not None:
     meta['table']=tables[-1]['table']['locator']
     if tables[-1]['cell']:meta['cell']=tables[-1]['cell']
    out.append(unit(loc,'text',old['text'],old['review_required'],**meta))
   elif loc+f':tag:{t}' in by:out.append(by.pop(loc+f':tag:{t}'))
  while tables:finish(tables.pop())
  loc=name+':layout-review'
  if loc in by:out.append(by.pop(loc))
 for u in by.values():
  if u['locator'] in c.paths and c.paths[u['locator']][0]==2:
   b=c.stream(u['locator']);u={**u,'details':{'byte_sha256':sha(b),'size':len(b),'executable':u['locator'].startswith('Scripts/')}}
  out.append(u)
 require(len({u['locator'] for u in out})==len(out),'duplicate unit locator');return out

def extract(path):
 p=Path(path);ext=p.suffix.lower();require(ext in ('.hwp','.hwpx'),'only HWP/HWPX');return extract_hwp(p) if ext=='.hwp' else extract_hwpx(p)
def quote(path,locator):
 units=extract(path);hits=[x for x in units if x['locator']==locator];require(len(hits)==1,'Hancom unit locator missing');u=hits[0]
 if u['kind']=='text':return u['text']
 if u['kind']=='cell':return '\n'.join(x['text'] for x in units if x['kind']=='text' and x.get('details',{}).get('cell')==locator)
 raise ValueError('visual/metadata unit has no direct textual quote; use reviewed evidence')
if __name__=='__main__':
 a=argparse.ArgumentParser(description=__doc__);a.add_argument('file');a.add_argument('--output',required=True);x=a.parse_args();p=Path(x.file);before=sha(p.read_bytes());u=extract(p);require(sha(p.read_bytes())==before,'source changed');Path(x.output).write_text(json.dumps({'schema':'apex-hancom-source-v1','source_sha256':before,'units':u},ensure_ascii=False,indent=2),encoding='utf-8')
