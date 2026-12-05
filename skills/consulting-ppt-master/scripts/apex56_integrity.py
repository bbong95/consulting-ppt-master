"""Deterministic source, copy and output checks. No model-authorship or semantic PASS claims."""
from __future__ import annotations
import hashlib,json,re,unicodedata,zipfile,collections
from pathlib import Path
from defusedxml.ElementTree import fromstring

DOTS='\u00b7\u318d\u30fb\u2027\u2219\uff65'
NUM=re.compile(r'(?<![0-9.])[-+−]?\d[\d,]*(?:\.\d+)?(?:\s*(?:%|원|억|만|조|년|개월|일|시간|GB|TB|MB|ms|km|명|건|개|종|장))?',re.I)

def sha(p):
 h=hashlib.sha256()
 with Path(p).open('rb') as f:
  for c in iter(lambda:f.read(1048576),b''):h.update(c)
 return h.hexdigest()
def norm(s):return re.sub(r'\s+','',unicodedata.normalize('NFC',str(s)))
def stable(s):return hashlib.sha256(str(s).encode('utf-8')).hexdigest()
def load(p):return json.loads(Path(p).read_text(encoding='utf-8'))
def save(p,o):
 p=Path(p);p.parent.mkdir(parents=True,exist_ok=True);q=p.with_suffix(p.suffix+'.tmp');q.write_text(json.dumps(o,ensure_ascii=False,indent=2),encoding='utf-8');q.replace(p)
def local(root,name):
 p=(Path(root)/name).resolve();p.relative_to(Path(root).resolve())
 if not p.is_file():raise ValueError('missing: '+str(name))
 return p
def safe_zip(p):
 z=zipfile.ZipFile(p);ns=z.infolist();names=[i.filename for i in ns]
 if len(set(names))!=len(names) or any(not n or n.startswith('/') or re.match(r'^[A-Za-z]:',n) or '\\' in n or any(q in ('','.','..') for q in n.rstrip('/').split('/')) for n in names) or any(i.flag_bits & 1 or ((i.external_attr>>16)&0o170000)==0o120000 for i in ns):z.close();raise ValueError('unsafe, duplicate or encrypted archive entry')
 if len(ns)>20000 or sum(x.file_size for x in ns)>512*1024*1024 or any(x.file_size>100*1024*1024 for x in ns):z.close();raise ValueError('archive limits exceeded')
 return z

def inventory(root,files):
 root=Path(root); units=[]; blockers=[]; source=[];canonical=set();object_ledgers=[]
 if not isinstance(files,list) or not files:raise ValueError('source files required')
 if len(files)!=len(set(files)):raise ValueError('duplicate source files')
 for f in files:
  try:
   p=local(root,f);
   if p in canonical:raise ValueError('duplicate canonical source path')
   canonical.add(p);h=sha(p);source.append({'path':f,'sha256':h});ext=p.suffix.lower()
   def add(loc,t,kind='text',review=False,details=None):
    t=str(t or '')
    if not t.strip() and not review:return
    id='SRC-'+stable(f+'\0'+h+'\0'+loc)[:24]
    units.append(dict(id=id,file=f,sha256=h,locator=loc,kind=kind,text=t,review_required=review,**({'details':details} if details else {})))
   if ext in ('.txt','.md','.csv'):
    for i,t in enumerate(p.read_text(encoding='utf-8-sig').splitlines(),1):add(f'line:{i}',t)
   elif ext in ('.hwp','.hwpx'):
    from apex58_hancom import extract
    for u in extract(p):add(u['locator'],u['text'],u['kind'],u['review_required'],u.get('details'))
   elif ext=='.pdf':
    import fitz
    with fitz.open(p) as d:
     for i,page in enumerate(d,1):
      t=page.get_text();add(f'page:{i}',t,review=not bool(t.strip()))
      if page.get_images() or page.get_drawings():add(f'page:{i}:visual','',kind='visual',review=True)
   elif ext in ('.docx','.pptx'):
    with safe_zip(p) as z:
     names=z.namelist()
     if ext=='.docx':wanted=[n for n in names if re.fullmatch(r'word/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml',n)]
     elif ext=='.pptx':wanted=[n for n in names if re.fullmatch(r'ppt/(slides/slide\d+|notesSlides/notesSlide\d+|charts/chart\d+|diagrams/data\d+)\.xml',n)]
     else:wanted=[n for n in names if re.fullmatch(r'Contents/section\d+\.xml',n)]
     if not wanted:raise ValueError('no expected XML parts')
     for n in sorted(wanted):
      node=fromstring(z.read(n));i=0
      for el in node.iter():
       tag=el.tag.rsplit('}',1)[-1]
       if tag=='t' and el.text:i+=1;add(f'{n}:t:{i}',el.text)
       elif tag in ('v','f') and el.text and '/charts/' in n:i+=1;add(f'{n}:{tag}:{i}',el.text)
      if any(el.tag.rsplit('}',1)[-1] in ('pic','drawing','object','graphicFrame','shape','oleObject','img') for el in node.iter()):add(n+':visual','',kind='visual',review=True)
     for n in names:
      if '/embeddings/' in n or n.startswith('BinData/'):add(n,'',kind='embedded',review=True)
   elif ext in ('.xlsx','.xlsm'):
    import openpyxl
    with safe_zip(p):pass
    wb=openpyxl.load_workbook(p,read_only=True,data_only=False,keep_links=False)
    try:
     for ws in wb:
      if ws.max_row and ws.max_column and ws.max_row*ws.max_column>2_000_000:raise ValueError('worksheet bounding box too large; reviewed extraction needed')
      for row in ws.iter_rows():
       for c in row:
        if c.value is not None:add(f'{ws.title}!{c.coordinate}',c.value,'formula' if c.data_type=='f' else 'cell',c.data_type=='f')
    finally:wb.close()
    with safe_zip(p) as z:
     for n in z.namelist():
      if re.fullmatch(r'xl/(charts/chart\d+|drawings/drawing\d+)\.xml',n):add(n,'',kind='visual',review=True)
   elif ext in ('.html','.htm'):
    from bs4 import BeautifulSoup
    soup=BeautifulSoup(p.read_bytes(),'html.parser')
    for tag in soup(['script','style']):tag.decompose()
    for i,t in enumerate(soup.stripped_strings,1):add(f'dom-text:{i}',t)
    add('dom:render-review','',kind='visual',review=True)
   else:blockers.append({'file':f,'reason':'unsupported direct parser; original-preserving reviewed extract required'})
   if ext in ('.pdf','.docx','.pptx','.xlsx','.xlsm'):
    from apex72_source_objects import inspect_file
    ledger=inspect_file(p)
    if ledger['source_sha256']!=h:raise ValueError('object ledger source hash mismatch')
    for u in ledger.pop('units'):add(u['locator'],u['text'],u['kind'],True,u['details'])
    object_ledgers.append({'file':f,**ledger})
   if sha(p)!=h:raise ValueError('source changed during inventory')
  except Exception as e:blockers.append({'file':f,'reason':str(e)})
 if len({u['id'] for u in units})!=len(units):blockers.append({'reason':'duplicate source IDs'})
 return {'sources':source,'units':units,'blockers':blockers,'object_ledgers':object_ledgers,'limits':'Inventory is deterministic extraction, not semantic completeness. Visual, formula and embedded units require explicit review. HWP/HWPX structural units share one inventory contract; protected/unsupported variants and visual structure require review. Rebuild HWPX traces for changed locators.'}

def trace_check(inv,trace,slide_count):
 errors=[]; by={u['id']:u for u in inv['units']}; seen=set()
 if inv['blockers']:errors.append('unresolved source parser blockers')
 if not by:errors.append('empty inventory')
 for x in trace:
  k=x.get('source_id');s=x.get('status');slides=x.get('slides',[])
  if k not in by or k in seen:errors.append('unknown/duplicate source unit: '+str(k));continue
  seen.add(k)
  if s not in ('direct','partial','appendix','reference','excluded'):errors.append('unresolved disposition: '+k)
  if not isinstance(slides,list) or any(type(i) is not int or not 1<=i<=slide_count for i in slides):errors.append('invalid slide reference: '+k)
  if s in ('direct','partial','appendix') and not slides:errors.append('missing slide mapping: '+k)
  if s in ('partial','reference','excluded') and not str(x.get('reason','')).strip():errors.append('missing rationale: '+k)
  if s=='partial' and not str(x.get('remainder','')).strip():errors.append('unmapped remainder: '+k)
  if by[k]['review_required'] and not str(x.get('review_evidence','')).strip():errors.append('visual/formula review required: '+k)
 for k in sorted(set(by)-seen):errors.append('unmapped: '+k)
 return {'errors':errors,'units':len(by),'mapped':len(seen),'status':'BLOCKED' if errors else 'STRUCTURAL_PASS_ONLY'}

def numeric_tokens(s):return collections.Counter(norm(x.group()).replace(',','').replace('−','-') for x in NUM.finditer(s))
def copy_check(before,after,protected=(),allow_derived=False):
 errors=[];warnings=[]
 if not isinstance(before,str) or not isinstance(after,str) or not after.strip():return {'errors':['empty copy'],'warnings':[]}
 if any(c in after for c in DOTS):errors.append('middle dot prohibited in authored output')
 for token in protected:
  if not token or norm(token) not in norm(before) or norm(token) not in norm(after):errors.append('protected anchor missing: '+str(token))
 a,b=numeric_tokens(before),numeric_tokens(after)
 if a-b:errors.append('numeric tokens removed/altered: '+str(dict(a-b)))
 if b-a and not allow_derived:errors.append('new numeric tokens: '+str(dict(b-a)))
 if b-a and allow_derived:warnings.append('derived numeric tokens require independently recomputed evidence')
 for x in ('할 수 있다','해야 한다','하지 않는다','가능성','미확정','제외','이상','이하','초과','미만','않을','아니다','금지'):
  if x in before and x not in after:warnings.append('modality/condition changed; review required: '+x)
 from difflib import SequenceMatcher
 rate=1-SequenceMatcher(None,before,after,autojunk=False).ratio()
 if rate>.30:warnings.append('high rewrite ratio; conservative reread required')
 return dict(errors=errors,warnings=warnings,change_ratio=round(rate,4),status='BLOCKED' if errors else 'REVIEW_REQUIRED' if warnings else 'STRUCTURAL_PASS_ONLY',limitation='No authorship or entailment certification. Manual factual and modality review mandatory.')

def ppt_texts(p):
 from pptx import Presentation
 from pptx.enum.shapes import MSO_SHAPE_TYPE
 prs=Presentation(p);result=[]
 def walk(ss):
  for s in ss:
   if s.shape_type==MSO_SHAPE_TYPE.GROUP:yield from walk(s.shapes)
   elif s.has_text_frame:yield s.text
   elif s.has_table:
    for r in s.table.rows:
     for c in r.cells:yield c.text
   elif s.has_chart:
    for ser in s.chart.series:yield str(ser.name)
    try:
     for c in s.chart.plots[0].categories:yield str(c.label)
    except Exception:pass
 for i,s in enumerate(prs.slides,1):result.append({'slide':i,'text':list(walk(s.shapes)),'notes':s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''})
 return result

def output_text_check(ppt,pdf,expected):
 import fitz
 rows=ppt_texts(ppt);errors=[];pages=[]
 with fitz.open(pdf) as doc:
  if len(rows)!=len(doc) or len(rows)!=len(expected):errors.append('PPTX/PDF/expected page count mismatch')
  for row,page,exp in zip(rows,doc,expected):
   i=row['slide'];body=' '.join(row['text']);render=page.get_text();missing=[t for t in exp if norm(t) not in norm(body) or norm(t) not in norm(render)]
   dots=[c for c in DOTS if c in body or c in row['notes'] or c in render]
   if missing:errors.append(f'S{i}: expected text missing: {missing}')
   if dots:errors.append(f'S{i}: prohibited middle-dot characters in actual output')
   pages.append({'slide':i,'missing':missing,'dots':dots})
 return dict(errors=errors,pages=pages,pptx_sha256=sha(ppt),pdf_sha256=sha(pdf),status='BLOCKED' if errors else 'STRUCTURAL_PASS_ONLY')
