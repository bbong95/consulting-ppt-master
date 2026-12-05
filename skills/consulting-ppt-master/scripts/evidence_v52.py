"""Exact source binding. Locators are explicit; absent/unsupported text is a blocker, never inferred."""
import hashlib, re, unicodedata, csv, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

def digest(p):
    h=hashlib.sha256()
    with Path(p).open('rb') as f:
        for c in iter(lambda:f.read(1024*1024),b''):h.update(c)
    return h.hexdigest()

def require(condition,message):
    if not condition:raise ValueError(message)

def norm(t):return re.sub(r'\s+','',unicodedata.normalize('NFC',str(t)))
def local(root,name):
    p=(Path(root)/name).resolve();r=Path(root).resolve()
    if not p.is_relative_to(r) or not p.is_file():raise ValueError('source missing/outside project: '+str(name))
    return p

def extract(p,loc):
    ext=p.suffix.lower();kind=loc.get('kind');index=loc.get('index')
    if kind=='inventory_unit':
        from apex56_integrity import inventory
        require(isinstance(loc.get('locator'),str),'inventory unit locator required')
        inv=inventory(p.parent,[p.name]);require(not inv['blockers'],'inventory source blocked')
        matches=[u for u in inv['units'] if u['locator']==loc['locator'] and not u['review_required']]
        require(len(matches)==1,'unique literal inventory unit unavailable');return matches[0]['text']
    if ext in ('.hwp','.hwpx') and kind=='hancom_unit':
        from apex58_hancom import quote
        require(isinstance(loc.get('locator'),str),'Hancom unit locator required')
        return quote(p,loc['locator'])
    if ext=='.hwp' and kind=='hwp_record':
        from apex57_hwp import extract as read_hwp
        section=loc.get('section');require(type(section)==int and section>=0 and type(index)==int and index>=1,'invalid HWP locator')
        target=f'BodyText/Section{section}:record:{index}'
        matches=[u['text'] for u in read_hwp(p) if u['locator']==target and u['kind']=='text']
        require(len(matches)==1,'HWP text record unavailable');return matches[0]
    if ext in ('.txt','.md','.csv') and kind=='line':
        lines=p.read_text(encoding='utf-8-sig').splitlines();end=loc.get('end',index)
        if type(index)!=int or type(end)!=int or not 1<=index<=end<=len(lines):raise ValueError('invalid line locator')
        return '\n'.join(lines[index-1:end])
    if ext=='.pdf' and kind=='page':
        import fitz
        with fitz.open(p) as d:
            if type(index)!=int or not 1<=index<=len(d):raise ValueError('invalid PDF page')
            return d[index-1].get_text()
    if ext=='.pptx' and kind=='slide':
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        d=Presentation(p)
        if type(index)!=int or not 1<=index<=len(d.slides):raise ValueError('invalid slide')
        def walk(shapes):
            for s in shapes:
                if s.shape_type==MSO_SHAPE_TYPE.GROUP:yield from walk(s.shapes)
                elif s.has_text_frame:yield s.text
                elif s.has_table:
                    for row in s.table.rows:yield ' '.join(c.text for c in row.cells)
        return '\n'.join(walk(d.slides[index-1].shapes))
    if ext=='.docx' and kind=='paragraph':
        from docx import Document
        d=Document(p);end=loc.get('end',index)
        if type(index)!=int or type(end)!=int or not 1<=index<=end<=len(d.paragraphs):raise ValueError('invalid paragraph')
        return '\n'.join(x.text for x in d.paragraphs[index-1:end])
    if ext in ('.xlsx','.xlsm') and kind=='cell':
        # Read stored XML only. No macros or formula evaluation. Formula and cached value are distinct.
        import posixpath
        from defusedxml.ElementTree import fromstring
        ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
        with zipfile.ZipFile(p) as z:
            wb=fromstring(z.read('xl/workbook.xml'));rels=fromstring(z.read('xl/_rels/workbook.xml.rels'))
            sheet=next((x for x in wb.findall('s:sheets/s:sheet',ns) if x.get('name')==loc.get('sheet')),None)
            require(sheet is not None,'unknown sheet');rid=sheet.get('{'+ns['r']+'}id')
            rel=next((x for x in rels if x.get('Id')==rid),None);require(rel is not None and rel.get('TargetMode')!='External','invalid sheet relationship');target=rel.get('Target');target=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target));require(target.startswith('xl/'),'invalid worksheet path')
            sh=fromstring(z.read(target));cell=next((x for x in sh.findall('.//s:c',ns) if x.get('r')==loc.get('address')),None);require(cell is not None,'unknown cell');v=cell.findtext('s:v','',ns);formula=cell.findtext('s:f',None,ns);t=cell.get('t')
            if formula is not None:
                if loc.get('mode')=='formula':return '='+formula
                require(loc.get('mode')=='stored_cache' and v!='','formula cache not authorized or unavailable')
            if t=='s':
                ss=fromstring(z.read('xl/sharedStrings.xml'));entry=ss.findall('s:si',ns)[int(v)];return ''.join(x.text or '' for x in entry.findall('.//s:t',ns))
            if t=='inlineStr':return ''.join(x.text or '' for x in cell.findall('.//s:t',ns))
            return v
    if ext=='.hwpx' and kind=='section':
        from defusedxml.ElementTree import fromstring
        require(type(index)==int and index>=1,'invalid section')
        with zipfile.ZipFile(p) as z:
            name=f'Contents/section{index-1}.xml';require(name in z.namelist(),'unknown section');root=fromstring(z.read(name));return '\n'.join(x.text or '' for x in root.iter() if x.tag.rsplit('}',1)[-1]=='t')
    raise ValueError('unsupported locator/file; use reviewed source extract and retain original reference')

def verify(brief,root):
    ev={};errors=[];cache={};hancom_indices={};unit_indices={}
    for e in brief.get('evidence',[]):
        try:
            k=e['id']; require(isinstance(k,str) and k and k not in ev,'duplicate/empty evidence ID')
            p=local(root,e['file']);h=cache.get(str(p));h=h or digest(p);cache[str(p)]=h;require(h==e['sha256'],'source hash mismatch')
            if e['locator'].get('kind')=='inventory_unit':
                from apex56_integrity import inventory
                key=str(p)
                if key not in unit_indices:
                    inv=inventory(p.parent,[p.name]);require(not inv['blockers'],'inventory source blocked')
                    unit_indices[key]={u['locator']:u for u in inv['units'] if not u['review_required']}
                u=unit_indices[key].get(e['locator'].get('locator'));require(u is not None,'literal inventory unit unavailable');passage=u['text']
            elif p.suffix.lower() in ('.hwp','.hwpx') and e['locator'].get('kind')=='hancom_unit':
                key=str(p)
                if key not in hancom_indices:
                    from apex58_hancom import extract as extract_hancom
                    units=extract_hancom(p); require(digest(p)==h,'source modified during parse')
                    by={u['locator']:u for u in units};require(len(by)==len(units),'duplicate Hancom locator');cells={}
                    for u in units:
                        cell=u.get('details',{}).get('cell')
                        if cell and u['kind']=='text':cells.setdefault(cell,[]).append(u['text'])
                    hancom_indices[key]=(by,cells)
                by,cells=hancom_indices[key];loc=e['locator'].get('locator');u=by.get(loc);require(u and u['kind'] in ('text','cell'),'unknown or nontext Hancom locator');passage=u['text'] if u['kind']=='text' else '\n'.join(cells.get(loc,[]))
            else:passage=extract(p,e['locator'])
            q=norm(e['quote']);require((len(q)>=8 and q in norm(passage)) or (e['locator'].get('kind') in ('cell','hancom_unit','inventory_unit') and bool(q) and q==norm(passage)),'quote missing/too short')
            ev[k]=e
        except Exception as ex:errors.append(f"{e.get('id','?')}: {ex}")
    for f,h in cache.items():
        try:require(digest(Path(f))==h,'source modified during verification')
        except Exception as ex:errors.append(str(ex))
    if not ev:errors.append('no verified source evidence')
    for i,s in enumerate(brief.get('slides',[]),1):
        for key in ('title','decision','conclusion'):
            if not isinstance(s.get(key),str) or not s[key].strip():errors.append(f'slide {i}: missing {key}')
        claims=s.get('claims',[])
        if not isinstance(claims,list) or not claims:errors.append(f'slide {i}: missing claims');continue
        for c in claims:
            ids=c.get('evidence_ids',[]);status=c.get('status')
            if not c.get('text') or not isinstance(ids,list) or not ids or any(x not in ev for x in ids):errors.append(f'slide {i}: unbound claim')
            if status not in ('source_fact','proposal','inference','example'):errors.append(f'slide {i}: missing claim status')
            if status=='source_fact' and ids and all(x in ev for x in ids) and not any(norm(c.get('text','')) in norm(ev[x]['quote']) for x in ids):errors.append(f'slide {i}: fact wording not exact; record as inference or use exact quotation')
        used={x for c in claims for x in c.get('evidence_ids',[])}
        if set(s.get('evidence_ids',[]))!=used:errors.append(f'slide {i}: evidence ID mismatch')
    return {'verified_ids':list(ev),'errors':errors,'verdict':'SOURCE_BINDING_PASS' if not errors else 'BLOCKED','limitation':'Exact quote and file binding only. Entailment, visual evidence and semantic completeness require review.'}
