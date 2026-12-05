"""Read-only, position-bound PDF / OOXML object inventory. No visual or semantic approval.

Tables are detector candidates, not authoritative semantic grids. Relationship targets
are never opened outside the ZIP. Nested OOXML is inventoried, not executed. Existing
source text locators are preserved by the caller; new object units require review.
"""
from __future__ import annotations
import argparse, collections, hashlib, io, math, posixpath, re, zipfile
from pathlib import Path
from decimal import Decimal, InvalidOperation
from urllib.parse import unquote, urlsplit
from defusedxml.ElementTree import fromstring
from apex56_integrity import safe_zip, sha, save

LIMIT=512*1024*1024
PARTS=20000
MAX_PART=100*1024*1024

def digest(b):return hashlib.sha256(b).hexdigest()

def bbox(value):
    v=[float(n) for n in value]
    if len(v)!=4 or not all(math.isfinite(n) for n in v):raise ValueError('nonfinite object rectangle')
    return v

def pdf_objects(doc):
    if doc.needs_pass:raise ValueError('protected PDF requires authorized extraction')
    units=[];resources={};total=0;pages=[]
    def unit(loc,kind,details,text=''):
        units.append({'locator':loc,'kind':kind,'details':details,'text':text,'review_required':True})
    for i,page in enumerate(doc,1):
        base=f'page:{i}:objects';drawings=page.get_drawings();occurrences=page.get_image_info(hashes=False,xrefs=False)
        page_record={'page':i,'rotation':page.rotation,'page_box':bbox(page.rect),'crop_box':bbox(page.cropbox),'drawing_count':len(drawings),'image_occurrences':len(occurrences),'table_candidates':0}
        # Image occurrences include inline images; do not decode raster pixels or claim
        # that the separately enumerated resource xrefs identify every occurrence.
        for j,img in enumerate(occurrences,1):
            unit(f'{base}:image-occurrence:{j}','pdf_image_occurrence',{'page':i,'bbox':bbox(img['bbox']),'width':int(img['width']),'height':int(img['height']),'bpc':int(img['bpc']),'colorspace':int(img['colorspace']),'transform':[float(x) for x in img['transform']]})
        seen=set()
        for im in page.get_images(full=True):
            xref=int(im[0]);smask=int(im[1]);name=str(im[7]);key=(xref,smask,name)
            if key in seen:continue
            seen.add(key)
            for ref in (xref,smask):
                if not ref or ref in resources:continue
                raw=doc.xref_stream_raw(ref)
                if raw is None:raise ValueError('unreadable PDF image resource')
                total+=len(raw)
                if len(raw)>MAX_PART or total>LIMIT:raise ValueError('PDF image resource budget exceeded')
                resources[ref]={'xref':ref,'raw_stream_sha256':digest(raw),'bytes':len(raw)}
            unit(f'{base}:image-resource:{len(seen)}','pdf_image_resource',{'page':i,'name':name,'width':int(im[2]),'height':int(im[3]),'image':resources[xref],'smask':resources.get(smask),'rendered_occurrence_not_proven':True})
        if drawings:
            if not hasattr(page,'find_tables'):raise ValueError('PyMuPDF table detector unavailable; reviewed extraction required')
            tables=page.find_tables(paths=drawings).tables
            for j,t in enumerate(tables,1):
                cells=t.extract();rows=[]
                if len(cells)!=t.row_count or any(len(r)!=t.col_count for r in cells):raise ValueError('inconsistent PDF table detector result')
                for k,(r,geom) in enumerate(zip(cells,t.rows),1):
                    if len(geom.cells)!=t.col_count:raise ValueError('inconsistent PDF table geometry')
                    rows.append([{'row':k,'column':l,'text':v,'bbox':bbox(b) if b is not None else None} for l,(v,b) in enumerate(zip(r,geom.cells),1)])
                unit(f'{base}:table:{j}','pdf_table_candidate',{'page':i,'bbox':bbox(t.bbox),'row_count':t.row_count,'column_count':t.col_count,'rows':rows,'detector':'pymupdf-lines-candidate'},'\n'.join('\t'.join('' if v is None else str(v) for v in r) for r in cells));page_record['table_candidates']+=1
        for j,a in enumerate(page.annots() or [],1):
            unit(f'{base}:annotation:{j}','pdf_annotation',{'page':i,'xref':a.xref,'type':a.type[1],'bbox':bbox(a.rect)})
        for j,w in enumerate(page.widgets() or [],1):
            unit(f'{base}:widget:{j}','pdf_widget',{'page':i,'xref':w.xref,'type':w.field_type_string,'name':w.field_name,'bbox':bbox(w.rect)},str(w.field_value) if w.field_value is not None else '')
        pages.append(page_record)
    # Attachments are not extracted or opened. Even their existence requires review.
    for i in range(doc.embfile_count()):
        info=doc.embfile_info(i);unit(f'pdf:attachment:{i+1}','pdf_attachment',{'name':info.get('name'),'filename':info.get('filename'),'size':info.get('size'),'length':info.get('length'),'opaque':True})
    return {'schema':'apex-pdf-object-ledger-v1','pages':pages,'unique_image_stream_xrefs':len(resources),'units':units,'counts':dict(collections.Counter(u['kind'] for u in units)),'limits':'Image resource streams are not decoded or matched to occurrences; table candidates are line-detector results, not all tables or merged-cell semantic certification. Native layout and visual review required.'}

def source_of_rels(n):
    if n=='_rels/.rels':return ''
    folder,file=posixpath.split(n)
    if posixpath.basename(folder)!='_rels' or not file.endswith('.rels'):raise ValueError('invalid relationship part: '+n)
    return posixpath.join(posixpath.dirname(folder),file[:-5])

def resolve_target(owner,target):
    # OPC relative targets may use ../, but may not escape the package. Never read
    # from the filesystem or follow URI schemes. Decode before checking components.
    if not isinstance(target,str) or not target or '\\' in target:raise ValueError('invalid internal relationship target')
    u=urlsplit(target)
    if u.scheme or u.netloc or u.query:raise ValueError('non-package relationship target')
    decoded=unquote(u.path)
    if '\\' in decoded or '\x00' in decoded or ':' in decoded:raise ValueError('unsafe internal relationship target')
    if not decoded and u.fragment:return owner
    stack=[] if decoded.startswith('/') else posixpath.dirname(owner).split('/') if posixpath.dirname(owner) else []
    for segment in decoded.split('/'):
        if segment in ('','.'):continue
        if segment=='..':
            if not stack:raise ValueError('relationship escapes package root')
            stack.pop()
        else:stack.append(segment)
    if not stack:raise ValueError('empty package relationship target')
    return '/'.join(stack)

def object_kind(n):
    lower=n.lower();p=lower.split('/');base=p[-1]
    if 'activex' in p or base.endswith(('vbaproject.bin','.vbs','.js','.exe','.dll','.ps1')):return 'office_active_opaque'
    if 'embeddings' in p:return 'office_embedded'
    if 'media' in p:return 'office_media'
    if 'charts' in p and base.endswith('.xml'):return 'office_chart'
    if 'diagrams' in p and base.endswith('.xml'):return 'office_diagram'
    if 'drawings' in p and base.endswith(('.xml','.vml')):return 'office_drawing'
    if 'pivotcache' in p or 'pivottables' in p:return 'office_pivot'
    if 'externallinks' in p:return 'office_external_link'
    if base.startswith('vmldrawing'):return 'office_drawing'
    return None

def local_tag(el):return el.tag.rsplit('}',1)[-1]
def direct(el,tag):return next((c for c in el if local_tag(c)==tag),None)
def literal_rich_text(el):
    # Only visible string runs, not phonetic guides or extension metadata.
    if el is None:return ''
    return ''.join((c.text or '') if local_tag(c)=='t' else ''.join(t.text or '' for t in c if local_tag(t)=='t') if local_tag(c)=='r' else '' for c in el)

def workbook_units(z,names,relations,prefix):
    """Extract explicit embedded XLSX cell values, formulas and cache separately.
    Formula evaluation, external links, date/format interpretation and chart inference
    are intentionally excluded. All records are source-review units."""
    book='xl/workbook.xml'
    if book not in names:return []
    root=fromstring(z.read(book));by_id={r['id']:r for r in relations if r['owner']==book};shared=[];out=[]
    calc=direct(root,'calcPr');settings=dict(calc.attrib) if calc is not None else {}
    formula_policy_reason=None
    if settings.get('fullPrecision','1') not in ('1','true'):formula_policy_reason='precision-as-displayed or unknown precision setting'
    elif settings.get('iterate','0') not in ('0','false'):formula_policy_reason='iterative calculation setting unsupported'
    elif settings.get('refMode','A1')!='A1':formula_policy_reason='non-A1 calculation setting unsupported'
    shared_rels=[r for r in by_id.values() if r['type'].endswith('/sharedStrings')]
    if len(shared_rels)>1:raise ValueError('ambiguous embedded shared strings')
    if shared_rels:
        r=shared_rels[0]
        if r['resolution']!='IN_PACKAGE':raise ValueError('embedded shared strings unavailable')
        shared=[literal_rich_text(c) for c in fromstring(z.read(r['resolved_part'])) if local_tag(c)=='si']
    sheets=direct(root,'sheets')
    if sheets is None:raise ValueError('embedded workbook sheet inventory missing')
    used=set();addresses=set();count=0
    for sheet in sheets:
        if local_tag(sheet)!='sheet':continue
        name=sheet.get('name');rid=next((v for k,v in sheet.attrib.items() if k.endswith('}id')),None);r=by_id.get(rid)
        if not name or name in used or not r or r['resolution']!='IN_PACKAGE':raise ValueError('embedded workbook sheet unresolved')
        used.add(name);part=r['resolved_part']
        if not r['type'].endswith('/worksheet'):
            out.append({'locator':'office-workbook-sheet:'+prefix+part,'kind':'office_workbook_sheet_review','details':{'sheet':name,'part':part,'relationship_type':r['type'],'opaque':True},'text':'','review_required':True});continue
        sheet_data=direct(fromstring(z.read(part)),'sheetData')
        if sheet_data is None:raise ValueError('embedded worksheet sheetData missing')
        for row in sheet_data:
            if local_tag(row)!='row':continue
            for c in row:
                if local_tag(c)!='c':continue
                count+=1
                if count>2_000_000:raise ValueError('embedded workbook cell budget exceeded')
                address=c.get('r');typ=c.get('t','n');key=(part,address)
                if not address or not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]{0,6}',address) or key in addresses:raise ValueError('missing or duplicate embedded cell address')
                addresses.add(key);v=direct(c,'v');f=direct(c,'f');raw=v.text if v is not None else None;formula=f.text if f is not None else None
                if typ=='s':
                    if raw is None or not raw.isdecimal() or int(raw)>=len(shared):raise ValueError('embedded shared string index invalid')
                    text=shared[int(raw)]
                elif typ=='inlineStr':text=literal_rich_text(direct(c,'is'))
                else:text=raw if raw is not None else ''
                if f is not None:display='='+ (formula or '') # shared/array formula may have no explicit expression
                else:display=text
                meta={'package_path':prefix,'sheet':name,'sheet_state':sheet.get('state','visible'),'part':part,'address':address,'cell_type':typ,'style_index':c.get('s'),'raw_value':raw,'literal_value':text,'formula_present':f is not None,'formula':formula,'formula_attributes':dict(f.attrib) if f is not None else None,'formula_evaluated':False,'formula_audit_policy_reason':formula_policy_reason if f is not None else None}
                out.append({'locator':'office-workbook-cell:'+prefix+part+':'+address,'kind':'office_workbook_cell','details':meta,'text':display,'review_required':True})
    return out

def chart_cache_units(z,names,relations,prefix,units):
    """Compare supported one-dimensional native chart caches with their embedded
    workbook's explicit cell values. Missing, unsupported, formula and external
    references remain review findings; no formatting or recalculation is inferred.
    """
    from openpyxl.utils.cell import range_boundaries,get_column_letter
    wb_cells={(u['details']['package_path'],u['details']['sheet'],u['details']['address']):u['details'] for u in units if u['kind']=='office_workbook_cell'}
    from apex73_formula_audit import number,Review
    formula_checks={(u['details']['package_path'],u['details']['sheet'],u['details']['address']):u['details'] for u in units if u['kind']=='office_formula_arithmetic_review'}
    by_owner=collections.defaultdict(dict)
    for r in relations:by_owner[r['owner']][r['id']]=r
    result=[]
    for n in sorted(names):
        if not re.fullmatch(r'(?:ppt|word|xl)/charts/chart[^/]*\.xml',n):continue
        root=fromstring(z.read(n));ext=direct(root,'externalData');rid=next((v for k,v in ext.attrib.items() if k.endswith('}id')),None) if ext is not None else None;r=by_owner[n].get(rid);book=prefix+r['resolved_part']+'!/' if r and r['resolution']=='IN_PACKAGE' else None
        # A native chart in an XLSX can refer directly to that workbook.
        if ext is None and n.startswith('xl/charts/') and 'xl/workbook.xml' in names:book=prefix
        if book is not None and not any(k[0]==book for k in wb_cells):book=None
        refs=[e for e in root.iter() if local_tag(e) in ('strRef','numRef','multiLvlStrRef')]
        for i,e in enumerate(refs,1):
            kind=local_tag(e);f=direct(e,'f');formula=f.text if f is not None else None;meta={'chart_part':n,'package':prefix or 'root','formula':formula,'reference_type':kind,'embedded_workbook':book,'status':'REVIEW_REQUIRED','points':[]}
            try:
                if book is None or kind=='multiLvlStrRef':raise ValueError('unsupported or unresolved embedded workbook reference')
                if not formula or '!' not in formula:raise ValueError('unsupported chart reference expression')
                sheet,rng=formula.rsplit('!',1)
                if sheet.startswith("'") and sheet.endswith("'"):sheet=sheet[1:-1].replace("''", "'")
                if not sheet or '[' in sheet or ']' in sheet or not re.fullmatch(r'\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?',rng):raise ValueError('unsupported chart range')
                a,b,c,d=range_boundaries(rng)
                if a>c or b>d or c>16384 or d>1048576 or (a!=c and b!=d):raise ValueError('chart range is not supported one-dimensional cells')
                length=(c-a+1)*(d-b+1)
                if length>2_000_000:raise ValueError('chart cache cell budget exceeded')
                cache=direct(e,'numCache' if kind=='numRef' else 'strCache');declared=direct(cache,'ptCount') if cache is not None else None
                if declared is None or declared.get('val')!=str(length):raise ValueError('cache count does not match reference range')
                values={}
                for pt in cache:
                    if local_tag(pt)!='pt':continue
                    idx=pt.get('idx');v=direct(pt,'v')
                    if idx is None or not idx.isdecimal() or int(idx)>=length or int(idx) in values or v is None:raise ValueError('invalid or duplicate chart cache index')
                    values[int(idx)]=v.text or ''
                for j in range(length):
                    address=get_column_letter(a+j if b==d else a)+str(b+j if a==c else b)
                    cell=wb_cells.get((book,sheet,address));cached=values.get(j);point={'index':j,'address':address,'sheet':sheet,'cache':cached,'workbook':cell['literal_value'] if cell else None,'status':'REVIEW_REQUIRED'}
                    if cell and not cell['formula_present'] and cached is not None:
                        if kind=='strRef' and cell['cell_type'] in ('s','inlineStr','str'):
                            point['status']='MATCH' if cached==cell['literal_value'] else 'MISMATCH'
                        elif kind=='numRef' and cell['cell_type']=='n':
                            try:
                                x,y=Decimal(cached),Decimal(cell['literal_value'])
                                if x.is_finite() and y.is_finite():point['status']='MATCH' if x==y else 'MISMATCH'
                            except InvalidOperation:pass
                    elif cell and cell['formula_present'] and kind=='numRef':
                        audit=formula_checks.get((book,sheet,address))
                        if audit:
                            point['formula_audit_status']=audit['status'];point['formula_calculated']=audit['calculated'];point['formula_stored_cache']=audit['stored_cache']
                            if audit['calculated'] is not None and cached is not None:
                                try:
                                    point['formula_chart_matches_calculated']=number(cached)==number(audit['calculated'])
                                except Review:
                                    point['formula_chart_matches_calculated']=None
                                if audit['status']=='DIFFERENCE_REVIEW' or point['formula_chart_matches_calculated'] is False:point['status']='FORMULA_DIFFERENCE_REVIEW'
                                elif audit['status']=='MATCH_EXACT_SUBSET' and point['formula_chart_matches_calculated'] is True:point['status']='MATCH_EXACT_FORMULA_SUBSET_REVIEW'
                    meta['points'].append(point)
                statuses={x['status'] for x in meta['points']}
                meta['status']='MISMATCH' if 'MISMATCH' in statuses else 'FORMULA_DIFFERENCE_REVIEW' if 'FORMULA_DIFFERENCE_REVIEW' in statuses else 'MATCH_EXPLICIT_CELLS_ONLY' if statuses=={'MATCH'} else 'MATCH_EXACT_FORMULA_SUBSET_REVIEW' if statuses and statuses<= {'MATCH','MATCH_EXACT_FORMULA_SUBSET_REVIEW'} else 'REVIEW_REQUIRED'
            except ValueError as ex:meta['reason']=str(ex)
            result.append({'locator':'office-chart-cache:'+prefix+n+':ref:'+str(i),'kind':'office_chart_cache_check','details':meta,'text':'','review_required':True})
    return result

def office_objects(path):
    units=[];parts_count=0;total=0;package_records=[]
    def walk(zfile,prefix='',depth=0):
        nonlocal parts_count,total
        if depth>2:raise ValueError('source nested package depth exceeded')
        with safe_zip(zfile) as z:
            infos=[i for i in z.infolist() if not i.is_dir()];names={i.filename for i in infos};parts_count+=len(infos);total+=sum(i.file_size for i in infos)
            if parts_count>PARTS or total>LIMIT:raise ValueError('source nested package budget exceeded')
            rels=collections.defaultdict(list);relations=[]
            for n in sorted(names):
                if not n.endswith('.rels'):continue
                owner=source_of_rels(n);root=fromstring(z.read(n));ids=set()
                for r in root:
                    rid=r.get('Id');target=r.get('Target');typ=r.get('Type');mode=r.get('TargetMode','Internal')
                    if not rid or rid in ids or not target or not typ or mode.lower() not in ('external','internal'):raise ValueError('malformed or duplicate relationship: '+n)
                    ids.add(rid);row={'relationship_part':n,'owner':owner,'id':rid,'type':typ,'mode':mode,'target':target}
                    if mode.lower()=='external':row['resolution']='EXTERNAL_NOT_FOLLOWED'
                    else:
                        resolved=resolve_target(owner,target);row['resolved_part']=resolved;row['resolution']='IN_PACKAGE' if resolved in names else 'MISSING_PART';rels[resolved].append(row)
                    relations.append(row)
            package_records.append({'package':prefix or 'root','parts':len(infos),'relationships':len(relations),'unresolved_relationships':sum(r['resolution']!='IN_PACKAGE' for r in relations)})
            for n in sorted(names):
                kind=object_kind(n)
                if not kind or n.endswith('.rels'):continue
                raw=z.read(n);meta={'part':n,'package':prefix or 'root','bytes':len(raw),'sha256':digest(raw),'relationships':rels.get(n,[]),'opaque':True}
                # Read nested OOXML by its actual ZIP signature. Never load OLE, macros,
                # an external workbook or a program. Unrecognized embedded bytes stay opaque.
                nested=kind=='office_embedded' and zipfile.is_zipfile(io.BytesIO(raw))
                if nested:meta['nested_zip']=True
                units.append({'locator':'office-object:'+prefix+n,'kind':kind,'details':meta,'text':'','review_required':True})
                if nested:walk(io.BytesIO(raw),prefix+n+'!/',depth+1)
            # Root cells already have source text locators in the common inventory.
            # Extract them for arithmetic/cache auditing without duplicating those units.
            cells=workbook_units(z,names,relations,prefix)
            if depth:units.extend(cells)
            from apex73_formula_audit import formula_units
            units.extend(formula_units([u for u in cells if u['kind']=='office_workbook_cell']))
            units.extend(chart_cache_units(z,names,relations,prefix,units if depth else units+cells))
            for r in relations:
                if r['resolution']=='IN_PACKAGE':continue
                units.append({'locator':'office-relationship:'+prefix+r['relationship_part']+':'+r['id'],'kind':'office_relationship_review','details':r,'text':'','review_required':True})
    walk(path)
    return {'schema':'apex-office-object-ledger-v1','packages':package_records,'parts':parts_count,'uncompressed_bytes':total,'formula_arithmetic_status_counts':dict(collections.Counter(u['details']['status'] for u in units if u['kind']=='office_formula_arithmetic_review')),'chart_cache_status_counts':dict(collections.Counter(u['details']['status'] for u in units if u['kind']=='office_chart_cache_check')),'units':units,'counts':dict(collections.Counter(u['kind'] for u in units)),'limits':'Read-only package byte and relationship inventory. Explicit workbook cells and formulas are extracted; bounded exact arithmetic review is separate from Excel recalculation. Embedded binaries, workbook semantics, visual rendering, and active content are not executed or approved.'}

def inspect_file(path):
    path=Path(path);before=sha(path)
    if path.suffix.lower()=='.pdf':
        import fitz
        with fitz.open(path) as d:r=pdf_objects(d)
    elif path.suffix.lower() in ('.docx','.pptx','.xlsx','.xlsm'):r=office_objects(path)
    else:raise ValueError('unsupported object-ledger format')
    if sha(path)!=before:raise ValueError('source changed during object inventory')
    return {'source_sha256':before,**r,'release_eligible':False}

if __name__=='__main__':
    a=argparse.ArgumentParser(description=__doc__);a.add_argument('source');a.add_argument('--out',required=True);x=a.parse_args();out=Path(x.out)
    if out.exists():raise SystemExit('output must be new')
    r=inspect_file(x.source);save(out,r);print(r['counts'])
