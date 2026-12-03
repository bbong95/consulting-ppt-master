#!/usr/bin/env python3
"""Read-only static OOXML inspection. No network, no PowerPoint launch.
Not a visual, semantic, security, or complete editability validator.
"""
import argparse, collections, json, re, sys, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
P='{'+NS['p']+'}'; A='{'+NS['a']+'}'
TYPES={'sp','pic','cxnSp','graphicFrame','grpSp'}

def inspect(path):
    result={'file':str(path),'scope':'static XML only','errors':[],'observations':[],'slides':[], 'not_verified':['rendered text overflow, overlap, Korean glyphs, actual inherited font size','source fidelity, relation semantics, correct business scope','PowerPoint interactive movement/edit tests, master preservation versus source']}
    with zipfile.ZipFile(path) as z:
        names=z.namelist()
        if len(names)!=len(set(names)): result['errors'].append('Duplicate ZIP members')
        root=ET.fromstring(z.read('ppt/presentation.xml'))
        dim=root.find('p:sldSz',NS)
        w,h=(int(dim.get('cx')),int(dim.get('cy'))) if dim is not None else (None,None)
        result['slide_size_emu']=[w,h]
        result['declared_slide_count']=len(root.findall('p:sldIdLst/p:sldId',NS))
        parts=sorted((n for n in names if re.fullmatch(r'ppt/slides/slide\d+\.xml',n)),key=lambda n:int(re.search(r'slide(\d+)\.xml',n).group(1)))
        result['slide_xml_count']=len(parts)
        if len(parts)!=result['declared_slide_count']: result['observations'].append('Declared slide count differs from slide XML part count; investigate orphan parts.')
        for part in parts:
            s=ET.fromstring(z.read(part)); tree=s.find('p:cSld/p:spTree',NS)
            info={'part':part,'counts':{},'presets':{},'explicit_font_sizes_pt':{},'fractional_font_sizes':[], 'invalid_font_sizes':[], 'boundary_candidates':[], 'unattached_connector_candidates':[], 'shape_text':[], 'picture_count':0}
            counts=collections.Counter(); presets=collections.Counter(); sizes=collections.Counter()
            if tree is None:
                result['errors'].append(f'{part}: missing spTree'); continue
            def walk(parent, top=False):
                for e in parent:
                    t=e.tag.removeprefix(P)
                    if t not in TYPES: continue
                    counts[t]+=1
                    nv=e.find('.//p:cNvPr',NS); oid=nv.get('id','?') if nv is not None else '?'; name=nv.get('name','') if nv is not None else ''
                    obj={'id':oid,'name':name}
                    if t=='grpSp':
                        walk(e,False); continue
                    texts=[x.text or '' for x in e.findall('.//a:t',NS)]
                    if texts: info['shape_text'].append({**obj,'kind':t,'text':' '.join(texts)})
                    geom=e.find('p:spPr/a:prstGeom',NS)
                    if geom is not None: presets[geom.get('prst','unknown')]+=1
                    for p in e.iter():
                        if p.tag not in (A+'rPr',A+'defRPr',A+'endParaRPr') or p.get('sz') is None: continue
                        v=p.get('sz')
                        try:
                            n=int(v)
                            if n<=0: raise ValueError()
                        except ValueError: info['invalid_font_sizes'].append({**obj,'raw':v}); continue
                        sizes[str(n/100)]+=1
                        if n%100: info['fractional_font_sizes'].append({**obj,'pt':n/100})
                    if t=='cxnSp':
                        a=e.find('.//a:stCxn',NS); b=e.find('.//a:endCxn',NS)
                        if a is None or b is None: info['unattached_connector_candidates'].append({**obj,'start_attached':a is not None,'end_attached':b is not None})
                    if top and w is not None and h is not None:
                        xf=e.find('p:spPr/a:xfrm',NS)
                        if xf is None: xf=e.find('p:xfrm',NS)
                        if xf is not None and not xf.get('rot'):
                            off=xf.find('a:off',NS); ext=xf.find('a:ext',NS)
                            if off is not None and ext is not None:
                                x,y=int(off.get('x')),int(off.get('y')); cx,cy=int(ext.get('cx')),int(ext.get('cy'))
                                if min(x,y)<-12700 or x+cx>w+12700 or y+cy>h+12700: info['boundary_candidates'].append({**obj,'geometry_emu':[x,y,cx,cy]})
            walk(tree,True)
            info['counts']=dict(counts); info['presets']=dict(presets); info['explicit_font_sizes_pt']=dict(sizes); info['picture_count']=counts['pic']
            result['slides'].append(info)
        result['summary']={'fractional_explicit_font_attributes':sum(len(s['fractional_font_sizes']) for s in result['slides']),'invalid_font_attributes':sum(len(s['invalid_font_sizes']) for s in result['slides']),'boundary_candidates':sum(len(s['boundary_candidates']) for s in result['slides']),'unattached_connector_candidates':sum(len(s['unattached_connector_candidates']) for s in result['slides'])}
    return result

def main():
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('pptx',type=Path); p.add_argument('--output',type=Path); args=p.parse_args()
    try: result=inspect(args.pptx)
    except (OSError,KeyError,ValueError,zipfile.BadZipFile,ET.ParseError,RuntimeError) as e: result={'file':str(args.pptx),'scope':'static XML only','errors':[str(e)]}
    text=json.dumps(result,ensure_ascii=False,indent=2)
    if args.output: args.output.write_text(text+'\n',encoding='utf-8')
    else: print(text)
    return 2 if result.get('errors') else 0
if __name__=='__main__': sys.exit(main())
