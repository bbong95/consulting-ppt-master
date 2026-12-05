"""Reference-package byte equivalence and offline document safety. Not an Office renderer.
The only normalized bytes are creation/modification timestamps in OOXML core metadata
and ZIP container serialization. Actual document objects, media, relationships, chart
XML, workbook cells, notes and executable HTML are all compared without exemptions.
"""
import hashlib, io, zipfile, re
from pathlib import Path
from defusedxml.ElementTree import fromstring
from xml.etree.ElementTree import tostring
from apex56_integrity import safe_zip, sha

MAX_PARTS=20000
MAX_TOTAL=512*1024*1024
MAX_PART=100*1024*1024
META='http://purl.org/dc/terms/'

def digest(b):return hashlib.sha256(b).hexdigest()

def snapshot(path):
    """Bounded read, without extraction or execution. Nested Excel packages included."""
    budget=[0,0]
    def walk(file,depth=0):
        if depth>2:raise ValueError('nested package depth exceeds limit')
        result={}
        with safe_zip(file) as z:
            for info in z.infolist():
                if info.is_dir():continue
                n=info.filename;budget[0]+=1;budget[1]+=info.file_size
                if budget[0]>MAX_PARTS or budget[1]>MAX_TOTAL or info.file_size>MAX_PART:raise ValueError('nested package resource limit')
                if n.casefold().endswith(('vbaproject.bin','.vbs','.js','.exe','.dll','.ps1')):raise ValueError('active content forbidden: '+n)
                b=z.read(info)
                if n.endswith('.rels'):
                    root=fromstring(b)
                    for rel in root:
                        if rel.get('TargetMode','').lower()=='external':raise ValueError('external relationship forbidden: '+n)
                if n.endswith(('.xlsx','.xlsm','.pptx','.docx')):
                    result[n]=walk(io.BytesIO(b),depth+1)
                elif n=='docProps/core.xml':
                    root=fromstring(b)
                    for child in root:
                        if child.tag in ('{'+META+'}created','{'+META+'}modified'):child.text='TIME_NORMALIZED'
                    result[n]=digest(tostring(root,encoding='utf-8'))
                else:result[n]=digest(b)
        return result
    return walk(path)

def differences(a,b,prefix=''):
    errors=[]
    for k in sorted(set(a)|set(b)):
        p=prefix+k
        if k not in a:errors.append('unexpected package part: '+p)
        elif k not in b:errors.append('missing package part: '+p)
        elif isinstance(a[k],dict) and isinstance(b[k],dict):errors+=differences(a[k],b[k],p+'!/')
        elif a[k]!=b[k]:errors.append('changed package part: '+p)
    return errors

def compare(expected,actual):return differences(snapshot(expected),snapshot(actual))
