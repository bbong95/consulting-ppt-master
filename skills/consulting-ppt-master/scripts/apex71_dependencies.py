"""Local dependency/asset inventory and reproducibility comparison (no downloads).
Installed metadata and vendor bytes are inspected, not independently authenticated.
No package binaries, secrets, absolute host paths or credentials are exported.
"""
from pathlib import Path
from importlib import metadata as md
from packaging.requirements import Requirement
from packaging.utils import canonicalize_name
import argparse, ast, hashlib, platform, re, shutil, sys
from apex56_integrity import sha,save,load

VENDOR={
 'assets/apex/d3.v3.min.js':('d3','3.5.6','assets/apex/D3-LICENSE.txt'),
 'assets/apex/d3.v7.min.js':('d3','7.9.2','assets/apex/D3-v7-LICENSE.txt'),
 'assets/apex/three.min.js':('three','0.187.0','assets/apex/THREE-LICENSE.txt'),
 'scripts/apex56_lucian447.html':('lucian-uxui','447','references/lucian-LICENSE.txt'),
 'scripts/apex57_lucian368.html':('lucian-uxui','368','references/lucian-LICENSE.txt'),
 'scripts/apex59_lucian042.html':('lucian-uxui','042','references/lucian-LICENSE.txt'),
 'scripts/apex62_lucian_data.html':('lucian-uxui','095,170','references/lucian-LICENSE.txt'),
}

def digest(s):return hashlib.sha256(s.encode('utf-8')).hexdigest()
def imports(root):
    root=Path(root);scripts=root/'scripts';local={p.stem for p in scripts.glob('*.py')};result={}
    for p in sorted(scripts.glob('*.py')):
        if p.name.startswith('test_'):continue
        for n in ast.walk(ast.parse(p.read_text(encoding='utf-8'),filename=p.name)):
            names=[x.name for x in n.names] if isinstance(n,ast.Import) else [n.module] if isinstance(n,ast.ImportFrom) and n.module and n.level==0 else []
            for name in names:
                name=name.split('.')[0]
                if name not in local and name not in sys.stdlib_module_names:result.setdefault(name,set()).add(p.name)
    return {k:sorted(v) for k,v in sorted(result.items())}

def file_record(root,name):
    p=root/name
    if p.is_symlink() or not p.is_file() or not p.resolve().is_relative_to(root.resolve()):raise ValueError('missing or unsafe vendor component '+name)
    return {'path':name,'sha256':sha(p),'bytes':p.stat().st_size}

def _resolve_namespace_matches(root, imp, files, matches):
    subpaths=set()
    for fname in files:
        p=root/'scripts'/fname
        if not p.is_file():continue
        for n in ast.walk(ast.parse(p.read_text(encoding='utf-8'),filename=fname)):
            if isinstance(n,ast.Import):
                for a in n.names:
                    if a.name.startswith(imp+'.'):subpaths.add(a.name.replace('.','/')+'/')
            elif isinstance(n,ast.ImportFrom) and n.module and n.level==0:
                if n.module==imp:
                    for a in n.names:
                        if a.name!='*':subpaths.add(f'{imp}/{a.name}/')
                elif n.module.startswith(imp+'.'):
                    parts=n.module.split('.');subpaths.add('/'.join(parts[:2])+'/')
    if not subpaths:return matches
    narrowed=[]
    for m in matches:
        try:d=md.distribution(m)
        except md.PackageNotFoundError:continue
        dfiles=[str(f).replace('\\','/') for f in (d.files or [])]
        if any(any(df.startswith(sp) for df in dfiles) for sp in subpaths):narrowed.append(m)
    return sorted(set(narrowed)) if narrowed else matches

def capture(root):
    root=Path(root).resolve();used=imports(root);mapping=md.packages_distributions();errors=[];nodes={};edges=[];direct={};queue=[];queued=set();warnings=[]
    def add(n):
        k=canonicalize_name(n)
        if k not in queued:queued.add(k);queue.append(n)
    for imp,files in used.items():
        # These imports are used only inside native Windows Office COM sessions.
        # Their absence on other hosts is not a missing portable dependency.
        if sys.platform != 'win32' and imp in {'pythoncom','win32com'} and set(files) <= {'apex78_office_typo.py'}:
            warnings.append('native Windows COM dependency not applicable on this host: '+imp)
            continue
        matches=sorted(set(mapping.get(imp,[])))
        if len(matches)>1:matches=_resolve_namespace_matches(root,imp,files,matches)
        if len(matches)!=1:errors.append('unresolved or ambiguous import '+imp);continue
        direct[imp]={'distribution':canonicalize_name(matches[0]),'scripts':files};add(matches[0])
    while queue:
        name=queue.pop(0);k=canonicalize_name(name)
        try:d=md.distribution(name)
        except md.PackageNotFoundError:errors.append('missing distribution '+k);continue
        meta=d.metadata;lic=meta.get('License-Expression') or ', '.join(x for x in meta.get_all('Classifier',[]) if x.startswith('License ::')) or meta.get('License') or 'UNKNOWN'
        # Metadata may be long; preserve a digest rather than redistributing licenses in metadata.
        license_files=[]
        for f in sorted(d.files or [],key=str):
            if '.dist-info/' in str(f) and re.search(r'(?:license|copying|notice)',str(f).rsplit('/',1)[-1],re.I):
                p=Path(d.locate_file(f))
                if p.is_file():license_files.append({'file':str(f),'sha256':sha(p)})
        record=d.read_text('RECORD');nodes[k]={'name':meta.get('Name',name),'version':d.version,'license_summary':lic[:300],'license_metadata_sha256':digest(lic),'license_files':license_files,'record_metadata_sha256':digest(record) if record else None}
        if lic=='UNKNOWN' and not license_files:warnings.append('license metadata absent: '+k)
        for raw in d.requires or []:
            try:
                req=Requirement(raw)
                if req.marker and not req.marker.evaluate({'extra':''}):continue
                target=canonicalize_name(req.name);edges.append({'from':k,'to':target,'constraint':str(req.specifier),'extras':sorted(req.extras),'direct_url':bool(req.url)})
                if req.url or req.extras:warnings.append('manual source/extras validation: '+k+' -> '+target)
                add(req.name)
                try:
                    if req.specifier and not req.specifier.contains(md.version(req.name),prereleases=True):errors.append('installed version violates '+k+' -> '+str(req))
                except md.PackageNotFoundError:errors.append('missing required distribution '+target)
            except Exception as e:errors.append('cannot parse dependency '+k+': '+str(e))
    vendor=[]
    for name,(component,version,license) in VENDOR.items():
        try:
            rec=file_record(root,name);l=file_record(root,license)
            raw_bytes=(root/name).read_bytes()
            if component=='d3' and version=='3.5.6' and not re.search(rb'version:["\']3\.5\.6["\']', raw_bytes):raise ValueError('vendored D3 version mismatch')
            if component=='d3' and version=='7.9.2' and b'7.9.2' not in raw_bytes:raise ValueError('vendored D3 v7 version mismatch')
            if component=='three' and b'187' not in raw_bytes:raise ValueError('vendored Three.js version mismatch')
            vendor.append({'component':component,'version':version,'asset':rec,'license':l})
        except Exception as e:errors.append(str(e))
    return {'schema':'apex-local-dependency-ledger-v1','status':'LOCAL_DEPENDENCY_METADATA_PASS_ONLY' if not errors else 'BLOCKED','python':platform.python_version(),'platform':platform.system(),'direct_imports':direct,'distributions':dict(sorted(nodes.items())),'required_edges':sorted(edges,key=lambda e:(e['from'],e['to'],e['constraint'])),'vendored':vendor,'native_commands':{n:bool(shutil.which(n)) for n in ('libreoffice','chromium','node','npm','pwsh')},'optional_unbundled':{'three':'vendored (assets/apex/three.min.js 0.187.0)','d3_v7':'vendored (assets/apex/d3.v7.min.js 7.9.2; existing 3.5.6 preserved)','windows_office':'separate native host verification required','hancom':'separate native host verification required','pretendard':'operator installed; not redistributed'},'errors':sorted(set(errors)),'warnings':sorted(set(warnings)),'release_eligible':False,'limits':'Local metadata plus vendor byte hash inventory. No independent license clearance, signed supply-chain audit, wheel hashes, install recovery, external bundle acquisition or target-environment certification.'}

def compare(expected,current):
    errors=[]
    for k in ('schema','python','platform','direct_imports','distributions','required_edges','vendored','native_commands','optional_unbundled'):
        if expected.get(k)!=current.get(k):errors.append('dependency inventory changed: '+k)
    if expected.get('errors') or current.get('errors'):errors.append('dependency errors present')
    return {'status':'DEPENDENCY_LEDGER_MATCH_ONLY' if not errors else 'BLOCKED','errors':errors,'release_eligible':False}

def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--root',default=str(Path(__file__).resolve().parent.parent));p.add_argument('--out',required=True);p.add_argument('--expected');a=p.parse_args();r=capture(a.root)
    if a.expected:r={'inventory':r,'comparison':compare(load(a.expected),r)}
    save(a.out,r);print(r.get('status',r.get('comparison',{}).get('status')));return 2 if (r.get('errors') or r.get('comparison',{}).get('errors')) else 0
if __name__=='__main__':raise SystemExit(main())
