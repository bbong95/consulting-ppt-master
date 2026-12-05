"""Non-destructive environment capability report. Presence is never verification or approval."""
import argparse,os,sys,shutil,platform,importlib.util,re,json,hashlib
from pathlib import Path
from apex56_integrity import save,sha
REQUIRED=['premium_v55.py','refine_v54.py','select_v54.py','release_gate_v41.py','image_gate_v42.py','layer_gate_v43.py','composition_gate_v50.py','semantic_gate_v51.py','apex57_pipeline.py','apex59_scene_contract.py','apex58_hancom.py','apex58_provider.py','apex58_office_animation.ps1']

def inspect(root,d3_bundle=None,d3_sha256=None):
 root=Path(root).resolve();scripts={n:sha(root/n) if (root/n).is_file() else None for n in REQUIRED};deps={n:importlib.util.find_spec(n) is not None for n in ['pptx','fitz','PIL','defusedxml','fontTools','playwright','openpyxl','numpy','lxml']};d3={'status':'UNAVAILABLE','note':'Official D3 v7 release bundle must be provided locally. Presence/hash is not integration or browser verification.'}
 if d3_bundle:
  p=Path(d3_bundle);h=sha(p);header=p.read_bytes()[:1024].decode('utf-8',errors='replace');valid=bool(re.search(r'\bv7\.9\.0\b|\b7\.9\.0\b',header)) and bool(d3_sha256) and h==d3_sha256
  d3={'status':'PINNED_LOCAL_FILE_ONLY' if valid else 'BLOCKED','sha256':h,'version_header':bool(re.search(r'\b7\.9\.0\b',header)),'hash_matches_operator_pin':h==d3_sha256,'note':'Hash pin supplied by operator; does not authenticate source or migrate the old runtime.'}
 return {'status':'ENVIRONMENT_SCREEN_ONLY','python':platform.python_version(),'os':platform.system(),'scripts':scripts,'missing_scripts':[n for n,v in scripts.items() if not v],'dependencies':deps,'local_commands':{'libreoffice':bool(shutil.which('libreoffice') or shutil.which('soffice')),'chromium':bool(shutil.which('chromium') or shutil.which('chromium-browser')),'powershell':bool(shutil.which('powershell') or shutil.which('pwsh'))},'api_key_present':bool(os.environ.get('OPENAI_API_KEY')),'d3':d3,'requires_real_test':['provider live receipt with consent','independent visual review','G1-G10 real premium end-to-end','Windows PowerPoint real animation and fonts','physical isolated network and direct file execution'],'release_eligible':False}
if __name__=='__main__':
 a=argparse.ArgumentParser();a.add_argument('--output',required=True);a.add_argument('--d3-bundle');a.add_argument('--d3-sha256');x=a.parse_args();r=inspect(Path(__file__).parent,x.d3_bundle,x.d3_sha256);save(x.output,r);print(r['status'])
