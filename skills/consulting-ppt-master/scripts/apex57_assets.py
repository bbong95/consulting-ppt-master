"""Explicit host adapter protocol. Executes only an operator-selected local executable.
No implicit network, no model attestation, no provider calls by this package alone.
"""
from pathlib import Path
import argparse, json, subprocess, sys, tempfile, shutil, os, re
from PIL import Image
from apex56_integrity import load,save,sha,local

def require(ok,msg):
 if not ok:raise ValueError(msg)
def check_receipt(root,job,receipt):
 root=Path(root).resolve();require(receipt.get('schema')=='apex-host-art-v1','invalid adapter receipt schema');require(receipt.get('job_id')==job['job_id'] and receipt.get('requested_model')==job['requested_model'],'receipt not bound to request');p=local(root,receipt['image']);require(sha(p)==receipt.get('image_sha256'),'image hash mismatch')
 with Image.open(p) as im:
  require(im.format in ('PNG','JPEG') and min(im.size)>=512 and max(im.size)<=8192,'image size/format invalid');im.verify()
 for k in ('tool','generation_id','confirmed_model','model_confirmation_basis'):
  require(isinstance(receipt.get(k),str) and receipt[k].strip(),'missing provider field '+k)
 require(receipt['confirmed_model'] in ('UNKNOWN',job['requested_model']),'provider model mismatch');return p

def execute(jobfile,adapter,out,allow_external=False,retries=2,timeout=180):
 require(allow_external,'explicit consent required before sending image prompt to external adapter');require(type(retries)==int and 1<=retries<=3,'invalid retry limit');job=load(jobfile);require(job.get('schema')=='apex-host-job-v1' and re.fullmatch(r'[A-Za-z0-9_-]{1,80}',job.get('job_id','')) and job.get('requested_model') and job.get('prompt'),'invalid job');adapter=Path(adapter).resolve();require(adapter.is_file() and adapter.suffix=='.py','adapter must be operator-selected Python file');require(adapter.name!='apex58_openai_adapter.py' or retries==1,'paid provider adapter requires retries=1; uncertain charge outcomes must not be retried automatically');out=Path(out).resolve();require(not out.exists(),'output directory must be new');out.mkdir(parents=True);attempts=[]
 for i in range(1,retries+1):
  with tempfile.TemporaryDirectory(prefix='apex57-art-') as t:
   t=Path(t);inp=t/'request.json';save(inp,job);receipt=t/'receipt.json';record={'attempt':i}
   try:
    proc=subprocess.run([sys.executable,str(adapter),'--request',str(inp),'--out',str(t)],cwd=t,capture_output=True,text=True,timeout=timeout);require(proc.returncode==0 and receipt.is_file(),'adapter execution failed');r=load(receipt);p=check_receipt(t,job,r);dest=out/('image'+p.suffix.lower());shutil.copyfile(p,dest);r['image']=dest.name;save(out/'receipt.json',r);record.update(status='ASSET_RECEIVED_REVIEW_REQUIRED',image_sha256=sha(dest),receipt_sha256=sha(out/'receipt.json'));attempts.append(record);result={'status':'ASSET_RECEIVED_REVIEW_REQUIRED','attempts':attempts,'limits':'Adapter metadata is not authenticated model provenance. No visual PASS. Actual human/vision review and original premium record required.'};save(out/'result.json',result);return result
   except Exception as e:record.update(status='FAILED',reason=str(e));attempts.append(record)
 result={'status':'BLOCKED','attempts':attempts};save(out/'result.json',result);return result

def main():
 a=argparse.ArgumentParser();a.add_argument('job');a.add_argument('--adapter',required=True);a.add_argument('--out',required=True);a.add_argument('--allow-external',action='store_true');a.add_argument('--retries',type=int,choices=(1,2,3),default=1);x=a.parse_args()
 try:r=execute(x.job,x.adapter,x.out,x.allow_external,retries=x.retries)
 except Exception as e:r={'status':'BLOCKED','errors':[str(e)]}
 print(json.dumps(r,ensure_ascii=False));return 2 if r['status']=='BLOCKED' else 0
if __name__=='__main__':sys.exit(main())
