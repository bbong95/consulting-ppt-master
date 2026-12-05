import unittest, tempfile, struct, zlib, json, shutil, sys, subprocess, copy
from pathlib import Path
from apex_platform import find_chromium, find_korean_font_file
from unittest.mock import patch
from apex57_hwp import CFB,extract,records,text_record,FREE,END,FAT
from apex56_integrity import inventory,save,load,sha
from apex57_assets import execute,check_receipt
from apex57_pipeline import bound_artifact,check_checkpoint,digest_tree,run_gate,advance
from apex57_repair import repair,run,measure
from PIL import Image

def fixture(text='한글 요구사항 58개',compressed=False,flags=0):
 s=text.encode('utf-16le');body=struct.pack('<I',(len(s)<<20)|67)+s
 if compressed:
  z=zlib.compressobj(wbits=-15);body=z.compress(body)+z.flush()
 assert len(body)<=64
 h=bytearray(512);h[:8]=bytes.fromhex('d0cf11e0a1b11ae1');struct.pack_into('<HHHHH',h,24,0x3e,3,0xfffe,9,6);struct.pack_into('<9I',h,40,0,1,0,0,4096,1,1,END,0);struct.pack_into('<109I',h,76,3,*([FREE]*108))
 def entry(name,t,l=FREE,r=FREE,c=FREE,start=END,size=0):
  e=bytearray(128);n=(name+'\0').encode('utf-16le');e[:len(n)]=n;struct.pack_into('<HBBIII',e,64,len(n),t,1,l,r,c);struct.pack_into('<IQ',e,116,start,size);return e
 directory=entry('Root Entry',5,c=1,start=2,size=320)+entry('FileHeader',2,r=2,start=0,size=256)+entry('BodyText',1,c=3)+entry('Section0',2,start=4,size=len(body))
 mini=struct.pack('<128I',1,2,3,END,END,*([FREE]*123));root=bytearray(512);root[:17]=b'HWP Document File';struct.pack_into('<II',root,32,0x05000300,flags|int(compressed));root[256:256+len(body)]=body
 fat=struct.pack('<128I',END,END,END,FAT,*([FREE]*124));return bytes(h+directory+mini+root+fat)

class Upgrade(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name)
 def tearDown(self):self.t.cleanup()
 def hwp(self,**kw):p=self.r/'test.hwp';p.write_bytes(fixture(**kw));return p
 def test_review_requires_every_actual_render_and_warning(self):
  from apex57_review import workorder,verify
  screen={'artifacts':{'pptx':'a','html':'b','pdf':'c'},'errors':[],'visual':{'critical':[],'pages':[{'slide':1,'sha256':'render','image':'slide.png'}],'warnings':[{'slide':1,'type':'contrast_proxy'}]}};r=workorder(screen);self.assertTrue(verify(screen,r)['errors']);r.update(reviewer='fixture',semantic_review='fixture',office_editability_review='fixture',visual_review='fixture',decision='ACCEPT');r['pages'][0].update(decision='ACCEPT',critique='fixture only');r['warnings'][0].update(decision='INTENTIONAL',rationale='fixture only');self.assertFalse(verify(screen,r)['errors']);r['warnings'][0]['fingerprint']='stale';self.assertTrue(verify(screen,r)['errors'])
 def test_hwp_text(self):self.assertEqual(extract(self.hwp())[0]['text'],'한글 요구사항 58개')
 def test_hwp_compressed(self):self.assertEqual(extract(self.hwp(compressed=True))[0]['text'],'한글 요구사항 58개')
 def test_hwp_protected(self):self.assertRaises(ValueError,extract,self.hwp(flags=2))
 def test_hwp_corrupt(self):p=self.hwp();p.write_bytes(p.read_bytes()[:-1]);self.assertRaises(ValueError,extract,p)
 def test_hwp_inventory(self):p=self.hwp();r=inventory(self.r,[p.name]);self.assertFalse(r['blockers']);self.assertTrue(r['units'][1]['review_required']);self.assertIn('record:1',r['units'][0]['locator'])
 def test_hwp_evidence_binding(self):
  from evidence_v52 import verify
  p=self.hwp();q='한글 요구사항 58개';b={'evidence':[{'id':'E1','file':p.name,'sha256':sha(p),'locator':{'kind':'hwp_record','section':0,'index':1},'quote':q}],'slides':[{'title':'T','decision':'D','conclusion':'C','claims':[{'text':q,'status':'source_fact','evidence_ids':['E1']}],'evidence_ids':['E1']}]};self.assertEqual(verify(b,self.r)['verdict'],'SOURCE_BINDING_PASS');b['evidence'][0]['locator']['index']=2;self.assertEqual(verify(b,self.r)['verdict'],'BLOCKED')
 def test_hwp_control(self):b=struct.pack('<10H',ord('A'),9,0,0,0,0,0,0,9,ord('B'));self.assertEqual(text_record(b),('A\tB',[9]))
 def test_hwp_truncated_record(self):self.assertRaises(ValueError,list,records(struct.pack('<I',(100<<20)|67)+b'x'))
 def test_hwp_cycle(self):p=self.hwp();b=bytearray(p.read_bytes());struct.pack_into('<I',b,4*512,0);p.write_bytes(b);self.assertRaises(ValueError,extract,p)
 def test_art_consent(self):self.assertRaises(ValueError,execute,self.r/'x',self.r/'adapter.py',self.r/'out',False)
 def test_art_hash_and_model(self):
  p=self.r/'art.png';Image.new('RGB',(512,512)).save(p);job={'job_id':'J1','requested_model':'test'};r={'schema':'apex-host-art-v1','job_id':'J1','requested_model':'test','confirmed_model':'UNKNOWN','tool':'fixture','generation_id':'FIXTURE','model_confirmation_basis':'test only','image':p.name,'image_sha256':sha(p)};self.assertEqual(check_receipt(self.r,job,r),p);r['confirmed_model']='wrong';self.assertRaises(ValueError,check_receipt,self.r,job,r)
 def test_art_retry_real_subprocess_fixture(self):
  job=self.r/'job.json';save(job,{'schema':'apex-host-job-v1','job_id':'J1','requested_model':'fixture','prompt':'synthetic test only'});ad=self.r/'adapter.py';marker=self.r/'marker';ad.write_text(f'''import argparse,json,hashlib,sys\nfrom pathlib import Path\nfrom PIL import Image\na=argparse.ArgumentParser();a.add_argument('--request');a.add_argument('--out');x=a.parse_args();m=Path({str(marker)!r})\nif not m.exists():m.touch();sys.exit(1)\no=Path(x.out);p=o/'test.png';Image.new('RGB',(512,512)).save(p);(o/'receipt.json').write_text(json.dumps({{'schema':'apex-host-art-v1','job_id':'J1','requested_model':'fixture','confirmed_model':'UNKNOWN','tool':'synthetic','generation_id':'synthetic','model_confirmation_basis':'fixture only','image':p.name,'image_sha256':hashlib.sha256(p.read_bytes()).hexdigest()}}))''');r=execute(job,ad,self.r/'out',True);self.assertEqual(r['status'],'ASSET_RECEIVED_REVIEW_REQUIRED');self.assertEqual(len(r['attempts']),2)
 def test_bound_artifact_mismatch(self):p=self.r/'a';p.write_text('A');self.assertRaises(ValueError,bound_artifact,self.r,{'path':'a','sha256':'bad'},p)
 def test_checkpoint_mutation(self):d=self.r/'d';d.mkdir();p=d/'a';p.write_text('A');state={'trees':{'d':digest_tree(d)}};check_checkpoint(self.r,state);p.write_text('B');self.assertRaises(ValueError,check_checkpoint,self.r,state)
 def test_gate_direct_real_subprocess(self):
  s=self.r/'fixture.py';s.write_text('import json,sys;open(sys.argv[1],"w").write(json.dumps({"verdict":"BLOCKED","structure":"PASS","errors":[]}))');o=self.r/'g.json'
  with patch('apex57_pipeline.HERE',self.r):r=run_gate('fixture.py',[o],o,{'PASS'});self.assertFalse(r['pass']);self.assertRaises(ValueError,run_gate,'fixture.py',[o],o,{'PASS'})
 def test_missing_baseline_fails(self):
  with patch('apex57_pipeline.HERE',self.r):self.assertRaises(ValueError,run_gate,'missing.py',[],self.r/'g.json',{'PASS'})
 def test_state_host_missing_no_advancement(self):
  p=self.r/'p';p.write_text('p');r={'trace_sha256':'trace','inventory':{'sources':[]},'errors':[]};ctx=(p,{},p,{},[],r,{'project':'hash'})
  def prep(p,report):v={'baseline':{'status':'WAITING_FOR_ACTUAL_IMAGE_GENERATION'},'baseline_call':{'returncode':2},'errors':[]};save(report,v);return v
  with patch('apex57_pipeline.context',return_value=ctx),patch('apex57_pipeline.prepare',side_effect=prep):res=advance(p,self.r/'run');self.assertIn('HOST_ASSETS',res['status']);self.assertEqual(load(self.r/'run/state.json')['stage'],'NEW')
 def test_state_changed_source_rejected(self):
  p=self.r/'p';p.write_text('p');d=self.r/'run';d.mkdir();save(d/'state.json',{'schema':'apex57-state-v1','inputs':{'project':'old'},'stage':'NEW'});ctx=(p,{},p,{},[],{}, {'project':'new'})
  with patch('apex57_pipeline.context',return_value=ctx):self.assertRaises(ValueError,advance,p,d)
 def scene(self,protected=False):
  txt='A lengthy but factual label for the source material';return {'schema':'apex-scene-v1','canvas':[1280,720],'font':'Noto Sans CJK KR','assets':{},'slides':[{'id':'s1','message':'Source message','source_ids':['SRC-TEST'],'elements':[{'id':'title','type':'text','layer':'information','box':[40,20,1200,60],'text':'Source message','size':30,'source_ids':['SRC-TEST']},{'id':'t','type':'text','layer':'information','box':[50,180,120,25],'text':txt,'size':24,'source_ids':['SRC-TEST'],'protected':protected,'repair':{'allow':True,'region':[50,180,1000,200],'min_size':18}}]}]}
 def font(self):return find_korean_font_file('Noto Sans CJK KR')
 def test_repair_protection(self):s=self.scene(True);c,ch,u=repair(s,self.font());self.assertEqual(s,c);self.assertFalse(ch);self.assertTrue(u)
 def test_repair_exact_text(self):s=self.scene();c,ch,u=repair(s,self.font());self.assertTrue(ch);self.assertFalse(u);self.assertEqual(s['slides'][0]['elements'][1]['text'],c['slides'][0]['elements'][1]['text'])
 def test_lucian_notes_real_browser(self):
  from apex56_scene import render
  from playwright.sync_api import sync_playwright
  sc=self.scene();sc['slides'][0]['notes']='첫 번째 문장입니다. 두 번째 문장입니다.';p=self.r/'s.json';save(p,sc);render(p,self.r/'r');html=(self.r/'r/scene_REVIEW_ONLY_ux.html').read_text()
  with sync_playwright() as pw:
   b=pw.chromium.launch(executable_path=find_chromium(),args=['--no-sandbox']);ctx=b.new_context(offline=True,reduced_motion='reduce',viewport={'width':375,'height':812});page=ctx.new_page();errors=[];page.on('pageerror',lambda e:errors.append(str(e)));page.set_content(html);page.locator('#a57-reading-open').click();self.assertTrue(page.locator('#a57-reading').evaluate('(x)=>x.open'));self.assertEqual(page.locator('.u368-s').count(),2);page.locator('.u368-off').click();self.assertTrue(page.locator('.u368').evaluate("x=>x.classList.contains('is-f')"));page.locator('.u368-p').focus();page.keyboard.press('ArrowDown');self.assertIn('두 번째',page.locator('.u368-s.on').text_content());page.locator('#a57-reading-close').click();self.assertFalse(page.locator('#a57-reading').evaluate('(x)=>x.open'));self.assertFalse(errors);ctx.close();b.close()
 def test_repair_real_render(self):
  s=self.scene();p=self.r/'scene.json';save(p,s);r=run(p,self.r/'output',self.font());self.assertEqual(r['status'],'REVIEW_ONLY_POST_REPAIR');self.assertTrue(r['changes']);import fitz
  with fitz.open(self.r/'output/render/actual.pdf') as d:self.assertIn('A lengthy but factual label',d[0].get_text())
if __name__=='__main__':unittest.main(verbosity=2)
