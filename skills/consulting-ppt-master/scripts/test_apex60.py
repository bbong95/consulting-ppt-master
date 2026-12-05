"""V6 candidate negative-path regressions. Fixtures are not real provider or Office attestations."""
import base64, copy, hashlib, io, json, os, tempfile, unittest, zipfile
from pathlib import Path
from unittest.mock import patch
from PIL import Image
from pptx import Presentation
from apex56_integrity import load,save,sha,safe_zip,inventory
from apex56_scene import render,validate_scene
from apex58_patterns import compile_deck
from apex59_scene_contract import audit
from apex60_state import save_state,verify_state,key,code_manifest
from apex60_package import snapshot,compare
from test_apex58 import pattern_fixture,fixture
from apex_platform import find_chromium, symlink_or_simulated

class Candidate(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name);self.k=bytes(range(32))
 def tearDown(self):self.t.cleanup()
 def state(self):return {'schema':'apex57-state-v1','stage':'NEW','inputs':{},'history':[],'files':{},'trees':{},'toolchain':{'engine':'hash'}}
 def spec(self,patterns=('P31',)):
  p=self.r/'scene.json';save(p,compile_deck({'schema':'apex-pattern-brief-v1','slides':[pattern_fixture(k) for k in patterns]},self.r));return p
 def outputs(self,patterns=('P31',)):
  p=self.spec(patterns);o=self.r/'out';self.assertEqual(render(p,o)['status'],'REVIEW_ONLY');return p,o/'scene_REVIEW_ONLY.pptx',o/'scene_REVIEW_ONLY_ux.html'
 def test_authenticated_new_state(self):
  p=self.r/'state.json';s=self.state();save_state(p,s,self.k);self.assertTrue(verify_state(p,load(p),self.k,s['toolchain']));self.assertNotIn(self.k.hex(),p.read_text())
 def test_checkpoint_edit_rejected(self):
  p=self.r/'state.json';s=self.state();save_state(p,s,self.k);s['stage']='SCREENED';s['history']=[];self.assertRaises(ValueError,verify_state,p,s,self.k,s['toolchain'])
 def test_checkpoint_key_missing(self):
  p=self.r/'state.json';s=self.state();save_state(p,s,None);self.assertRaises(ValueError,verify_state,p,s,None,s['toolchain'])
 def test_checkpoint_moved_path(self):
  p=self.r/'state.json';s=self.state();save_state(p,s,self.k);self.assertRaises(ValueError,verify_state,self.r/'other'/'state.json',s,self.k,s['toolchain'])
 def test_signed_incomplete_stage_still_rejected(self):
  p=self.r/'state.json';s=self.state();s['stage']='PREPARED';s['history']=[{'stage':'PREPARED'}];save_state(p,s,self.k);self.assertRaises(ValueError,verify_state,p,s,self.k,s['toolchain'])
 def test_signed_history_invalid(self):
  p=self.r/'state.json';s=self.state();s['stage']='NEW';s['history']=[{'stage':'SELECTED'}];save_state(p,s,self.k);self.assertRaises(ValueError,verify_state,p,s,self.k,s['toolchain'])
 def test_toolchain_change_rejected(self):
  p=self.r/'state.json';s=self.state();save_state(p,s,self.k);self.assertRaises(ValueError,verify_state,p,s,self.k,{'engine':'modified'})
 def test_key_format(self):
  with patch.dict(os.environ,{'APEX_CHECKPOINT_KEY':'not-key'}):self.assertRaises(ValueError,key)
 def test_checkpoint_symlink(self):
  from apex57_pipeline import digest_tree
  a=self.r/'target';a.write_text('a')
  with symlink_or_simulated(self.r/'link',a):
   self.assertRaises(ValueError,digest_tree,self.r)
 def test_html_runtime_tamper(self):
  p,ppt,h=self.outputs();h.write_text(h.read_text().replace('function go(k)','function go(k)/*tampered*/',1));self.assertTrue(any('HTML full runtime mismatch' in e for e in audit(p,ppt,h)['errors']))
 def test_html_appended_script_rejected(self):
  p,ppt,h=self.outputs();h.write_text(h.read_text().replace('</body>','<script>console.log("injected")</script></body>'));self.assertTrue(any('HTML full runtime mismatch' in e for e in audit(p,ppt,h)['errors']))
 def test_native_font_mutation(self):
  p,ppt,h=self.outputs();r=Presentation(ppt);s=next(s for s in r.slides[0].shapes if s.has_text_frame and s.text);s.text_frame.paragraphs[0].runs[0].font.name='Unexpected font';r.save(ppt);self.assertTrue(any('changed package part: ppt/slides/' in e for e in audit(p,ppt,h)['errors']))
 def test_notes_mutation(self):
  p,ppt,h=self.outputs();r=Presentation(ppt);r.slides[0].notes_slide.notes_text_frame.text='Unexpected claim';r.save(ppt);self.assertTrue(any('changed package part: ppt/notesSlides/' in e for e in audit(p,ppt,h)['errors']))
 def test_external_relationship_rejected(self):
  p,ppt,h=self.outputs();r=Presentation(ppt);s=next(s for s in r.slides[0].shapes if s.has_text_frame and s.text);s.text_frame.paragraphs[0].runs[0].hyperlink.address='https://example.invalid';r.save(ppt);self.assertTrue(any('external relationship forbidden' in e for e in audit(p,ppt,h)['errors']))
 def test_preflight_rejects_before_legacy_parser(self):
  p,ppt,h=self.outputs()
  with zipfile.ZipFile(ppt,'a') as z:z.writestr('ppt/vbaProject.bin','synthetic active payload')
  with patch('apex59_scene_contract.legacy_audit',side_effect=AssertionError('must not parse')),patch('apex59_scene_contract.Presentation',side_effect=AssertionError('must not parse')) as native:
   r=audit(p,ppt,h);self.assertEqual(r['status'],'BLOCKED');self.assertIn('active content forbidden',r['errors'][0]);native.assert_not_called()
  from apex56_scene_audit import audit as baseline
  with patch('apex56_scene_audit.Presentation',side_effect=AssertionError('must not parse')) as native:
   r=baseline(p,ppt,h);self.assertEqual(r['status'],'BLOCKED');self.assertIn('active content forbidden',r['errors'][0]);native.assert_not_called()
 def test_chart_workbook_mutation_blocked(self):
  p,ppt,h=self.outputs(('P31',));mem=io.BytesIO()
  with zipfile.ZipFile(ppt) as src,zipfile.ZipFile(mem,'w') as dst:
   found=False
   for info in src.infolist():
    b=src.read(info)
    if info.filename.endswith('.xlsx'):
     from openpyxl import load_workbook
     w=load_workbook(io.BytesIO(b));w.active.cell(2,2).value=987654321;out=io.BytesIO();w.save(out);w.close();b=out.getvalue();found=True
    dst.writestr(info,b)
  self.assertTrue(found);ppt.write_bytes(mem.getvalue());r=audit(p,ppt,h);self.assertEqual(r['status'],'BLOCKED');self.assertTrue(any('workbook values mismatch' in e or ('changed package part' in e and '.xlsx!/' in e) for e in r['errors']),r['errors'])
 def test_chart_workbook_relationship_exact(self):
  p,ppt,h=self.outputs(('P37',));self.assertFalse(audit(p,ppt,h)['errors'])
 def test_alignment_injection_blocked(self):
  p=self.spec();s=load(p);next(x for x in s['slides'][0]['elements'] if x['type']=='text')['align']='left\" onload=\"evil()';self.assertRaises(ValueError,validate_scene,s,self.r)
 def test_string_source_ids_blocked(self):
  p=self.spec();s=load(p);s['slides'][0]['source_ids']='SRC-SYNTHETIC';self.assertRaises(ValueError,validate_scene,s,self.r)
 def test_duplicate_source_ids_blocked(self):
  p=self.spec();s=load(p);s['slides'][0]['source_ids']*=2;self.assertRaises(ValueError,validate_scene,s,self.r)
 def test_zip_windows_absolute_path_rejected(self):
  p=self.r/'bad.zip'
  with zipfile.ZipFile(p,'w') as z:z.writestr('C:/temp/x','bad')
  self.assertRaises(ValueError,safe_zip,p)
 def test_zip_symbolic_link_rejected(self):
  p=self.r/'bad.zip';zi=zipfile.ZipInfo('link');zi.create_system=3;zi.external_attr=0o120777<<16
  with zipfile.ZipFile(p,'w') as z:z.writestr(zi,'../../secret')
  self.assertRaises(ValueError,safe_zip,p)
 def test_hwpx_symbolic_link_rejected(self):
  from apex58_hancom import extract
  p=fixture(self.r/'bad.hwpx');zi=zipfile.ZipInfo('BinData/link');zi.create_system=3;zi.external_attr=0o120777<<16
  with zipfile.ZipFile(p,'a') as z:z.writestr(zi,'../../secret')
  self.assertRaises(ValueError,extract,p)
 def test_provider_wrong_model_leaves_no_image(self):
  from apex58_provider import generation
  b=io.BytesIO();Image.new('RGB',(512,512),'white').save(b,format='PNG');j={'schema':'apex-host-job-v1','job_id':'fixture','requested_model':'gpt-image-2.5-sunburst','prompt':'synthetic fixture'}
  def send(*args,**kw):return {'model':'gpt-image-other','data':[{'b64_json':base64.b64encode(b.getvalue()).decode()}]},'fixture','fixture'
  self.assertRaises(ValueError,generation,j,self.r,True,send);self.assertFalse(list(self.r.iterdir()))
 def test_vision_wrong_model_rejected(self):
  from apex58_provider import critique
  p=self.r/'im.png';Image.new('RGB',(512,512)).save(p);d={'decision':'UNCERTAIN','summary':'fixture','defects':[]}
  def send(*a,**kw):return {'status':'completed','model':'other','output':[{'type':'message','content':[{'type':'output_text','text':json.dumps(d)}]}]},'fixture','fixture'
  self.assertRaises(ValueError,critique,p,'test','requested',self.r/'r.json',True,send);self.assertFalse((self.r/'r.json').exists())
 def test_csp_actual_browser(self):
  from playwright.sync_api import sync_playwright
  p,ppt,h=self.outputs();raw=h.read_text();self.assertIn("connect-src 'none'",raw)
  with sync_playwright() as pw:
   b=pw.chromium.launch(executable_path=find_chromium(),args=['--no-sandbox']);page=b.new_page();requests=[];page.on('request',lambda r:requests.append(r.url));page.set_content(raw);res=page.evaluate("async()=>{try{await fetch('https://example.invalid/test');return 'allowed'}catch(e){return 'blocked'}}");self.assertEqual(res,'blocked');self.assertFalse(any(x.startswith('https:') for x in requests));b.close()
 def test_semantic_matrix_variants_preserve_cells(self):
  for pid in ('P08','P15','P16','P42','P47','P50','P51'):
   with self.subTest(pattern=pid):
    p=pattern_fixture(pid);sc=compile_deck({'schema':'apex-pattern-brief-v1','slides':[p]},self.r);words=[e['text'] for e in sc['slides'][0]['elements'] if e.get('text')];expected=p['headers']+[v for row in p['rows'] for v in row['cells'] if v]
    from collections import Counter
    self.assertFalse(Counter(expected)-Counter(words))
 def test_matrix_variants_have_distinct_geometry(self):
  p=[pattern_fixture(k) for k in ('P08','P15','P16','P42','P47','P50','P51')];sc=compile_deck({'schema':'apex-pattern-brief-v1','slides':p},self.r);signatures={tuple((x['type'],tuple(x.get('box',[])),x.get('fill')) for x in s['elements']) for s in sc['slides']};self.assertEqual(len(signatures),7)
 def test_actual_resume_authenticated_stage(self):
  from apex57_pipeline import advance
  from unittest.mock import patch
  p=self.r/'project';p.write_text('fixture');run=self.r/'run';fp={'project':'fixture'};ctx=(p,{},p,{},[],{},fp)
  def prep(proj,report):
   base={'status':'INTERNAL_BUILD_ALLOWED'};save(report.with_suffix('.v55.json'),base);r={'baseline':base,'baseline_call':{'returncode':0},'errors':[]};save(report,r);return r
  def build(proj,folder,report):
   folder.mkdir();(folder/'artifact').write_text('fixture');base={'status':'INTERNAL_CANDIDATES_READY'};save(report.with_suffix('.v55.json'),base);save(report,base);return base
  with patch.dict(os.environ,{'APEX_CHECKPOINT_KEY':self.k.hex()}),patch('apex57_pipeline.context',return_value=ctx),patch('apex57_pipeline.prepare',side_effect=prep),patch('apex57_pipeline.build',side_effect=build):
   self.assertEqual(advance(p,run)['status'],'AWAITING_ACTUAL_CANDIDATE_REVIEW');self.assertEqual(advance(p,run)['status'],'AWAITING_ACTUAL_CANDIDATE_REVIEW');self.assertEqual(load(run/'state.json')['stage'],'CANDIDATES');st=load(run/'state.json');st['files'].pop('build.json');save(run/'state.json',st);self.assertRaises(ValueError,advance,p,run)
if __name__=='__main__':unittest.main(verbosity=2)
