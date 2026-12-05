"""Actual provenance regression; synthetic fixtures never certify live model acceptance."""
import copy, tempfile, unittest, zipfile, os
from pathlib import Path
from unittest.mock import patch
from pptx import Presentation
from pptx.util import Inches
from apex56_integrity import sha,save,inventory
from apex65_provenance import source_copy_binding,verify_pptx_pdf,safe_render_input,verify_premium_selection
from apex57_pipeline import render_pdf

class SourceBindingTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name);f=self.root/'source.txt';f.write_text('원문 사업비 100억 원\n검토 결과 미확정 상태',encoding='utf8');self.inv=inventory(self.root,[f.name]);a,b=self.inv['units'];self.a=a;self.b=b
  self.brief={'evidence':[{'id':'A','file':f.name,'sha256':sha(f),'locator':{'kind':'line','index':1},'quote':a['text']},{'id':'B','file':f.name,'sha256':sha(f),'locator':{'kind':'line','index':2},'quote':b['text']}], 'slides':[{'title':a['text'],'decision':b['text'],'conclusion':b['text'],'layout':'comparison','evidence_ids':['A','B'],'claims':[{'text':u['text'],'status':'source_fact','evidence_ids':[eid]} for u,eid in ((a,'A'),(b,'B'))]}]}
  self.trace=[{'source_id':u['id'],'status':'direct','slides':[1]} for u in (a,b)]
  def rec(field,u,eid):return {'slide':1,'field':field,'before':u['text'],'after':u['text'],'protected':[],'derived_numbers':False,'semantic_review':'synthetic test only','review_status':'ACCEPT','source_refs':[{'source_id':u['id'],'evidence_id':eid,'quote':u['text']}]}
  self.copy=[rec('title',a,'A'),rec('decision',b,'B'),rec('conclusion',b,'B')]
 def tearDown(self):self.tmp.cleanup()
 def check(self):return source_copy_binding(self.brief,self.inv,self.trace,self.copy,self.root,self.root)
 def test_valid(self):self.assertEqual(self.check()['status'],'SOURCE_COPY_BINDING_PASS_ONLY',self.check())
 def test_fabricated_before(self):self.copy[0]['before']='원문 사업비 200억 원';self.assertTrue(self.check()['errors'])
 def test_fabricated_after(self):self.copy[0]['after']='원문 사업비 200억 원';self.brief['slides'][0]['title']=self.copy[0]['after'];self.assertTrue(self.check()['errors'])
 def test_fabricated_quote(self):self.copy[0]['source_refs'][0]['quote']='없는 문구';self.assertTrue(self.check()['errors'])
 def test_missing_field(self):self.copy.pop();self.assertTrue(self.check()['errors'])
 def test_missing_ref(self):self.copy[0].pop('source_refs');self.assertTrue(self.check()['errors'])
 def test_duplicate_ref(self):self.copy[0]['source_refs']*=2;self.assertTrue(self.check()['errors'])
 def test_wrong_evidence(self):self.copy[0]['source_refs'][0]['evidence_id']='B';self.assertTrue(self.check()['errors'])
 def test_wrong_source(self):self.copy[0]['source_refs'][0]['source_id']=self.b['id'];self.assertTrue(self.check()['errors'])
 def test_wrong_trace(self):self.trace[0]['slides']=[2];self.assertTrue(self.check()['errors'])
 def test_excluded_mapped(self):self.trace[0].update(status='excluded',slides=[]);self.assertTrue(self.check()['errors'])
 def test_direct_trace_requires_visible_literal(self):self.brief['slides'][0]['conclusion']='검토 결과 미확정';self.copy[-1]['after']='검토 결과 미확정';self.assertTrue(self.check()['errors'])
 def test_derived_numeric_claim(self):self.copy[0]['derived_numbers']=True;self.assertTrue(self.check()['errors'])
 def test_note_field_required(self):self.brief['slides'][0]['notes']='검토 기록';self.assertTrue(self.check()['errors'])
 def test_extra_field(self):r=copy.deepcopy(self.copy[0]);r['field']='extra';self.copy.append(r);self.assertTrue(self.check()['errors'])
 def test_repeated_quote_wrong_location(self):
  f=self.root/'source.txt';f.write_text(self.a['text']+'\n'+self.a['text'],encoding='utf8');self.inv=inventory(self.root,[f.name]);a,b=self.inv['units'];ev=self.brief['evidence'][0];ev['sha256']=sha(f);ev['locator']={'kind':'line','index':1};self.brief['evidence']=[ev];self.brief['slides'][0].update(decision=a['text'],conclusion=a['text'],evidence_ids=['A'],claims=[{'text':a['text'],'status':'source_fact','evidence_ids':['A']}]);self.trace=[{'source_id':a['id'],'status':'excluded','slides':[]},{'source_id':b['id'],'status':'direct','slides':[1]}]
  for rec in self.copy:rec.update(before=a['text'],after=a['text'],source_refs=[{'source_id':b['id'],'evidence_id':'A','quote':a['text']}])
  self.assertIn('locator',self.check()['errors'][0])
 def test_inventory_unit(self):
  for e,u in zip(self.brief['evidence'],self.inv['units']):e['locator']={'kind':'inventory_unit','locator':u['locator']}
  self.assertEqual(self.check()['status'],'SOURCE_COPY_BINDING_PASS_ONLY',self.check())
 def test_graph_detail_is_note_only(self):
  from apex65_provenance import field_roles
  a,b=field_roles({'layout':'network','title':'구성','decision':'결정','items':[{'title':'노드','detail':'추가 설명'}],'states':[{'name':'상태','description':'조건'}]})
  self.assertEqual(a,{'title':'구성','items.1.title':'노드'});self.assertIn('items.1.detail',b);self.assertIn('states.1.description',b)
 def test_source_changed(self):(self.root/'source.txt').write_text('changed');self.assertTrue(self.check()['errors'])

class PdfReplayTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  cls.tmp=tempfile.TemporaryDirectory();cls.root=Path(cls.tmp.name);cls.ppt=cls.root/'test.pptx';p=Presentation();p.slide_width=Inches(13.3333);p.slide_height=Inches(7.5);s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_textbox(Inches(1),Inches(1),Inches(8),Inches(1)).text='Source 100';p.save(cls.ppt);cls.pdf=cls.root/'actual.pdf';render_pdf(cls.ppt,cls.pdf)
 @classmethod
 def tearDownClass(cls):cls.tmp.cleanup()
 def test_exact_replay(self):self.assertEqual(verify_pptx_pdf(self.ppt,self.pdf)['status'],'PPTX_PDF_REPLAY_PASS_ONLY')
 def test_unrelated_pdf(self):
  f=self.root/'unrelated.pdf';import fitz
  with fitz.open(self.pdf) as d:d[0].insert_text((100,300),'Unrelated addition');d.save(f)
  self.assertRaisesRegex(ValueError,'not identical',verify_pptx_pdf,self.ppt,f)
 def test_altered_ppt(self):
  f=self.root/'altered.pptx';p=Presentation(self.ppt);p.slides[0].shapes[0].text='Source 999';p.save(f);self.assertRaisesRegex(ValueError,'not identical',verify_pptx_pdf,f,self.pdf)
 def test_external_relationship(self):
  f=self.root/'external.pptx';p=Presentation(self.ppt);p.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].hyperlink.address='https://example.com';p.save(f);self.assertRaisesRegex(ValueError,'external',safe_render_input,f)
 def test_embedded_opaque_object(self):
  f=self.root/'opaque.pptx'
  with zipfile.ZipFile(self.ppt) as z,zipfile.ZipFile(f,'w') as out:
   for info in z.infolist():out.writestr(info,z.read(info))
   out.writestr('ppt/embeddings/object.bin',b'opaque')
  self.assertRaisesRegex(ValueError,'opaque',safe_render_input,f)

class PremiumReplayTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  from test_premium_v55 import PremiumTests
  from premium_v55 import build,choose
  from apex56_uxui import augment
  from apex56_integrity import load
  cls.t=PremiumTests();cls.t.setUp();cls.t.bind();cls.root=cls.t.root;cls.bp=cls.root/'brief.json';save(cls.bp,cls.t.b)
  # Font files supplied by local operator; no bundled fonts and no synthetic provider claims.
  from apex_platform import find_pretendard_dir
  cls.fontdir=find_pretendard_dir()
  if not cls.fontdir:raise RuntimeError('APEX_PRETENDARD_DIR required for actual premium regression')
  cls._old_pretendard=os.environ.get('APEX_PRETENDARD_DIR');os.environ['APEX_PRETENDARD_DIR']=cls.fontdir
  cls.candidates=cls.root/'candidates';r=build(cls.bp,cls.candidates);assert r['status']=='INTERNAL_CANDIDATES_READY',r
  report=load(cls.candidates/'refinement-report.json');entries=[e for e in report['candidates'] if e.get('render_file')];assert len(entries)==3
  cls.sel=cls.root/'selection.json';save(cls.sel,{'selections':[{'slide':1,'variant':entries[0]['variant'],'reason':'synthetic fixture test','reviewer':'fixture only','render_sha256':entries[0]['sha256']}],'reviews':[{'slide':e['source_slide'],'variant':e['variant'],'reviewer':'fixture only','critique':'synthetic fixture not independent acceptance','verdict':'ACCEPT','render_sha256':e['sha256']} for e in entries]})
  cls.out=cls.root/'selected';r=choose(cls.bp,cls.candidates,cls.sel,cls.out);assert r['status']=='REVIEW_ONLY_MODEL_UNVERIFIED',r
  cls.ppt=cls.out/'selected_REVIEW_ONLY.pptx';cls.raw=cls.out/'selected_REVIEW_ONLY.html';cls.html=cls.out/'selected_REVIEW_ONLY_ux.html';augment(cls.raw,cls.html)
 @classmethod
 def tearDownClass(cls):
  if getattr(cls,'_old_pretendard',None) is None:os.environ.pop('APEX_PRETENDARD_DIR',None)
  else:os.environ['APEX_PRETENDARD_DIR']=cls._old_pretendard
  cls.t.tearDown()
 def test_actual_selection_replay(self):
  r=verify_premium_selection(self.bp,self.candidates,self.sel,self.ppt,self.html,self.raw);self.assertEqual(r['status'],'PREMIUM_SELECTION_REPLAY_PASS_ONLY');self.assertEqual(r['model_unverified_slides'],[1]);self.assertEqual(r['authored_fields']['pages'][0]['note_fields'],1)
 def test_runtime_mutation(self):
  h=self.root/'altered.html';h.write_bytes(self.html.read_bytes()+b'<!-- mutation -->');self.assertRaisesRegex(ValueError,'augmented HTML',verify_premium_selection,self.bp,self.candidates,self.sel,self.ppt,h,self.raw)
 def test_object_mutation(self):
  f=self.root/'shifted.pptx';p=Presentation(self.ppt);p.slides[0].shapes[-1].left+=Inches(.1);p.save(f);self.assertRaisesRegex(ValueError,'PPTX package',verify_premium_selection,self.bp,self.candidates,self.sel,f,self.html,self.raw)

class CurrentRegisterTests(unittest.TestCase):
 def test_complete_current_and_historical_ids(self):
  from apex64_acceptance import validate,REQUIRED_CURRENT
  with tempfile.TemporaryDirectory() as t:
   reg={'schema':'apex-v6-acceptance-register-v2','version':'6.0.0-rc.6','items':[{'id':i,'requirement':'fixture','scope':'fixture','acceptance':'fixture','remaining':'fixture','observed':'fixture','state':'PARTIAL','evidence':[]} for i in sorted(REQUIRED_CURRENT)]};self.assertEqual(len(REQUIRED_CURRENT),160);self.assertFalse(validate(reg,Path(t))['errors'])
   for omit in ('VIS-04-14','FIX-005','RC6-008'):
    r=copy.deepcopy(reg);r['items']=[x for x in r['items'] if x['id']!=omit];self.assertTrue(validate(r,Path(t))['errors'])
   reg['schema']='apex-v6-acceptance-register-v1';self.assertTrue(validate(reg,Path(t))['errors'])

if __name__=='__main__':unittest.main(verbosity=2)
