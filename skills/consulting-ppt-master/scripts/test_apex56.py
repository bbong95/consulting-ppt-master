import unittest,tempfile,sys,json,subprocess,shutil
from pathlib import Path
from apex56_integrity import *
from apex56_uxui import augment,search,component
from apex56_browser_qa import inspect
from apex56 import validated_brief
from apex_platform import find_libreoffice

class Test(unittest.TestCase):
 def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.r=Path(self.tmp.name)
 def tearDown(self):self.tmp.cleanup()
 def source(self):
  (self.r/'a.txt').write_text('총 100억 원\n복구계획을 검토한다.',encoding='utf8');return inventory(self.r,['a.txt'])
 def test_inventory(self):self.assertEqual(len(self.source()['units']),2)
 def test_missing_source(self):self.assertTrue(inventory(self.r,['absent.txt'])['blockers'])
 def test_binary_hwp_blocked(self):
  (self.r/'a.hwp').write_bytes(b'fake');self.assertTrue(inventory(self.r,['a.hwp'])['blockers'])
 def test_path_escape(self):self.assertTrue(inventory(self.r,['../a.txt'])['blockers'])
 def test_duplicate_source(self):
  with self.assertRaises(ValueError):inventory(self.r,['a.txt','a.txt'])
 def test_omission(self):
  a=self.source();self.assertTrue(trace_check(a,[{'source_id':a['units'][0]['id'],'status':'direct','slides':[1]}],1)['errors'])
 def test_invalid_slide(self):
  a=self.source();self.assertTrue(trace_check(a,[{'source_id':u['id'],'status':'direct','slides':[2]} for u in a['units']],1)['errors'])
 def test_coverage(self):
  a=self.source();self.assertEqual(trace_check(a,[{'source_id':u['id'],'status':'direct','slides':[1]} for u in a['units']],1)['status'],'STRUCTURAL_PASS_ONLY')
 def test_partial_remainder(self):
  a=self.source();self.assertTrue(trace_check(a,[{'source_id':u['id'],'status':'partial','slides':[1],'reason':'abridged'} for u in a['units']],1)['errors'])
 def test_numeric(self):self.assertTrue(copy_check('총 100억 원','총 90억 원')['errors'])
 def test_middle_dot(self):self.assertTrue(copy_check('정책 및 기술','정책\u00b7기술')['errors'])
 def test_other_middle_dot(self):self.assertTrue(copy_check('정책 및 기술','정책\u318d기술')['errors'])
 def test_numbers_new(self):self.assertTrue(copy_check('서비스','서비스 3종')['errors'])
 def test_protected(self):self.assertTrue(copy_check('NIA 계획','기관 계획',['NIA'])['errors'])
 def test_modality(self):self.assertTrue(copy_check('전환할 수 있다','전환한다')['warnings'])
 def test_valid_copy(self):self.assertFalse(copy_check('총 100억 원 규모','총 100억 원 규모',['100억 원'])['errors'])
 def test_docx_table(self):
  from docx import Document
  d=Document();d.add_paragraph('body');d.add_table(rows=1,cols=1).cell(0,0).text='cell-data';d.save(self.r/'a.docx');x=inventory(self.r,['a.docx']);self.assertIn('cell-data',[u['text'] for u in x['units']])
 def test_xlsx_formula_hidden(self):
  from openpyxl import Workbook
  w=Workbook();w.active['A1']='source';s=w.create_sheet('hidden');s.sheet_state='hidden';s['A1']='=2+2';w.save(self.r/'a.xlsx');x=inventory(self.r,['a.xlsx']);self.assertTrue(any(u['locator']=='hidden!A1' and u['review_required'] for u in x['units']))
 def test_hwpx(self):
  import zipfile
  with zipfile.ZipFile(self.r/'a.hwpx','w') as z:z.writestr('Contents/section0.xml','<root><t>조건</t></root>')
  # V5.8 rejects this previously accepted malformed non-OWPML package.
  self.assertTrue(inventory(self.r,['a.hwpx'])['blockers'])
  with zipfile.ZipFile(self.r/'a.hwpx','w') as z:
   z.writestr('mimetype','application/hwp+zip');z.writestr('Contents/content.hpf','<package><manifest><item id="s" href="Contents/section0.xml"/></manifest><spine><itemref idref="s"/></spine></package>');z.writestr('Contents/section0.xml','<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph"><hp:p><hp:run><hp:t>조건</hp:t></hp:run></hp:p></hs:sec>')
  self.assertEqual(inventory(self.r,['a.hwpx'])['units'][0]['text'],'조건')
 def test_catalog_offline(self):
  p=self.r/'ko';p.mkdir();(p/'catalog.tsv').write_text('056\ttoggles\t검색 도구\tsearch\n',encoding='utf8');self.assertEqual(search(self.r,'검색')[0]['id'],'056')
 def test_catalog_no_network_default(self):
  with self.assertRaises(FileNotFoundError):search(self.r,'검색')
 def test_catalog_component_not_executed(self):
  p=self.r/'ko'/'e';p.mkdir(parents=True);(p/'056.txt').write_text('MIT <script>throw 1</script>');self.assertEqual(component(self.r,'056')['status'],'REVIEW_REQUIRED_NOT_EXECUTED')
 def test_pdf_and_pptx(self):
  from pptx import Presentation
  from pptx.util import Inches,Pt
  import fitz
  prs=Presentation();sl=prs.slides.add_slide(prs.slide_layouts[6]);sh=sl.shapes.add_textbox(Inches(1),Inches(1),Inches(8),Inches(1));sh.text='Evidence 100';sh.text_frame.paragraphs[0].runs[0].font.size=Pt(30);p=self.r/'real.pptx';prs.save(p)
  lo=find_libreoffice();self.assertIsNotNone(lo)
  subprocess.run([lo,'-env:UserInstallation='+ (self.r/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(self.r),str(p)],check=True,capture_output=True,timeout=60)
  pdf=self.r/'real.pdf';self.assertTrue(pdf.is_file());self.assertFalse(output_text_check(p,pdf,[['Evidence 100']])['errors']);self.assertTrue(output_text_check(p,pdf,[['Evidence 90']])['errors']);self.assertTrue(inventory(self.r,['real.pdf'])['units'])
 def test_browser_actual_file(self):
  p=self.r/'original.html';q=self.r/'augmented.html';p.write_text('''<!doctype html><html><head><meta charset="utf-8"><style>body{margin:0}main{aspect-ratio:16/9}nav{display:flex}</style></head><body><main><svg id="view" viewBox="0 0 1280 720"><text id="content" x="20" y="40">Slide One</text></svg></main><nav><button id="prev">Prev</button><button id="next">Next</button><select id="jump"><option value="0">Slide One</option><option value="1">Slide Two</option></select><span id="page"></span><button id="motion">Motion</button></nav><script>const j=document.getElementById('jump');j.onchange=()=>document.getElementById('content').textContent=j.options[j.selectedIndex].textContent;</script></body></html>''',encoding='utf8');augment(p,q);r=inspect(q,[['Slide One'],['Slide Two']],content_only=True);self.assertEqual(r['errors'],[],str(r));self.assertEqual(r['external_requests'],[]);self.assertTrue(r['checks']['content_load']);actual=inspect(q,[['Slide One'],['Slide Two']]);self.assertTrue(actual['checks'].get('file_direct_open') or actual['status']=='BLOCKED');print('DIRECT FILE TEST:',json.dumps(actual,ensure_ascii=False))
 def test_browser_reject_duplicate(self):
  p=self.r/'a.html';p.write_text('<!-- APEX56_OFFLINE_CHROME -->');self.assertRaises(ValueError,augment,p,self.r/'b.html')
 def test_brief_requires_copy_record(self):
  a=self.source();save(self.r/'trace.json',[{'source_id':u['id'],'status':'direct','slides':[1]} for u in a['units']]);save(self.r/'brief.json',{'slides':[{'title':'제목','conclusion':'결론'}],'evidence':[]});save(self.r/'project.json',{'sources':['a.txt'],'trace':'trace.json','brief':'brief.json','copy':[]});self.assertTrue(validated_brief(self.r/'project.json')[-1]['errors'])
if __name__=='__main__':unittest.main(verbosity=2)
