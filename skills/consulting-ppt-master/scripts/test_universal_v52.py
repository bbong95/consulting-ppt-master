import unittest,tempfile,json,copy,os
from pathlib import Path
from evidence_v52 import digest,verify,extract
from editorial_scene_v52 import compile_editorial,check_spec,check_elements
from universal_render_v52 import render,safe_json
from candidate_gate_v52 import audit
from PIL import Image
class Tests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory();self.d=Path(self.tmp.name);self.p=self.d/'source.txt';self.p.write_text('학습 목표는 이해와 적용 역량을 검증하는 것이다.\n재무 분석은 수입과 지출을 비교한다.\n서비스 운영은 접수, 검토, 완료의 순서로 진행한다.',encoding='utf8')
  self.e=dict(id='E1',file='source.txt',sha256=digest(self.p),locator={'kind':'line','index':1},quote='학습 목표는 이해와 적용 역량을 검증하는 것이다.')
  self.s=dict(title='학습 역량 검증',decision='어떤 역량을 검증하는가?',conclusion='이해와 적용의 평가 계획을 설계',evidence_ids=['E1'],claims=[dict(text=self.e['quote'],status='source_fact',evidence_ids=['E1'])],layout='timeline',items=[dict(title='이해',detail='핵심 개념'),dict(title='적용',detail='실습 역량')]);self.b=dict(title='가상 시험',evidence=[self.e],slides=[self.s])
 def tearDown(self):self.tmp.cleanup()
 def test_valid_source(self):self.assertEqual(verify(self.b,self.d)['verdict'],'SOURCE_BINDING_PASS')
 def test_wrong_hash(self):self.e['sha256']='0'*64;self.assertTrue(verify(self.b,self.d)['errors'])
 def test_false_quote(self):self.e['quote']='이 문구는 원문에 없는 허위 문구입니다';self.assertTrue(verify(self.b,self.d)['errors'])
 def test_wrong_page(self):self.e['locator']['index']=99;self.assertTrue(verify(self.b,self.d)['errors'])
 def test_fake_fact(self):self.s['claims'][0]['text']='성과가 99% 향상되었다';self.assertTrue(verify(self.b,self.d)['errors'])
 def test_unbound_claim(self):self.s['claims'][0]['evidence_ids']=['E9'];self.assertTrue(verify(self.b,self.d)['errors'])
 def test_path_traversal(self):self.e['file']='../source.txt';self.assertTrue(verify(self.b,self.d)['errors'])
 def test_layouts(self):
  for kind in ['timeline','orbit','layers','formula']:
   s=dict(self.s,layout=kind,items=[dict(title='목표',detail='실행 방안'),dict(title='방법',detail='검증 기준'),dict(title='평가',detail='결과 기록')],hub='핵심 목표',output='검증 결과');check_spec(s);es,q=compile_editorial(s);check_elements(es);self.assertFalse(q['fit_flags'],(kind,q))
 def test_hwpx_section(self):
  import zipfile
  p=self.d/'sample.hwpx'
  with zipfile.ZipFile(p,'w') as z:z.writestr('Contents/section0.xml','<section><p><t>가상 문서의 검증 원문입니다</t></p></section>')
  self.assertEqual(extract(p,{'kind':'section','index':1}),'가상 문서의 검증 원문입니다')
 def test_xlsx_stored_value_and_formula(self):
  import zipfile
  p=self.d/'sample.xlsx';ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';rs='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  with zipfile.ZipFile(p,'w') as z:
   z.writestr('xl/workbook.xml',f'<workbook xmlns="{ns}" xmlns:r="{rs}"><sheets><sheet name="가상" r:id="r1"/></sheets></workbook>');z.writestr('xl/_rels/workbook.xml.rels','<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/></Relationships>');z.writestr('xl/worksheets/sheet1.xml',f'<worksheet xmlns="{ns}"><sheetData><row><c r="A1" t="inlineStr"><is><t>가상 원문</t></is></c><c r="B1"><f>1+2</f><v>3</v></c></row></sheetData></worksheet>')
  self.assertEqual(extract(p,{'kind':'cell','sheet':'가상','address':'A1'}),'가상 원문');self.assertEqual(extract(p,{'kind':'cell','sheet':'가상','address':'B1','mode':'formula'}),'=1+2')
  with self.assertRaises(ValueError):extract(p,{'kind':'cell','sheet':'가상','address':'B1'})
  self.assertEqual(extract(p,{'kind':'cell','sheet':'가상','address':'B1','mode':'stored_cache'}),'3')
 def test_dense_matrix(self):
  with self.assertRaises(ValueError):check_spec(dict(layout='matrix',headers=['a','b'],rows=[['a','b']]*10))
 def test_outside(self):
  with self.assertRaises(ValueError):check_elements([dict(type='rect',x=13,y=1,w=2,h=2)])
 def test_html_safe(self):self.assertNotIn('</script>',safe_json({'text':'</script><script>alert(1)</script>'}))
 def test_duplicate_candidate(self):
  p=self.d/'a.png';Image.new('RGB',(800,450),'white').save(p);c=dict(file=p.name,sha256=digest(p),layout='a',review='test',selected=True);d={'core_slides':[{'slide':1,'candidates':[c,dict(c,selected=False),dict(c,selected=False)]}]};self.assertEqual(audit(d,self.d)['verdict'],'BLOCKED')
 def test_feature_render(self):
  img=self.d/'art.png';Image.new('RGB',(600,400),'#d0e8f0').save(img);self.b['assets']={'art':dict(path='art.png',sha256=digest(img),source='synthetic fixture',role='fixture')};self.s.update(layout='feature',asset='art',asset_caption='가상 검증 이미지',asset_aspect=1.5);brief=self.d/'brief.json';brief.write_text(json.dumps(self.b,ensure_ascii=False));d3=os.environ.get('APEX_D3',str(Path(__file__).parent.parent/'assets/apex/d3.v3.min.js'));r=render(brief,self.d/'out.pptx',self.d/'out.html',d3);self.assertEqual(r['verdict'],'DRAFT');self.assertEqual(len(r['slides']),1)
if __name__=='__main__':unittest.main(verbosity=2)
