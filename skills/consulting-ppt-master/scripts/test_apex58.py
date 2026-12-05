"""New regression suite. No paid calls; transport fixtures explicitly synthetic."""
import unittest,tempfile,struct,zlib,zipfile,json,io,base64,collections,copy
from pathlib import Path
from PIL import Image
from apex57_hwp import decompress
from apex58_hancom import extract,grid,quote,HP,HS
from apex56_integrity import inventory,sha,save
from apex58_provider import generation,critique,validate_critique
from apex58_patterns import CATALOG,CHARTS,MATRICES,GRAPHS,ZONES,GROUPS,compile_deck
from test_apex56_scene import chart
S=['SRC-SYNTHETIC']
def item(i,**extra):return {'id':str(i),'label':'항목 '+str(i),'source_ids':S,**extra}
def pattern_fixture(pid):
 p={'id':pid,'pattern':pid,'message':'가상 예시 '+CATALOG[pid],'source_ids':S,'notes':'실제 사업 데이터가 아닌 제작 시험','items':[item(1),item(2),item(3)]}
 if pid in CHARTS:p['chart']=chart(CHARTS[pid]);p['chart']['source_ids']=S
 elif pid in MATRICES or pid=='P51':p.update(headers=['구분','기준 A','기준 B'],rows=[{'cells':['대상 A','R' if pid=='P54' else '검토','A' if pid=='P54' else '확인'],'source_ids':S},{'cells':['대상 B','A' if pid=='P54' else '보완','R' if pid=='P54' else '완료'],'source_ids':S}])
 elif pid in GRAPHS:p.update(center_id='1',items=[item(1,level=0),item(2,level=1),item(3,level=1)],edges=[{'from':'1','to':j,'directed':True,'source_ids':S} for j in ['2','3']])
 elif pid in ZONES|GROUPS:p.update(groups=[{'label':'영역 A','source_ids':S,'items':[item(1),item(2)]},{'label':'영역 B','source_ids':S,'items':[item(3),item(4)]}],edges=[{'from':'2','to':'3','source_ids':S,'directed':True}])
 elif pid=='P01':p.update(goal='목표',foundation='공통 기반')
 elif pid=='P03':p['items']=[item(i,detail='실행 기준 '+str(i)) for i in (1,2,3)]
 elif pid=='P12':p.update(lanes=['요청','처리','승인'],items=[item(i,lane=l) for i,l in enumerate(['요청','처리','승인'],1)])
 elif pid=='P18':p['return_label']='보완 후 재검토'
 elif pid=='P38' or pid in ('P45','P46','P48'):p.update(x_label='영향도',y_label='가능성',bounds=[0,10,0,10],points=[{'label':'A','x':2,'y':3,'size':4,'source_ids':S},{'label':'B','x':8,'y':7,'size':9,'source_ids':S}])
 elif pid=='P40':p['charts']=[chart('line'),chart('line')];[c.update(source_ids=S) for c in p['charts']]
 elif pid=='P41':p.update(items=[item(1),item(2)],before_label='현행',after_label='목표')
 elif pid=='P52':p['items']=[item(i,date=f'2027-{i:02}-01') for i in (1,2,3)]
 elif pid=='P55':p['items']=[item(i,gate='확인 기준 '+str(i)) for i in (1,2,3)]
 elif pid in ('P58','P59'):p['metrics']=[{'label':'시험 값','value':35,'unit':'건','source_ids':S}]*(2 if pid=='P58' else 1)
 return p

def fixture(path,body=None,order=('section0',),extra=None):
 body=body or f'<hs:sec xmlns:hs="{HS}" xmlns:hp="{HP}"><hp:p><hp:run><hp:t>일반 문장</hp:t></hp:run><hp:run><hp:t> 합계 3건</hp:t></hp:run></hp:p><hp:p><hp:run><hp:tbl rowCnt="2" colCnt="2"><hp:tr><hp:tc><hp:subList><hp:p><hp:run><hp:t>병합 셀</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="0"/><hp:cellSpan rowSpan="2" colSpan="1"/></hp:tc><hp:tc><hp:subList><hp:p><hp:run><hp:t>1</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="0" colAddr="1"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc></hp:tr><hp:tr><hp:tc><hp:subList><hp:p><hp:run><hp:t>2</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr rowAddr="1" colAddr="1"/><hp:cellSpan rowSpan="1" colSpan="1"/></hp:tc></hp:tr></hp:tbl></hp:run></hp:p></hs:sec>'
 with zipfile.ZipFile(path,'w') as z:
  z.writestr('mimetype','application/hwp+zip');z.writestr('Contents/content.hpf','<package><manifest>'+''.join('<item id="'+n+'" href="Contents/'+n+'.xml"/>' for n in order)+'</manifest><spine>'+''.join('<itemref idref="'+n+'"/>' for n in order)+'</spine></package>')
  for n in order:z.writestr('Contents/'+n+'.xml',body)
  for n,v in (extra or {}).items():z.writestr(n,v)
 return path

class Upgrade58(unittest.TestCase):
 def setUp(self):self.t=tempfile.TemporaryDirectory();self.r=Path(self.t.name)
 def tearDown(self):self.t.cleanup()
 def test_raw_deflate_footer(self):b=b'abc'*100;z=zlib.compressobj(wbits=-15);d=z.compress(b)+z.flush();self.assertEqual(decompress(d+struct.pack('<II',zlib.crc32(b),len(b))),b)
 def test_bad_footer(self):z=zlib.compressobj(wbits=-15);d=z.compress(b'abc')+z.flush();self.assertRaises(ValueError,decompress,d+b'0'*8)
 def test_hwpx_paragraph(self):p=fixture(self.r/'a.hwpx');u=extract(p);self.assertEqual(u[0]['text'],'일반 문장 합계 3건');self.assertEqual(len([x for x in u if x['kind']=='table']),1)
 def test_hwpx_cell(self):p=fixture(self.r/'a.hwpx');u=extract(p);c=[x for x in u if x['kind']=='cell'];self.assertEqual(len(c),3);self.assertEqual(c[0]['details']['row_span'],2);self.assertEqual(quote(p,c[0]['locator']),'병합 셀');self.assertEqual(quote(p,c[1]['locator']),'1')
 def test_hwpx_grid(self):self.assertTrue(grid(2,2,[(0,0,2,1),(0,1,1,1),(1,1,1,1)]));self.assertFalse(grid(2,2,[(0,0,1,1)]));self.assertRaises(ValueError,grid,2,2,[(0,0,2,2),(0,0,1,1)])
 def test_hwpx_zip_traversal(self):p=fixture(self.r/'a.hwpx',extra={'../bad':'bad'});self.assertRaises(ValueError,extract,p)
 def test_hwpx_external_entities(self):p=fixture(self.r/'a.hwpx',body='<!DOCTYPE sec [<!ENTITY x SYSTEM "file:///etc/passwd">]><sec>&x;</sec>');self.assertRaises(Exception,extract,p)
 def test_hwpx_missing_section(self):p=fixture(self.r/'a.hwpx',extra={'Contents/section1.xml':'<sec/>'});self.assertRaises(ValueError,extract,p)
 def test_hwpx_multi_section_order(self):p=fixture(self.r/'a.hwpx',order=('section1','section0'));u=extract(p);self.assertTrue(u[0]['locator'].startswith('Contents/section1.xml'))
 def test_hwpx_trace_evidence(self):
  from evidence_v52 import verify
  p=fixture(self.r/'a.hwpx');u=inventory(self.r,[p.name]);self.assertFalse(u['blockers']);c=next(x for x in u['units'] if x['kind']=='cell');q=quote(p,c['locator']);b={'evidence':[{'id':'E','file':p.name,'sha256':sha(p),'locator':{'kind':'hancom_unit','locator':c['locator']},'quote':q}],'slides':[{'title':'T','decision':'D','conclusion':'C','claims':[{'text':q,'status':'source_fact','evidence_ids':['E']}],'evidence_ids':['E']}]};self.assertFalse(verify(b,self.r)['errors']);b['evidence'][0]['quote']='fabrication';self.assertTrue(verify(b,self.r)['errors'])
 def test_provider_consent(self):self.assertRaises(ValueError,generation,{},self.r)
 def test_provider_fixture_unknown_model(self):
  b=io.BytesIO();Image.new('RGB',(512,512),'white').save(b,format='PNG');encoded=base64.b64encode(b.getvalue()).decode();j={'schema':'apex-host-job-v1','job_id':'test','requested_model':'gpt-image-2.5-sunburst','prompt':'synthetic'}
  def send(path,payload,allow_external):self.assertEqual(path,'images/generations');self.assertEqual(payload['model'],j['requested_model']);return {'data':[{'b64_json':encoded}]},'req-fixture','fixture'
  r=generation(j,self.r,True,send);self.assertEqual(r['confirmed_model'],'UNKNOWN');self.assertEqual(r['image_sha256'],sha(self.r/r['image']))
 def test_vision_fixture(self):
  p=self.r/'image.png';Image.new('RGB',(512,512),'white').save(p);d={'decision':'REJECT','summary':'fixture','defects':[{'category':'ART','description':'empty fixture','severity':'BLOCKER','bbox':[0,0,1,1]}]}
  def send(path,payload,allow_external):self.assertEqual(path,'responses');self.assertFalse(payload['store']);return {'status':'completed','model':'fixture','output':[{'type':'message','content':[{'type':'output_text','text':json.dumps(d)}]}]},'fixture-request','fixture-response'
  r=critique(p,'synthetic','fixture',self.r/'review.json',True,send);self.assertEqual(r['status'],'VISION_ADVISORY_ONLY');self.assertEqual(r['image_sha256'],sha(p))
 def test_vision_reject_false_accept(self):self.assertRaises(ValueError,validate_critique,{'decision':'ACCEPT','summary':'fake','defects':[{'category':'ART','description':'defect','severity':'BLOCKER','bbox':[0,0,1,1]}]})
 def test_all_sixty_pattern_compilation(self):
  b={'schema':'apex-pattern-brief-v1','slides':[pattern_fixture(k) for k in CATALOG]};s=compile_deck(b,self.r);self.assertEqual(len(s['slides']),60);self.assertTrue(all(len(x['elements'])>=7 for x in s['slides']))
 def test_pattern_missing_edge_source(self):p=pattern_fixture('P04');p['edges'][0]['source_ids']=['UNKNOWN'];self.assertRaises(ValueError,compile_deck,{'schema':'apex-pattern-brief-v1','slides':[p]},self.r)
 def test_pattern_raci_invalid(self):p=pattern_fixture('P54');p['rows'][0]['cells'][1]='invalid';self.assertRaises(ValueError,compile_deck,{'schema':'apex-pattern-brief-v1','slides':[p]},self.r)
 def test_pattern_missing_value(self):p=pattern_fixture('P31');p['chart']['series'][0]['values'][0]=None;self.assertRaises(ValueError,compile_deck,{'schema':'apex-pattern-brief-v1','slides':[p]},self.r)
if __name__=='__main__':unittest.main(verbosity=2)
