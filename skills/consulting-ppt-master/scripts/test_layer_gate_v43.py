"""Run old CLI regression or actual synthetic layered fixture through unittest.
A content-loaded offline Chromium test is not physical network isolation or file:// certification.
"""
import argparse,json,tempfile,unittest
from pathlib import Path
from layer_gate_v43 import audit

def cli(manifest,pptx,html,browser):
 r=audit(manifest,pptx,html,browser);assert r['verdict']=='STRUCTURE_PASS',r;print('PASS actual layered project')
 r=audit(manifest,pptx,html);assert r['verdict']=='BLOCKED' and 'browser evidence absent' in r['errors'];print('PASS missing browser evidence blocked')
 path=Path(manifest).resolve();m=json.loads(path.read_text());e=next(e for s in m['slides'] for e in s['elements'] if e.get('text'));e['text']+=' [mutation]';tmp=path.parent/'_layer_gate_mutation_test.json'
 try:
  tmp.write_text(json.dumps(m,ensure_ascii=False));r=audit(tmp,pptx,html,browser);assert r['verdict']=='BLOCKED' and any('text mismatch' in x for x in r['errors']);print('PASS altered text blocked')
 finally:tmp.unlink(missing_ok=True)

def fixture(root,n=2):
 from pptx import Presentation
 from pptx.util import Inches
 from PIL import Image
 from playwright.sync_api import sync_playwright
 from layered_scene_v43 import main
 root=Path(root);prs=Presentation();prs.slide_width=Inches(13.3333333);prs.slide_height=Inches(7.5);scenes=[];plans=[];assets={}
 for i in range(n):
  slide=prs.slides.add_slide(prs.slide_layouts[6]);slide.shapes.add_textbox(Inches(.4),Inches(.25),Inches(12),Inches(.5)).text=f'Protected title {i+1}'
  scenes.append({'title':f'Synthetic {i+1}','note':'','elements':[{'type':'text','id':'protected','text':f'Protected title {i+1}','x':.4,'y':.25,'w':12,'h':.5,'size':20,'color':'FFFFFF'}]})
  name=f'fixture{i}';path=root/(name+'.png');Image.new('RGB',(1280,720),('#183A50','#234C5A','#303B64')[i]).save(path);assets[name]=path.name
  es=[{'type':'img','id':'artwork','asset':name,'x':0,'y':0,'w':13.3333333,'h':7.5}, {'type':'text','id':'a','text':f'Editable synthetic A {i+1}','x':1,'y':2,'w':10,'h':.65,'size':22,'color':'FFFFFF','stage':0}, {'type':'text','id':'b','text':f'Editable synthetic B {i+1}','x':1,'y':3,'w':10,'h':.65,'size':22,'color':'FFFFFF','stage':1}]
  plans.append({'keep':[0],'html_keep':[0],'bg_insert':0,'elements':es,'pattern':'fixture','stages':['A','B']})
 prs.save(root/'source.pptx');d3=(Path(__file__).resolve().parent.parent/'assets/apex/d3.v3.min.js').read_text();(root/'source.html').write_text('<script>'+d3+'</script><script>const SCENES='+json.dumps(scenes)+',ASSETS={};</script>',encoding='utf-8')
 m={'source_pptx':'source.pptx','source_html':'source.html','assets':assets,'slides':plans,'asset_provenance':[]};manifest=root/'manifest.json';manifest.write_text(json.dumps(m),encoding='utf-8');ppt=root/'actual.pptx';html=root/'actual.html';main(manifest,ppt,html)
 errors=[];requests=[];results=[]
 with sync_playwright() as pw:
  b=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);ctx=b.new_context(offline=True,viewport={'width':1280,'height':850},reduced_motion='reduce');page=ctx.new_page();page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:requests.append(r.url) if r.url.startswith(('http:','https:','ws:','wss:')) else None);page.set_content(html.read_text());page.wait_for_selector('#view .textnode')
  for i in range(n):
   page.select_option('#jump',str(i));txt=page.locator('#view').text_content();assert f'Editable synthetic A {i+1}' in txt and f'Protected title {i+1}' in txt;results.append({'slide':i+1,'overflow':page.locator('#view .textnode').evaluate_all('(xs)=>xs.some(x=>x.scrollHeight>x.clientHeight+2||x.scrollWidth>x.clientWidth+2)')})
  page.select_option('#jump','0');page.locator('#focus').click();dim=page.locator('#view g[data-stage="1"]').evaluate('(x)=>Number(getComputedStyle(x).opacity)<0.5');page.locator('#next').focus();page.keyboard.press('ArrowRight');next_ok=page.locator('#jump').input_value()=='1';page.keyboard.press('Home');home=page.locator('#jump').input_value()=='0';ctx.close();b.close()
 record={'slide_count':n,'js_errors':errors,'network_requests':requests,'slides':results,'focus_dim':dim,'keyboard_next':next_ok,'keyboard_home':home,'mode':'offline browser content load'};browser=root/'browser.json';browser.write_text(json.dumps(record));return manifest,ppt,html,browser

class ActualLayerTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  cls.tmp=tempfile.TemporaryDirectory();cls.paths=fixture(cls.tmp.name)
 @classmethod
 def tearDownClass(cls):cls.tmp.cleanup()
 def test_actual_render_and_browser(self):self.assertEqual(audit(*self.paths)['verdict'],'STRUCTURE_PASS')
 def test_no_browser_blocks(self):self.assertIn('browser evidence absent',audit(*self.paths[:3])['errors'])
 def test_text_mutation_blocks(self):
  manifest,ppt,html,browser=self.paths;m=json.loads(manifest.read_text());m['slides'][0]['elements'][1]['text']+=' mutation';q=manifest.with_name('mutated.json');q.write_text(json.dumps(m));self.assertTrue(any('text mismatch' in e for e in audit(q,ppt,html,browser)['errors']))
if __name__=='__main__':
 import sys
 if len(sys.argv)>1 and not sys.argv[1].startswith('-'):
  p=argparse.ArgumentParser();p.add_argument('manifest');p.add_argument('--pptx',required=True);p.add_argument('--html',required=True);p.add_argument('--browser',required=True);a=p.parse_args();cli(a.manifest,a.pptx,a.html,a.browser)
 else:unittest.main(verbosity=2)
