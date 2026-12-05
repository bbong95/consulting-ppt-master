import unittest,tempfile,shutil,subprocess,json,zipfile
from pathlib import Path
from apex56_charts import TYPES,NATIVE,compile,validate
from apex56_scene import render,validate_scene
from apex56_integrity import save,sha,load
from apex56_browser_qa import inspect
from apex_platform import find_libreoffice

def chart(t):
 c={'type':t,'unit':'units','source_ids':['SRC-TEST'],'categories':['A','B','C'],'series':[{'name':'Series A','values':[10,20,30]}]}
 if t in ('dumbbell','bullet','slope','bump','stacked_bar','stacked_column','heatmap'):c['series'].append({'name':'Series B','values':[20,10,15]})
 if t=='bump':c['series']=[{'name':'Rank A','values':[1,2,3]},{'name':'Rank B','values':[2,1,1]}]
 if t=='waterfall':c['waterfall_start_is_total']=True;c['series'][0]['values']=[100,-20,10]
 if t=='scatter':c['series']=[{'name':'Series A','points':[[1,2],[2,3],[3,4]]}]
 if t=='gantt':c['tasks']=[{'label':'Task A','start':0,'end':3},{'label':'Task B','start':2,'end':5}]
 if t=='sankey':c.update(nodes=[{'id':'a','label':'Source','stage':0},{'id':'b','label':'Sink','stage':1}],edges=[{'source':'a','target':'b','value':10}])
 return c

class SceneTest(unittest.TestCase):
 def setUp(self):self.temp=tempfile.TemporaryDirectory();self.r=Path(self.temp.name)
 def tearDown(self):self.temp.cleanup()
 def test_all_chart_geometries(self):
  for t in TYPES:
   with self.subTest(t=t):self.assertGreater(len(compile(chart(t))),2)
 def test_missing_invalid(self):
  c=chart('bar');c['series'][0]['values'][0]=None;self.assertRaises(ValueError,validate,c)
 def test_negative_pie(self):
  c=chart('pie');c['series'][0]['values'][0]=-1;self.assertRaises(ValueError,validate,c)
 def test_waterfall_total(self):self.assertTrue(any(m.get('text')=='합계 90 units' for m in compile(chart('waterfall'))))
 def test_graph_and_chart_render(self):
  from PIL import Image
  from pptx import Presentation
  import fitz
  art=self.r/'synthetic.png';Image.new('RGB',(1280,720),'#EAF0F2').save(art);source='SRC-TEST'
  sc={'schema':'apex-scene-v1','canvas':[1280,720],'font':'Noto Sans CJK KR','assets':{'art':{'path':art.name,'sha256':sha(art),'source':'synthetic fixture','role':'background'}},'slides':[]}
  def header(i,txt):return {'id':'s'+str(i),'message':txt,'source_ids':[source],'elements':[{'id':'bg','layer':'art','type':'image','asset':'art','box':[0,0,1280,720],'fit':'cover'},{'id':'title','layer':'information','type':'text','text':txt,'box':[40,20,1200,65],'size':30,'bold':True,'source_ids':[source]}]}
  slide=header(0,'Evidence flow');slide['elements']+=[{'id':'a','type':'rect','layer':'semantic','box':[90,230,240,105],'fill':'#FFFFFF','stroke':'#167E8B','text':'Source A','size':24,'source_ids':[source]},{'id':'b','type':'rect','layer':'semantic','box':[890,230,240,105],'fill':'#FFFFFF','stroke':'#167E8B','text':'Target B','size':24,'source_ids':[source]},{'id':'edge','type':'connector','layer':'semantic','from':'a','to':'b','from_port':3,'to_port':1,'directed':True,'source_ids':[source],'route':'straight'}];sc['slides'].append(slide)
  for i,t in enumerate(sorted(TYPES),1):
   s=header(i,'Chart '+t);s['elements'].append({'id':'chart','type':'chart','layer':'semantic','box':[45,110,1190,570],'chart':chart(t),'editability':'native' if t in NATIVE else 'vector'});sc['slides'].append(s)
  p=self.r/'scene.json';save(p,sc);out=self.r/'render';result=render(p,out);self.assertEqual(result['charts'],len(TYPES));prs=Presentation(out/'scene_REVIEW_ONLY.pptx');self.assertEqual(len(prs.slides),len(TYPES)+1)
  with zipfile.ZipFile(out/'scene_REVIEW_ONLY.pptx') as z:
   xml=z.read('ppt/slides/slide1.xml');self.assertIn(b'stCxn',xml);self.assertIn(b'endCxn',xml);self.assertIn(b'tailEnd',xml);self.assertEqual(len([n for n in z.namelist() if n.startswith('ppt/embeddings/') and n.endswith('.xlsx')]),len(NATIVE))
  lo=find_libreoffice();subprocess.run([lo,'-env:UserInstallation='+ (self.r/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(out),str(out/'scene_REVIEW_ONLY.pptx')],check=True,capture_output=True,timeout=90)
  with fitz.open(out/'scene_REVIEW_ONLY.pdf') as d:self.assertEqual(len(d),len(TYPES)+1);self.assertIn('Evidence flow',d[0].get_text())
  from apex56_scene_audit import audit
  ar=audit(p,out/'scene_REVIEW_ONLY.pptx',out/'scene_REVIEW_ONLY_ux.html');self.assertFalse(ar['errors'],str(ar['errors']))
  from apex56_visual_qa import scan
  vr=scan(out/'scene_REVIEW_ONLY.pdf',out/'screens');self.assertEqual(len(vr['pages']),len(TYPES)+1);print('VISUAL QA:',vr['status'],len(vr['critical']),len(vr['warnings']))
  r=inspect(out/'scene_REVIEW_ONLY_ux.html',[[s['message']] for s in sc['slides']],content_only=True);self.assertFalse(r['js_errors'],str(r));self.assertFalse(r['external_requests']);print('SCENE BROWSER:',json.dumps(r,ensure_ascii=False));self.assertEqual(r['errors'],[],str(r))
if __name__=='__main__':unittest.main(verbosity=2)
