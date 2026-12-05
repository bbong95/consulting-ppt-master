import unittest, copy
from apex62_diversity import distance,select_mixed,actual_cost

class DiversityTests(unittest.TestCase):
 def fixture(self,n=4):
  c={}
  for j,name in enumerate(('editorial','two-column','vertical-index')):
   fp=['0'*256,'1'*256,'01'*128][j]
   c[name]={'errors':[],'visual':{'critical':[],'warnings':[],'pages':[{'slide':i+1,'sha256':f'{name}-{i}','fingerprint':fp} for i in range(n)]}}
  return c
 def test_distance(self):self.assertEqual(distance('0'*256,'1'*256),256)
 def test_threshold(self):self.assertEqual(distance('0'*256,'1'*8+'0'*248),8)
 def test_bad_fingerprint(self):self.assertRaises(ValueError,distance,'0','0')
 def test_mixed_reduces_similarity(self):
  c=self.fixture();r=select_mixed(c);self.assertLess(r['predicted_cost'][1],6);self.assertEqual(len(set(r['layouts'])),3);self.assertFalse(r['release_eligible'])
 def test_local_risk_priority(self):
  c=self.fixture(3);c['editorial']['visual']['warnings']=[{'type':'possible_occlusion','slide':1}];r=select_mixed(c);self.assertNotEqual(r['layouts'][0],'editorial');self.assertEqual(r['predicted_cost'][0],0)
 def test_error_reject(self):
  c=self.fixture();c['editorial']['errors']=['bad'];self.assertRaises(ValueError,select_mixed,c)
 def test_duplicate_images_reject(self):
  c=self.fixture();c['editorial']['visual']['pages'][0]['sha256']=c['two-column']['visual']['pages'][0]['sha256'];self.assertRaises(ValueError,select_mixed,c)
 def test_missing_page(self):
  c=self.fixture();c['editorial']['visual']['pages'].pop();self.assertRaises(ValueError,select_mixed,c)
 def test_unmapped_warning(self):
  c=self.fixture();c['editorial']['visual']['warnings']=[{'type':'span_overlap','slide':12}];self.assertRaises(ValueError,select_mixed,c)
 def test_no_mutation(self):
  c=self.fixture();a=copy.deepcopy(c);select_mixed(c);self.assertEqual(c,a)
 def test_beam_bound(self):self.assertRaises(ValueError,select_mixed,self.fixture(),129)
 def test_501_pages_selection_preserves_order(self):
  c=self.fixture(501);r=select_mixed(c)
  self.assertEqual(len(r['layouts']),501);self.assertEqual(len(r['fingerprints']),501)
  from collections import Counter
  counts=Counter(r['fingerprints']);self.assertEqual(r['predicted_cost'][1],sum(v*(v-1)//2 for v in counts.values()))
  self.assertEqual(r['fingerprints'],[c[n]['visual']['pages'][i]['fingerprint'] for i,n in enumerate(r['layouts'])]);self.assertFalse(r['release_eligible'])
 def test_optimized_cost_matches_original_beam(self):
  import random
  from collections import Counter
  rng=random.Random(94);c=self.fixture(19);names=sorted(c);costs={}
  for n in names:
   costs[n]=Counter()
   for i,p in enumerate(c[n]['visual']['pages']):
    # Distinct fingerprints, including differences inside and outside the threshold.
    p['fingerprint']=format(rng.getrandbits(12),'0256b')
    if (i+len(n))%7==0:costs[n][i]+=1;c[n]['visual']['warnings'].append({'type':'possible_occlusion','slide':i+1})
  beam=[((0,0,0),(),())];width=9
  for i in range(19):
   nxt=[]
   for cost,chosen,fps in beam:
    for n in names:
     fp=c[n]['visual']['pages'][i]['fingerprint']
     nxt.append(((cost[0]+costs[n][i],cost[1]+sum(distance(x,fp)<=8 for x in fps),cost[2]+int(bool(chosen) and chosen[-1]==n)),chosen+(n,),fps+(fp,)))
   beam=sorted(nxt,key=lambda x:(x[0],x[1]))[:width]
  best=beam[0]
  for n in names:
   fp=tuple(x['fingerprint'] for x in c[n]['visual']['pages']);alt=((sum(costs[n].values()),sum(distance(a,b)<=8 for j,a in enumerate(fp) for b in fp[j+1:]),18),(n,)*19,fp)
   if alt[:2]<best[:2]:best=alt
  r=select_mixed(c,width);self.assertEqual((r['predicted_cost'],r['layouts'],r['fingerprints']),(list(best[0]),list(best[1]),list(best[2])))
 def test_actual_cost(self):self.assertEqual(actual_cost({'visual':{'warnings':[{'type':'similar_layout_or_content'},{'type':'possible_occlusion'}]}}),[1,1])

class PatternIntegrityTests(unittest.TestCase):
 def test_explicit_group_edges_not_dropped(self):
  from apex58_patterns import compile_deck
  from test_apex58 import pattern_fixture
  from pathlib import Path
  for pid in ('P07','P23','P29','P30','P56'):
   p=pattern_fixture(pid);sc=compile_deck({'schema':'apex-pattern-brief-v1','slides':[p]},Path('.'))
   s=sc['slides'][0];m={x['id']:x.get('text') for x in s['elements']};edges=[(m[x['from']],m[x['to']],x['directed']) for x in s['elements'] if x['type']=='connector'];self.assertEqual(edges,[('항목 2','항목 3',True)],pid)
 def test_duplicate_group_edges_block(self):
  from apex58_patterns import compile_deck
  from test_apex58 import pattern_fixture
  from pathlib import Path
  p=pattern_fixture('P56');p['edges'].append(copy.deepcopy(p['edges'][0]));self.assertRaises(ValueError,compile_deck,{'schema':'apex-pattern-brief-v1','slides':[p]},Path('.'))
 def test_graph_explicit_topology(self):
  from apex58_patterns import compile_deck
  from test_apex58 import pattern_fixture
  from pathlib import Path
  for pid in ('P02','P20','P22','P26','P28','P44'):
   p=pattern_fixture(pid);sc=compile_deck({'schema':'apex-pattern-brief-v1','slides':[p]},Path('.'));s=sc['slides'][0];m={x['id']:x.get('text') for x in s['elements']};edges=[(m[x['from']],m[x['to']],x['directed']) for x in s['elements'] if x['type']=='connector'];self.assertEqual(edges,[('항목 1','항목 2',True),('항목 1','항목 3',True)],pid)
 def test_native_chart_axis_font(self):
  from pptx import Presentation
  from apex56_scene import add_chart
  from test_apex56_scene import chart
  p=Presentation();s=p.slides.add_slide(p.slide_layouts[6]);c=add_chart(s,{'chart':chart('bar'),'box':[0,0,1000,500]},'Pretendard');r=c.value_axis.axis_title.text_frame.paragraphs[0].runs[0];self.assertEqual(r.font.name,'Pretendard');self.assertEqual(r.font.size.pt,10);self.assertIn('typeface="Pretendard"',r._r.xml)

class InteractiveDataTests(unittest.TestCase):
 def test_bar_data_preserved(self):
  from apex62_interactive import payload
  from test_apex56_scene import chart
  c=chart('bar');e={'type':'chart','id':'native-a','chart':c};d=payload([e])[0];self.assertEqual(d['series'],c['series']);self.assertEqual(d['categories'],c['categories']);self.assertEqual(d['source_ids'],c['source_ids']);self.assertEqual(d['unit'],c['unit']);self.assertIsNot(d['series'],c['series'])
 def test_negative_bar_keeps_static_only(self):
  from apex62_interactive import payload
  from test_apex56_scene import chart
  c=chart('bar');c['series'][0]['values'][0]=-3;self.assertEqual(payload([{'type':'chart','id':'a','chart':c}]),[])
 def test_gantt_data_preserved(self):
  from apex62_interactive import payload
  from test_apex56_scene import chart
  c=chart('gantt');d=payload([{'type':'chart','id':'a','chart':c}])[0];self.assertEqual(d['tasks'],c['tasks']);self.assertEqual(d['kind'],'timeline')
 def test_interactive_actual_browser(self):
  import tempfile
  from pathlib import Path
  from apex58_patterns import compile_deck
  from test_apex58 import pattern_fixture
  from apex56_scene import render_html
  from apex56_uxui import augment
  from playwright.sync_api import sync_playwright
  with tempfile.TemporaryDirectory() as td:
   p=Path(td);a=pattern_fixture('P31');a['chart']['series'].append({'name':'Actual Series B','values':[2,4,8]});sc=compile_deck({'schema':'apex-pattern-brief-v1','slides':[a,pattern_fixture('P53'),pattern_fixture('P01')]},p);render_html(sc,{},p/'raw.html');augment(p/'raw.html',p/'ui.html')
   errors=[];net=[]
   with sync_playwright() as pw:
    b=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);ctx=b.new_context(offline=True,viewport={'width':390,'height':844},reduced_motion='reduce');page=ctx.new_page();page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:net.append(r.url) if r.url.startswith(('http://','https://','ws:','wss:')) else None);page.set_content((p/'ui.html').read_text(encoding='utf-8'))
    trigger=page.locator('#a62-chart-open');trigger.click();page.get_by_role('button',name='Actual Series B',exact=True).click();self.assertEqual(page.locator('.u095-b span').all_text_contents(),['2 units','4 units','8 units']);self.assertEqual(page.locator('.u095-b').count(),3);page.locator('.u095-b').nth(1).click();self.assertIn('4 units',page.locator('#a62-detail').inner_text());page.locator('.u095-b').nth(1).press('ArrowRight');self.assertIn('8 units',page.locator('#a62-detail').inner_text());page.keyboard.press('Escape');self.assertFalse(page.locator('#a62-chart').evaluate('(d)=>d.open'));self.assertEqual(page.locator(':focus').get_attribute('id'),'a62-chart-open')
    page.select_option('#jump','1');trigger.click();self.assertEqual(page.locator('.u170-row').count(),2);page.get_by_role('button',name='선택 일정 확대').click();self.assertEqual(page.get_by_role('button',name='전체 보기').get_attribute('aria-pressed'),'true');page.locator('select[aria-label="확대할 일정"]').select_option('1');self.assertIn('Task B | 2 units ~ 5 units',page.locator('#a62-detail').inner_text());page.get_by_role('button',name='전체 보기').click();self.assertEqual(page.locator('.a62-domain span').all_text_contents(),['0 units','5 units']);self.assertTrue(page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'));page.keyboard.press('Escape');page.select_option('#jump','2');trigger.wait_for(state='hidden');ctx.close();b.close()
   self.assertEqual(errors,[]);self.assertEqual(net,[])
