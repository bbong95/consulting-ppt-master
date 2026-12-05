"""Actual fixture rendering and negative cross-gate tests; not independent live acceptance."""
import copy,tempfile,unittest,json
from pathlib import Path
from apex56_integrity import sha,save,load
from apex63_release import input_file,screen_binding,specialist_contract,composition_review_contract,layer_composition_binding,fresh_layer_browser
from test_layer_gate_v43 import fixture
from pptx import Presentation
from pptx.util import Inches
from test_apex58 import pattern_fixture
from apex58_patterns import compile_deck
from apex_platform import symlink_or_simulated

class BoundGateTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  cls.t=tempfile.TemporaryDirectory();cls.root=Path(cls.t.name);cls.layer,cls.ppt,cls.html,cls.browser=fixture(cls.root)
  c=load(cls.layer);c['composition']=[{'slide':i,'art_windows':[{'x':0,'y':0,'w':1280,'h':720}]} for i in (1,2)];cls.comp=cls.root/'composition.json';save(cls.comp,c)
  from apex57_pipeline import render_pdf
  from apex56_visual_qa import scan
  cls.pdf=cls.root/'actual.pdf';render_pdf(cls.ppt,cls.pdf);v=scan(cls.pdf,cls.root/'screens');cls.art={'pptx':cls.ppt,'html':cls.html,'pdf':cls.pdf};cls.hashes={k:sha(p) for k,p in cls.art.items()};cls.v=v
  cls.actual_browser=fresh_layer_browser(cls.html,cls.root/'fresh.json',content_only=True)
 @classmethod
 def tearDownClass(cls):cls.t.cleanup()
 def test_fresh_layer_browser(self):self.assertEqual(self.actual_browser['status'],'CONTENT_LOAD_SCREEN_ONLY',self.actual_browser);self.assertFalse(self.actual_browser['file_direct_open']);self.assertEqual(self.actual_browser['html_sha256'],self.hashes['html']);self.assertTrue(self.actual_browser['focus_dim'])
 def test_actual_layer_and_composition_binding(self):self.assertEqual(layer_composition_binding(self.layer,self.comp,self.ppt,self.html)['slide_count'],2)
 def test_altered_comp_geometry(self):
  m=load(self.comp);m['slides'][0]['elements'][1]['x']+=1;f=self.root/'bad_comp.json';save(f,m);self.assertRaisesRegex(ValueError,'scene geometry/data mismatch',layer_composition_binding,self.layer,f,self.ppt,self.html)
 def test_altered_ppt_geometry(self):
  f=self.root/'shift.pptx';p=Presentation(self.ppt);p.slides[0].shapes[-1].left+=Inches(.25);p.save(f);self.assertRaisesRegex(ValueError,'actual PPTX geometry mismatch',layer_composition_binding,self.layer,self.comp,f,self.html)
 def test_added_shape(self):
  f=self.root/'extra.pptx';p=Presentation(self.ppt);p.slides[0].shapes.add_textbox(Inches(.3),Inches(.3),Inches(1),Inches(.5)).text='Extra';p.save(f);self.assertRaisesRegex(ValueError,'undeclared',layer_composition_binding,self.layer,self.comp,f,self.html)
 def test_changed_paint_order(self):
  f=self.root/'order.pptx';p=Presentation(self.ppt);sl=p.slides[0];first=sl.shapes[0]._element;first.getparent().append(first);p.save(f);self.assertRaisesRegex(ValueError,'paint/layer order',layer_composition_binding,self.layer,self.comp,f,self.html)
 def test_connector_geometry(self):
  from layered_scene_v43 import main
  m=load(self.layer);m['slides'][0]['elements'].append({'type':'line','id':'ln','x1':1,'y1':4,'x2':10,'y2':4,'color':'FFFFFF'});mf=self.root/'line-manifest.json';save(mf,m);m['composition']=[{'slide':i,'art_windows':[{'x':0,'y':0,'w':1280,'h':720}]} for i in (1,2)];cf=self.root/'line-comp.json';save(cf,m);pf=self.root/'line.pptx';hf=self.root/'line.html';main(mf,pf,hf);layer_composition_binding(mf,cf,pf,hf);p=Presentation(pf);p.slides[0].shapes[-1].end_x=Inches(9);p.save(pf);self.assertRaisesRegex(ValueError,'line geometry mismatch',layer_composition_binding,mf,cf,pf,hf)
 def test_changed_html_scene(self):
  f=self.root/'bad.html';f.write_text(self.html.read_text().replace('Editable synthetic B 1','Incorrect synthetic B 1'));self.assertRaisesRegex(ValueError,'actual HTML scene differs',layer_composition_binding,self.layer,self.comp,self.ppt,f)
 def test_screen_rejects_content_only(self):
  s={'artifacts':self.hashes,'errors':[],'visual':self.v,'browser':self.actual_browser};self.assertRaisesRegex(ValueError,'actual direct browser',screen_binding,s,self.art,self.root)
 def test_explicit_specialist_pass(self):
  r={'artifact_hashes':self.hashes,'semantic_review':'FAIL','office_editability_review':'PASS','visual_review':'PASS','pages':[{'slide':p['slide'],'render_sha256':p['sha256']} for p in self.v['pages']]};self.assertRaisesRegex(ValueError,'semantic_review',specialist_contract,r,self.hashes,[p['sha256'] for p in self.v['pages']]);r['semantic_review']='PASS';specialist_contract(r,self.hashes,[p['sha256'] for p in self.v['pages']]);r['pages'][0]['render_sha256']='x';self.assertRaises(ValueError,specialist_contract,r,self.hashes,[p['sha256'] for p in self.v['pages']])
 def test_composition_review_bound(self):
  r={k:'PASS' for k in ('reference_comparison','all_slide_full_size_review','independent_visual_review','core_candidate_comparison','post_fix_full_render')};r.update(artifact_hashes=self.hashes,render_sha256s=[p['sha256'] for p in self.v['pages']]);composition_review_contract(r,self.hashes,r['render_sha256s']);self.assertRaises(ValueError,composition_review_contract,r,self.hashes,['wrong'])
 def test_path_symlink(self):
  f=self.root/'symlink.json'
  with symlink_or_simulated(f,self.layer):
   self.assertRaises(ValueError,input_file,self.root,f.name)
 def test_absolute_path(self):self.assertRaises(ValueError,input_file,self.root,str(self.layer))
 def test_reference_path_escape(self):self.assertRaises(ValueError,input_file,self.root,'../secret')

class SemanticLayoutTests(unittest.TestCase):
 def scene(self,pid):return compile_deck({'schema':'apex-pattern-brief-v1','slides':[pattern_fixture(pid)]},Path('.'))['slides'][0]
 def test_return_loop_has_native_directed_edges(self):
  s=self.scene('P18');m={x['id']:x.get('text') for x in s['elements']};edges={(m[x['from']],m[x['to']],x['directed']) for x in s['elements'] if x['type']=='connector'};self.assertIn(('항목 3','보완 후 재검토',True),edges);self.assertIn(('보완 후 재검토','항목 1',True),edges)
 def test_traceability_preserves_item_ids(self):
  s=self.scene('P57');texts=[e.get('text') for e in s['elements']];self.assertTrue(all(t in texts for t in ('1','2','3','항목 1','항목 2','항목 3')))
 def test_raci_responsibility_data(self):
  s=self.scene('P54');self.assertEqual(sorted(e['text'] for e in s['elements'] if e['type']=='ellipse'),['A','A','R','R'])
 def test_matrix_values_preserved(self):
  from collections import Counter
  for pid in ('P10','P43','P47','P54'):
   p=pattern_fixture(pid);s=self.scene(pid);expected=p['headers']+[v for row in p['rows'] for v in row['cells'] if v];self.assertFalse(Counter(expected)-Counter(e.get('text') for e in s['elements']),pid)
 def test_graph_edges_not_inferred(self):
  for pid in ('P04','P14','P24','P27','P44'):
   s=self.scene(pid);m={e['id']:e.get('text') for e in s['elements']};self.assertEqual([(m[e['from']],m[e['to']],e['directed']) for e in s['elements'] if e['type']=='connector'],[('항목 1','항목 2',True),('항목 1','항목 3',True)],pid)


class ActualJointGateFixture(unittest.TestCase):
 """One actual 3-page layered fixture, same artifacts for all five gate executables.
 Synthetic provider and specialist records exercise branch logic only, not live acceptance.
 """
 def test_actual_joint_gate_fixture(self):
  from apex57_pipeline import render_pdf,run_gate
  from release_gate_v41 import BASE_CHECKS,HTML_CHECKS
  from apex56_visual_qa import scan
  import fitz
  with tempfile.TemporaryDirectory() as td:
   root=Path(td);layer,ppt,html,_=fixture(root,n=3);pdf=root/'actual.pdf';render_pdf(ppt,pdf);visual=scan(pdf,root/'screens');self.assertEqual(len(visual['pages']),3)
   def a(f):return {'path':Path(f).relative_to(root).as_posix(),'sha256':sha(f)}
   hashes={k:sha(f) for k,f in {'pptx':ppt,'html':html,'pdf':pdf}.items()};art={k:a(f) for k,f in {'pptx':ppt,'html':html,'pdf':pdf}.items()}
   comp=load(layer);comp['composition']=[{'slide':i,'pattern':'synthetic-fixture','art_windows':[{'x':0,'y':0,'w':1280,'h':720}]} for i in (1,2,3)];compf=root/'comp.json';save(compf,comp);self.assertEqual(layer_composition_binding(layer,compf,ppt,html)['slide_count'],3)
   fresh=root/'actual-browser.json';browser=fresh_layer_browser(html,fresh,content_only=True);self.assertEqual(browser['status'],'CONTENT_LOAD_SCREEN_ONLY',browser)
   review=root/'synthetic-review.json';save(review,{**{k:'PASS' for k in ('reference_comparison','all_slide_full_size_review','independent_visual_review','core_candidate_comparison','post_fix_full_render')},'artifact_hashes':hashes,'render_sha256s':[x['sha256'] for x in visual['pages']],'fixture_only':True})
   for role in ('trace','design_plan','qa_report'):
    f=root/(role+'.json');save(f,{'fixture_only':True,'role':role,'hashes':hashes});art[role]=a(f)
   # Three actually rendered candidate geometries, same content; no claim of independent visual review.
   candidates=[]
   for i in range(3):
    p=Presentation(ppt);sh=p.slides[0].shapes[-1];sh.top+=Inches(.15*i);q=root/f'candidate{i}.pptx';p.save(q);r=root/f'candidate{i}.pdf';render_pdf(q,r);f=root/f'candidate{i}.png'
    with fitz.open(r) as d:d[0].get_pixmap().save(f)
    candidates.append({'render':a(f),'layout_signature':'synthetic-'+str(i),'review':'SYNTHETIC FIXTURE ONLY','selected':i==0})
   release={'schema':'apex-release-v4.1','scope':{'bid_win':False,'template_lock':False,'html':True,'aspect_ratio':16/9,'basis':'synthetic structural test only'},'artifacts':art,'slide_count':3,'core_slides':[1],'candidates':{'1':candidates},'checks':{k:{'status':'PASS','method':'synthetic branch fixture only','evidence':a(fresh),'final_hashes':hashes} for k in BASE_CHECKS|HTML_CHECKS},'defects':[],'full_bleed_asset_exceptions':[1,2,3]}
   image_assets=[]
   for i in range(3):
    f=root/f'fixture{i}.png';info={**a(f),'pixels':[1280,720]};image_assets.append({'asset_id':f'fixture{i}','generation_id':'SYNTHETIC-NOT-LIVE','tool':'PIL TEST FIXTURE','requested_model':'gpt-image-2.5-sunburst','verified_model':'gpt-image-2.5-sunburst','model_evidence':'SYNTHETIC BRANCH TEST ONLY','original':info,'derived':info,'slides':[i+1],'visual_review':'PASS','review_evidence':'SYNTHETIC BRANCH TEST ONLY','role':'fixture','transformation':'none'})
   image={'schema':'apex-image-v4.2','pptx':art['pptx'],'html':art['html'],'html_required':True,'image_core_slides':[1,2,3],'assets':image_assets}
   semantic={'slide_count':3,'slides':[{'slide':i,'source':'synthetic','layout':'synthetic','claim':'synthetic','visual_anchor':'synthetic','fit_flags':[]} for i in (1,2,3)],'artifacts':{k:art[k] for k in hashes},'checks':{k:'PASS' for k in ('source_trace_review','semantic_relationship_review','image_label_anchor_review','independent_full_render_review','core_candidate_comparison','browser_execution','all_prior_gates')},'fixture_only':True}
   files={}
   for k,m in [('release',release),('images',image),('semantic',semantic)]:files[k]=root/(k+'.json');save(files[k],m)
   calls=[('release_gate_v41.py',[files['release']],{'RELEASE_ELIGIBLE'}),('image_gate_v42.py',[files['images']],{'RELEASE_ELIGIBLE'}),('layer_gate_v43.py',[layer,'--pptx',ppt,'--html',html,'--browser',fresh],{'STRUCTURE_PASS'}),('composition_gate_v50.py',[compf,'--review',review],{'RELEASE_ELIGIBLE'}),('semantic_gate_v51.py',[files['semantic']],{'RELEASE_ELIGIBLE'})]
   for j,(script,args,accepted) in enumerate(calls):
    result=root/f'gate{j}.json';r=run_gate(script,[*args,'--output',result],result,accepted);self.assertTrue(r['pass'],r)
   # Strict RC4 acceptance must reject this actual content-only browser and never release fixtures.
   screen={'artifacts':hashes,'errors':[],'visual':visual,'browser':browser};self.assertRaisesRegex(ValueError,'actual direct browser',screen_binding,screen,{'pptx':ppt,'html':html,'pdf':pdf},root)

if __name__=='__main__':unittest.main(verbosity=2)
