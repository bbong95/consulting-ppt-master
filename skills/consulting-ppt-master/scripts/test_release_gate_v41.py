#!/usr/bin/env python3
"""Synthetic fixtures for release gate branches; NOT project QA."""
import copy, tempfile, unittest
from pathlib import Path
from release_gate_v41 import gate,sha,BASE_CHECKS,BID_CHECKS,HTML_CHECKS,LOCK_CHECKS
import fitz
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
class GateTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup); self.root=Path(self.tmp.name)
        logo=self.root/'logo.png'; Image.new('RGB',(200,100),'blue').save(logo)
        p=Presentation(); p.slide_width=Inches(16);p.slide_height=Inches(9); s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_textbox(Inches(1),Inches(1),Inches(8),Inches(1)).text='Synthetic editable evidence';s.shapes.add_picture(str(logo),Inches(1),Inches(7),width=Inches(2),height=Inches(1));p.save(self.root/'source.pptx');p.save(self.root/'out.pptx')
        d=fitz.open();d.new_page(width=1600,height=900).insert_text((100,100),'Synthetic QA fixture');d.save(self.root/'out.pdf');d.close()
        for r in ['trace','design_plan','qa_report','qa_notes','evidence']:(self.root/(r+'.txt')).write_text('Synthetic fixture '+r)
        (self.root/'out.html').write_text('<html><svg><text>fixture</text></svg><script>var d3={};</script></html>')
        for i,c in enumerate(['red','green','blue']):Image.new('RGB',(100,50),c).save(self.root/f'candidate{i}.png')
        art={k:self.a(v) for k,v in {'pptx':'out.pptx','pdf':'out.pdf','html':'out.html',**{x:x+'.txt' for x in ['trace','design_plan','qa_report','qa_notes']}}.items()}
        hashes={k:art[k]['sha256'] for k in ('pptx','pdf','html')}
        self.m={'schema':'apex-release-v4.1','scope':{'bid_win':True,'template_lock':True,'html':True,'aspect_ratio':16/9,'basis':'synthetic test'},'artifacts':art,'slide_count':1,'core_slides':[1],'candidates':{'1':[{'render':self.a(f'candidate{i}.png'),'layout_signature':str(i),'review':'synthetic test','selected':i==0} for i in range(3)]},'checks':{k:{'status':'PASS','method':'synthetic fixture','evidence':self.a('evidence.txt'),'final_hashes':hashes} for k in BASE_CHECKS|BID_CHECKS|HTML_CHECKS|LOCK_CHECKS},'defects':[],'bid':{'duration_seconds':60,'reserve_fraction':.1,'slide_seconds':[45],'evaluation_items':[{'id':'E1','weight':100,'message':'fixture','source':'fixture','slides':[1]}],'evaluation_total':100,'detail_appendix_slides':0},'template':{'sources':[self.a('source.pptx')],'master_policy':'exact','protected_pictures':[{'template_index':0,'source_slide':1,'source_picture_index':0,'target_slide':1,'expected_count':1}]}}
    def a(self,n): return {'path':n,'sha256':sha(self.root/n)}
    def run_gate(self,reason=None):
        r=gate(self.m,self.root)
        if reason:self.assertEqual(r['verdict'],'BLOCKED');self.assertTrue(any(reason in x for x in r['errors']),r)
        else:self.assertEqual(r['verdict'],'RELEASE_ELIGIBLE',r)
    def test_positive_fixture(self):self.run_gate()
    def test_unknown_motion(self):self.m['checks']['browser_execution']['status']='UNKNOWN';self.run_gate('browser_execution: not PASS')
    def test_missing_check(self):del self.m['checks']['full_render_review'];self.run_gate('full_render_review: not PASS')
    def test_stale_hash(self):self.m['checks']['logic_review']['final_hashes']={};self.run_gate('stale/missing')
    def test_bad_artifact(self):self.m['artifacts']['pptx']['sha256']='0'*64;self.run_gate('hash mismatch')
    def test_time(self):self.m['bid']['slide_seconds']=[60];self.run_gate('over time')
    def test_appendix(self):self.m['bid']['detail_appendix_slides']=1;self.run_gate('detail appendix')
    def test_candidate_count(self):self.m['candidates']['1'].pop();self.run_gate('<3 rendered')
    def test_candidate_duplicates(self):self.m['candidates']['1'][1]['render']=self.m['candidates']['1'][0]['render'];self.run_gate('candidate duplicate')
    def test_candidate_layout(self):self.m['candidates']['1'][1]['layout_signature']='0';self.run_gate('candidate duplicate')
    def test_unclosed_defect(self):self.m['defects']=[{'id':'D1','state':'OPEN'}];self.run_gate('unclosed')
    def test_eval(self):self.m['bid']['evaluation_total']=90;self.run_gate('weights total')
    def test_distortion(self):
        p=Presentation(self.root/'out.pptx');p.slides[0].shapes[1].width=Inches(3);p.save(self.root/'out.pptx');self.m['artifacts']['pptx']=self.a('out.pptx');self.run_gate('picture ratio changed')
    def test_external(self):
        (self.root/'out.html').write_text('<svg></svg><script src="https://example.org/d3.js"></script>');self.m['artifacts']['html']=self.a('out.html');self.run_gate('HTML external')
    def test_pdf_page_count(self):self.m['slide_count']=2;self.run_gate('slide count mismatch')
    def test_no_reflow_auth(self):self.m['template']['master_policy']='authorized_reflow';self.run_gate('reflow authorization missing')
if __name__=='__main__':unittest.main(verbosity=2)
