import copy, tempfile, unittest, zipfile
from pathlib import Path
from lxml import etree as E
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from PIL import Image
from apex71_locked_text import inventory,edit,verify,render_review,parse,NS
from apex56_integrity import sha

def fixture(root):
    root=Path(root);p=Presentation();p.slide_width=Inches(13.3333);p.slide_height=Inches(7.5)
    # Real inherited picture on master, editable grouped shape, native table and chart.
    img=root/'logo.png';Image.new('RGB',(150,40),'#145D78').save(img)
    m=p.slide_masters[0];part,rid=m.part.get_or_add_image_part(str(img));m.shapes._spTree.add_pic(m.shapes._next_shape_id,"Inherited logo",part.desc,rid,Inches(11),Inches(.2),Inches(1.5),Inches(.4))
    s=p.slides.add_slide(p.slide_layouts[6]);s.shapes.add_textbox(Inches(.6),Inches(.5),Inches(8),Inches(.6)).text='Fixed header';g=s.shapes.add_group_shape();x=g.shapes.add_textbox(Inches(.7),Inches(1.3),Inches(4),Inches(.7));x.text='Approved draft';x.text_frame.paragraphs[0].runs[0].font.size=Pt(20)
    table=s.shapes.add_table(2,2,Inches(.7),Inches(2.3),Inches(5),Inches(1.3)).table;table.cell(0,0).text='Fixed table';table.cell(1,0).text='Approved table draft';table.cell(1,1).text='100';
    d=CategoryChartData();d.categories=['A','B'];d.add_series('Approved unchanged data',[5,10]);s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(6),Inches(2),Inches(6),Inches(4),d)
    s2=p.slides.add_slide(p.slide_layouts[6]);s2.shapes.add_textbox(Inches(1),Inches(1),Inches(8),Inches(1)).text='Unchanged slide';f=root/'original.pptx';p.save(f);return f

def plan_for(source,old,new):
    r=inventory(source);rows=[]
    for a,b in zip(old,new):
        matched=[x for x in r['slots'] if x['old']==a];assert len(matched)==1,(a,len(matched));rows.append({**matched[0],'new':b})
    return {'schema':'apex-locked-text-plan-v1','source_sha256':r['source_sha256'],'template_lock':True,'replacements':rows}

def mutate(src,dst,part,fn):
    with zipfile.ZipFile(src) as z,zipfile.ZipFile(dst,'w') as w:
        for i in z.infolist():w.writestr(i,fn(z.read(i)) if i.filename==part else z.read(i))

class LockedText(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.t=tempfile.TemporaryDirectory();cls.root=Path(cls.t.name);cls.src=fixture(cls.root);cls.plan=plan_for(cls.src,['Approved draft','Approved table draft'],['Approved final','Approved table final']);cls.out=cls.root/'edited.pptx';cls.result=edit(cls.src,cls.plan,cls.out)
    @classmethod
    def tearDownClass(cls):cls.t.cleanup()
    def test_exact_package(self):self.assertEqual(verify(self.src,self.out,self.plan)['edit_count'],2);self.assertGreater(self.result['protected_part_count'],30)
    def test_group_and_table(self):
        p=Presentation(self.out);self.assertEqual(p.slides[0].shapes[1].shapes[0].text,'Approved final');self.assertEqual(p.slides[0].shapes[2].table.cell(1,0).text,'Approved table final');self.assertEqual(p.slides[0].shapes[2].table.cell(1,1).text,'100')
    def test_original_unchanged(self):self.assertEqual(sha(self.src),self.plan['source_sha256'])
    def test_source_hash(self):p=copy.deepcopy(self.plan);p['source_sha256']='0'*64;self.assertRaisesRegex(ValueError,'source hash',verify,self.src,self.out,p)
    def test_duplicate_allowlist(self):p=copy.deepcopy(self.plan);p['replacements']*=2;self.assertRaisesRegex(ValueError,'duplicate',verify,self.src,self.out,p)
    def test_wrong_shape(self):p=copy.deepcopy(self.plan);p['replacements'][0]['shape_id']=9999;self.assertRaisesRegex(ValueError,'not found',verify,self.src,self.out,p)
    def test_stale_run(self):p=copy.deepcopy(self.plan);p['replacements'][0]['old']='wrong';self.assertRaisesRegex(ValueError,'stale',verify,self.src,self.out,p)
    def test_no_overwrite(self):self.assertRaises(ValueError,edit,self.src,self.plan,self.out);self.assertRaises(ValueError,edit,self.src,self.plan,self.src)
    def test_no_unapproved_text(self):
        f=self.root/'text-mutation.pptx';mutate(self.out,f,'ppt/slides/slide1.xml',lambda b:b.replace(b'Fixed header',b'Changed header'));self.assertRaisesRegex(ValueError,'unapproved XML',verify,self.src,f,self.plan)
    def test_no_unapproved_layout(self):
        f=self.root/'layout-mutation.pptx';mutate(self.out,f,'ppt/slides/slide1.xml',lambda b:b.replace(b'x="548640"',b'x="548641"',1));self.assertRaisesRegex(ValueError,'unapproved XML',verify,self.src,f,self.plan)
    def test_inherited_logo_mutation(self):
        f=self.root/'logo-mutation.pptx';mutate(self.out,f,'ppt/media/image1.png',lambda b:b+b'changed');self.assertRaisesRegex(ValueError,'protected part changed',verify,self.src,f,self.plan)
    def test_master_relationship_mutation(self):
        f=self.root/'rel-mutation.pptx';mutate(self.out,f,'ppt/slideMasters/_rels/slideMaster1.xml.rels',lambda b:b+b'\n');self.assertRaisesRegex(ValueError,'protected part changed',verify,self.src,f,self.plan)
    def test_workbook_mutation(self):
        import io
        f=self.root/'chart-workbook-mutation.pptx';
        def replace(b):
            out=io.BytesIO()
            with zipfile.ZipFile(io.BytesIO(b)) as z,zipfile.ZipFile(out,'w') as w:
                for i in z.infolist():w.writestr(i,z.read(i)+ (b'\n' if i.filename=='xl/worksheets/sheet1.xml' else b''))
            return out.getvalue()
        with zipfile.ZipFile(self.out) as z:n=next(n for n in z.namelist() if n.endswith('.xlsx'))
        mutate(self.out,f,n,replace);self.assertRaisesRegex(ValueError,'protected part changed',verify,self.src,f,self.plan)
    def test_new_part(self):
        f=self.root/'extra.pptx';f.write_bytes(self.out.read_bytes());
        with zipfile.ZipFile(f,'a') as z:z.writestr('ppt/extra.xml','<x/>')
        self.assertRaisesRegex(ValueError,'inventory changed',verify,self.src,f,self.plan)
    def test_forbidden_dot(self):p=copy.deepcopy(self.plan);p['replacements'][0]['new']='A·B';self.assertRaises(ValueError,verify,self.src,self.out,p)
    def test_inactive_template_lock(self):p=copy.deepcopy(self.plan);p['template_lock']=False;self.assertRaises(ValueError,verify,self.src,self.out,p)
    def test_real_render(self):
        r=render_review(self.src,self.out,self.plan);self.assertEqual(r['status'],'LOCKED_TEXT_RENDER_REVIEW_ONLY',r['errors']);self.assertEqual(r['unmodified_pages'],1);self.assertEqual(r['unmodified_pages_identical'],1);self.assertFalse(r['pages'][0]['identical']);self.assertFalse(r['pages'][0]['missing_text_count'])

class CurrentRegister(unittest.TestCase):
    def test_current_register_all_ids(self):
        from apex64_acceptance import REQUIRED_RC12, REQUIRED_V61, REQUIRED_V70, CURRENT_VERSION, CURRENT_SCHEMA, validate
        v60_ver, v60_schema = '6.0.0', 'apex-v6-acceptance-register-v9'
        r={'version':v60_ver,'schema':v60_schema,'items':[dict(id=x,state='PARTIAL',scope='scope',requirement='r',acceptance='a',observed='o',remaining='r',evidence=[]) for x in sorted(REQUIRED_RC12)]}
        self.assertFalse(validate(r,Path('.'),v60_ver)['errors']);r['items'].pop();self.assertTrue(validate(r,Path('.'),v60_ver)['errors'])
        v61_ver, v61_schema = '6.1.0', 'apex-v6-acceptance-register-v10'
        r61={'version':v61_ver,'schema':v61_schema,'items':[dict(id=x,state='PARTIAL',scope='scope',requirement='r',acceptance='a',observed='o',remaining='r',evidence=[]) for x in sorted(REQUIRED_V61)]}
        self.assertFalse(validate(r61,Path('.'),v61_ver)['errors']);r61['items'].pop();self.assertTrue(validate(r61,Path('.'),v61_ver)['errors'])
        r70={'version':CURRENT_VERSION,'schema':CURRENT_SCHEMA,'items':[dict(id=x,state='PARTIAL',scope='scope',requirement='r',acceptance='a',observed='o',remaining='r',evidence=[]) for x in sorted(REQUIRED_V70)]}
        self.assertFalse(validate(r70,Path('.'),CURRENT_VERSION)['errors']);r70['items'].pop();self.assertTrue(validate(r70,Path('.'),CURRENT_VERSION)['errors'])
class DependencyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from apex71_dependencies import capture
        cls.root=Path(__file__).resolve().parent.parent;cls.actual=capture(cls.root)
    def test_real_local_dependencies(self):
        self.assertEqual(self.actual['status'],'LOCAL_DEPENDENCY_METADATA_PASS_ONLY',self.actual['errors']);self.assertIn('python-pptx',self.actual['distributions']);self.assertIn('playwright',self.actual['distributions']);self.assertEqual(len(self.actual['vendored']),7);self.assertFalse(self.actual['release_eligible'])
    def test_compare_exact(self):
        from apex71_dependencies import compare
        self.assertEqual(compare(self.actual,copy.deepcopy(self.actual))['status'],'DEPENDENCY_LEDGER_MATCH_ONLY')
    def test_changed_version_blocks(self):
        from apex71_dependencies import compare
        x=copy.deepcopy(self.actual);x['distributions']['python-pptx']['version']='0.0.0';self.assertEqual(compare(self.actual,x)['status'],'BLOCKED')
    def test_changed_asset_blocks(self):
        from apex71_dependencies import compare
        x=copy.deepcopy(self.actual);x['vendored'][0]['asset']['sha256']='0'*64;self.assertEqual(compare(self.actual,x)['status'],'BLOCKED')
    def test_missing_dependency(self):
        from apex71_dependencies import capture
        with tempfile.TemporaryDirectory() as t:
            r=Path(t);(r/'scripts').mkdir();(r/'scripts'/'fixture.py').write_text('import apex_nonexistent_fixture_package\n');x=capture(r);self.assertEqual(x['status'],'BLOCKED');self.assertTrue(any('unresolved or ambiguous import apex_nonexistent' in e for e in x['errors']))
    def test_actual_missing_vendor(self):
        from apex71_dependencies import capture
        with tempfile.TemporaryDirectory() as t:
            r=Path(t);(r/'scripts').mkdir();x=capture(r);self.assertEqual(x['status'],'BLOCKED');self.assertTrue(any('d3.v3.min.js' in e for e in x['errors']))
class SlideCountTests(unittest.TestCase):
    def test_scene_beyond_500(self):
        from apex56_scene import validate_scene
        scene={'schema':'apex-scene-v1','canvas':[1280,720],'font':'Pretendard','assets':{},'slides':[]}
        for i in range(501):
            scene['slides'].append({'id':f'S{i}','message':'Title','source_ids':['SRC'],'elements':[{'id':'text','type':'text','layer':'information','box':[50,50,900,100],'text':'Title','size':24,'source_ids':['SRC']}]})
        with tempfile.TemporaryDirectory() as t:validate_scene(scene,Path(t))
    def test_patterns_beyond_150(self):
        from apex58_patterns import compile_deck
        from test_apex58 import pattern_fixture,CATALOG
        slides=[]
        for i in range(151):
            r=pattern_fixture(next(iter(CATALOG)));r['id']=f'S{i}';slides.append(r)
        with tempfile.TemporaryDirectory() as t:self.assertEqual(len(compile_deck({'schema':'apex-pattern-brief-v1','slides':slides},Path(t))['slides']),151)
    def test_explicit_and_paginated_beyond_150(self):
        from apex61_workflow import plan_explicit
        from apex68_pagination import paginate
        inv={'blockers':[],'units':[]};plan={'slides':[],'trace':[]}
        for i in range(151):
            k=f'S{i}';title=f'Title {i}';inv['units'].append({'id':k,'text':title,'review_required':False});plan['slides'].append({'id':f'P{i}','title':title,'title_source_id':k,'body':[{'source_id':k,'text':title}]});plan['trace'].append({'source_id':k,'status':'direct','slides':[i+1]})
        p=plan_explicit(inv,plan);new,proof=paginate(inv,p,lambda s:True)
        self.assertEqual(new,p);self.assertEqual(proof['pages'],151)
    def test_empty_scene_still_rejected(self):
        from apex56_scene import validate_scene
        with tempfile.TemporaryDirectory() as t:self.assertRaises(ValueError,validate_scene,{'schema':'apex-scene-v1','canvas':[1280,720],'font':'Pretendard','assets':{},'slides':[]},Path(t))

if __name__=='__main__':unittest.main()
