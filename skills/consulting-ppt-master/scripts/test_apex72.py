"""Actual PDF and OOXML fixtures, object inventory, read-only safety, trace coverage."""
import copy, io, json, tempfile, unittest, zipfile
from pathlib import Path
import fitz
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from docx import Document
from openpyxl import Workbook
from apex72_source_objects import inspect_file, resolve_target
from apex56_integrity import inventory, sha, trace_check
from apex64_source_diff import compare


def pdf_fixture(p, value='42'):
    buf=io.BytesIO();Image.new('RGB',(60,40),'#336699').save(buf,format='PNG')
    with fitz.open() as d:
        page=d.new_page(width=600,height=400)
        for x in (50,220,390):page.draw_line((x,50),(x,150),color=(0,0,0))
        for y in (50,100,150):page.draw_line((50,y),(390,y),color=(0,0,0))
        for pos,t in [((65,80),'Item'),((235,80),'Value'),((65,130),'Capacity'),((235,130),value)]:page.insert_text(pos,t,fontsize=14)
        ref=page.insert_image(fitz.Rect(50,180,170,260),stream=buf.getvalue());page.insert_image(fitz.Rect(200,180,320,260),xref=ref)
        a=page.add_text_annot((430,50),'review');a.update()
        page2=d.new_page(width=600,height=400);page2.insert_text((50,50),'Second page');page2.insert_image(fitz.Rect(50,80,170,160),xref=ref)
        d.embfile_add('opaque.txt',b'not executed',filename='opaque.txt');d.save(p)


def ppt_fixture(p):
    prs=Presentation();s=prs.slides.add_slide(prs.slide_layouts[6]);buf=io.BytesIO();Image.new('RGB',(32,32),'#336699').save(buf,format='PNG');buf.seek(0)
    s.shapes.add_picture(buf,Inches(1),Inches(1),Inches(1),Inches(1));c=CategoryChartData();c.categories=['A','B'];c.add_series('Capacity',[10,42]);s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(3),Inches(1),Inches(5),Inches(4),c)
    sh=s.shapes.add_textbox(Inches(1),Inches(3),Inches(2),Inches(1));run=sh.text_frame.paragraphs[0].add_run();run.text='source link';run.hyperlink.address='https://example.invalid/private';prs.save(p)

class SourceObjects(unittest.TestCase):
    def setUp(self):self.t=tempfile.TemporaryDirectory();self.root=Path(self.t.name)
    def tearDown(self):self.t.cleanup()
    def test_pdf_table_actual_values_and_geometry(self):
        p=self.root/'a.pdf';pdf_fixture(p);before=sha(p);r=inspect_file(p);t=next(u for u in r['units'] if u['kind']=='pdf_table_candidate');self.assertEqual([[c['text'] for c in row] for row in t['details']['rows']],[['Item','Value'],['Capacity','42']]);self.assertEqual(t['details']['row_count'],2);self.assertTrue(all(c['bbox'] for row in t['details']['rows'] for c in row));self.assertTrue(t['review_required']);self.assertEqual(sha(p),before)
    def test_pdf_image_resource_reuse_not_occurrence_count(self):
        p=self.root/'a.pdf';pdf_fixture(p);r=inspect_file(p);self.assertEqual(r['counts']['pdf_image_occurrence'],3);self.assertEqual(r['counts']['pdf_image_resource'],3);refs=[u['details']['image']['raw_stream_sha256'] for u in r['units'] if u['kind']=='pdf_image_resource'];self.assertEqual(len(set(refs)),1);self.assertEqual(r['unique_image_stream_xrefs'],1);self.assertEqual(r['counts']['pdf_attachment'],1);self.assertEqual(r['counts']['pdf_annotation'],1)
    def test_pdf_inventory_requires_object_disposition(self):
        p=self.root/'a.pdf';pdf_fixture(p);r=inventory(self.root,[p.name]);self.assertFalse(r['blockers']);self.assertEqual(len(r['object_ledgers']),1);trace=[{'source_id':u['id'],'status':'reference','slides':[],'reason':'review','review_evidence':'fixture review record'} for u in r['units']];self.assertFalse(trace_check(r,trace,1)['errors']);idx=next(i for i,u in enumerate(r['units']) if u['kind']=='pdf_table_candidate');trace.pop(idx);self.assertTrue(trace_check(r,trace,1)['errors'])
    def test_pdf_table_change_detected(self):
        a,b=self.root/'a.pdf',self.root/'b.pdf';pdf_fixture(a);pdf_fixture(b,'43');r=compare(self.root,a.name,b.name);row=next(x for x in r['rows'] if x['kind']=='pdf_table_candidate');self.assertEqual(row['state'],'CHANGED');self.assertTrue(row['numeric_change']);self.assertTrue(row['requires_visual_review'])
    def test_pdf_protected(self):
        p=self.root/'locked.pdf'
        with fitz.open() as d:d.new_page();d.save(p,encryption=fitz.PDF_ENCRYPT_AES_256,owner_pw='owner',user_pw='reader')
        self.assertTrue(inventory(self.root,[p.name])['blockers'])
    def test_pptx_media_chart_workbook_relationships(self):
        p=self.root/'a.pptx';ppt_fixture(p);before=sha(p);r=inspect_file(p);self.assertEqual(r['counts']['office_media'],1);self.assertEqual(r['counts']['office_chart'],1);self.assertEqual(r['counts']['office_embedded'],1);self.assertTrue(any(u['kind']=='office_workbook_cell' and u['details']['literal_value']=='42' for u in r['units']));self.assertEqual(len(r['packages']),2);e=next(u for u in r['units'] if u['kind']=='office_embedded');self.assertTrue(e['details']['nested_zip']);self.assertTrue(any('charts/' in x['owner'] for x in e['details']['relationships']));self.assertTrue(any(u['details'].get('resolution')=='EXTERNAL_NOT_FOLLOWED' for u in r['units']));self.assertEqual(sha(p),before)
    def test_pptx_relationship_ledger_in_common_inventory(self):
        p=self.root/'a.pptx';ppt_fixture(p);r=inventory(self.root,[p.name]);self.assertFalse(r['blockers']);self.assertTrue(any(u['kind']=='embedded' for u in r['units']));self.assertTrue(any(u['kind']=='office_embedded' for u in r['units']));self.assertEqual(len(r['units']),len({u['id'] for u in r['units']}))
    def test_docx_media(self):
        p=self.root/'a.docx';d=Document();buf=io.BytesIO();Image.new('RGB',(32,32),'white').save(buf,format='PNG');buf.seek(0);d.add_picture(buf);d.save(p);r=inspect_file(p);self.assertEqual(r['counts']['office_media'],1);self.assertTrue(next(u for u in r['units'] if u['kind']=='office_media')['details']['relationships'])
    def test_xlsx_formula_not_evaluated(self):
        p=self.root/'a.xlsx';w=Workbook();w.active['A1']='=1+2';w.save(p);r=inventory(self.root,[p.name]);self.assertFalse(r['blockers']);u=next(u for u in r['units'] if u['kind']=='formula');self.assertEqual(u['text'],'=1+2');self.assertTrue(u['review_required'])
    def test_nested_workbook_formula_and_zero(self):
        p=self.root/'a.pptx';w=Workbook();ws=w.active;ws['A1']='=2+3';ws['B1']=0;ws['C1']='literal';hidden=w.create_sheet('hidden');hidden.sheet_state='hidden';hidden['A1']='secret fixture';buf=io.BytesIO();w.save(buf)
        with zipfile.ZipFile(p,'w') as z:z.writestr('ppt/embeddings/book.xlsx',buf.getvalue())
        r=inspect_file(p);cells={(u['details']['sheet'],u['details']['address']):u for u in r['units'] if u['kind']=='office_workbook_cell'}
        a=cells[('Sheet','A1')];self.assertEqual(a['text'],'=2+3');self.assertFalse(a['details']['formula_evaluated']);self.assertEqual(cells[('Sheet','B1')]['text'],'0');self.assertEqual(cells[('Sheet','C1')]['text'],'literal');self.assertEqual(cells[('hidden','A1')]['details']['sheet_state'],'hidden')
    def test_nested_workbook_cell_mutation(self):
        for name,v in [('a.pptx',42),('b.pptx',43)]:
            w=Workbook();w.active['A1']=v;buf=io.BytesIO();w.save(buf)
            with zipfile.ZipFile(self.root/name,'w') as z:z.writestr('ppt/embeddings/book.xlsx',buf.getvalue())
        a=inspect_file(self.root/'a.pptx');b=inspect_file(self.root/'b.pptx');ua=next(u for u in a['units'] if u['kind']=='office_workbook_cell');ub=next(u for u in b['units'] if u['kind']=='office_workbook_cell');self.assertEqual(ua['locator'],ub['locator']);self.assertNotEqual(ua['text'],ub['text'])
    def test_chart_cache_exact_and_tampered_workbook(self):
        p=self.root/'a.pptx';ppt_fixture(p);r=inspect_file(p);checks=[u['details'] for u in r['units'] if u['kind']=='office_chart_cache_check'];self.assertEqual(len(checks),3);self.assertTrue(all(c['status']=='MATCH_EXPLICIT_CELLS_ONLY' for c in checks),checks)
        import openpyxl
        with zipfile.ZipFile(p) as z,zipfile.ZipFile(self.root/'bad.pptx','w') as w:
            for info in z.infolist():
                raw=z.read(info)
                if info.filename.endswith('.xlsx'):
                    book=openpyxl.load_workbook(io.BytesIO(raw));book.active['B3']=43;buf=io.BytesIO();book.save(buf);raw=buf.getvalue()
                w.writestr(info,raw)
        r=inspect_file(self.root/'bad.pptx');bad=[u['details'] for u in r['units'] if u['kind']=='office_chart_cache_check' and u['details']['status']=='MISMATCH'];self.assertEqual(len(bad),1);self.assertEqual(next(x['workbook'] for x in bad[0]['points'] if x['status']=='MISMATCH'),'43')
    def test_relationship_escape(self):
        for t in ('../../outside','%2e%2e/%2e%2e/out','file:///etc/passwd','https://example.com/x'):
            with self.subTest(t=t):self.assertRaises(ValueError,resolve_target,'ppt/slide.xml',t)
        self.assertEqual(resolve_target('ppt/slides/slide1.xml','../media/image1.png'),'ppt/media/image1.png')
    def test_active_opaque_no_execution(self):
        p=self.root/'a.xlsm'
        with zipfile.ZipFile(p,'w') as z:z.writestr('xl/vbaProject.bin',b'fake macro');z.writestr('[Content_Types].xml','<Types/>')
        r=inspect_file(p);self.assertEqual(r['counts']['office_active_opaque'],1);self.assertTrue(r['units'][0]['review_required'])
    def test_invalid_nested_zip_path_blocked(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,'w') as z:z.writestr('../outside','bad')
        p=self.root/'a.pptx'
        with zipfile.ZipFile(p,'w') as z:z.writestr('ppt/embeddings/a.xlsx',buf.getvalue())
        self.assertRaisesRegex(ValueError,'unsafe',inspect_file,p)
    def test_duplicate_relationship_blocked(self):
        p=self.root/'a.pptx'
        with zipfile.ZipFile(p,'w') as z:z.writestr('_rels/.rels','<Relationships><Relationship Id="x" Target="a.xml" Type="a"/><Relationship Id="x" Target="a.xml" Type="a"/></Relationships>');z.writestr('a.xml','<a/>')
        self.assertRaisesRegex(ValueError,'duplicate',inspect_file,p)
    def test_missing_relationship_not_silent(self):
        p=self.root/'a.pptx'
        with zipfile.ZipFile(p,'w') as z:z.writestr('_rels/.rels','<Relationships><Relationship Id="x" Target="a.xml" Type="a"/></Relationships>')
        r=inspect_file(p);self.assertEqual(r['units'][0]['details']['resolution'],'MISSING_PART');self.assertTrue(r['units'][0]['review_required'])

if __name__=='__main__':unittest.main(verbosity=2)
