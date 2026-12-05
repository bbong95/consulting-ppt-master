"""Bounded exact arithmetic on real XLSX packages and embedded workbook fixtures."""
import io,tempfile,unittest,zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import Workbook
from openpyxl.chart import BarChart,Reference
from apex72_source_objects import inspect_file
from apex56_integrity import inventory,sha
from apex73_formula_audit import Audit,Review,number,decimal_string

NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def cached_book(path, cells, caches=(), other=False, chart=False):
    w=Workbook();s=w.active;s.title='Input'
    for k,v in cells.items():s[k]=v
    if other:w.create_sheet('Other sheet')['A1']=8
    if chart:
        c=BarChart();c.add_data(Reference(s,min_col=1,min_row=1,max_row=2));s.add_chart(c,'D1')
    buf=io.BytesIO();w.save(buf)
    with zipfile.ZipFile(buf) as z,zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as out:
        for i in z.infolist():
            b=z.read(i)
            if i.filename=='xl/worksheets/sheet1.xml' and caches:
                root=ET.fromstring(b)
                for c in root.iter(NS+'c'):
                    if c.get('r') in caches:
                        v=c.find(NS+'v')
                        if v is None:v=ET.SubElement(c,NS+'v')
                        v.text=str(caches[c.get('r')])
                b=ET.tostring(root,encoding='utf-8')
            out.writestr(i,b)

def records(p):return {u['details']['address']:u['details'] for u in inspect_file(p)['units'] if u['kind']=='office_formula_arithmetic_review'}

class FormulaAudit(unittest.TestCase):
    def setUp(self):self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name);self.p=self.root/'source.xlsx'
    def tearDown(self):self.tmp.cleanup()
    def test_root_formula_chain_and_exact_cache(self):
        cached_book(self.p,{'A1':4,'A2':8,'B1':'=SUM(A1:A2)','B2':'=B1/2+A1','B3':'=AVERAGE(A1:A2)'},{'B1':12,'B2':10,'B3':6});before=sha(self.p);r=records(self.p);self.assertEqual(r['B2']['calculated'],'10');self.assertEqual(r['B2']['status'],'MATCH_EXACT_SUBSET');self.assertEqual({d['address'] for d in r['B2']['dependencies']},{'B1','A1','A2'});self.assertEqual(r['B3']['calculated'],'6');self.assertEqual(sha(self.p),before)
    def test_stale_cache_detected(self):
        cached_book(self.p,{'A1':43,'A2':'=A1*2'},{'A2':84});r=records(self.p)['A2'];self.assertEqual((r['status'],r['calculated'],r['stored_cache']),('DIFFERENCE_REVIEW','86','84'))
    def test_missing_cache_not_promoted(self):
        cached_book(self.p,{'A1':'=1+2'});r=records(self.p)['A1'];self.assertEqual((r['status'],r['calculated']),('NO_STORED_CACHE_REVIEW','3'))
    def test_unsupported_operations_and_no_implicit_zero(self):
        cached_book(self.p,{'A1':'=1/3','A2':'=0.1+0.2','A3':'=NOW()','A4':'=B1+1','A5':'=1/0','A6':'=2^3','A7':'=1&2','A8':'=IF(1,2,3)','A9':'=SUM(B1:B2)','A10':'=A11+1','A11':'=A10+1','A12':'=1+2%','A13':'=1E1000','A14':'=1+TRUE','A15':'=SUM(A1:A1048576)'})
        r=records(self.p);self.assertEqual(len(r),15);self.assertTrue(all(x['status']=='REVIEW_REQUIRED' and x['calculated'] is None for x in r.values()),r);self.assertIn('circular',r['A10']['reason'])
    def test_cross_sheet_and_absolute_range(self):
        cached_book(self.p,{'A1':4,'A2':"='Other sheet'!$A$1+Input!$A$1"},{'A2':12},other=True);r=records(self.p)['A2'];self.assertEqual(r['status'],'MATCH_EXACT_SUBSET');self.assertEqual({(d['sheet'],d['address']) for d in r['dependencies']},{('Other sheet','A1'),('Input','A1')})
    def test_external_and_named_refs_not_followed(self):
        cached_book(self.p,{'A1':"='[external.xlsx]Sheet1'!A1",'A2':'=NamedRange+1','A3':'=SUM(Input:Sheet2!A1)'})
        self.assertTrue(all(x['status']=='REVIEW_REQUIRED' for x in records(self.p).values()))
    def test_fraction_and_aggregate(self):
        cached_book(self.p,{'A1':2,'A2':4,'B1':'=-(A1+A2)/4','B2':'=COUNT(A1:A2,6)','B3':'=MIN(A1:A2)','B4':'=MAX(A1:A2,8)'},{'B1':-1.5,'B2':3,'B3':2,'B4':8});r=records(self.p);self.assertTrue(all(x['status']=='MATCH_EXACT_SUBSET' for x in r.values()),r)
    def test_nested_formula_ledger(self):
        cached_book(self.p,{'A1':4,'A2':'=A1/2'},{'A2':2});p=self.root/'embedded.pptx'
        with zipfile.ZipFile(p,'w') as z:z.writestr('ppt/embeddings/data.xlsx',self.p.read_bytes())
        r=records(p)['A2'];self.assertEqual(r['package_path'],'ppt/embeddings/data.xlsx!/');self.assertEqual(r['status'],'MATCH_EXACT_SUBSET')
    def test_inventory_original_formula_and_review_separate(self):
        cached_book(self.p,{'A1':'=2+3'},{'A1':5});r=inventory(self.root,[self.p.name]);self.assertFalse(r['blockers']);self.assertEqual([u['text'] for u in r['units'] if u['kind']=='formula'],['=2+3']);a=[u for u in r['units'] if u['kind']=='office_formula_arithmetic_review'];self.assertEqual(len(a),1);self.assertTrue(a[0]['review_required']);self.assertEqual(a[0]['details']['calculated'],'5')
    def test_numeric_limits(self):
        for x in ('0.1','1E999','NaN','1e-300','1234567890123456'):
            with self.subTest(x=x):self.assertRaises(Review,number,x)
        self.assertEqual(decimal_string(number('1.25')),'1.25')
    def test_no_automatic_excel_equivalence(self):
        cached_book(self.p,{'A1':'=1/2'},{'A1':'0.500000000000001'});r=records(self.p)['A1'];self.assertEqual(r['status'],'REVIEW_REQUIRED');self.assertEqual(r['calculated'],'0.5')
    def test_native_root_chart_missing_cache_review(self):
        cached_book(self.p,{'A1':4,'A2':8},chart=True);r=inspect_file(self.p);a=[u['details'] for u in r['units'] if u['kind']=='office_chart_cache_check'];self.assertTrue(a);self.assertTrue(all(x['status']=='REVIEW_REQUIRED' for x in a));self.assertTrue(all(x['embedded_workbook']=='' for x in a))
    def test_native_root_chart_explicit_cache_and_mutation(self):
        cached_book(self.p,{'A1':4,'A2':8},chart=True);p=self.root/'cached.xlsx';ns='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
        with zipfile.ZipFile(self.p) as z,zipfile.ZipFile(p,'w') as out:
            for i in z.infolist():
                b=z.read(i)
                if i.filename=='xl/charts/chart1.xml':
                    root=ET.fromstring(b);r=root.find('.//'+ns+'numRef');c=ET.SubElement(r,ns+'numCache');ET.SubElement(c,ns+'ptCount',{'val':'2'})
                    for j,v in enumerate([4,9]):ET.SubElement(ET.SubElement(c,ns+'pt',{'idx':str(j)}),ns+'v').text=str(v)
                    b=ET.tostring(root,encoding='utf-8')
                out.writestr(i,b)
        a=[u['details'] for u in inspect_file(p)['units'] if u['kind']=='office_chart_cache_check'];self.assertEqual(a[0]['status'],'MISMATCH');self.assertEqual(a[0]['points'][1]['workbook'],'8')

    def test_precision_as_displayed_not_equivalent(self):
        cached_book(self.p,{'A1':4,'A2':'=A1*2'},{'A2':8});p=self.root/'precision.xlsx'
        with zipfile.ZipFile(self.p) as z,zipfile.ZipFile(p,'w') as out:
            for i in z.infolist():
                b=z.read(i)
                if i.filename=='xl/workbook.xml':
                    r=ET.fromstring(b);c=r.find(NS+'calcPr');c.set('fullPrecision','0');b=ET.tostring(r,encoding='utf-8')
                out.writestr(i,b)
        r=records(p)['A2'];self.assertEqual(r['status'],'REVIEW_REQUIRED');self.assertIn('precision-as-displayed',r['reason']);self.assertIsNone(r['calculated'])
    def formula_chart_fixture(self,cache,chart_value):
        cached_book(self.p,{'A1':4,'A2':'=A1*2'},{'A2':cache},chart=True);p=self.root/'formula-chart.xlsx';ns='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
        with zipfile.ZipFile(self.p) as z,zipfile.ZipFile(p,'w') as out:
            for i in z.infolist():
                b=z.read(i)
                if i.filename=='xl/charts/chart1.xml':
                    root=ET.fromstring(b);r=root.find('.//'+ns+'numRef');c=ET.SubElement(r,ns+'numCache');ET.SubElement(c,ns+'ptCount',{'val':'2'})
                    for j,v in enumerate([4,chart_value]):ET.SubElement(ET.SubElement(c,ns+'pt',{'idx':str(j)}),ns+'v').text=str(v)
                    b=ET.tostring(root,encoding='utf-8')
                out.writestr(i,b)
        a=[u['details'] for u in inspect_file(p)['units'] if u['kind']=='office_chart_cache_check'];self.assertEqual(len(a),1);return a[0]
    def test_formula_chart_three_way_match_is_review(self):
        a=self.formula_chart_fixture(8,8);self.assertEqual(a['status'],'MATCH_EXACT_FORMULA_SUBSET_REVIEW');self.assertTrue(a['points'][1]['formula_chart_matches_calculated'])
    def test_formula_chart_stale_chart_cache(self):
        a=self.formula_chart_fixture(8,7);self.assertEqual(a['status'],'FORMULA_DIFFERENCE_REVIEW');self.assertFalse(a['points'][1]['formula_chart_matches_calculated'])
    def test_formula_chart_stale_workbook_cache(self):
        a=self.formula_chart_fixture(7,8);self.assertEqual(a['status'],'FORMULA_DIFFERENCE_REVIEW');self.assertTrue(a['points'][1]['formula_chart_matches_calculated']);self.assertEqual(a['points'][1]['formula_stored_cache'],'7')

if __name__=='__main__':unittest.main(verbosity=2)
