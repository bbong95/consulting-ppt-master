#!/usr/bin/env python3
"""Reproducible static and browser checks for Studio demonstration; no network."""
import argparse,json,re,zipfile
from pathlib import Path
from pptx import Presentation
from audit_pptx import inspect
from xml.etree import ElementTree as ET
from apex_platform import find_chromium

def check(pptx,html,plan,output,render_browser=False):
    plan=json.loads(Path(plan).read_text());prs=Presentation(pptx);data=inspect(pptx);slides=plan['slides']; assert len(prs.slides)==len(slides)==data['slide_xml_count']
    assert abs(prs.slide_width/prs.slide_height-16/9)<1e-6
    assert not data['errors'] and not data['summary']['fractional_explicit_font_attributes'] and not data['summary']['invalid_font_attributes'] and not data['summary']['boundary_candidates']
    names=[];native=0;vector=0;checks=[]
    for s,d in zip(prs.slides,slides):
        native+=sum(sh.has_chart for sh in s.shapes);vector+=sum(not sh.has_chart for sh in s.shapes)
        if d['kind'] in ('line','column','donut'):
            sh=next(sh for sh in s.shapes if sh.has_chart);expect=d.get('values') or [a[1] for a in d['items']];actual=list(sh.chart.series[0].values);assert actual==expect,(d['id'],actual,expect);checks.append(d['id']+': workbook cached data match')
        assert d['source'] in s.notes_slide.notes_text_frame.text
    with zipfile.ZipFile(pptx) as z:
        assert z.testzip() is None;names=z.namelist();assert not any(re.fullmatch(r'ppt/media/.*',n) for n in names)
        workbooks=sum(bool(re.fullmatch(r'ppt/embeddings/.*\.xlsx',n)) for n in names);assert workbooks==native
    r={'slides':len(slides),'native_office_charts':native,'embedded_workbooks':workbooks,'other_editable_shapes_and_connectors':vector,'media_images':0,'explicit_fractional_font_sizes':data['summary']['fractional_explicit_font_attributes'],'boundary_candidates':data['summary']['boundary_candidates'],'native_chart_cache_checks':checks,'browser':None,'limitations':['Static checks are not semantic completeness or PowerPoint edit/playback tests.','Shape charts use independent editable shapes; edit the JSON and regenerate to maintain data geometry.','Native chart external callouts/legends are not automatically linked to the chart workbook.','Decorative gridlines and plotted connectors are intentionally coordinate based.']}
    if render_browser:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser=p.chromium.launch(executable_path=find_chromium(),headless=True,args=['--no-sandbox']);ctx=browser.new_context(viewport={'width':1600,'height':1000},offline=True,reduced_motion='reduce');page=ctx.new_page();errs=[];net=[];page.on('pageerror',lambda e:errs.append(str(e)));page.on('request',lambda req:net.append(req.url) if req.url.startswith(('http:','https:')) else None);page.set_content(Path(html).read_text(encoding='utf-8'));assert page.locator('article').count()==len(slides)
            assert page.locator('article.active').count()==1
            for i in range(len(slides)):
                assert page.locator('#count').inner_text()==f'{i+1} / {len(slides)}';assert page.locator('article.active svg').count()==1
                bounds=page.locator('article.active svg').bounding_box();assert bounds['width']>0 and bounds['height']>0
                if i<len(slides)-1:page.keyboard.press('ArrowRight')
            page.keyboard.press('Home');assert page.locator('#count').inner_text().startswith('1 /');page.keyboard.press('End');assert page.locator('#count').inner_text().startswith(str(len(slides))+' /');page.locator('#pause').click();assert page.locator('#pause').get_attribute('aria-pressed')=='true';page.locator('#pause').click();assert page.locator('#pause').get_attribute('aria-pressed')=='false'
            page.keyboard.press('Home');page.set_viewport_size({'width':390,'height':844});b=page.locator('article.active').bounding_box();assert b['x']>=0 and b['x']+b['width']<=390.1
            assert not errs and not net,(errs,net);r['browser']={'offline':True,'slides_visited':len(slides),'keyboard_navigation':True,'motion_toggle':True,'reduced_motion_context':True,'mobile_width_check':True,'page_errors':errs,'external_requests':net};browser.close()
    Path(output).write_text(json.dumps(r,ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(r,ensure_ascii=False,indent=2))
if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('pptx');ap.add_argument('html');ap.add_argument('plan');ap.add_argument('output');ap.add_argument('--browser',action='store_true');a=ap.parse_args();check(a.pptx,a.html,a.plan,a.output,a.browser)
