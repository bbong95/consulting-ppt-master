"""Actual local Pretendard render probe; fonts are operator-supplied, never bundled.
Checks 7 weights in Korean and Japanese in a real PDF and Chromium platform font report.
No Windows Office attestation; explicit file:// vs content-load scope.
"""
import argparse,hashlib,json,os,shutil,subprocess,tempfile,re
from pathlib import Path
from fontTools.ttLib import TTFont
from apex56_integrity import save,sha,norm
from apex57_pipeline import render_pdf
W={100:'Thin',300:'Light',400:'Regular',500:'Medium',600:'SemiBold',700:'Bold',900:'Black'}
F=('Pretendard','Pretendard JP')
def font_inventory(directory):
 seen={};errors=[]
 for p in sorted(Path(directory).rglob('*')):
  if p.suffix.lower() not in ('.otf','.ttf'):continue
  try:
   with TTFont(p,lazy=True) as f:
    n=f['name'];fam=n.getDebugName(16) or n.getDebugName(1);weight=int(f['OS/2'].usWeightClass);face=n.getDebugName(1);ps=n.getDebugName(6);full=n.getDebugName(4);key=fam,weight
    if fam not in F or weight not in W or 'fvar' in f:continue
    probe='한글 정보 복구 가나다 123 ABC' if fam==F[0] else '日本語 ひらがな カタカナ 123 ABC';cmap=f.getBestCmap() or {}
    if not all(c.isspace() or ord(c) in cmap for c in probe):continue
    if key in seen:errors.append('duplicate face '+str(key));continue
    seen[key]={'family':fam,'weight':weight,'face':face,'postscript':ps,'full':full,'path':str(p.resolve()),'sha256':sha(p),'probe':probe}
  except Exception:continue
 for fam in F:
  for w in W:
   if (fam,w) not in seen:errors.append('missing '+fam+' '+str(w))
 return [seen[k] for k in sorted(seen)],errors

def run(directory,out):
 import fitz
 from pptx import Presentation
 from pptx.util import Inches,Pt
 from pptx.oxml.xmlchemy import OxmlElement
 from playwright.sync_api import sync_playwright
 out=Path(out).resolve();out.mkdir(parents=True,exist_ok=False);faces,errors=font_inventory(directory);r={'status':'BLOCKED','faces':faces,'errors':errors,'pdf':[],'browser':[]}
 if errors:save(out/'result.json',r);return r
 p=Presentation();p.slide_width=Inches(13.333);p.slide_height=Inches(7.5);s=p.slides.add_slide(p.slide_layouts[6]);css=[];body=[]
 for i,f in enumerate(faces):
  row=s.shapes.add_textbox(Inches(.4),Inches(.2+i*.49),Inches(12.4),Inches(.45));tf=row.text_frame;tf.margin_top=tf.margin_bottom=Pt(0);p0=tf.paragraphs[0];run=p0.add_run();run.text=f['probe']+' '+str(f['weight']);run.font.name=f['face'];run.font.bold=f['weight']==700 and f['face']==f['family'];run.font.size=Pt(21);rp=run._r.get_or_add_rPr()
  for t in ('a:ea','a:cs'):el=OxmlElement(t);el.set('typeface',f['face']);rp.append(el)
  css.append('@font-face{font-family:'+json.dumps(f['family'])+';font-weight:'+str(f['weight'])+';src:local('+json.dumps(f['full'])+'),local('+json.dumps(f['postscript'])+');font-display:block}')
  body.append('<p id="p'+str(i)+'" style="font-family:'+f['family']+';font-weight:'+str(f['weight'])+'">'+run.text+'</p>')
 ppt=out/'probe.pptx';p.save(ppt);pdf=out/'probe.pdf';render_pdf(ppt,pdf)
 with fitz.open(pdf) as d:
  page=d[0];spans=[a for b in page.get_text('dict')['blocks'] if 'lines' in b for l in b['lines'] for a in l['spans']];embedded={re.sub(r'^[A-Z]{6}\+','',x[3]):x[0] for x in page.get_fonts()}
  def clean(x):return re.sub(r'[^a-z0-9]','',x.lower())
  for f in faces:
   # Identify the unique probe text including weight; verify actual per-span font name against font metadata.
   t=norm(f['probe']+' '+str(f['weight']));matches=[a for a in spans if t==norm(a['text'])];actual=[a['font'] for a in matches];names={clean(f['postscript']),clean(f['full'])};good=len(matches)==1 and clean(re.sub(r'^[A-Z]{6}\+','',actual[0])) in names
   r['pdf'].append({'family':f['family'],'weight':f['weight'],'actual':actual,'pass':good})
   if not good:r['errors'].append('PDF face mismatch '+f['family']+' '+str(f['weight']))
  r['pdf_embedded_fonts']=sorted(embedded)
 html='<!doctype html><html><meta charset="utf-8"><style>'+''.join(css)+'</style><body>'+''.join(body)+'</body></html>';hp=out/'probe.html';hp.write_text(html,encoding='utf-8');external=[];js=[]
 with sync_playwright() as pw:
  b=pw.chromium.launch(executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None,args=['--no-sandbox']);ctx=b.new_context(offline=True);page=ctx.new_page();page.on('request',lambda q:external.append(q.url) if q.url.startswith(('http://','https://')) else None);page.on('pageerror',lambda e:js.append(str(e)))
  try:
   page.goto(hp.as_uri(),wait_until='load',timeout=5000);r['file_direct_open']=page.url.startswith('file:')
  except Exception as e:
   r['file_direct_open']=False;r['file_direct_error']=str(e);page.close();page=ctx.new_page();page.on('request',lambda q:external.append(q.url) if q.url.startswith(('http://','https://')) else None);page.on('pageerror',lambda e:js.append(str(e)));page.set_content(html)
  page.evaluate('document.fonts.ready');session=ctx.new_cdp_session(page);session.send('DOM.enable');session.send('CSS.enable');root=session.send('DOM.getDocument')['root']['nodeId']
  for i,f in enumerate(faces):
   node=session.send('DOM.querySelector',{'nodeId':root,'selector':'#p'+str(i)})['nodeId'];fonts=session.send('CSS.getPlatformFontsForNode',{'nodeId':node})['fonts'];names=[x['postScriptName'] for x in fonts if x['glyphCount']>0];good=bool(names) and all(clean(x)==clean(f['postscript']) for x in names);r['browser'].append({'family':f['family'],'weight':f['weight'],'actual':names,'pass':good});
   if not good:r['errors'].append('browser face mismatch '+f['family']+' '+str(f['weight']))
  ctx.close();b.close()
 r['external_requests']=external;r['js_errors']=js
 if external or js:r['errors'].append('browser network/JS error')
 r['status']='BLOCKED' if r['errors'] else 'LINUX_PDF_CHROMIUM_FONTS_PASS' if r['file_direct_open'] else 'LINUX_PDF_CHROMIUM_CONTENT_FONTS_PASS';r['limits']='Linux LibreOffice and Chromium; not Windows or native PowerPoint. Input font files supplied by operator; no fonts embedded in this plugin package.';save(out/'result.json',r);return r
if __name__=='__main__':
 a=argparse.ArgumentParser();a.add_argument('fonts');a.add_argument('--out',required=True);x=a.parse_args();r=run(x.fonts,x.out);print(r['status'],len(r['errors']));raise SystemExit(2 if r['errors'] else 0)
