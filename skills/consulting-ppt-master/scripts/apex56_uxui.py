"""Lucian catalog adapter and independently authored offline presentation chrome.
Never executes downloaded component code; select and review before embedding.
"""
from __future__ import annotations
import argparse, json, re, hashlib, urllib.request
from pathlib import Path
from apex56_integrity import save,sha
BASE='https://lucianlabs.dev/uxui-prompt/api/v1/'
CATEGORIES={'buttons':'presenter actions','toggles-pickers':'theme and motion controls','inputs-search':'slide search and filtering','menus-tabs':'sections and scenario tabs','cards-content':'selective summary','sign-in-sign-up':'only actual authenticated application, never offline deck','alerts-feedback':'status and validation','loading-progress':'actual progress only','empty-error-states':'missing input and recovery','widgets-charts':'actual data visuals','layout-schedule-design':'architecture, schedule and planning','document-data-editing':'authoring and review','analytics-data':'data dashboards','workflow-systems':'process and workflows','sections-content':'story structure','data-motion':'data-driven transitions','commerce-pricing':'only commercial subject matter','text-motion':'key message and metric emphasis','social-proof':'only evidence-based case studies','navigation':'slide navigation, search, progress','forms-input':'scenario input only','hero-backgrounds':'opening, section transitions','app-screens':'product demonstrations','scroll-motion':'reading view only','cursor-hover':'optional details, never essential','site-builder-tools':'authoring UI only','promos-rewards':'only relevant commercial subject matter'}

def fetch(rel,cache,online=False):
 if not re.fullmatch(r'(index\.json|(?:ko|en)/(?:catalog\.tsv|tokens\.css|e/\d{3}\.txt))',rel):raise ValueError('invalid catalog path')
 p=Path(cache)/rel;p.parent.mkdir(parents=True,exist_ok=True)
 if not online:
  if not p.is_file():raise FileNotFoundError('offline catalog missing: '+rel)
  return p
 req=urllib.request.Request(BASE+rel,headers={'User-Agent':'consulting-ppt-master/5.6 (catalog only)'})
 with urllib.request.urlopen(req,timeout=15) as r:
  if not r.geturl().startswith(BASE):raise ValueError('unexpected redirect')
  b=r.read(8*1024*1024+1)
  if len(b)>8*1024*1024:raise ValueError('catalog response too large')
 p.write_bytes(b);return p

def search(cache,keywords,lang='ko',online=False):
 p=fetch(f'{lang}/catalog.tsv',cache,online);q=keywords.casefold().split();rows=[]
 for line in p.read_text(encoding='utf-8').splitlines():
  fields=line.split('\t');id=fields[0] if fields else ''
  if not re.fullmatch(r'\d{3}',id):continue
  score=sum(x in line.casefold() for x in q)
  if score:rows.append({'id':id,'score':score,'catalog_row':fields,'demo':'https://lucianlabs.dev/uxui-prompt/#'+id})
 return sorted(rows,key=lambda x:(-x['score'],x['id']))[:20]

def component(cache,id,lang='ko',online=False):
 p=fetch(f'{lang}/e/{id}.txt',cache,online);b=p.read_text(encoding='utf-8');return {'id':id,'file':str(p),'sha256':sha(p),'license_notice_found':bool(re.search(r'MIT',b,re.I)),'status':'REVIEW_REQUIRED_NOT_EXECUTED','demo':'https://lucianlabs.dev/uxui-prompt/#'+id}

def augment(src,dst):
 s=Path(src).read_text(encoding='utf-8');marker='<!-- APEX56_OFFLINE_CHROME -->'
 if marker in s:raise ValueError('already augmented')
 if '</body>' not in s or '</head>' not in s:raise ValueError('not HTML document')
 for id in ['view','prev','next','jump','page','motion']:
  if not re.search(r'id=[\"\']'+id+r'[\"\']',s):raise ValueError('unsupported legacy shell: '+id)
 css=Path(__file__).with_name('apex56_chrome.css').read_text(encoding='utf-8');js=Path(__file__).with_name('apex56_chrome.js').read_text(encoding='utf-8')
 component_code=Path(__file__).with_name('apex56_lucian447.html').read_text(encoding='utf-8')
 reading=Path(__file__).with_name('apex57_lucian368.html').read_text(encoding='utf-8')
 sections=Path(__file__).with_name('apex59_lucian042.html').read_text(encoding='utf-8')
 data=Path(__file__).with_name('apex62_lucian_data.html').read_text(encoding='utf-8') if 'const pages=' in s and '"interactive_charts"' in s else ''
 s=s.replace('</head>','<style>'+css+'</style></head>',1).replace('</body>',marker+component_code+'<script>'+js+'</script>'+reading+sections+data+'</body>',1)
 Path(dst).write_text(s,encoding='utf-8');return {'sha256':sha(dst),'status':'REVIEW_REQUIRED','origin':'independent navigation chrome with source-based Lucian #447, #368 and #042 adaptations','lucian_ids':['447','368','042']+(['095','170'] if data else [])}
if __name__=='__main__':
 p=argparse.ArgumentParser();s=p.add_subparsers(dest='action',required=True)
 q=s.add_parser('search');q.add_argument('query');q.add_argument('--cache',required=True);q.add_argument('--lang',choices=['ko','en'],default='ko');q.add_argument('--online',action='store_true')
 q=s.add_parser('component');q.add_argument('id');q.add_argument('--cache',required=True);q.add_argument('--lang',choices=['ko','en'],default='ko');q.add_argument('--online',action='store_true')
 q=s.add_parser('augment');q.add_argument('source');q.add_argument('output')
 a=p.parse_args();r=search(a.cache,a.query,a.lang,a.online) if a.action=='search' else component(a.cache,a.id,a.lang,a.online) if a.action=='component' else augment(a.source,a.output);print(json.dumps(r,ensure_ascii=False,indent=2))
