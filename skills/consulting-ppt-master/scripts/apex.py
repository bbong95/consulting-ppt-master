from pathlib import Path
import argparse, json, math, html, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement

ROOT=Path(__file__).resolve().parents[1]; AS=ROOT/'assets/apex'
W,H=1600,900; K=120
INK='#162921'; PAPER='#F5F3EA'; GREEN='#CFEE48'; TEAL='#0A7669'; MUTED='#62756A'; WHITE='#FFFFFF'; DARK='#0C211D'; SOFT='#D7DFD2'; LIGHT='#9BB5A4'; ORANGE='#E27D4B'

def rgb(c): return RGBColor.from_string(c.lstrip('#'))
def esc(v):return html.escape(str(v),quote=True)
def ip(v):return Inches(v/K)
def lerp(a,b,t):return a+(b-a)*t

def mix(a,b,t):
    return '#'+''.join(f'{round(lerp(int(a[i:i+2],16),int(b[i:i+2],16),t)):02x}' for i in (1,3,5))
class Scene:
    def __init__(self,key,bg):self.key=key;self.bg=bg;self.items=[]
    def add(self,typ,**kw):self.items.append(dict(typ=typ,**kw))
    def box(self,x,y,w,h,c,stroke=None,sw=1,label=None,label_color=WHITE):self.add('rect',x=x,y=y,w=w,h=h,c=c,stroke=stroke,sw=sw,label=label,label_color=label_color)
    def dot(self,x,y,r,c,stroke=None,sw=1):self.add('circle',x=x,y=y,r=r,c=c,stroke=stroke,sw=sw)
    def line(self,x,y,X,Y,c=INK,sw=2):self.add('line',pts=[[x,y],[X,Y]],c=c,sw=sw)
    def poly(self,pts,c=None,stroke=None,sw=1,close=True,role=None):self.add('poly',pts=pts,c=c,stroke=stroke,sw=sw,close=close,role=role)
    def txt(self,x,y,w,h,text,size=18,c=INK,bold=False,align='left',role=None):self.add('text',x=x,y=y,w=w,h=h,text=str(text),size=int(size),c=c,bold=bold,align=align,role=role)
    def top(self,idx,category,title,sub,dark=False):
        f=WHITE if dark else INK; m=LIGHT if dark else MUTED
        self.txt(70,35,1250,38,f'{idx:02d}   /   {category.split(" / ")[-1].strip()}',14,m,True); self.txt(70,94,1460,88,title,40,f,True); self.txt(72,188,1460,52,sub,19,m);self.line(70,259,1530,259,m,1)
    def foot(self,idx,dark=False):
        c=LIGHT if dark else MUTED; self.line(70,829,1530,829,c,1); self.txt(70,843,1260,31,'APEX DESIGN LAB     /     가상 데이터 및 개념 시연',12,c);self.txt(1380,843,150,31,f'{idx:02d} / 07',12,c,True,'right')

def arc(cx,cy,ro,ri,a,b):
    n=max(12,int(abs(b-a)*30)); return [[cx+ro*math.cos(lerp(a,b,i/n)),cy+ro*math.sin(lerp(a,b,i/n))] for i in range(n+1)]+[[cx+ri*math.cos(lerp(b,a,i/n)),cy+ri*math.sin(lerp(b,a,i/n))] for i in range(n+1)]
def bezier(x1,y1,x2,y2):
    return [[(1-t)**3*x1+3*(1-t)**2*t*(x1+(x2-x1)*.46)+3*(1-t)*t*t*(x2-(x2-x1)*.46)+t**3*x2,(1-t)**3*y1+3*(1-t)**2*t*y1+3*(1-t)*t*t*y2+t**3*y2] for t in [i/32 for i in range(33)]]
def cube(s,cx,cy,z,w,d,h,accent=False,label=None):
    a=[cx-w/2,cy-z]; b=[cx+w/2,cy-z]; shift=[d*.65,-d*.34]; A=[a[0]+shift[0],a[1]+shift[1]];B=[b[0]+shift[0],b[1]+shift[1]]
    top=[a,b,B,A]; front=[a,b,[b[0],b[1]+h],[a[0],a[1]+h]];side=[b,B,[B[0],B[1]+h],[b[0],b[1]+h]]
    s.box(a[0],a[1],w,h,GREEN if accent else '#21493E','#608675',1.2,label=label,label_color=DARK if accent else WHITE);s.poly(side,'#659C42' if accent else '#11352D','#608675',1.2);s.poly(top,'#E4F991' if accent else '#3A6A55','#81A98F',1.2)
    for i in range(3): s.box(a[0]+18+i*20,a[1]+h*.36,8,8,DARK if accent else GREEN)

def scenes(data):
    S=[]
    s=Scene('cover',DARK);S.append(s)
    s.txt(72,42,1300,34,'APEX  /  VISUAL SYSTEMS     04',15,GREEN,True)
    s.txt(70,190,880,105,'SIGNAL',83,WHITE,True,role='hero');s.txt(70,305,900,110,'OVER NOISE.',73,GREEN,True,role='hero');s.txt(76,478,870,84,'숫자에서 판단으로, 구조에서 설득으로',30,WHITE,True);s.txt(78,580,820,70,'데이터 시각화 / 공간 아키텍처 / 시맨틱 모션',18,LIGHT)
    # abstract topographic signal field, no raster artwork
    for j in range(16):
        pts=[]
        for i in range(72):
            a=2*math.pi*i/71;rr=80+j*17+18*math.sin(3*a+j*.16)+10*math.cos(5*a-j*.08)
            pts.append([1200+rr*math.cos(a),442+rr*.78*math.sin(a)])
        s.poly(pts,None,mix('#2A5143',GREEN,j/18),1.5 if j%4 else 2.5)
    s.dot(1200,442,17,GREEN);s.line(1200,442,1468,442,GREEN,2);s.txt(1300,397,180,40,'FOCUS / 01',13,GREEN,True,'right');s.foot(1,True)
    s=Scene('trend',PAPER);S.append(s);d=data['series'];b=d['baseline'];t=d['target'];delta=t[-1]-b[-1];s.top(2,'01  /  TREND',f'{d["months"][-1]}월 개선 시나리오는 기준 대비 {delta:+g}%p','월별 지표 비교  /  같은 기간, 같은 단위, 동일 척도')
    s.txt(70,300,425,126,f'{delta:+g}%p',66,TEAL,True);s.txt(74,447,415,50,f'{d["months"][-1]}월 비교 결과',24,INK,True);s.txt(74,510,420,98,f'기준 {b[-1]}% → 개선 {t[-1]}%\n가상 지표의 차이',20,MUTED)
    x0,x1,y0,y1=570,1450,330,730;mn=min(90,min(b+t));mx=max(100,max(b+t));xx=lambda i:lerp(x0,x1,i/(len(b)-1));yy=lambda v:lerp(y1,y0,(v-mn)/(mx-mn))
    for v in range(math.ceil(mn/2)*2,math.floor(mx/2)*2+1,2):s.line(x0,yy(v),x1,yy(v),'#D8DED5',1);s.txt(482,yy(v)-17,78,33,f'{v}%',13,MUTED,False,'right')
    for i,m in enumerate(d['months']):s.txt(xx(i)-22,751,44,28,m,12,MUTED,False,'center')
    for vals,col,key in [(b,'#9EABA1','baseline'),(t,TEAL,'target')]:
        s.poly([[xx(i),yy(v)] for i,v in enumerate(vals)],None,col,4,False,role='chart-'+key)
        for i,v in enumerate(vals):s.dot(xx(i),yy(v),5 if i!=len(vals)-1 else 9,col)
    s.txt(1460,yy(t[-1])-19,78,36,f'{t[-1]}%',18,TEAL,True);s.txt(1460,yy(b[-1])-16,78,33,f'{b[-1]}%',16,MUTED,True);s.dot(575,295,7,TEAL);s.txt(590,279,180,35,'개선 시나리오',15,INK);s.dot(790,295,7,'#9EABA1');s.txt(805,279,150,35,'기준 시나리오',15,INK);s.foot(2)
    s=Scene('compare',DARK);S.append(s);rows=sorted(data['compare'],key=lambda r:r['after']-r['before'],reverse=True);s.top(3,'02  /  COMPARISON','서비스별 지표 변화 폭을 비교','전후 비교  /  차이의 크기와 원래 수준을 동시에 확인',True)
    lo=0;hi=100;X=lambda v:420+v*9.4
    for v in [0,25,50,75,100]:s.line(X(v),321,X(v),760,'#315246',1);s.txt(X(v)-35,280,70,34,str(v),14,LIGHT,False,'center')
    for i,r in enumerate(rows):
        y=367+i*106; a,b=r['before'],r['after'];s.txt(74,y-22,320,42,r['label'],23,WHITE,True);s.line(X(a),y,X(b),y,GREEN if i==0 else '#679480',6);s.dot(X(a),y,13,DARK,LIGHT,3);s.dot(X(b),y,14,GREEN if i==0 else '#C8DCCF');s.txt(X(a)-46,y+19,92,35,str(a),15,LIGHT,True,'center');s.txt(X(b)-46,y-45,92,32,str(b),15,WHITE,True,'center');s.txt(1380,y-29,150,56,f'{b-a:+g}%p',27,GREEN if i==0 else WHITE,True,'right')
    s.foot(3,True)
    s=Scene('mix',PAPER);S.append(s);s.top(4,'03  /  COMPOSITION',f'{max(data["mix"],key=lambda r:r["value"])["label"]}에 가장 많은 비중을 배분','전체 구성비  /  100%를 이루는 세 영역')
    arr=sorted(data['mix'],key=lambda r:r['value'],reverse=True);tot=sum(a['value'] for a in arr);cx,cy=1055,539;cols=[TEAL,'#99BCA6','#D8DDBE'];start=-math.pi/2
    for i,r in enumerate(arr):
        ang=r['value']/tot*2*math.pi;s.poly(arc(cx,cy,246,165,start+.015,start+ang-.015),cols[i]);start+=ang
    s.txt(855,487,400,100,f'{arr[0]["value"] / tot:.0%}',69,TEAL,True,'center');s.txt(855,590,400,48,arr[0]['label'],20,INK,True,'center')
    for i,r in enumerate(arr):
        y=338+i*139;s.line(75,y,640,y,'#B9C9BC',1);s.dot(92,y+42,9,cols[i]);s.txt(116,y+20,380,50,r['label'],25,INK,True);s.txt(465,y+11,165,67,f'{r["value"]/tot:.0%}',36,TEAL if i==0 else INK,True,'right')
    s.foot(4)
    s=Scene('flow',PAPER);S.append(s);s.top(5,'04  /  FLOW','서비스별 배분이 두 센터로 수렴','서비스 → 센터 배분 관계  /  폭은 가상 배분 단위에 비례')
    left=data['flows']['left'];right=data['flows']['right'];links=data['flows']['links'];scale=3.8;L=[];R=[];y=320
    for i,n in enumerate(left):L.append([y,y+n['value']*scale]);y+=n['value']*scale+34
    y=338
    for i,n in enumerate(right):R.append([y,y+n['value']*scale]);y+=n['value']*scale+54
    loff=[a[0] for a in L];roff=[a[0] for a in R];colors=['#83AFA0','#B6CDA0','#CEDAA9']
    for i,j,v in links:
        a=loff[i];b=roff[j];h=v*scale;pts=bezier(345,a,1205,b)+list(reversed(bezier(345,a+h,1205,b+h)));s.poly(pts,colors[i],None,role=f'flow-{i}-{j}');loff[i]+=h;roff[j]+=h
    for i,(a,b) in enumerate(L):s.box(315,a,30,b-a,TEAL);s.txt(75,(a+b)/2-34,220,40,left[i]['label'],22,INK,True);s.txt(75,(a+b)/2+8,220,32,f'{left[i]["value"]} 단위',15,MUTED)
    for i,(a,b) in enumerate(R):s.box(1205,a,30,b-a,DARK);s.txt(1260,(a+b)/2-45,250,55,right[i]['label'],27,INK,True);s.txt(1260,(a+b)/2+9,250,44,f'{right[i]["value"]} 단위',19,TEAL,True)
    s.foot(5)
    s=Scene('space',DARK);S.append(s);s.top(6,'05  /  SPATIAL ARCHITECTURE','이중 센터를 하나의 운영 구조로 설명','논리 계층의 공간적 분리  /  개념 도식, 실제 구축 환경 아님',True)
    # native isometric architecture 2 sites, layered exploded composition
    for i,(cx,lab) in enumerate(zip([495,1100],data['architecture']['sites'])):
        s.txt(cx-170,285,450,44,lab,23,GREEN if i==0 else WHITE,True,'center')
        for j,lay in enumerate(data['architecture']['layers']):
            cy=395+j*126;start=len(s.items);cube(s,cx,cy,0,280,135,41,j==0,label=lay)
            for mark in s.items[start:]:mark['role']=f'layer-{j}'
        s.poly([[cx-190,770],[cx+150,770],[cx+265,714],[cx-75,714]],None,'#5D8878',1.2)
    for j in range(3):
        y=414+j*126;start=len(s.items);s.line(725,y,958,y,'#6F9885',2);s.dot(840,y,7,GREEN)
        for mark in s.items[start:]:mark['role']=f'layer-{j}'
    s.txt(715,745,250,46,'개념적 연계',15,LIGHT,True,'center');s.foot(6,True)
    s=Scene('final',GREEN);S.append(s);s.txt(72,45,1400,38,'APEX  /  DESIGN PRINCIPLE     07',15,INK,True);s.txt(75,175,1460,145,'Make the',92,DARK,True,role='hero');s.txt(75,310,1460,145,'signal clear.',92,DARK,True,role='hero');s.line(77,500,1520,500,DARK,2);s.txt(76,555,1380,105,'핵심 메시지는 선명하게.\n근거와 편집 가능성은 그대로.',34,DARK,True);s.txt(76,720,1370,55,'데이터 정확성 × 시각적 완성도 × 실행 가능한 모션',19,INK);s.foot(7)
    return S

def validate(d):
    b=d['series']['baseline'];t=d['series']['target'];m=d['series']['months'];assert len(b)==len(t)==len(m)>=2; assert all(0<=v<=100 for v in b+t);assert all(0<=r['before']<=100 and 0<=r['after']<=100 for r in d['compare']);assert len(d['compare'])==4;assert len(d['mix'])==3 and sum(r['value'] for r in d['mix'])>0 and all(r['value']>0 for r in d['mix']);f=d['flows'];assert all(v>0 and 0<=i<len(f['left']) and 0<=j<len(f['right']) for i,j,v in f['links']);assert [sum(v for i,j,v in f['links'] if i==a) for a in range(len(f['left']))]==[r['value'] for r in f['left']];assert [sum(v for i,j,v in f['links'] if j==a) for a in range(len(f['right']))]==[r['value'] for r in f['right']];assert len(f['left'])==3 and len(f['right'])==2 and sum(r['value'] for r in f['left'])==100

def setfill(sh,c):
    if c:sh.fill.solid();sh.fill.fore_color.rgb=rgb(c)
    else:sh.fill.background()
def setline(sh,c,sw):
    if c:sh.line.color.rgb=rgb(c);sh.line.width=Pt(max(.5,sw*.6))
    else:sh.line.fill.background()
def render_pptx(S,out,d):
    p=Presentation();p.slide_width=ip(W);p.slide_height=ip(H)
    for sc in S:
        sl=p.slides.add_slide(p.slide_layouts[6]);sl.background.fill.solid();sl.background.fill.fore_color.rgb=rgb(sc.bg)
        for i,o in enumerate(sc.items):
            k=o['typ']
            if k=='text':
                sh=sl.shapes.add_textbox(ip(o['x']),ip(o['y']),ip(o['w']),ip(o['h']));tf=sh.text_frame;tf.clear();tf.word_wrap=False;tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
                for j,line in enumerate(o['text'].split('\n')):
                    pp=tf.paragraphs[0] if j==0 else tf.add_paragraph();pp.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[o['align']];pp.space_before=Pt(0);pp.space_after=Pt(0);pp.line_spacing=1.0;r=pp.add_run();r.text=line;r.font.name='NanumBarunGothic';r.font.size=Pt(o['size']);r.font.bold=o['bold'];r.font.color.rgb=rgb(o['c']);rpr=r._r.get_or_add_rPr();ea=OxmlElement('a:ea');ea.set('typeface','NanumBarunGothic');rpr.append(ea)
            elif k in ('rect','circle'):
                if k=='rect':x,y,w,h=o['x'],o['y'],o['w'],o['h'];typ=MSO_SHAPE.RECTANGLE
                else:x,y,w,h=o['x']-o['r'],o['y']-o['r'],2*o['r'],2*o['r'];typ=MSO_SHAPE.OVAL
                sh=sl.shapes.add_shape(typ,ip(x),ip(y),ip(w),ip(h));setfill(sh,o['c']);setline(sh,o.get('stroke'),o.get('sw',1))
            elif k=='line':
                pts=o['pts'];free=sl.shapes.build_freeform(*pts[0],scale=ip(1));free.add_line_segments(pts[1:],close=False);sh=free.convert_to_shape();setfill(sh,None);setline(sh,o['c'],o['sw'])
            else:
                pts=o['pts'];scale=ip(1);free=sl.shapes.build_freeform(*pts[0],scale=scale);free.add_line_segments(pts[1:],close=o.get('close',True));sh=free.convert_to_shape();setfill(sh,o.get('c'));setline(sh,o.get('stroke'),o.get('sw',1))
            if o.get('label'):
                tf=sh.text_frame;tf.clear();tf.word_wrap=False;tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
                pp=tf.paragraphs[0];pp.alignment=PP_ALIGN.CENTER;r=pp.add_run();r.text=o['label'];r.font.name='NanumBarunGothic';r.font.size=Pt(15);r.font.bold=True;r.font.color.rgb=rgb(o['label_color'])
            sh.name=f'{sc.key}-{i:03d}-{k}'
            for effect in sh._element.xpath('.//a:effectRef'):effect.set('idx','0')
            spPr=sh._element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
            if spPr is not None:
                for tag in ['effectLst','effectDag']:
                    for el in spPr.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}'+tag):spPr.remove(el)
                spPr.append(OxmlElement('a:effectLst'))
        tr=OxmlElement('p:transition');tr.set('spd','med');tr.set('advClick','1');tr.append(OxmlElement('p:fade'));sl._element.insert_element_before(tr,'p:timing','p:extLst')
        sl.notes_slide.notes_text_frame.text=(getattr(sc,'notes',None) or '가상 데이터 및 개념 시연. 실제 사업 근거로 사용하지 않음. 차트는 편집형 벡터이며 값 변경 시 demo.json을 수정해 재생성.')+'\n'+json.dumps(d,ensure_ascii=False)
    p.save(out)

def svg(sc):
    out=[f'<svg viewBox="0 0 {W} {H}" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="{sc.key}" class="art"><rect width="1600" height="900" fill="{sc.bg}"/>']
    for i,o in enumerate(sc.items):
        k=o['typ'];role=esc(o.get('role') or '');cl=f' class="{role}" data-mark="{i}"';c=o.get('c') or 'none';stroke=o.get('stroke') or 'none';sw=o.get('sw',1)
        if k=='text':
            a={'left':'start','right':'end','center':'middle'}[o['align']];x={'left':o['x'],'right':o['x']+o['w'],'center':o['x']+o['w']/2}[o['align']];sz=o['size']/0.6;lines=o['text'].split('\n');y=o['y']+o['h']/2+sz*.31-(len(lines)-1)*sz*.5
            out.append(f'<text{cl} x="{x}" y="{y}" text-anchor="{a}" font-size="{sz}" font-weight="{700 if o["bold"] else 400}" fill="{c}">'+''.join(f'<tspan x="{x}" dy="{0 if j==0 else sz}">{esc(l)}</tspan>' for j,l in enumerate(lines))+'</text>')
        elif k=='rect':out.append(f'<rect{cl} x="{o["x"]}" y="{o["y"]}" width="{o["w"]}" height="{o["h"]}" fill="{c}" stroke="{stroke}" stroke-width="{sw}"/>')
        elif k=='circle':out.append(f'<circle{cl} cx="{o["x"]}" cy="{o["y"]}" r="{o["r"]}" fill="{c}" stroke="{stroke}" stroke-width="{sw}"/>')
        elif k=='line':out.append(f'<line{cl} x1="{o["pts"][0][0]}" y1="{o["pts"][0][1]}" x2="{o["pts"][1][0]}" y2="{o["pts"][1][1]}" stroke="{c}" stroke-width="{sw}"/>')
        else:
            tag='polygon' if o.get('close',True) else 'polyline';pts=' '.join(f'{x:.2f},{y:.2f}' for x,y in o['pts']);out.append(f'<{tag}{cl} points="{pts}" fill="{c}" stroke="{stroke}" stroke-width="{sw}" stroke-linejoin="round" stroke-linecap="round"/>')
        if o.get('label'):
            out.append(f'<text class="{role}" x="{o["x"]+o["w"]/2}" y="{o["y"]+o["h"]/2+8}" text-anchor="middle" font-size="25" font-weight="700" fill="{o["label_color"]}">{esc(o["label"])}</text>')
    return ''.join(out)+'</svg>'

def render_html(S,out,d):
    template=(AS/'shell.html').read_text();lib=(AS/'d3.v3.min.js').read_text();lic=(AS/'D3-LICENSE.txt').read_text();runtime=(AS/'runtime.js').read_text();three='';slides=''.join(f'<section class="scene" data-key="{sc.key}" hidden>{svg(sc)}'+('<div class="spatial"><button class="orbit" aria-label="다음 기술 계층 강조">LAYER / ALL</button></div>' if sc.key=='space' and 'architecture' in d else '')+'</section>' for sc in S)
    out.write_text(template.replace('@@LICENSE@@',lic).replace('@@D3@@',lib).replace('@@SLIDES@@',slides).replace('@@DATA@@',json.dumps(d,ensure_ascii=False).replace('</','<\\/')).replace('@@THREE@@',three).replace('@@RUNTIME@@',runtime),encoding='utf8')

def custom_scenes(plan):
    """Render arbitrary author-defined vector layouts, not fixed showcase slides."""
    if not isinstance(plan.get('slides'),list) or not plan['slides']:raise ValueError('slides required')
    result=[]
    reserved={'cover','trend','compare','mix','flow','space','final'}
    keys=set()
    for row in plan['slides']:
        key=row['key'];bg=row['bg'];notes=row.get('source_refs',[])
        if not re.fullmatch(r'[a-zA-Z0-9_-]+',key) or key in reserved or key in keys:raise ValueError('unique custom key required, avoid reserved demo keys')
        keys.add(key)
        if not notes or not all(isinstance(v,str) and v.strip() for v in notes):raise ValueError('source_refs required for every slide')
        if not re.fullmatch(r'#[0-9a-fA-F]{6}',bg):raise ValueError('invalid background')
        sc=Scene(key,bg);sc.notes='Source refs: '+', '.join(notes)
        for obj in row['items']:
            o=dict(obj);typ=o['typ'];role=o.get('role') or ''
            if not re.fullmatch(r'[a-zA-Z0-9_-]*',role):raise ValueError('invalid role')
            for c in [o.get('c'),o.get('stroke'),o.get('label_color')]:
                if c is not None and not re.fullmatch(r'#[0-9a-fA-F]{6}',c):raise ValueError('invalid color')
            if typ in ('rect','text'):bounds=(o['x'],o['y'],o['x']+o['w'],o['y']+o['h']);assert o['w']>0 and o['h']>0
            elif typ=='circle':bounds=(o['x']-o['r'],o['y']-o['r'],o['x']+o['r'],o['y']+o['r']);assert o['r']>0
            elif typ in ('poly','line'):
                pts=o['pts'];assert len(pts)>=2 and (typ!='line' or len(pts)==2);bounds=(min(v[0] for v in pts),min(v[1] for v in pts),max(v[0] for v in pts),max(v[1] for v in pts))
            else:raise ValueError('unsupported shape '+typ)
            if not all(math.isfinite(v) for v in bounds) or bounds[0]<0 or bounds[1]<0 or bounds[2]>W or bounds[3]>H:raise ValueError('outside canvas '+key)
            if typ=='text' and (not isinstance(o['size'],int) or not 9<=o['size']<=120):raise ValueError('integer font size 9–120 required')
            if typ=='text':o.setdefault('align','left');o.setdefault('bold',False)
            sc.items.append(o)
        result.append(sc)
    return result

if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--data',type=Path,default=AS/'demo.json');ap.add_argument('--plan',type=Path,help='custom scene plan; arbitrary page count');ap.add_argument('--pptx',type=Path,required=True);ap.add_argument('--html',type=Path,required=True);a=ap.parse_args();d=json.loads((a.plan or a.data).read_text());S=custom_scenes(d) if a.plan else None
    if S is None:validate(d);S=scenes(d)
    render_pptx(S,a.pptx,d);render_html(S,a.html,d)
