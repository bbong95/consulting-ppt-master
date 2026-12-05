"""Topic-independent semantic infographic compiler. 1280x720 coordinate system.
Input is a verified content brief, not an automatic RFP parser. Output is V4.3-compatible
native scene elements. No project names, sample metrics, or technology assumptions.
"""
from dataclasses import dataclass
from PIL import ImageFont
from pathlib import Path
import math, os
S=96; INK='102D48'; MUT='486477'; NAVY='092D49'; TEAL='007F93'; BLUE='1267A2'; GREEN='13816C'; ICE='EDF5FA'; WHITE='FFFFFF'; DARK='081F36'; CYAN='8CEBFB'; LINE='A7CCD9'; ORANGE='B96A24'
PALETTE=[BLUE,TEAL,GREEN,'526EAD',ORANGE]
# Text fitting estimates: never split within Korean words solely to fit; increase box/shorten
# source-grounded copy rather than conceal overflow. Browser and actual Office render remain required.
def fit_text(text,w,h,pt,bold=False,minimum=12,font_dir=None,role=None,lang=None):
    explicit_dir=font_dir or os.environ.get('APEX_FONT_DIR')
    base_dir=explicit_dir or '/usr/share/fonts/truetype/nanum'
    path=Path(base_dir)/('NanumBarunGothicBold.ttf' if bold else 'NanumBarunGothic.ttf')
    if not path.exists() and not explicit_dir:
        win_fonts=Path(os.environ.get('WINDIR',r'C:\Windows'))/'Fonts'
        cands=('NanumBarunGothicBold.ttf','Pretendard-Bold.otf','NanumSquareB.ttf','NanumGothicBold.ttf','malgunbd.ttf') if bold else ('NanumBarunGothic.ttf','Pretendard-Regular.otf','NanumSquareR.ttf','NanumGothic.ttf','malgun.ttf')
        for fn in cands:
            if (win_fonts/fn).is_file():
                path=win_fonts/fn;break
    if os.environ.get('APEX_PREMIUM_FONT'):
        from typography_v55 import face
        path=Path(face(text,pt,bold,role,lang)['path'])
    if not path.exists(): return text,pt,False
    for size in range(int(pt),int(minimum)-1,-1):
        f=ImageFont.truetype(str(path),round(size*4/3)); lines=[]; ok=True
        for para in text.split('\n'):
            words=para.split(' '); line=''
            for word in words:
                if f.getlength(word)>w-4: ok=False
                test=(line+' '+word).strip()
                if line and f.getlength(test)>w-4:lines.append(line);line=word
                else:line=test
            lines.append(line)
        if ok and len(lines)*size*4/3*1.13 <= h-2:return '\n'.join(lines),size,True
    return text,minimum,False
class Scene:
    def __init__(self,dark=False):self.dark=dark;self.elements=[];self.fit_flags=[];self.ink=WHITE if dark else INK;self.muted='BDD7E6' if dark else MUT;self.accent=CYAN if dark else TEAL
    def _add(self,typ,**kw):
        e={'type':typ,'id':f'n{len(self.elements):03}',**kw};self.elements.append(e);return e
    def text(self,x,y,w,h,text,size=16,color=None,bold=False,align='left',stage=None,min_size=None,font_role=None,lang=None):
        txt,sz,ok=fit_text(str(text),w,h,size,bold,min_size or max(12,size-2),role=font_role,lang=lang);
        if not ok:self.fit_flags.append({'text':text,'box':[x,y,w,h],'pt':sz})
        style={}
        if os.environ.get('APEX_PREMIUM_FONT'):
            from typography_v55 import face
            f=face(txt,size,bold,font_role,lang);style={'font_family':f['family'],'font_weight':f['weight'],'office_face':f['office_face'],'font_full_name':f['full_name']}
        return self._add('text',x=x/S,y=y/S,w=w/S,h=h/S,text=txt,size=sz,color=color or self.ink,bold=bold,align=align,margin=0,**style,**({'stage':stage} if stage is not None else {}))
    def rect(self,x,y,w,h,fill,stroke=None,r=0,stage=None,**extra):return self._add('rect',x=x/S,y=y/S,w=w/S,h=h/S,fill=fill,stroke=stroke,r=r,**({'stage':stage} if stage is not None else {}),**extra)
    def circle(self,x,y,d,fill,stroke=None,stage=None):return self._add('circle',x=x/S,y=y/S,w=d/S,h=d/S,fill=fill,stroke=stroke,**({'stage':stage} if stage is not None else {}))
    def line(self,x1,y1,x2,y2,color=None,width=1.4,stage=None,arrow=False,role=None):
        e=self._add('line',x1=x1/S,y1=y1/S,x2=x2/S,y2=y2/S,color=color or self.accent,width=width,**({'stage':stage} if stage is not None else {}),**({'drRole':role} if role else {}))
        if arrow:
            a=math.atan2(y2-y1,x2-x1);l=9; self.line(x2-l*math.cos(a-.55),y2-l*math.sin(a-.55),x2,y2,color,width,stage,role=role);self.line(x2-l*math.cos(a+.55),y2-l*math.sin(a+.55),x2,y2,color,width,stage,role=role)
        return e
    def image(self,x,y,w,h,asset,stage=None,role=None):return self._add('img',x=x/S,y=y/S,w=w/S,h=h/S,asset=asset,**({'stage':stage} if stage is not None else {}),**({'drRole':role} if role else {}))
    def kicker(self,label):self.text(40,148,1190,25,label,12,self.accent,True)
    def footer(self,claim):
        self.rect(32,619,1216,31,'12425D' if self.dark else 'E0EFF4',r=.04);self.text(46,622,1188,24,claim,12,WHITE if self.dark else INK,True,min_size=11)
    def tag(self,x,y,w,h,label,stage=None,color=TEAL):
        self.rect(x,y,w,h,color,r=.09,stage=stage);self.text(x+8,y+2,w-16,h-4,label,13,WHITE,True,'center',stage,12)
    def title_desc(self,x,y,w,title,desc,stage=None,accent=TEAL,title_size=23,desc_size=15):
        self.text(x,y,w,40,title,title_size,self.ink,True,stage=stage);self.text(x,y+43,w,65,desc,desc_size,self.muted,stage=stage)
    def rule(self,x,y,w,accent=TEAL,stage=None):self.line(x,y,x+w,y,accent,2,stage)
    def step(self,x,y,w,h,item,i,accent=None):
        accent=accent or PALETTE[i%len(PALETTE)];self.rect(x,y,w,h,'103651' if self.dark else 'FFFFFF','335B70' if self.dark else 'CEE1E8',.08,stage=i);self.rect(x,y,5,h,accent,stage=i)
        self.text(x+15,y+8,w-30,27,f'{i+1:02}',14,self.accent if self.dark else accent,True,stage=i)
        self.text(x+15,y+41,w-30,42,item['title'],22,self.ink,True,stage=i)
        self.text(x+15,y+88,w-30,h-91,item.get('detail',''),15,self.muted,stage=i)
    def pipeline(self,items,x=40,y=230,w=1200,h=180):
        # Equal width is appropriate for an ordered process; arrow encodes actual handoff.
        gap=36;n=len(items);cw=(w-gap*(n-1))/n
        for i,item in enumerate(items):
            xx=x+i*(cw+gap);self.step(xx,y,cw,h,item,i)
            if i<n-1:self.line(xx+cw+5,y+h/2,xx+cw+gap-5,y+h/2,self.accent,2,stage=i,arrow=True)
    def matrix(self,headers,rows,x=40,y=206,w=1200,h=360,weights=None):
        weights=weights or [1]*len(headers); widths=[w*a/sum(weights) for a in weights];xx=[x];
        for a in widths:xx.append(xx[-1]+a)
        self.rect(x,y,w,42,NAVY,r=.04)
        for j,label in enumerate(headers):self.text(xx[j]+13,y+3,widths[j]-26,36,label,14,WHITE,True)
        rh=(h-42)/len(rows)
        for i,row in enumerate(rows):
            yy=y+42+i*rh;self.rect(x,yy,w,rh,'FFFFFF' if i%2==0 else 'EAF3F7',stage=i)
            self.rect(x,yy,5,rh,PALETTE[i%len(PALETTE)],stage=i)
            for j,t in enumerate(row):self.text(xx[j]+14,yy+4,widths[j]-28,rh-8,t,17 if j==0 else 15,INK if j==0 else MUT,j==0,stage=i)
            self.line(x,yy+rh,x+w,yy+rh,'D0E1E8',.7)
    def ledger(self,groups,output,x=40,y=198,w=1200,h=400):
        # Economic cost/benefit or generic taxonomy: categories feed a common decision, no fake quantities.
        g=len(groups); cw=(w-36*(g-1))/g
        for i,item in enumerate(groups):
            xx=x+i*(cw+36); self.rect(xx,y,cw,52,PALETTE[i%len(PALETTE)],r=.05,stage=i);self.text(xx+14,y+4,cw-28,44,item['title'],21,WHITE,True,stage=i)
            for j,v in enumerate(item['lines']):
                yy=y+68+j*55;self.circle(xx+12,yy+12,9,PALETTE[i%len(PALETTE)],stage=i);self.text(xx+32,yy,cw-44,39,v,16,self.ink,stage=i);self.line(xx+30,yy+43,xx+cw-10,yy+43,'C9DFE7',.8,stage=i)
            self.line(xx+cw/2,y+h-88,xx+cw/2,y+h-50,self.accent,1.8,stage=i,arrow=True)
        self.rect(x,y+h-48,w,48,NAVY,r=.05,stage=g);self.text(x+14,y+h-45,w-28,42,output,20,WHITE,True,'center',g)
    def trace(self,items,x=40,y=260,w=1200,h=144):self.pipeline(items,x,y,w,h)
    def validate(self):return {'fit_flags':self.fit_flags,'element_count':len(self.elements)}

def compile_scene(spec):
    """Pure scene compiler for generic user-authored, source-bound brief.
    Required: layout, kicker, conclusion, items/rows, sources; no hidden project lookup.
    Supported: pipeline, matrix, ledger, trace; custom coordinates can use Scene API.
    """
    if not spec.get('sources'):raise ValueError('source reference(s) required')
    s=Scene(spec.get('dark',False));s.kicker(spec['kicker']);kind=spec['layout']
    if kind in ('pipeline','trace'):getattr(s,kind)(spec['items'],**spec.get('geometry',{}))
    elif kind=='matrix':s.matrix(spec['headers'],spec['rows'],**spec.get('geometry',{}))
    elif kind=='ledger':s.ledger(spec['groups'],spec['output'],**spec.get('geometry',{}))
    else:raise ValueError('unsupported layout: '+kind)
    s.footer(spec['conclusion']);return s.elements,s.validate()

# A domain-neutral second-stage composition API. Shapes are placed relative to named
# semantic anchors so captions and motion highlights are not independent of the art.
def anchored_visual(s,asset,x,y,w,h,caption,stage=0,aspect=None,caption_h=46):
    if aspect and aspect>0:
        iw=min(w,h*aspect);ih=iw/aspect;px=x+(w-iw)/2;py=y+(h-ih)/2
    else: px,py,iw,ih=x,y,w,h
    s.image(px,py,iw,ih,asset,stage);s.text(x,y+h+4,w,caption_h,caption,18,s.ink,True,'center',stage)
    return {'asset':asset,'art_box':[px,py,iw,ih],'label_box':[x,y+h+4,w,caption_h],'stage':stage}

def compare_scene(s,spec):
    items=spec['items'];n=len(items);gap=36;cw=(1200-gap*(n-1))/n
    for i,item in enumerate(items):
        x=40+i*(cw+gap);a=PALETTE[i%len(PALETTE)];s.rule(x,202,cw,a,i);s.text(x,211,cw,49,item['title'],24,s.ink,True,stage=i)
        if item.get('asset'):
            anchored_visual(s,item['asset'],x+10,265,cw-20,164,item.get('caption',''),i,item.get('aspect'))
            yy=480
        else:yy=274
        for j,t in enumerate(item['lines']):s.text(x+8,yy+j*46,cw-16,41,t,16,s.muted,stage=i)

def metric_scene(s,spec):
    items=spec['items'];gap=36;cw=(1200-gap*(len(items)-1))/len(items)
    for i,it in enumerate(items):
        x=40+i*(cw+gap);a=PALETTE[i%len(PALETTE)];s.rule(x,210,cw,a,i);s.text(x,225,cw,108,str(it['value']),50,a,True,'center',i,32);s.text(x,345,cw,50,it['title'],23,s.ink,True,'center',i);s.text(x,405,cw,100,it['detail'],16,s.muted,False,'center',i)

def chart_scene(s,spec):
    vals=spec['values']; cats=spec['categories'];
    if len(vals)!=len(cats) or not vals or any(type(v) not in (int,float) or not math.isfinite(v) or v<0 for v in vals):raise ValueError('invalid nonnegative chart data')
    mx=spec.get('max',max(vals)*1.15 or 1)
    if mx<max(vals):raise ValueError('axis clips data')
    s.elements.append(dict(type='chart',id='chart',x=40/S,y=205/S,w=1170/S,h=388/S,categories=cats,values=vals,max=mx,series_name=spec.get('series_name','측정값'),unit=spec.get('unit',''),stage=0))

def compile_brief(spec):
    """Universal structured brief entry point; semantic evidence is supplied, never invented."""
    if not spec.get('sources'):raise ValueError('source reference(s) required')
    if not spec.get('title') or not spec.get('conclusion'):raise ValueError('title and conclusion required')
    kind=spec.get('layout');s=Scene(spec.get('dark',False));s.kicker(spec.get('kicker',kind.upper()))
    if kind in ('pipeline','trace'):getattr(s,kind)(spec['items'],**spec.get('geometry',{}))
    elif kind=='matrix':s.matrix(spec['headers'],spec['rows'],**spec.get('geometry',{}))
    elif kind=='ledger':s.ledger(spec['groups'],spec['output'],**spec.get('geometry',{}))
    elif kind=='comparison':compare_scene(s,spec)
    elif kind=='metric':metric_scene(s,spec)
    elif kind=='chart':chart_scene(s,spec)
    else:raise ValueError('unsupported layout: '+str(kind))
    s.footer(spec['conclusion']);return s.elements,s.validate()
