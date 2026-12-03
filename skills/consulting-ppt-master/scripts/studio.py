#!/usr/bin/env python3
"""Studio V3: editable PowerPoint chart/graphic components + independent offline SVG motion deck.
Python 3 + python-pptx. All sample values are fictional. Coordinates are 1600x900 design units.
Use build(plan, pptx_path, html_path); charts are data-driven; no external network.
"""
import argparse, json, math, html, re
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from studio_theme import load_palette

W,H=1600,900
S=.6
FONT='Noto Sans CJK KR'
PALETTES={
 'paper':dict(bg='F5F2EB',ink='182927',muted='526662',line='D4DCD3',accent='007D68',alt='B9D9C8',soft='E6EDE4',hot='D96334'),
 'ink':dict(bg='111C29',ink='F2F5EF',muted='B1C3C9',line='334655',accent='7EE2B8',alt='406477',soft='1D3441',hot='F3A26D'),
 'ivory':dict(bg='FBF8F2',ink='2C2531',muted='6E606C',line='DDD3D9',accent='A53E5B',alt='D8B3B8',soft='EFE4E7',hot='CE6D37'),
 'cobalt':dict(bg='FFFFFF',ink='1A1A1A',muted='6B7280',line='E5E7EB',accent='0B5FFF',alt='C9CDD3',soft='EEF3FF',hot='B54429'),
}
def color(v):
    v=v.lstrip('#'); assert re.fullmatch('[0-9A-Fa-f]{6}',v),v; return RGBColor.from_string(v.upper())
def f(v):return Pt(v*S)
def esc(v):return html.escape(str(v),quote=True)
def fmt(v):
    from decimal import Decimal
    return format(Decimal(str(v)), ',f').rstrip('0').rstrip('.') if v%1 else f'{int(v):,}'
def assert_box(x,y,w,h):
    assert all(math.isfinite(v) for v in (x,y,w,h)) and w>0 and h>0 and x>=-0.01 and y>=-0.01 and x+w<=W+.01 and y+h<=H+.01,(x,y,w,h)
def no_effect(sh):
    from pptx.oxml.ns import qn
    el=sh._element
    for r in el.iter(qn('a:effectRef')):r.set('idx','0')
    props=el.find(qn('p:spPr'))
    if props is not None:
        for tag in ('a:effectLst','a:effectDag'):
            node=props.find(qn(tag))
            if node is not None:props.remove(node)
        props.append(OxmlElement('a:effectLst'))
def no_line(sh):sh.line.fill.background();no_effect(sh)
def fill(sh,c):
    no_effect(sh)
    if c:sh.fill.solid();sh.fill.fore_color.rgb=color(c)
    else:sh.fill.background()
def style_font(font,pt,c,bold=False):
    assert type(pt) is int and pt>0; font.name=FONT;font.size=Pt(pt);font.bold=bold;font.color.rgb=color(c)
    rPr=font._element
    for n in ('a:ea','a:cs'):
        from pptx.oxml.ns import qn
        z=rPr.find(qn(n))
        if z is None: z=OxmlElement(n);rPr.append(z)
        z.set('typeface',FONT)
def set_text(sh,t,pt,c,bold=False,align='left',pad=0):
    tf=sh.text_frame;tf.clear();tf.word_wrap=True
    tf.margin_left=tf.margin_right=f(pad);tf.margin_top=tf.margin_bottom=f(0)
    tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    for i,l in enumerate(str(t).split('\n')):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[align]
        p.space_before=p.space_after=Pt(0);p.line_spacing=1.03
        r=p.add_run();r.text=l;style_font(r.font,pt,c,bold)
    return sh
class Canvas:
    def __init__(self,prs,theme='paper'):
        self.p=PALETTES[theme].copy();self.theme=theme;self.s=prs.slides.add_slide(prs.slide_layouts[6]);self.s.background.fill.solid();self.s.background.fill.fore_color.rgb=color(self.p['bg']);self.svg=[];self.motion='reveal';self.count=0
    def c(self,c):return self.p.get(c,c)
    def add(self,s,cl='reveal'):
        self.count+=1;self.svg.append(f'<g class="{cl}" style="--i:{min(self.count,12)}">{s}</g>')
    def rect(self,x,y,w,h,c,stroke=None,r=0,t=None,pt=16,tc='ink',bold=False):
        assert_box(x,y,w,h);c=self.c(c) if c else None;stroke=self.c(stroke) if stroke else None
        sh=self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE,f(x),f(y),f(w),f(h));fill(sh,c)
        if stroke:sh.line.color.rgb=color(stroke);sh.line.width=Pt(1)
        else:no_line(sh)
        if r:sh.adjustments[0]=min(.5,r/min(w,h))
        self.add(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{("#"+c) if c else "none"}" stroke="{("#"+stroke) if stroke else "none"}"/>')
        if t is not None:set_text(sh,t,pt,self.c(tc),bold,'center',6);self.svg_text(x,y,w,h,t,pt,tc,bold,'center')
        return sh
    def circle(self,x,y,d,c=None,stroke=None,sw=1):
        assert_box(x,y,d,d);c=self.c(c) if c else None;stroke=self.c(stroke) if stroke else None
        sh=self.s.shapes.add_shape(MSO_SHAPE.OVAL,f(x),f(y),f(d),f(d));fill(sh,c)
        if stroke:sh.line.color.rgb=color(stroke);sh.line.width=Pt(sw)
        else:no_line(sh)
        self.add(f'<circle cx="{x+d/2}" cy="{y+d/2}" r="{d/2}" fill="{("#"+c) if c else "none"}" stroke="{("#"+stroke) if stroke else "none"}" stroke-width="{sw/S}"/>');return sh
    def line(self,x1,y1,x2,y2,c='line',sw=1,dash=False):
        assert all(0<=v<=m for v,m in [(x1,W),(x2,W),(y1,H),(y2,H)])
        sh=self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,f(x1),f(y1),f(x2),f(y2));sh.line.color.rgb=color(self.c(c));sh.line.width=Pt(sw);no_effect(sh)
        if dash:
            from pptx.enum.dml import MSO_LINE_DASH_STYLE
            sh.line.dash_style=MSO_LINE_DASH_STYLE.DASH
        self.add(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#{self.c(c)}" stroke-width="{sw/S}" stroke-linecap="round" {"stroke-dasharray=\"8 8\"" if dash else ""}/>','draw');return sh
    def poly(self,points,c,stroke=None,sw=1):
        assert all(0<=x<=W and 0<=y<=H for x,y in points);x,y=points[0];b=self.s.shapes.build_freeform(f(x),f(y));b.add_line_segments([(f(a),f(b)) for a,b in points[1:]],close=True);sh=b.convert_to_shape();fill(sh,self.c(c) if c else None)
        if stroke:sh.line.color.rgb=color(self.c(stroke));sh.line.width=Pt(sw)
        else:no_line(sh)
        self.add(f'<polygon points="{" ".join(f"{a},{b}" for a,b in points)}" fill="{("#"+self.c(c)) if c else "none"}" stroke="{("#"+self.c(stroke)) if stroke else "none"}"/>');return sh
    def svg_text(self,x,y,w,h,t,pt,c,bold,align):
        lines=str(t).split('\n');fs=pt/S;lineh=fs*1.12;cx={'left':x,'center':x+w/2,'right':x+w}[align];anchor={'left':'start','center':'middle','right':'end'}[align];base=y+h/2-(len(lines)-1)*lineh/2+fs*.34
        self.add(f'<text x="{cx}" y="{base}" font-size="{fs}" font-weight="{700 if bold else 400}" fill="#{self.c(c)}" text-anchor="{anchor}">'+''.join(f'<tspan x="{cx}" dy="{0 if i==0 else lineh}">{esc(l)}</tspan>' for i,l in enumerate(lines))+'</text>','text-reveal')
    def text(self,x,y,w,h,t,pt=16,c='ink',bold=False,align='left'):
        assert_box(x,y,w,h);sh=self.s.shapes.add_textbox(f(x),f(y),f(w),f(h));set_text(sh,t,pt,self.c(c),bold,align);self.svg_text(x,y,w,h,t,pt,c,bold,align);return sh
    def title(self,tag,title,subtitle,idx,source='DEMO / 가상 데이터'):
        self.text(78,40,1240,38,tag,12,'accent',True);self.text(78,100,1445,86,title,34,'ink',True);self.text(80,195,1440,44,subtitle,16,'muted');self.line(80,258,1520,258,'line',.8);self.line(80,834,1520,834,'line',.8);self.text(80,846,1280,30,source,10,'muted');self.text(1410,846,110,30,f'{idx:02d}',12,'muted',True,'right')
    def native(self,x,y,w,h,kind,categories,series,maxval=None):
        # chart itself and values are editable; companion SVG chart drawn by caller, not inserted into PPTX.
        assert_box(x,y,w,h);cd=CategoryChartData();cd.categories=categories
        for name,vals in series:cd.add_series(name,vals)
        typ={'column':XL_CHART_TYPE.COLUMN_CLUSTERED,'line':XL_CHART_TYPE.LINE_MARKERS,'donut':XL_CHART_TYPE.DOUGHNUT}[kind]
        ch=self.s.shapes.add_chart(typ,f(x),f(y),f(w),f(h),cd).chart;ch.has_legend=False;ch.has_title=False
        plot=ch.plots[0];plot.has_data_labels=True;dl=plot.data_labels;dl.number_format='General';style_font(dl.font,15,self.c('ink'),True)
        if kind=='donut':
            plot.hole_size=72;dl.position=XL_LABEL_POSITION.BEST_FIT;dl.show_value=False;plot.has_data_labels=False
            for i,p in enumerate(plot.series[0].points):p.format.fill.solid();p.format.fill.fore_color.rgb=color(self.c(['accent','alt','hot','line'][i%4]));p.format.line.fill.background()
        else:
            dl.position=XL_LABEL_POSITION.OUTSIDE_END if kind=='column' else XL_LABEL_POSITION.ABOVE
            for a in [ch.category_axis,ch.value_axis]:
                a.has_title=False;style_font(a.tick_labels.font,12,self.c('muted'));a.format.line.fill.background()
                a.major_tick_mark=a.minor_tick_mark=__import__('pptx.enum.chart',fromlist=['XL_TICK_MARK']).XL_TICK_MARK.NONE
            va=ch.value_axis;va.minimum_scale=0
            if maxval:va.maximum_scale=maxval
            va.has_major_gridlines=True;va.major_gridlines.format.line.color.rgb=color(self.c('line'));va.major_gridlines.format.line.width=Pt(.7)
            if kind=='column':
                plot.gap_width=65
                for i,p in enumerate(plot.series[0].points):p.format.fill.solid();p.format.fill.fore_color.rgb=color(self.c('accent' if i==len(categories)-1 else 'alt'));p.format.line.fill.background()
            else:
                for i,s in enumerate(plot.series):
                    cc=self.c('accent' if i==0 else 'hot');s.format.line.color.rgb=color(cc);s.format.line.width=Pt(3);s.marker.size=7;s.marker.format.fill.solid();s.marker.format.fill.fore_color.rgb=color(cc);s.marker.format.line.fill.background()
        return ch
    def svg_only(self,s,cl='reveal'):self.add(s,cl)
    def done(self,notes):self.s.notes_slide.notes_text_frame.text=notes
    def svg_page(self):return f'<svg viewBox="0 0 {W} {H}" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="{esc(self.label)}" style="background:#{self.p["bg"]}">'+''.join(self.svg)+'</svg>'

def nums(arr):
    assert isinstance(arr,list) and arr and all(type(x) in (int,float) and math.isfinite(x) for x in arr);return arr
def vector_rank(c,d):
    items=d['items']; assert items; assert all(len(a)==2 for a in items);vs=nums([v for _,v in items]);assert min(vs)>=0 and max(vs)>0
    x0=470;length=850;m=max(vs);row=440/len(items);assert len(items)<=8
    c.text(80,285,1250,45,d['unit'],13,'muted')
    for i,(label,v) in enumerate(items):
        y=352+i*row;col='accent' if v==m else 'alt';c.text(80,y-23,350,46,label,19,'ink',v==m);c.line(x0,y+2,x0+length,y+2,'line',.8)
        
        if v>0:c.rect(x0,y-14,length*v/m,32,col,r=10)
        c.circle(x0+length*v/m-10,y-18,40,'accent' if v==m else 'muted');c.text(x0+length*v/m+40,y-26,160,54,fmt(v),22,'ink',True)
    c.text(80,780,1440,35,d.get('note','막대 길이와 수치가 동일한 척도를 사용합니다.'),12,'muted')
def vector_waterfall(c,d):
    labs=d['labels'];vs=nums(d['values']);assert len(labs)==len(vs) and 2<=len(vs)<=7 and vs[0]>=0
    accum=[vs[0]]
    for v in vs[1:]:accum.append(accum[-1]+v)
    assert min(accum)>=0;maxv=max(accum)*1.18 or 1;x0=125;bottom=730;ch=360;step=1310/(len(vs)+1);bw=step*.58
    c.text(80,286,1000,50,d['unit'],13,'muted')
    c.line(100,bottom,1500,bottom,'line',1)
    def bar(i,start,end,label,val,cc):
        x=x0+i*step;y=bottom-max(start,end)/maxv*ch;h=abs(end-start)/maxv*ch
        if h>0:c.rect(x,y,bw,h,cc)
        else:c.line(x,y,x+bw,y,cc,2)
        c.text(x-20,y-52,bw+40,43,val,20,'ink',True,'center');c.text(x-28,bottom+14,bw+56,54,label,15,'muted',False,'center')
        return x,y
    for i,(lab,v) in enumerate(zip(labs,vs)):
        start=0 if i==0 else accum[i-1];end=accum[i];cc='ink' if i==0 else 'accent' if v>=0 else 'hot';bar(i,start,end,lab,fmt(v) if i==0 else ('+' if v>0 else '')+fmt(v),cc)
        yy=bottom-end/maxv*ch;c.line(x0+i*step+bw,yy,x0+(i+1)*step,yy,'muted',.9,True)
    bar(len(vs),0,accum[-1],d.get('final_label','최종'),fmt(accum[-1]),'accent')
def vector_dumbbell(c,d):
    it=d['items'];vs=nums([v for a in it for v in a[1:]]);assert len(it)<=6 and min(vs)>=0;mx=max(vs)*1.12 or 1
    x0=440;length=940;y0=390;step=350/len(it)
    c.circle(83,293,23,'alt');c.text(118,282,180,45,d['before_label'],14,'muted');c.circle(308,293,23,'accent');c.text(342,282,180,45,d['after_label'],14,'muted');c.text(1180,282,320,45,d['unit'],13,'muted',False,'right')
    for i,(lab,a,b) in enumerate(it):
        y=y0+i*step;u=x0+a/mx*length;v=x0+b/mx*length;c.text(80,y-30,330,60,lab,20,'ink',True);c.line(x0,y,x0+length,y,'line',.6);c.line(u,y,v,y,'muted',2.3);c.circle(u-14,y-14,28,'alt');c.circle(v-17,y-17,34,'accent')
        c.text(u-52,y-65,104,36,fmt(a),16,'muted',False,'center');c.text(v-52,y+23,104,36,fmt(b),17,'ink',True,'center')
    c.text(80,780,1440,35,d.get('note','동일한 수평 척도로 두 시점을 비교합니다.'),12,'muted')
def vector_heat(c,d):
    rows=d['rows'];cols=d['columns'];v=d['values'];assert len(rows)==len(v) and 2<=len(rows)<=6 and 2<=len(cols)<=7 and all(len(a)==len(cols) for a in v);assert all(type(a) in (int,float) and 0<=a<=100 for row in v for a in row)
    # interpolate from pale to accent, direct labels; values retain a common 0-100 scale.
    x0=385;y0=380;cw=1110/len(cols);rh=370/len(rows);lo=c.c('soft');hi=c.c('accent')
    def mix(z):return ''.join(f'{round(int(lo[i:i+2],16)*(1-z)+int(hi[i:i+2],16)*z):02X}' for i in (0,2,4))
    for j,a in enumerate(cols):c.text(x0+j*cw,308,cw-10,55,a,16,'muted',True,'center')
    for i,row in enumerate(rows):
        y=y0+i*rh;c.text(80,y,280,rh-10,row,17,'ink',True)
        for j,a in enumerate(v[i]):
            bg=mix(a/100);rgb=[int(bg[k:k+2],16)/255 for k in (0,2,4)];lin=[q/12.92 if q<=.04045 else ((q+.055)/1.055)**2.4 for q in rgb];lum=sum(x*y for x,y in zip(lin,[.2126,.7152,.0722]));fg='FFFFFF' if lum<.179 else '102322';c.rect(x0+j*cw,y,cw-10,rh-10,bg,t=fmt(a),pt=19,tc=fg,bold=True)
    c.text(80,773,270,40,d['unit']+'  0',12,'muted');
    for i in range(10):c.rect(385+i*49,784,48,15,mix(i/9))
    c.text(890,773,250,40,'100',12,'muted')
def native_column(c,d):
    cats=d['labels'];v=nums(d['values']);assert len(cats)==len(v) and 2<=len(v)<=8 and min(v)>=0 and max(v)>0
    mx=max(v)*1.25;x,y,w,h=90,324,1050,465;c.native(x,y,w,h,'column',cats,[(d['unit'],v)],mx)
    # matched chart data in independent SVG; no duplicated shape chart in PPTX.
    xx=170;yy=710;cw=900/len(v);scale=330/mx
    for k in range(5):
        val=mx*k/4;gy=yy-val*scale;c.svg_only(f'<line x1="{xx}" x2="{xx+900}" y1="{gy}" y2="{gy}" stroke="#{c.c("line")}"/><text x="{xx-15}" y="{gy+5}" text-anchor="end" fill="#{c.c("muted")}" font-size="17">{fmt(val)}</text>')
    for i,(lab,n) in enumerate(zip(cats,v)):
        bx=xx+i*cw+cw*.2;bh=n*scale;col=c.c('accent' if i==len(v)-1 else 'alt');c.svg_only(f'<rect x="{bx}" y="{yy-bh}" width="{cw*.6}" height="{bh}" fill="#{col}"/><text x="{bx+cw*.3}" y="{yy-bh-13}" text-anchor="middle" fill="#{c.c("ink")}" font-size="28" font-weight="700">{fmt(n)}</text><text x="{bx+cw*.3}" y="{yy+36}" text-anchor="middle" fill="#{c.c("muted")}" font-size="21">{esc(lab)}</text>','bar-grow')
    c.line(1185,340,1185,762,'line',1);c.text(1220,360,290,70,d.get('callout_label','최종 값'),16,'muted');c.text(1220,440,290,138,fmt(v[-1]),58,'accent',True);c.text(1220,590,290,75,d['unit'],19,'ink');c.text(80,282,700,34,d['unit'],13,'muted')
def native_line(c,d):
    cats=d['labels'];v=nums(d['values']);assert len(cats)==len(v) and 2<=len(v)<=10 and min(v)>=0 and max(v)>0
    mx=max(v)*1.25;c.native(88,322,1425,468,'line',cats,[(d['unit'],v)],mx)
    xx=160;yy=720;length=1300;scale=350/mx
    for k in range(5):
        val=mx*k/4;gy=yy-val*scale;c.svg_only(f'<line x1="{xx}" x2="{xx+length}" y1="{gy}" y2="{gy}" stroke="#{c.c("line")}"/><text x="{xx-18}" y="{gy+5}" text-anchor="end" fill="#{c.c("muted")}" font-size="17">{fmt(val)}</text>')
    pts=[(xx+length*i/(len(v)-1),yy-a*scale) for i,a in enumerate(v)];c.svg_only(f'<polyline points="{" ".join(f"{x},{y}" for x,y in pts)}" stroke="#{c.c("accent")}" fill="none" stroke-width="6" stroke-linecap="round" stroke-linejoin="round"/>','line-reveal')
    for (px,py),lab,a in zip(pts,cats,v):c.svg_only(f'<circle cx="{px}" cy="{py}" r="8" fill="#{c.c("accent")}"/><text x="{px}" y="{py-20}" text-anchor="middle" fill="#{c.c("ink")}" font-size="24" font-weight="700">{fmt(a)}</text><text x="{px}" y="{yy+35}" text-anchor="middle" fill="#{c.c("muted")}" font-size="19">{esc(lab)}</text>')
    c.text(80,280,700,40,d['unit'],13,'muted')
def vector_share(c,d):
    it=d['items'];vs=nums([v for _,v in it]);assert all(v>=0 for v in vs) and len(vs)<=4 and sum(vs)>0;tot=sum(vs);colors=['accent','alt','hot','line'];x=80;w=1440
    for i,(lab,v) in enumerate(it):
        bw=w*v/tot
        if bw>0:c.rect(x,400,bw,170,colors[i]);
        x+=bw
    for i,(lab,v) in enumerate(it):
        xx=80+i*1440/len(it);c.rect(xx,640,22,22,colors[i]);c.text(xx+36,618,1440/len(it)-45,59,lab,17,'ink',True);c.text(xx,684,1440/len(it)-20,74,f'{v/tot*100:.1f}%',36,'accent' if i==0 else 'ink',True)
    c.text(80,300,1440,65,f'합계  {fmt(tot)} {d["unit"]}',24,'muted',True)
def vector_roadmap(c,d):
    items=d['items'];assert 2<=len(items)<=5;xs=[170+i*1250/(len(items)-1) for i in range(len(items))];c.line(xs[0],510,xs[-1],510,'muted',2)
    for i,(lab,sub) in enumerate(items):
        x=xs[i];c.circle(x-21,489,42,'accent' if i==len(items)-1 else 'alt');c.text(x-90,384,180,60,f'{i+1:02d}',34,'accent',True,'center');c.text(x-130,550,260,68,lab,20,'ink',True,'center');c.text(x-130,624,260,75,sub,14,'muted',False,'center')
def cover(c,d):
    # custom line art: orbit rings, overlapping but purposeful, no raster assets.
    c.text(80,62,1180,38,d.get('tag','STUDIO / VISUAL SYSTEM'),14,'accent',True);c.line(80,135,1515,135,'line',1)
    for i in range(7):
        z=150+i*77;c.circle(1210-z/2,455-z/2,z,None,'line',.8)
    c.circle(1210-175,455-175,350,None,'accent',3);c.circle(1210-83,455-83,166,'accent');c.circle(1210-24,455-24,48,'ink')
    c.line(900,455,1515,455,'muted',.7);c.line(1210,150,1210,760,'muted',.7)
    c.text(80,240,850,250,d['title'],62,'ink',True);c.text(84,545,795,105,d['subtitle'],23,'muted');c.text(85,785,1250,50,d.get('source','가상 데이터 기반 디자인 시연'),13,'muted')
def architecture(c,d):
    # Diagram is conceptual, no claim that actual services are deployed.
    c.text(80,292,1440,48,d.get('note','논리 구성 예시 / 물리 배치 및 상세 연계는 설계 검토'),13,'muted')
    for k,x in enumerate([210,1000]):
        base_y=690;w=390;dx=90;dy=44;h=76
        for i,(name,co) in enumerate(zip(d['layers'],['soft','alt','accent'])):
            y=base_y-i*130;c.poly([(x,y),(x+w,y),(x+w+dx,y-dy),(x+dx,y-dy)],co);c.poly([(x+w,y),(x+w+dx,y-dy),(x+w+dx,y-dy+h),(x+w,y+h)],'line');front=c.rect(x,y,w,h,co,t=name,pt=18,tc='ink' if i<2 else ('bg' if c.theme=='ink' else 'FFFFFF'),bold=True)
        c.text(x,340,w+90,55,d['sites'][k],25,'ink',True,'center')
    c.line(720,555,965,555,'accent',2,True);c.text(716,500,250,45,d['link'],15,'muted',True,'center')
    c.text(80,780,1440,35,'개념 예시: 계층 및 관계만 표시',12,'muted')
def donut_story(c,d):
    items=d['items'];v=nums([n for _,n in items]);assert 2<=len(v)<=4 and min(v)>=0 and sum(v)>0;tot=sum(v);cats=[n for n,_ in items];cols=['accent','alt','hot','line'];c.text(78,48,1440,40,d['tag'],12,'accent',True);c.text(80,138,670,120,d['title'],37,'ink',True);c.text(82,273,600,110,d['subtitle'],17,'muted');c.text(80,440,660,145,f'{v[0]/tot*100:.1f}%',83,'accent',True);c.text(85,606,620,65,cats[0]+'의 구성비',21,'ink',True)
    c.native(750,135,750,560,'donut',cats,[(d['unit'],v)]);cx,cy=1125,415;r=202;circ=2*math.pi*r;start=0
    for i,n in enumerate(v):
        ln=circ*n/tot;c.svg_only(f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="none" stroke="#{c.c(cols[i])}" stroke-width="94" stroke-dasharray="{ln} {circ-ln}" stroke-dashoffset="{-start}" transform="rotate(-90 {cx} {cy})"/>','ring-reveal');start+=ln
    for i,(lab,n) in enumerate(items):
        x=80+i*1440/len(items);c.rect(x,744,18,18,cols[i]);c.text(x+30,720,1440/len(items)-40,50,f'{lab}  {fmt(n)}{d["unit"]}',16,'ink',True)
    c.line(80,834,1520,834,'line',.8);c.text(80,846,1280,30,d['source'],10,'muted')
def scatter_story(c,d):
    items=d['items'];assert 3<=len(items)<=8;xs=nums([a[1] for a in items]);ys=nums([a[2] for a in items]);assert min(xs)>=0 and min(ys)>=0 and max(xs)<=100 and max(ys)<=100
    # Labels are moved to alternating sides; validate label positions in render. Fixed axis and descriptive units.
    x0=620;y0=740;ww=810;hh=410;c.text(80,45,1440,44,d['tag'],12,'accent',True);c.text(80,140,475,210,d['title'],35,'ink',True);c.text(80,385,475,120,d['subtitle'],16,'muted');c.text(80,605,475,105,d['note'],18,'accent',True)
    for k in range(0,101,25):
        x=x0+ww*k/100;y=y0-hh*k/100;c.line(x,y0,x,y0-hh,'line',.8);c.line(x0,y,x0+ww,y,'line',.8);c.text(x-35,y0+8,70,35,str(k),12,'muted',False,'center');c.text(x0-64,y-20,55,40,str(k),12,'muted',False,'right')
    c.text(x0,270,ww,50,d['y_unit'],14,'muted',True);c.text(x0,790,ww,36,d['x_unit'],14,'muted',True,'right')
    for i,(lab,xv,yv) in enumerate(items):
        x=x0+ww*xv/100;y=y0-hh*yv/100;cc='accent' if i==d.get('focus_index',0) else 'alt';c.circle(x-11,y-11,22,cc);c.text(x-67,y-53,134,36,lab,14,'ink',True,'center')
    c.line(80,834,1520,834,'line',.8);c.text(80,846,1280,30,d['source'],10,'muted')
def diverging(c,d):
    items=d['items'];v=nums([n for _,n in items]);assert 2<=len(v)<=7 and max(abs(n) for n in v)>0;mx=max(abs(n) for n in v);base=910;ext=480;row=400/len(v)
    c.text(80,286,800,40,d['unit'],13,'muted');c.text(410,286,420,40,'감소',15,'hot',True,'center');c.text(980,286,420,40,'증가',15,'accent',True,'center');c.line(base,335,base,753,'muted',1.2)
    for i,(lab,n) in enumerate(items):
        y=365+i*row;dx=abs(n)*ext/mx;c.text(80,y-18,310,50,lab,17,'ink',True)
        if dx:c.rect(base if n>=0 else base-dx,y-5,dx,34,'accent' if n>=0 else 'hot')
        xx=base+dx+13 if n>=0 else base-dx-105;c.text(xx,y-16,100,56,('+' if n>0 else '')+fmt(n),18,'ink',True,'left' if n>=0 else 'right')

def slope_story(c,d):
    it=d['items'];vs=nums([v for _,a,b in it for v in (a,b)]);assert 2<=len(it)<=5 and min(vs)>=0 and max(vs)>0
    mx=max(vs)*1.15; x1,x2=575,1150;top,bot=350,740
    c.text(82,285,430,48,d['unit'],13,'muted');c.text(x1-150,285,300,48,d['before_label'],18,'ink',True,'center');c.text(x2-150,285,300,48,d['after_label'],18,'ink',True,'center')
    for k in range(5):
        yy=bot-(bot-top)*k/4;c.line(x1-18,yy,x2+18,yy,'line',.6)
    for i,(lab,a,b) in enumerate(it):
        y1=bot-a/mx*(bot-top);y2=bot-b/mx*(bot-top);co='accent' if i==0 else 'muted';c.line(x1,y1,x2,y2,co,3 if i==0 else 1.5);c.circle(x1-8,y1-8,16,co);c.circle(x2-8,y2-8,16,co);c.text(85,y1-21,425,42,lab+'  '+fmt(a),16,co,i==0,'right');c.text(x2+35,y2-21,310,42,fmt(b)+'  '+lab,16,co,i==0)
    c.text(82,780,1400,35,'같은 척도에 표시한 전후 변화 / 라벨 충돌은 별도 확인',12,'muted')
def bullet_story(c,d):
    it=d['items'];assert 2<=len(it)<=5;vs=nums([v for _,a,b in it for v in (a,b)]);assert min(vs)>=0 and max(vs)>0
    mx=max(vs)*1.14;x0=460;length=890;row=420/len(it)
    c.text(80,284,400,40,d['unit'],13,'muted');c.rect(920,290,24,15,'accent');c.text(950,277,190,40,'실적',14,'muted');c.line(1180,281,1180,310,'ink',2);c.text(1196,277,200,40,'목표',14,'muted')
    for i,(lab,a,b) in enumerate(it):
        y=365+i*row;co='accent' if a>=b else 'hot';c.text(80,y-25,335,55,lab,19,'ink',True);c.rect(x0,y-16,length,32,'soft')
        if a>0:c.rect(x0,y-12,length*a/mx,24,co)
        xx=x0+length*b/mx;c.line(xx,y-26,xx,y+26,'ink',2.5);c.text(1370,y-26,150,55,fmt(a)+' / '+fmt(b),16,'ink',True,'right')
    c.text(80,780,1400,35,'실적과 목표는 같은 단위·척도 / 색 외에도 수치로 판단',12,'muted')
def waffle_story(c,d):
    it=d['items'];vs=nums([v for _,v in it]);assert 2<=len(it)<=4 and all(v>=0 and int(v)==v for v in vs) and sum(vs)==100
    co=['accent','alt','hot','line'];idx=0
    for i,(lab,v) in enumerate(it):
        for _ in range(int(v)):
            r,k=divmod(idx,10);c.rect(895+k*56,277+r*44,46,37,co[i],r=3);idx+=1
    c.text(80,306,740,70,it[0][0],26,'ink',True);c.text(80,385,760,160,str(int(vs[0]))+'%',88,'accent',True);c.text(85,550,730,85,'한 칸은 전체의 1%',20,'muted')
    for i,(lab,v) in enumerate(it):
        x=80+i*1440/len(it);c.rect(x,740,20,20,co[i]);c.text(x+30,718,1440/len(it)-40,65,lab+'  '+str(int(v))+'%',16,'ink',True)
def small_multiple_story(c,d):
    labels=d['labels'];series=d['series'];assert 2<=len(series)<=4 and 3<=len(labels)<=7 and all(len(v)==len(labels) for _,v in series);vs=nums([x for _,v in series for x in v]);assert min(vs)>=0 and max(vs)>0
    mx=max(vs)*1.1;w=680;h=190;c.text(80,275,1400,35,d['unit']+' / 동일 세로 척도',13,'muted')
    for i,(name,v) in enumerate(series):
        row,col=divmod(i,2);x=100+col*745;y=340+row*238;xx=x+25;yy=y+160;length=w-85
        c.text(x,y-31,w,45,name,18,'ink',True);c.line(xx,yy,xx+length,yy,'line',.8);c.line(xx,yy-h*.65,xx+length,yy-h*.65,'line',.6)
        pts=[(xx+length*j/(len(v)-1),yy-vv/mx*h*.65) for j,vv in enumerate(v)]
        for (a,b),(e,fv) in zip(pts,pts[1:]):c.line(a,b,e,fv,'accent' if i==0 else 'muted',2.5)
        for j,(px,py) in enumerate(pts):
            c.circle(px-5,py-5,10,'accent' if i==0 else 'muted');c.text(px-36,py-29,72,25,fmt(v[j]),12,'ink',j==len(v)-1,'center')
            c.text(px-34,yy+7,68,26,labels[j],11,'muted',False,'center')

FUNCTIONS={'slope':slope_story,'bullet':bullet_story,'waffle':waffle_story,'small_multiples':small_multiple_story,'rank':vector_rank,'waterfall':vector_waterfall,'dumbbell':vector_dumbbell,'heatmap':vector_heat,'column':native_column,'line':native_line,'share':vector_share,'roadmap':vector_roadmap,'cover':cover,'architecture':architecture,'donut':donut_story,'scatter':scatter_story,'diverging':diverging}
HTML_TEMPLATE='''<!doctype html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Studio Motion · offline</title><style>
*{box-sizing:border-box}body{margin:0;background:#0b1016;color:#fff;font-family:"Noto Sans CJK KR","Malgun Gothic",sans-serif;min-height:100dvh;display:grid;grid-template-rows:1fr auto;overflow:hidden}main{display:grid;place-items:center;min-height:0;padding:10px}article{display:none;width:min(100%,calc((100dvh - 84px)*16/9));aspect-ratio:16/9;overflow:hidden;box-shadow:0 20px 75px #0008}article.active{display:block}svg{width:100%;height:100%;display:block;font-family:inherit}nav{display:flex;align-items:center;justify-content:center;gap:12px;padding:10px;min-height:60px}button{border:1px solid #718096;background:#18212a;color:#fff;padding:8px 14px;border-radius:5px;cursor:pointer}button:focus-visible{outline:3px solid #7ee2b8;outline-offset:3px}output{min-width:75px;text-align:center;font-variant-numeric:tabular-nums}.active .reveal,.active .text-reveal{animation:appear .52s cubic-bezier(.16,1,.3,1) both;animation-delay:calc(var(--i)*22ms)}.active .text-reveal{animation-name:rise}.active .bar-grow{animation:barwipe .65s cubic-bezier(.16,1,.3,1) both;animation-delay:calc(var(--i)*35ms)}.active .line-reveal{animation:wipe .8s cubic-bezier(.2,.8,.2,1) both}.active .draw{animation:appear .45s ease both}.active .ring-reveal{animation:ringin .78s cubic-bezier(.16,1,.3,1) both;animation-delay:calc(var(--i)*18ms)}@keyframes barwipe{from{clip-path:inset(100% 0 0 0);opacity:.4}to{clip-path:inset(0);opacity:1}}@keyframes ringin{from{opacity:0;filter:blur(5px)}to{opacity:1;filter:blur(0)}}.paused *{animation:none!important}@keyframes appear{from{opacity:0}to{opacity:1}}@keyframes rise{from{opacity:0;transform:translateY(15px)}to{opacity:1;transform:translateY(0)}}@keyframes wipe{from{clip-path:inset(0 100% 0 0)}to{clip-path:inset(0)}}@media(prefers-reduced-motion:reduce){*{animation:none!important}}@media print{body{display:block;overflow:visible;background:#fff}main{display:block;padding:0}article,article.active{display:block;width:100%;break-after:page;box-shadow:none}nav{display:none}*{animation:none!important}@page{size:16in 9in;margin:0}}@media(max-width:550px){nav{gap:5px;flex-wrap:wrap}button{padding:7px 10px}}
</style></head><body><main>%%PAGES%%</main><nav aria-label="발표 제어"><button id="prev">이전</button><output id="count" aria-live="polite"></output><button id="next">다음</button><button id="pause" aria-pressed="false">모션 끄기</button><button id="full">전체화면</button></nav><script>const pages=[...document.querySelectorAll('article')];let n=0;const $=id=>document.getElementById(id);function go(i){n=Math.max(0,Math.min(pages.length-1,i));pages.forEach((p,j)=>{p.classList.toggle('active',j===n);p.setAttribute('aria-hidden',j!==n)});$('count').textContent=`${n+1} / ${pages.length}`;$('prev').disabled=n===0;$('next').disabled=n===pages.length-1}go(0);$('prev').onclick=()=>go(n-1);$('next').onclick=()=>go(n+1);$('pause').onclick=()=>{let off=document.body.classList.toggle('paused');$('pause').setAttribute('aria-pressed',off);$('pause').textContent=off?'모션 켜기':'모션 끄기'};$('full').onclick=()=>document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen().catch(()=>{});document.addEventListener('keydown',e=>{if(e.target.tagName==='BUTTON'&&e.key===' ')return;if(['ArrowRight',' ','PageDown'].includes(e.key)){e.preventDefault();go(n+1)}if(['ArrowLeft','PageUp'].includes(e.key)){e.preventDefault();go(n-1)}if(e.key==='Home')go(0);if(e.key==='End')go(pages.length-1);if(e.key==='Escape'&&document.fullscreenElement)document.exitFullscreen()});</script></body></html>'''
def build(plan,pptx_out,html_out):
    assert plan.get('slides') and isinstance(plan['slides'],list);prs=Presentation();prs.slide_width=f(W);prs.slide_height=f(H);pages=[];seen=set()
    for i,d in enumerate(plan['slides'],1):
        assert d['id'] not in seen and d.get('source') and d.get('title') and d.get('subtitle');seen.add(d['id']);assert d['kind'] in FUNCTIONS
        c=Canvas(prs,d.get('theme','paper'));c.label=d['title'].replace('\n',' ')
        if d['kind'] not in ('cover','donut','scatter'):c.title(d['tag'],d['title'],d['subtitle'],i,d['source'])
        FUNCTIONS[d['kind']](c,d)
        c.done('원문 근거: '+d['source']+'\n설계 데이터: '+json.dumps(d,ensure_ascii=False))
        if d.get('transition',plan.get('transition','none'))=='fade':
            z=OxmlElement('p:transition');z.set('spd','med');z.append(OxmlElement('p:fade'));c.s._element.append(z)
        pages.append(f'<article aria-hidden="true">{c.svg_page()}</article>')
    prs.save(pptx_out);Path(html_out).write_text(HTML_TEMPLATE.replace('%%PAGES%%',''.join(pages)),encoding='utf-8')
if __name__=='__main__':
    a=argparse.ArgumentParser(description=__doc__);a.add_argument('plan');a.add_argument('pptx');a.add_argument('html');a.add_argument('--tokens',help='Local normalized palette or Design Diversity tokens.json; changes the palette of slides using theme=imported');args=a.parse_args();
    if args.tokens: PALETTES['imported']=load_palette(args.tokens)
    build(json.loads(Path(args.plan).read_text(encoding='utf-8')),args.pptx,args.html)
