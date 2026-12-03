#!/usr/bin/env python3
"""Build 60 editable *fictional* pattern examples. Requires python-pptx 1.0+.
No network calls. This is a gallery generator, not an RFP parser.
"""
from pathlib import Path
import argparse, json, math
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData
from pptx.oxml.xmlchemy import OxmlElement
ROOT=Path(__file__).resolve().parent.parent
PROFILES=json.loads((ROOT/'references/elite-design-profiles.json').read_text())
PATTERNS=json.loads((ROOT/'references/visual-patterns.json').read_text())['patterns']
C={k:v.lstrip('#') for k,v in PROFILES['palette'].items()}
FONT='Noto Sans CJK KR'; W=13.333333; H=7.5

def rgb(v): return RGBColor.from_string(C.get(v,v).lstrip('#'))
def style_text(tf,text,size,color='charcoal',bold=False,align=PP_ALIGN.LEFT):
    tf.clear(); tf.word_wrap=True; tf.margin_left=Inches(.13); tf.margin_right=Inches(.13); tf.margin_top=Inches(.035); tf.margin_bottom=Inches(.035); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    for j,line in enumerate(str(text).split('\n')):
        pp=tf.paragraphs[0] if j==0 else tf.add_paragraph(); pp.alignment=align; pp.space_after=Pt(0); pp.space_before=Pt(0)
        r=pp.add_run(); r.text=line; f=r.font; f.name=FONT; f.size=Pt(int(size)); f.bold=bold; f.color.rgb=rgb(color)
        pr=r._r.get_or_add_rPr(); ea=OxmlElement('a:ea'); ea.set('typeface',FONT); pr.append(ea)
    return tf

def box(s,x,y,w,h,text='',fill='gray',stroke=None,pt=18,fg='charcoal',bold=False,shape=MSO_SHAPE.RECTANGLE,align=PP_ALIGN.CENTER):
    a=s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h)); a.fill.solid(); a.fill.fore_color.rgb=rgb(fill)
    st=a._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}style')
    if st is not None:
        for e in st:
            if e.tag.endswith('effectRef'): e.set('idx','0')
    if stroke: a.line.color.rgb=rgb(stroke); a.line.width=Pt(1)
    else: a.line.fill.background()
    if text: style_text(a.text_frame,text,pt,fg,bold,align)
    return a

def txt(s,x,y,w,h,text,pt=18,fg='charcoal',bold=False,align=PP_ALIGN.LEFT):
    a=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); style_text(a.text_frame,text,pt,fg,bold,align); return a

def line(s,x1,y1,x2,y2,fg='slate',width=1.3,arrow=False):
    a=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),Inches(y1),Inches(x2),Inches(y2)); a.line.color.rgb=rgb(fg); a.line.width=Pt(width)
    if arrow:
        q=OxmlElement('a:tailEnd'); q.set('type','triangle'); a._element.spPr.ln.append(q)
    return a

def link(s,a,b,arrow=False,vertical=False,fg='slate'):
    # rect connection points: top=0,left=1,bottom=2,right=3. All samples use rectangles.
    if vertical: x1,y1=(a.left+a.width/2)/914400,(a.top+a.height)/914400; x2,y2=(b.left+b.width/2)/914400,b.top/914400; i,j=2,0
    else: x1,y1=(a.left+a.width)/914400,(a.top+a.height/2)/914400; x2,y2=b.left/914400,(b.top+b.height/2)/914400; i,j=3,1
    z=line(s,x1,y1,x2,y2,fg,1.5,arrow)
    try: z.begin_connect(a,i); z.end_connect(b,j)
    except (ValueError,IndexError): pass
    return z

def header(s,p):
    dark=p['profile'] in ['D03','D10']; bg='navy' if dark else 'white'; fg='white' if dark else 'charcoal'; muted='line' if dark else 'slate'
    s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(bg)
    txt(s,.52,.22,10,.33,f"ELITE PATTERN LIBRARY   /   {p['group']}   /   {p['id']}   ·   {p['profile']}",10,muted,True)
    box(s,.55,.77,.12,.47,fill='red'); txt(s,.78,.66,11.95,.65,p['name'],31,fg,True)
    txt(s,.75,1.40,11.9,.48,'적용 조건  /  '+p['use_when'],17,muted)
    line(s,.55,1.96,12.78,1.96,'line' if not dark else 'slate',.8)
    line(s,.55,6.88,12.78,6.88,'line' if not dark else 'slate',.8)
    txt(s,.55,6.96,11.75,.35,'가상 예시 · 실제 프로젝트 데이터 아님   |   '+p['guardrail'],10,muted)
    txt(s,12.1,6.96,.65,.35,p['id'],10,muted,True,PP_ALIGN.RIGHT)
    return fg,dark

def row(s,labels,y=3.2,fill='pale_blue',x=.72,w=11.88,h=1.03,arrows=False):
    n=len(labels); gap=.36 if arrows else .18; ww=(w-gap*(n-1))/n; arr=[]
    for j,lab in enumerate(labels): arr.append(box(s,x+j*(ww+gap),y,ww,h,lab,fill if j<n-1 else 'pale_teal',pt=17,bold=True))
    if arrows:
        for a,b in zip(arr,arr[1:]): link(s,a,b,True)
    return arr

def table(s,headers,rows,x=.8,y=2.35,w=11.7,h=4.15,widths=None):
    n=len(headers); t=s.shapes.add_table(len(rows)+1,n, Inches(x),Inches(y),Inches(w),Inches(h)).table
    if widths:
        for col,f in zip(t.columns,widths): col.width=Inches(w*f)
    for r,rr in enumerate([headers]+rows):
        for c,v in enumerate(rr):
            cell=t.cell(r,c); cell.fill.solid(); cell.fill.fore_color.rgb=rgb('navy' if r==0 else ('gray' if r%2 else 'white')); style_text(cell.text_frame,v,15 if r else 14,'white' if r==0 else 'charcoal',r==0,PP_ALIGN.LEFT)
    return t

def chart(s,typ,cats,series,x=1.05,y=2.25,w=11.15,h=4.25):
    data=CategoryChartData(); data.categories=cats
    for name,values in series: data.add_series(name,values)
    ch=s.shapes.add_chart(typ, Inches(x),Inches(y),Inches(w),Inches(h),data).chart
    ch.has_title=False; ch.has_legend=len(series)>1 or typ==XL_CHART_TYPE.DOUGHNUT
    if ch.has_legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.font.size=Pt(13); ch.legend.font.name=FONT
    colors=['blue','teal','slate','amber']
    for j,sr in enumerate(ch.series):
        try:
            sr.format.fill.solid(); sr.format.fill.fore_color.rgb=rgb(colors[j%len(colors)]); sr.format.line.color.rgb=rgb(colors[j%len(colors)])
        except Exception: pass
        if typ==XL_CHART_TYPE.DOUGHNUT:
            for k,point in enumerate(sr.points): point.format.fill.solid(); point.format.fill.fore_color.rgb=rgb(colors[k%len(colors)])
    if typ!=XL_CHART_TYPE.DOUGHNUT:
        ch.value_axis.has_major_gridlines=True; ch.value_axis.major_gridlines.format.line.color.rgb=rgb('line'); ch.value_axis.tick_labels.font.size=Pt(11); ch.value_axis.tick_labels.font.name=FONT; ch.category_axis.tick_labels.font.size=Pt(13); ch.category_axis.tick_labels.font.name=FONT
        if typ not in (XL_CHART_TYPE.LINE_MARKERS,): ch.value_axis.minimum_scale=0
    plot=ch.plots[0]
    if typ not in (XL_CHART_TYPE.LINE_MARKERS,):
        plot.has_data_labels=True; plot.data_labels.font.size=Pt(13); plot.data_labels.font.name=FONT
        if typ==XL_CHART_TYPE.DOUGHNUT: plot.data_labels.show_percentage=True; plot.data_labels.show_value=False
    return ch

def tree(s,top='상위 목표',children=('영역 A','영역 B','영역 C'),bottom=None):
    a=box(s,4.65,2.24,4.0,.76,top,'navy',pt=18,fg='white',bold=True)
    arr=row(s,children,3.64,x=1.05,w=11.2,h=.93)
    for b in arr: link(s,a,b,False,True)
    if bottom: box(s,1.05,5.23,11.2,.78,bottom,'gray',pt=17,bold=True)

def layers(s,names,x=.9,y=2.35,w=11.5,h=.68,fill='pale_blue',dark=False):
    for j,n in enumerate(names): box(s,x,y+j*(h+.14),w,h,n,'dark_panel' if dark else (fill if j%2==0 else 'pale_teal'),pt=16,fg='white' if dark else 'charcoal',bold=j==0)

def matrix(s,labels,values,x=2.2,y=2.75,w=8.8,h=3.3):
    nr=len(values); nc=len(values[0]); cw=w/nc; rh=h/nr
    for j in range(nc): txt(s,x+j*cw,y-.43,cw,.36,f'단계 {j+1}',13,'slate',True,PP_ALIGN.CENTER)
    for i,rr in enumerate(values):
        txt(s,.62,y+i*rh,1.48,rh,labels[i],14,'charcoal',True,PP_ALIGN.RIGHT)
        for j,v in enumerate(rr):
            fill={0:'gray',1:'pale_teal',2:'pale_amber',3:'pale_blue'}[v]; lab={0:'미확인',1:'확인',2:'보완',3:'검토'}[v]; box(s,x+j*cw+.04,y+i*rh+.04,cw-.08,rh-.08,lab,fill,pt=14)

def timeline(s,labels,detail=None):
    x=.95; y=4.05; n=len(labels); step=11.35/(n-1); line(s,x,y,x+11.35,y,'navy',2)
    for j,lab in enumerate(labels):
        xx=x+j*step; box(s,xx-.11,y-.11,.22,.22,fill='red' if j==n-1 else 'blue',shape=MSO_SHAPE.OVAL)
        x0=min(max(.58,xx-1.25),10.1); txt(s,x0,2.75 if j%2==0 else 4.35,2.6,.72,lab,17,'charcoal',True,PP_ALIGN.CENTER)
        if detail: txt(s,x0,3.48 if j%2==0 else 5.13,2.6,.52,detail[j],12,'slate',False,PP_ALIGN.CENTER)

def render_pattern(s,p):
    fg,dark=header(s,p); r=p['renderer']
    if r=='house':
        box(s,2.25,2.23,8.8,.72,'상위 목표  /  서비스 연속성','navy',pt=20,fg='white',bold=True)
        row(s,['표준 설계','업무 연계','검증 체계'],3.2,h=1.63); box(s,.72,5.2,11.88,.85,'공통 기반  |  품질 · 보안 · 관리','gray',pt=18,bold=True)
    elif r in ('hub','spoke','context'):
        cen=box(s,4.91,3.67,3.5,1.08,{'hub':'핵심 가치','spoke':'공통 기준','context':'대상 시스템'}[r],'navy',pt=21,fg='white',bold=True)
        for x,y,l in [(1,2.42,'대상 A'),(9.72,2.42,'대상 B'),(1,5.15,'대상 C'),(9.72,5.15,'대상 D')]:
            b=box(s,x,y,2.6,.85,l,'pale_blue',pt=17,bold=True); line(s,(b.left+b.width/2)/914400,(b.top+b.height/2)/914400,(cen.left+cen.width/2)/914400,(cen.top+cen.height/2)/914400,'slate',1.2)
        # bring connected nodes above lines so labels remain visible
        for a in [cen]+[z for z in s.shapes if z.has_text_frame and z.text in ['대상 A','대상 B','대상 C','대상 D']]: a._element.getparent().append(a._element)
    elif r=='pillars':
        for j,(n,d) in enumerate([('01','표준화'),('02','연속성'),('03','검증성')]):
            x=.85+4.15*j; txt(s,x,2.3,3.65,1.2,n,64,'blue',True); line(s,x,3.65,x+3.65,3.65,'line'); txt(s,x,3.85,3.65,.75,d,25,'charcoal',True); txt(s,x,4.85,3.65,.8,'동등한 추진 영역',16,'slate')
    elif r=='tree': tree(s,'목표',['정책','기술','운영'],'공통 확인 기준')
    elif r=='canvas': chart(s,XL_CHART_TYPE.LINE_MARKERS,['기준 A','기준 B','기준 C','기준 D'],[('대안 A',[2,4,3,4]),('대안 B',[3,2,4,3])]); txt(s,1,6.48,11,.28,'공통 가상 평가척도: 1~5',11,'slate')
    elif r in ('chain','steps','state','trace'):
        labs={'chain':['조사','분석','설계','검증'],'steps':['입력 확인','자료 분석','결과 작성','검토'],'state':['접수','검토 중','승인','완료'],'trace':['요구사항 ID','산출물 위치','검사기준','증적'] }[r]
        a=row(s,labs,3.42,arrows=r!='trace');
        if r=='trace':
            for b,c in zip(a,a[1:]): link(s,b,c,False)
        for j in range(len(labs)): txt(s,.75+j*3.05,2.65,2.8,.55,f'{j+1:02}',28,'blue',True)
        if r=='state': txt(s,.8,5.05,11.6,.6,'전이 조건: 접수 확인 / 검토 완료 / 승인 기록 (예시)',16,'slate')
        elif r=='trace': txt(s,.8,5.05,11.6,.6,'대응관계 추적이며 검사 합격을 의미하지 않음',16,'slate')
        else: box(s,.72,5.2,11.88,.75,'단계별 확인 결과 기록','gray',pt=16)
    elif r=='portfolio':
        for j,(head,a,b) in enumerate([('전략 A','표준 원칙','범위 정의'),('전략 B','목표 설계','검토 결과'),('전략 C','이행 계획','검증 기준')]):
            x=.8+j*4.13; box(s,x,2.4,3.86,.62,head,'navy',fg='white',pt=18,bold=True); box(s,x,3.2,3.86,1.24,'A'+str(j+1)+'  /  '+a,'pale_blue',pt=17); box(s,x,4.62,3.86,1.24,'B'+str(j+1)+'  /  '+b,'pale_teal',pt=17)
    elif r=='deliver':
        for j,(head,a,b) in enumerate([('분석','현황분석서','이슈 목록'),('설계','목표모델','상세설계서'),('이행','이행계획','검토 결과')]):
            x=.85+j*4.12; txt(s,x,2.22,3.7,.65,head,24,'navy',True); line(s,x,2.92,x+3.7,2.92,'line'); box(s,x,3.18,3.7,1.28,a,'pale_blue',pt=17,shape=MSO_SHAPE.FOLDED_CORNER); box(s,x,4.62,3.7,1.28,b,'pale_teal',pt=17,shape=MSO_SHAPE.FOLDED_CORNER)
    elif r=='mapping': table(s,['공통 원칙','대상 A','대상 B'],[['일관성','기준 확인','기준 확인'],['검증성','기록 확보','기록 확보'],['예외 관리','개별 검토','개별 검토']])
    elif r=='pyramid':
        for j,(x,w,l) in enumerate([(4.7,3.9,'목표'),(3.1,7.1,'전략 수준'),(1.5,10.3,'세부 활동 수준')]): box(s,x,2.4+j*1.22,w,.98,l,['navy','blue','pale_blue'][j],pt=22,fg='white' if j<2 else 'charcoal',bold=True)
    elif r=='issue': table(s,['관찰 이슈','확인된 원인','검토 과제'],[['기준 누락','기준서 미정리','기준 정리'],['기록 불일치','항목명 불일치','기록 매핑'],['검토 지연','확인 필요','원인 확인']],widths=[.32,.34,.34])
    elif r=='swim':
        for j,(label,yy) in enumerate([('요청자',2.6),('검토자',3.82),('승인자',5.04)]):
            box(s,.8,yy,1.55,1.02,label,'navy',pt=15,fg='white',bold=True); box(s,2.5,yy,9.9,1.02,fill='gray')
        a=box(s,2.75,2.79,2.3,.64,'신청','pale_blue',pt=15); b=box(s,5.6,4.01,2.3,.64,'검토','pale_teal',pt=15); c=box(s,9.25,5.23,2.6,.64,'승인','pale_blue',pt=15); link(s,a,b,True); link(s,b,c,True)
    elif r=='blueprint':
        for j,(lab,yy) in enumerate([('이용자',2.4),('업무 처리',3.73),('지원 시스템',5.06)]):
            txt(s,.75,yy,2.3,.65,lab,17,'navy',True); line(s,3.1,yy+1.04,12.4,yy+1.04,'line')
        for j,labels in enumerate([['신청','상태 확인','결과 확인'],['접수','검토','통보'],['입력 기록','처리 기록','결과 보존']]):
            for k,lab in enumerate(labels): box(s,3.1+k*3.12,2.4+j*1.33,2.92,.76,lab,['pale_blue','gray','pale_teal'][j],pt=15)
    elif r=='journey':
        for j,(step,desc,obs) in enumerate([('탐색','정보 탐색','접근 경로'),('이용','서비스 이용','처리 시간'),('종료','이용 종료','완료 여부')]):
            x=.9+j*4.14; txt(s,x,2.26,3.65,.65,f'0{j+1}  {step}',24,'navy',True); line(s,x,3.02,x+3.65,3.02,'blue',2); txt(s,x,3.3,3.65,.62,desc,19,'charcoal',True); box(s,x,4.3,3.65,1.35,'관찰 항목\n'+obs,'gray',pt=16)
        txt(s,.9,6.1,11.45,.43,'개선 검토는 실제 이용자 조사 결과를 근거로 수행',13,'slate')
    elif r=='lifecycle':
        heads={'swim':['수행 주체','접수','검토','확정'],'blueprint':['지원 계층','요청','처리','완료'],'journey':['관찰 축','탐색','이용','종료'],'lifecycle':['관리기준','계획','실행','검토']}[r]
        rr={'swim':[['요청자','신청','보완','결과 확인'],['검토자','접수','검토','결과 기록'],['승인자','—','—','승인']], 'blueprint':[['이용자','신청','상태 확인','결과 확인'],['업무','접수','검토','통보'],['지원','입력 기록','처리 기록','결과 보존']], 'journey':[['행동','정보 탐색','서비스 이용','이용 종료'],['관찰','접근 경로','처리 시간','완료 여부'],['개선 검토','검색성','사용성','안내성']], 'lifecycle':[['기준','범위 확인','기준 적용','결과 점검'],['책임','계획 담당','실행 담당','검토 담당'],['기록','계획서','실행 기록','검토 결과']]}[r]; table(s,heads,rr,widths=[.25]*4)
    elif r=='decision':
        a=box(s,.85,3.65,1.7,.78,'접수','pale_blue',pt=16,shape=MSO_SHAPE.ROUNDED_RECTANGLE); b=box(s,3.05,3.48,3.1,1.12,'조건 충족?','navy',pt=17,fg='white',shape=MSO_SHAPE.DIAMOND); c=box(s,7.0,2.52,3.3,.85,'검토 완료','pale_teal',pt=17); d=box(s,7.0,4.95,3.3,.85,'보완 요청','pale_amber',pt=17); e=box(s,11.0,2.52,1.3,.85,'종료','gray',pt=15,shape=MSO_SHAPE.ROUNDED_RECTANGLE); line(s,2.55,4.04,3.05,4.04,'slate',1.5,True); line(s,6.15,4.04,7,2.95,'teal',1.5,True); line(s,6.15,4.04,7,5.37,'amber',1.5,True); line(s,10.3,2.95,11,2.95,'teal',1.5,True); txt(s,6.2,3.02,.8,.4,'예',12,'teal'); txt(s,6.05,4.6,.95,.4,'아니오',12,'amber')
    elif r=='dtree':
        a=box(s,4.8,2.27,3.75,.75,'1차 조건 검토','navy',pt=18,fg='white',bold=True); b=box(s,1.45,3.6,4.4,.76,'조건 A 충족','pale_teal',pt=17); c=box(s,7.48,3.6,4.4,.76,'조건 A 미충족','pale_amber',pt=17); link(s,a,b,False,True); link(s,a,c,False,True)
        for j,(x,lab) in enumerate([(1.0,'조건 B 충족\n대안 1'),(4.12,'조건 B 미충족\n대안 2'),(8.04,'추가 검토\n판단 보류')]): box(s,x,5.06,3.1,1.16,lab,'gray',pt=16)
        line(s,3.65,4.36,2.55,5.06,'slate'); line(s,3.65,4.36,5.67,5.06,'slate'); line(s,9.68,4.36,9.59,5.06,'slate')
    elif r=='branch':
        a=box(s,4.86,2.4,3.6,.9,'조건 충족 여부','navy',pt=18,fg='white',bold=True,shape=MSO_SHAPE.DIAMOND)
        b=box(s,1.25,4.25,4.0,1.1,'예  /  후속 진행','pale_teal',pt=20,bold=True); c=box(s,8.08,4.25,4.0,1.1,'아니오  /  보완 검토','pale_amber',pt=20,bold=True)
        line(s,5.1,3.12,3.25,4.25,'teal',1.6,True); line(s,8.2,3.12,10.08,4.25,'amber',1.6,True); txt(s,3.12,3.35,1.8,.4,'충족',13,'teal',True); txt(s,8.48,3.35,1.8,.4,'미충족',13,'amber',True)
        if r=='dtree': txt(s,1.25,5.55,10.83,.6,'판단 기준의 확정 여부를 별도로 기록',16,'slate')
    elif r=='ipo':
        a=box(s,.9,2.6,3.15,2.65,'INPUT\n원문 자료\n확정 기준','pale_blue',pt=20,bold=True); b=box(s,4.62,2.6,4.1,2.65,'PROCESS\n분석 및 검토\n대응관계 정리','navy',pt=20,fg='white',bold=True); c=box(s,9.28,2.6,3.15,2.65,'OUTPUT\n설계 결과\n검증 근거','pale_teal',pt=20,bold=True); link(s,a,b,True); link(s,b,c,True); txt(s,.9,5.65,11.5,.6,'검증 지점: 원문 근거와 산출물의 정합성',17,'slate')
    elif r=='loop':
        a=row(s,['작성','검토','결과 기록'],3.05,arrows=True); line(s,11.8,4.12,11.8,5.45,'teal'); line(s,11.8,5.45,1.5,5.45,'teal'); line(s,1.5,5.45,1.5,4.12,'teal',1.5,True); txt(s,4.3,5.52,4.7,.45,'보완 필요 시 재검토',16,'teal',True,PP_ALIGN.CENTER)
    elif r=='layers': layers(s,['서비스 접점','응용 기능','플랫폼','데이터 관리','공통 운영 기반'],y=2.28)
    elif r=='dual':
        txt(s,4.4,2.17,4.55,.55,'서비스 접속 계층',18,'white',True,PP_ALIGN.CENTER)
        for x,title in [(1.1,'주센터'),(7.08,'DR센터')]:
            box(s,x,3.0,5.15,3.2,fill='dark_panel',stroke='slate'); txt(s,x+.15,3.08,4.85,.44,title,20,'white',True,PP_ALIGN.CENTER)
            for j,l in enumerate(['AP 계층','플랫폼 계층','데이터 계층']): box(s,x+.3,3.72+j*.72,4.55,.55,l,'navy',stroke='slate',pt=15,fg='white')
        line(s,6.25,5.43,7.08,5.43,'line',1.5); txt(s,3.9,6.3,5.5,.35,'센터 간 데이터 연계 방식 검토 (개념)',12,'line',False,PP_ALIGN.CENTER)
    elif r=='deployment':
        for j,(title,lab) in enumerate([('위치 A','실행 노드 A'),('위치 B','실행 노드 B')]):
            x=.85+j*6.3; box(s,x,2.55,5.5,3.65,fill='gray',stroke='line'); txt(s,x+.2,2.68,5.1,.5,title,20,'navy',True); box(s,x+.45,3.58,4.6,1.02,lab,'pale_blue',pt=18,bold=True,shape=MSO_SHAPE.CUBE); box(s,x+.45,4.85,4.6,.73,'저장 / 운영 기반','pale_teal',pt=15)
        txt(s,.85,6.35,11.6,.34,'개념 배치: 물리 위치 및 수량은 별도 설계에서 확정',12,'slate')
    elif r in ('network','trust'):
        fill='dark_panel' if dark else 'gray'; tfg='white' if dark else 'charcoal'
        for j,(name,lab) in enumerate([('접속 영역','접속 경계'),('서비스 영역','응용 구성'),('데이터 영역','저장 구성')]):
            x=.82+4.0*j; box(s,x,2.65,3.78,3.55,fill=fill,stroke='slate' if dark else 'line'); txt(s,x+.1,2.85,3.58,.55,name,19,tfg,True,PP_ALIGN.CENTER); box(s,x+.37,4.1,3.04,1.15,lab,'navy' if dark else 'pale_blue',pt=16,fg=tfg,bold=True)
        if r=='network': line(s,4.6,4.65,4.82,4.65,'blue',2); line(s,8.6,4.65,8.82,4.65,'blue',2)
        elif r=='trust': txt(s,1,6.36,11.5,.34,'신뢰 경계별 통제 적용 검토  |  인증 또는 실제 연계를 의미하지 않음',11,'line',False,PP_ALIGN.CENTER)
        else: txt(s,.85,6.35,11.6,.34,'영역별 배치 위치는 실제 설계에서 확정',11,'slate')
    elif r=='iso':
        for j,(l,x) in enumerate([('접속 계층',1.15),('처리 계층',5.0),('저장 계층',8.85)]):
            # native cube has editable front label
            box(s,x,3.0,3.1,2.4,l,['pale_blue','pale_teal','gray'][j],stroke='slate',pt=17,bold=True,shape=MSO_SHAPE.CUBE)
        txt(s,1.1,5.65,11.1,.58,'개념적 공간 구성  |  장비 수량이나 물리 배치 확정 아님',16,'slate',False,PP_ALIGN.CENTER)
    elif r=='dataflow':
        a=box(s,.85,3.1,2.7,1.4,'원천 데이터','pale_blue',pt=18,bold=True,shape=MSO_SHAPE.CAN); b=box(s,4.6,3.1,3.8,1.4,'정규화 / 검증','navy',pt=18,fg='white',bold=True); c=box(s,9.5,3.1,2.7,1.4,'결과 저장','pale_teal',pt=18,bold=True,shape=MSO_SHAPE.CAN); line(s,3.55,3.8,4.6,3.8,'blue',1.6,True); line(s,8.4,3.8,9.5,3.8,'blue',1.6,True); txt(s,1,5.1,11.4,.7,'전달 정보: 정의된 입력 / 검증 결과 (예시)',17,'slate')
    elif r=='dependency': tree(s,'서비스 A',['지원 기능 B','지원 기능 C','지원 기능 D'],'연결선: 의존 관계(전달 순서 아님)')
    elif r=='bar': chart(s,XL_CHART_TYPE.BAR_CLUSTERED,['항목 A','항목 B','항목 C'],[('건수',[32,48,64])])
    elif r=='stack': chart(s,XL_CHART_TYPE.COLUMN_STACKED,['기간 1','기간 2','기간 3'],[('구성 A',[20,22,25]),('구성 B',[12,18,23])])
    elif r=='donut': chart(s,XL_CHART_TYPE.DOUGHNUT,['A','B','C'],[('구성 비중',[40,35,25])],x=2.1,w=9.1)
    elif r=='waterfall':
        vals=[('기준',0,50),('증가',50,20),('감소',60,10),('최종',0,60)]; base=6.1; scale=.048
        for j,(n,b,v) in enumerate(vals):
            x=1.5+j*2.85; box(s,x,base-(b+v)*scale,1.65,v*scale,fill='blue' if j in [0,3] else ('teal' if j==1 else 'amber')); txt(s,x,base-(b+v)*scale-.48,1.65,.4,('−' if j==2 else '+' if j==1 else '')+str(v),18,'charcoal',True,PP_ALIGN.CENTER); txt(s,x,6.18,1.65,.42,n,14,'slate',True,PP_ALIGN.CENTER)
        line(s,1.1,base,12.2,base,'slate')
    elif r=='bump':
        # rank 1 at top; positions are fictional and have no ties
        ranks=[[1,2,1],[2,1,3],[3,3,2]]; xx=[2.65,6.6,10.6]; yy=lambda q:2.8+(q-1)*1.36
        for j,n in enumerate(['기간 1','기간 2','기간 3']): txt(s,xx[j]-.65,2.12,1.3,.42,n,14,'slate',True,PP_ALIGN.CENTER)
        for k,rr in enumerate(ranks):
            col=['blue','teal','amber'][k]
            for j in range(2): line(s,xx[j],yy(rr[j]),xx[j+1],yy(rr[j+1]),col,2.5)
            for j,q in enumerate(rr): box(s,xx[j]-.16,yy(q)-.16,.32,.32,fill=col,shape=MSO_SHAPE.OVAL)
            txt(s,1.1,yy(rr[0])-.2,1.2,.4,['A','B','C'][k],16,col,True,PP_ALIGN.RIGHT)
        for q in range(1,4): txt(s,11.05,yy(q)-.2,1.15,.4,f'{q}위',14,'slate')
    elif r=='heat': matrix(s,['기준 A','기준 B','기준 C','기준 D'],[[1,2,0,1],[1,1,3,0],[2,1,1,3],[0,3,2,1]])
    elif r=='coverage':
        for j,(n,v) in enumerate([('REQ-A',3),('REQ-B',2),('REQ-C',1),('REQ-D',0)]):
            y=2.47+j*.88; txt(s,.85,y,2.15,.58,n,18,'navy',True)
            for k in range(3): box(s,3.15+k*2.23,y+.04,2.08,.48,fill='teal' if k<v else 'gray')
            txt(s,10.0,y,2.35,.58,f'{v}/3 직접 반영',15,'slate',True,PP_ALIGN.RIGHT)
        txt(s,3.15,6.3,9.2,.34,'가상 세부조건 기준 / 회색은 직접 반영 미확인',12,'slate')
    elif r in ('scatter','bubble'):
        if r=='scatter':
            data=XyChartData(); ser=data.add_series('가상 관측값'); [ser.add_data_point(x,y) for x,y in [(1,3),(2,4),(3,2),(4,6),(5,5),(6,7)]]; typ=XL_CHART_TYPE.XY_SCATTER
        else:
            data=BubbleChartData(); ser=data.add_series('가상 관측값'); [ser.add_data_point(x,y,z) for x,y,z in [(1,3,12),(2,5,20),(4,2,10),(5,6,30),(7,4,16)]]; typ=XL_CHART_TYPE.BUBBLE
        ch=s.shapes.add_chart(typ,Inches(1.0),Inches(2.35),Inches(11.2),Inches(4.1),data).chart; ch.has_title=False; ch.has_legend=False
        if r=='scatter':
            sr=ch.series[0]; sr.marker.style=XL_MARKER_STYLE.CIRCLE; sr.marker.size=10; sr.marker.format.fill.solid(); sr.marker.format.fill.fore_color.rgb=rgb('blue'); sr.marker.format.line.color.rgb=rgb('blue')
        for ax in [ch.category_axis,ch.value_axis]: ax.minimum_scale=0; ax.tick_labels.font.size=Pt(12)
        txt(s,1.05,6.47,11.1,.3,'X: 가상 척도 A / Y: 가상 척도 B'+(' / 면적: 가상 규모' if r=='bubble' else ''),11,'slate')
    elif r=='dumbbell':
        for j,(a,b) in enumerate([(18,35),(26,48),(35,62)]):
            y=3+j*1.08; txt(s,.8,y-.3,1.9,.6,f'항목 {j+1}',16,'charcoal',True); x=lambda n:3.0+n*.135; line(s,3,y,12,y,'line',1); line(s,x(a),y,x(b),y,'slate',2); box(s,x(a)-.12,y-.12,.24,.24,fill='blue',shape=MSO_SHAPE.OVAL); box(s,x(b)-.12,y-.12,.24,.24,fill='teal',shape=MSO_SHAPE.OVAL); txt(s,x(a)-.35,y-.6,.7,.4,str(a),13,'blue',True,PP_ALIGN.CENTER); txt(s,x(b)-.35,y+.15,.7,.4,str(b),13,'teal',True,PP_ALIGN.CENTER)
        txt(s,3,6.08,9,.4,'공통 수치 척도   |   파랑: 기준 A   /   틸: 기준 B',13,'slate')
    elif r=='small':
        for j,vals in enumerate([[2,3,5,4],[5,4,4,6],[3,5,2,3]]):
            ch=chart(s,XL_CHART_TYPE.LINE_MARKERS,['1','2','3','4'],[(f'계열 {j+1}',vals)],x=.65+j*4.1,y=2.7,w=4.0,h=3.45); ch.value_axis.minimum_scale=0; ch.value_axis.maximum_scale=7; txt(s,.7+j*4.1,2.18,3.9,.42,f'계열 {j+1}',16,'charcoal',True,PP_ALIGN.CENTER)
    elif r=='before':
        for j,(title,labels) in enumerate([('AS-IS / 현행',['개별 기준','분산 기록','수작업 대조']),('TO-BE / 제안',['공통 기준','통합 기록','추적성 검토'])]):
            x=.9+j*6.25; txt(s,x,2.25,5.55,.7,title,22,'navy',True); layers(s,labels,x=x,y=3.15,w=5.3,h=.78,fill='pale_blue' if not j else 'pale_teal')
        line(s,6.67,2.4,6.67,6.2,'line')
    elif r in ('gap','alternatives','score','raci'):
        heads,rr={'gap':(['기준','현황','갭'],[['정의','확인','없음'],['추적','부분 확인','보완'],['검증','미확인','확인 필요']]),'alternatives':(['비교 축','대안 A','대안 B'],[['운영 방식','유형 A','유형 B'],['전환 조건','조건 A','조건 B'],['비용','추가 확인','추가 확인']]),'score':(['평가 기준','가상 대안 A','가상 대안 B'],[['기준 1 / 5점','4','3'],['기준 2 / 5점','3','5'],['기준 3 / 5점','2','4']]),'raci':(['활동','역할 A','역할 B','역할 C'],[['계획','R','A','C'],['수행','A','R','I'],['검토','C','R','A']])}[r]; table(s,heads,rr)
    elif r in ('matrix','risk','priority'):
        x=3.1; y=2.6; w=8.65; h=3.8
        for i in range(2):
            for j in range(2): box(s,x+j*w/2,y+i*h/2,w/2-.05,h/2-.05,['pale_blue','pale_amber','gray','pale_teal'][i*2+j],fill=['pale_blue','pale_amber','gray','pale_teal'][i*2+j],pt=13)
        # overwrite accidental redundant text with no labels via separate axes; named categories only
        for a in list(s.shapes):
            if a.has_text_frame and a.text in ('pale_blue','pale_amber','gray','pale_teal'): a.text_frame.clear()
        txt(s,.65,3.4,2.25,.8,'영향 높음' if r=='risk' else '축 Y 높음',15,'slate',True,PP_ALIGN.RIGHT); txt(s,.65,5.25,2.25,.8,'영향 낮음' if r=='risk' else '축 Y 낮음',15,'slate',True,PP_ALIGN.RIGHT)
        txt(s,3.1,6.42,4.3,.35,'축 X 낮음',12,'slate',True,PP_ALIGN.CENTER); txt(s,7.45,6.42,4.3,.35,'축 X 높음',12,'slate',True,PP_ALIGN.CENTER)
        for j,(xx,yy) in enumerate([(4.45,3.45),(9.2,3.3),(5.4,5.52),(10.5,5.2)]): box(s,xx,yy,.58,.58,chr(65+j),'navy',pt=16,fg='white',bold=True,shape=MSO_SHAPE.OVAL)
    elif r=='cost':
        txt(s,.95,2.4,4.6,1.3,'100',78,'navy',True); txt(s,.95,3.9,4.6,.62,'가상 비용 합계 / 단위',18,'slate');
        for j,(n,v) in enumerate([('인프라',45),('운영',30),('기타',25)]):
            y=2.6+j*1.14; txt(s,5.3,y,2.25,.5,n,17,'charcoal',True); box(s,7.65,y+.1,v*.085,.38,fill=['blue','teal','slate'][j]); txt(s,11.55,y,1,.55,str(v),19,'navy',True,PP_ALIGN.RIGHT)
    elif r=='roadmap':
        for j,(period,lab,desc) in enumerate([('M1~M2','분석','현황 확인'),('M2~M3','설계','목표 검토'),('M3~M4','이행','계획 수립')]):
            x=.85+j*4.16; txt(s,x,2.3,3.8,.5,period,19,'blue',True); box(s,x,3.03,3.75,2.35,lab+'\n'+desc,'navy' if j==1 else 'pale_blue',pt=23,fg='white' if j==1 else 'charcoal',bold=True); txt(s,x,5.65,3.8,.54,'검토 지점 '+str(j+1),14,'slate')
    elif r=='timeline': timeline(s,['M1','M2','M3','M4'],['현황 확인','설계 검토','계획 수립','결과 검증'])
    elif r=='gantt':
        x=3.25; y=2.68; cw=1.4
        for j in range(6): txt(s,x+j*cw,y-.48,cw,.4,f'M{j+1}',14,'slate',True,PP_ALIGN.CENTER)
        for j,(lab,start,end) in enumerate([('현황 확인',0,2),('분석',1,3),('설계',2,5),('검증',4,6)]):
            yy=y+j*.87; txt(s,.85,yy,2.2,.65,lab,16,'charcoal',True,PP_ALIGN.RIGHT); box(s,x,yy,6*cw,.64,fill='gray'); box(s,x+start*cw,yy+.12,(end-start)*cw,.4,fill=['blue','teal','blue','teal'][j]);
        txt(s,3.25,6.37,8.4,.32,'가상 월 단위 일정  |  실제 계약 일정 아님',11,'slate')
    elif r=='gate':
        a=row(s,['분석','설계','검증'],3.05,arrows=True)
        for j,b in enumerate(a): txt(s,(b.left)/914400,4.38,b.width/914400,.65,['G1 / 범위 확인','G2 / 설계 검토','G3 / 결과 확인'][j],16,'slate',True,PP_ALIGN.CENTER)
        box(s,.72,5.35,11.88,.62,'Gate 기준은 계약/합의에 따라 확정','gray',pt=15)
    elif r=='dashboard':
        for j,(v,l) in enumerate([('48','가상 완료 건'),('12','가상 잔여 건'),('80%','가상 완료율')]):
            x=.9+j*4.15; txt(s,x,2.3,3.7,1.3,v,56,'navy',True); txt(s,x,3.65,3.7,.55,l,17,'slate'); line(s,x,4.3,x+3.65,4.3,'line')
        box(s,.9,5.05,11.5,.45,fill='gray'); box(s,.9,5.05,9.2,.45,fill='teal'); txt(s,.9,5.65,11.5,.5,'분모 60건 / 가상 기준시점 T0',15,'slate')
    elif r=='hero':
        txt(s,.85,2.1,6.9,2.15,'60',100,'white',True); txt(s,.9,4.35,6.8,.8,'가상 대상 건수',30,'white',True); line(s,7.7,2.55,7.7,5.95,'slate'); txt(s,8.05,2.8,4.2,1.0,'48건',38,'white',True); txt(s,8.05,3.8,4.2,.55,'완료 예시',17,'line'); txt(s,8.05,4.55,4.2,1,'12건',38,'white',True); txt(s,8.05,5.55,4.2,.55,'잔여 예시',17,'line')
    elif r=='bento':
        box(s,.9,2.35,6.1,3.95,'핵심 판단\n공통 설계 기준의 일관성','navy',pt=25,fg='white',bold=True); box(s,7.2,2.35,5.18,1.85,'보조 설명 A\n업무 적용 범위','pale_blue',pt=19,bold=True); box(s,7.2,4.4,5.18,1.9,'보조 설명 B\n검증 지점','pale_teal',pt=19,bold=True)
    else: raise ValueError(r)
    s.notes_slide.notes_text_frame.text=f"{p['id']} / {p['name']} / {p['logic_layout']} / {p['profile']}\n사용 조건: {p['use_when']}\n주의: {p['guardrail']}\n가상 예시. 실제 자료로 교체 후 사용."

def build(out):
    prs=Presentation(); prs.slide_width=Inches(W); prs.slide_height=Inches(H)
    for p in PATTERNS: render_pattern(prs.slides.add_slide(prs.slide_layouts[6]),p)
    prs.save(str(out)); print(f'{len(prs.slides)} slides -> {out}')
if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('--output',type=Path,default=ROOT/'assets/elite-pattern-gallery.pptx'); a=ap.parse_args(); build(a.output)
