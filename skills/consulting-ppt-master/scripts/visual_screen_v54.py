"""Conservative real-PDF paint-order screen; not a comprehensive occlusion or contrast detector."""
import fitz

def paint_order_risks(page):
    # A late opaque rectangle that covers an earlier text span is a material risk even
    # when extracted PDF text is present. Exclude nonrectangular paths and partial overlays.
    rects=[]
    for d in page.get_drawings():
        items=d.get('items',[])
        if 'f' in d.get('type','') and (d.get('fill_opacity') or 0)>=.98 and len(items)==1 and items[0][0]=='re':
            rects.append((d['seqno'],fitz.Rect(items[0][1])))
    risks=[]
    for span in page.get_texttrace():
        r=fitz.Rect(span['bbox']);area=r.get_area()
        if area<=0 or not span.get('chars'):continue
        for seq,cover in rects:
            if seq>span['seqno'] and (r & cover).get_area()/area>=.96:
                risks.append({'bbox':[round(x,2) for x in r],'text_seq':span['seqno'],'cover_seq':seq});break
    return risks
