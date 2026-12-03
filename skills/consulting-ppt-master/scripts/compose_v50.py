"""APEX V5 composition-first background builder: raster art is decorative, native labels are authoritative.
Coordinates are 1280x720 virtual slide pixels; each background is generated from art windows, gradients and registered design primitives.
"""
from PIL import Image,ImageDraw,ImageOps,ImageFilter,ImageEnhance
import numpy as np
from pathlib import Path
import math
S=1.5

def rgb(c): return tuple(bytes.fromhex(c.lstrip('#')))
def gradient(w,h,a,b):
 t=np.linspace(0,1,w)[None,:,None]; a=np.array(rgb(a));b=np.array(rgb(b)); return Image.fromarray(np.broadcast_to(a*(1-t)+b*t,(h,w,3)).astype('uint8'))
def compose(path,canvas,theme,windows,art,decor=None):
 w,h=canvas; W,H=round(w*S),round(h*S); dark=theme=='dark'; bg=gradient(W,H,'071B36' if dark else 'F9FCFF','0B3655' if dark else 'DCEBF5');
 # A restrained fine grid for clean blank negative space; artwork windows cover it.
 draw=ImageDraw.Draw(bg)
 for x in range(0,W,90):draw.line((x,0,x,H),fill=rgb('102B43' if dark else 'E7F0F7'),width=1)
 for y in range(0,H,90):draw.line((0,y,W,y),fill=rgb('102B43' if dark else 'E7F0F7'),width=1)
 for v in windows:
  x,y,bw,bh=[round(v[k]*S) for k in ('x','y','w','h')];im=art[v['art']];
  if 'crop' in v: im=im.crop(tuple(round(im.size[j%2]*q) for j,q in enumerate(v['crop'])))
  im=ImageOps.fit(im,(bw,bh),Image.Resampling.LANCZOS,centering=tuple(v.get('center',[.5,.5])))
  if v.get('brightness',1)!=1:im=ImageEnhance.Brightness(im).enhance(v['brightness'])
  # each fade is a normalized edge width, not a global dimming layer
  a=np.ones((bh,bw),float);xx=np.arange(bw)[None,:];yy=np.arange(bh)[:,None]
  for side,f in v.get('fade',{}).items():
   q={'left':xx/max(1,bw*f),'right':(bw-1-xx)/max(1,bw*f),'top':yy/max(1,bh*f),'bottom':(bh-1-yy)/max(1,bh*f)}[side];a=np.minimum(a,np.clip(q,0,1))
  if v.get('round',0):
   mask=Image.new('L',(bw,bh));ImageDraw.Draw(mask).rounded_rectangle((0,0,bw-1,bh-1),radius=round(v['round']*S),fill=255);a=np.minimum(a,np.array(mask)/255)
  a*=v.get('opacity',1);bg.paste(im,(x,y),Image.fromarray((a*255).astype('uint8'),'L'))
 # lower citation zone always calm, so editable source annotations do not disappear into art.
 if h<650:
  draw=ImageDraw.Draw(bg); draw.rectangle((0,round((h-27)*S),W,H),fill=rgb('F1F6FA'))
  draw.line((0,round((h-27)*S),W,round((h-27)*S)),fill=rgb('CADFEA'),width=2)
 if decor:decor(bg,draw,S)
 bg.save(path,quality=95,subsampling=0)
 return path

if __name__=='__main__':
 import argparse,json
 p=argparse.ArgumentParser();p.add_argument('plan');p.add_argument('--output',required=True);a=p.parse_args();f=Path(a.plan);m=json.loads(f.read_text()); art={k:Image.open(f.parent/v).convert('RGB') for k,v in m['art'].items()};compose(a.output,tuple(m['canvas']),m['theme'],m['windows'],art)
