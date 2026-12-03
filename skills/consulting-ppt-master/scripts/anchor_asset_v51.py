"""Reusable art-integration utility: crop/feather an image for an explicit native anchor.
No semantic claim is inferred from the pixels. No subject segmentation is claimed.
"""
from PIL import Image,ImageOps
import numpy as np
from pathlib import Path

def feather_asset(im,out,edge=.08):
    im=im.convert('RGBA');w,h=im.size;xx=np.arange(w)[None,:];yy=np.arange(h)[:,None]
    alpha=np.minimum(np.minimum(xx/(max(1,w*edge)),(w-1-xx)/(max(1,w*edge))),np.minimum(yy/(max(1,h*edge)),(h-1-yy)/(max(1,h*edge))))
    alpha=np.clip(alpha,0,1);alpha=alpha*alpha*(3-2*alpha)
    im.putalpha(Image.fromarray((alpha*255).astype('uint8')));im.save(out);return Path(out)
