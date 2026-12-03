#!/usr/bin/env python3
"""Read source PPTX metadata for a protection manifest; no source mutation."""
import argparse,json
from pathlib import Path
from release_gate_v41 import read_pptx,sha
p=argparse.ArgumentParser(); p.add_argument('pptx',type=Path); p.add_argument('--output',type=Path); a=p.parse_args()
s={'path':str(a.pptx),'sha256':sha(a.pptx),**read_pptx(a.pptx)}
t=json.dumps(s,ensure_ascii=False,indent=2)
if a.output: a.output.write_text(t+'\n',encoding='utf-8')
else: print(t)
