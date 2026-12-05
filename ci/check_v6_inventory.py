"""Compare candidate checkout to recorded upstream inventory (size/structure only)."""
import json
from pathlib import Path
import ast
import hashlib
import zipfile
import sys
R=Path(__file__).resolve().parents[1]
d=json.loads((R/"distribution/upstream-inventory.json").read_text())
errors=[]
for f in d["source_files"]:
    p=R/f["path"]
    if f["path"] in d["excluded_cache_files"]: continue
    if not p.is_file():
        errors.append("missing: "+f["path"]); continue
    if p.suffix==".pptx": continue
    if p.stat().st_size!=f["size_bytes"]: errors.append("size mismatch: "+f["path"])
    try:
        if p.suffix==".py": ast.parse(p.read_text(encoding="utf-8-sig"), filename=str(p))
        if p.suffix==".json": json.loads(p.read_text(encoding="utf-8-sig"))
    except Exception as e: errors.append(str(e))
legacy=json.loads((R/"distribution/legacy-v55-demo-provenance.json").read_text())
for rel,rec in legacy["assets"].items():
    p=R/"skills/consulting-ppt-master/assets"/rel
    try:
        if hashlib.sha256(p.read_bytes()).hexdigest()!=rec["sha256"]: raise ValueError("legacy demo hash mismatch")
        with zipfile.ZipFile(p) as z:
            if z.testzip() or "ppt/presentation.xml" not in z.namelist(): raise ValueError("invalid PPTX")
    except Exception as e: errors.append(str(p)+": "+str(e))
count=len(list((R/"skills").glob("*/SKILL.md")))
if count!=35:errors.append(f"expected 35 skills, found {count}")
print(f"Upstream inventory: {len(d['source_files'])}; 35 skills expected; errors: {len(errors)}")
print("Original binary parity UNVERIFIED. Legacy demos separately identified.")
for e in errors:print(e,file=sys.stderr)
raise SystemExit(2 if errors else 0)
