"""Build missing fictional showcase decks using the upstream V5.5.0 source.
Never claims original binary parity; never replaces an existing deck.
"""
from pathlib import Path
import hashlib
import json
import subprocess
import sys
import tempfile
from pptx import Presentation
import zipfile

ROOT = Path(__file__).resolve().parents[1]
CORE = ROOT / "skills/consulting-ppt-master"
ASSETS = CORE / "assets"
MANIFEST = ASSETS / "distribution-assets.json"
SPECS = {
    "apex/showcase.pptx": ("apex.py", "assets/apex/demo.json", 7),
    "elite-pattern-gallery.pptx": ("build_gallery.py", "references/visual-patterns.json", 60),
    "elite-signature-demo.pptx": ("render_plan.py", "templates/demo-render-plan.json", 6),
    "studio-showcase.pptx": ("studio.py", "templates/studio-demo.json", 18),
}

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def validate(path, count):
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None, path
        assert "[Content_Types].xml" in z.namelist(), path
    prs = Presentation(path)
    assert len(prs.slides) == count, (path, len(prs.slides), count)
    assert abs(prs.slide_width / prs.slide_height - 16 / 9) < 0.002, path
    assert all(any(s.has_text_frame and s.text.strip() for s in slide.shapes) for slide in prs.slides), path

def main():
    if MANIFEST.exists():
        raise SystemExit("Existing distribution manifest; refusing to replace assets. Run the integrity check.")
    if any((ASSETS / rel).exists() for rel in SPECS):
        raise SystemExit("Existing assets found; refusing to overwrite original or untracked binary files.")
    records = {}
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        for rel, (name, source, count) in SPECS.items():
            dest = tmp / rel
            dest.parent.mkdir(parents=True, exist_ok=True)
            engine = CORE / "scripts" / name
            src = CORE / source
            if name == "apex.py":
                args = ["--data", str(src), "--pptx", str(dest), "--html", str(tmp / "apex-demo.html")]
            elif name == "build_gallery.py":
                args = ["--output", str(dest)]
            elif name == "render_plan.py":
                args = [str(src), str(dest)]
            else:
                args = [str(src), str(dest), str(tmp / "studio-demo.html"), "--tokens", str(CORE / "references/precision-grid-color-subset.json")]
            subprocess.run([sys.executable, str(engine), *args], cwd=CORE, check=True)
            validate(dest, count)
            records[rel] = {"kind": "REGENERATED_DEMO", "sha256": sha(dest), "size": dest.stat().st_size,
                            "slides": count, "engine": str(engine.relative_to(ROOT)), "engine_sha256": sha(engine),
                            "input": str(src.relative_to(ROOT)), "input_sha256": sha(src)}
            if name == "studio.py":
                tokens = CORE / "references/precision-grid-color-subset.json"
                records[rel]["tokens"] = tokens.relative_to(ROOT).as_posix()
                records[rel]["tokens_sha256"] = sha(tokens)
        for rel in SPECS:
            target = ASSETS / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            with target.open("xb") as stream:
                stream.write((tmp / rel).read_bytes())
        MANIFEST.write_text(json.dumps({"upstream": "5.5.0", "original_binary_parity": "UNVERIFIED", "assets": records}, indent=2)+"\n", encoding="utf-8")
    print("Created 4 source-generated fictional demos. Original binary parity is UNVERIFIED.")

if __name__ == "__main__":
    main()
