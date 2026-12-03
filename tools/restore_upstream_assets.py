"""Restore the four missing PPTX files from the authorized V5.5.0 plugin archive.

Run from a clean local checkout:
    python tools/restore_upstream_assets.py --archive PATH_TO_CURRENT_TAR_GZ

Does not execute archive code, extract arbitrary paths, download files, modify
the CI gate, commit, or push. The input must be the original V5.5.0 archive
retrieved by the plugin owner; byte lengths and PPTX ZIP integrity are checked,
but no independent upstream SHA-256 manifest was available.
"""
import argparse
import hashlib
import io
from pathlib import Path, PurePosixPath
import tarfile
import zipfile

ROOT = Path(__file__).resolve().parents[1]
ASSETS = "skills/consulting-ppt-master/assets/"
EXPECTED = {
    ASSETS + "apex/showcase.pptx": 70965,
    ASSETS + "elite-pattern-gallery.pptx": 286411,
    ASSETS + "elite-signature-demo.pptx": 55760,
    ASSETS + "studio-showcase.pptx": 119928,
}


def match_path(name):
    parts = PurePosixPath(name).parts
    if ".." in parts or name.startswith("/"):
        return None
    for target in EXPECTED:
        suffix = PurePosixPath(target).parts
        if parts[-len(suffix):] == suffix:
            return target
    return None


def validate_pptx(data, target):
    if len(data) != EXPECTED[target]:
        raise ValueError(f"{target}: expected {EXPECTED[target]} bytes, got {len(data)}")
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        if not {"[Content_Types].xml", "ppt/presentation.xml"}.issubset(z.namelist()):
            raise ValueError(f"{target}: not a valid PPTX package")
        if sum(i.file_size for i in z.infolist()) > 100_000_000:
            raise ValueError(f"{target}: unreasonably large expanded PPTX")
        bad = z.testzip()
        if bad:
            raise ValueError(f"{target}: ZIP CRC failure: {bad}")


def recover(archive):
    recovered = {}
    with tarfile.open(archive, "r:*") as tar:
        for m in tar:
            target = match_path(m.name)
            if target is None:
                continue
            if target in recovered:
                raise ValueError(f"Duplicate archive member: {target}")
            if not m.isfile() or m.size != EXPECTED[target]:
                raise ValueError(f"Unexpected member type or size: {m.name}")
            with tar.extractfile(m) as stream:
                data = stream.read(EXPECTED[target] + 1)
            validate_pptx(data, target)
            recovered[target] = data
    missing = sorted(EXPECTED.keys() - recovered.keys())
    if missing:
        raise ValueError("Missing archive assets: " + ", ".join(missing))
    # Validate all destinations before writing anything.
    for target, data in recovered.items():
        dest = ROOT / target
        if not dest.resolve().is_relative_to(ROOT):
            raise ValueError(f"Unsafe destination: {dest}")
        if dest.exists() and dest.read_bytes() != data:
            raise ValueError(f"Refusing to overwrite different existing asset: {target}")
    for target, data in recovered.items():
        dest = ROOT / target
        dest.parent.mkdir(parents=True, exist_ok=True)
        if not dest.exists():
            with dest.open("xb") as stream:
                stream.write(data)
        print(f"{hashlib.sha256(data).hexdigest()}  {target}")
    print("Recovered 4 original PPTX files from supplied archive. Run python ci/check_source.py.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive", type=Path, required=True)
    args = parser.parse_args()
    try:
        recover(args.archive)
    except (OSError, ValueError, tarfile.TarError, zipfile.BadZipFile) as exc:
        parser.exit(2, f"BLOCKED: {exc}\n")
