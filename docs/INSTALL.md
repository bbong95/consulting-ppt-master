# Standalone installation — draft
Clone the authorized private repository using an authenticated GitHub account. Do not put tokens into URLs or files.
```sh
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python -m venv .venv
```
Activate the virtual environment (`.venv\Scripts\Activate.ps1` in Windows PowerShell or `source .venv/bin/activate` on POSIX), then install candidate dependencies:
```sh
python -m pip install -r requirements.txt
python -m playwright install chromium
python apex_cli.py --help
```
Install LibreOffice and official static Pretendard + Pretendard JP font families (weights 100, 300, 400, 500, 600, 700, 900) yourself. Set APEX_PRETENDARD_DIR to the local font directory. Font binaries are not included. For Windows use `$env:APEX_PRETENDARD_DIR = "C:\path\to\fonts"`; for POSIX use `export APEX_PRETENDARD_DIR=/path/to/fonts`. Confirm actual OS font installation and render behavior.
Use `python apex_cli.py prepare brief.json --report preflight.json` and follow the upstream contract. Actual generated images and provenance are mandatory. Build, select and audit are not substitutes for the full G1–G10 release gate.
Four original binary showcase assets were unavailable. The distribution rebuild uses the existing V5.5.0 demo inputs and generators; see assets/distribution-assets.json for provenance when generated. Run python ci/check_source.py to verify the distribution. For original-size parity run python ci/check_source.py --require-original; regenerated demos must not be described as original files. This guide and dependencies have not been executed or validated. Third-party license review and integration testing remain required.
