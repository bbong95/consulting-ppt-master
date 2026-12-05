# APEX V6.0.0-rc.1 private source candidate

Clone the candidate branch: `git clone -b release/v6.0.0-rc.1 https://github.com/bbong95/consulting-ppt-master.git`.

Create a Python 3.12 virtual environment, install `python -m pip install -r requirements.txt`, install LibreOffice, required official static fonts and Playwright Chromium. Legacy layout regression requires NanumBarunGothic regular and bold, separate from the actual Pretendard/JP premium font gate. No fonts or keys are bundled.

Run `python apex_cli.py selftest --out qa-v60` for all required modules. Use a fresh output directory. Run reference-only separately; nonzero status is explicitly review-only and must be inspected. Follow the V6 contract for `APEX_CHECKPOINT_KEY` (local 256-bit secret, never commit it). Actual project workflow: `python apex_cli.py pipeline project.json --run run-dir --report progress.json`. No verified final output until all gates pass. Historical V5.5 demo assets are not exact upstream binaries.
