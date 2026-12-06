# Installation Guide — Consulting PPT Master V7.0.0 + V7.1.0-NIA

Clone the authorized repository and install Python + Playwright dependencies:

```powershell
git clone https://github.com/bbong95/consulting-ppt-master.git
cd consulting-ppt-master
python -m pip install -r requirements.txt
python -m playwright install chromium
```

## Verify Official Baseline (`v7.0.0`) & V7.1.0-NIA Candidate (`58` Suites / `333` IDs)

```powershell
python ci/check_source.py --require-original --require-nia-catalogs
python apex_cli.py doctor
python apex_cli.py --help
python apex_cli.py selftest --out .verify/selftest
python apex_cli.py accept skills/consulting-ppt-master/references/v70-acceptance-checklist.json --out .verify/acceptance_v70.json
python apex_cli.py public-gate acceptance --out .verify/acceptance_v71_nia.json
```

## Optional Local Runtime Tools & Fonts
- **Fonts**: Install all 14 official static Pretendard & Pretendard JP weights (`100, 300, 400, 500, 600, 700, 900`) and optionally set `APEX_PRETENDARD_DIR` (Korean-only decks only require the 7 Pretendard weights).
- **Offline Web Libraries**: `assets/apex/d3.v7.min.js` (`7.9.2`, ISC) and `assets/apex/three.min.js` (`0.187.0`, MIT) are bundled locally for zero-network `file://` execution.
- **Render & Office Suites**: LibreOffice (`soffice`/`libreoffice`) for PDF rasterization; Windows Microsoft PowerPoint/Excel (`win32com`) and Hancom Office 2024 for native COM/HWP verification; live OpenAI/Gemini/Host image & cross-provider Vision Critic backends for hero slides.
