# Deployment status

**Portable distribution candidate — regenerated demo assets; not original binary parity or certified multi-LLM release.**

- Upstream APEX V5.5.0: 154 text source files migrated; two Python bytecode cache files excluded intentionally.
- 31 skills; 85 self-contained engine regression tests passed in [run 47130274505](https://github.com/bbong95/consulting-ppt-master/actions/runs/47130274505), and regression rerun passed in [run 47204671486](https://github.com/bbong95/consulting-ppt-master/actions/runs/47204671486).
- Node.js 24-compatible GitHub Actions; Python 3.12.
- Four original binary demo assets could not be retrieved. Four replacement demo decks (91 slides) regenerated from V5.5.0 source and original demo inputs, checked for editable text, widescreen dimensions, PPTX CRC, slide counts and manifest SHA-256, and committed to main in [run 47204672328](https://github.com/bbong95/consulting-ppt-master/actions/runs/47204672328). Distribution static check: 31 skills; 0 issues.
- Provenance: `skills/consulting-ppt-master/assets/distribution-assets.json`.
- `python ci/check_source.py` verifies distribution integrity; `python ci/check_source.py --require-original` rejects regenerated demos and checks original-size parity only. Exact original hashes are unavailable.
- Actual premium host image generation, official Pretendard installation, full visual/browser inspection, host-specific compatibility, licensing and formal final release certification remain unverified. Do not label these as passed.
