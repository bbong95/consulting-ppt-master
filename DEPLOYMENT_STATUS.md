# Deployment status

**Portable distribution candidate — not original binary parity or certified multi-LLM release.**

- Upstream APEX V5.5.0: 154/160 text source files transferred; two Python caches excluded intentionally.
- 31 skills; 85 self-contained engine regression tests passed in [run 47130274505](https://github.com/bbong95/consulting-ppt-master/actions/runs/47130274505).
- Node.js 24-compatible GitHub Actions; Python 3.12.
- Four original binary showcase files remain inaccessible. Source-based rebuild generates four fictional replacement demos; `assets/distribution-assets.json` records their provenance when successful.
- `python ci/check_source.py` verifies distribution integrity; `python ci/check_source.py --require-original` rejects regenerated demos and checks original-size parity only. Exact original hashes are unavailable.
- Real provider image generation, official Pretendard installation, full render/browser inspection, host-specific compatibility, licensing and formal release certification remain unverified. Do not label these as passed.
