# Release checklist

## Portable distribution candidate

- [x] 31 skill manifests and original UTF-8 source migration.
- [x] Four source-generated demo decks, 91 slides; validated and committed in run 47204672328.
- [x] Distribution integrity and SHA-256 provenance check.
- [x] 85 self-contained engine regression tests, including premium CLI startup.
- [ ] Final candidate commit CI verification.

## Final certified release (blocked)

- [ ] Recover exact four original upstream PPTX binaries and compare cryptographic hashes; regenerated demos are not byte-identical originals.
- [ ] Verify all original text files byte-for-byte against archive.
- [ ] Review licenses, secrets and client data; confirm redistribution rights.
- [ ] Lock dependencies; validate actual required fonts, LibreOffice, Windows Office and browser.
- [ ] Execute actual provider image generation and all seven target host integrations.
- [ ] Perform full render and G1–G10 representative project review.
- [ ] Publish final version only after validation.
