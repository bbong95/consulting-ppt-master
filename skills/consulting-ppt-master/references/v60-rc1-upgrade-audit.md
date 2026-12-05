# Consulting PPT Master 6.0.0-rc.1 | Conservative upgrade and verification

## Release decision
RELEASE CANDIDATE ONLY. User requested final V6.0.0 and full regression; final production acceptance is blocked. The actual changes are an overlay on the owned V5.9.0 plugin, preserving existing files. No assertion of zero defects in arbitrary future documents. Do not automatically certify deliverables.

## Findings and implemented repairs
1. Previous resume journal contained self-declared stage and evidence lists. Added caller-held HMAC key, root-path binding, full expected stage history and mandatory evidence inventory, execution package fingerprints, source revalidation, selection hash stability, symlink rejection. Invalid/unsigned resume blocks. Key holder and modified trusted software can still alter evidence; no independent attestation claim.
2. Baseline build/select controller previously accepted a return code and limited file existence. Require fresh report and expected baseline result; exact-model-unverified result blocks selection. Do not accept stale outputs.
3. Prior Scene audit regenerated only HTML payload, not executable runtime. Compare complete independently regenerated base or augmented HTML. Add actual offline CSP and reject invalid alignments, source ID types, duplicate IDs, unsafe input values and oversized art.
4. Prior Scene audit could miss style/notes/relationship or nested Workbook mutation. Regenerate and compare all OOXML package parts, binary art and embedded workbook members. Normalize only core created/modified dates and container serialization. Reject external relationships, active content and excessive nested resources. This is for unlocked reference Scene output, not customer-template reauthoring.
5. Source input ZIP path checks strengthened for drive absolute paths and symbolic links, including HWPX. Source hash checked after inventory. HWP/HWPX original parsing/quotation contracts preserved. Actual provider mismatch validated before image file is written; structured critique model mismatch blocks. Provider remains opt-in.
6. P08/P15/P16/P42/P47/P50/P51 now have differentiated semantic table/phase/lane layouts. Every input cell/header is preserved, no invented facts. 60-pattern reference output still has 43 similarity risk pairs; no threshold adjustment or waiver. Previous text contrast and occlusion risk reduction is preserved.
7. Repair engine uses strict current scene/package audit and reports open visual warnings; no final approval. New selftest runs actual discovered modules and explicitly enumerates unavailable legacy modules. New dedicated regression certification skill exposes the actual test command.

## Actual execution evidence
- Local test coverage: 115/115 tests, 6 modules executed (V5.6 26, scene 5, V5.7 23, V5.8 18, V5.9 16, RC1 27); no failure or skip. These are all locally available test modules, **not** all 16 package modules. Ten earlier test modules were listed on the server but inaccessible in the local overlay (download DNS restricted). They were not reexecuted. Some passing tests deliberately confirm a failure/blocker.
- Negative-path coverage includes HMAC history/file-list tampering, missing/wrong key, moving root, toolchain change, signed but incomplete history, authenticated mock-baseline resume, executable HTML modifications, font/notes/package mutations, external relationship, input injection, unsafe ZIP/HWPX, model mismatch and actual CSP browser denial. Synthetic API and baseline fixtures are not live provider or full premium E2E tests.
- Successful separate 60-pattern render: 60 native PPTX slides, 60 actual PDF pages, 60 Chromium content pages, strict package and expected-text mismatches 0, JS errors 0, external requests 0, measured HTML overflow 0, critical canvas risk 0, contrast and possible occlusion warnings 0. Similarity warnings 43 (V5.9 91; reduction 52.7%; V5.8 total 120 to 43, reduction 64.2%). The original full selftest invocation completed all local suites but its subsequent optional reference-render phase was interrupted by a host timeout. The separate 60-pattern run succeeded and was independently rechecked; do not count the interrupted combined invocation as pass.
- Actual four HWP/HWPX sources (2 each): 80 tables, 3,693 cells, 7,692 nonempty text/cell quotations verified, 0 errors, all four original hashes unchanged. This is exact locator/string parity, not independent semantic completeness or native Hancom layout.
- Actual 14 local Pretendard/Pretendard JP faces tested with LibreOffice PDF and Chromium platform font reports: 14/14 in both, 0 face errors. No fonts or private source materials included in package. Windows Office not executed.
- Chromium file:// test was blocked by administrator policy. Offline content-load test passed; it is not a physical isolated-network or direct-file certification.

## U01–U12 final acceptance register
| ID | State | Actual result / blocker |
|---|---|---|
| U01 | BLOCKED LIVE | Opt-in external API and negative tests exist. No configured API key or explicit paid-call consent. |
| U02 | BLOCKED LIVE | Structured image critique code and fixtures exist; no real independent live model or specialist acceptance. |
| U03 | REVIEW REQUIRED | Specific visual repairs and strict rerender parity; 43 similar-layout risk pairs remain, not all defect families automatically repaired. |
| U04 | BLOCKED | 6/16 test modules rerun; 10 historical modules unavailable locally. Actual premium G1–G10 E2E not certified. |
| U05 | STRUCTURE TESTED | Real HWP/HWPX and 7,692 exact quote checks. Native Hancom rendering, all producers and all visual/embedded content not verified. |
| U06 | REFERENCE TESTED | 60 input-driven patterns and 20 chart types from actual reference regression. 43 design risks require real review. |
| U07 | LIMITED | Existing bounded graph search and 7 semantic layouts; universal free-form composition not certified. |
| U08 | LIMITED | Existing three source-derived Lucian elements tested in previous/current regression. #095/#170 not ported. |
| U09 | BLOCKED | Actual SVG/WAAPI semantic motion tested; official D3 v7 distribution not locally available, old D3 preserved. |
| U10 | BLOCKED | Windows COM animation code retained, actual PowerPoint execution unavailable. |
| U11 | LINUX TESTED | 14/14 PDF and Chromium local faces verified; native Windows and locked-template font behavior unverified. |
| U12 | BLOCKED | Browser content-load network zero; file:// policy denied and physical Windows isolated network not available. |

## Release safeguards
Existing 34 skills and legacy assets preserved. New skill and actual tested scripts are additive or explicit modifications. Do not transfer confidential documents or call paid services without separate consent. This release does not alter the existing model requirement or supply unsupported fonts, D3 files or generated art. Original user-specific source paths, source text, images, API keys, checkpoint keys and font binaries are omitted from the overlay.
