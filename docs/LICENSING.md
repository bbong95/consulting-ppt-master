# Licensing and redistribution policy

Owner direction, 2026-12-07: MIT is selected for rights-cleared original project code. Existing source, third-party code, documentation, public-sector reference documents and design assets remain subject to individual rights review. Public visibility is not a grant of MIT rights to the entire existing repository.

No blanket root LICENSE is issued while ownership and scope are unresolved. Existing third-party notices remain applicable. The MIT text is available at https://opensource.org/license/mit; the final grant must name the actual copyright holder and cover only the approved scope.

## Review workflow

1. Produce the inventory locally: `python ci/public_package.py inventory --root . --out ../rights-review.json`.
2. Review each path and exact SHA-256. Unreviewed rows remain PENDING; excluded formats or sensitive candidates stay EXCLUDED. Keep review evidence private. A reviewer with actual authority may set APPROVED_MIT, license MIT and a review_ref, with explicit privacy_review where required. Do not relabel third-party work as MIT.
3. Place the approved license grant in the reviewed source tree, regenerate the inventory, and approve its hash as well.
4. Run `python ci/public_package.py build --root . --manifest ../rights-review.json --out ../rights-scoped.zip`. The builder exports only approved text paths. It does not support binary redistribution or non-MIT third-party notices as a release mechanism.
5. Verify dependencies, actual host compatibility, package tests, all required assets, history security and independent release approval before creating a public release. A rights-scoped bundle is not a runnable or certified product.

Unknown Windows Office and Hancom environments remain unverified. Do not interpret portable CI as native Office certification.
