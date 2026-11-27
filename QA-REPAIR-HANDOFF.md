# Responsive and contrast repair handoff

Authority: four bounded layout repairs to current integrated copies of `archai.html`, `licc-blueprint.html`, `prefabricated-construction.html`, and `mass.html`. All work occurred in this isolated lane; the integration worktree was read only.

Use **QA-responsive-repairs.patch** for integration. It contains only the 2,252-byte CSS delta against the copied integration candidates, and `git apply --check` passed against the live integration worktree. Individual deltas are `QA-archai-repair.patch`, `QA-licc-blueprint-repair.patch`, `QA-prefabricated-construction-repair.patch`, and `QA-mass-repair.patch`.

## Changes

- Archai: allow long paragraph content to wrap, containing the surplus formula at narrow widths.
- LICC Blueprint: at screen widths up to 680px, give tables bounded horizontal scrolling, 14px type, and minimum cell widths; contain the two decorative rule strings. All columns remain accessible without expanding the page. Desktop and print rules are unaffected.
- Prefabricated construction: at screen widths up to 680px, cap images and their direct wrapper spans at the available width, allow heights to follow content, and display images as blocks. All 14 images retain their intrinsic proportions. Desktop and print rules are unaffected.
- Mass: use existing `--ink-muted` for section titles and statistic captions. Both now measure 9.0764:1 contrast against the paper background.

## Preservation and verification

All non-CSS bytes are identical to the copied integration candidates. Prose, metadata, scripts, SVGs, image tags, embedded image payloads, and tables are unchanged. Exact baseline/final hashes are in `QA-REPAIR-PRESERVATION.json`. Source candidates in the integration worktree still matched the copied baseline at final comparison.

All four pages passed at 1440, 1024, 768, 480, 390 and 375px: document scroll width equals viewport width, fonts report loaded, rendered heights stabilize, body text is present, and every image loads. All 14 narrow prefab images stay inside the viewport; maximum aspect-ratio error is 0.0136%. The 23 Blueprint tables stay bounded; wide tables scroll internally. Faculty and budget table rightmost columns were explicitly reached and captured. The budget table measures 820px of content within its 358px phone container, with a working 462px horizontal scroll range.

Thirteen targeted screenshots were visually inspected in `QA-REPAIRS-RENDERS/`: desktop/narrow for each repaired section, Blueprint's faculty table scrolled to the final column, desktop/narrow Mass statistics, and the narrow budget table at both scroll ends. Independent focused checks accepted the Blueprint and prefab repairs. `QA-REPAIRS-RENDERS/checks.json` records the 24 viewport checks. `git diff --cached --check` passed.

Inherited content remains intact: Archai's formula appears in mathematical and plain-text forms, and some Blueprint faculty email/web strings run together. The layout repairs preserve those source bytes. No repair-related residual remains.

## Final SHA-256

| File | SHA-256 |
|---|---|
| archai.html | 82ddbf2846b3ce1d47ba3d900530fbd337566a92452308cb30baf04e8833f0ae |
| licc-blueprint.html | 71aeff84cd0892fda16a7260418179c23d2d5da2cb3d00067856da6a3a5180d8 |
| prefabricated-construction.html | 7a35fd5c73af327ded31ff350cce04b05281b73d8c1543fba7d51a4208d88d9e |
| mass.html | 70e0b2bf3f3a45a8021d96b810212ebff541b0c4840a6b11e7e23ff67d01cdc3 |

The four files are explicitly staged alongside the previously completed `sez-stack.html`. The staged repository diff also contains copied, already integrated prose changes because this lane's git baseline predates integration. **Use the bounded QA repair patches, not the full staged diff, for this repair handoff.** No commit or push occurred.
