# Render QA repairs — 22 October 2026

Parent authorized four bounded repairs using snapshots of its integration candidates. Integration tree was read-only throughout. Prior lane bytes and exact candidate baselines are retained as *.lane-before and *.candidate-before. Use the candidate-relative deltas, not a wholesale source copy into parent integration.

## Changes

- competitive-topologies.html: removed the repeated imported h1/subtitle/byline block. The original page header remains, and the existing footer supplies one visible author credit. All essay paragraphs, metadata, scripts, styles, URLs and SVGs are unchanged.
- programmable-institutions-portfolio.html: at max-width: 680px, table text uses the page's base size rather than the inherited extra-small size; labels use0.875em and align with cell padding. At 390px this changes body text 9.0045px → 16px, labels 9.0045px → 14px. All prose and markup remain byte-identical to the copied candidate. Parent's later canonical URL and Mass-cell prose correction are deliberately outside this CSS-only patch.
- moxie.html: removed only the dangling '[a]this is actually huge' comment and its cmnt_ref1 superscript. Infringement monitoring text and all four numbered footnotes remain intact.
- sez-stack.html: three five-column matrices exceeded their narrow container because of minimum content width. A max-width: 680px table rule adds display:block, max-width:100%, overflow-x:auto. The document fits the viewport while table cells retain their technical text and intrinsic widths. No body text or markup changed.

## Evidence inspected

All 24 repaired desktop 1440×1000 and narrow 390×844 top/middle/end screenshots in after/ were personally viewed. Exact file coverage and SHA-256s are in VIEWED-AFTER-SCREENSHOTS.txt. No visible page clipping, overlap or missing assets. Partial lines at screenshot boundaries are viewport crops. Before screenshots are retained in before/.

Targeted SEZ 375px before/after-left/after-right images were also personally viewed. The Key Features column is accessible by local horizontal scroll. Document width 477 → 375 at 375px and 477 → 390 at 390px. Three table boxes at 390px fit x16,width358,right374; their internal widths449–461px remain scrollable. Details and evidence: ../SEZ-NARROW-OVERFLOW-DIAGNOSIS-20261022.txt.

## Checks

- verify-repairs.py: exact permitted diff checks pass. Portfolio/SEZ change CSS only; Competitive removes only known duplicate block; Moxie removes only exact comment and marker. Metadata/scripts/SVGs and all retained URLs preserved. Numbered footnote anchors unchanged.
- Parent renderer and own after renderer block analytics, wait for loaded fonts, assert repaired content, use a minimum 2-second delay, and require stable document heights. All after runs complete successfully with fonts loaded and no failed images.
- git diff --check and reverse git apply --check pass for combined candidate-relative patch.
- An initial uncaptured render invocation ended after only Competitive desktop images; no completion was claimed. It was rerun with saved logs and both captured rendering processes completed successfully. Successful logs and JSON results are in after/ and render-*.log.

## Delivery

Combined repair-only patch: qa-repairs.delta.patch. Individual patches: <page>.html.repair.patch. Static candidate/target hashes: STATIC-CHECKS.json.

The initial 42-image integration review is recorded in ../RENDER-QA.md and ../VISUAL-QA-18-SCREENS-20261022.txt. Writing/Index/Programmable Institutions sampled views are clean. Smart Assets final images were not available in that original pass; no unperformed inspection is claimed.

A separate 320px-only 8px overflow from the long checkpoint proof token is recorded in the SEZ diagnosis. It is outside this measured 375/390 table repair and does not affect the requested narrow 390 viewport. Parent retains final integration and publication authority. No commit, push or publication performed.

## Independent responsive boundary acceptance
Actual repaired source checked at 375, 390, 480, 680, 681, 768, 1024 and 1400px for both CSS-changed pages. Document scrollWidth equals viewport at all16 page/width combinations. Ten targeted screenshots inspected independently: Portfolio375/480/681/768; SEZ375/480 left/right and681/768. Cards read clearly with16px/14px type at375/390 and17px/14.875px at480. SEZ rightmost columns remain accessible through local scrolling; conventional tables fit beyond the680px breakpoint. Portfolio's inherited tablet table remains dense at681/768 (11.09/11.21px) but has no clipping/overlap or new overflow. No additional source changes requested.
