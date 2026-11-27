# Read-only integration visual QA

Requested sample set: Smart Assets, Smart Buildings, Momentum Monograph; desktop 1440×1000 and narrow 390×844; top, middle and end viewports per page. All 18 actual images were viewed. Smart Assets was inspected directly; the other two pages received independent read-only image inspection. Exact paths, dimensions, modification timestamps and hashes are in inspection-manifest.json.

## Freshness
The first requested cutoff (03:58 on 22 October 2026) was later than the host clock and was not used to approve stale images. The parent explicitly corrected that estimate and accepted the new renderer-session20946 batch. Reviewed mtimes: Smart Assets03:56:03–19; Smart Buildings03:56:27–43; Monograph03:56:50–03:57:05. Dates are22October2026 local HKT. No rerender was requested solely for the mistaken cutoff.

## Sample findings
All18 requested samples show visible text and working page composition. Titles, paragraphs, lists and footers fit the sampled viewports without overlap or side clipping. Desktop spacing and narrow wrapping are coherent. Smart Assets and Smart Buildings also have renderer-reported document scroll widths matching1440 and390 respectively.

This is sample-only visual coverage. Top/middle/end views do not cover every paragraph, image or table in these long documents. No full-document visual acceptance is claimed.

## Monograph defect outside the requested samples
The parent renderer reports narrow scrollWidth575 for clientWidth390. A separate read-only browser render confirmed575px and found two offenders:

1. h2#h.l4nuvwbo8jtt contains an inline-block span and image, both with inline width462.37px and height333.66px. The rendered bounds are left15.48/right477.84. Both wrapper and image must be constrained on narrow screens; changing only the image leaves the wrapper oversized. A targeted screenshot shows the diagram clipped on the right.
2. .article-body > p:nth-of-type(392) > span.c37 > a.c5 displays the unbroken filename Momentum_Venture_Studio_General_Partners,_LLC_member_managed2713617.doc. Its rendered bounds are left53.5/right575.42. This filename needs wrapping while retaining its visible text and destination.

The article table.c84 fits the available358px width and is not an overflow source. The two other embedded images are338.80px and292.27px and fit the narrow content width.

Evidence: monograph-overflow.json; monograph-narrow-wide-image.png; monograph-narrow-table.png. Both targeted screenshots were viewed. These renders use the integration HTML read-only, wait for loaded fonts and a2-second stability floor, and save evidence only in this worktree. No integration source or renderer output was changed.

## Parent action
Apply narrow-screen responsive sizing to the first image and its wrapper, plus safe wrapping for long article links; preserve desktop layout and original image bytes. Rerender the affected narrow region and remeasure document width. The independent in-memory CSS experiment is recorded separately in responsive-candidate-check.json; it is not a published/source edit or evidence of an integrated fix.

## In-memory candidate result
The responsive candidate (not an integration edit) changes Monograph narrow document width from575 to390. The first diagram becomes358.52×257.67 and its full width is visible. At desktop1440, document width remains1440 and image dimensions remain462.36×333.66. Actual candidate image and wrapped-link screenshots were viewed; no clipping remains in those targeted areas. The long-link before screenshot was also viewed and shows right-edge truncation.

The targeted link view also exposes a minor inherited text-spacing defect: “Operating Agreement for GP Entity” directly touches the link filename, rendering “EntityMomentum_...”. A separator space or line break would distinguish label from filename while preserving both. This was reported to the integration owner.

Candidate CSS and exact measurements: responsive-candidate-check.json. Additional viewed evidence: monograph-narrow-filelink.png, monograph-narrow-candidate-image.png, monograph-narrow-candidate-filelink.png. Total visual scope:18 requested viewport samples plus5 targeted diagnostic/candidate images. The remainder of each long document has not received exhaustive visual inspection. All work remains read-only against integration source.
