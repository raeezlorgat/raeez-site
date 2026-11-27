# Monograph responsive follow-up

Accepted prose baseline SHA-256: 75e47f426301d02d18f4f7704d633d7f075c37b284a3def3b188557fea95da0c
Final source SHA-256: 246eb5cfefde7740fd5ba78f02ab65542cbfb1c25aa8b37a36d9a3e3391d17fd

## Exact scope

- Added eight lines inside the existing max-width: 680px media query. Only the diagram image in an article h2 and its containing span receive max-width: 100% and height: auto !important. Article links can wrap unbroken text at narrow widths. The two portrait images retain their original rules.
- Separately authorized label cleanup: “Operating Agreement for GP Entity” becomes “Operating Agreement for GP Entity: ”. The linked export filename becomes “Momentum Venture Studio General Partners, LLC (member-managed)”. The href remains identical.
- Exact-source comparison proves no other change relative to the accepted artifact. All 246 hrefs,3 embedded image elements/payloads, and scripts remain byte-identical. All other prose remains byte-identical.

## Browser verification

Google Chrome 155 via installed Playwright. Local file loads only; analytics blocked. Each capture awaited document.fonts.ready, a revised-content assertion, 2 seconds minimum, and 3 stable scrollHeight samples. Every render has more than 100,000 body text characters, fonts loaded, and zero failed images.

| Viewport | Document width | Diagram width | Link right edge | Overflow elements |
|---:|---:|---:|---:|---:|
| 375 | 375 | 343.52 | 315.28 | 0 |
| 390 | 390 | 358.52 | 365.92 | 0 |
| 480 | 480 | 442.17 | 437.12 | 0 |
| 680 | 680 | 462.36 | 601.58 | 0 |
| 681 | 681 | 462.36 | 641.08 | 0 |
| 768 | 768 | 462.36 | 685.33 | 0 |
| 1024 | 1024 | 462.36 | 823.27 | 0 |
| 1400 | 1400 | 462.36 | 1018.11 | 0 |

The accepted baseline at 390 px had a 575 px document width. CSS alone removed that overflow at 390 px but exposed the unbroken filename at 681 px, just above the media query; the separately authorized readable label resolves that case. The final page passes at 375, 390, 480, 680, 681, 768, 1024, and 1400 px.

At 1400 px, page height, diagram/wrapper/link/table bounds, and all image bounds are exactly identical with and without the CSS, using the same authorized readable label in both inputs. Thus the desktop nonimpact claim applies to the CSS; the document-label change is tracked separately.

Owner visually inspected the affected image and document-link contexts at 390 and 1400 px. The diagram is fully visible and proportional at narrow width; the document label wraps naturally; surrounding paragraphs and headings remain clear. Screenshots: final-after-390-image.png, final-after-390-link.png, final-after-1400-image.png, final-after-1400-link.png in .editorial-responsive/. The diagram is inherited raster artwork; its internal typography is not redrawn.

CSS-only patch: momentum-monograph-responsive-css.patch. Combined CSS+label patch against accepted baseline: momentum-monograph-responsive.patch. Full measurements: .editorial-responsive/final-measurements.json. Preservation evidence: .editorial-responsive/preservation.json.

Only momentum-monograph.html is staged. No commit, push, publication, feed/index changes, or external document fetch. Parent integrates the CSS/label delta and propagates it to the feed/www as authorized.
