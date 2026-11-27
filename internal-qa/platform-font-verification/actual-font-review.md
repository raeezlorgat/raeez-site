# Actual used-font verification

Result: all 18 changed static integration pages use Garamond Premier Pro custom font faces in the sampled visible text. Chrome reported positive glyph counts for every sample. No fallback font appeared in any sampled title or body node. There were no final CDP errors, failed external resource requests, or source changes between capture and final hash comparison.

Method: Chrome CDP DOM.enable and CSS.enable, DOM.querySelector, then CSS.getPlatformFontsForNode on a visible title and body-prose node. Each node was brought into the viewport at 1440×1000 and 390×844. External font requests were preserved; only analytics were blocked. We waited for fonts and a 2-second stability floor, but acceptance uses actual platform-font glyph reports, not document.fonts.status, FontFaceSet.check or a computed stack. Source hashes, selectors, text excerpts, node IDs, glyph counts, custom-font flags, actual family/PostScript names and any errors are in platform-font-report.json and per-page JSON.

Coverage: 18 pages × 2 nodes × 2 viewports = 72 actual-used-font samples. Writing has no prose paragraph and uses its first project-description span as the body sample. The 14 article titles use the Display face; Beauty, Mass, Writing and Index intentionally use the text face. Body emphasis and Writing’s italic descriptions legitimately add the Medium, Semibold or Italic face shown below. There are no responsive family changes in the inspected CSS.

| Page | Actual title PostScript face(s), both widths | Actual body PostScript face(s), both widths |
|---|---|---|
| archai.html | GaramondPremrPro-Disp | GaramondPremrPro |
| beauty.html | GaramondPremrPro | GaramondPremrPro, GaramondPremrPro-Med |
| competitive-topologies.html | GaramondPremrPro-Disp | GaramondPremrPro |
| devfinance.html | GaramondPremrPro-Disp | GaramondPremrPro |
| index.html | GaramondPremrPro | GaramondPremrPro |
| licc-blueprint.html | GaramondPremrPro-Disp | GaramondPremrPro |
| licc.html | GaramondPremrPro-Disp | GaramondPremrPro |
| mass.html | GaramondPremrPro | GaramondPremrPro |
| momentum-monograph.html | GaramondPremrPro-Disp | GaramondPremrPro |
| moxie.html | GaramondPremrPro-Disp | GaramondPremrPro |
| prefabricated-construction.html | GaramondPremrPro-Disp | GaramondPremrPro |
| programmable-institutions-portfolio.html | GaramondPremrPro-Disp | GaramondPremrPro, GaramondPremrPro-Smbd |
| programmable-institutions.html | GaramondPremrPro-Disp | GaramondPremrPro |
| sensoria.html | GaramondPremrPro-Disp | GaramondPremrPro |
| sez-stack.html | GaramondPremrPro-Disp | GaramondPremrPro |
| smart-assets.html | GaramondPremrPro-Disp | GaramondPremrPro |
| smart-buildings.html | GaramondPremrPro-Disp | GaramondPremrPro |
| writing.html | GaramondPremrPro | GaramondPremrPro-It |

Scope: this confirms the actual fonts used for the selected visible titles and prose/description nodes. It does not establish every caption, subhead, quotation, footnote, code span, symbol or special glyph throughout each document. No HTML edits or additional screenshots were made.

Capture note: the initial generic selector found no body node on Writing and selected subtitles on several pages. That initial report is retained as platform-font-report-initial.json. Only affected selectors were corrected and recaptured. Monograph and SEZ Stack were recaptured after concurrent integration changes. The final report has zero errors and uses substantive prose nodes or the Writing project description.
