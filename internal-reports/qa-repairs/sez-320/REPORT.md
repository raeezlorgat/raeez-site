# SEZ 320px overflow repair

Scope: one CSS declaration in `sez-stack.html`, inside the existing `@media (max-width: 400px)` block:

```css
.article-body li { overflow-wrap: anywhere; }
```

The rule allows long list tokens to wrap without changing their text. The candidate-relative patch is `sez-320.delta.patch`. Every byte outside the style block is unchanged; the exact diff is one added CSS line. Before SHA-256: `34619a651ece4eaeeeb33da3fd737c6c602f55c8042751c916fdc642c4380d2b`. After SHA-256: `8aeb4bcdb92760cb32c4fb37c45d40052d9fc57a24b4f88076da402d5e6e28b6`.

## Verification

Chrome rendering through `check-320.js` completed successfully with fonts loaded. Captures target the proof-token list at viewport height 844px. The 320px before and after images and all three wider after images were inspected. The complete checkpoint token is readable after wrapping, with no clipping.

| Viewport width | Document width before | Document width after | Document height before/after | Targeted screenshots |
|---:|---:|---:|---:|---|
| 320 | 328 | 320 | 149427 / 149504 | Expected wrapping change |
| 375 | 375 | 375 | 134296 / 134296 | Byte-identical |
| 390 | 390 | 390 | 130799 / 130799 | Byte-identical |
| 1440 | 1440 | 1440 | 131194 / 131194 | Byte-identical |

The 320px target list item grows from 51.75px to 77.625px as its unchanged token wraps. At 375, 390, and 1440px, the target boxes and full document dimensions are unchanged. PNG hashes in `screenshot-comparison.json` establish exact equivalence for those targeted before/after views; this is not a full-page pixel comparison.

Evidence: `measurements.json`, `screenshot-comparison.json`, `before-320.png`, `after-320.png`, `after-375.png`, `after-390.png`, `after-1440.png`, and `render.log`. Source preservation, `git diff --check`, and reverse applicability of the tiny delta pass. No commit, push, or publication performed.
