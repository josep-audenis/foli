---
"@folijs/view": minor
"@folijs/pdf": minor
---

SmartArt is drawn (40.3, ADR-0022): Word's cached drawing of a SmartArt graphic (`dsp:drawing`,
read by `@folijs/docx` in 40.1) as SVG in its box, on the editing pages, `renderDocument`'s pages,
print and `exportPdf`: each shape through Phase 34's shapes (preset and custom geometry, fill,
gradient, line), turned and flipped, at its place, and its text wrapped in its text box with its
alignment, size, color, bullets and line spacing, in the theme's font. A graphic resized from
what Word cached is drawn stretched to its box. The corpus's four SmartArt graphics (Basic
Process, Hierarchy, Basic Cycle, Vertical Bullet List) agree with Word's PDF by ink at 0.99 or
more (0.85 asked). A graphic without a cached drawing stays a placeholder.
