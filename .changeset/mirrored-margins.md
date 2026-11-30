---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Mirrored margins (42.5): with `settings.mirrorMargins` on, an even page (by its number, as Word
decides it) has its left and right margins swapped, the gutter with them, in the editing view,
`renderDocument`, print and `exportPdf`; its header, footer, footnotes, line numbers and page
borders follow and its text keeps its width. With mirrored margins or even and odd headers the
pages keep their sides as Word's do: a section (next page ones too) restarting its numbers at
a number of the other kind than the pages reached gets a blank page first. `RulerGeometry.mirrored` tells the ruler, whose
margin handles then set the section's outside and inside margins. The toolbar's Layout ▸ Margins
has Word's Mirrored preset (inside 1.25", outside 1"; the other presets turn mirroring off, each
one undo step) and Page setup has Multiple pages (Normal, Mirror margins), its Left and Right
margins reading Inside and Outside when mirrored. New strings: "Mirrored", "Multiple pages",
"Mirror margins", "Inside margin", "Outside margin".
