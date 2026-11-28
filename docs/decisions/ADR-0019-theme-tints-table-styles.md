# ADR-0019: Theme tints on borders and shading, Word's table styles built in (schema 13)

- **Status:** Accepted when merged, task 36.2 (2026-11-28), by an agent's review, as the owner
  asked for Phase 36 (one PR per task, reviewed, merged).
- **Context:** Word writes a theme color on a border or a shading with the shade or tint it
  takes of it: `w:themeColor="accent1" w:themeTint="99"` on a `w:top`, `w:themeFill="accent1"
  w:themeFillTint="33"` on a `w:shd`, with the color it gives in the document's theme in
  `w:color` and `w:fill`. Until Phase 36 the model kept `themeColor` and `themeFill` but not the
  tint or shade: an element read from a file was written back from its `ext` while unchanged,
  but anything written from the model (a new style, an edited cell's borders) lost them, and
  Word, which recomputes a theme color from the theme, then drew the full accent where the file
  meant a light one. Table Design's gallery (36.2) adds Word's 105 table styles (Table Grid,
  Grid Table Light, five Plain Tables, 49 Grid Tables and 49 List Tables, each accent and the
  neutral one), every one of which colors its borders and bands this way, with conditional
  formats (`w:tblStylePr`) a new style could not be exported with.

## Decision

1. **Borders take `themeTint` and `themeShade`, shading `themeFillTint` and `themeFillShade`**
   (hex bytes as Word writes them, `"99"`, `"BF"`), wherever the model has a border (paragraphs,
   tables, rows, cells, styles, page borders) or a shading. `@folijs/docx` reads them and writes
   them back; `color` and `fill` stay the computed colors, as Word writes them.
2. **Word's table styles are built in.** Core's `builtinStyle` knows the gallery's styles by
   their names as `styles.xml` gives them ("Grid Table 4 Accent 1"), made for the document's
   theme: each family is one template over its color (an accent, or Text 1 for the neutral
   one), the colors computed with Word's tint and shade (in HSL, as `w:themeTint` is: within one
   level per channel of Word's, whose rounding is not public). They are checked against Word
   16's own definitions (`scripts/corpus/table-styles-word.ps1`): each style core makes for the
   Office theme reads as the one Word wrote, and Foli draws each as Word does within the
   tolerance `tablestyles.word.ts` sets.
3. **A new table style is written with its conditional formats** (`w:tblStylePr` from the
   model's `conditions`; a condition's own `ext` is not used, its unmodelled parts are not
   written), as a read one with its conditions changed still is not (refused).
4. **Schema 13.** A tint or shade on a border or a shading needs it; a document saying 12 or
   less holding one is refused. v12 → v13 changes the version only: what an earlier release
   read without the tints keeps them in its elements' `ext`; `@folijs/docx` takes them from
   there into the model before export where the model's border or shading is still the
   element's (same style, color and theme color), so the element is written as it was read
   (an earlier document's table styles, refused otherwise as changed, export again).

## Options rejected

- **Writing the built-in styles verbatim (`ext`) from core:** core would carry each style twice
  (its XML and its model), or an XML reader; the model would still drop the tints of every other
  border written from it.
- **Dropping `themeColor` where the tint is lost:** the color would show right, but a document
  would no longer follow its theme, as Word's does.

## Consequences

- A document read again by this release holds the tints in its model, so it is saved as schema
  13 when it has any (most documents with Word's table styles do).
- The gallery's styles follow the document's theme at the time they are added, as Word's do;
  changing the theme later (not a Foli command) leaves their computed colors as they were.
