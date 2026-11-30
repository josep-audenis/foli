# ADR-0023: Don't hyphenate, the default tab stop, mirrored margins and a run's position (schema 17)

- **Status:** Accepted when merged, task 42.3 (2026-11-30), by an agent's review, as the owner
  asked for Phase 42 (one PR per task, reviewed, merged).
- **Context:** Phase 42 closes what Phases 29–40 left unbuilt. Four of its gaps are values Word
  saves that Foli kept only verbatim: a paragraph's Don't hyphenate (`w:suppressAutoHyphens`, in
  `w:pPr`), a run's raised or lowered position (`w:position`, half-points, in `w:rPr`), the
  document's default tab stop (`w:settings/w:defaultTabStop`, twips) and mirrored margins
  (`w:settings/w:mirrorMargins`, for the whole document). Kept in `ext`, nothing could follow,
  show or change them: Don't hyphenate was ignored once Layout ▸ Hyphenation (38.4) hyphenated
  the pages, raised text was drawn on the baseline, and the Tabs dialog, Margins ▸ Mirrored and
  the Font dialog's Position had nothing to set. Each schema bump costs every earlier release the
  documents that need it (ADR-0008), so the phase takes one.

## Decision

1. **One bump, schema 17, for all four.** A paragraph's, a style's, a level's and the defaults'
   `suppressAutoHyphens` (an attribute beside `suppressLineNumbers`); a `position` run property
   mark (`value` in half-points, -3168 to 3168: Word's -1584 to 1584 pt) beside
   `characterSpacing`, in runs, paragraph marks, styles, levels, the defaults, table styles'
   conditional formats and tracked changes' previous properties; `settings.defaultTabStop`
   (twips, 1 to 31680) and `settings.mirrorMargins`, each left out to keep the file's, as
   `autoHyphenation` is. A document holding any of them needs 17; one that says less holding
   them is refused. Word writes `w:defaultTabStop` in every file, so Word's files import as 17.
2. **What an earlier release kept is adopted** when a document of schema 16 or less is parsed,
   as schemas 9 (`suppressLineNumbers`) and 15 (`w:lang`) did: `w:suppressAutoHyphens` from a
   paragraph's kept `w:pPr` (and its `w:pPrChange`'s, where the paragraph records the change), a
   style's, a level's, the defaults' and a conditional format's; `w:position` from a run's
   `runExt`, a paragraph mark's `w:rPr` and the same owners (and a run's `w:rPrChange`). Export
   then writes them as they were instead of reading their absence as a removal. The settings
   were never in a document's JSON: left out, the package's stay.
3. **Followed where the drawing is simple.** Don't hyphenate is CSS `hyphens: manual` on the
   paragraph (the document's Automatic hyphenation leaves it so), in the editing view and
   `renderDocument` (print, `exportPdf`). A run's position is `vertical-align` by its points
   (half the half-points), its size kept, and the line grows to hold it; with a superscript or a
   subscript, from where the browser puts those. The default tab stop's drawing (42.4), the
   mirrored pages (42.5) and the Font dialog's Position box (42.6) come later on this model.
4. **Commands as the existing ones:** `setParagraphFlags({ suppressAutoHyphens })` (one undo
   step; the Paragraph dialog's Line and Page Breaks tab), `setRunPosition(points)` and
   `runPositionAt` (as `setCharacterSpacing`; Ctrl+Space and Clear All Formatting take it off,
   as they do the other Font dialog values), `setDefaultTabStop(twips)`, `defaultTabStop`,
   `setMirrorMargins(on)`, `mirrorMargins`. The two settings are one undo step each (redo too),
   as in Word 16, checked through its object model: the Tabs dialog's Default tab stops and
   `PageSetup.MirrorMargins` are undone, so 42.5's Margins ▸ Mirrored undoes with the margins it
   sets. `AutoHyphenation` is undone in Word too, so Layout ▸ Hyphenation becomes one undo step
   (it was kept out of undo in 38.4); `ShowSpellingErrors` is not, and Review ▸ Spelling stays
   out of undo, as tracking's switch.
5. **A shape's outer shadow joins schema 17 (42.12).** A `shape`'s optional `shadow` (its own
   `a:effectLst/a:outerShdw`, else its style's through `a:effectRef`: color, opacity, blur,
   distance, direction, alignment, size), set by Shape Effects ▸ Shadow and drawn; a shape
   holding one needs 17; a gradient's `scaled` (`a:lin scaled="1"`, Word's gallery's) is new with
   it. ADR-0017 kept effects in the shape's `ext` only, so a document of 16 or less has its
   shapes' own shadows adopted from there (core's `outerShadowOf`, the reader `.docx` import uses,
   so export never sees a kept shadow as removed). A style's shadow needs the theme's effect
   styles, which core does not hold: export leaves it as the file has it in a document that says
   16 or less.
6. **Adopted, taken off, stays off (42.12).** A document is saved with at least the schema whose
   adoption reads what its kept XML holds (9, 15 or 17: `keptVersion`), not only what its model
   holds: otherwise a value adopted and then taken off (a run's position set to 0, a language
   cleared) leaves a lower schema, and the next read adopts it again from the same kept XML.

## Options rejected

- **A bump per task (17 to 20):** four versions that every earlier release refuses one after
  another, for values one phase adds together.
- **Mirrored margins per section:** Word holds it once, in the settings, for the whole document.
- **Position as a variant of `verticalAlign`:** Word keeps both (`w:vertAlign` changes the size,
  `w:position` does not) and a run can have both.

## Consequences

- Every Word file now imports as schema 17, which 1.x releases before Phase 42 cannot read.
- Don't hyphenate and raised or lowered text look as in Word wherever Foli draws; documents an
  earlier release saved keep them through a save.
- Tasks 42.4–42.6 build on `settings.defaultTabStop`, `settings.mirrorMargins` and the
  `position` mark without another bump.
