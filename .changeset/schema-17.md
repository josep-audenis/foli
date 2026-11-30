---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
"@folijs/react": minor
---

Schema 17 (42.3, ADR-0023): a paragraph's Don't hyphenate (`suppressAutoHyphens`,
`w:suppressAutoHyphens`), a run's raised or lowered position (the `position` mark, half-points,
`w:position`), the document's default tab stop (`settings.defaultTabStop`, `w:defaultTabStop`)
and mirrored margins (`settings.mirrorMargins`, `w:mirrorMargins`), read and written by
`@folijs/docx`; a document saved before has the two XML values its kept XML says adopted when
parsed. Core: `setParagraphFlags({ suppressAutoHyphens })`, `setRunPosition`, `runPositionAt`
(Ctrl+Space takes a position off), `setDefaultTabStop`, `defaultTabStop`, `setMirrorMargins`,
`mirrorMargins` (one undo step each, as in Word; Layout ▸ Hyphenation is now one undo step
too, as Word undoes it). The view does not hyphenate a Don't hyphenate
paragraph and draws a position raised or lowered, in the editor and `renderDocument`. The
Paragraph dialog's Line and Page Breaks tab has Don't hyphenate (new message "Don't
hyphenate"). Word's files now import as schema 17, which earlier releases do not read.
