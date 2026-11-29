# ADR-0021: Languages, proofing and AutoFormat

- **Status:** Accepted when merged, task 38.1 (2026-11-29), by an agent's review, as the owner
  asked for Phase 38 (one PR per task, reviewed, merged).
- **Context:** Phase 38 gives a document its languages, spelling where the browser can check it,
  hyphenation and Word's AutoFormat As You Type. Until now `w:lang` and `w:noProof` were kept
  verbatim in a run's, a style's or the defaults' `w:rPr` (its `ext`) without being modeled, so
  nothing in the DOM said what language text is in: the browser spell-checked everything in the
  page's language, a screen reader read every part in its own, and the editing host left the
  browser's spelling marks on with no way to turn them off. Word's own autocorrect was the
  browser's (none), and lists started only by Ctrl+Shift+7 and 8.

## Decision

1. **A run's languages are a `lang` mark (schema 15)**: `{ value, eastAsia, bidi }`, Word's
   `w:lang` `w:val` (Latin text), `w:eastAsia` and `w:bidi` (complex scripts), each a language
   tag as Word writes it (`en-US`, `x-none`, an older file's hexadecimal LCID `0409`) or null
   where the style decides. **Do not check spelling or grammar is a `noProof` mark** (`w:noProof`,
   on unless `value` is false; not one of ECMA's toggle properties, so a style's and a run's say
   what it is rather than flipping each other). Both are run properties: a style's, a numbering
   level's, the defaults' (`w:rPrDefault`), a paragraph mark's and a recorded formatting
   change's `previous` hold them as they hold bold. The resolver gives every run its languages
   and `noProof` from the defaults, the styles and direct formatting (`RunFormat.lang`,
   `RunFormat.noProof`). A value the schema refuses stays in the kept XML and is written back as
   it was.
2. **Earlier documents are adopted.** A document that says schema 14 or less holding either mark
   is refused; one that does not has the `w:lang` and `w:noProof` its kept `w:rPr`s say adopted
   into the model when parsed (runs, paragraph marks, their recorded changes, styles, levels and
   the defaults, as Phase 32's `adoptKeptDecoration`), so export writes them as they were and
   never twice: the export rewrites a kept `w:rPr` only when its modeled properties changed, and
   then writes `w:lang` once, in CT_RPr's place, from the model. Content controls keep their
   `w:sdtPr` (and any `w:lang` in it) verbatim, as before. Word's files import as 15 (they all
   have languages in their defaults).
3. **The DOM says each part's language.** Each run's span and each paragraph (its style's run
   formatting: the paragraph mark's would be the pilcrow's alone) gets `lang` from its Latin
   language when that is a BCP 47 tag (not `x-none` or an LCID), so a browser that picks its
   dictionary by `lang` (Firefox, with that language's installed; Chromium checks in the user's
   own languages whatever it says) spell-checks in it, hyphenation follows it, and a screen
   reader switches voice; a `noProof` run gets `spellcheck="false"`. East Asian and
   complex-script text takes the Latin tag too: Foli models no right-to-left runs and picks no
   script per character yet.
4. **Clearing formatting follows Word 16** (checked through its object model): Ctrl+Space
   (`ClearCharacterDirectFormatting`) keeps the language and takes `noProof` off; Clear All
   Formatting (`ClearFormatting`) takes both off.
5. **What the browser does stays the browser's; what Word's file says is Foli's.** Spelling is
   the browser's (Foli ships no dictionaries): Review ▸ Spelling turns the browser's marks on
   and off for the document (`spellcheck` on the editing host), saved as Word's
   `w:hideSpellingErrors` (built in 38.3); suggestions are the browser's context menu
   (Shift+right-click past Foli's own). Hyphenation is CSS `hyphens: auto` in each paragraph's
   language, saved as `w:autoHyphenation` (38.4); the browser's dictionaries decide where words
   break, so pages may break lines elsewhere than Word does. Set Proofing Language and the status
   bar's language set and show the `lang` mark (38.2). Settings join schema 15 as
   `settings.hideSpellingErrors` and `settings.autoHyphenation`, each left out to keep the file's
   (as `trackRevisions`).
6. **AutoFormat As You Type is Foli's own, an opt-in `autoFormat()` plugin** beside
   `wordKeymap()` (38.5): "1. ", "a) " and the like start a numbered list, "* " and "- " a
   bulleted one, "---" (and Word's other border runs) then Enter a border, straight quotes become
   smart ones, (c), (r), (tm) and (e) their symbols, and "--" between words an en dash. Each rule
   is applied after the typed character as its own undo step, so the next Ctrl+Z puts the typed
   text back, as in Word. It reads only text typed through `beforeinput` (the view marks those
   transactions): IME composition, paste, drops, other editors' steps and undo never fire it.

## Options rejected

- **Languages as paragraph attributes:** Word holds them per run (a paragraph mark's is its run
  properties'), and a quotation in another language inside a paragraph is common.
- **`lang` only in the view, read from the kept XML:** the view would parse XML for every run,
  Set Proofing Language would have nothing to change, and export could not write an edited one.
- **A spelling engine of Foli's own (Hunspell in WebAssembly):** megabytes of dictionaries per
  language for what every browser already does in the language the DOM names.
- **AutoFormat always on:** apps that are not Word-like (forms, code, chat) would get quotes and
  lists they did not ask for; `wordKeymap()` is opt-in for the same reason.

## Consequences

- Word's documents show their languages: Catalan defaults and English styles read as such by a
  screen reader, and the browser underlines Spanish words as Spanish.
- Every Word file now imports as schema 15, which 1.x releases before Phase 38 cannot read.
- Pages laid out with hyphenation depend on the browser's hyphenation dictionaries: some
  languages have none in a browser (Chromium on Windows: Catalan, Polish…), and there
  `hyphens: auto` does nothing.
