# IME, dead keys, clipboard and screen readers: manual checklist

Gate G3 needs these checks run by hand on real platforms: automation can only emulate IME in
Chromium (`apps/playground/e2e/ime.spec.ts`). Copy the results into
[ADR-0003](../decisions/ADR-0003-rendering-and-input.md) ("Manual results") with date, OS and
browser versions.

Page-break variants (composition at a fragment edge, a split paragraph read aloud) are in
"Page breaks" below (gate G4).

## Setup

```bash
pnpm install
pnpm dev                     # playground at http://localhost:5173
pnpm dev --host              # also reachable from phones on the LAN
```

Press **Reset** in the playground bar before each row. "Pass" means:

- the text is right, with nothing duplicated or lost;
- the caret ends after the committed text;
- one Ctrl/Cmd+Z removes the whole composition, never only part of it (typing within half a
  second before or after it, or back-to-back compositions such as Korean syllables, may be
  undone together: history groups adjacent edits);
- reloading the page shows the same document;
- the DevTools console shows no `Foli:` warning.

## IME and dead keys

| Platform / browser | Input method                     | Case                                              | Result | Notes |
| ------------------ | -------------------------------- | ------------------------------------------------- | ------ | ----- |
| Windows / Chrome   | Microsoft Japanese IME           | compose + commit at the end of a paragraph        |        |       |
| Windows / Chrome   | Microsoft Japanese IME           | compose + commit in the middle of bold text       |        |       |
| Windows / Chrome   | Microsoft Japanese IME           | compose over a selection across two paragraphs    |        |       |
| Windows / Chrome   | Microsoft Japanese IME           | cancel a composition with Esc                     |        |       |
| Windows / Firefox  | Microsoft Japanese IME           | the first three rows above                        |        |       |
| Windows / Chrome   | Microsoft Pinyin (Chinese)       | compose + commit, pick a candidate with a number  |        |       |
| Windows / Firefox  | Microsoft Pinyin (Chinese)       | same                                              |        |       |
| Windows / Chrome   | Microsoft Korean IME             | type 한국어 then a space (syllable by syllable)   |        |       |
| Windows / Firefox  | Microsoft Korean IME             | same                                              |        |       |
| Windows / Chrome   | Spanish or US-International      | dead keys: `é ñ ü à`, then ´ + space for a lone ´ |        |       |
| Windows / Firefox  | Spanish or US-International      | same                                              |        |       |
| macOS / Safari     | Japanese – Romaji                | compose + commit; compose over a selection        |        |       |
| macOS / Safari     | Option+e e (dead key)            | type `é` in plain and in bold text                |        |       |
| macOS / Chrome     | Pinyin – Simplified              | compose + commit                                  |        |       |
| Android / Chrome   | Gboard (English, autocorrect on) | type, accept a suggestion, backspace a word       |        |       |
| Android / Chrome   | Gboard Japanese                  | compose + commit                                  |        |       |
| iOS / Safari       | Default keyboard                 | type, accept autocorrect, delete                  |        |       |
| Windows / Chrome   | Microsoft Japanese IME           | `?autoformat`: compose `1. ` and `"`: kept as is  |        |       |
| Windows / Chrome   | US-International                 | `?autoformat`: dead-key `'` + space: not curled   |        |       |

Known gap: a composition that inserts a line break or a new paragraph (some Android keyboards)
is discarded with a `Foli:` console warning. Record it if you see one.

## Clipboard

Automation covers copy/cut/paste inside the editor (Chromium, Firefox) and pastes of
hand-written fixture HTML. Playwright's WebKit on Windows gives paste events empty clipboard
data, so Safari needs these rows by hand. Playwright's Firefox keeps text and HTML but drops
Foli's own clipboard type (measured in 8.7c), so its copies inside a Word (v3) document paste
from the HTML there: a pasted list item starts a list of its own instead of going on. Check
that row in a real Firefox. When pasting from another app, also save the HTML it
put on the clipboard as a fixture (see `packages/view/fixtures/clipboard/README.md`).

| Platform / browser | Case                                                                 | Result | Notes |
| ------------------ | -------------------------------------------------------------------- | ------ | ----- |
| macOS / Safari     | copy and paste inside the editor (blocks and bold kept), cut + undo  |        |       |
| Any / Chrome       | paste from Word: heading, bold/italic/underline, empty line, list    |        |       |
| Any / Chrome       | paste from Google Docs: same                                         |        |       |
| Any / Chrome       | paste from LibreOffice Writer: same                                  |        |       |
| Any / Firefox      | paste from a web page with links and images (text only, no images)   |        |       |
| Any                | copy from the editor, paste into Word / Google Docs: formatting kept |        |       |
| Any / Firefox      | Word (v3) page: copy a list item, paste after it: the list goes on   |        |       |
| Any / Chrome       | Word (v3) page: paste from Word: heading style, numbered lists       |        |       |

## Keyboard (macOS)

Automation runs on Windows key bindings. Check these on a Mac in Safari and Chrome; each should
behave as in TextEdit, and typing afterwards must land at the new caret.

| Platform / browser | Case                                                                | Result | Notes |
| ------------------ | ------------------------------------------------------------------- | ------ | ----- |
| macOS / Safari     | Cmd+Left/Right (line edges), Option+Left/Right (words), Cmd+Up/Down |        |       |
| macOS / Safari     | Cmd+Backspace deletes to the line start; Option+Backspace a word    |        |       |
| macOS / Safari     | Ctrl+K deletes to the line end; Ctrl+H, Ctrl+D delete a character   |        |       |
| macOS / Chrome     | the rows above                                                      |        |       |

## Screen readers

| Screen reader / browser | Case                                                                | Result | Notes |
| ----------------------- | ------------------------------------------------------------------- | ------ | ----- |
| NVDA / Firefox          | focus the editor: announced as an editable multi-line "Document"    |        |       |
| NVDA / Firefox          | read paragraph by paragraph and line by line; arrow through a word  |        |       |
| NVDA / Chrome           | same two rows                                                       |        |       |
| NVDA / Firefox          | type, Backspace, Ctrl+B: typed and deleted characters are announced |        |       |
| NVDA / Firefox          | read-only (playground checkbox): announced as read-only; reads text |        |       |
| NVDA / Firefox          | empty document: placeholder announced once, not read as content     |        |       |
| VoiceOver / Safari      | the rows above                                                      |        |       |

## Page breaks (gate G4)

Setup, once (the document can be reused for every row; Reset only when a row damaged it):
press Reset, click at the end of the last paragraph, press Enter about 30 times, then type or
paste text into the last empty paragraph of page 1 until that paragraph continues at the top of
page 2 (it moves whole until it has at least four lines: two stay, two go on). The break has two
caret positions: the end of the paragraph's last line on page 1 (click there) and the start of
its first line on page 2 (ArrowRight from there, or click). Run each IME row at both. Same "Pass"
rules as above, and the paragraph stays one paragraph (no break inserted at the page edge).

| Platform / browser | Case                                                                           | Result | Notes |
| ------------------ | ------------------------------------------------------------------------------ | ------ | ----- |
| Windows / Chrome   | Japanese IME: compose + commit at the break (both positions)                   |        |       |
| Windows / Chrome   | Japanese IME: compose a long phrase at the end of page 1 so it moves a line on |        |       |
| Windows / Chrome   | Microsoft Pinyin: compose + commit at the break                                |        |       |
| Windows / Chrome   | Korean IME: type 한국어 at the break                                           |        |       |
| Windows / Chrome   | dead keys (`é ñ`) at the break                                                 |        |       |
| Windows / Firefox  | the Japanese, Pinyin, Korean and dead-key rows above                           |        |       |
| macOS / Safari     | Japanese – Romaji: compose + commit at the break                               |        |       |
| macOS / Safari     | autocorrect a misspelled last word of page 1                                   |        |       |
| Android / Chrome   | Gboard: type at the break, accept a suggestion                                 |        |       |
| iOS / Safari       | type at the break, accept autocorrect                                          |        |       |
| Any / Chrome       | spellcheck (context menu): the last word of page 1, the first word of page 2   |        |       |
| NVDA / Firefox     | read the split paragraph: one paragraph or two? Line by line across the break  |        |       |
| NVDA / Chrome      | same                                                                           |        |       |
| VoiceOver / Safari | same                                                                           |        |       |
