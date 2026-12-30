---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/agent": minor
"@folijs/mcp": minor
---

Find and Replace finds what Word's does, and Select has two more entries (Phase 54).

**In the panel:**

- Special characters: `^p` a paragraph mark, `^t` a tab, `^s`, `^l`, `^g`… and `^&` in the replacement, with a list to insert them from. A match may run over several paragraphs, and `^p^p` to `^p` takes the empty ones out. **A `^` typed in the panel is now a code:** the character itself is `^^`, as in Word (text selected when the panel opens is written so).
- More: Word's wildcards (by a matcher of Foli's own with bounded work: a search that takes too much stops, says so, and Replace all then replaces nothing), Match prefix and suffix, Ignore punctuation and spaces, and Look in: the main text, headers and footers, notes, text boxes or the selection.
- A formatting to find and one to give: font, paragraph, style, highlight. Every red word becomes bold and black in one step, tracked when tracking is on.
- Select ▸ Find objects and Find text with similar formatting.
- Buttons that turn off when the last match goes keep the focus.

**Core:** `search` (matches, whether it stopped, what is wrong with the query), `similarFormat`, and options of `findAll`, `replace` and `replaceAll`: `codes`, `wildcards`, `matchPrefix`, `matchSuffix`, `ignorePunctuation`, `ignoreSpace`, `format`, `in`, `within`, and `give` for the replacement. Without them they do what they did. `ReplaceRefusal` has two more reasons, `object` and `mark`; `replace` takes the `query` the match was found by, needed for one found by codes, wildcards or formatting. New types: `FindFormat`, `FindPlace`, `FindRange`, `FindResult`, `FindProblem` and `ReplaceOptions`; `TextLook` in the agent. `FoliNavigation` takes `units`, its Paragraph dialog's, as the toolbar does. `NavigationRequest` has `"objects"` and `"similar"`. `Transform` has `docBefore(index)`: after 256 steps it no longer holds the document before each.

**Agent and MCP:** `replaceText` and `replace_text` take `codes`, `wildcards`, `format` and `give`. A block's places are one undo step, as the document's were.

**Fixed:** two paragraphs split in one tracked change record each new mark where it is. Undo of a tracked change that deletes and formats at once gives the old text its formatting back. Replace All in long documents is faster (15,000 paragraphs: 1.2 s before, 0.35 s now; its undo 0.9 and 0.2).
