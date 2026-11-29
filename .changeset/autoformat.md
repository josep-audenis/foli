---
"@folijs/core": minor
"@folijs/view": minor
---

Word's AutoFormat As You Type (38.5): `autoFormat()`, an opt-in plugin beside `wordKeymap()`.
"1. ", "3) ", "a) ", "iv. " start a numbered list in that format, "* " and "- " a bulleted one,
"---" (and `___` `===` `***` `~~~` `###`) then Enter a border under the paragraph, straight
quotes become curly ones, (c), (r), (tm) and (e) their symbols, and hyphens between words a
dash. Each is its own undo step after the typed character (an appended transaction setting
`closeHistory` is now an event of its own in history), tracked while tracking. It reacts to
`typedText`, which the view sets on what the keyboard types through `beforeinput`: IME
composition, paste and other editors' steps never fire it. In a
header, footer, note or text box being edited it is its own undo step too.
