---
"@folijs/core": minor
"@folijs/react": minor
---

Saved state (39.3): core's `editor.dirty` (the document changed since it was made, set or last
marked saved: content, stories, comments, styles, settings, tracking's switch, hyphenation and
spelling included; not the view's layout, Focus, ruler or zoom) and `editor.markSaved(state?)`.
`FoliEditor`'s `onSaveRequest` answers Ctrl+S (Cmd+S) and marks the document saved after the
app's save (unless it answers false or rejects); `FoliBackstage`'s `onSave` does the same; the
status bar's `saved` shows "Saved" or "Unsaved changes" (on with `onSaveRequest`). `SaveResult`
types what a save answers. New status bar messages: "Saved", "Unsaved changes".
