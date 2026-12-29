---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Faster to use (Phase 52, ADR-0028). No new schema version or step: earlier releases stay in a shared session.

- **Search for a command**: `FoliTitleBar` has a search box (Alt+Q; `search={false}` leaves it out, `FoliCommandSearch` on its own). It finds the toolbar's buttons and menu entries, an app's own too, by the names shown in any of the languages, says where each is, its key and whether it applies now, and does it on Enter; the last used come first, and the last answer looks for the words in the document.
- **The undo list**: the ribbon's and quick access's Undo have an arrow with the steps by their names, to undo back to one. Core: `undoSteps`, `undoTo`, `named`, `changeName`. An app's own commands are named with `named("Insert clause", command)`; the names stay in the editor.
- **Repeat**: Ctrl+Y with nothing to redo, and F4 with `wordKeymap()`, make the last change again on the selection (`repeat`, `redoOrRepeat`); a toggle is never turned back by it. **Ctrl+Y did nothing there before.**
- **Paste options**: Keep source formatting, Use destination styles (as before, still the default), Merge formatting, Keep text only, in Paste's menu and in a button beside what was just pasted, which switches it in place as one undo step (Alt+Shift+F10); Paste Special (Ctrl+Alt+V with `wordKeymap()`). `pasteMode` and `onPasteModeChange` keep the user's default; `changeOptions={false}` leaves the button out.
- **AutoFormat's button**: undo the last automatic change without what was typed since, or stop that rule; Review has the rules (`autoFormat({ off, onChange })`, `undoAutoFormat`, `setAutoFormatRule`).
- View: `StoryView`'s `pasteOffer`, `switchPaste`, `dismissPaste`, `pasteMode`, `setPasteMode` and `caretRect`; `paste` takes a look.
