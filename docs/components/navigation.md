# Navigation pane and outline

Two components help people move around a long document:

- `FoliNavigation` is Word's navigation: the Find and Replace panel (with Go to), the Bookmarks
  dialog, and the navigation pane, a column of the document's headings beside the pages.
- `FoliOutline` is Word's Outline view: the document as a tree of headings and body text, where
  sections can be promoted, demoted, moved and collapsed.

Use the navigation pane to jump between headings while reading or editing on pages. Use the
Outline view to change a document's structure: reorder sections, fix heading levels.

`FoliEditor` includes both. This page shows how to open them, how to place them in your own
layout, and how to drive them from code. Every prop is listed in the reference:
[FoliNavigation](../api.md#folinavigation), [FoliOutline](../api.md#folioutline).

## FoliNavigation

### What it shows

`FoliNavigation` renders nothing until it is asked for something. It then shows one of three
parts:

| Part             | Opens with                                      | Class              |
| ---------------- | ----------------------------------------------- | ------------------ |
| Find and replace | Ctrl+F (find), Ctrl+H (replace), Ctrl+G (go to) | `.foli-find-panel` |
| Bookmarks        | Ctrl+Shift+F5                                   | `.foli-bookmarks`  |
| Navigation pane  | The toolbar (no key)                            | `.foli-outline`    |

On Apple platforms Cmd replaces Ctrl. F3 and Shift+F3 go to the next and previous match, with the
panel open or closed.

The keys are taken only while the focus is in the document or in these panels. Elsewhere on the
page Ctrl+F stays the browser's. Without a `FoliNavigation` mounted, it is the browser's
everywhere.

The toolbar opens the same parts. `toolbarItems.navigate` is a Navigate menu (Find, Replace,
Go to, Bookmarks, Outline), on the Home tab of `defaultToolbarTabs`. `wordRibbonTabs` has them in
Word's places: Home ▸ Find (Go to in its menu) and Replace, Insert ▸ Bookmark.
`toolbarItems.navigationPane` turns the navigation pane on and off, in the View tab of
`wordRibbonTabs`. Both do nothing without a `FoliNavigation` for the editor.

### Find and replace

The panel is a dialog that is not modal: the document stays usable beside it. It has three tabs,
Find, Replace and Go to (Left and Right move between them).

- Selected text, on one line, is the query when the panel opens, as in Word.
- Typing marks every match, in the body and in headers, footers, notes and text boxes, and
  scrolls to the next one. The selection does not move until Enter.
- Enter goes to the next match, Shift+Enter to the previous one. The status line says "2 of 7",
  and where a match is ("in a footer").
- Match case and Whole words narrow the search.
- Special characters are read as Word reads them: `^p` a paragraph mark, `^t` a tab, `^l` a line
  break, `^g` a picture or object, `^w` white space (a `^` itself is `^^`). A match may run over
  several paragraphs. The whole list is under More ▸ Special characters, for each field, and in
  [the reference](../api.md#commands).
- More opens the rest: Wildcards, Match prefix, Match suffix, Ignore punctuation, Ignore spaces,
  Look in (everywhere, the main text, headers and footers, notes, text boxes, or the
  selection), and for each field a special character to insert, a style, a highlight, the Font and
  Paragraph dialogs and No formatting. What is set is said under its field, also with More closed.
- With a formatting and no text, every stretch of text with it is found. With a formatting to give
  and no replacement text, the text found stays and takes it: every red word becomes bold
  and black in one step.
- A search that takes too much work stops: the panel says so beside the count, and Replace all
  then replaces nothing.
- Replace selects a match first and replaces it on the second press. Replace all is one undo
  step, tracked when tracking is on. The panel says how many it replaced and why it left others
  (locked content, a content control, a field code, deleted text, a picture or a note that would
  be lost, a paragraph mark that has to stay).
- With Look in on Selection, Use the text selected now takes a new selection to look in. F3 and
  Shift+F3 in the document go through the matches there too.
- Home ▸ Select has Find objects and Find text with similar formatting: both open the panel with
  what they look for filled in. The formatting of the second is gone with the next search asked for;
  one set by hand stays.
- Comments are searched apart. The panel lists the comments holding the query; each is a button
  that selects the text its thread is on. In the Replace tab, Replace in comments replaces there.
- Go to takes a page number, a bookmark or a heading.

Escape closes the panel and gives the focus back to where it was. After an edit in the document,
the matches are looked for again once typing pauses.

### Bookmarks

The Bookmarks dialog adds a bookmark at the selection, and goes to, renames or deletes the one
picked. A name already in use moves that bookmark, as in Word. Hidden bookmarks lists Word's own
(`_Toc…`, `_Ref…`). A name starts with a letter and has only letters, digits and underscores, 40
at most; the dialog says when one is refused.

### The navigation pane

The pane is a `nav` named "Document outline": the body's headings with their list numbers and
pages, indented by level. The heading the caret is under is marked `aria-current="location"`. A
press on a heading puts the caret there and focuses the document. Up and Down move between
headings; Escape or Close closes the pane.

Headings are found as a table of contents finds them: a heading style's level, else the
paragraph's outline level. Empty headings are left out. The list follows edits, a moment after
the pages settle.

### readOnly

`readOnly` removes the Replace tab, Replace in comments, and adding, renaming and deleting
bookmarks. Find, Go to and the navigation pane stay. `FoliEditor` sets it for `readOnly` and
`commentOnly`.

### Placing it yourself

`FoliNavigation` renders a wrapper with `display: contents`. The find panel and the bookmarks
dialog are fixed to the top right of the window. The navigation pane is a sticky column
(`flex: 0 0 16rem`). Put `FoliNavigation` in the same flex row as the pages, before them, and the
pane takes its place on the left:

```tsx
import {
  FoliCanvas,
  FoliEditorProvider,
  FoliNavigation,
  FoliToolbar,
  defaultToolbarTabs,
  useFoliEditor,
} from "@folijs/react";
import "@folijs/react/styles.css";

export function Workspace() {
  const editor = useFoliEditor();
  return (
    <FoliEditorProvider editor={editor}>
      <FoliToolbar tabs={defaultToolbarTabs} />
      <div className="workspace-body">
        <FoliNavigation />
        <FoliCanvas className="workspace-pages" />
      </div>
    </FoliEditorProvider>
  );
}
```

```css
.workspace-body {
  display: flex;
  align-items: flex-start;
  background: var(--foli-canvas-background);
}
.workspace-pages {
  flex: 1 1 auto;
  min-width: 0;
}
```

Render one `FoliNavigation` per editor. It registers itself as the editor's `navigation`
handler; a second one replaces the first.

### Opening it from code

The handler is `editor.navigation`. Call it with what to show:

```tsx
import type { NavigationRequest } from "@folijs/core";
import { useCurrentEditor } from "@folijs/react";

// Inside FoliEditor's children or a FoliEditorProvider.
export function NavButton({ request, children }: { request: NavigationRequest; children: string }) {
  const editor = useCurrentEditor();
  return (
    <button type="button" onClick={() => editor.navigation?.(request)}>
      {children}
    </button>
  );
}

// <NavButton request="find">Find</NavButton>
// <NavButton request="outline">Headings</NavButton>
```

`NavigationRequest` is `"find"`, `"replace"`, `"goTo"`, `"next"`, `"previous"`, `"bookmarks"`,
`"outline"`, `"objects"` or `"similar"`. The last two open Find for pictures and other objects, and
for text formatted as it is at the selection. `"outline"` toggles the navigation pane. `"next"` and `"previous"` step through the
last query's matches, or open Find when there is none. `"replace"` opens Find when `readOnly`.

### Find, replace and go to without the panel

The panel is built on functions from `@folijs/core` that an app can call directly:

```tsx
import { findAll, goTo, nextMatch, replaceAll } from "@folijs/core";
import { useCurrentEditor } from "@folijs/react";

export function FixBrand() {
  const editor = useCurrentEditor();
  const next = () => {
    const match = nextMatch(editor, findAll(editor, "Acme", { matchCase: true }));
    if (match) goTo(editor, match, { focus: true });
  };
  const fix = () => {
    const { replaced, refused } = replaceAll(editor, "ACME Inc", "Acme Inc.", { wholeWord: true });
    alert(`Replaced ${replaced}; left ${refused.length}.`);
  };
  return (
    <>
      <button type="button" onClick={next}>
        Next "Acme"
      </button>
      <button type="button" onClick={fix}>
        Fix the name
      </button>
    </>
  );
}
```

Codes, wildcards and formatting are options of the same functions (`codes`, `wildcards`, `format`,
`give`); in code a `^` is a `^` unless `codes` is on:

```ts
import { type Editor, replaceAll } from "@folijs/core";

export function tidy(editor: Editor) {
  const mark = (type: string, value: unknown) => ({ type, attrs: { value } });
  // Every red word bold and black.
  replaceAll(editor, "", "", {
    format: { run: [mark("color", "FF0000")] },
    give: { run: [mark("bold", true), mark("color", "000000")] },
  });
  // One paragraph mark where there are two.
  replaceAll(editor, "^p^p", "^p", { codes: true });
}
```

`findInComments` and `replaceInComments` do the same over comments, `insertBookmark`,
`renameBookmark`, `deleteBookmark` and `listBookmarks` over bookmarks, and
`documentOutline(state, editor.storyView?.fieldLayout ?? null)` gives the headings the pane lists.
The rules for what matches are in [the Commands reference](../api.md#commands).

To point at a place without moving the caret, use the `hint` of `FoliEditor`'s `ref`
([FoliEditor](editor.md)).

## FoliOutline

### When FoliEditor shows it

`FoliOutline` takes the place of the pages while the editor's view layout is `"outline"`. The
View tab's Outline item (`toolbarItems.outlineView`, in `wordRibbonTabs`) switches to it, and Print
Layout switches back. From code:

```tsx
import { setViewLayout, viewLayout } from "@folijs/core";
import { useCurrentEditor, useEditorState } from "@folijs/react";

export function OutlineToggle() {
  const editor = useCurrentEditor();
  const outline = useEditorState(viewLayout) === "outline";
  return (
    <button
      type="button"
      aria-pressed={outline}
      onClick={() => editor.run(setViewLayout(outline ? "print" : "outline"))}
    >
      Outline
    </button>
  );
}
```

The layout is a view setting: it is not saved in the document and is not an undo step. Rulers
are not drawn in the Outline view.

### What it shows

Each paragraph of the body is an item of a tree (`role="tree"`):

- A heading is at its level, 1 to 9: a heading style's level, else the paragraph's outline level.
- Body text is one level below the heading before it.
- A table is one item, "[Table]", that moves with its heading.

A heading that holds deeper items shows ⊕ (collapsed) or ⊖ (expanded); a press on the symbol
toggles it. Show Level hides everything below a level; All Levels shows the whole tree again.
Collapsed headings stay collapsed when they move.

Picking an item puts the editor's caret in it. Switch back to Print Layout and the caret is still
there.

### Changing the structure

The toolbar above the tree (`role="toolbar"`, "Outlining") and Word's keys:

| Action              | Keys            | Core command             |
| ------------------- | --------------- | ------------------------ |
| Promote             | Alt+Shift+Left  | `changeOutlineLevel(-1)` |
| Demote              | Alt+Shift+Right | `changeOutlineLevel(1)`  |
| Demote to Body Text | (button only)   | `demoteToBodyText`       |
| Move Up             | Alt+Shift+Up    | `moveOutlineItem(-1)`    |
| Move Down           | Alt+Shift+Down  | `moveOutlineItem(1)`     |
| Expand              | Alt+Shift+Plus  | (view only)              |
| Collapse            | Alt+Shift+Minus | (view only)              |

In the tree, Up, Down, Home and End move between visible items; Right expands a heading or goes
into it; Left collapses it or goes to the heading above. Ctrl+Z and Ctrl+Y (Cmd on Apple) undo
and redo, since the document's own view is not shown.

Each change is one undo step. Promote and Demote move a heading through Heading 1 to 9, adding
Word's built-in heading styles as needed. Move Up and Move Down take a heading with everything it
holds. While tracking, a move is recorded as one tracked move, as Word records it.

Some moves are refused, and the buttons are off for them: across a section's end, splitting a
comment's, bookmark's or field's range, or, while tracking, a heading holding a footnote or
endnote reference (the button's tooltip says so). The full rules are in
[the Outline reference](../api.md#outline).

### Standalone

`FoliOutline` needs only an editor. Render it in place of the canvas, as `FoliEditor` does, or
beside it to edit structure and text at once:

```tsx
import { viewLayout } from "@folijs/core";
import {
  FoliCanvas,
  FoliEditorProvider,
  FoliOutline,
  useEditorState,
  useFoliEditor,
} from "@folijs/react";

function Body() {
  const outline = useEditorState(viewLayout) === "outline";
  return outline ? <FoliOutline /> : <FoliCanvas />;
}

export function Structured() {
  const editor = useFoliEditor();
  return (
    <FoliEditorProvider editor={editor}>
      <Body />
    </FoliEditorProvider>
  );
}
```

Props:

- `editor`: default, the nearest provider's.
- `readOnly`: the tree can be read and browsed, nothing changes. Pass it with a read-only or
  comment-only canvas.
- `className`: added to the `section.foli-outline-view`.
- `messages`: see [Messages](#messages).

To read the structure without the component, `outlineItems(editor.state)` gives the items
(`pos`, `node`, `level`, null for body text, `text`, `table`).

## Styling

Both take the theme's variables ([theming](../guides/theming.md)). The navigation pane and the
find panel use the toolbar's colors (`--foli-toolbar-background`, `--foli-toolbar-color`,
`--foli-border-color`). The classes:

| Selector                     | What it is                                            |
| ---------------------------- | ----------------------------------------------------- |
| `.foli-find-panel`           | The find panel and the bookmarks dialog.              |
| `.foli-find-status`          | The "2 of 7" line.                                    |
| `.foli-find-summary`         | What is looked for or given beside a field's text.    |
| `.foli-find-more`            | The options under More.                               |
| `.foli-find-formatting`      | One field's special characters and formatting.        |
| `.foli-find-comments`        | The list of comments holding the query.               |
| `.foli-bookmarks`            | The bookmarks dialog.                                 |
| `.foli-outline`              | The navigation pane.                                  |
| `.foli-outline-page`         | A heading's page number in the pane.                  |
| `.foli-outline-view`         | The Outline view.                                     |
| `.foli-outline-view-toolbar` | Its Outlining toolbar.                                |
| `.foli-outline-view-heading` | A heading item. Body text: `.foli-outline-view-body`. |

A wider navigation pane, on the right instead of the left:

```css
.acme-editor .foli-outline {
  flex-basis: 20rem;
  order: 1;
  border-inline-end: none;
  border-inline-start: 1px solid var(--foli-border-color);
}
```

Match highlights in the pages are not variables: yellow, and orange for the current one
(`Mark` and `Highlight` in forced colors). The full list is in
[styling.md](../styling.md#elements-and-classes).

## Messages

The strings are listed in `navigationMessages` and `outlineMessages`. `FoliEditor`'s `locale`
translates them with everything else. Standalone, pass `messages` by the English text, made once
outside the component:

```tsx
import { FoliNavigation, FoliOutline } from "@folijs/react";

const navigationText = { "Find what": "Search for", "No results": "Nothing found" };
const outlineText = { Promote: "Raise", Demote: "Lower" };

export const Panels = () => (
  <>
    <FoliNavigation messages={navigationText} />
    <FoliOutline messages={outlineText} />
  </>
);
```

Strings with `{count}`, `{position}` or `{level}` keep the placeholder. For locales with composed
components, see [localization](../guides/localization.md#components-an-app-composes).

## Gotchas

- Without `FoliNavigation`, Ctrl+F is the browser's and the Navigate menu does nothing. A custom
  layout that drops it loses find.
- The navigation pane has no key of its own; give users the toolbar item or a button.
- The navigation pane lists headings only. A document styled by direct formatting (big bold
  Normal paragraphs) shows "No headings."
- `FoliOutline` edits the body only: headers, footers and notes are not in it.
- The view layout is not saved. A document always opens in Print Layout.

## See also

- [FoliEditor](editor.md) and [the toolbar](toolbar.md)
- [Keyboard shortcuts](../keyboard.md)
- [FoliNavigation reference](../api.md#folinavigation), [FoliOutline reference](../api.md#folioutline)
