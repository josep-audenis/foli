# FoliComments

`FoliComments` is the comments pane: the document's comment threads in a column beside the
pages, each next to the text it is on. People read, write, reply to, resolve and delete comments
there. The comments are Word's: they load from a .docx and save back to one.

This page shows how to turn the pane on, how comments are made from the UI and from code, and how
a review works. Every prop is listed in [the reference](../api.md#folicomments).

## With FoliEditor

`FoliEditor` already renders the pane. Its `comments` prop says when:

| Value              | The pane                                                     |
| ------------------ | ------------------------------------------------------------ |
| `"auto"` (default) | Shown while the document has comments, hidden otherwise.     |
| `true`             | Always shown, with "No comments" when there are none.        |
| `false`            | Never rendered. The toolbar's New comment item is not shown. |

```tsx
import { FoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

export const Review = () => <FoliEditor author="Ada Lovelace" comments />;
```

With `"auto"` the pane is mounted but hidden while there are no comments. So the first New
comment on a document without comments still opens the pane, with the new comment ready to write.

`author` is read once, on mount. It is the name new comments and replies get, and the name
`onlyOwnComments` compares against. Without it every comment is by "Author".

The pane is not shown in Focus mode (View ▸ Focus) and is not printed. Review ▸ Show Comments
(`toolbarItems.showComments`; core's `toggleCommentsPane`) puts it away and back, and a new comment
brings it back. The Review tab of `wordRibbonTabs` also has Delete (with all comments in its menu),
Previous, Next and Resolve for the thread at the caret.

### Props that reach the pane

These `FoliEditor` props are passed to the pane:

- `readOnly`: the pane shows comments with no buttons.
- `commentOnly`: the user can comment but not edit the text. See
  [Comment-only reviewers](#comment-only-reviewers).
- `onlyOwnComments`: Edit and Delete show only on comments whose author is `author`. Default:
  the value of `commentOnly`.
- `mentions` and `onMention`: who can be tagged with `@`. See [Mentions](#mentions).
- `locale`: the pane's language. See [Messages and language](#messages-and-language).

## What the user can do

Each thread is a card with the comment, its replies, and buttons:

- **Reply** on every comment of the thread. A reply to a reply goes at the end of the thread, as
  in Word.
- **Edit** on a comment of plain text (see [Editing limits](#editing-limits)).
- **Resolve** on the first comment. The thread leaves the margin.
- **Delete** on any comment. Deleting the first comment deletes the whole thread.

In a form, Ctrl+Enter (Cmd+Enter) saves and Escape cancels. Focusing a thread outlines its text
in the document. A caret in commented text highlights its thread.

To add a comment, select text and use the toolbar's New comment item
(`toolbarItems.newComment`), or New comment in the right-click menu (`contextMenu`). The comment
is made empty and the pane opens it for writing. Cancel it while it is still empty and it is
deleted.

### Resolved comments

Once a thread is resolved, a switch appears at the top of the pane: Open (n) and Resolved (n).
Resolved lists the resolved threads in document order, with Reopen and Delete. Deleted comments
are gone from the document; undo brings them back.

### Editing limits

The pane edits a comment as plain text, one line per paragraph. It offers Edit only for
comments it can save without losing anything: paragraphs of unformatted text in one paragraph
style (Word's CommentText). A comment with bold, links other than mentions, or mixed styles,
usually one written in Word, can be read, replied to, resolved and deleted, but not edited here.
Code can still change it with `editComment`.

## Standalone placement

Build your own layout with `FoliEditorProvider` and put `FoliComments` next to `FoliCanvas`.
The pane looks for the commented text in the nearest ancestor that holds the pages, so both must
share a parent. A row with the canvas growing and the pane at its fixed width works:

```tsx
import {
  FoliCanvas,
  FoliComments,
  FoliEditorProvider,
  FoliToolbar,
  useFoliEditor,
} from "@folijs/react";
import "@folijs/react/styles.css";

export function ReviewLayout() {
  const editor = useFoliEditor({ author: "Ada Lovelace" });
  return (
    <FoliEditorProvider editor={editor}>
      {/* `comments` shows New comment: only offer it where a pane can open it. */}
      <FoliToolbar comments />
      <div className="review-body">
        <FoliCanvas className="review-pages" />
        <FoliComments />
      </div>
    </FoliEditorProvider>
  );
}
```

```css
.review-body {
  display: flex;
  align-items: flex-start;
  background: var(--foli-canvas-background);
}
.review-pages {
  flex: 1 1 auto;
  min-width: 0;
}
```

`.foli-comments` is `flex: 0 0 18rem` in the default stylesheet. Each thread is positioned
level with its text, so the pane must scroll with the pages: put both in the same scrolling
container, not the pane in a fixed sidebar of its own.

`FoliComments` takes `editor` explicitly too, when it is outside the provider. Its other props:

- `hidden`: not shown, but still following the editor, so a comment made meanwhile opens for
  writing once it shows. `FoliEditor` uses this for `"auto"`.
- `label`: the pane's accessible name, default "Comments".
- `className`: added to the `aside.foli-comments` element.

Do not render two panes for one editor: both would open the same new comment for writing.

## Comments from code

The comment commands are on `editor.commands`, and also exported from `@folijs/core` for
`editor.run`. Each is its own undo step and returns `false` when it does not apply.

| Command                                       | What it does                                                             |
| --------------------------------------------- | ------------------------------------------------------------------------ |
| `addComment(content, { author?, initials? })` | Comments the selection. At a caret, a point; select-all, the whole text. |
| `replyToComment(id, content, options?)`       | Adds a reply at the end of `id`'s thread.                                |
| `editComment(id, content)`                    | Replaces a comment's content.                                            |
| `resolveComment(id, done = true)`             | Resolves (or, with `false`, reopens) the whole thread.                   |
| `deleteComment(id)`                           | Deletes a comment, its replies and their anchors.                        |
| `deleteAllComments()`                         | Deletes every comment.                                                   |

`content` is a string (a paragraph per line) or schema v3 paragraphs. `author` defaults to the
editor's. Comments anchor in the body only: `addComment` returns `false` in a header, footer or
note.

The comments themselves are in the document: `editor.getDocument().comments`, an array of
`CommentJSON` (`id`, `author`, `initials?`, `date?`, `content`, `parent?` for a reply, `done?`
when resolved).

```tsx
import { FoliEditor, type FoliEditorHandle } from "@folijs/react";
import { useRef } from "react";

export function ReviewTools() {
  const ref = useRef<FoliEditorHandle>(null);

  const flagSelection = () => {
    ref.current?.editor.commands.addComment("Check this figure.", { initials: "QA" });
  };

  const resolveAll = () => {
    const editor = ref.current?.editor;
    if (!editor) return;
    // Thread starters only: resolving one resolves its replies.
    for (const c of editor.getDocument().comments)
      if (c.parent === undefined && !c.done) editor.commands.resolveComment(c.id);
  };

  return (
    <>
      <button type="button" onMouseDown={(e) => e.preventDefault()} onClick={flagSelection}>
        Flag selection
      </button>
      <button type="button" onClick={resolveAll}>
        Resolve all
      </button>
      <FoliEditor ref={ref} author="Ada Lovelace" />
    </>
  );
}
```

`onMouseDown={(e) => e.preventDefault()}` keeps the selection in the document when the button is
clicked: `addComment` comments whatever is selected.

A comment added from code with content is simply shown. Only an empty comment, as New comment
makes it, opens for writing in the pane. `addComment("")` from your own button does the same as
the toolbar's.

`commentAnchors(editor.state.doc)` gives each comment's `start`, `end` and `reference`
positions, for code that needs the commented text.

### Watching comments

`onChange` runs after comment changes as after any other. `change.document.comments` is the list
as it is now:

```tsx
import { FoliEditor, type FoliChange } from "@folijs/react";
import { useState } from "react";

export function WithOpenCount() {
  const [open, setOpen] = useState(0);
  const count = (change: FoliChange) =>
    setOpen(change.document.comments.filter((c) => c.parent === undefined && !c.done).length);
  return (
    <>
      <p>{open} open comments</p>
      <FoliEditor onChange={count} />
    </>
  );
}
```

`change.document` is serialized on first read. For a long document, read it after a pause in
typing, not on every keystroke (as [getting started](../getting-started.md#load-and-save) does
for saving).

## Mentions

`mentions` is who a comment can tag. Typing `@` in a comment or reply suggests them by name or
address; Up and Down move, Enter or Tab picks, Escape closes the list. A pick writes `@Name`
linked to `mailto:` the address, as Word does. Anyone can be tagged, signed in or not.

```tsx
import type { CommentMention } from "@folijs/core";
import { FoliEditor, type MentionEvent } from "@folijs/react";

// A list, or a function from the text after `@` to people (it may return a promise).
const findPeople = async (query: string): Promise<CommentMention[]> => {
  const response = await fetch(`/api/people?q=${encodeURIComponent(query)}`);
  return response.ok ? response.json() : [];
};

const notify = ({ comment, people }: MentionEvent) => {
  void fetch("/api/notify", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ commentId: comment.id, emails: people.map((p) => p.email) }),
  });
};

export const Tagged = () => (
  <FoliEditor author="Ada Lovelace" mentions={findPeople} onMention={notify} />
);
```

`onMention` runs once per save, with only the people the comment did not tag before. It runs
for comments saved in this pane only. Comments made elsewhere (by code, an agent or a
collaborator) do not call it; a server finds their tags with `commentMentions(comment)` from
`@folijs/core`.

At most eight suggestions show. With a function, only the answer to the latest query is used.

## Reviewing with tracked changes

The pane shows comments only. Tracked changes are drawn in the pages, in their authors' colors,
and reviewed with the toolbar or with commands. A typical review:

1. The author turns tracking on: `trackChanges` on `FoliEditor` (read once), the toolbar's Track
   changes item, or `editor.commands.setTrackChanges(true)`. The setting is saved in the
   document.
2. Reviewers edit; each edit is recorded in their `author` name. They comment where an edit
   needs a reason.
3. The author goes through the changes: Previous and Next, Accept and Reject, Accept all and
   Reject all.

Review ▸ Show Markup chooses what shows (comments, insertions and deletions, formatting, by person) and whether changes stand
in balloons beside the page. Review ▸ Reviewing Pane lists every change, those in headers, footers, notes and text boxes too:
Enter goes to one, Accept and Reject act on it. What Show Markup hides still counts: it is in the pane, and Accept all accepts
it. Accept all changes shown, in Accept's menu, leaves it.

The toolbar items for this are `trackChanges`, `reviewView`, `previousChange`, `nextChange`,
`acceptChange`, `rejectChange`, `acceptAll`, `rejectAll`, `showMarkup` and `reviewingPane` in `toolbarItems`; the Review tab of
`defaultToolbarTabs` has them; in `wordRibbonTabs` Accept all and Reject all are in Accept's and
Reject's menus. The same as commands:

```tsx
import { acceptChangeAndNext, rejectChangeAndNext } from "@folijs/core";
import { useCommand } from "@folijs/react";
import type { MouseEvent } from "react";

// Inside FoliEditor's children or a FoliEditorProvider.
export function ReviewButtons() {
  const accept = useCommand(acceptChangeAndNext);
  const reject = useCommand(rejectChangeAndNext);
  const keep = (e: MouseEvent) => e.preventDefault();
  return (
    <>
      <button type="button" disabled={!accept.enabled} onMouseDown={keep} onClick={accept.run}>
        Accept and next
      </button>
      <button type="button" disabled={!reject.enabled} onMouseDown={keep} onClick={reject.run}>
        Reject and next
      </button>
    </>
  );
}
```

`editor.commands.acceptAllChanges(author?)` and `rejectAllChanges(author?)` take one reviewer's
changes only when given a name. `reviewView` (`"markup"`, `"simple"`, `"final"`) sets how changes
show. The full list is in [the Editor reference](../api.md#editor).

### Comment-only reviewers

`commentOnly` makes an editor for someone who may comment but not edit:

```tsx
<FoliEditor initialContent={doc} author="Grace Hopper" commentOnly />;
```

The canvas is read-only. The toolbar keeps New comment, undo and redo, the review view and change
navigation, Navigate and a few View items. Accept and Reject are off. Core's `commentOnly`
plugin refuses every other local change. In the pane the user can reply to any thread, resolve
and reopen any thread, and edit and delete only their own comments (`onlyOwnComments` follows
`commentOnly` unless you set it).

This is not access control. A user can change the page's code. A server that accepts edits
checks them with `onlyCommentSteps(doc, steps, { author })` from `@folijs/core`.

`onlyOwnComments` on its own only hides buttons. Commands still change any comment.

## Styling

The pane takes the theme's variables ([theming](../guides/theming.md)): thread cards use
`--foli-page-background`, `--foli-page-shadow` and `--foli-border-color`, the text
`--foli-text-color`, and the active thread `--foli-focus-ring`. For more, style its classes:

| Selector                             | What it is                                                                                  |
| ------------------------------------ | ------------------------------------------------------------------------------------------- |
| `.foli-comments`                     | The pane (`aside`).                                                                         |
| `.foli-comments-header`              | The Open / Resolved switch.                                                                 |
| `.foli-comments-resolved`            | The list of resolved threads.                                                               |
| `.foli-comments-empty`               | "No comments" and its variants.                                                             |
| `.foli-comment-thread`               | A thread card. `[data-active]` while the caret is in its text, `[data-done]` when resolved. |
| `.foli-comment`                      | One comment or reply.                                                                       |
| `.foli-comment-meta`                 | Author and date.                                                                            |
| `.foli-comment-text`                 | The comment's paragraphs.                                                                   |
| `.foli-comment-mention`              | A tagged `@Name`.                                                                           |
| `.foli-comment-actions`              | The buttons.                                                                                |
| `.foli-comment-form`                 | The write, edit or reply form.                                                              |
| `.foli-comment-people`               | The `@` suggestions list.                                                                   |
| `.foli-content .foli-comment-active` | The text of the focused thread, in the pages.                                               |

A wider pane:

```css
.acme-editor .foli-comments {
  flex-basis: 22rem;
}
```

The empty-state line is drawn on the canvas background, not on a card: in a dark theme give
`.foli-comments-empty` a light color ([theming](../guides/theming.md#dark)). The whole list of
classes is in [styling.md](../styling.md#elements-and-classes).

## Messages and language

The pane's strings are listed in `commentsMessages`. `FoliEditor`'s `locale` translates them
with everything else:

```tsx
import { FoliEditor } from "@folijs/react";
import { es } from "@folijs/react/locales/es";

export const Spanish = () => <FoliEditor locale={es} />;
```

A standalone pane takes `messages`, by the English text. Make the object once, outside the
component, so it is the same on every render:

```tsx
import { FoliComments } from "@folijs/react";

const notes = { Comments: "Notes", Resolve: "Done", "No comments": "No notes yet" };

export const NotesPane = () => <FoliComments messages={notes} />;
```

Its own `messages` win over the locale's. Strings with `{name}` or `{count}` keep the
placeholder. To use a locale with composed components, wrap them in `FoliLocaleProvider`
([localization](../guides/localization.md#components-an-app-composes)).

## Gotchas

- `author` is read once. To switch users, give `FoliEditor` a new `key`.
- The pane must share a parent with the pages. In a portal or a separate scroll container it
  finds no text and stacks the threads at the top.
- `onlyOwnComments` compares names. Two people with one name are one author to it.
- Comments in content Foli keeps verbatim (blocks it does not model) cannot be deleted:
  `deleteComment` returns `false` and the pane shows no Delete.
- A comment whose text is deleted goes with it, replies included. A tracked deletion keeps it
  until the deletion is accepted.

## See also

- [FoliComments reference](../api.md#folicomments)
- [FoliEditor](editor.md) and its [reference](../api.md#folieditor)
- [Toolbar](toolbar.md) and [menus](menus.md) for New comment and the Review items
- [Real-time collaboration](../guides/collaboration.md): comments from peers
