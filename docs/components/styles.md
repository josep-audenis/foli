# Styles pane

`FoliStyles` is a column beside the pages with two panes, each shown when it is asked for:

| Pane               | Opens with                                                      | What it is for                                                           |
| ------------------ | --------------------------------------------------------------- | ------------------------------------------------------------------------ |
| Styles             | Ctrl+Alt+Shift+S, the small button of the ribbon's Styles group | Apply a style, make one, change, delete                                  |
| Applied formatting | Shift+F1                                                        | See what comes from a style and what is direct, and clear each by itself |

`FoliEditor` includes it. Every prop is listed in the reference: [FoliStyles](../api.md#folistyles).

## The Styles pane

- Show has three choices: the recommended styles, those in use, or all. Show each style's look draws
  each name in its own font, size and color.
- The current style is marked. A press applies one: a paragraph style to the selected paragraphs, a
  character style (marked a) to the selected text, a linked one (¶a) to the text when part of one
  paragraph is selected.
- Each style has a menu (▾, or a right click): Update to match the selection, Modify, add to the
  Styles gallery or remove from it, Delete. The ribbon's Styles gallery has the same menu.
- New Style starts from the selection: its style as the base and the formatting it has on top.
- Update to match the selection takes how the selected text looks. Where the selected paragraphs
  differ the style keeps what it says, and its numbering stays.

## Applied formatting

Four rows: the paragraph's style and its own formatting, the text's style and its own formatting. At a
caret the text is the word it is in. Off is formatting a style gives and the text takes away, (several)
what only some of the selection has. Clear takes one row's off and leaves the others.

Changing a style changes all the text in it, and in the styles based on it. Formatting put on the text
directly stays. Each change is one undo step, and Track Changes does not record it, as in Word. Word's
own styles can be changed, but not renamed or deleted. Text of a deleted style shows in the default
style; undo gives the style back with its text.

## In your own layout

Put it in the same flex row as the pages, after them. The ribbon's Styles pane button and the two
shortcuts only switch the panes on: without `FoliStyles` nothing shows. New Style and Modify Style are the toolbar's
dialogs: without a `FoliToolbar` on the editor pass `dialogs={false}`, which leaves the two out.

```tsx
import { FoliCanvas, FoliEditorProvider, FoliStyles, FoliToolbar } from "@folijs/react";

export const WithStyles = () => (
  <FoliEditorProvider>
    <FoliToolbar />
    <div style={{ display: "flex" }}>
      <FoliCanvas />
      <FoliStyles />
    </div>
  </FoliEditorProvider>
);
```

## From code

The panes' switches and everything they do are core commands:

```ts
import {
  changeStyle,
  createStyle,
  type Editor,
  styleDefinition,
  styleProblem,
  toggleStylesPane,
} from "@folijs/core";

export function restyle(editor: Editor) {
  // Every Heading 1 in blue at once, in one undo step.
  const own = styleDefinition(editor.state, "Heading1")?.run ?? [];
  const run = own.filter((mark) => mark.type !== "color");
  editor.run(
    changeStyle("Heading1", { run: [...run, { type: "color", attrs: { value: "1F6FEB" } }] }),
  );

  // A style of the house, or the reason it cannot be made ("name-taken"…).
  const clause = { name: "Clause", basedOn: "Normal", paragraph: { indent: { left: 720 } } };
  const problem = styleProblem(editor.state, null, clause);
  if (problem === null) editor.run(createStyle({ type: "paragraph", ...clause }));

  editor.run(toggleStylesPane);
  return problem;
}
```

`run` and `paragraph` replace what the style said of itself, so to add to it start from
`styleDefinition(state, id)`, as above. Lengths are twentieths of a point, sizes half points, as in the
[document model](../document-model.md).

## See also

- [The styles' API](../api.md#folistyles) and its commands under Word formatting
- [Styling](../styling.md): the classes to restyle
- [Limitations](../limitations.md#styles-phase-50)
