# Components

`@folijs/react` ships the parts of a Word-like editor as React components. Use `FoliEditor` for
the whole editor in one tag, or make the editor yourself and place each part where your layout
needs it. This section shows how to use each one; [the API reference](../api.md#folijsreact)
lists every prop.

## Which component does what

| Component                                         | What it shows                                                     | Guide                                                                          |
| ------------------------------------------------- | ----------------------------------------------------------------- | ------------------------------------------------------------------------------ |
| `FoliEditor`                                      | The whole editor: toolbar, pages, comments, and the optional bars | [FoliEditor](editor.md)                                                        |
| `FoliCanvas`                                      | The pages alone                                                   | [Canvas, provider and hooks](canvas-and-hooks.md)                              |
| `FoliEditorProvider`, hooks                       | The editor for your own components                                | [Canvas, provider and hooks](canvas-and-hooks.md)                              |
| `FoliToolbar`                                     | A toolbar, a set of tabs or Word's ribbon                         | [FoliToolbar](toolbar.md)                                                      |
| `FoliMiniToolbar`, `FoliContextMenu`              | The toolbar over a selection, the right-click menu                | [Mini toolbar and context menu](menus.md)                                      |
| `FoliComments`                                    | The comments pane beside the pages                                | [FoliComments](comments.md)                                                    |
| `FoliNavigation`, `FoliOutline`                   | Find, replace and go to; headings; Word's Outline view            | [Navigation pane and outline](navigation.md)                                   |
| `FoliStyles`                                      | The Styles pane, what is applied here                             | [Styles pane](styles.md)                                                       |
| `FoliReviewingPane`                               | Every tracked change, accepted or rejected from a list            | [Reviewing](comments.md#reviewing-with-tracked-changes)                        |
| `FoliRestrictEditing`                             | What readers may do to the document                               | [Protected documents](editor.md#protected-documents)                           |
| `FoliAccessibility`                               | Check Accessibility: what is wrong, why, and its fix              | [Reference](../api.md#folirestrictediting-folireviewingpane-foliaccessibility) |
| `FoliRuler`, `FoliStatusBar`, `FoliLayoutOptions` | Rulers, the status bar with zoom, a picture's layout button       | [Ruler, status bar and layout options](ruler-and-status-bar.md)                |
| `FoliBackstage`, `FoliPrintPreview`               | The File tab, the print preview                                   | [Backstage and print preview](backstage-and-print.md)                          |

## Two ways to put them together

All in one: `FoliEditor` makes the editor and shows the toolbar, the pages and the comments pane.
Props turn the other parts on.

```tsx
import { FoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

export const Editor = () => <FoliEditor statusBar ruler contextMenu miniToolbar />;
```

Your own layout: `useFoliEditor` makes the editor, `FoliEditorProvider` hands it to every
component inside, and you place each one.

```tsx
import {
  FoliCanvas,
  FoliComments,
  FoliEditorProvider,
  FoliToolbar,
  useFoliEditor,
} from "@folijs/react";
import "@folijs/react/styles.css";

export function Editor() {
  const editor = useFoliEditor();
  return (
    <FoliEditorProvider editor={editor}>
      <FoliToolbar />
      <main className="layout">
        <FoliCanvas />
        <FoliComments />
      </main>
    </FoliEditorProvider>
  );
}
```

Inside `FoliEditor`'s `children` the same hooks work, so a component of yours can sit between
its toolbar and its pages and still reach the editor.

## Before you start

- Import `@folijs/react/styles.css` once. [Styling](../styling.md) and
  [theming](../guides/theming.md) change how the components look.
- `locale` on `FoliEditor`, or `FoliLocaleProvider`, sets the language of every component
  ([localisation](../guides/localization.md)).
- [Getting started](../getting-started.md) covers installing, loading and saving, and server
  rendering.
