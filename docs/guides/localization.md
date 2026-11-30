# Localisation

Foli's components speak English unless they are given another language. This page shows how to
use the six shipped languages, change a few words of one, make your own, and what is not
translated. The reference (each component's `messages`, the lists of messages) is in
[api.md](../api.md#languages).

## A shipped language

Foli ships its components in Spanish, Catalan, French, German, Italian and Portuguese (Portugal),
in Microsoft Word's words for each language where Word has the same command. Each is its own
entry point, so an app that imports none pays nothing for them:

```tsx
import { de } from "@folijs/react/locales/de"; // or es, ca, fr, it, pt
```

A component showing it (`FoliEditor` and `wordRibbonTabs` from `@folijs/react`):

```tsx
export function GermanEditor() {
  return <FoliEditor locale={de} toolbar={wordRibbonTabs} statusBar contextMenu />;
}
```

`locale` reaches every component `FoliEditor` shows: the ribbon and its dialogs and galleries,
its KeyTips (they come from the translated names), the status bar, the rulers, the right-click
menu, the mini toolbar, the File tab, the print preview, the outline, the comments pane, the find
panel, Go to, the bookmarks, the keyboard shortcuts' help, and the document's accessible name. A
new `locale` changes them all at once: keep the object's identity between renders (import it,
or keep it in state) so nothing renders again for nothing.

The locale's `lang` (`"de"`, `"pt-PT"`…) also:

- names languages in Set Proofing Language and the status bar ("Englisch (Vereinigtes
  Königreich)");
- writes dates and numbers in the File tab, the status bar and Word Count;
- is the `lang` attribute of each component's root, so a screen reader reads a German ribbon in
  German on an English page. Set the page's own `<html lang>` as usual.

To load a language only when the reader picks it, import it dynamically:

```tsx
const LOCALES = {
  de: () => import("@folijs/react/locales/de"),
  fr: () => import("@folijs/react/locales/fr"),
};

export function PickedLanguage() {
  const [locale, setLocale] = useState<FoliLocale>();
  const pick = async (name: keyof typeof LOCALES) => setLocale((await LOCALES[name]()).default);
  return (
    <>
      <button type="button" onClick={() => void pick("de")}>
        Deutsch
      </button>
      <FoliEditor locale={locale} />
    </>
  );
}
```

## Components an app composes

`FoliEditor` provides its `locale` to the components in its `children` too. An app that puts the
components together itself (`FoliToolbar`, `FoliStatusBar`, `FoliComments`… around its own
`EditorView`) wraps them in `FoliLocaleProvider`:

```tsx
export function Composed({ editor }: { editor: Editor }) {
  return (
    <FoliLocaleProvider locale={es}>
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
      <FoliStatusBar editor={editor} />
    </FoliLocaleProvider>
  );
}
```

## Changing a few words

A component's own `messages` win over the locale's, by the message's English text:

```tsx
// Made once, outside the component: the same object on every render.
const fewWordsProps = { messages: { Comments: "Notas" } };
export const fewWords = <FoliEditor locale={es} toolbarProps={fewWordsProps} />;
```

Or spread a shipped locale into your own:

```tsx
export const myEs: FoliLocale = { ...es, messages: { ...es.messages, Comments: "Notas" } };
```

## A language of your own

A locale is `{ lang, messages }`: a BCP 47 tag and every message by its English text.
`foliMessages` lists them all (about 1,150). Start from a `FoliLocale` (what is missing shows in
English); type the finished one `CompleteLocale` to be told, by the compiler, which messages are
missing and which keys are not messages:

```ts
export const gl: FoliLocale = {
  lang: "gl",
  messages: {
    Bold: "Negra",
    "Page {page} of {pages}": "Páxina {page} de {pages}",
  },
};
```

- `{name}` in a message is a value filled in: keep it, in any order the language needs.
- Keep `…` where the English has it: it says the entry opens a dialog.
- One English text is one message wherever it is shown ("Normal" is the style and a margins
  preset): a language that needs two words for it cannot have them.
- Word's built-in style names (Normal, Heading 1…), the table style gallery's and the shapes'
  are messages: give Word's names in that language. A document's own style names are not.
- Key names in the keyboard shortcuts' help ("Ctrl", "Shift", "Home key"…) are messages too:
  Word's German says "Strg", "Umschalt", "Pos1".
- A locale missing some messages still works (they show in English); `FoliLocale` types it.

A new release may add messages; the changelog names them. A `CompleteLocale` of your own then
fails to compile until you add them, which is the point.

## Not translated

- What commands write into the document: a watermark's "DRAFT", a caption's label ("Figure 1",
  whatever the Caption dialog shows), an empty table of contents' "No table of contents entries
  found." (Word writes them in its own language). The document's own text and style names are
  its own.
- The view's own strings (`@folijs/view`), such as the date picker's OK, a list control's "Choose
  an item" and "No items", and the accessible names of the header and footer areas, a shape or a
  text box.
- Messages are not plural-aware: they are worded to read well with any number ("Shortcuts
  found: {count}").
- No right-to-left language is shipped.

## Adding a shipped language (contributors)

Add `packages/react/src/locales/<lang>.ts` exporting the locale by name and as `export default
<lang>` (the dynamic import above reads `.default`), typed `CompleteLocale` (the type check and
`locale.test.tsx` then cover it), import it in `locale.test.tsx`'s `SHIPPED`, and the package's
`exports["./locales/*"]` already publishes it. Messages are collected from the components by
`scripts/toolbar-messages.mjs` (the toolbar's) and by each component's own list
(`statusBarMessages`, `commentsMessages`…). `pnpm check` fails when the toolbar's sources show a
literal string without `t()`, and `locale.test.tsx` when the components it renders (the ribbon,
status bar, rulers, comments, find panel, outline) show one; a new dialog needs its own check.
