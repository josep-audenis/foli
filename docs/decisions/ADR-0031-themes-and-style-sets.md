# ADR-0031: Themes and style sets (schema 20)

- **Status:** Accepted when merged, tasks 55.1 to 55.5 (2026-12-30), by an agent's review, as the owner
  asks for phases (task by task, merged after review).
- **Context:** A Word document takes most of its colors and fonts from its theme, by name. Foli read the
  theme and could not change it: many things kept only the color the name gave when the file was read,
  so another theme would have changed the text and left the tables, shapes and charts as they were.

## What Word does

Word 16, hidden, on files made for it (its object model, the files it saves, its PDF).

| Question                                 | Word                                                                                                                                                                              |
| ---------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| A color with `w:themeTint`, `themeShade` | The slot's color, its luminance (HSL) scaled towards white or black. With both, the tint. The `w:val` beside it is not looked at                                                  |
| A drawing's `a:schemeClr` with changes   | Each change applied in the order of the file: `tint` and `shade` in linear light, `lumMod`, `lumOff`, `satMod`, `satOff`, `hueMod`, `hueOff` in HSL, saturation allowed past full |
| A stored color that is not its theme's   | Draws the theme's, and writes that one back on save                                                                                                                               |
| A package with no theme part             | Its own default: Office 2023's colors, Aptos Display and Aptos                                                                                                                    |
| Changing a theme's colors                | Rewrites the theme part and the `w:val`, `w:color` and `w:fill` beside every link. A chart's and SmartArt's parts follow by their own links                                       |
| Tracking                                 | None of it is a tracked change                                                                                                                                                    |

## Which colors and fonts keep their link

| What                                                                                     | Before 55                            | Now                                                                          |
| ---------------------------------------------------------------------------------------- | ------------------------------------ | ---------------------------------------------------------------------------- |
| Text color; fonts, by script (Latin, East Asian, complex)                                | Linked; a tint drawn as stored       | Linked, the tint computed                                                    |
| Borders of paragraphs, tables, cells and pages; their fills; table styles and bands      | Linked, drawn as stored              | Linked, computed                                                             |
| Page color                                                                               | Linked, drawn as stored              | Linked, computed                                                             |
| Underline color, a run's shading                                                         | Lost in the model (the file kept it) | Linked (schema 20)                                                           |
| Shapes and text boxes: fill, gradient stops, line, shadow, text color                    | Lost in the model (the file kept it) | Linked (schema 20)                                                           |
| Charts: series, points, lines, axes, gridlines, text, fill, border, font                 | Lost in the model (the part kept it) | Linked (schema 20)                                                           |
| SmartArt's drawing: fills, lines, text, font                                             | Lost in the model (the part kept it) | Linked (schema 20)                                                           |
| New shapes, chart series, table styles, cover pages, colors picked from the theme's grid | Written as plain colors              | Written with their link                                                      |
| Highlight                                                                                | Word has no theme colors here        | The same                                                                     |
| A chart with a theme or a color map of its own                                           | Plain                                | Plain: it does not follow the document's                                     |
| A file whose `w:clrSchemeMapping` is not the usual one                                   | Plain in drawings                    | Plain in drawings; text and borders by the usual mapping                     |
| Watermarks, VML text boxes, a pattern's own color                                        | Plain                                | Plain: VML has no real link, and patterns are not drawn. The file keeps them |

## Decision

1. **A link is computed when it is drawn**, by one set of functions in core (`v3/themecolor.ts`) that
   import, pages, PDF, the
   palettes and a paste share (HTML and Markdown exports write no colors). No text, table or shape is rewritten by a
   new theme: the change is one `EnvelopeStep` whatever the document's size, and what others add at that
   moment follows it too.
2. **The stored color is drawn where it is within one level per channel of the computed one.** Word's
   rounding is not public, and Foli's is that close to every color probed. A file whose colors fit its
   theme looks as before, to the pixel. One whose colors do not (heading colors of one theme in a file
   with another) changes, to what Word shows.
3. **Schema 20**: links beside the colors that had none. In a drawing a link is `{ color, mods? }`,
   DrawingML's names in the file's order, from a closed list and checked as data; its key says whose it is
   (`theme` beside `color`, `fillTheme` beside `fill`, and so on). On an underline and a run's shading, the
   same three keys as on a border. The color stays beside its link, for readers that do not compute it.
   What sets a color without giving a link takes the link away.
4. **The version is raised only by such a link.** A document says 20 when it holds one, else what it said.
   Changing the theme, its colors or fonts, a style set and the paragraph spacing write only keys that
   earlier releases know. What that means for them:
   - A release before this one refuses a document that says 20, with a message that says so.
   - In a shared session on a document that says 20, it cannot join. In one that does not, it stays
     connected through a new theme, a style set, a new table or text colored from the theme, and shows the
     theme's text; tables and drawings show the colors they had. **It is stopped by the first change that
     stores a schema 20 link**: a shape or a cover page inserted, a shape, line or underline colored from
     the theme's part of a palette, a series added to a chart, or such content pasted. Nothing it had sent
     is lost; it goes on once updated.
5. **Documents saved before this keep plain colors in their drawings** until the `.docx` is imported again.
   Taking the links from their kept XML at load would raise the version of every stored document with a
   shape in it. Their file still has the links, and Word follows them: an export takes the file's links for
   such a document only (its stored version is below 20), so an unedited one comes out as it was, and in any
   other a color without a link is one without a link.
6. **A document without a theme** gets, with its first theme, one that looks as it does (the standard
   colors, its own font); its text and headings take their fonts from it from then on. One undo takes all of
   it back.
7. **Two people at once.** Colors and fonts are each one side's, whole: never half of a palette. One's
   colors hold with the other's fonts. Of two themes, or two style sets, the later one holds, whole. **A
   later choice by someone else also holds whole against undo and redo**: undoing or redoing an earlier
   choice then leaves that choice alone entirely, never a mix of the two. So it is too when the undo was
   made before the other choice arrived, and when the other choice is of the theme's colors or fonts alone.
   With nobody else's choice in between, or theirs undone, undo restores everything the choice changed.
8. **Themes, style sets and spacings are Foli's own**: eight, six and six, with names, colors, font pairs
   and sizes not taken from Word's. Text and links have a contrast of
   4.5 at least on both backgrounds, accents 3 on white, tested. Their fonts are ones Foli has a stand-in for. A file's own theme is shown by the
   name it has (`packageTheme`), and an app can add its organization's (`themes`).
9. **A style set** changes the defaults, Normal, the headings, Title, Subtitle, the quotes, the caption and
   the like, and adds those missing. It keeps formatting given to text directly, styles the document made,
   table, list and character styles, and of each style its name, base, next style, numbering, outline level
   and place in the gallery. **Paragraph Spacing** changes the defaults, and Normal's own spacing where it
   has one; styles with a spacing of their own keep it.
10. **Set as Default is the app's.** Foli gives it the look as JSON (`onSetAsDefault`) and puts one on a new
    document (`withDocumentLook`). It stores nothing itself, and without the prop there is no such button.
11. **A preview is in the view only.** `StoryView.preview(command)` draws the pages from the document as the
    command would leave it. It is no transaction: never sent, saved or undoable, and gone on Escape, on
    leaving the menu, on any change of the document, when the window loses focus, before fields are updated
    and before printing. The focus, an open header or footer and the reader's place are as they were after
    it; where a choice or an edit ends it, the block being read stays in place. It
    starts when the pointer or the keys rest for 120 ms, and only up to 2,000 blocks (`PREVIEW_BLOCKS`), as
    fonts and spacing move every line; in a longer document the menus' samples show the choice.
12. **On export only what changed is written.** The theme part is edited in place: a color that did not
    change keeps its element, and the effects, the fonts by script and the extensions stay. When the theme
    changed, the plain values beside each link are written again, for readers that look at them. A package
    without a theme gets a part when the document has a theme or a link. A document that changed nothing
    comes out as before, byte for byte.
13. **The agent** has one tool, `set_look`, only where untracked edits are allowed
    ([ADR-0024](ADR-0024-untracked-agent-edits.md)).

## Alternatives

- **Rewriting every color when the theme changes**: thousands of steps to merge with what others type, and
  text added at that moment would keep the old theme.
- **Finding the links in the kept XML when they are needed**, without a schema: after one change of the
  theme that XML cannot tell a color someone set from one of the old theme.
- **The theme's name in the document**: a key earlier releases do not know, in every imported file. Foli's
  themes are known by their values instead.
- **A preview made by a transaction and undone**: others in a session would see it, and undo would have it.

## Consequences

- A document made in Foli that holds a shape or a cover has a theme part when exported, as Word's have.
- A chart or shape with a gradient or a saturation change is drawn nearer Word than before, and so not
  always as before (decision 2).
- Not built: Word's Effects menu (a file's effects stay), a dialog for a spacing of one's own, saving a
  theme or a style set under a name.
- **Only a person can confirm**: a real input method during someone else's change of theme (the composition
  is kept, tested with a simulated one), the menus with a screen reader and by touch, and Word's own dialogs
  on the screen.
