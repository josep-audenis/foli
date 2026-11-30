# ADR-0022: Charts and SmartArt drawn from what Word cached (schema 16)

- **Status:** Accepted when merged, task 40.1 (2026-11-30), by an agent's review, as the owner
  asked for Phase 40 (one PR per task, reviewed, merged).
- **Context:** until Phase 40 a chart or a SmartArt graphic was an opaque run: its `w:drawing`
  kept verbatim with a label, nothing drawn where it stands, its place on the page empty. Word
  writes a chart as a drawing whose graphic (`a:graphicData`, `c:chart r:id`) points to a chart
  part (`word/charts/chartN.xml`) holding the chart's description and the values it shows, cached
  from the workbook embedded beside it (`word/embeddings/*.xlsx`); a SmartArt graphic as a drawing
  pointing (`dgm:relIds`) to four parts (data, layout, quick style, colors) and, through the data
  part's `dsp:dataModelExt`, to a fifth Word adds: the drawing it made of them (`dsp:drawing`,
  shapes with their geometry, fill, line and text, in the graphic's box). Phase 34 draws shapes
  (preset and custom geometry, fills, gradients, lines) and resolves theme colors. The view draws
  from the model only: it cannot read a package's parts.

## Decision

1. **A chart or a SmartArt graphic is a `graphic` node (schema 16)**, a run atom placed as a
   picture is: `kind` (`chart` or `smartArt`), `width`/`height` (EMU), `float` (a picture's),
   `alt`, `title`, `decorative` (`wp:docPr`), `ext` (the `w:drawing` read, verbatim) and what it
   is drawn from: `chart` for a chart, `drawing` for a SmartArt graphic. Both are read from the
   parts on import and never written back: they are what the parts said when read (the cache of a
   cache), as `opaqueInline`'s label is. Read where a picture is read (a `w:drawing` with one
   `wp:inline` or `wp:anchor` whose float the model holds); a chart part or a diagram part that
   cannot be found or read keeps the drawing opaque.
2. **Kinds drawn: column, bar, line, pie, doughnut, area and scatter**, clustered, stacked and
   100% stacked where Word has them, with markers, data labels showing values, a title, a legend
   and the axes' labels and gridlines. `chart.type` is `other` for the rest (radar, bubble,
   stock, surface, 3-D, a combination of two chart groups in one plot area, and anything newer),
   drawn as a **placeholder**: the chart's box, its border and its title, nothing invented. A
   Word 2016 chart (`cx:chart`, waterfall, treemap…) is inside `mc:AlternateContent` and stays
   opaque.
3. **Drawn as SVG by Foli's own code, no charting dependency** (`packages/view/src/word/charts.ts`).
   A charting library draws its own look from its own description: none reads DrawingML's, lays
   out a title, legend and plot area as Word does, scales an axis as Excel does or draws in an
   SVG Foli places on its pages; the small ones still need all that written, and the complete ones
   (Chart.js, ECharts, Vega) are 70 kB to 1 MB minified, with canvas drawing that `exportPdf` would
   rasterize. Foli's drawing is a few kilobytes in `@folijs/view`, whose budget is raised for it.
   Read from an untrusted file, a chart holds 32 768 values at most and a package's charts
   262 144 (a part named by many drawings is read once): past that, a chart is a placeholder.
4. **A chart is drawn from its cached values** (`c:strCache`, `c:numCache`, never the embedded
   workbook): its categories, each series' name, values (a scatter's x and y), colors (a pie's per
   point), line and marker; its title (its text, typed or a cell's; else Word's own, marked
   `auto`: an empty `c:title`, or none while `c:autoTitleDeleted` is off, with one series is the
   series' name, an empty one over several `Chart Title`; an automatic title does not name the
   chart for assistive technology or the agent), legend position, gap and overlap, hole size, axis
   minimum and maximum when set, number format (General, fixed decimals, percent, thousands, and
   dates as `m/d/yyyy`-like codes; others as General) and its text's size, color and bold, the
   theme's minor font, and colors resolved from the theme (`a:schemeClr` with `lumMod`, `lumOff`,
   `tint`, `shade`) on import. Laid out as Word's default chart style lays it out: the title at the
   top, the legend at its side, the plot area the rest; an axis's scale is Excel's automatic one
   (a major unit of 1, 2 or 5 times a power of ten, the maximum the next unit above the data).
   Numbers are written with the chart's `c:lang` (Word uses the computer's settings: a Word on a
   Spanish Windows shows `3,5`).
5. **SmartArt is drawn from Word's cached drawing**, through Phase 34's shapes: each `dsp:sp` is
   read as a shape's attributes (geometry, adjust values, custom geometry, rotation, flips, fill,
   gradient, line, its theme style resolved) and its place in the graphic (`a:off`), with its text
   (`dsp:txBody`: paragraphs of runs, alignment, size, bold, italic, color; the box of
   `dsp:txXfrm`, its insets and anchor). The data, layout and style parts are not run: Foli has no
   SmartArt layout engine. A graphic without a cached drawing (some other producers write none)
   is drawn as a placeholder.
6. **Read-only, one object.** Neither the data nor the text is edited. A graphic is selected,
   moved, resized, deleted and wrapped as a picture (40.4: Layout Options, Position, Size, Wrap
   Text, Bring Forward…), its alt text and title set as a picture's. Export writes an unchanged
   graphic byte for byte (`ext`); a changed one has its frame written into `ext` by `frameEdits`
   (size, position, wrapping) and its `wp:docPr` alt text and title; its parts are never touched.
   Resized, a chart is drawn anew at its size (Word does the same from its part); a SmartArt
   graphic's cached drawing is scaled to it (Word lays it out anew on opening). Word does not
   open a file where two drawings name the same chart or diagram parts (checked with Word 16): a
   copy pasted in its document gets copies of its parts (and of what they relate to: the
   workbook, the chart's style and colors, the diagram's cached drawing) under new names, as Word
   makes when it pastes one (40.4). A graphic is pasted from and into its own document's body
   only: from another document, a header or a note, or into one, it has no parts there and is
   left out, as it is from the copy a header unlinked from the previous section gets.
7. **Accessible:** the drawing is `role="img"` named by its alt text, else its title (the chart's
   title for a chart), and hidden from assistive technology when marked decorative.
8. **Checked against Word.** The corpus gains `14-charts-smartart.docx`, Word-made with Word 16
   automation (eight charts of every kind drawn and a radar chart, a stacked column chart floating
   wrapped square, Basic Process, Hierarchy, Basic Cycle and Vertical Bullet List SmartArt). A
   graphic is drawn close to Word's when, in its box, Foli's page and Word's PDF (pdf.js at 96 px
   per inch) agree by ink within 2 px (`apps/playground/src/ink.ts`) with a score of at least
   **0.8 for a chart** (axis labels and legends are small text: Word's hinting and the decimal
   comma of the computer that made the PDF cost more than a shape's edges) and **0.85 for
   SmartArt**; the placeholder is not compared. The drawing is compared in its box: Word's box
   is where Word's reference says (`graphics`), looked for 12 px around, and how far Foli's box is
   from it recorded (40.2 measured Foli's lines holding an inline graphic 2 pt taller than Word's:
   the line's half-leading below it, as for an inline picture; limitations.md). Word
   16 opens Foli's unchanged and moved graphics without repair, and the parts come back
   byte-identical (`scripts/corpus/graphic-roundtrip.mjs`, 40.4).
9. **Schema 16.** A `graphic` node needs it; a document saying 15 or less holding one is refused.
   v15 → v16 changes the version only: a chart an earlier release kept opaque stays so until the
   `.docx` is imported again.

## Options rejected

- **Drawing in the view from the parts** (the parts as resources): the view would parse
  DrawingML's chart and diagram XML, a package would have to be at hand wherever a document is
  shown (it is not: a document is JSON), and every app that keeps documents would keep the parts.
- **A charting library** (Chart.js, ECharts, Vega-Lite, a small SVG one): see 3.
- **Running SmartArt's layout definitions**: a layout engine for `dgm:layoutDef` (algorithms,
  constraints, rules) is a project of its own; Word caches the drawing for readers like Foli.
- **Charts as pictures** (`mc:Fallback`): Word writes no picture of a chart in a `.docx`.

## Consequences

- Everything that walks picture-like objects (selection, Layout Options, move, resize, wrap,
  order, delete, copy) walks `graphic` too (40.4).
- Data labels other than values, trendlines, error bars, secondary axes, logarithmic scales,
  axis titles, gradients and pictures in series, and per-point colors of bars are not drawn yet;
  the chart's look is Word's default style, whatever style the part names.
- The agent and the text exports read a graphic as its alt text or title (`[chart: …]`).
