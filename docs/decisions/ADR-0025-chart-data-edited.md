# ADR-0025: A chart's data edited, in its part and its workbook (schema 18)

- **Status:** Accepted when merged, task 45.1 (2026-12-18), by an agent's review, as the owner
  asks for phases (task by task, merged after review).
- **Context:** Phase 40 ([ADR-0022](ADR-0022-charts-smartart.md)) draws a chart from the values
  Word cached in its chart part (`c:strCache`, `c:numCache`) and writes the part back byte for
  byte; nothing edits it. A downstream user needs to (#445). Behind a Word chart is a workbook
  embedded in the package (`c:externalData r:id` → a `…/package` relationship → an `.xlsx`
  part); each series names its cells by formulas (`c:tx/c:strRef/c:f` `Sheet1!$B$1`,
  `c:cat/c:strRef/c:f` `Sheet1!$A$2:$A$5`, `c:val/c:numRef/c:f` `Sheet1!$B$2:$B$5`), and Word's
  Edit Data opens that workbook, reads the cells the formulas name and caches them again. A part
  whose cache alone was changed shows the new values until someone opens Edit Data in Word, which
  puts the old ones back. Word 16 makes the workbook a table (`xl/tables/table1.xml`, `ref`
  `A1:D5`, one `tableColumn` per column named as its header cell): a header that disagrees with
  its column's name is a workbook Excel repairs.

## Decision

1. **The data in the model (schema 18).** A chart's `chart` attribute keeps what it is drawn from
   (`categories`, each series' `name`, `values` and a scatter's `x`, `title`), read from the
   part's caches: on export the cache is what the chart's data is, and the workbook's cells are
   written from it only when the data was edited (a workbook that disagrees with its cache is
   left as it is otherwise). It gains four keys, read on import from the part:
   - `data`: where its data is and whether Foli edits it. `workbook`: an embedded workbook, the
     formulas laid out as Word lays them out (below): editable. `linked`: a linked external
     workbook (`c:externalData` to an external target, or formulas naming another file).
     `cache`: no workbook, the values only in the part. `ranges`: formulas Foli does not follow
     (several ranges, other sheets per series, series by rows, a value or name not one cell or
     one column, hidden series, `c15:filtered…Series`, that hold columns of the sheet). Missing
     (a chart an earlier release imported, or `type` `other`): read-only, imported again to edit.
   - `format`: the values' number format code (the first series' `c:val`, a scatter's `c:yVal`,
     `c:numCache/c:formatCode`), shown in Edit Data and kept for a new series.
   - `categoryValues` and `categoryFormat`: categories that are numbers or dates (`c:cat/c:numRef`,
     the corpus's area chart: `m/d/yyyy`) as their numbers and their format code; `categories`
     stays their text as shown. Edit Data shows the text; a category typed is read back as the
     unchanged text it was, a number, or a date `yyyy-mm-dd` (Excel's serial), and its text is
     made by `formatChartNumber`.
     Laid out as Word lays them out: one sheet; the categories (a scatter's x) in one column, rows
     r…s; each series' values in its own column over the same rows, its name in the cell above
     them; the series' columns one after another, the first right of the categories'.
2. **Core's API on `graphic`:** `chartData(node)` gives `{ categories, series: [{ name, values }],
   format, title, autoTitle, scatter, locked }` (`locked` why it is not edited, missing when it
   is), a scatter's categories its x values as text;
   `setChartData(pos, data)` and `setChartTitle(pos, title | null)` change the `chart` attribute
   in one undo step, the drawing redrawn from it. Checked within Phase 40's budgets (4096 points,
   255 series, 32 768 values); each series named on one line, the names distinct whatever their
   case (Word's table needs that), at least one category and one series, a pie one series (Word
   draws a pie's first only; a doughnut takes several); a scatter's categories numbers, numeric
   categories numbers or dates. A new series takes the
   theme's next accent (a pie's new slice too), a removed one goes with its look. A title linked
   to the only series' name (`auto`) follows it; `setChartTitle` makes a title typed, `null` none.
3. **Written back by Foli's own code, no spreadsheet dependency.** None is needed: the change is
   a few cells of one sheet, its table's range and column names, and the package is a ZIP Foli
   already reads and writes (`@folijs/docx`'s `zip.ts`, `xml.ts`). The spreadsheet libraries that
   write `.xlsx` (SheetJS: Apache-2.0, hundreds of kilobytes minified, its current releases served
   from its own site rather than npm; ExcelJS: MIT, larger with its dependencies) rewrite a whole workbook from their own
   model, which loses what they do not model (Word's table, extensions, revision ids): the
   opposite of lossless. On export, a chart whose `chart` differs from what its part says:
   - **the chart part**: each series' caches (`c:strCache`, `c:numCache`, their `c:ptCount`) and
     formulas' ranges grown or shrunk to the new rows; a new series a copy of the last one's
     element with a new `c:idx`, `c:order`, its accent and its own formulas (its `c16:uniqueId`
     dropped); a removed series' element dropped; a pie's `c:dPt` past the points dropped; the
     title written as `c:rich` text keeping its look (a `c:tx` inserted in its schema place when
     the title had none, a `c:title` when the chart had none), or removed with
     `c:autoTitleDeleted` on; a pie's new slices drawn by `c:varyColors` (no `c:dPt` added);
     everything else as read.
   - **the workbook**, edited in place: the sheet's cells in the chart's grid written (numbers
     as `<v>`, text as shared strings appended to `sharedStrings.xml`, `count` and `uniqueCount`
     kept true, as Excel writes header cells; each cell keeping its column's style, a date
     category its date style), cells left outside a smaller grid removed, rows' `spans` dropped
     where columns change, `dimension` set to the grid. A table over the grid gets its `ref`,
     `tableColumns` (`count`, a new column a new `id` and no `xr3:uid`, a removed one dropped) and
     an `autoFilter` it has (never one added); its first column, the categories' header (`A1`,
     `" "` or `X-Values`), stays as read. A series name a table column already has, whatever its
     case (the header's), is written as Excel renames one, a number after it (`Series 12`), in
     the header, the column and the cache alike. Every other part, sheet, style, shared string
     and cell as read; the ZIP entries not touched copied as they are.
   - **a copy** (40.4's copied parts) is edited in its own copied parts, never the original's.
4. **Read-only charts say why.** `linked`, `cache`, `ranges`, a missing `data` and `type` `other`
   are not edited: `chartData` gives the reason, the UI shows it in Edit Data's place, the agent's
   `read` and the `object` tool's refusal name it. A `cx:chart` (Word 2016's newer kinds) stays
   opaque (ADR-0022), not a `graphic`.
5. **Untracked.** Word does not record a chart's data or title as a revision, tracking on or
   off. Core makes the change untracked (as `setPageColor`) and does not refuse it while
   tracking; the agent's `object` tool refuses it by default, as ADR-0024's other untracked
   edits, and makes it with `untracked` allowed, listed in its answer.
6. **Schema 18.** `data`, `format`, `categoryValues` and `categoryFormat` need it; a document saying 17 or less holding one is
   refused, and one without them is written as 17. v17 → v18 changes the version only: a chart
   imported before stays read-only until its `.docx` is imported again.

## Options rejected

- **The cache alone**: Word's Edit Data puts the workbook's values back (see Context).
- **A spreadsheet library** (see 3): size, licence of the current SheetJS, and a rewrite that
  drops what it does not model.
- **Recalculating the workbook**: formulas in the cells (`=B2*2`) keep their formula and Excel
  recalculates on opening; Foli writes values and does not evaluate. A cell the grid holds that
  has a formula is written as a value, as Word's Edit Data does when one types over it.
- **Tracking the edit as Foli's own revision**: Word would not read it back.

## Consequences

- Core's `chart` check grows four keys; `schemaVersionOf` says 18 for a document holding them.
- `@folijs/docx` reads the formulas and the workbook's place on import, and edits two parts on
  export: its first export path that changes a part Phase 40 kept byte for byte.
- Charts made by other producers in other layouts (series by rows, several sheets) stay
  read-only until a later phase; Edit Data says so.
