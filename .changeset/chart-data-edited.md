---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
"@folijs/agent": minor
"@folijs/mcp": minor
---

A chart's data edited (Phase 45, ADR-0025):

- Core's schema 18 records where a chart's data comes from (`data`: `workbook`, `linked`, `cache` or `ranges`), its number `format`, and a date or numeric axis's `categoryValues` and `categoryFormat`. `chartData(node)` reads a chart's categories, series, title and the reason it is `locked` when it is. `chartDataProblem` says what Word would refuse. `setChartData` and `setChartTitle` change them; each is untracked, as in Word, and one undo step.
- On export a changed chart's caches, formulas and title are written in its part. The embedded workbook's cells, shared strings and table range are written with Foli's own zip and XML code, so Word's Edit Data finds the same values. The workbook's other cells, sheets and styles are kept, and unchanged charts stay byte for byte. Only the title is edited for a chart whose data is in a linked workbook, has no workbook, spans several ranges, or is a kind Foli does not draw.
- The React toolbar gains a contextual Chart Design tab with Edit Data: a grid of categories, series names and values, with rows and series inserted and deleted, tab-separated cells pasted, keyboard navigation and the title. The dialog is translated in the six locales.
- For an agent, `read` lists each chart's data under its handle, after the body. `object`'s `chart` (`{ categories, series, title }`) sets them; this is refused unless the session allows untracked edits (ADR-0024). The MCP server's `object` tool takes the same `chart`.
