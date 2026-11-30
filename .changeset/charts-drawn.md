---
"@folijs/view": minor
"@folijs/pdf": minor
---

Charts are drawn (40.2, ADR-0022): a chart's cached values as SVG in its box, on the editing
pages, `renderDocument`'s pages, print and `exportPdf`, laid out as Word's default chart style
lays it out (title, legend, plot area, Excel's automatic axis scale, gridlines, labels in the
chart's number format): column and bar charts (clustered, stacked, 100% stacked), line charts
with their markers, area charts, pies and doughnuts with data labels, scatter charts. Radar,
bubble, stock, surface, 3-D and combination charts stay a placeholder with their title. A chart is
named for screen readers by its alt text, else its title. In the corpus's Word-made charts, each
drawing agrees with Word's PDF by ink at 0.9 or more (0.8 asked). A file's axis bounds and unit
are taken only when they make an axis, and marks beyond them are clipped.
