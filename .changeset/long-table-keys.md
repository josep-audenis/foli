---
"@folijs/view": patch
---

Typing in a long table is fast. A key drew every row of the table again; now it draws and measures only the row it is in (and those merged with it), and the others are kept, or moved to the next page. In a table of 500 rows a key takes a fifteenth of the time it did. An autofit table with a word wider than its column is still drawn whole. Also fixed: a vertical merge going on to the next page made its table be drawn twice, and a row cut across two pages could be cut at the wrong line after a paragraph was inserted above its table.
