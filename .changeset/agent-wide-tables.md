---
"@folijs/agent": patch
"@folijs/mcp": patch
---

An agent is told when a table is wider than its page (#447): `read` and the answers of `edit_table` say "wider than the page by 2.1 in" (or "than the column") on the table's line, and "its columns narrowed to fit" where it is drawn squeezed into the text. `Block.wider` has the same as data. `page_setup` names the tables its change made too wide. The instructions say how to fit one: `edit_table` with AutoFit Window, or as a tracked change, a width of 100 %.
