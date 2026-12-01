---
"@folijs/agent": patch
"@folijs/mcp": patch
---

The tools' words cost a model less (43.9): about 24,300 characters with their schemas instead of 27,500, 28,300 instead of 32,600 with `--code`. `format_paragraph`'s `tabs`, `borders` and `lineSpacing` and `edit_table`'s `properties` are described in words and checked by the session (a wrong or missing `properties` is now answered with the properties there are); `object` says how to change an equation's text; a refusal to edit another's comment names `--review`; code mode's `run` lists each tool's methods on one line. `INSTRUCTIONS` now also say how to move a block, replace everywhere, that editing others' comments needs a reviewing session, and what an "Untracked" answer means; the MCP server's say where `document` comes from, what `compare` and `save`'s formats do, and name `--review` and `--untracked`.
