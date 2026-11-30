---
"@folijs/mcp": minor
---

`--untracked` (`FoliServerOptions.untracked`, ADR-0024): the tools may make what Word cannot track (the page color, the watermark, the document's properties and settings), each listed as untracked in the answer; off by default, such a change is refused. The new `page_setup` tool sets a section's page as a tracked change. `run` lists a script's untracked changes, and a change beside the body (a setting, the last section's setup) now marks the document unsaved.
