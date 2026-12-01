---
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/core": minor
"@folijs/react": patch
---

`move_block` (`session.moveBlock`) moves a block, or a heading with what is under it, before or
after another block as a tracked move (Word's `w:moveFrom`, `w:moveTo`), through core's new
`moveBlocks(from, to, at)`. `replace_text` takes `everywhere` (`replaceText(null, …)`: Word's
Replace All over the body, headers, footers and notes), `matchCase` and `wholeWord`. The MCP
server's `compare` compares two .docx files as Word's Compare, opening the result as a new
document, and `save` takes `format` (`html`, `markdown`, `text`) for a copy beside the original.
Fixes two files Word called damaged: a tracked move of a paragraph holding a footnote's or
endnote's reference (now refused while tracking, the Outline view's Move Up and Down too), and a
comparison whose deleted text referred to a note the revised document also has (it gets a copy). While tracking, a comment in moved text is anchored at both ends, the old end's a copy, as Word writes a move; core's `moveBlocksPlan` says why a move is refused, and the Outline view's Move Up and Down say it for a note.
