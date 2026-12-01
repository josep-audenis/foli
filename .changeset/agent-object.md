---
"@folijs/agent": minor
"@folijs/mcp": minor
---

`read` names each picture, text box, shape, chart, SmartArt graphic and equation of the body
with a handle (`[picture o1: Logo]`, `[text box o2]`), and reads a text box's or shape's text
after the body (its blocks `t1`…, edited by the text tools, tracked). The new `object` tool
(`session.object`, code mode's `doc.object`) says what an object is, deletes it or changes a
picture as tracked changes, and, only with `untracked` (`--untracked`), sets what Word cannot
track: alt text, size, crop, rotation, wrapping, position, moving with text, distance from text,
order, alignment, a shape's or text box's fill and outline, a shape's gradient, shadow, adjust
values and new text. Several tools' descriptions are shorter.
