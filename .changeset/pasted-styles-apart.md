---
"@folijs/core": patch
---

Fixed, when two people edit together:

- Two styles pasted at once from other documents, with the same id and different names (Word gives ids such as `a1` in some languages), are both kept. Before, only one stayed and the other person's text took its formatting. In a shared document a pasted style now gets an id made from its name, so the same style pasted by two people at once is still one style, whatever id each document gave it; when their definitions differ, the first one confirmed is kept.
- Undoing a paste no longer takes a style or a list away from someone else's text that uses it, nor the style that one is based on. Redo brings back a style or list that someone else's undo took in the meantime, and uses theirs when they brought another under the same name.
- Undo, paste and changes at the same moment could leave two styles based on each other, and the document did not open again. The style added or changed last is now based on none.
- A list pasted or started after an undo no longer takes the number of the undone one, which could turn someone else's numbered items into the new list's.

A document edited by one person is as before.
