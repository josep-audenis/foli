---
"@folijs/core": patch
---

Fixed, when two people edit together: two styles pasted at once from other documents, with the same id and different names (Word gives ids such as `a1` in some languages), are both kept. Before, only one stayed and the other person's text took its formatting. In a shared document a pasted style now gets an id made from its name, so the same style pasted by two people at once is still one style, whatever id each document gave it; when their definitions differ, the first one confirmed is kept. A document edited by one person is as before.
