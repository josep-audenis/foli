---
"@folijs/core": patch
---

Fixed, when two people edit together:

- Two pictures pasted at once from other Foli documents, both under the same resource key (`image1`), are both kept. Before, everyone saw one of the two images in both places and the other was lost. In a shared document a pasted picture now always gets a key of its own; the same image already in the document is still used again.
- Two text boxes, or shapes with text, inserted or pasted at once each keep their own text. Before, both showed one text and the other was lost.
