---
"@folijs/react": patch
---

Fixed: in a narrow window, the toolbar's list menus (Bullets, Numbering, Multilevel List), Paste Options and Underline Style ran past the window's edge, also right to left. In an open group wider than the toolbar (Paragraph), the last buttons (Borders, Sort) were outside the window too: its rows now wrap.
