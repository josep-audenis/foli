---
"@folijs/view": patch
"@folijs/react": patch
---

Fixed: when someone else's edit took away the page's place of the open header, footer, note or text box (its section, reference or box deleted), the document took the focus also from a person typing outside the pages, in a comment, the find panel or a dialog, and their next keys went into it. The focus now goes to the document only when nothing outside the pages has it. In a narrow right-to-left window, the toolbar's color menus (Page Color) no longer run past the window's edge.
