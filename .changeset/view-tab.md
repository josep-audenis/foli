---
"@folijs/core": minor
"@folijs/react": minor
---

Word's View tab: Views (Read Mode, Print Layout, Web Layout, Outline, Focus, Full Screen) and
Zoom (100%, One Page, Multiple Pages, Page Width) in `wordRibbonTabs`. Core: `focusModeOn` and
`setFocusMode`, `pagesSideBySide` and `setPagesSideBySide`, the editor's settings as its layout
is. React: `FoliToolbarProps.zoom` (the pages' zoom for the Zoom group; `FoliEditor` gives its
own); `FoliEditor` in Focus shows the document alone (Leave Focus, Escape); `FoliCanvas` draws
the pages side by side for Multiple Pages. New messages for the tab's items and "Leave Focus".
New style token: `--foli-file-background` (the File button and backstage).
