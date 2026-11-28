---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/react": minor
---

Word's File tab. Core: the document's properties (schema 14, `properties`: title, subject,
creator, keywords, description, category, lastModifiedBy, created, modified) with
`documentProperties` and `setDocumentProperties` (one undo step, never tracked); a document
that says schema 13 or less holding them is refused. `@folijs/docx` reads `docProps/core.xml`
into them and writes back the elements that changed (the rest of the part as it was), or adds
the part; Word's files now import as schema 14. React: `FoliBackstage` (Back, New, Open, Info
with the properties and statistics, Save, Save As with what each format leaves out, Print,
Close; Foli's hooks call the app's) and `FoliToolbar`'s `backstage` prop, which draws Word's
File button before the ribbon's tabs (KeyTip F). A ribbon menu entry that opens a dialog now
leaves the focus in the dialog, not on the tab. New messages: `backstageMessages`, and "File"
in `toolbarMessages`.
