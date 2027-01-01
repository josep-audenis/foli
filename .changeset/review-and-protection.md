---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
"@folijs/pdf": minor
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/collab": minor
---

Review and protection (Phase 56, ADR-0032): a document protected in Word is edited in Foli only as its protection says, and Foli can protect one; changes filtered, in balloons and in one list; Compare with Word's options, Combine; Check Accessibility.

**Changed: protected documents are followed.** A `.docx` with Word's Restrict Editing on was edited freely before. Now it takes no edits, comments only, tracked changes only, or input in its form's fields only, in the editor and through `editor.run` and the commands, which return `false` for what was refused. An app that fills or rewrites such documents passes `protection: "ignore"` to `createEditor` (`protection="ignore"` to `FoliEditor`), or listens with `onRefusedEdit`. The right-click menu leaves an app's own entries out in such a document, as it does in a read-only editor (not where only tracked changes are allowed). It is a guard against slips, not security: the document is not encrypted.

**In the editor.** The Review tab has Check Accessibility, Show Markup, Reviewing Pane, Combine and Restrict Editing, and Accept and Reject have "all changes shown". In a protected form Tab and Shift+Tab go from field to field. Compare's dialog has Word's options. In the six locales.

**In a shared session** nobody is disconnected: the schema stays 20. A client of an earlier release keeps the protection and does not follow it, and a `.docx` that it exports has none.

**Core.** `documentProtection`, `protectionOf`, `protectDocument`, `unprotectDocument`, `protectionAllowsInput`, `onRefusedEdit`, `nextFormField`, `previousFormField`; `setShownMarkup`, `acceptShownChanges`, `rejectShownChanges`; `reviewList`, `acceptEntries`, `rejectEntries`, `entryText`, `changedProperties`; `compareDocuments` takes `settings` and `level` and compares headers, footers, notes, text boxes and comments too; `compareDocumentsAsync`, `combineDocuments`, `combineDocumentsAsync`; `checkAccessibility`, `fixAccessibility`, `contrastRatio`.

**React.** `FoliRestrictEditing`, `FoliReviewingPane` and `FoliAccessibility`, which `FoliEditor` includes; the toolbar items `restrictEditing`, `reviewingPane`, `showMarkup`, `accessibility` and `combine`; `ToolbarCompare` has `replaces`, and its `show` gets a third argument (its `replace` is `false` when the open document changed meanwhile); `readOnly` on `FoliStatusBar`.

**View and PDF.** `balloonText` on `EditorView`; `markup` on `renderDocument` and `exportPdf`.

**Docx.** `w:documentProtection` is read and written, its password hashed as Word does; Foli keeps the hash, never the password.

**Agent and MCP.** `Session.protection` and `PROTECTED`; what a document's protection does not allow is refused, all or nothing, and `open` says so.
