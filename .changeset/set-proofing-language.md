---
"@folijs/core": minor
"@folijs/react": minor
---

Set Proofing Language (38.2). Core: `setLanguage(tag | null)` (the tag where Word writes it for
its script, `languageScript(tag)`; none where the styles give it), `languageAt(state)`,
`setNoProof(on)`, `noProofAt(state)`, and `openDialog("language")`. A `DATE` or `TIME` field
now names months and days in its own language when updated (its result's `lang`, unless
`UpdateFieldsOptions.locale` says), and `insertDate(picture, { locale })` marks the field as
in `locale` where its text shows another. React: Word's Language dialog (Review ▸ Language:
the language list, Do not check spelling or grammar; one undo step), the ribbon's Review ▸
Language group (`toolbarItems.language`), and `FoliStatusBar`'s selection language (its
`language` prop; a click asks the toolbar for the dialog). Insert ▸ Date & Time's language
box starts at the selection's language. New messages in `toolbarMessages`: "Set proofing
language", "Mark selected text as:", "Do not check spelling or grammar".
