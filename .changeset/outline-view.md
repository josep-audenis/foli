---
"@folijs/core": minor
"@folijs/view": patch
"@folijs/react": minor
---

Word's Outline view. Core: `outlineItems`, `outlineLevelAt`, and the commands
`changeOutlineLevel` (Promote, Demote: Heading 1 to 9 or the outline level), `demoteToBodyText`
and `moveOutlineItem` (a heading with what it holds), one undo step each; `"outline"` is one of
`viewLayout`'s values (a view asked for it draws the pages). React: `FoliOutline`, the body as a
tree with collapse, expand, Show Level, Promote, Demote, Move Up and Down and Word's Alt+Shift
keys; `FoliEditor` shows it in place of the pages in the outline layout. New messages:
`outlineMessages`. Read Mode no longer turns back to the caret after a change or Select All.
