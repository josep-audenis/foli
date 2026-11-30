---
"@folijs/react": minor
---

Foli's components in Spanish, Catalan, French, German, Italian and Portuguese (39.1):
`@folijs/react/locales/<lang>` (es, ca, fr, de, it, pt), each a `FoliLocale` (`{ lang, messages }`)
in its own entry point, in Word's words for that language. `FoliEditor`'s new `locale` prop, or
`FoliLocaleProvider` around components an app composes, gives one to every component at once;
a component's own `messages` win over it. `lang` names languages (Set Proofing Language, the
status bar) and formats dates and numbers (File tab, Word Count) in that language. KeyTips of a
translated tab or item come from its translation. Each component's root has the locale's
`lang` attribute (screen readers); without a locale, numbers and dates follow the browser as before. `foliMessages` lists every message,
`CompleteLocale` types a locale that has them all.

`FoliComments`, `FoliNavigation` and `FoliCanvas`'s label are translatable now: `messages` props
with `commentsMessages` and `navigationMessages` (and `canvasMessages`). New toolbar messages:
Word's built-in paragraph style names (shown translated in the Styles gallery and box), the
table style gallery's names and "{style} - Accent {accent}", the shapes gallery's names, and
"Mini toolbar" (the mini toolbar's accessible name, English before).
Reworded: the find panel's status and reports are whole sentences per place ("{position} of
{count}, in a header"), so each language can word them.
