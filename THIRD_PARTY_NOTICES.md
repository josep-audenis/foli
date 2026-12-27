# Third-party notices

Foli's code is its own (see [ADR-0002](docs/decisions/ADR-0002-own-editing-engine.md)). This file
records code that is copied or closely derived from other projects, with provenance and the
original license notice.

## Free fonts shown in place of Word's (the project's site only)

- **Source:** the npm packages `@fontsource/roboto`, `@fontsource/carlito`, `@fontsource/caladea`,
  `@fontsource/arimo`, `@fontsource/cousine`, `@fontsource/gelasio` (6.0.1) and
  `@fontsource/tinos` (5.3.0), root dev dependencies, from the projects they name:
  https://github.com/googlefonts/roboto-classic, https://github.com/googlefonts/carlito,
  https://github.com/huertatipografica/Caladea, https://github.com/googlefonts/arimo,
  https://github.com/googlefonts/cousine, https://github.com/SorkinType/Gelasio,
  https://github.com/googlefonts/tinos.
- **License:** SIL Open Font License 1.1, each (checked in each package's `LICENSE` file on
  2026-12-27, with its copyright line; Carlito's name is reserved).
- **Used in:** `apps/site/src/fonts.ts`: the site's try page serves the files, unmodified, and the
  browser gets one only when a document needs it. No published package holds or loads a font:
  `loadSubstituteFonts` of `@folijs/view` names these files, and an app that calls it serves its
  own copies, under the same license.

## Tinos (test-only font)

- **Source:** the `@fontsource/tinos` npm package (5.3.0, a root dev dependency), from
  https://github.com/googlefonts/tinos.
- **License:** SIL Open Font License 1.1 (the package's `LICENSE` file).
- **Used in:** `apps/playground/e2e/fixtures.ts`, which serves the Latin faces to the
  playground during Playwright runs so page breaks and screenshots are deterministic. Foli
  does not ship or load any font; nothing of it is in a published package.

## Lucide icons

- **Source:** the `lucide-static` npm package (1.81.0), from https://github.com/lucide-icons/lucide.
  Not a dependency: the shapes of 71 icons were copied as data (Phase 29.2).
- **License:** ISC; the icons Lucide derives from Feather also under MIT (Cole Bemis). The full
  text is `packages/react/LICENSE-lucide`, published with `@folijs/react`.
- **Used in:** `packages/react/src/icons.tsx` (`toolbarIcons`), each entry naming its Lucide icon.
