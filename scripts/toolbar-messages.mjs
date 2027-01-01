// Collects every string of the toolbar (packages/react/src/FoliToolbar.tsx, its Word dialogs and
// galleries) into `toolbarMessages` (packages/react/src/messages.ts): the `t("…")` and `tr("…")`
// calls, the built-in items', menus', palettes', tabs' and dialogs' labels, and the names Word
// shows in its own language (39.1): the built-in paragraph styles, the table style gallery's
// styles (@folijs/core's TABLE_GALLERY) and the shapes gallery's (@folijs/view's SHAPE_GALLERY).
// With `--check` (in `pnpm check`) it fails when the list is not up to date; without it, it
// writes the list.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";

const sources = [
  "packages/react/src/FoliToolbar.tsx",
  "packages/react/src/WordDialogs.tsx",
  "packages/react/src/DesignDialogs.tsx",
  "packages/react/src/InsertDialogs.tsx",
  "packages/react/src/TableDialogs.tsx",
  "packages/react/src/TableBorders.tsx",
  "packages/react/src/TableLayoutDialogs.tsx",
  "packages/react/src/ReviewDialogs.tsx",
  "packages/react/src/ChartDialog.tsx",
  "packages/react/src/ViewTab.tsx",
  "packages/react/src/StyleGallery.tsx",
  "packages/react/src/StyleDialog.tsx",
  "packages/react/src/ListMenu.tsx",
  "packages/react/src/ListDialogs.tsx",
  "packages/react/src/FoliStyles.tsx",
  "packages/react/src/FoliRestrictEditing.tsx",
  "packages/react/src/protection.ts",
  "packages/react/src/FoliReviewingPane.tsx",
  "packages/react/src/review-text.ts",
  "packages/react/src/FoliAccessibility.tsx",
  "packages/react/src/TableStyleGallery.tsx",
  "packages/react/src/ShapeGallery.tsx",
  "packages/react/src/Themes.tsx",
  "packages/react/src/FoliMiniToolbar.tsx",
  "packages/react/src/FoliTitleBar.tsx",
  "packages/react/src/FoliLayoutOptions.tsx",
  "packages/react/src/ShortcutsDialog.tsx",
  "packages/react/src/PasteDialog.tsx",
  "packages/react/src/FoliChangeOptions.tsx",
  "packages/react/src/FoliCommandSearch.tsx",
];
const source = sources.join(" and ");
const target = "packages/react/src/messages.ts";
const code = sources
  .map((file) => readFileSync(file, "utf8"))
  .join("\n")
  .split("\n")
  // Comments are not shown.
  .filter((line) => !/^\s*(\*|\/\/|\/\*)/.test(line))
  .join("\n");

/** A double-quoted string literal (its text in group 1). */
const string = '"((?:[^"\\\\]|\\\\.)*)"';
const patterns = [
  // t("…") and tr("…"), alone or with values
  new RegExp(`\\btr?\\(\\s*${string}`, "g"),
  // labels, visible texts, color names and menu headings of the built-ins
  new RegExp(`\\b(?:label|text|name|heading):\\s*${string}`, "g"),
  // the navigation menu's entries: item("key", "Label")
  new RegExp(`\\bitem\\(\\s*"[^"]*",\\s*${string}`, "g"),
  // mark("bold", "Bold", "B") and align("start", "Align left", …)
  new RegExp(`\\b(?:mark|align)\\(\\s*"[^"]*",\\s*${string}`, "g"),
  new RegExp(`\\bmark\\(\\s*"[^"]*",\\s*"[^"]*",\\s*${string}`, "g"),
  // a label given to a built-in component: <FoliToolbar label="Mini toolbar" />
  new RegExp(`\\blabel=${string}`, "g"),
  // the ribbon's group captions: group("Font", …)
  new RegExp(`\\bgroup\\(\\s*${string}`, "g"),
  // a letter for an icon (A for text color); symbols (•, №) are not words
  /\bicon:\s*"([A-Z])"/g,
  // [value, label] pairs (section starts, note formats)
  new RegExp(`\\[\\s*"[^"]*",\\s*${string},?\\s*\\]`, "g"),
];
const found = new Set();
for (const pattern of patterns)
  for (const match of code.matchAll(pattern)) found.add(JSON.parse(`"${match[1]}"`));
// The page setup fields' labels (`width: "Page width (cm)",` in SETUP_LABELS).
// So are the ways to paste and what AutoFormat stops doing.
for (const name of [
  "SETUP_LABELS",
  "PASTE_LABELS",
  "STOP_LABELS",
  "PROTECTED",
  "ALLOWS",
  "ENTRY_LABELS",
  "PROPERTY_LABELS",
  "PART_LABELS",
  "KIND_LABELS",
  "SEVERITY_LABELS",
  "ISSUE_LABELS",
  "WHY_LABELS",
  "OBJECT_LABELS",
  "FIX_LABELS",
]) {
  const from = code.indexOf(`const ${name}`);
  for (const match of code.slice(from, code.indexOf("};", from)).matchAll(new RegExp(string, "g")))
    found.add(JSON.parse(`"${match[1]}"`));
}
// Word's built-in paragraph styles' names (`BUILT_IN_STYLES` in StyleGallery.tsx).
const styles = code.indexOf("const BUILT_IN_STYLES");
for (const match of code
  .slice(styles, code.indexOf("]);", styles))
  .matchAll(new RegExp(string, "g")))
  found.add(JSON.parse(`"${match[1]}"`));
// The table style gallery's names, without their accent (" - Accent 1" is a message of its own).
const tables = readFileSync("packages/core/src/state/tablegallery.ts", "utf8");
for (const match of tables.matchAll(/\["([^"]+)","[^"]+",\d+,\d+\]/g))
  found.add(match[1].replace(/ Accent \d$/, ""));
// The names of Foli's themes (`theme("Harbor", …)`), style sets and paragraph spacings.
for (const file of ["themes", "stylesets"])
  for (const match of readFileSync(`packages/core/src/state/${file}.ts`, "utf8").matchAll(
    /(?:\btheme\(\s*|\{ id: "[a-z]+", name: )"([A-Z]\w*)"/g,
  ))
    found.add(match[1]);
// The shapes gallery's groups and shapes.
const shapes = readFileSync("packages/view/src/word/shapes.ts", "utf8");
const gallery = shapes.slice(shapes.indexOf("export const SHAPE_GALLERY"));
for (const match of gallery
  .slice(0, gallery.indexOf("\n];"))
  .matchAll(new RegExp(`\\bname:\\s*${string}`, "g")))
  found.add(JSON.parse(`"${match[1]}"`));

// The names of undo steps (Phase 52): the ones React gives (`named("…", …)`, in any of its files),
// and those core (`history.ts`, `changeName`) and the view (`run(…, "…")`) give.
for (const file of readdirSync("packages/react/src").filter((name) => /^[A-Z]\w+\.tsx$/.test(name)))
  for (const match of readFileSync(`packages/react/src/${file}`, "utf8").matchAll(
    new RegExp(`\\bnamed\\(\\s*${string}`, "g"),
  ))
    found.add(match[1]);
const CHANGES = [
  ..."Typing,Delete,Formatting,Change,Bold,Italic,Underline,Strikethrough,Font,Font size".split(
    ",",
  ),
  ..."Font color,Highlight,Link,Style,AutoFormat,Undo AutoFormat,Replace".split(","),
  ..."Update fields,Cut,Paste,Drag and drop,Column width,Row height,Table size,Crop".split(","),
  ..."Size,Move,Rotate,Shape,Shapes,Insert image,Format painter,Borders,Header,Footer".split(","),
  ..."Insert footnote,Insert endnote,Content control,Indent,Paragraph spacing".split(","),
];
for (const text of CHANGES) found.add(text);

// Captions of groups the ribbon had before Phase 49: apps may still use and translate them.
for (const text of ["Changes", "Picture"]) found.add(text);

// Shown text starts with a capital, a digit, a symbol (`1, 2, 3`, `*, †, ‡`), a parenthesis
// (`(normal text)`) or a value filled in (`{columns}x{rows} Table`), or is a list of
// letters (`a, b, c`); keys and values (`"nextPage"`, `"#c00000"`) are not.
// Word's Change Case entries show their own case.
const CASES = new Set(["lowercase", "tOGGLE cASE"]);
const shown = (text) => /^[A-Z0-9*…({]/.test(text) || /^[a-z], [a-z]/.test(text) || CASES.has(text);
// By code point: the same order on every machine.
const list = [...found].filter(shown).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));

// Text the toolbar would show without `t(…)`: a literal in JSX or in an attribute people read.
const raw = [
  ...code.matchAll(/\b(?:aria-label|title|alt|placeholder)="([A-Za-z][^"]*)"/g),
  // an element's text before its closing tag: `<p>Text</p>`
  ...code.matchAll(/>[ \t]*([A-Za-z][^<>{}\n]*?)[ \t]*<\//g),
  // a line of JSX text on its own, between tags
  ...code.matchAll(/^[ \t]+([A-Z][A-Za-z ,.…'’()-]*[a-z.…)])[ \t]*$/gm),
].map((match) => match[1]);
if (raw.length) {
  console.error(
    `${source}: text shown without t(…): ${raw.map((text) => JSON.stringify(text)).join(", ")}`,
  );
  process.exit(1);
}

const body = list.map((text) => `  ${JSON.stringify(text)},`).join("\n");
const now = readFileSync(target, "utf8");
const next = now.replace(
  /(export const toolbarMessages = \[\n)[\s\S]*?(\] as const;)/,
  `$1  // @generated by scripts/toolbar-messages.mjs from FoliToolbar.tsx: run it after a change there.\n${body}\n$2`,
);
if (!/export const toolbarMessages = \[\n[\s\S]*?\] as const;/.test(now)) {
  console.error(`${target}: no \`export const toolbarMessages = [ … ] as const;\` to fill in.`);
  process.exit(1);
}
if (process.argv.includes("--check")) {
  if (next !== now) {
    console.error(
      `${target}: toolbarMessages is not up to date with ${source}: run \`node scripts/toolbar-messages.mjs\`.`,
    );
    process.exit(1);
  }
  console.log(`toolbarMessages: ${list.length} strings, up to date`);
} else {
  writeFileSync(target, next);
  console.log(`toolbarMessages: ${list.length} strings written`);
}
