import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import { createDocument, type FoliDocument, parseDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { insertDate, updateFields } from "./fieldupdate.js";
import { redo, undo } from "./history.js";
import { setDifferentEvenPages } from "./sections.js";
import {
  autoHyphenation,
  languageAt,
  languageScript,
  noProofAt,
  setAutoHyphenation,
  setLanguage,
  setNoProof,
  setSpellingShown,
  spellingShown,
  textScript,
} from "./wordformat.js";

const text = (value: string, marks?: MarkJSON[]): NodeJSON =>
  marks ? { type: "text", text: value, marks } : { type: "text", text: value };
const lang = (attrs: Record<string, string>): MarkJSON => ({ type: "lang", attrs });

function editorOf(content: NodeJSON[]) {
  const document: FoliDocument = {
    schemaVersion: 15,
    section: {},
    defaults: { run: [lang({ value: "ca-ES", eastAsia: "zh-CN", bidi: "ar-SA" })] },
    styles: [
      {
        id: "Normal",
        type: "paragraph",
        name: "Normal",
        isDefault: true,
        run: [lang({ value: "en-GB" })],
      },
      { id: "Code", type: "character", name: "Code", run: [{ type: "noProof" }] },
    ],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content: [{ type: "paragraph", content }] },
  };
  return createEditor({ document });
}
type Editor = ReturnType<typeof editorOf>;
const runs = (editor: Editor) =>
  (editor.getDocument().content.content?.[0]?.content ?? []).map((n) => [n.text, n.marks ?? []]);

describe("Set Proofing Language (38.2)", () => {
  it("writes the language where Word writes its script's, and none the styles give", () => {
    expect(languageScript("fr-FR")).toBe("value");
    expect(languageScript("ja-JP")).toBe("eastAsia");
    expect(languageScript("he-IL")).toBe("bidi");
    expect(languageScript("hi-IN")).toBe("bidi");
    const editor = editorOf([text("hello world")]);
    editor.select(1, 6);
    expect(languageAt(editor.state)).toBe("en-GB");
    expect(editor.run(setLanguage("fr-FR"))).toBe(true);
    expect(runs(editor)).toEqual([
      ["hello", [lang({ value: "fr-FR" })]],
      [" world", []],
    ]);
    expect(languageAt(editor.state)).toBe("fr-FR");
    // Another script's language joins it; the Latin one stays.
    editor.run(setLanguage("ja-JP"));
    expect(runs(editor)[0]).toEqual(["hello", [lang({ value: "fr-FR", eastAsia: "ja-JP" })]]);
    // The styles' language: no direct one for that script.
    editor.run(setLanguage("en-GB"));
    expect(runs(editor)[0]).toEqual(["hello", [lang({ eastAsia: "ja-JP" })]]);
    editor.run(setLanguage("zh-CN"));
    expect(runs(editor)).toEqual([["hello world", []]]);
    // Undone in one step each.
    editor.run(undo);
    expect(runs(editor)[0]).toEqual(["hello", [lang({ eastAsia: "ja-JP" })]]);
    expect(editor.run(setLanguage("not a tag"))).toBe(false);
    expect(editor.run(setLanguage("x-none"))).toBe(false);
  });

  it("differs over mixed text, and sets the text typed next at a caret", () => {
    const editor = editorOf([text("ab", [lang({ value: "es-ES" })]), text("cd")]);
    editor.select(1, 5);
    expect(languageAt(editor.state)).toBeNull();
    editor.select(5);
    editor.run(setLanguage("de-DE"));
    editor.commands.insertText("e");
    expect(runs(editor)).toEqual([
      ["ab", [lang({ value: "es-ES" })]],
      ["cd", []],
      ["e", [lang({ value: "de-DE" })]],
    ]);
  });

  it("reads the language of the script at the caret, as Word's status bar (42.8)", () => {
    // "Hi 日本 مرحبا!": Latin, East Asian, complex script; the defaults give each its own.
    const editor = editorOf([
      text("Hi "),
      text("日本 ", [lang({ eastAsia: "ja-JP" })]),
      text("مرحبا!"),
    ]);
    editor.select(3);
    expect(languageAt(editor.state)).toBe("en-GB");
    editor.select(5);
    expect(languageAt(editor.state)).toBe("ja-JP");
    // After the space: the letter before the caret still names it.
    editor.select(7);
    expect(languageAt(editor.state)).toBe("ja-JP");
    editor.select(13);
    expect(languageAt(editor.state)).toBe("ar-SA");
    // At the start: the letter after it.
    editor.select(1);
    expect(languageAt(editor.state)).toBe("en-GB");
    // A selection: its first letter's script, over all its text.
    editor.select(4, 6);
    expect(languageAt(editor.state)).toBe("ja-JP");
    editor.select(4, 10);
    expect(languageAt(editor.state)).toBeNull();
    editor.select(1, 6);
    expect(languageAt(editor.state)).toBe("en-GB");
    // Picked in the dialog: written for its script, read back there.
    editor.select(4, 6);
    editor.run(setLanguage("zh-TW"));
    expect(languageAt(editor.state)).toBe("zh-TW");
    // A script with no language of its own takes Latin text's.
    const plain = createEditor({ document: createDocument() });
    plain.run(setLanguage("fr-FR"));
    plain.commands.insertText("中文");
    expect(languageAt(plain.state)).toBe("fr-FR");
    // A run's script, for the view's `lang`: one script throughout, else Latin text's.
    expect(textScript("日本語、です。")).toBe("eastAsia");
    expect(textScript("שלום 123")).toBe("bidi");
    expect(textScript("Hi 日本")).toBe("value");
    expect(textScript("日本 مرحبا")).toBe("value");
    expect(textScript(" 12 ")).toBe("value");
    // Word's East Asian ranges: fullwidth forms, Bopomofo, Yi.
    expect(textScript("ＡＢＣ！")).toBe("eastAsia");
    expect(textScript("ㄅㄆㄇ")).toBe("eastAsia");
    expect(textScript("ꀀꀁ")).toBe("eastAsia");
    expect(textScript("￥")).toBe("value"); // no letter
    expect(textScript("Ａ ￥")).toBe("eastAsia");
  });

  it("writes a Latin language picked for East Asian text in w:val, still showing its own (42.8)", () => {
    const editor = editorOf([text("日本", [lang({ eastAsia: "ja-JP" })])]);
    editor.select(1, 3);
    editor.run(setLanguage("fr-FR"));
    expect(runs(editor)).toEqual([["日本", [lang({ eastAsia: "ja-JP", value: "fr-FR" })]]]);
    // As Word: the slot is the tag's script's, the status bar the text's.
    expect(languageAt(editor.state)).toBe("ja-JP");
  });

  it("reads a caret's script near it, not across a long paragraph (42.8)", () => {
    const long = "a".repeat(200_000);
    const editor = editorOf([text(long), text("日本", [lang({ eastAsia: "ja-JP" })])]);
    editor.select(long.length + 3);
    const start = performance.now();
    for (let i = 0; i < 1000; i++) expect(languageAt(editor.state)).toBe("ja-JP");
    // Reading the paragraph each time took ~22 ms a call.
    expect(performance.now() - start).toBeLessThan(2000);
    editor.select(long.length + 1);
    expect(languageAt(editor.state)).toBe("en-GB");
  });

  it("turns Do not check spelling on and off, off over a style that turns it on", () => {
    const code: MarkJSON = { type: "characterStyle", attrs: { id: "Code" } };
    const editor = editorOf([text("npm", [code]), text(" run")]);
    editor.select(1, 4);
    expect(noProofAt(editor.state)).toBe(true);
    editor.run(setNoProof(false));
    expect(runs(editor)[0]).toEqual(["npm", [code, { type: "noProof", attrs: { value: false } }]]);
    expect(noProofAt(editor.state)).toBe(false);
    editor.select(4, 8);
    editor.run(setNoProof(true));
    expect(runs(editor)[1]).toEqual([" run", [{ type: "noProof" }]]);
    editor.run(setNoProof(false));
    expect(runs(editor)[1]).toEqual([" run", []]);
  });
});

describe("dates in their field's language (38.2)", () => {
  const now = new Date(2026, 4, 3);
  const shown = (editor: Editor) =>
    (editor.getDocument().content.content?.[0]?.content ?? [])
      .filter((n) => n.type === "text")
      .map((n) => n.text)
      .join("");

  it("marks a date inserted in another language as in it, so updating keeps naming it so", () => {
    const editor = editorOf([]);
    editor.select(1);
    expect(editor.run(insertDate("d MMMM yyyy", { locale: "es-ES", now }))).toBe(true);
    expect(shown(editor)).toBe("3 mayo 2026");
    const start = editor.getDocument().content.content?.[0]?.content?.[0];
    expect(start?.type).toBe("fieldStart");
    expect(start?.marks).toEqual([lang({ value: "es-ES" })]);
    updateFields(editor, { now: new Date(2026, 0, 9) });
    expect(shown(editor)).toBe("9 enero 2026");
  });

  it("reads an East Asian or complex-script date's language where it was written (review)", () => {
    const editor = editorOf([]);
    editor.select(1);
    editor.run(insertDate("MMMM", { locale: "ja-JP", now }));
    expect(shown(editor)).toBe("5月");
    updateFields(editor, { now: new Date(2026, 0, 9) });
    expect(shown(editor)).toBe("1月");
    // Telugu: a complex script (`w:bidi`).
    const telugu = editorOf([]);
    telugu.select(1);
    telugu.run(insertDate("MMMM", { locale: "te-IN", now }));
    const may = shown(telugu);
    updateFields(telugu, { now });
    expect(shown(telugu)).toBe(may);
    expect(may).not.toBe("May");
    // Georgian is Latin text's slot for Word: not the styles' complex-script language.
    const georgian = editorOf([]);
    georgian.select(1);
    georgian.run(insertDate("MMMM", { locale: "ka-GE", now }));
    const georgianMay = shown(georgian);
    updateFields(georgian, { now });
    expect(shown(georgian)).toBe(georgianMay);
  });

  it("names them in the text's language, the styles' too, and writes no language it has", () => {
    const editor = editorOf([]);
    editor.select(1);
    editor.run(insertDate("MMMM", { locale: "en-GB", now }));
    expect(editor.getDocument().content.content?.[0]?.content?.[0]?.marks).toBeUndefined();
    expect(shown(editor)).toBe("May");
    // The run in Catalan: an update names the month in Catalan, as Word does.
    editor.select(1, editor.state.doc.content.size - 1);
    editor.run(setLanguage("ca-ES"));
    updateFields(editor, { now });
    expect(shown(editor)).toBe("maig");
  });
});

describe("spelling marks for the document (38.3)", () => {
  it("leave other settings' undo as it was (review)", () => {
    const editor = createEditor({ document: createDocument() });
    editor.run(setDifferentEvenPages(true));
    editor.run(setSpellingShown(false));
    expect(editor.run(undo)).toBe(true);
    expect(editor.getDocument().settings).toEqual({ hideSpellingErrors: true });
    editor.run(setSpellingShown(true));
    expect(editor.getDocument().settings).toEqual({ hideSpellingErrors: false });
    // A first setting undone leaves no settings.
    const plain = createEditor({ document: createDocument() });
    plain.run(setDifferentEvenPages(true));
    plain.run(undo);
    expect(plain.getDocument().settings).toBeUndefined();
  });

  it("are hidden and shown again as the document's setting, kept out of undo (schema 15)", () => {
    const editor = editorOf([text("hello")]);
    expect(spellingShown(editor.state)).toBe(true);
    expect(editor.run(setSpellingShown(true))).toBe(false);
    expect(editor.run(setSpellingShown(false))).toBe(true);
    expect(spellingShown(editor.state)).toBe(false);
    expect(editor.getDocument().settings).toEqual({ hideSpellingErrors: true });
    expect(editor.run(undo)).toBe(false);
    editor.run(setSpellingShown(true));
    // Said when shown again: left out, export would keep what the file says.
    expect(editor.getDocument().settings).toEqual({ hideSpellingErrors: false });
    const plain = createEditor({ document: createDocument() });
    plain.run(setSpellingShown(false));
    expect(plain.getDocument().schemaVersion).toBe(15);
    expect(() => parseDocument({ ...plain.getDocument(), schemaVersion: 14 })).toThrow(
      /settings.hideSpellingErrors: is of schema 15/,
    );
  });
});

describe("hyphenation for the document (38.4)", () => {
  it("turns Word's automatic hyphenation on and off, one undo step as in Word (schema 15)", () => {
    const editor = createEditor({ document: createDocument() });
    expect(autoHyphenation(editor.state)).toBe(false);
    expect(editor.run(setAutoHyphenation(false))).toBe(false);
    expect(editor.run(setAutoHyphenation(true))).toBe(true);
    expect(autoHyphenation(editor.state)).toBe(true);
    expect(editor.getDocument().schemaVersion).toBe(15);
    expect(editor.run(undo)).toBe(true);
    expect(autoHyphenation(editor.state)).toBe(false);
    expect(editor.run(redo)).toBe(true);
    expect(autoHyphenation(editor.state)).toBe(true);
    editor.run(setAutoHyphenation(false));
    expect(editor.getDocument().settings).toEqual({ autoHyphenation: false });
    expect(() => parseDocument({ ...editor.getDocument(), schemaVersion: 14 })).toThrow(
      /settings.autoHyphenation: is of schema 15/,
    );
  });
});
