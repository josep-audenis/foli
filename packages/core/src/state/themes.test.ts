import { describe, expect, it } from "vitest";
import {
  applyStyleSet,
  createDocument,
  createEditor,
  DOCUMENT_SPACINGS,
  type DocumentLook,
  documentLook,
  documentSpacingAt,
  documentTheme,
  type Editor,
  type FoliDocument,
  isThemeChange,
  type NodeJSON,
  parseDocument,
  redo,
  STYLE_SETS,
  setDocumentSpacing,
  setTheme,
  styleSetAt,
  THEMES,
  type ThemeJSON,
  undo,
  withDocumentLook,
} from "../index.js";
import { tinted } from "../v3/themecolor.js";
import { wordContext } from "./word.js";

/** The theme, style sets and paragraph spacing changed (55.2, 55.4). */

const text = (value: string, attrs = {}, marks: NodeJSON["marks"] = []): NodeJSON => ({
  type: "paragraph",
  attrs,
  content: [{ type: "text", text: value, marks }],
});
const content = {
  type: "doc",
  content: [
    text("Title", { style: "Heading1" }),
    text("Body"),
    text("Blue", {}, [{ type: "color", attrs: { value: "156082", themeColor: "accent1" } }]),
    text("Red", {}, [{ type: "color", attrs: { value: "FF0000" } }]),
  ],
};
const OFFICE: ThemeJSON = {
  fonts: { major: { latin: "Cambria", eastAsia: "MS Mincho" }, minor: { latin: "Calibri" } },
  colors: { ...THEMES[0]?.colors, accent1: "4472C4" },
};
const open = (change: Partial<FoliDocument> = {}): Editor =>
  createEditor({ document: { ...createDocument(content), ...change } });

const envelope = (editor: Editor) =>
  wordContext(editor.state)?.envelope as NonNullable<ReturnType<typeof wordContext>>["envelope"];
const theme = (i: number) => THEMES[i] as (typeof THEMES)[number];
/** What paragraph `i`'s text shows. */
const shown = (editor: Editor, i: number) => {
  const { resolver } = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
  const node = editor.state.doc.child(i);
  return resolver.run(
    resolver.paragraph(node.attrs).run,
    (node.firstChild?.marks ?? []).map((m) => m.toJSON()),
  );
};

const luminance = (hex: string) => {
  const [r, g, b] = [0, 2, 4].map((i) => {
    const c = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  }) as [number, number, number];
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
const contrast = (a: string, b: string) => {
  const [x, y] = [luminance(a), luminance(b)];
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
};

describe("Foli's themes", () => {
  it("are readable: text and links on both backgrounds, accents on white, headings as sets shade them", () => {
    for (const { name, colors } of THEMES) {
      expect(Object.keys(colors)).toHaveLength(12);
      for (const slot of ["dk1", "dk2", "hlink", "folHlink"] as const)
        for (const back of ["lt1", "lt2"] as const)
          expect(contrast(colors[slot], colors[back]), `${name} ${slot} ${back}`).toBeGreaterThan(
            4.5,
          );
      for (const n of [1, 2, 3, 4, 5, 6] as const)
        expect(contrast(colors[`accent${n}`], colors.lt1), `${name} accent${n}`).toBeGreaterThan(3);
      for (const slot of ["accent1", "accent2"] as const) {
        const dark = tinted(colors[slot], null, "BF");
        expect(contrast(dark, colors.lt1), `${name} ${slot} shaded`).toBeGreaterThan(4.5);
        if (slot === "accent1")
          expect(
            contrast(dark, tinted(colors.accent1, "33")),
            `${name} on its tint`,
          ).toBeGreaterThan(4.5);
      }
    }
    expect(new Set(THEMES.map((t) => t.id)).size).toBe(THEMES.length);
  });
});

describe("setTheme", () => {
  it("changes what has a link and leaves a color of its own, in one undo step", () => {
    const editor = open({ theme: OFFICE });
    const before = editor.getDocument();
    expect(editor.run(setTheme(theme(1)))).toBe(true);
    expect(shown(editor, 2).color).toBe(theme(1).colors.accent1);
    expect(shown(editor, 3).color).toBe("FF0000");
    expect(editor.state.doc.toJSON()).toEqual(before.content);
    // A script the choice says nothing of keeps its font.
    expect(envelope(editor).theme?.fonts.major).toEqual({
      latin: "Cambria",
      eastAsia: "MS Mincho",
    });
    editor.run(undo);
    expect(editor.getDocument()).toEqual(before);
    editor.run(redo);
    expect(documentTheme(editor.state)?.colors).toEqual(theme(1).colors);
    expect(editor.run(undo)).toBe(true);
    expect(editor.run(undo)).toBe(false);
  });

  it("changes colors or fonts alone, and one slot alone", () => {
    const editor = open({ theme: OFFICE });
    editor.run(setTheme({ colors: { accent1: "abcdef" } }));
    expect(envelope(editor).theme).toEqual({
      ...OFFICE,
      colors: { ...OFFICE.colors, accent1: "ABCDEF" },
    });
    editor.run(setTheme({ fonts: { minor: { latin: " Arial " } } }));
    expect(envelope(editor).theme?.fonts.minor).toEqual({ latin: "Arial" });
    expect(envelope(editor).theme?.fonts.major).toEqual(OFFICE.fonts.major);
    editor.run(setTheme({ fonts: { major: { eastAsia: "" } } }));
    expect(envelope(editor).theme?.fonts.major).toEqual({ latin: "Cambria" });
    expect(editor.run(setTheme({ colors: { accent1: "ABCDEF" } }))).toBe(false);
  });

  it("gives a document without a theme one that looks the same, then follows it", () => {
    const editor = open();
    const georgia = shown(editor, 1).font.ascii;
    expect(editor.run(setTheme({ colors: theme(2).colors }))).toBe(true);
    // Colors alone: the fonts are the document's own.
    expect(shown(editor, 1).font.ascii).toBe(georgia);
    expect(shown(editor, 0).font.ascii).toBe(georgia);
    expect(shown(editor, 2).color).toBe(theme(2).colors.accent1);
    editor.run(setTheme({ fonts: theme(4).fonts }));
    expect(shown(editor, 0).font.ascii).toBe("Arial");
    expect(shown(editor, 1).font.ascii).toBe("Cambria");
    editor.run(undo);
    editor.run(undo);
    expect(editor.getDocument()).toEqual(open().getDocument());
  });

  it("refuses what is no color, slot or font", () => {
    const editor = open({ theme: OFFICE });
    for (const change of [
      { colors: { accent1: "red" } },
      { colors: { accent1: "auto" } },
      { colors: { accent1: 123456 } },
      { colors: { accent1: ["1F6E9C"] } },
      { colors: { accent9: "FF0000" } },
      { colors: { __proto__: "FF0000", constructor: "FF0000" } },
      { fonts: { minor: { latin: "" } } },
      { fonts: { minor: { latin: "A\u0000" } } },
      { fonts: { minor: { latin: "x".repeat(101) } } },
      { fonts: { body: { latin: "Arial" } } },
      {},
    ] as never[])
      expect(editor.run(setTheme(change)), JSON.stringify(change)).toBe(false);
    expect(isThemeChange(theme(0))).toBe(true);
  });
});

describe("style sets", () => {
  it("give the text, headings and title a look in the theme's colors, and undo in one step", () => {
    for (const { id } of STYLE_SETS) {
      const editor = open({ theme: OFFICE });
      const before = editor.getDocument();
      expect(styleSetAt(editor.state)).toBe(null);
      expect(editor.run(applyStyleSet(id)), id).toBe(true);
      expect(styleSetAt(editor.state)).toBe(id);
      expect(editor.run(applyStyleSet(id))).toBe(false);
      editor.run(setTheme({ colors: theme(3).colors }));
      expect(styleSetAt(editor.state)).toBe(id);
      expect(editor.state.doc.toJSON()).toEqual(before.content);
      expect(() => createEditor({ document: editor.getDocument() })).not.toThrow();
      editor.run(undo);
      editor.run(undo);
      expect(editor.getDocument()).toEqual(before);
    }
  });

  it("keep a style's list, level, language, name and gallery place, and the document's own styles", () => {
    const { styles } = createDocument();
    const editor = open({
      schemaVersion: 19,
      theme: OFFICE,
      styles: [
        ...styles.map((s) =>
          s.id === "Heading1"
            ? {
                ...s,
                quick: false,
                paragraph: {
                  outlineLevel: 0,
                  numbering: { id: 1 },
                  indent: { left: 432, hanging: 432 },
                  tabs: [{ position: 432, kind: "left" as const }],
                },
                run: [
                  { type: "lang", attrs: { value: "ca-ES" } },
                  { type: "highlight", attrs: { value: "yellow" } },
                ],
              }
            : s,
        ),
        { id: "Mine", type: "paragraph", name: "Mine", run: [{ type: "bold" }] },
      ] as FoliDocument["styles"],
    });
    editor.run(applyStyleSet("banner"));
    const styleOf = (id: string) => envelope(editor).styles.find((s) => s.id === id);
    expect(styleOf("Heading1")).toMatchObject({
      name: "heading 1",
      quick: false,
      next: "Normal",
      paragraph: {
        outlineLevel: 0,
        numbering: { id: 1 },
        indent: { left: 432, hanging: 432 },
        tabs: [{ position: 432, kind: "left" }],
        shading: { themeFill: "accent1" },
      },
    });
    const types = styleOf("Heading1")?.run?.map((m) => m.type);
    expect(types).toContain("lang");
    expect(types).not.toContain("highlight");
    expect(styleOf("Mine")).toEqual({
      id: "Mine",
      type: "paragraph",
      name: "Mine",
      run: [{ type: "bold" }],
    });
    // Those the document lacked.
    expect(
      envelope(editor).styles.filter((s) => /^(title|quote)$/i.test(s.name ?? "")),
    ).toHaveLength(2);
  });
});

describe("paragraph spacing", () => {
  it("changes the text's, over Normal's own, and leaves a style's or a paragraph's own", () => {
    const { styles } = createDocument();
    const editor = open({
      styles: styles.map((s) =>
        s.id === "Normal" ? { ...s, paragraph: { spacing: { after: 60 }, keepNext: true } } : s,
      ),
    });
    for (const spacing of DOCUMENT_SPACINGS) {
      expect(editor.run(setDocumentSpacing(spacing)), spacing.id).toBe(true);
      const { before, after, lines } = spacing;
      expect(documentSpacingAt(editor.state)).toEqual({ before, after, lines });
      expect(editor.run(setDocumentSpacing(spacing))).toBe(false);
    }
    const normal = envelope(editor).styles.find((s) => s.id === "Normal");
    expect(normal?.paragraph).toEqual({ keepNext: true });
    const { resolver } = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    expect(resolver.paragraph({ style: "Heading1" }).paragraph.spacing.before).toBe(240);
    expect(editor.run(setDocumentSpacing({ before: 0, after: -1, lines: 1 }))).toBe(false);
    expect(editor.run(setDocumentSpacing({ before: 0, after: 0, lines: Number.NaN }))).toBe(false);
  });
});

describe("a look kept for new documents", () => {
  it("goes through JSON to a new document, without the first one's text, lists or own styles", () => {
    const editor = open();
    editor.run(setTheme(theme(5)));
    editor.run(applyStyleSet("report"));
    const look = JSON.parse(JSON.stringify(documentLook(editor.state)));
    const made = withDocumentLook(createDocument(content), look);
    const second = createEditor({ document: made });
    expect(documentTheme(second.state)).toEqual(documentTheme(editor.state));
    expect(styleSetAt(second.state)).toBe("report");
    expect(shown(second, 0)).toEqual(shown(editor, 0));
    expect(made.content).toEqual(createDocument(content).content);
    expect(made.numbering).toEqual(createDocument(content).numbering);
  });

  it("leaves the new document its language, when it says none", () => {
    const editor = open();
    editor.run(applyStyleSet("tidy"));
    const look = documentLook(editor.state) as DocumentLook;
    const spanish = { type: "lang", attrs: { value: "es-ES" } };
    const blank = createDocument(content);
    const run = [...(blank.defaults.run ?? []).filter((m) => m.type !== "lang"), spanish];
    const languages = (given: DocumentLook) =>
      parseDocument(withDocumentLook({ ...blank, defaults: { run } }, given)).defaults.run?.filter(
        (m) => m.type === "lang",
      );
    const without = look.defaults.run?.filter((m) => m.type !== "lang") ?? [];
    expect(languages({ ...look, defaults: { ...look.defaults, run: without } })).toEqual([spanish]);
    const french = { type: "lang", attrs: { value: "fr-FR" } };
    expect(languages({ ...look, defaults: { run: [...without, french] } })).toEqual([french]);
  });
});
