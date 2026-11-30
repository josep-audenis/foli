/**
 * Word's table style gallery (36.2, ADR-0019) against Word 16's own definitions
 * (`corpus/reference/word/table-styles/`, written by `scripts/corpus/table-styles-word.ps1`):
 * each of core's 105 styles, made for the file's theme, is the style Word wrote; added by
 * `setTableStyle` and exported, it reads back as itself (conditional formats and theme tints
 * included), and the document says schema 13.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  createDocument,
  createEditor,
  type FoliDocument,
  insertTable,
  parseDocument,
  type StyleJSON,
  setCellBorders,
  setTableProperties,
  setTableStyle,
  setTextDirection,
  tableStyleGallery,
} from "@folijs/core";
import { galleryStyle, tinted } from "@folijs/core/internal";
import { beforeAll, describe, expect, it } from "vitest";
import { exportDocx, importDocx } from "./index.js";

const DIR = join(import.meta.dirname, "..", "..", "..", "corpus", "reference", "word");
let word: FoliDocument;
beforeAll(async () => {
  word = (
    await importDocx(new Uint8Array(readFileSync(join(DIR, "table-styles", "table-styles.docx"))))
  ).document;
});

/** A style as compared: its verbatim XML and `basedOn` (the document's Normal Table) aside. */
function plain(style: StyleJSON | undefined | null): unknown {
  if (!style) return style;
  const { ext: _ext, basedOn: _based, ...rest } = style;
  return {
    ...rest,
    ...(rest.conditions ? { conditions: rest.conditions.map(({ ext: _e, ...c }) => c) } : {}),
  };
}

/**
 * `mine` with each computed color that is within one level per channel of `word`'s taken as
 * Word's: its tints round otherwise than HSL's (ADR-0019), never by more than that.
 */
function near(mine: unknown, word: unknown): unknown {
  if (Array.isArray(mine) && Array.isArray(word)) return mine.map((m, i) => near(m, word[i]));
  if (!mine || !word || typeof mine !== "object" || typeof word !== "object") {
    const hex = /^[0-9A-F]{6}$/;
    if (typeof mine === "string" && typeof word === "string" && hex.test(mine) && hex.test(word)) {
      const off = [0, 2, 4].map((i) =>
        Math.abs(
          Number.parseInt(mine.slice(i, i + 2), 16) - Number.parseInt(word.slice(i, i + 2), 16),
        ),
      );
      return Math.max(...off) <= 1 ? word : mine;
    }
    return mine;
  }
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(mine))
    out[key] = near(value, (word as Record<string, unknown>)[key]);
  return out;
}

describe("Word's table style gallery (36.2)", () => {
  it("has Word's 105 styles in its order", () => {
    const gallery = tableStyleGallery();
    expect(gallery).toHaveLength(105);
    expect(gallery.slice(0, 8).map((s) => s.name)).toEqual([
      "Table Grid",
      "Grid Table Light",
      "Plain Table 1",
      "Plain Table 2",
      "Plain Table 3",
      "Plain Table 4",
      "Plain Table 5",
      "Grid Table 1 Light",
    ]);
    expect(gallery[8]).toEqual({
      name: "Grid Table 1 Light Accent 1",
      family: "Grid Table 1 Light",
      accent: 1,
    });
    expect(gallery.at(-1)?.name).toBe("List Table 7 Colorful Accent 6");
  });

  it("makes each style as Word 16 wrote it for the file's theme", () => {
    const theme = word.theme?.colors;
    for (const { name } of tableStyleGallery()) {
      const wrote = word.styles.find((s) => s.type === "table" && s.name === name);
      expect([name, near(plain(galleryStyle(name, theme)), plain(wrote))]).toEqual([
        name,
        plain(wrote),
      ]);
    }
  });

  it("computes Word's tints and shades of a theme color (HSL, Word's within one level)", () => {
    expect(near(tinted("156082", "99"), "45B0E1")).toBe("45B0E1");
    expect(near(tinted("156082", null, "BF"), "0F4761")).toBe("0F4761");
    expect(tinted("000000", "99")).toBe("666666");
    expect(tinted("e97132")).toBe("E97132");
  });

  it("a table inserted in a new document sits on Word's Normal Table, written and read back (42.17)", async () => {
    const editor = createEditor({ document: createDocument() });
    editor.select(1);
    expect(editor.run(insertTable(2, 2))).toBe(true);
    const saved = editor.getDocument();
    const back = (await importDocx(await exportDocx(saved))).document;
    const normal = back.styles.find((s) => s.name === "Normal Table");
    // As Word's own (the reference file's): default, no indent, 108 twips left and right.
    expect(plain(normal)).toEqual(plain(word.styles.find((s) => s.name === "Normal Table")));
    expect(back.styles.find((s) => s.name === "Table Grid")?.basedOn).toBe(normal?.id);
  });

  it("writes an added style with its conditional formats and tints, read back as itself", async () => {
    const editor = createEditor({ document: createDocument() });
    editor.select(1);
    expect(editor.run(insertTable(3, 3))).toBe(true);
    for (const name of ["Grid Table 4 Accent 1", "List Table 6 Colorful Accent 2", "Plain Table 3"])
      expect(editor.run(setTableStyle(name))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(13);
    expect(parseDocument(structuredClone(saved))).toEqual(saved);
    const back = (await importDocx(await exportDocx(saved))).document;
    for (const name of [
      "Grid Table 4 Accent 1",
      "List Table 6 Colorful Accent 2",
      "Plain Table 3",
    ]) {
      const mine = saved.styles.find((s) => s.name === name);
      const read = back.styles.find((s) => s.name === name);
      expect([name, plain(read)]).toEqual([name, plain(mine)]);
    }
    const table = (back.content.content ?? []).find((b) => b.type === "table");
    expect(table?.attrs?.look).toEqual({
      firstRow: true,
      lastRow: false,
      firstColumn: true,
      lastColumn: false,
      noHBand: false,
      noVBand: true,
    });
  });

  it("refuses a theme tint in a document saying schema 12", () => {
    const doc = createDocument();
    const tinted12 = {
      ...doc,
      schemaVersion: 12,
      styles: [
        ...doc.styles,
        {
          id: "T",
          type: "table",
          name: "T",
          table: { borders: { top: { style: "single", themeColor: "accent1", themeTint: "99" } } },
        },
      ],
    };
    expect(() => parseDocument(tinted12)).toThrow(/schema 13/);
  });
});

describe("tints a document saved before schema 13 kept in its elements (36.2 review)", () => {
  /** `json` as an earlier release saved it: no tint in its model, only in its `ext`. */
  const untinted = (json: unknown): unknown => {
    if (Array.isArray(json)) return json.map(untinted);
    if (!json || typeof json !== "object") return json;
    const out: Record<string, unknown> = {};
    for (const [key, value] of Object.entries(json)) {
      if (key === "themeFillTint" || key === "themeFillShade") continue;
      if ((key === "themeTint" || key === "themeShade") && "style" in json) continue;
      out[key] = untinted(value);
    }
    return out;
  };
  const FORMATS = join(import.meta.dirname, "..", "..", "core", "fixtures", "formats");
  const part = async (bytes: Uint8Array, name: string) => {
    const { readPackage } = await import("./package.js");
    return (await readPackage(bytes)).text(name);
  };

  it("writes a v12 document's table styles and borders as they were read", async () => {
    const json = JSON.parse(readFileSync(join(FORMATS, "v13-06-price-schedule.json"), "utf8"));
    const original = await importDocx(
      new Uint8Array(readFileSync(join(DIR, "..", "..", "word", "06-price-schedule.docx"))),
    );
    const old = parseDocument({ ...(untinted(json) as object), schemaVersion: 12 });
    const out = await exportDocx(old, original.package);
    const now = await exportDocx(parseDocument(json), original.package);
    expect(await part(out, "/word/styles.xml")).toBe(await part(now, "/word/styles.xml"));
    expect(await part(out, "/word/document.xml")).toBe(await part(now, "/word/document.xml"));
  });

  it("keeps a v12 paragraph style's border shade (Intense Quote)", async () => {
    const json = JSON.parse(readFileSync(join(FORMATS, "v12-13-equations.json"), "utf8"));
    const out = await exportDocx(parseDocument(json));
    const styles = await part(out, "/word/styles.xml");
    const quote = /<w:style [^>]*w:styleId="IntenseQuote"[\s\S]*?<\/w:style>/.exec(styles)?.[0];
    expect(quote).toContain('w:themeShade="BF"');
  });
});

describe("Table Properties through .docx (36.3)", () => {
  it("writes what the dialog sets as Word's elements and reads it back", async () => {
    const editor = createEditor({ document: createDocument() });
    editor.select(1);
    editor.run(insertTable(2, 2));
    expect(
      editor.run(
        setTableProperties({
          width: { value: 4000, type: "pct" },
          justification: "center",
          rowHeight: { value: 720, rule: "exact" },
          allowBreak: false,
          header: true,
          columnWidth: 3000,
          cellWidth: { value: 3000, type: "dxa" },
          verticalAlign: "center",
          cellMargins: { top: 72, bottom: 72, left: 144, right: 144 },
          wrapText: false,
        }),
      ),
    ).toBe(true);
    const saved = editor.getDocument();
    const out = await exportDocx(saved);
    const { readPackage } = await import("./package.js");
    const xml = (await readPackage(out)).text("/word/document.xml");
    for (const element of [
      '<w:tblW w:w="4000" w:type="pct"/>',
      '<w:jc w:val="center"/>',
      '<w:trHeight w:val="720" w:hRule="exact"/>',
      "<w:cantSplit/>",
      "<w:tblHeader/>",
      '<w:vAlign w:val="center"/>',
      "<w:noWrap/>",
    ])
      expect(xml).toContain(element);
    const back = (await importDocx(out)).document;
    const table = (doc: FoliDocument) =>
      (doc.content.content ?? []).find((b) => b.type === "table");
    expect(table(back)?.attrs).toMatchObject({
      width: { value: 4000, type: "pct" },
      justification: "center",
    });
    expect(table(back)?.content?.[0]?.attrs).toMatchObject(
      table(saved)?.content?.[0]?.attrs as object,
    );
    expect(table(back)?.content?.[0]?.content?.[0]?.attrs).toMatchObject({
      verticalAlign: "center",
      noWrap: true,
      margins: { left: { value: 144, type: "dxa" } },
    });
  });
});

describe("cell borders, text direction and Table Options through .docx (36.5)", () => {
  it("writes Word's elements and reads them back", async () => {
    const editor = createEditor({ document: createDocument() });
    editor.select(1);
    editor.run(insertTable(2, 2));
    const pen = { style: "double", size: 6, space: 0, color: "FF0000" };
    expect(editor.run(setCellBorders("all", pen))).toBe(true);
    expect(editor.run(setCellBorders("diagonalUp", pen))).toBe(true);
    expect(editor.run(setTextDirection("btLr"))).toBe(true);
    expect(
      editor.run(
        setTableProperties({
          tableMargins: { top: 0, left: 144, bottom: 0, right: 144 },
          cellSpacing: 20,
        }),
      ),
    ).toBe(true);
    const saved = editor.getDocument();
    const out = await exportDocx(saved);
    const { readPackage } = await import("./package.js");
    const xml = (await readPackage(out)).text("/word/document.xml");
    for (const element of [
      '<w:top w:val="double" w:sz="6" w:space="0" w:color="FF0000"/>',
      '<w:tr2bl w:val="double" w:sz="6" w:space="0" w:color="FF0000"/>',
      '<w:textDirection w:val="btLr"/>',
      '<w:tblCellSpacing w:w="20" w:type="dxa"/>',
      '<w:left w:w="144" w:type="dxa"/>',
    ])
      expect(xml).toContain(element);
    const back = (await importDocx(out)).document;
    const table = (doc: FoliDocument) =>
      (doc.content.content ?? []).find((b) => b.type === "table");
    expect(table(back)?.attrs).toMatchObject({
      cellSpacing: { value: 20, type: "dxa" },
      cellMargins: { left: { value: 144, type: "dxa" } },
    });
    expect(table(back)?.content?.[0]?.content?.[0]?.attrs).toMatchObject({
      textDirection: "btLr",
      borders: { top: pen, tr2bl: pen },
    });
  });
});
