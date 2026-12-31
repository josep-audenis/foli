import { readFileSync } from "node:fs";
import {
  applyStyleSet,
  createDocument,
  createEditor,
  type FoliDocument,
  insertShape,
  insertTable,
  type NodeJSON,
  parseDocument,
  STYLE_SETS,
  setShapeLook,
  setTableStyle,
  setTheme,
  setUnderline,
  styleSetAt,
  THEMES,
  undo,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, packageTheme, readPackage } from "./index.js";
import { filesBefore20 } from "./testing/before20.js";
import { docx } from "./testing/package.js";

type Json = Record<string, unknown>;

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const COLORS: Record<string, string> = {
  dk1: "1A1A2E",
  lt1: "FDFBF7",
  dk2: "2B4C3F",
  lt2: "E9DFC7",
  accent1: "B8433A",
  accent2: "D9A441",
  accent3: "3F7D58",
  accent4: "2E6F9E",
  accent5: "7A4E9C",
  accent6: "C2577E",
  hlink: "1D5FA8",
  folHlink: "7B3F8C",
};
const slots = Object.entries(COLORS)
  .map(([name, hex]) => `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`)
  .join("");
const phClr = (mods = "") =>
  `<a:solidFill><a:schemeClr val="phClr">${mods}</a:schemeClr></a:solidFill>`;
/** A theme whose second fill and line change the color they are given. */
const THEME =
  `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Own"><a:themeElements>` +
  `<a:clrScheme name="Own colors">${slots}</a:clrScheme>` +
  `<a:fontScheme name="Own fonts"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
  `<a:minorFont><a:latin typeface="Verdana"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Own"><a:fillStyleLst>${phClr()}${phClr('<a:tint val="50000"/>')}${phClr()}</a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350">${phClr()}</a:ln><a:ln w="12700">${phClr('<a:shade val="50000"/>')}</a:ln><a:ln w="19050">${phClr()}</a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
  `<a:bgFillStyleLst>${phClr()}${phClr()}${phClr()}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const NS =
  `xmlns:w="${W}" xmlns:r="${REL}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"` +
  ` xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"` +
  ` xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"`;

const shape = (id: number, look: string, style = "", text = "") =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="900000" cy="600000"/>` +
  `<wp:docPr id="${id}" name="Shape ${id}" descr="S${id}"/><wp:cNvGraphicFramePr/><a:graphic>` +
  `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/>` +
  `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="600000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>${look}</wps:spPr>` +
  `${style}${text ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ""}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

const LUM = '<a:lumMod val="40000"/><a:lumOff val="60000"/>';
const BODY =
  shape(
    1,
    `<a:solidFill><a:schemeClr val="accent2">${LUM}</a:schemeClr></a:solidFill>` +
      `<a:ln w="9525"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill></a:ln>` +
      `<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:schemeClr val="accent6"><a:alpha val="40000"/></a:schemeClr></a:outerShdw></a:effectLst>`,
  ) +
  shape(
    2,
    `<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="100000"><a:srgbClr val="00FF00"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln>`,
  ) +
  shape(
    3,
    "",
    `<wps:style><a:lnRef idx="2"><a:schemeClr val="accent4"/></a:lnRef><a:fillRef idx="2"><a:schemeClr val="accent3"><a:lumMod val="75000"/></a:schemeClr></a:fillRef>` +
      `<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>`,
    "inside",
  ) +
  // Changed in a way Foli does not compute: a color, no link.
  shape(
    4,
    `<a:solidFill><a:schemeClr val="accent1"><a:gray/></a:schemeClr></a:solidFill><a:ln><a:noFill/></a:ln>`,
  ) +
  `<w:p><w:r><w:rPr><w:u w:val="single" w:color="B8433A" w:themeColor="accent1"/><w:shd w:val="clear" w:color="auto" w:fill="F7ECD9" w:themeFill="accent2" w:themeFillTint="33"/></w:rPr><w:t>run</w:t></w:r></w:p>`;

const file = (settings = "") =>
  docx("", {
    rels:
      `<Relationship Id="rId1" Type="${REL}/theme" Target="theme/theme1.xml"/>` +
      (settings ? `<Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/>` : ""),
    parts: {
      "word/theme/theme1.xml": THEME,
      ...(settings
        ? { "word/settings.xml": `<w:settings xmlns:w="${W}">${settings}</w:settings>` }
        : {}),
    },
    root: `<w:document ${NS}><w:body>${BODY}</w:body></w:document>`,
  });

function nodes(doc: FoliDocument, type: string): NodeJSON[] {
  const out: NodeJSON[] = [];
  const visit = (node: NodeJSON) => {
    if (node.type === type) out.push(node);
    for (const child of node.content ?? []) visit(child);
  };
  visit(doc.content);
  return out;
}
const shapes = (doc: FoliDocument) => nodes(doc, "shape").map((n) => n.attrs as Json);
const body = async (bytes: Uint8Array) => (await readPackage(bytes)).text("/word/document.xml");

/** `value` without its links to the theme: what a release before schema 20 saved. */
function unlinked<T>(value: T): T {
  if (Array.isArray(value)) return value.map(unlinked) as T;
  if (!value || typeof value !== "object") return value;
  const drop = /^(theme|\w+Theme|themeColor|themeFill\w*)$/;
  return Object.fromEntries(
    Object.entries(value)
      .filter(([key]) => !drop.test(key))
      .map(([key, v]) => [key, unlinked(v)]),
  ) as T;
}

describe("colors that follow the theme (55.1, ADR-0031)", () => {
  it("reads a drawing's, an underline's and a run's shading's links beside their colors", async () => {
    const { document } = await importDocx(await file());
    expect(document.schemaVersion).toBe(20);
    const [one, two, three, four] = shapes(document) as [Json, Json, Json, Json];
    expect(one.fillTheme).toEqual({
      color: "accent2",
      mods: [
        { type: "lumMod", value: 40000 },
        { type: "lumOff", value: 60000 },
      ],
    });
    expect(one.outline).toMatchObject({ color: "2B4C3F", theme: { color: "tx2" } });
    expect(one.shadow).toMatchObject({
      color: "C2577E",
      theme: { color: "accent6" },
      alpha: 40000,
    });
    expect((two.gradient as Json).stops).toEqual([
      { position: 0, color: "B8433A", theme: { color: "accent1" } },
      { position: 100000, color: "00FF00" },
    ]);
    expect(two.fillTheme).toEqual({ color: "accent1" });
    // By its style: the reference's own change first, then the theme's style's.
    expect(three.fillTheme).toEqual({
      color: "accent3",
      mods: [
        { type: "lumMod", value: 75000 },
        { type: "tint", value: 50000 },
      ],
    });
    expect((three.outline as Json).theme).toEqual({
      color: "accent4",
      mods: [{ type: "shade", value: 50000 }],
    });
    expect(three).toMatchObject({ textColor: "FDFBF7", textColorTheme: { color: "lt1" } });
    expect(four.fillTheme).toBeUndefined();
    const marks = nodes(document, "text").at(-1)?.marks ?? [];
    expect(marks.find((m) => m.type === "underline")?.attrs).toMatchObject({
      themeColor: "accent1",
    });
    expect(marks.find((m) => m.type === "shading")?.attrs).toMatchObject({
      themeFill: "accent2",
      themeFillTint: "33",
    });
  });

  it("writes an untouched document as it was, one saved before schema 20 too", async () => {
    const bytes = await file();
    const { document, package: pkg } = await importDocx(bytes);
    const was = await body(bytes);
    expect(await body(await exportDocx(document, pkg))).toBe(was);
    const old = parseDocument({
      ...document,
      content: unlinked(document.content),
      stories: unlinked(document.stories),
      schemaVersion: 19,
    });
    expect(shapes(old)[0]?.fillTheme).toBeUndefined();
    expect(await body(await exportDocx(old, pkg))).toBe(was);
    // Another size: its colors stay the theme's in the file.
    const wider = structuredClone(old);
    (shapes(wider)[0] as Json).width = 800000;
    const out = await body(await exportDocx(parseDocument(wider), pkg));
    expect(out).toContain('<wp:extent cx="800000"');
    expect(out.match(/schemeClr/g)?.length).toBe(was.match(/schemeClr/g)?.length);
  });

  it("writes a new link, and a color of its own in place of one", async () => {
    const { document, package: pkg } = await importDocx(await file());
    const [one, two] = shapes(document) as [Json, Json];
    one.fill = "2E6F9E";
    one.fillTheme = { color: "accent4", mods: [{ type: "shade", value: 90000 }] };
    one.outline = { color: "123456", width: 9525 };
    (two.gradient as { stops: Json[] }).stops[1] = {
      position: 100000,
      color: "3F7D58",
      theme: { color: "accent3" },
    };
    const run = nodes(document, "text").at(-1) as NodeJSON;
    for (const mark of run.marks ?? [])
      if (mark.type === "underline") mark.attrs = { style: "single", color: "FF0000" };
    const bytes = await exportDocx(parseDocument(document), pkg);
    const out = await body(bytes);
    expect(out).toContain('<a:schemeClr val="accent4"><a:shade val="90000"/></a:schemeClr>');
    expect(out).toContain('<a:srgbClr val="123456"/>');
    expect(out).toContain('<a:gs pos="100000"><a:schemeClr val="accent3"/></a:gs>');
    expect(out).toContain('<w:u w:val="single" w:color="FF0000"/>');
    expect(shapes((await importDocx(bytes)).document)[0]?.fillTheme).toEqual(one.fillTheme);
  });

  it("reads SmartArt's links, whose colors have offsets of nothing", async () => {
    const { document } = await importDocx(
      new Uint8Array(
        readFileSync(new URL("../../../corpus/word/14-charts-smartart.docx", import.meta.url)),
      ),
    );
    const parts = nodes(document, "graphic").flatMap((n) => {
      const { drawing } = n.attrs as { drawing?: { shapes: Json[] } };
      return drawing?.shapes ?? [];
    });
    const lines = parts.flatMap((s) => (s.outline ? [s.outline as Json] : []));
    expect(parts.length).toBeGreaterThan(10);
    expect(parts.filter((s) => s.fill && !s.fillTheme)).toEqual([]);
    expect(lines.filter((line) => !line.theme)).toEqual([]);
    expect(parts.find((s) => s.fill === "156082")?.fillTheme).toEqual({ color: "accent1" });
  });

  it("gives no link where the file gives the theme's names another meaning", async () => {
    const word =
      '<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>';
    expect(shapes((await importDocx(await file(word))).document)[0]?.fillTheme).toBeDefined();
    const other = word.replace('w:accent2="accent2"', 'w:accent2="accent5"');
    expect(shapes((await importDocx(await file(other))).document)[0]?.fillTheme).toBeUndefined();
  });
});

describe("the theme there and back (55.2, ADR-0031)", () => {
  const themeOf = async (bytes: Uint8Array) =>
    (await readPackage(bytes)).text("/word/theme/theme1.xml");
  const chosen = THEMES[0] as (typeof THEMES)[number];

  it("writes only what changed of the theme part, and the colors beside links", async () => {
    // A system color, a face with more to it, fonts by script and things Foli does not read.
    const whole = THEME.replace(
      '<a:srgbClr val="1A1A2E"/>',
      '<a:sysClr val="windowText" lastClr="000000"/>',
    )
      .replace('<a:latin typeface="Verdana"/>', '<a:latin typeface="Verdana" panose="020B0604"/>')
      .replace("</a:minorFont>", '<a:font script="Jpan" typeface="Meiryo"/></a:minorFont>')
      .replace(
        "</a:themeElements>",
        '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/><a:extLst><a:ext uri="{X}"/></a:extLst>',
      );
    const header = `<w:hdr xmlns:w="${W}"><w:p><w:r><w:rPr><w:color w:val="B8433A" w:themeColor="accent1"/></w:rPr><w:t>top</w:t></w:r></w:p></w:hdr>`;
    const type = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    const types =
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>` +
      `<Override PartName="/word/header1.xml" ContentType="${type}.header+xml"/></Types>`;
    const bytes = await docx("", {
      rels:
        `<Relationship Id="rId1" Type="${REL}/theme" Target="theme/theme1.xml"/>` +
        `<Relationship Id="rId2" Type="${REL}/header" Target="header1.xml"/>`,
      parts: {
        "word/theme/theme1.xml": whole,
        "word/header1.xml": header,
        "[Content_Types].xml": types,
      },
      root: `<w:document ${NS}><w:body>${BODY}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>`,
    });
    const { document, package: pkg } = await importDocx(bytes);
    const editor = createEditor({ document });
    editor.run(setTheme({ colors: { accent1: "123456" } }));
    const colored = await exportDocx(editor.getDocument(), pkg);
    expect(await themeOf(colored)).toBe(
      whole
        .replace('<a:srgbClr val="B8433A"/>', '<a:srgbClr val="123456"/>')
        .replace('name="Own colors"', 'name="Custom"'),
    );
    const out = await readPackage(colored);
    // The shapes, unchanged, keep their links: nothing of them is written as a plain color.
    expect(out.text("/word/document.xml")).toBe(
      (await body(bytes)).replace('w:color="B8433A"', 'w:color="123456"'),
    );
    expect(out.text("/word/header1.xml")).toBe(header.replace("B8433A", "123456"));

    // One saved before schema 20 knows no links: what it left as it was keeps the file's.
    const old = parseDocument({
      ...document,
      content: unlinked(document.content),
      theme: { ...document.theme, colors: { ...document.theme?.colors, accent1: "123456" } },
      schemaVersion: 19,
    } as FoliDocument);
    expect((await body(await exportDocx(old, pkg))).match(/schemeClr/g)).toHaveLength(
      (await body(bytes)).match(/schemeClr/g)?.length ?? 0,
    );

    editor.run(setTheme({ fonts: chosen.fonts, colors: chosen.colors }));
    const all = await themeOf(await exportDocx(editor.getDocument(), pkg));
    expect(all).toContain(`name="${chosen.name}"><a:themeElements>`);
    expect(all).toContain('<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>');
    expect(all).toContain('<a:latin typeface="Calibri"/>');
    expect(all).toContain('<a:font script="Jpan" typeface="Meiryo"/>');
    expect(all).toContain(whole.slice(whole.indexOf("<a:fmtScheme")));
    const back = (await importDocx(await exportDocx(editor.getDocument(), pkg))).document;
    expect(back.theme?.colors).toEqual(chosen.colors);
    expect(shapes(back)[1]?.fill).toBe(chosen.colors.accent1);

    editor.run(undo);
    editor.run(undo);
    const again = await readPackage(await exportDocx(editor.getDocument(), pkg));
    expect(again.text("/word/theme/theme1.xml")).toBe(whole);
    expect(again.text("/word/document.xml")).toBe(await body(bytes));
  });

  it("gives a file's own theme by its name, for a menu; none where there is no whole one", async () => {
    const { package: pkg } = await importDocx(await file());
    expect(packageTheme(pkg)).toMatchObject({
      id: "file",
      name: "Own",
      colors: COLORS,
      fonts: { major: { latin: "Georgia" }, minor: { latin: "Verdana" } },
    });
    const of = async (part?: string) =>
      packageTheme(
        await readPackage(
          await docx("<w:p/>", {
            ...(part
              ? {
                  rels: `<Relationship Id="rId1" Type="${REL}/theme" Target="theme/theme1.xml"/>`,
                  parts: { "word/theme/theme1.xml": part },
                }
              : {}),
          }),
        ),
      );
    expect(await of()).toBeUndefined();
    expect(await of("<a:theme xmlns:a='http://x'/>")).toBeUndefined();
    expect(await of(THEME.replace('<a:srgbClr val="B8433A"/>', "<a:gray/>"))).toBeUndefined();
    expect((await of(THEME.replace(' name="Own"', "")))?.name).toBe("Georgia");
  });

  it("makes a part for a file that has none, or one that cannot be read", async () => {
    for (const parts of [undefined, "<a:theme xmlns:a='http://x'/>"]) {
      const bytes = await docx("<w:p><w:r><w:t>text</w:t></w:r></w:p>", {
        ...(parts
          ? {
              rels: `<Relationship Id="rId1" Type="${REL}/theme" Target="theme/theme1.xml"/>`,
              parts: { "word/theme/theme1.xml": parts },
            }
          : {}),
      });
      const { document, package: pkg } = await importDocx(bytes);
      expect(document.theme).toBeUndefined();
      const editor = createEditor({ document });
      editor.run(setTheme(chosen));
      const out = await exportDocx(editor.getDocument(), pkg);
      const { document: back, report } = await importDocx(out);
      expect(back.theme).toMatchObject({ colors: chosen.colors });
      expect(back.theme?.fonts.minor.latin).toBe("Calibri");
      expect(JSON.stringify(report)).not.toContain("theme");
    }
  });

  it("gives a new document a theme part only where something follows a theme", async () => {
    const text = { type: "paragraph", content: [{ type: "text", text: 'says "theme":"x"' }] };
    const editor = createEditor({
      document: createDocument({ type: "doc", content: [text, { type: "paragraph" }] }),
    });
    const parts = async () => {
      const pkg = await readPackage(await exportDocx(editor.getDocument()));
      return pkg.part("/word/theme/theme1.xml") ? pkg.text("/word/theme/theme1.xml") : null;
    };
    expect(await parts()).toBeNull();
    editor.select(1);
    editor.run(insertShape("ellipse"));
    // The standard colors, which the shape is drawn in.
    expect(await parts()).toContain('<a:accent1><a:srgbClr val="156082"/></a:accent1>');
    editor.select(editor.state.doc.content.size - 1);
    editor.run(insertTable(2, 2));
    editor.run(setTableStyle("Grid Table 4 Accent 1"));
    editor.run(setTheme(chosen));
    expect(await parts()).toContain(`<a:accent1><a:srgbClr val="${chosen.colors.accent1}"/>`);
    const bytes = await exportDocx(editor.getDocument());
    const styles = (await readPackage(bytes)).text("/word/styles.xml");
    expect(styles).toMatch(
      new RegExp(`w:fill="${chosen.colors.accent1}"[^>]*w:themeFill="accent1"`),
    );
    const { document } = await importDocx(bytes);
    expect(document.theme?.colors).toEqual(chosen.colors);
    expect(shapes(document)[0]).toMatchObject({
      fill: chosen.colors.accent1,
      fillTheme: { color: "accent1" },
    });
  });
});

describe("a document saved before schema 20 (ADR-0031, decisions 5 and 12)", () => {
  const saved = JSON.parse(
    readFileSync(new URL("./testing/before20.json", import.meta.url), "utf8"),
  ) as Record<keyof typeof filesBefore20, FoliDocument>;
  const names = Object.keys(filesBefore20) as (keyof typeof filesBefore20)[];

  it.each(names)("comes out as it was, unedited (%s)", async (name) => {
    const { package: pkg } = await importDocx(await filesBefore20[name]());
    expect(saved[name].schemaVersion).toBeLessThan(20);
    expect(await body(await exportDocx(saved[name], pkg))).toBe(pkg.text("/word/document.xml"));
  });

  it.each(names)("writes only what was edited (%s)", async (name) => {
    const { package: pkg } = await importDocx(await filesBefore20[name]());
    const was = pkg.text("/word/document.xml");
    const editor = createEditor({ document: saved[name] });
    editor.run(setShapeLook(1, { fill: "00FF00" }));
    const now = await body(await exportDocx(editor.getDocument(), pkg));
    const first = (xml: string) => xml.indexOf("</w:p>");
    expect(now.slice(0, first(now))).toContain(
      '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>',
    );
    expect(now.slice(first(now))).toBe(was.slice(first(was)));
  });

  it.each(names)("keeps what only its reader gave once it holds a link (%s)", async (name) => {
    const { package: pkg } = await importDocx(await filesBefore20[name]());
    const editor = createEditor({ document: saved[name] });
    editor.select(editor.state.doc.content.size - 1);
    editor.run(insertShape("ellipse"));
    expect(editor.getDocument().schemaVersion).toBe(20);
    const looks = (xml: string) => [...xml.matchAll(/<wps:spPr>.*?<\/wps:spPr>/g)].map(String);
    const was = looks(pkg.text("/word/document.xml"));
    const now = looks(await body(await exportDocx(editor.getDocument(), pkg)));
    // The third and the sixth say the same to both readers: written as the plain ones they are.
    for (const [i, look] of was.entries())
      // Its reader gave the first three (colored by a style) and the text box no color at all, as
      // if someone had taken them off: they have none.
      if (name === "themeless" && (i < 3 || i === 6)) expect(now[i]).toContain("<a:noFill/>");
      else if (name === "themeless" || (i !== 2 && i !== 5)) expect(now[i]).toBe(look);
  });

  it("a shape's colors taken off are off, also in a file without a theme part", async () => {
    const { document, package: pkg } = await importDocx(await filesBefore20.themeless());
    const editor = createEditor({ document });
    expect(shapes(document)[0]).toMatchObject({ fillTheme: { color: "accent1" } });
    editor.run(setShapeLook(1, { fill: null, outline: null }));
    expect(editor.getDocument().schemaVersion).toBe(20);
    const bytes = await exportDocx(editor.getDocument(), pkg);
    const [first, second] = [...(await body(bytes)).matchAll(/<wps:spPr>.*?<\/wps:spPr>/g)];
    expect(String(first)).toContain("<a:noFill/><a:ln><a:noFill/></a:ln>");
    expect(String(second)).not.toContain("noFill");
    expect(shapes((await importDocx(bytes)).document)[0]?.fill ?? null).toBeNull();
  });
});

describe("a style set in a file", () => {
  it("is still the one the document is in once saved and opened", async () => {
    const bytes = readFileSync(
      new URL("../../../corpus/word/04-board-report.docx", import.meta.url),
    );
    const { document, package: pkg } = await importDocx(new Uint8Array(bytes));
    for (const from of [
      createDocument({ type: "doc", content: [{ type: "paragraph" }] }),
      document,
    ])
      for (const { id } of STYLE_SETS) {
        const editor = createEditor({ document: from });
        editor.run(applyStyleSet(id));
        const out = await exportDocx(editor.getDocument(), from === document ? pkg : undefined);
        const back = createEditor({ document: (await importDocx(out)).document });
        expect(styleSetAt(back.state)).toBe(id);
        expect(back.run(applyStyleSet(id))).toBe(false);
      }
  });
});

describe("a plain color that is the one the file's theme gave", () => {
  it("is written plain, a shape's, an underline's and a run's shading's", async () => {
    const { document, package: pkg } = await importDocx(await file());
    for (const themed of [true, false]) {
      const editor = createEditor({ document });
      if (themed) editor.run(setTheme({ colors: { accent1: "00AA00" } }));
      let shape = -1;
      let run = -1;
      let seen = 0;
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === "shape" && ++seen === 2) shape = pos;
        if (node.text === "run") run = pos;
        return true;
      });
      editor.run(setShapeLook(shape, { fill: "B8433A" }));
      editor.select(run, run + 3);
      editor.run(setUnderline("single", "#B8433A"));
      const xml = await body(await exportDocx(editor.getDocument(), pkg));
      const second = xml.slice(xml.indexOf('name="Shape 2"'), xml.indexOf('name="Shape 3"'));
      expect(second).toContain('<a:solidFill><a:srgbClr val="B8433A"/></a:solidFill>');
      expect(second).not.toContain("schemeClr");
      expect(xml).toContain('<w:u w:val="single" w:color="B8433A"/>');
    }
  });
});
