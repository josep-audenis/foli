import { type FoliDocument, type NodeJSON, parseDocument } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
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

  it("gives no link where the file gives the theme's names another meaning", async () => {
    const word =
      '<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>';
    expect(shapes((await importDocx(await file(word))).document)[0]?.fillTheme).toBeDefined();
    const other = word.replace('w:accent2="accent2"', 'w:accent2="accent5"');
    expect(shapes((await importDocx(await file(other))).document)[0]?.fillTheme).toBeUndefined();
  });
});
