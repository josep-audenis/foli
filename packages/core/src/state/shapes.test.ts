import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, type FoliDocument, outerShadowOf, parseDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { undo } from "./history.js";
import { moveObject, selectedObject, setObjectSize } from "./layout.js";
import { NodeSelection, Selection, TextSelection } from "./selection.js";
import {
  addShapeText,
  gradientVariation,
  insertShape,
  setShapeAdjust,
  setShapeLook,
  shapeAdjustNames,
} from "./shapes.js";
import { StoryStep, wordContext } from "./word.js";
import { copiedDefinitions, fitPaste } from "./wordclip.js";

const shape = (attrs: Record<string, unknown> = {}): NodeJSON => ({
  type: "shape",
  attrs: { geometry: "ellipse", width: 914_400, height: 457_200, fill: "4472C4", ...attrs },
});

const story = (text: string) => ({
  kind: "textBox" as const,
  content: {
    type: "doc",
    content: [{ type: "paragraph", content: [{ type: "text", text }] }],
  },
});

/** A schema 11 document: a shape holding text (`textbox:1`) and one without. */
function shaped(): FoliDocument {
  return {
    ...createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [{ type: "text", text: "Before " }, shape({ story: "textbox:1" })],
        },
        { type: "paragraph", content: [shape({ geometry: "rightArrow" })] },
      ],
    }),
    schemaVersion: 11,
    stories: { "textbox:1": story("In the shape") },
  };
}

describe("shapes (schema 11)", () => {
  it("sets an adjust value with the preset's others at their defaults (Word wants all)", () => {
    const editor = createEditor({ document: shaped() });
    let pos = -1;
    editor.state.doc.descendants((node, at) => {
      if (node.attrs.geometry === "rightArrow") pos = at;
    });
    expect(editor.run(setShapeAdjust(pos, { adj1: 30_000 }))).toBe(true);
    expect(editor.state.doc.nodeAt(pos)?.attrs.adjust).toEqual({ adj1: 30_000, adj2: 50_000 });
    expect(editor.run(setShapeAdjust(pos, { adj: 1 }))).toBe(false);
  });

  it("needs schema 11 for a shape, and refuses one in an earlier schema", () => {
    expect(parseDocument(shaped()).schemaVersion).toBe(11);
    expect(() => parseDocument({ ...shaped(), schemaVersion: 10 })).toThrow(
      /shape is a schema 11 node \(the document says schema 10\)/,
    );
    expect(() => parseDocument({ ...shaped(), stories: undefined, schemaVersion: 9 })).toThrow(
      /shape is a schema 11 node \(the document says schema 9\)/,
    );
    // v10 → v11 is the version only: a v10 document reads as it was.
    expect(parseDocument({ ...createDocument(), schemaVersion: 10 }).schemaVersion).toBe(5);
  });

  it("checks a shape's geometry, adjust values, custom paths, gradient and line", () => {
    const withShape = (attrs: Record<string, unknown>) => () =>
      parseDocument({
        ...createDocument({
          type: "doc",
          content: [{ type: "paragraph", content: [shape(attrs)] }],
        }),
        schemaVersion: 11,
      });
    expect(withShape({ adjust: { adj: 25_000 }, rotation: 5_400_000, flipH: true })).not.toThrow();
    expect(withShape({ geometry: "not a token" })).toThrow(/geometry/);
    // Only DrawingML's names, its dashes, two gradient stops at least, a command's arguments.
    expect(withShape({ geometry: "circle" })).toThrow(/geometry/);
    expect(withShape({ outline: { color: "000000", width: 1, dash: "dotted" } })).toThrow(/dash/);
    expect(withShape({ gradient: { stops: [{ position: 0, color: "FFFFFF" }] } })).toThrow(
      /at least 2 stops/,
    );
    expect(withShape({ custom: { paths: [{ commands: [{ op: "M", args: [] }] }] } })).toThrow(
      /M takes 2 arguments/,
    );
    expect(withShape({ adjust: { adj: 1.5 } })).toThrow(/adj must be an integer/);
    expect(
      withShape({
        geometry: "custom",
        custom: {
          guides: [{ name: "x1", formula: "*/ w 1 2" }],
          paths: [
            { width: 10, height: 10, commands: [{ op: "M", args: ["0", "x1"] }, { op: "Z" }] },
          ],
        },
      }),
    ).not.toThrow();
    expect(withShape({ custom: { paths: [{ commands: [{ op: "X" }] }] } })).toThrow(/op/);
    expect(
      withShape({
        gradient: {
          stops: [
            { position: 0, color: "FFFFFF" },
            { position: 100_000, color: "000000" },
          ],
          angle: 5_400_000,
        },
        outline: {
          color: "000000",
          width: 12_700,
          dash: "sysDot",
          head: { type: "triangle", width: "lg" },
        },
      }),
    ).not.toThrow();
    expect(
      withShape({
        gradient: {
          stops: [
            { position: 200_000, color: "FFFFFF" },
            { position: 0, color: "FFFFFF" },
          ],
        },
      }),
    ).toThrow(/position/);
    expect(withShape({ outline: { color: "000000", width: 1, head: { type: "barb" } } })).toThrow(
      /type/,
    );
  });

  it("takes shapes in the body, headers and footers only; its story is a text box's", () => {
    const inStory = (kind: string) =>
      parseDocument({
        ...shaped(),
        stories: {
          "textbox:1": story("x"),
          other: {
            kind,
            content: { type: "doc", content: [{ type: "paragraph", content: [shape()] }] },
          },
        },
      } as FoliDocument);
    expect(() => inStory("header")).not.toThrow();
    expect(() => inStory("endnote")).toThrow(/an? endnote cannot hold a shape/);
    expect(() => inStory("textBox")).toThrow(/a text box cannot hold a shape/);
    expect(() =>
      parseDocument({
        ...shaped(),
        stories: { "textbox:1": { ...story("x"), kind: "header" } },
      } as FoliDocument),
    ).toThrow(/a shape's story must be of kind textBox/);
  });

  it("removes a shape's text with the shape, in one undo step", () => {
    const editor = createEditor({ document: shaped() });
    const pos = 1 + "Before ".length;
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos, pos + 1)),
    );
    editor.dispatch(editor.state.tr.deleteSelection());
    expect(editor.getDocument().stories?.["textbox:1"]).toBeUndefined();
    editor.run(undo);
    expect(editor.getDocument().stories?.["textbox:1"]?.kind).toBe("textBox");
  });

  it("is an object Layout Options and Size work on, turned with its size", () => {
    const editor = createEditor({ document: shaped() });
    const pos = 1 + "Before ".length;
    editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)));
    expect(selectedObject(editor.state)?.node.type.name).toBe("shape");
    expect(editor.run(setObjectSize(pos, 1_000_000, 500_000, 2_700_000))).toBe(true);
    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      width: 1_000_000,
      height: 500_000,
      rotation: 2_700_000,
    });
  });

  it("leaves a shape out of what is pasted into a story, the text kept", () => {
    const editor = createEditor({ document: shaped() });
    const context = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    const slice = editor.state.doc.cut(0, editor.state.doc.content.size);
    const word = copiedDefinitions(context, slice);
    const box = editor.story("textbox:1") as typeof editor;
    const fitted = fitPaste(box.state, JSON.parse(JSON.stringify(slice.toJSON())), word);
    const json = JSON.stringify(fitted.doc.toJSON());
    expect(json).not.toContain('"shape"');
    expect(json).toContain("Before");
  });

  it("copies a shape with its text, pasted as a shape of its own", () => {
    const editor = createEditor({ document: shaped() });
    const context = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    const slice = editor.state.doc.cut(0, editor.state.doc.content.size);
    const word = copiedDefinitions(context, slice);
    expect(Object.keys(word.notes ?? {})).toEqual(["textbox:1"]);
    editor.dispatch(
      editor.state.tr.setSelection(Selection.atEnd(editor.state.doc) as TextSelection),
    );
    const fitted = fitPaste(editor.state, JSON.parse(JSON.stringify(slice.toJSON())), word);
    expect(fitted.notes?.map((n) => n.id)).toEqual(["textbox:2"]);
    const tr = editor.state.tr.insert(editor.state.doc.content.size, fitted.doc.content);
    for (const { id, story } of fitted.notes ?? []) tr.step(new StoryStep(id, null, story));
    editor.dispatch(tr);
    expect(Object.keys(editor.getDocument().stories ?? {}).sort()).toEqual([
      "textbox:1",
      "textbox:2",
    ]);
  });

  it("inserts a shape in front of the text with the theme's accent, selected, one undo step", () => {
    const editor = createEditor({ document: shaped() });
    const before = editor.getDocument();
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 3)));
    expect(
      editor.run(
        insertShape("star5", {
          width: 914_400,
          height: 457_200,
          horizontal: 9525,
          vertical: -19_050,
        }),
      ),
    ).toBe(true);
    const shape = selectedObject(editor.state)?.node;
    expect(shape?.attrs).toMatchObject({
      geometry: "star5",
      width: 914_400,
      height: 457_200,
      fill: "156082",
      outline: { color: "042433", width: 12_700 },
      float: {
        wrap: "inFront",
        horizontal: { relativeTo: "column", offset: 9525 },
        vertical: { relativeTo: "paragraph", offset: -19_050 },
      },
    });
    editor.run(undo);
    expect(editor.getDocument()).toEqual(before);
    // A line: no fill, the accent's line; an arrow with its end; mirrored when drawn backwards.
    expect(editor.run(insertShape("straightConnector1", { flipH: true }))).toBe(true);
    expect(selectedObject(editor.state)?.node.attrs).toMatchObject({
      fill: null,
      flipH: true,
      outline: { color: "156082", width: 6350, tail: { type: "triangle" } },
    });
    // Not a DrawingML preset; not in a story.
    expect(insertShape("circle")(editor.state)).toBe(false);
    expect(insertShape("rect")((editor.story("textbox:1") as typeof editor).state)).toBe(false);
  });

  it("moves, adjusts and gives text to a shape, one undo step each", () => {
    const editor = createEditor({ document: shaped() });
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 3)));
    editor.run(insertShape("roundRect", { horizontal: 100, vertical: 200 }));
    const pos = selectedObject(editor.state)?.pos as number;
    const attrs = () => editor.state.doc.nodeAt(pos)?.attrs as Record<string, any>;
    expect(editor.run(moveObject(pos, 9525, -9525))).toBe(true);
    expect(attrs().float.horizontal).toEqual({ relativeTo: "column", offset: 9625 });
    expect(attrs().float.vertical).toEqual({ relativeTo: "paragraph", offset: -9325 });
    // Aligned: given the offset it is drawn at, then moved.
    editor.dispatch(
      editor.state.tr.setNodeMarkup(pos, editor.state.schema.nodes.shape as never, {
        ...attrs(),
        float: { ...attrs().float, horizontal: { relativeTo: "margin", align: "center" } },
      }),
    );
    editor.run(moveObject(pos, 9525, 0, { left: 300, top: 0, paragraphTop: 0, columnLeft: 100 }));
    expect(attrs().float.horizontal).toEqual({ relativeTo: "column", offset: 200 * 9525 + 9525 });
    expect(editor.run(setShapeAdjust(pos, { adj: 40_000.4 }))).toBe(true);
    expect(attrs().adjust).toEqual({ adj: 40_000 });
    expect(editor.run(setShapeAdjust(pos, { adj: 40_000 }))).toBe(false);
    // A name its geometry does not take: Word could not open the file.
    expect(shapeAdjustNames(editor.state.doc.nodeAt(pos) as never)).toContain("adj");
    expect(editor.run(setShapeAdjust(pos, { adj1: 5 }))).toBe(false);
    expect(editor.run(setShapeAdjust(pos, { zzz: 5 }))).toBe(false);
    expect(attrs().adjust).toEqual({ adj: 40_000 });
    expect(editor.run(addShapeText(pos))).toBe(true);
    const story = String(attrs().story);
    expect(editor.getDocument().stories?.[story]?.kind).toBe("textBox");
    expect(attrs()).toMatchObject({ verticalAlign: "center", textColor: "FFFFFF" });
    expect(editor.run(addShapeText(pos))).toBe(false);
    editor.run(undo);
    expect(editor.getDocument().stories?.[story]).toBeUndefined();
    expect(attrs().adjust).toEqual({ adj: 40_000 });
    editor.run(undo);
    expect(attrs().adjust ?? null).toBeNull();
    // A line holds no text; an inline object does not move.
    editor.run(insertShape("line"));
    expect(addShapeText(selectedObject(editor.state)?.pos as number)(editor.state)).toBe(false);
    const inline = 1 + "Before ".length;
    expect(moveObject(inline, 9525, 0)(editor.state)).toBe(false);
  });

  it("sets a shape's or text box's fill, line and text color, one undo step each (34.5)", () => {
    const editor = createEditor({ document: shaped() });
    const pos = 1 + "Before ".length;
    const attrs = () => editor.state.doc.nodeAt(pos)?.attrs as Record<string, unknown>;
    editor.dispatch(
      editor.state.tr.setNodeMarkup(pos, editor.state.schema.nodes.shape as never, {
        ...attrs(),
        gradient: {
          stops: [
            { position: 0, color: "FFFFFF" },
            { position: 100_000, color: "000000" },
          ],
        },
      }),
    );
    expect(editor.run(setShapeLook(pos, { fill: "FF0000" }))).toBe(true);
    expect(attrs()).toMatchObject({ fill: "FF0000", gradient: null });
    // A line made where there was none: black, 0.75 pt, then what is said of it.
    expect(editor.run(setShapeLook(pos, { outline: { dash: "dash" } }))).toBe(true);
    expect(attrs().outline).toEqual({ color: "000000", width: 9525, dash: "dash" });
    expect(
      editor.run(setShapeLook(pos, { outline: { dash: null, tail: { type: "triangle" } } })),
    ).toBe(true);
    expect(attrs().outline).toEqual({ color: "000000", width: 9525, tail: { type: "triangle" } });
    expect(editor.run(setShapeLook(pos, { outline: null, textColor: "00FF00" }))).toBe(true);
    expect(attrs()).toMatchObject({ outline: null, textColor: "00FF00" });
    // The same again: no step.
    expect(setShapeLook(pos, { outline: null })(editor.state)).toBe(false);
    editor.run(undo);
    expect(attrs().outline).toEqual({ color: "000000", width: 9525, tail: { type: "triangle" } });
    // A text box's line has a color and a width only.
    const boxed = createEditor({
      document: parseDocument({
        ...createDocument({
          type: "doc",
          content: [
            {
              type: "paragraph",
              content: [{ type: "textBox", attrs: { story: "textbox:1", width: 1, height: 1 } }],
            },
          ],
        }),
        schemaVersion: 10,
        stories: { "textbox:1": story("x") },
      }),
    });
    expect(boxed.run(setShapeLook(1, { outline: { color: "0000FF", dash: "dash" } }))).toBe(true);
    expect(boxed.state.doc.nodeAt(1)?.attrs.outline).toEqual({ color: "0000FF", width: 9525 });
  });

  it("sets a shape's gradient and shadow, one undo step each (42.12)", () => {
    const editor = createEditor({ document: shaped() });
    const pos = 1 + "Before ".length;
    const attrs = () => editor.state.doc.nodeAt(pos)?.attrs as Record<string, unknown>;
    const gradient = gradientVariation("4472C4", "light", 5_400_000);
    expect(editor.run(setShapeLook(pos, { gradient }))).toBe(true);
    expect(attrs()).toMatchObject({ fill: "4472C4", gradient });
    const shadow = {
      color: "000000",
      alpha: 40_000,
      blur: 50_800,
      distance: 38_100,
      direction: 2_700_000,
      align: "tl",
    };
    expect(editor.run(setShapeLook(pos, { shadow }))).toBe(true);
    expect(attrs().shadow).toEqual(shadow);
    // A shadow is of schema 17.
    expect(editor.getDocument().schemaVersion).toBe(17);
    editor.run(undo);
    expect(attrs()).toMatchObject({ gradient, shadow: null });
    editor.run(undo);
    expect(attrs()).toMatchObject({ fill: "4472C4", gradient: null });
    // No Gradient: the color alone; a bad shadow is refused.
    editor.run(setShapeLook(pos, { gradient }));
    expect(editor.run(setShapeLook(pos, { gradient: null }))).toBe(true);
    expect(attrs().gradient).toBe(null);
    expect(setShapeLook(pos, { shadow: { color: "black" } })(editor.state)).toBe(false);
  });

  it("makes Word's light and dark gradient variations of a color", () => {
    // Tints in linear light: black's 66% is 9E9E9E; a gray's full shade is itself.
    expect(gradientVariation("000000", "light", 0).stops[0]).toEqual({
      position: 0,
      color: "9E9E9E",
    });
    expect(gradientVariation("808080", "dark", 0).stops[2]).toEqual({
      position: 100_000,
      color: "808080",
    });
    const light = gradientVariation("156082", "light", null);
    expect(light.path).toBe("circle");
    expect(light.angle).toBeUndefined();
    // A linear one is scaled with the shape, as Word's gallery writes it (`a:lin scaled="1"`).
    expect(gradientVariation("156082", "dark", 2_700_000)).toMatchObject({
      angle: 2_700_000,
      scaled: true,
    });
    const brightness = (hex: string) =>
      [0, 2, 4].reduce((sum, i) => sum + Number.parseInt(hex.slice(i, i + 2), 16), 0);
    const [a, b, c] = light.stops.map((s) => brightness(s.color)) as [number, number, number];
    expect(a < b && b < c).toBe(true);
    const [d, e, f] = gradientVariation("156082", "dark", 0).stops.map((s) =>
      brightness(s.color),
    ) as [number, number, number];
    expect(d < e && e < f).toBe(true);
  });

  it("checks a shape's shadow and needs schema 17 for it, adopting a kept one (42.12)", () => {
    const outer =
      '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl">' +
      '<a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>';
    const ext = `<w:drawing><wps:wsp><wps:spPr><a:prstGeom prst="rect"/>${outer}</wps:spPr></wps:wsp></w:drawing>`;
    const doc = (attrs: Record<string, unknown>, schemaVersion: number) => ({
      ...createDocument({
        type: "doc",
        content: [{ type: "paragraph", content: [shape(attrs)] }],
      }),
      schemaVersion,
    });
    const shadow = {
      color: "000000",
      alpha: 40_000,
      blur: 50_800,
      distance: 38_100,
      direction: 2_700_000,
      align: "tl",
    };
    expect(parseDocument(doc({ shadow }, 17)).schemaVersion).toBe(17);
    expect(() => parseDocument(doc({ shadow }, 16))).toThrow(/a shape's shadow or a scaled/);
    // So is a gradient scaled with its shape.
    const scaled = gradientVariation("156082", "light", 0);
    expect(parseDocument(doc({ gradient: scaled }, 17)).schemaVersion).toBe(17);
    expect(() => parseDocument(doc({ gradient: scaled }, 16))).toThrow(/scaled gradient is of/);
    expect(() => parseDocument(doc({ shadow: { ...shadow, align: "middle" } }, 17))).toThrow(
      /align/,
    );
    // A schema 16 document's kept shadow is read: written back as it was, drawn.
    const adopted = parseDocument(doc({ ext }, 16));
    expect(adopted.schemaVersion).toBe(17);
    const node = adopted.content.content?.[0]?.content?.[0];
    expect(node?.attrs?.shadow).toEqual(shadow);
    // Taken off, it stays off: saved as schema 17, not read from the kept XML again.
    const editor = createEditor({ document: adopted });
    expect(editor.run(setShapeLook(1, { shadow: null }))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(17);
    expect(parseDocument(saved).content.content?.[0]?.content?.[0]?.attrs?.shadow).toBeUndefined();
    // One Foli does not draw (skewed, a tint) stays kept, not read.
    for (const kept of [
      outer.replace('algn="tl"', 'algn="tl" kx="-800400"'),
      outer.replace("<a:alpha", '<a:lumMod val="50000"/><a:alpha'),
    ])
      expect(outerShadowOf(`<wps:spPr>${kept}</wps:spPr>`)).toBeUndefined();
    // Word's Offset: Center (scaled, centered, no distance); a theme color.
    expect(
      outerShadowOf(
        '<wps:spPr><a:effectLst><a:outerShdw blurRad="63500" sx="102000" sy="102000" algn="ctr">' +
          '<a:schemeClr val="tx1"/></a:outerShdw></a:effectLst></wps:spPr>',
        { dk1: "112233" },
      ),
    ).toEqual({ color: "112233", blur: 63_500, align: "ctr", scaleX: 102_000, scaleY: 102_000 });
  });
});
