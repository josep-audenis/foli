// @vitest-environment jsdom
import {
  createDocument,
  createEditor,
  type FoliDocument,
  type NodeJSON,
  PRESET_ADJUSTS,
  parseDocument,
  shapeAdjustNames,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { EditorView, renderDocument } from "../index.js";
import { FLOAT_ATTR, SHAPE_ATTR, TEXT_BOX_ATTR } from "./blocks.js";
import { drawPaths, evaluate, guides, textRect } from "./geometry.js";
import { PRESETS } from "./presets.js";
import { shapeSvg, shapeTextRect, withOwnIds } from "./shapes.js";

/** Shapes drawn (34.2, ADR-0017). */

const shape = (attrs: Record<string, unknown> = {}): NodeJSON => ({
  type: "shape",
  attrs: { geometry: "rightArrow", width: 1_905_000, height: 952_500, fill: "4472C4", ...attrs },
});

function shaped(attrs: Record<string, unknown> = {}, text?: string): FoliDocument {
  return parseDocument({
    ...createDocument({
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "Before " },
            shape(attrs),
            { type: "text", text: "After" },
          ],
        },
      ],
    }),
    schemaVersion: 11,
    ...(text
      ? {
          stories: {
            "textbox:1": {
              kind: "textBox",
              content: {
                type: "doc",
                content: [{ type: "paragraph", content: [{ type: "text", text }] }],
              },
            },
          },
        }
      : {}),
  });
}

describe("DrawingML geometry (34.2)", () => {
  it("evaluates guide formulas as ECMA-376 defines them", () => {
    const values = new Map([
      ["w", 200],
      ["a", 25_000],
      ["neg", -1],
    ]);
    expect(evaluate("*/ w a 100000", values)).toBe(50);
    expect(evaluate("+- w 10 a", values)).toBe(200 + 10 - 25_000);
    expect(evaluate("+/ w 100 3", values)).toBe(100);
    expect(evaluate("?: neg 1 2", values)).toBe(2);
    expect(evaluate("pin 0 a 20000", values)).toBe(20_000);
    expect(evaluate("cos w 5400000", values)).toBeCloseTo(0, 6);
    expect(evaluate("sin w 5400000", values)).toBeCloseTo(200, 6);
    expect(evaluate("at2 0 1", values)).toBeCloseTo(5_400_000, 3);
    expect(evaluate("mod 3 4 0", values)).toBe(5);
    expect(evaluate("sqrt 16", values)).toBe(4);
    expect(evaluate("*/ w 1 0", values)).toBe(0);
    expect(evaluate("nonsense 1", values)).toBe(0);
  });

  it("knows the built-in guides and an adjust value over the default", () => {
    const def = PRESETS.roundRect;
    if (!def) throw new Error("no roundRect");
    const values = guides(def, 200, 100, { adj: 50_000 });
    expect(values.get("ss")).toBe(100);
    expect(values.get("hc")).toBe(100);
    expect(values.get("x1")).toBe(50);
    expect(guides(def, 200, 100).get("x1")).toBeCloseTo(16.667, 2);
  });

  it("takes the adjust values core lets a shape be given (setShapeAdjust)", () => {
    const schema = createEditor({
      document: createDocument({ type: "doc", content: [{ type: "paragraph" }] }),
    }).state.schema;
    for (const [geometry, def] of Object.entries(PRESETS)) {
      const node = schema.nodes.shape?.create({ geometry, width: 1, height: 1 });
      expect(shapeAdjustNames(node as never).sort(), geometry).toEqual(
        Object.keys(def.adjust ?? {}).sort(),
      );
      expect(PRESET_ADJUSTS[geometry] ?? {}, geometry).toEqual(def.adjust ?? {});
    }
    // Every one core knows is drawn here.
    for (const geometry of Object.keys(PRESET_ADJUSTS)) expect(PRESETS[geometry]).toBeDefined();
  });

  it("draws every preset Foli knows as finite SVG path data", () => {
    expect(Object.keys(PRESETS).length).toBeGreaterThanOrEqual(45);
    for (const [name, def] of Object.entries(PRESETS)) {
      const paths = drawPaths(def, 120, 80);
      expect(paths.length, name).toBeGreaterThan(0);
      for (const { d } of paths) {
        expect(d, name).toMatch(/^M/);
        expect(d, name).not.toMatch(/NaN|Infinity/);
      }
      const [l, t, r, b] = textRect(def, 120, 80);
      expect(r >= l && b >= t, name).toBe(true);
    }
  });

  it("draws an arc from the current point, angles clockwise as seen", () => {
    // A circle of radius 50 from its leftmost point, half a turn clockwise: over the top.
    const [path] = drawPaths(
      {
        paths: [
          {
            commands: [
              { op: "M", args: ["0", "50"] },
              { op: "A", args: ["50", "50", "10800000", "10800000"] },
            ],
          },
        ],
      },
      100,
      100,
    );
    expect(path?.d).toBe("M0 50A50 50 0 0 1 100 50");
  });

  it("draws an arc in a path's own space before scaling it (a box of another shape)", () => {
    const [path] = drawPaths(
      {
        paths: [
          {
            width: 100,
            height: 100,
            commands: [
              { op: "M", args: ["100", "50"] },
              { op: "A", args: ["50", "50", "0", "2700000"] },
            ],
          },
        ],
      },
      200,
      100,
    );
    expect(path?.d).toBe("M200 50A100 50 0 0 1 170.71 85.36");
  });

  it("reads a custom path without a size of its own in the shape's EMU", () => {
    const svg = shapeSvg(
      {
        geometry: "custom",
        width: 952_500,
        height: 952_500,
        fill: "000000",
        custom: {
          paths: [
            {
              commands: [
                { op: "M", args: ["0", "0"] },
                { op: "L", args: ["952500", "476250"] },
                { op: "Z" },
              ],
            },
          ],
        },
      },
      document,
    );
    const filled = svg.querySelector("g path") as SVGPathElement;
    expect(filled.getAttribute("d")).toBe("M0 0L100 50Z");
    expect(filled.getAttribute("fill-rule")).toBe("evenodd");
  });

  it("scales a path drawn in its own coordinates", () => {
    const [path] = drawPaths(
      {
        paths: [
          {
            width: 10,
            height: 10,
            commands: [
              { op: "M", args: ["0", "0"] },
              { op: "L", args: ["10", "5"] },
            ],
          },
        ],
      },
      200,
      100,
    );
    expect(path?.d).toBe("M0 0L200 50");
  });
});

describe("shapes drawn (34.2)", () => {
  it("draws a shape's geometry, fill, line, dash and ends as SVG", () => {
    const svg = shapeSvg(
      {
        geometry: "line",
        width: 952_500,
        height: 0,
        outline: {
          color: "FF0000",
          width: 19_050,
          dash: "dash",
          head: { type: "oval" },
          tail: { type: "triangle", width: "lg" },
        },
      },
      document,
    );
    // A line with no height is still drawn.
    expect(svg.getAttribute("height")).toBe("1");
    const stroke = svg.querySelector("g path") as SVGPathElement;
    expect(stroke.getAttribute("stroke")).toBe("#FF0000");
    expect(stroke.getAttribute("stroke-width")).toBe("2");
    expect(stroke.getAttribute("stroke-dasharray")).toBe("8 6");
    expect(stroke.getAttribute("marker-start")).toMatch(/^url\(#foli-shape-[a-z0-9]+-\d+-h\)$/);
    expect(svg.querySelectorAll("marker")).toHaveLength(2);
    expect(svg.querySelector("marker ellipse")).not.toBeNull();
  });

  it("fills with a gradient, shades a 3-D face, flips, and draws an unknown preset as its box", () => {
    const can = shapeSvg(
      {
        geometry: "can",
        width: 952_500,
        height: 952_500,
        gradient: {
          stops: [
            { position: 0, color: "FFFFFF" },
            { position: 100_000, color: "000000" },
          ],
          angle: 5_400_000,
        },
        flipH: true,
      },
      document,
    );
    expect(can.querySelector("linearGradient stop")?.getAttribute("stop-color")).toBe("#FFFFFF");
    expect(can.querySelector("g")?.getAttribute("transform")).toBe("translate(100 0) scale(-1 1)");
    // The can's top lightened over its fill.
    expect(can.querySelector('path[fill="#fff"]')?.getAttribute("fill-opacity")).toBe("0.4");
    const cloud = shapeSvg(
      { geometry: "cloud", width: 952_500, height: 476_250, fill: "00FF00" },
      document,
    );
    expect(cloud.querySelector("g path")?.getAttribute("d")).toBe("M0 0L100 0L100 50L0 50Z");
  });

  it("draws an outer shadow under the shape and a gradient from the center (42.12)", () => {
    const svg = shapeSvg(
      {
        geometry: "rect",
        width: 952_500,
        height: 476_250,
        gradient: {
          stops: [
            { position: 0, color: "FFFFFF" },
            { position: 100_000, color: "000000" },
          ],
          path: "circle",
        },
        // Offset: Bottom Right, the shape turned a quarter: the shadow still falls bottom right.
        rotation: 5_400_000,
        shadow: {
          color: "000000",
          alpha: 40_000,
          blur: 50_800,
          distance: 38_100,
          direction: 2_700_000,
          align: "tl",
        },
      },
      document,
    );
    expect(svg.querySelector("radialGradient")?.getAttribute("cx")).toBe("50");
    // Word's gallery's linear one is scaled with the box: its diagonal runs corner to corner.
    const scaled = shapeSvg(
      {
        geometry: "rect",
        width: 1_905_000,
        height: 952_500,
        gradient: {
          stops: [
            { position: 0, color: "FFFFFF" },
            { position: 100_000, color: "000000" },
          ],
          angle: 2_700_000,
          scaled: true,
        },
      },
      document,
    );
    const linear = scaled.querySelector("linearGradient");
    expect(linear?.getAttribute("gradientTransform")).toBe("scale(200 100)");
    expect(["x1", "y1", "x2", "y2"].map((k) => Number(linear?.getAttribute(k)).toFixed(3))).toEqual(
      ["0.000", "0.000", "1.000", "1.000"],
    );
    const [cast, shape] = [...svg.querySelectorAll(":scope > g")] as SVGGElement[];
    // The shadow first, under the shape: its silhouette in the shadow's color, blurred.
    expect(cast?.getAttribute("filter")).toMatch(/^url\(#foli-shape-.+-s\)$/);
    expect(shape?.getAttribute("filter")).toBeNull();
    const [, dx, dy] = (
      cast?.getAttribute("transform")?.match(/translate\((\S+) (\S+)\)/) ?? []
    ).map(Number);
    // 4 px at 45° less the shape's 90°: (4 cos -45°, 4 sin -45°) in the shape's turned box.
    expect(dx).toBeCloseTo(2.83, 1);
    expect(dy).toBeCloseTo(-2.83, 1);
    const flood = svg.querySelector("filter feFlood");
    expect(flood?.getAttribute("flood-opacity")).toBe("0.4");
    // 4 pt of blur radius: a Gaussian of 2⅔ px.
    expect(
      Number(svg.querySelector("filter feGaussianBlur")?.getAttribute("stdDeviation")),
    ).toBeCloseTo(2.667, 2);
    // Offset: Center: 102% about the middle, no offset.
    const center = shapeSvg(
      {
        geometry: "rect",
        width: 952_500,
        height: 952_500,
        fill: "FF0000",
        shadow: { color: "000000", blur: 63_500, align: "ctr", scaleX: 102_000, scaleY: 102_000 },
      },
      document,
    );
    expect(center.querySelector(":scope > g")?.getAttribute("transform")).toBe(
      "translate(-1 -1) scale(1.02 1.02)",
    );
  });

  it("moves the text rectangle with a flip, and gives a copy's definitions ids of its own", () => {
    expect(shapeTextRect({ geometry: "rtTriangle", width: 1_143_000, height: 1_143_000 })).toEqual([
      0, 70, 70, 40,
    ]);
    expect(
      shapeTextRect({ geometry: "rtTriangle", width: 1_143_000, height: 1_143_000, flipH: true }),
    ).toEqual([50, 70, 70, 40]);
    const holder = document.createElement("div");
    holder.append(
      shapeSvg(
        {
          geometry: "line",
          width: 952_500,
          height: 0,
          outline: { color: "000000", width: 9525, tail: { type: "triangle" } },
        },
        document,
      ),
    );
    const copy = withOwnIds(holder.cloneNode(true) as HTMLElement);
    const id = copy.querySelector("marker")?.id;
    expect(id).not.toBe(holder.querySelector("marker")?.id);
    expect(copy.querySelector("g path")?.getAttribute("marker-end")).toBe(`url(#${id})`);
  });

  it("draws a shape where its paragraph is, turned, its text inside, on read-only pages", () => {
    const root = document.createElement("div");
    renderDocument(
      shaped({ rotation: 5_400_000, story: "textbox:1", textColor: "FFFFFF" }, "Go"),
      root,
    );
    const drawn = root.querySelector(`[${SHAPE_ATTR}]`) as HTMLElement;
    expect(drawn.getAttribute(SHAPE_ATTR)).toBe("rightArrow");
    expect(drawn.style.transform).toBe("rotate(90deg)");
    expect(drawn.style.width).toBe("200px");
    const text = drawn.querySelector(`[${TEXT_BOX_ATTR}="textbox:1"]`) as HTMLElement;
    expect(text.textContent).toBe("Go");
    expect(text.style.color).toBe("rgb(255, 255, 255)");
  });

  it("draws a floating shape in the editing view as a floating picture is placed", () => {
    const host = document.createElement("div");
    document.body.append(host);
    const view = new EditorView(
      host,
      createEditor({
        document: shaped({
          float: {
            horizontal: { relativeTo: "column", offset: 0 },
            vertical: { relativeTo: "paragraph", offset: 0 },
            wrap: "square",
          },
        }),
      }),
    );
    const drawn = host.querySelector(`[${SHAPE_ATTR}]`) as HTMLElement;
    expect(drawn.closest(`[${FLOAT_ATTR}]`)?.getAttribute(FLOAT_ATTR)).toBe("square");
    expect(drawn.getAttribute("role")).toBe("img");
    view.destroy();
    host.remove();
  });
});
