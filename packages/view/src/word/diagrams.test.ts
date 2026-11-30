// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { type Diagram, diagramSvg } from "./diagrams.js";

const EMU = 9525;
const diagram: Diagram = {
  width: 300 * EMU,
  height: 100 * EMU,
  shapes: [
    {
      x: 0,
      y: 0,
      width: 100 * EMU,
      height: 60 * EMU,
      geometry: "roundRect",
      fill: "156082",
      outline: { color: "FFFFFF", width: 12700 },
      text: [{ align: "center", runs: [{ text: "Plan the work", size: 1800, color: "FFFFFF" }] }],
      textBox: { x: 0, y: 0, width: 100 * EMU, height: 60 * EMU },
      verticalAlign: "center",
    },
    {
      x: 120 * EMU,
      y: 20 * EMU,
      width: 30 * EMU,
      height: 20 * EMU,
      geometry: "rightArrow",
      fill: "A5B4C8",
      outline: null,
      rotation: 5_400_000,
    },
  ],
};

describe("SmartArt drawn (40.3)", () => {
  it("draws each cached shape at its place, turned, with its text wrapped in its box", () => {
    const svg = diagramSvg(diagram, 300, 100, document);
    const shapes = [...svg.querySelectorAll(":scope > g > g > svg")];
    expect(shapes).toHaveLength(2);
    expect(shapes[1]?.getAttribute("x")).toBe("120");
    expect(shapes[1]?.parentElement?.getAttribute("transform")).toBe("rotate(90 135 30)");
    expect(svg.querySelector("path[fill='#156082']")).not.toBeNull();
    const words = [...svg.querySelectorAll("text")].map((t) => t.textContent);
    expect(words.join(" ")).toBe("Plan the work");
    expect(svg.querySelector("text")?.getAttribute("fill")).toBe("#FFFFFF");
  });

  it("scales the drawing to a graphic resized from what Word cached", () => {
    const svg = diagramSvg(diagram, 600, 50, document);
    expect(svg.querySelector(":scope > g")?.getAttribute("transform")).toBe("scale(2 0.5)");
  });

  it("puts a bullet before a paragraph's first line", () => {
    const svg = diagramSvg(
      {
        width: 200 * EMU,
        height: 50 * EMU,
        shapes: [
          {
            x: 0,
            y: 0,
            width: 200 * EMU,
            height: 50 * EMU,
            geometry: "rect",
            fill: null,
            outline: null,
            text: [{ indent: 20 * EMU, bullet: "•", runs: [{ text: "Point", size: 1400 }] }],
          },
        ],
      },
      200,
      50,
      document,
    );
    expect([...svg.querySelectorAll("text")].map((t) => t.textContent)).toEqual(["•", "Point"]);
  });
});
