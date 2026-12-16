import { describe, expect, it } from "vitest";
import { linesNear, snapTo } from "./guides.js";

describe("alignment guides (44.3)", () => {
  it("snaps the nearest edge within reach to its line", () => {
    expect(snapTo([100, 150, 200], [96, 300], 6)).toEqual({ by: -4, line: 96 });
    // The nearer of two: the right edge 2 px from 202.
    expect(snapTo([100, 200], [96, 202], 6)).toEqual({ by: 2, line: 202 });
    expect(snapTo([100], [120], 6)).toEqual({ by: 0, line: null });
  });
});

describe("linesNear (44.3)", () => {
  it("adds only the paragraph nearest the object's top", () => {
    const lines = {
      x: [96],
      y: [96],
      paragraphs: [
        { left: 100, right: 700, top: 100, bottom: 140 },
        { left: 120, right: 700, top: 150, bottom: 300 },
      ],
    };
    expect(linesNear(lines, 200)).toEqual({ x: [96, 120, 700], y: [96, 150] });
    expect(linesNear(lines, 0)).toEqual({ x: [96, 100, 700], y: [96, 100] });
  });
});
