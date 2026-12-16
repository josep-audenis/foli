import { describe, expect, it } from "vitest";
import { snapTo } from "./guides.js";

describe("alignment guides (44.3)", () => {
  it("snaps the nearest edge within reach to its line", () => {
    expect(snapTo([100, 150, 200], [96, 300], 6)).toEqual({ by: -4, line: 96 });
    // The nearer of two: the right edge 2 px from 202.
    expect(snapTo([100, 200], [96, 202], 6)).toEqual({ by: 2, line: 202 });
    expect(snapTo([100], [120], 6)).toEqual({ by: 0, line: null });
  });
});
