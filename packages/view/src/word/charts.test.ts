// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { type Chart, chartSvg, scale } from "./charts.js";

const column: Chart = {
  type: "column",
  grouping: "clustered",
  title: { text: "Sales", size: 1400 },
  legend: { position: "b" },
  categories: ["Q1", "Q2", "Q3"],
  series: [
    { name: "North", values: [4.3, 2.5, 3.5], color: "156082" },
    { name: "South", values: [2.4, null, 1.8], color: "E97132" },
  ],
  gap: 219,
  overlap: -27,
};

describe("charts drawn (40.2)", () => {
  it("scales an axis as Excel does: 1, 2 or 5 a power of ten, room above the data", () => {
    expect(scale(0, 5, 300, 20)).toEqual({ min: 0, max: 6, unit: 1 });
    expect(scale(0, 5, 100, 20)).toEqual({ min: 0, max: 6, unit: 2 });
    expect(scale(0, 12.3, 100, 20)).toEqual({ min: 0, max: 15, unit: 5 });
    expect(scale(0, 3.2, 160, 20)).toEqual({ min: 0, max: 3.5, unit: 0.5 });
    expect(scale(-4, 6, 200, 20).min).toBeLessThan(-4);
    expect(scale(0, 5, 100, 20, { max: 10, unit: 5 })).toEqual({ min: 0, max: 10, unit: 5 });
  });

  it("draws a column chart's bars, title, legend and axis labels", () => {
    const svg = chartSvg(column, 273, 187, document);
    const texts = [...svg.querySelectorAll("text")].map((t) => t.textContent);
    expect(texts).toEqual(
      expect.arrayContaining(["Sales", "North", "South", "Q1", "Q2", "Q3", "0"]),
    );
    // A bar per value (the empty cell none), and the legend's keys.
    const bars = [...svg.querySelectorAll("rect")].filter(
      (r) => r.getAttribute("fill") !== "#FFFFFF",
    );
    expect(bars.filter((r) => r.getAttribute("fill") === "#156082")).toHaveLength(4);
    expect(bars.filter((r) => r.getAttribute("fill") === "#E97132")).toHaveLength(3);
    // Taller values, taller bars.
    const heights = bars
      .filter((r) => r.getAttribute("fill") === "#156082")
      .map((r) => Number(r.getAttribute("height")))
      .slice(1); // the legend's key first
    expect(heights[0]).toBeGreaterThan(heights[1] as number);
  });

  it("draws a pie's slices and a doughnut's hole", () => {
    const pie: Chart = {
      type: "pie",
      categories: ["a", "b"],
      series: [{ values: [3, 1], colors: ["111111", "222222"] }],
      labels: {},
    };
    const svg = chartSvg(pie, 200, 150, document);
    const slices = [...svg.querySelectorAll("path")];
    expect(slices.map((p) => p.getAttribute("fill"))).toEqual(["#111111", "#222222"]);
    expect([...svg.querySelectorAll("text")].map((t) => t.textContent)).toEqual(["3", "1"]);
    const ring = chartSvg({ ...pie, type: "doughnut", hole: 50 }, 200, 150, document);
    expect(ring.querySelector("path")?.getAttribute("d")).toMatch(/A.*L.*A/);
  });

  it("draws lines with markers, stacked areas and scatter points", () => {
    const line = chartSvg(
      {
        type: "line",
        categories: ["a", "b", "c"],
        series: [{ values: [1, 3, 2], line: { color: "123456", width: 28575 }, marker: "circle" }],
      },
      300,
      200,
      document,
    );
    expect(line.querySelector("path[stroke='#123456']")).not.toBeNull();
    expect(line.querySelectorAll("circle")).toHaveLength(3);
    const area = chartSvg(
      {
        type: "area",
        grouping: "percentStacked",
        categories: ["a", "b"],
        series: [
          { values: [1, 1], color: "AAAAAA" },
          { values: [1, 3], color: "BBBBBB" },
        ],
      },
      300,
      200,
      document,
    );
    expect(area.querySelectorAll("path[fill='#AAAAAA'], path[fill='#BBBBBB']")).toHaveLength(2);
    expect([...area.querySelectorAll("text")].map((t) => t.textContent)).toContain("100%");
    const scatter = chartSvg(
      {
        type: "scatter",
        series: [{ values: [2, 3], x: [1, 2], marker: "square", color: "00FF00", line: null }],
      },
      300,
      200,
      document,
    );
    expect(scatter.querySelectorAll("rect[fill='#00FF00']")).toHaveLength(2);
  });
});
