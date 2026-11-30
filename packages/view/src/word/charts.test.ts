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

/** Every attribute of the drawing: none NaN or infinite. */
function sane(svg: SVGSVGElement): string[] {
  const bad: string[] = [];
  for (const e of [svg, ...svg.querySelectorAll("*")])
    for (const a of e.attributes)
      if (/NaN|Infinity/.test(a.value)) bad.push(`${e.localName} ${a.name}=${a.value}`);
  return bad;
}

describe("charts from odd or hostile values (40.2)", () => {
  const base = (patch: Partial<Chart>): Chart => ({
    type: "column",
    categories: ["a", "b"],
    series: [{ values: [1, 5], color: "123456" }],
    ...patch,
  });

  it("takes any axis bounds and unit without hanging, throwing or NaN", () => {
    const cases: Partial<Chart>[] = [
      { axes: { min: 1e20 } },
      { axes: { min: 10, max: 10 } },
      { axes: { min: 10, max: 5 } },
      { axes: { unit: 1e-12 } },
      { axes: { unit: 0 } },
      { axes: { unit: -3 } },
      { axes: { min: 50, max: 60 } },
      { series: [{ values: [1.7e308, -1.7e308] }] },
      { grouping: "stacked", series: [{ values: [1.7e308, 1] }, { values: [1.7e308, 1] }] },
      { type: "scatter", series: [{ values: [1, 2], x: [-1.7e308, 1.7e308], marker: "circle" }] },
      { type: "bar", series: [{ values: [-3, 4] }] },
      { series: [{ values: [null, null] }] },
      { series: [] },
      { type: "pie", series: [{ values: [0, 0] }] },
      { type: "doughnut", series: [{ values: [5] }], labels: {} },
      { type: "line", series: [{ values: [1000, 1010], line: { color: "000000", width: 9525 } }] },
    ];
    for (const patch of cases) {
      const svg = chartSvg(base(patch), 300, 200, document);
      expect(sane(svg), JSON.stringify(patch)).toEqual([]);
      expect(svg.querySelectorAll("*").length, JSON.stringify(patch)).toBeLessThan(2000);
    }
  });

  it("zooms in on data far from zero, and keeps a file's max off the labels", () => {
    expect(scale(1000, 1010, 200, 20).min).toBeGreaterThan(900);
    expect(scale(-1010, -1000, 200, 20).max).toBeLessThan(-900);
    // Values all equal (or one): from zero, not zoomed.
    expect(scale(5, 5, 300, 20).min).toBe(0);
    expect(scale(-5, -5, 300, 20).max).toBe(0);
    const svg = chartSvg(base({ axes: { min: 0, max: 10, unit: 4 } }), 300, 200, document);
    const labels = [...svg.querySelectorAll("text")].map((t) => t.textContent);
    expect(labels).toEqual(expect.arrayContaining(["0", "4", "8"]));
    expect(labels).not.toContain("12");
  });

  it("clips bars to a file's own min and max", () => {
    const svg = chartSvg(
      base({ axes: { min: 50, max: 60 }, series: [{ values: [10, 100], color: "123456" }] }),
      300,
      200,
      document,
    );
    for (const r of svg.querySelectorAll("rect[fill='#123456']")) {
      expect(Number(r.getAttribute("y"))).toBeGreaterThanOrEqual(0);
      expect(Number(r.getAttribute("y")) + Number(r.getAttribute("height"))).toBeLessThanOrEqual(
        200,
      );
    }
  });

  it("puts a bar chart's first category at the bottom and its legend's last series first", () => {
    const svg = chartSvg(
      {
        type: "bar",
        categories: ["first", "second"],
        legend: { position: "b" },
        series: [
          { name: "S1", values: [1, 2], color: "111111" },
          { name: "S2", values: [2, 1], color: "222222" },
        ],
      },
      300,
      200,
      document,
    );
    const y = (label: string) =>
      Number(
        [...svg.querySelectorAll("text")].find((t) => t.textContent === label)?.getAttribute("y"),
      );
    expect(y("first")).toBeGreaterThan(y("second"));
    const legend = [...svg.querySelectorAll("text")]
      .map((t) => t.textContent)
      .filter((t) => /^S\d$/.test(t ?? ""));
    expect(legend).toEqual(["S2", "S1"]);
  });

  it("breaks a line at an empty cell, and shows values' labels where asked", () => {
    const svg = chartSvg(
      {
        type: "line",
        categories: ["a", "b", "c", "d"],
        labels: {},
        series: [
          { values: [1, 2, null, 4], line: { color: "123456", width: 9525 }, marker: "none" },
        ],
      },
      300,
      200,
      document,
    );
    const d = svg.querySelector("path[stroke='#123456']")?.getAttribute("d") ?? "";
    expect(d.match(/M/g)).toHaveLength(2);
    const texts = [...svg.querySelectorAll("text")].map((t) => t.textContent);
    expect(texts.filter((t) => t === "4")).toHaveLength(2);
  });

  it("cuts a category label too long for its room", () => {
    const svg = chartSvg(
      base({ type: "bar", categories: ["x".repeat(1024), "b"] }),
      300,
      200,
      document,
    );
    const long = [...svg.querySelectorAll("text")].find((t) => t.textContent?.startsWith("xx"));
    expect(long?.textContent?.endsWith("…")).toBe(true);
    expect(sane(svg)).toEqual([]);
  });
});

describe("charts' zoom and labels (40.2 review)", () => {
  it("zooms a drawn chart in on data far from zero, and labels a 100% chart with values over its bars", () => {
    const labels = (svg: SVGSVGElement) =>
      [...svg.querySelectorAll("text")].map((t) => t.textContent);
    const far = chartSvg(
      { type: "column", categories: ["a", "b"], series: [{ values: [1000, 1010] }] },
      300,
      200,
      document,
    );
    expect(labels(far)).not.toContain("0");
    const percent = chartSvg(
      {
        type: "column",
        grouping: "percentStacked",
        categories: ["a"],
        labels: {},
        series: [
          { values: [4.3], color: "111111" },
          { values: [2], color: "222222" },
        ],
      },
      300,
      200,
      document,
    );
    expect(labels(percent)).toEqual(expect.arrayContaining(["4.3", "2"]));
    // Labels over the bars: after every bar in the drawing.
    const order = [...percent.querySelectorAll("rect[fill='#222222'], text")].map(
      (e) => e.textContent,
    );
    expect(order.lastIndexOf("")).toBeLessThan(order.indexOf("4.3"));
  });
});
