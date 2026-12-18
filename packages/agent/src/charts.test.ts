import { chartData, type Node } from "@folijs/core";
import { type DocxPackage, exportDocx, importDocx } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session } from "./index.js";
import { corpus } from "./testing/corpus.js";

const packages = new WeakMap<Session, DocxPackage>();
const open = async (untracked = true) => {
  const { document, package: original } = await corpus("14-charts-smartart");
  const session = openSession(document, { author: "Agent", untracked });
  packages.set(session, original);
  session.read();
  return session;
};
/** The data of the document's `n`th chart (from 1). */
const chartAt = (session: Session, n: number) => {
  const found: Node[] = [];
  session.editor.state.doc.descendants((node) => {
    if (node.type.name === "graphic" && node.attrs.kind === "chart") found.push(node);
  });
  return chartData(found[n - 1] as Node);
};

describe("a chart's data for an agent (45.5)", () => {
  it("read lists each chart's data under its handle, after the body", async () => {
    const session = await open();
    const read = session.read();
    if (!read.ok) throw new Error(read.message);
    expect(read.text).toContain(
      'chart o1, title "Sales by quarter":\ncategories\tSeries 1\tSeries 2\tSeries 3\nCategory 1\t4.3\t2.4\t2\n',
    );
    expect(read.text).toContain(
      'chart o5, title "Stacked area":\ncategories\tSeries 1\tSeries 2\n5/1/2002\t32\t12\n',
    );
    expect(read.text).toContain(
      'chart o6, title "Y-Values" (Word\'s own):\nx\tY-Values\n0.7\t2.7\n',
    );
    expect(read.text).toMatch(
      /chart o8, title "Radar", data not edited: Foli does not draw this kind of chart\n/,
    );
    // object with the handle alone says the same.
    const said = session.object("o4");
    expect(said).toMatchObject({ ok: true });
    expect(said.ok && said.text).toContain(
      'chart o4, title "Sales" (Word\'s own):\ncategories\tSales\n1st Qtr\t8.2\n',
    );
  });

  it("sets a chart's data and title through object, untracked, and they are written", async () => {
    const session = await open();
    const tool = agentTools(session).find((t) => t.name === "object");
    const answer = tool?.run({
      handle: "o1",
      chart: {
        categories: ["North", "South"],
        series: [
          { name: "2023", values: [1, 2] },
          { name: "2024", values: [3, null] },
        ],
        title: "By region",
      },
    });
    expect(answer?.isError).toBeUndefined();
    expect(answer?.text).toContain("Untracked (tell the person: a review will not show it)");
    expect(answer?.text).toContain(
      'chart o1, title "By region":\ncategories\t2023\t2024\nNorth\t1\t3\nSouth\t2\t\n',
    );
    expect(chartAt(session, 1)).toMatchObject({
      categories: ["North", "South"],
      series: [
        { name: "2023", values: [1, 2] },
        { name: "2024", values: [3, null] },
      ],
      title: "By region",
    });
    // A date typed as a date; the title removed alone.
    expect(
      session.object("o5", {
        chart: { categories: ["2024-01-31", "6/1/2002", "7/1/2002", "8/1/2002", "9/1/2002"] },
      }),
    ).toMatchObject({ ok: true });
    expect(chartAt(session, 5)?.categories[0]).toBe("1/31/2024");
    expect(session.object("o3", { chart: { title: null } })).toMatchObject({ ok: true });
    expect(chartAt(session, 3)?.title).toBeNull();
    // Written: read again from the file.
    const back = await importDocx(await exportDocx(session.document(), packages.get(session)));
    const again = openSession(back.document, { author: "Agent" });
    const reread = again.read();
    expect(reread.ok && reread.text).toContain(
      'chart o1, title "By region":\ncategories\t2023\t2024\nNorth\t1\t3\n',
    );
  });

  it("refuses what Word would not take, and untracked edits unless allowed", async () => {
    const tracked = await open(false);
    expect(tracked.object("o1", { chart: { title: "X" } })).toMatchObject({
      ok: false,
      code: "refused",
    });
    const session = await open();
    expect(session.object("o8", { chart: { categories: ["a"] } })).toMatchObject({
      ok: false,
      message: expect.stringContaining(
        "o8's data is not edited: Foli does not draw this kind of chart",
      ),
    });
    // Its title still is.
    expect(session.object("o8", { chart: { title: "Spokes" } })).toMatchObject({ ok: true });
    expect(
      session.object("o4", {
        chart: {
          series: [
            { name: "A", values: [1] },
            { name: "B", values: [2] },
          ],
        },
      }),
    ).toMatchObject({
      ok: false,
      message: expect.stringContaining("a pie chart shows one series"),
    });
    expect(
      session.object("o1", {
        chart: {
          series: [
            { name: "A", values: [1] },
            { name: "a", values: [2] },
          ],
        },
      }),
    ).toMatchObject({
      ok: false,
      message: expect.stringContaining("two series are named"),
    });
    expect(session.object("o1", { chart: { title: " " } })).toMatchObject({
      ok: false,
      code: "invalid",
    });
    expect(session.object("o10", { chart: { title: "X" } })).toMatchObject({
      ok: false,
      message: expect.stringContaining("SmartArt"),
    });
    expect(session.object("o1", { chart: { rows: 1 } as never })).toMatchObject({
      ok: false,
      code: "invalid",
    });
    expect(session.object("o1", { chart: {} })).toMatchObject({ ok: false, code: "invalid" });
    // SmartArt in a tracked session: told it has none, not to allow untracked edits.
    expect((await open(false)).object("o10", { chart: { title: "X" } })).toMatchObject({
      ok: false,
      message: expect.stringContaining("o10 is SmartArt: it takes no chart"),
    });
  });

  it("changes nothing when the data is as given; fewer categories keep the series' first values", async () => {
    const session = await open();
    const now = chartAt(session, 1);
    if (!now) throw new Error("no chart");
    expect(
      session.object("o1", { chart: { categories: now.categories, series: now.series } }),
    ).toMatchObject({ ok: false, message: expect.stringContaining("Nothing was changed") });
    const done = session.object("o1", { chart: { categories: ["a", "b"] } });
    expect(done).toMatchObject({ ok: true });
    expect(chartAt(session, 1)?.series[0]?.values).toEqual([4.3, 2.5]);
    // A scatter's x values as numbers.
    expect(session.object("o6", { chart: { categories: [1, 2, 3] } })).toMatchObject({ ok: true });
    expect(chartAt(session, 6)?.categories).toEqual(["1", "2", "3"]);
  });

  it("read gives a big chart's size only, and object all of it", async () => {
    const session = await open();
    const categories = Array.from({ length: 60 }, (_, i) => `c${i}`);
    const series = Array.from({ length: 12 }, (_, i) => ({
      name: `s${i}`,
      values: categories.map((_, k) => k),
    }));
    expect(session.object("o1", { chart: { categories, series } })).toMatchObject({ ok: true });
    const read = session.read();
    expect(read.ok && read.text).toContain(
      'chart o1, title "Sales by quarter": 12 series × 60 rows: object o1 lists them.',
    );
    const all = session.object("o1");
    expect(all.ok && all.text).toContain("\nc59\t59\t");
    // Fewer series: 50 rows, then how many more.
    expect(session.object("o1", { chart: { series: series.slice(0, 2) } })).toMatchObject({
      ok: true,
    });
    const again = session.read();
    expect(again.ok && again.text).toContain(
      "c49\t49\t49\n… 10 more rows: object o1 lists them all.",
    );
  });
});
