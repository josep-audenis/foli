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
      'chart o1, title "Sales by quarter":\n\tSeries 1\tSeries 2\tSeries 3\nCategory 1\t4.3\t2.4\t2\n',
    );
    expect(read.text).toContain(
      'chart o5, title "Stacked area":\n\tSeries 1\tSeries 2\n5/1/2002\t32\t12\n',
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
      'chart o4, title "Sales" (Word\'s own):\n\tSales\n1st Qtr\t8.2\n',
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
      'chart o1, title "By region":\n\t2023\t2024\nNorth\t1\t3\nSouth\t2\t\n',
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
      'chart o1, title "By region":\n\t2023\t2024\nNorth\t1\t3\n',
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
  });
});
