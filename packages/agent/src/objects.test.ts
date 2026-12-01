import { type Node, shapeAdjustNames, trackedChanges } from "@folijs/core";
import { type DocxPackage, exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session } from "./index.js";
import { corpus } from "./testing/corpus.js";

/** Each session's package, to export with. */
const packages = new WeakMap<Session, DocxPackage>();
const open = async (name: string, untracked = false, review = false) => {
  const { document, package: original } = await corpus(name);
  const session = openSession(document, { author: "Agent", untracked, review });
  packages.set(session, original);
  return session;
};
/** The object `o<n>` names in a document read once, in order (deleted ones counted). */
const objectAt = (session: Session, handle: string): Node => {
  const context = session.editor.state;
  let n = 0;
  let found: Node | undefined;
  context.doc.descendants((child) => {
    if (found) return false;
    if (["picture", "shape", "textBox", "graphic", "equation"].includes(child.type.name)) {
      n++;
      if (`o${n}` === handle) found = child;
    }
    return true;
  });
  return found as Node;
};
const docx = (session: Session) => exportDocx(session.document(), packages.get(session));
const xml = async (session: Session) =>
  (await readPackage(await docx(session))).text("/word/document.xml") ?? "";

/** A PNG's signature and IHDR, `width` × `height` pixels. */
function png(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(33);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
  new DataView(bytes.buffer).setUint32(16, width);
  new DataView(bytes.buffer).setUint32(20, height);
  return bytes;
}

describe("object (43.7)", () => {
  it("read names each object, and a text box's text after the body, edited tracked", async () => {
    const session = await open("11-text-box-flyer");
    const read = session.read();
    if (!read.ok) throw new Error(read.message);
    expect(read.text).toContain("[b2] Normal: [text box o1: Programme box]");
    expect(read.text).toContain("[picture o3: Northwind logo, wrapped tight][text box o4");
    expect(read.text).toMatch(/\ntext box o1:\n\[t1\] Normal: Programme\n/);
    const done = session.replaceText("t1", "Programme", "Programme of the day");
    expect(done).toMatchObject({ ok: true });
    expect(session.block("t1")).toMatchObject({
      ok: true,
      block: { text: "Programme of the day", changed: true },
    });
    // The handles of the body's objects and their stories do not mix with the body's blocks.
    expect(session.object("b2")).toMatchObject({ ok: false, code: "invalid" });
    expect(session.object("o99")).toMatchObject({ ok: false, code: "unknown-handle" });
    // A text box takes no comment: its anchoring paragraph does (43.6 review).
    const comment = session.comment("t1", "Why?");
    expect(!comment.ok && comment.message).toMatch(/the paragraph the text box or shape is in/);
  });

  it("says what an object is, given its handle alone", async () => {
    const session = await open("07-picture-report");
    const said = session.object("o1");
    expect(said).toMatchObject({ ok: true });
    if (!said.ok) return;
    expect(said.text).toMatch(/^o1: picture, [\d.]+ × [\d.]+ pt, wrap inline, alt "Bar chart/);
    expect(said.text).toContain("[b2] Normal: The chart below");
  });

  it("refuses what Word cannot track in a session that makes only tracked changes", async () => {
    const session = await open("07-picture-report");
    const before = JSON.stringify(session.document());
    const no = session.object("o1", { width: 100, wrap: "square" });
    expect(no).toMatchObject({ ok: false, code: "refused" });
    if (!no.ok)
      expect(no.message).toMatch(
        /^Word cannot track the size of o1, the wrapping of o1.*--untracked/,
      );
    expect(JSON.stringify(session.document())).toBe(before);
  });

  it("sizes, wraps, places and orders a picture untracked, and says so", async () => {
    const session = await open("07-picture-report", true);
    const was = objectAt(session, "o1");
    const ratio = Number(was.attrs.height) / Number(was.attrs.width);
    const done = session.object("o1", {
      width: 100,
      wrap: "square",
      align: "center",
      movesWithText: false,
      distance: { left: 18 },
      order: "front",
      rotation: 90,
      alt: "Readings rising",
    });
    expect(done).toMatchObject({ ok: true });
    if (!done.ok) return;
    expect(done.untracked).toEqual([
      "the alt text of o1",
      "the size of o1",
      "the rotation of o1",
      "the wrapping of o1",
      "the position of o1",
      "the distance from text of o1",
      "the order of o1",
    ]);
    expect(done.text).toMatch(/^o1: picture, 100 × [\d.]+ pt, wrap square, fixed on the page/);
    const now = objectAt(session, "o1");
    expect(now.attrs.width).toBe(1_270_000);
    expect(Number(now.attrs.height)).toBe(Math.round(100 * ratio * 12_700));
    expect(now.attrs.rotation).toBe(5_400_000);
    expect(now.attrs.alt).toBe("Readings rising");
    expect(now.attrs.float).toMatchObject({
      wrap: "square",
      horizontal: { relativeTo: "margin", align: "center" },
      vertical: { relativeTo: "page" },
      distance: { left: 228_600 },
    });
    expect(trackedChanges(session.editor.state.doc)).toEqual([]);
    // Word's file: the anchor with what was set.
    const out = await xml(session);
    expect(out).toMatch(/<wp:anchor[^>]*distL="114300"/);
    expect(out).toContain('descr="Readings rising"');
    expect(out).toContain('rot="5400000"');
  });

  it("a floating option on an object in line asks for a wrap first; all or nothing", async () => {
    const session = await open("07-picture-report", true);
    const before = JSON.stringify(session.document());
    const no = session.object("o1", { width: 50, align: "center" });
    expect(no).toMatchObject({ ok: false, code: "invalid" });
    if (!no.ok) expect(no.message).toMatch(/in line with text: give it a wrap/);
    expect(JSON.stringify(session.document())).toBe(before);
    expect(session.object("o1", { fill: "FF0000" })).toMatchObject({
      ok: false,
      message: "o1 is a picture: it takes no fill.",
    });
    expect(session.object("o1", { crop: { left: 120 } })).toMatchObject({ ok: false });
  });

  it("crops a picture", async () => {
    const session = await open("07-picture-report", true);
    const done = session.object("o2", { crop: { left: 10, right: 10 } });
    expect(done).toMatchObject({ ok: true, untracked: ["the crop of o2"] });
    expect(objectAt(session, "o2").attrs.crop).toEqual({ left: 10_000, right: 10_000 });
    expect(await xml(session)).toMatch(/<a:srcRect l="10000" r="10000"\/>/);
  });

  it("gives a shape a look, adjusts it and adds text to one without", async () => {
    const session = await open("12-shapes-poster", true);
    const read = session.read();
    if (!read.ok) throw new Error(read.message);
    // The first shape with no text of its own.
    let handle = "";
    let n = 0;
    session.editor.state.doc.descendants((child) => {
      if (handle) return false;
      if (["picture", "shape", "textBox", "graphic", "equation"].includes(child.type.name)) {
        n++;
        if (child.type.name === "shape" && !child.attrs.story && child.attrs.geometry === "rect")
          handle = `o${n}`;
      }
      return true;
    });
    expect(handle).not.toBe("");
    const done = session.object(handle, {
      fill: "4472c4",
      outline: { color: "1F3864", width: 2, dash: "dash" },
      gradient: { variation: "light", angle: 90 },
      shadow: { direction: 45 },
      addText: "Open",
    });
    expect(done).toMatchObject({ ok: true });
    if (!done.ok) return;
    expect(done.untracked).toEqual([`the look of ${handle}`, `the text box of ${handle}`]);
    const shape = objectAt(session, handle);
    expect(shape.attrs).toMatchObject({
      fill: "4472C4",
      outline: { color: "1F3864", width: 25_400, dash: "dash" },
      gradient: { angle: 5_400_000 },
      shadow: { color: "000000", distance: 38_100, direction: 2_700_000 },
    });
    // The text a tracked insertion in the shape's new story, read after the body.
    const again = session.read();
    if (!again.ok) throw new Error(again.message);
    expect(again.text).toMatch(
      new RegExp(`\\nshape ${handle}:\\n\\[t\\d+\\] [^:]+, changed: Open`),
    );
    expect(session.object(handle, { addText: "Again" })).toMatchObject({ ok: false });
    expect(session.object(handle, { fill: null, gradient: { variation: "dark" } })).toMatchObject({
      ok: false,
      message: /give fill too/,
    });
    // A shape whose preset has the handle `adj` (a rectangle has none).
    let rounded = "";
    n = 0;
    session.editor.state.doc.descendants((child) => {
      if (["picture", "shape", "textBox", "graphic", "equation"].includes(child.type.name)) {
        n++;
        if (!rounded && shapeAdjustNames(child).includes("adj")) rounded = `o${n}`;
      }
      return true;
    });
    expect(session.object(rounded, { adjust: { adj: 20000 } })).toMatchObject({ ok: true });
    expect(objectAt(session, rounded).attrs.adjust).toMatchObject({ adj: 20_000 });
  });

  it("deletes an object as a tracked deletion, which rejecting takes back", async () => {
    const session = await open("13-equations", false, true);
    session.read();
    const done = session.object("o11", { delete: true });
    expect(done).toMatchObject({ ok: true });
    if (done.ok)
      expect(done.text).toBe(
        "Deleted o11, as a tracked deletion.\n[b12] Normal, changed: The sides of a right triangle give , as Pythagoras showed.",
      );
    expect(session.object("o11")).toMatchObject({ ok: false, code: "gone" });
    // Word's form of a tracked equation (43.4): each run's content and structure marked.
    expect(await xml(session)).toMatch(
      /<m:oMath>(?:(?!<\/m:oMath>).)*<w:del [^>]*w:author="Agent"/s,
    );
    expect(session.rejectChanges("all")).toMatchObject({ ok: true });
    expect((session.read() as { text: string }).text).toContain("give [equation o11: a2+b2=c2]");
  });

  it("changes a picture as a tracked deletion and insertion, its width and layout kept", async () => {
    const session = await open("11-text-box-flyer");
    session.read();
    const old = objectAt(session, "o3");
    const done = session.object("o3", { picture: { data: png(200, 100) } });
    expect(done).toMatchObject({ ok: true });
    if (!done.ok) return;
    expect(done.text).toMatch(/^Changed the picture of o3, as a tracked deletion and insertion\./);
    expect(done.text).toMatch(/\[picture o6: Northwind logo, wrapped tight\]/);
    let made = old;
    session.editor.state.doc.descendants((child) => {
      if (child.marks.some((m) => m.type.name === "insertion")) made = child;
    });
    expect(made.attrs.width).toBe(old.attrs.width);
    expect(made.attrs.height).toBe(Math.round(Number(old.attrs.width) / 2));
    expect(made.attrs.float).toEqual(old.attrs.float);
    expect(made.marks.map((m) => m.type.name)).toContain("insertion");
    const again = (await importDocx(await docx(session))).document;
    const kinds = new Set(
      trackedChanges(openSession(again, { author: "B" }).editor.state.doc).map((c) => c.kind),
    );
    expect(kinds).toEqual(new Set(["deletion", "insertion"]));
  });

  it("reads no note as a text box, and refuses what Word could not open (review)", async () => {
    const report = await open("04-board-report");
    const read = report.read();
    if (!read.ok) throw new Error(read.message);
    expect(read.text).not.toMatch(/\n(text box|shape) o\d+:/);

    const session = await open("12-shapes-poster", true);
    session.read();
    let folded = "";
    let n = 0;
    session.editor.state.doc.descendants((child) => {
      if (["picture", "shape", "textBox", "graphic", "equation"].includes(child.type.name)) {
        n++;
        if (!folded && child.attrs.geometry === "rect") folded = `o${n}`;
      }
      return true;
    });
    expect(session.object(folded, { adjust: { adj1: 5 } })).toMatchObject({
      ok: false,
      message: `${folded} (rect) has no adjust value "adj1": it takes none.`,
    });
    // Keys of the prototype are not options.
    expect(session.object(folded, { toString: 1 } as never)).toMatchObject({
      ok: false,
      message: "object has no toString.",
    });
    expect(session.object(folded, JSON.parse('{"__proto__": 1}'))).toMatchObject({ ok: false });
    expect(session.object(folded, { height: 1584 })).toMatchObject({
      ok: false,
      message: expect.stringMatching(/each side from 0.1 to 1584 pt/),
    });
    expect(session.object(folded, { adjust: { adj: 1e15 } })).toMatchObject({ ok: false });

    const pictures = await open("07-picture-report", true);
    pictures.read();
    expect(pictures.object("o2", { crop: { left: 60, right: 60 } })).toMatchObject({
      ok: false,
      message: expect.stringMatching(/^crop would leave nothing/),
    });
    expect(pictures.object("o1", { alt: "x".repeat(5000) })).toMatchObject({ ok: true });
    const said = pictures.object("o1");
    expect(said.ok && said.text.split("\n")[0]?.length).toBeLessThan(200);
  });

  it("changes a picture to a very tall image, fitted, keeping the drawing read", async () => {
    const session = await open("07-picture-report");
    session.read();
    const old = objectAt(session, "o1");
    expect(session.object("o1", { picture: { data: png(1, 100_000) } })).toMatchObject({
      ok: true,
    });
    let made = old;
    session.editor.state.doc.descendants((child) => {
      if (child.marks.some((m) => m.type.name === "insertion")) made = child;
    });
    expect(made.attrs.height).toBe(1584 * 12_700);
    expect(made.attrs.ext).toBe(old.attrs.ext);
    const saved = await readPackage(await docx(session));
    expect(saved.text("/word/_rels/document.xml.rels")).toContain("foli-image");
  });

  it("sets a chart's alt text, through the tool", async () => {
    const session = await open("14-charts-smartart", true);
    session.read();
    const tool = agentTools(session).find((t) => t.name === "object");
    const answer = tool?.run({ handle: "o2", alt: "Sales by region" });
    expect(answer?.isError).toBeUndefined();
    expect(answer?.text).toContain(
      "[chart o1: Column chart of three series over four categories] [chart o2: Sales by region]",
    );
    expect(answer?.text).toContain("Untracked (tell the person: a review will not show it)");
    expect(await xml(session)).toContain('descr="Sales by region"');
  });
});
