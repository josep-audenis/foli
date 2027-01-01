/** A protected document (56.7): refused, or edited as its protection allows, whole or not at all. */
import {
  type FoliDocument,
  type ProtectionKind,
  trackedChanges,
  unprotectDocument,
} from "@folijs/core";
import { PROTECTION, protectionEntry } from "@folijs/core/internal";
import { describe, expect, it } from "vitest";
import { AGENT_TOOLS, agentTools, openSession, PROTECTED } from "./index.js";
import { corpus } from "./testing/corpus.js";

const load = async (kind: ProtectionKind | null, name = "03-offer-letter-template") => {
  const { document } = await corpus(name);
  const controls = {
    ...document.controls,
    ...(kind ? { [PROTECTION]: protectionEntry(kind, null, false) } : {}),
  };
  return { ...document, controls } as FoliDocument;
};
const open = async (kind: ProtectionKind | null, more: object = {}) => {
  const session = openSession(await load(kind), { author: "Agent", ...more });
  const read = session.read({ headers: true });
  if (!read.ok) throw new Error(read.message);
  const handle = read.blocks.find((b) => b.kind === "paragraph" && b.text.length > 20)?.handle;
  return { session, handle: handle as string, before: JSON.stringify(session.document()) };
};

describe("a protected document", () => {
  it("is read, and nothing is changed in a read-only one", async () => {
    const { session, handle, before } = await open("readOnly", { untracked: true, review: true });
    expect(session.protection).toBe("readOnly");
    const refused = { ok: false, code: "refused", message: PROTECTED.readOnly };
    expect(session.insertAfter(handle, ["New"])).toEqual(refused);
    expect(session.deleteBlock(handle)).toEqual(refused);
    expect(session.comment(handle, "Why?")).toEqual(refused);
    expect(session.fillControl("position", "Data Engineer")).toEqual(refused);
    expect(session.pageSetup(handle, { pageColor: "FF0000" })).toEqual(refused);
    expect(session.acceptChanges("all")).toEqual(refused);
    // Past the session's own operations too: core holds it.
    session.editor.commands.insertText("x");
    expect(JSON.stringify(session.document())).toBe(before);
    expect(session.controls().length).toBeGreaterThan(0);
  });

  it("takes comments where it lets comments be added", async () => {
    const { session, handle } = await open("comments");
    expect(session.comment(handle, "Why?").ok).toBe(true);
    expect(session.comments()).toMatchObject({ comments: [{ author: "Agent" }] });
    expect(session.deleteBlock(handle)).toMatchObject({ ok: false, message: PROTECTED.comments });
  });

  it("fills a form's controls and nothing else", async () => {
    const { session, handle } = await open("forms");
    expect(session.fillControl("position", "Data Engineer").ok).toBe(true);
    expect(session.controls().find((c) => c.name === "position")?.value).toBe("Data Engineer");
    const before = JSON.stringify(session.document());
    expect(session.insertAfter(handle, ["New"])).toMatchObject({ ok: false, code: "refused" });
    expect(session.setControlProperties("position", { title: "Job" })).toMatchObject({
      ok: false,
      message: PROTECTED.forms,
    });
    expect(JSON.stringify(session.document())).toBe(before);
  });

  it("edits with tracked changes only, and decides none", async () => {
    const { session, handle } = await open("trackedChanges", { review: true, untracked: true });
    expect(session.insertAfter(handle, ["New"]).ok).toBe(true);
    const made = trackedChanges(session.editor.state.doc).length;
    expect(made).toBeGreaterThan(0);
    expect(session.acceptChanges("all")).toMatchObject({ message: PROTECTED.trackedChanges });
    expect(session.changes()).toMatchObject({ ok: true });
    // What cannot be tracked is let through by Word as well.
    expect(session.pageSetup(handle, { pageColor: "FF0000" }).ok).toBe(true);
    expect(trackedChanges(session.editor.state.doc)).toHaveLength(made);
  });

  it("is edited again when a person stops the protection", async () => {
    const { session, handle } = await open("readOnly");
    expect(await unprotectDocument(session.editor)).toBe("stopped");
    expect(session.protection).toBeNull();
    expect(session.insertAfter(handle, ["New"]).ok).toBe(true);
  });

  it("lets an object be read, and tells a control's lock from the protection", async () => {
    const doc = async (kind: ProtectionKind) => {
      const { document } = await corpus("07-picture-report");
      const lock = { lock: { kind: "text", lock: "contentLocked" } } as const;
      const first = {
        type: "paragraph",
        content: [
          { type: "text", text: "Lock " },
          { type: "controlStart", attrs: { id: "lock" } },
          { type: "text", text: "fixed" },
          { type: "controlEnd", attrs: { id: "lock" } },
        ],
      };
      return {
        ...document,
        content: { ...document.content, content: [first, ...(document.content.content ?? [])] },
        controls: { ...lock, [PROTECTION]: protectionEntry(kind, null, false) },
      } as FoliDocument;
    };
    const closed = openSession(await doc("readOnly"), { author: "Agent" });
    closed.read();
    expect(closed.object("o1").ok).toBe(true);
    expect(closed.object("o1", { alt: "x" })).toMatchObject({ message: PROTECTED.readOnly });
    for (const kind of ["readOnly", "comments", "forms"] as const) {
      const session = openSession(await doc(kind), { author: "Agent" });
      session.read();
      // The tool, and code mode, ask with a change that has nothing in it.
      const tool = agentTools(session).find((t) => t.name === "object");
      expect(tool?.run({ handle: "o1" }).isError, kind).toBeUndefined();
      expect(tool?.run({ handle: "o1", alt: "x" }), kind).toMatchObject({
        isError: true,
        text: expect.stringContaining(PROTECTED[kind]),
      });
      const method = AGENT_TOOLS.find((t) => t.name === "object")?.methods[0];
      expect(method?.call(session, ["o1"]), kind).toHaveProperty("text");
      expect(() => method?.call(session, ["o1", { alt: "x" }]), kind).toThrow();
    }
    const tracked = openSession(await doc("trackedChanges"), { author: "Agent" });
    tracked.read();
    expect(tracked.formatText("b1", { bold: true })).toMatchObject({
      ok: true,
      text: expect.stringContaining("in a locked content control"),
    });
  });
});
