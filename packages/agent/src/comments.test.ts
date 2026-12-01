import { readFileSync } from "node:fs";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession } from "./index.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const open = async (author = "Agent", review = false) => {
  const { document, package: pkg } = await importDocx(
    new Uint8Array(readFileSync(new URL("02-services-agreement-redlined.docx", CORPUS))),
  );
  return { session: openSession(document, { author, review }), pkg };
};

describe("comment list, reply, edit, resolve, reopen, delete (43.6)", () => {
  it("lists the threads with their authors, dates, where they are and whether resolved", async () => {
    const { session } = await open();
    const listed = session.comments();
    expect(listed.ok && listed.text.split("\n")).toEqual([
      '[1] Alice Martin (2026-11-09), on [b10] "forty-five (45) days": Our standard terms are 45 days; 30 days does not work with our billing cycle.',
      "  [2] reply, Bob Chen (2026-11-09): We can accept 45 days if the late-payment suspension right is removed.",
      '[5] resolved, Bob Chen (2026-11-09), on [b12] "Fee schedule": Please confirm the amounts are exclusive of VAT.',
      "  [6] reply, Alice Martin (2026-11-09): Confirmed: all amounts exclude VAT.",
    ]);
    expect(listed.ok && listed.comments[1]).toMatchObject({
      id: 2,
      parent: 1,
      resolved: false,
      block: "b10",
    });
  });

  it("replies, resolves and reopens anyone's thread, and saves them as Word's comments", async () => {
    const { session, pkg } = await open();
    const replied = session.replyToComment(2, "Agreed: 45 days.");
    expect(replied.ok && replied.text).toMatch(/^Replied to comment 2 as comment 7\./);
    expect(replied.ok && replied.comment).toBe(7);
    expect(session.resolveComment(1)).toMatchObject({ ok: true });
    expect(session.resolveComment(5, false)).toMatchObject({ ok: true });
    const lines = (session.comments() as { text: string }).text.split("\n");
    expect(lines[0]).toMatch(/^\[1\] resolved, Alice Martin/);
    expect(lines[2]).toMatch(/^ {2}\[7\] reply, Agent \(\d{4}-\d\d-\d\d\): Agreed: 45 days\.$/);
    expect(lines[3]).toMatch(/^\[5\] Bob Chen/);
    const out = await readPackage(await exportDocx(session.document(), pkg));
    expect(out.text("/word/comments.xml")).toContain("Agreed: 45 days.");
    expect(out.text("/word/commentsExtended.xml")).toMatch(/w15:done="1"/);
  });

  it("edits and deletes its own comments; another's only in a session that reviews", async () => {
    const { session } = await open();
    session.read();
    const made = session.comment("b12", "Check the VAT rate.");
    const id = made.ok ? made.comment : -1;
    expect(session.editComment(id, "Check the VAT rate (20%).")).toMatchObject({ ok: true });
    const others = session.editComment(1, "Mine now");
    expect(!others.ok && others.message).toMatch(
      /Comment 1 is Alice Martin's: this session edits only its own comments \(a session that reviews changes, the server's --review, edits and deletes others'\)\. Reply to it instead/,
    );
    expect(session.deleteComment(5)).toMatchObject({ ok: false, code: "refused" });
    const deleted = session.deleteComment(id);
    expect(deleted.ok && deleted.text).toMatch(/^Comment \d+ deleted, with its replies\.\n\[b12\]/);
    expect(session.comments().ok && session.comments()).toMatchObject({
      comments: expect.not.arrayContaining([expect.objectContaining({ id })]),
    });
    const reviewer = (await open("Agent", true)).session;
    expect(reviewer.editComment(1, "Edited by review")).toMatchObject({ ok: true });
    expect(reviewer.deleteComment(5)).toMatchObject({ ok: true });
    // Its own comment, but another's reply with it: refused unless reviewing (43.6 review).
    const alice = (await open("Alice Martin")).session;
    const thread = alice.deleteComment(1);
    expect(!thread.ok && thread.message).toMatch(
      /Comment 1's thread holds Bob Chen's reply \[2\][\s\S]*resolve the thread/,
    );
    expect((alice.comments() as { text: string }).text).toMatch(/\[2\] reply, Bob Chen/);
    expect(alice.deleteComment(6)).toMatchObject({ ok: true });
    expect((reviewer.comments() as { text: string }).text).not.toMatch(/\[[56]\]/);
    for (const [result, why] of [
      [session.replyToComment(99, "x"), /There is no comment 99/],
      [session.resolveComment(1.5), /named by its id/],
      [session.replyToComment(1, "  "), /needs its text/],
    ] as const)
      expect(!result.ok && result.message).toMatch(why);
  });

  it("takes every action through the tool, add by default", async () => {
    const { session } = await open();
    const tool = agentTools(session).find((t) => t.name === "comment");
    expect(tool?.run({ action: "list" }).text).toMatch(/^\[1\] Alice Martin/);
    expect(tool?.run({ handle: "b1", text: "Why?" }).isError).toBeUndefined();
    expect(tool?.run({ action: "reply", id: 1, text: "Fine." }).text).toMatch(/Replied/);
    expect(tool?.run({ action: "resolve", id: 1 }).text).toMatch(/resolved/);
    expect(tool?.run({ action: "reopen", id: 1 }).text).toMatch(/reopened/);
    expect(tool?.run({ action: "edit", id: 1 })).toMatchObject({ isError: true });
    expect(tool?.run({ action: "delete" })).toEqual({ text: "delete needs id.", isError: true });
    expect(tool?.run({ action: "add", text: "x" })).toMatchObject({ isError: true });
    expect(tool?.run({ action: "delete", id: 2 }).text).toMatch(/Bob Chen's/);
  });
});
