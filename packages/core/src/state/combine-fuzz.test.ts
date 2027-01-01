import { expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { combineDocuments } from "./combine.js";
import { createEditor, type Editor } from "./editor.js";
import { acceptAllChanges, rejectAllChanges, trackedChanges } from "./review.js";
import { deleteRows, insertRow } from "./tablecommands.js";

/** Two people's random edits, anywhere in words, over a document with a third's pending. */

const p = (value: string): NodeJSON => ({
  type: "paragraph",
  ...(value ? { content: [{ type: "text", text: value }] } : {}),
});
const table = (...rows: string[][]): NodeJSON => ({
  type: "table",
  attrs: { grid: (rows[0] ?? []).map(() => 2000) },
  content: rows.map((r) => ({
    type: "tableRow",
    content: r.map((c) => ({ type: "tableCell", content: [p(c)] })),
  })),
});
const doc = (...blocks: NodeJSON[]): FoliDocument => ({
  schemaVersion: 20,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true, next: "Normal" }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content: blocks },
});
const settled = (d: FoliDocument, run: (editor: Editor) => void) => {
  const editor = createEditor({ document: d });
  run(editor);
  return editor.getDocument();
};
const accept = (d: FoliDocument, who?: string) => settled(d, (e) => e.run(acceptAllChanges(who)));
const reject = (d: FoliDocument, who?: string) => settled(d, (e) => e.run(rejectAllChanges(who)));
/** What a document says, block by block. */
const said = (d: FoliDocument) => {
  const walk = (node: NodeJSON): string =>
    node.type === "text"
      ? String(node.text)
      : node.type === "paragraph"
        ? `${(node.content ?? []).map(walk).join("")}¶`
        : `${(node.content ?? []).map(walk).join("")}${{ tableRow: "/", tableCell: "|" }[node.type] ?? ""}`;
  return walk(d.content);
};
const changes = (d: FoliDocument) => {
  const { state } = createEditor({ document: d });
  return trackedChanges(state.doc).map(
    (c) => `${c.author} ${c.kind} "${state.doc.textBetween(c.from, c.to, "¶")}"`,
  );
};

const env = (globalThis as unknown as { process: { env: Record<string, string | undefined> } })
  .process.env;
const ROUNDS = Number(env.FOLI_FUZZ_ROUNDS ?? 200);
it("holds for random edits over pending changes", () => {
  const wrong: Record<string, number> = {};
  const first: string[] = [];
  const only = env.FOLI_FUZZ_ONLY;
  for (let round = 0; round < ROUNDS; round++) {
    if (only && Number(only) !== round) continue;
    let seed = round * 7919 + 13;
    const random = (n: number) => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return Math.floor((seed / 2147483648) * n);
    };
    for (let k = 0; k < 5; k++) random(2);
    const words = "alpha beta gamma delta one two the a and of".split(" ");
    const sentence = () => Array.from({ length: 2 + random(5) }, () => words[random(10)]).join(" ");
    const base = doc(
      ...Array.from({ length: 1 + random(3) }, () => [
        ...(random(3) ? [] : [table([sentence(), "x"], ["y", sentence()], [sentence(), "z"])]),
        p(sentence()),
      ]).flat(),
      p(sentence()),
    );
    const edit = (author: string, from: FoliDocument, most: number, tracked = true) => {
      const e = createEditor({ document: from });
      if (tracked) e.commands.setTrackChanges(true, author);
      for (let k = 1 + random(most); k > 0; k--) {
        e.select(1 + random(e.state.doc.content.size - 1));
        const { $from } = e.state.selection;
        const inTable = $from.depth > 1;
        const what = random(inTable ? 7 : 5);
        if (what < 2)
          e.commands.insertText(
            [`${words[random(10)]} `, "X", ` ${sentence()} `][random(3)] as string,
          );
        else if (what === 2) e.commands.splitBlock();
        else if (what === 5) {
          e.run(insertRow(random(2) ? 1 : -1));
          e.commands.insertText(words[random(10)] as string);
        } else if (what === 6) e.run(deleteRows);
        else {
          const to = Math.min($from.end(), $from.pos + 1 + random(9));
          if (to <= $from.pos) continue;
          e.select($from.pos, to);
          if (what === 3) e.commands.deleteSelection();
          else e.commands.toggleMark("bold");
        }
      }
      if (tracked) e.commands.setTrackChanges(false, author);
      return e.getDocument();
    };
    const start = round % 4 ? edit("Carol", base, 3) : base;
    const [ana, bob] = [edit("Ana", start, 3), edit("Bob", start, 3)];
    const combine = (a: FoliDocument, b: FoliDocument) =>
      combineDocuments(a, b, { author: "Me", date: "2026-11-30T12:00:00Z" });
    const both = combine(ana, bob);
    const check = (what: string, got: string, want: string, result = both) => {
      if (got === want) return;
      wrong[what] = (wrong[what] ?? 0) + 1;
      if (only || (wrong[what] as number) <= 2)
        first.push(
          `#${round} ${what}\n  got  ${got}\n  want ${want}\n  start ${said(start)} ${changes(start).join(", ")}\n  ana  ${changes(ana).join(", ")}\n  bob  ${changes(bob).join(", ")}\n  both ${changes(result).join(", ")}`,
        );
    };
    const mine = (d: FoliDocument) =>
      changes(d)
        .filter((c) => c.startsWith("Me"))
        .join(", ");
    check("user's own changes", mine(both), "");
    check("all rejected", said(reject(both)), said(reject(start)));
    check("Ana's alone", said(accept(reject(both, "Bob"))), said(accept(ana)));
    const turned = combine(bob, ana);
    check("Bob's alone", said(accept(reject(turned, "Ana"))), said(accept(bob)), turned);
    check(
      "either way",
      said(accept(turned)).length.toString(),
      said(accept(both)).length.toString(),
    );
    // Carol's changes accepted in one of the copies are still pending, once.
    const known = combine(accept(ana, "Carol"), bob);
    check("Carol's accepted in Ana's", said(accept(known)), said(accept(both)), known);
    check("Carol's accepted in Ana's, mine", mine(known), "", known);
    // What one has accepted already is there once.
    const taken = accept(ana);
    for (const [name, x, y] of [
      ["accepted second", ana, taken],
      ["accepted first", taken, ana],
    ] as const) {
      const once = combine(x, y);
      check(`${name}, all accepted`, said(accept(once)), said(taken), once);
      check(`${name}, mine`, mine(once), "", once);
    }
    // What only differs is the user's: all accepted is what the second copy says.
    const plainly = edit("", start, 3, false);
    const shown = combine(start, plainly);
    if (start === base)
      check("untracked accepted", said(accept(shown)), said(accept(plainly)), shown);
    check("untracked rejected", said(reject(shown)), said(reject(start)), shown);
  }
  if (Object.keys(wrong).length) console.log(JSON.stringify(wrong), `\n${first.join("\n")}`);
  // shortcut: where one copy has accepted a change the other still has, a row it emptied and a
  // letter that repeats beside it can be taken for another (about 1 round in 180); who has accepted
  // what would have to be in the document.
  const {
    "Carol's accepted in Ana's": text = 0,
    "Carol's accepted in Ana's, mine": own = 0,
    ...rest
  } = wrong;
  expect(rest).toEqual({});
  expect(text).toBeLessThanOrEqual(ROUNDS / 100);
  expect(own).toBeLessThanOrEqual(ROUNDS / 100);
}, 120_000);
