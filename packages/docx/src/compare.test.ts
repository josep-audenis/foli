// Compare (42.13) on the corpus: pairs of its documents and random edits of them. Accepting all
// gives the revised body, rejecting all the original's (but for what compare does not restore,
// limitations.md); the result validates and saves as .docx. FOLI_COMPARE_ALL=1 runs every pair
// (15 × 15) and 250 random cases; by default a ring of pairs and 40 cases.
import { readdirSync, readFileSync } from "node:fs";
import {
  acceptAllChanges,
  combineDocuments,
  compareDocuments,
  createDocument,
  createEditor,
  type FoliDocument,
  type NodeJSON,
  parseDocument,
  rejectAllChanges,
} from "@folijs/core";
import { beforeAll, describe, expect, it } from "vitest";
import type { DocxImport } from "./import/index.js";
import { exportDocx, importDocx } from "./index.js";

const ALL = !!process.env.FOLI_COMPARE_ALL;
const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const NAMES = readdirSync(CORPUS).filter((n) => n.endsWith(".docx"));
const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "commentReference",
  "controlStart",
  "controlEnd",
]);

/** What has table properties: the comparison takes the revised document's (limitations.md). */
const TABLE = /^table(Row|Cell)?$/;

const compare = (a: FoliDocument, b: FoliDocument) =>
  compareDocuments(a, b, {
    author: "Compare",
    date: "2026-11-30T12:00:00Z",
    // The original's comments, kept beside the revised one's, are in neither body.
    settings: { comments: false },
  });
const settled = (d: FoliDocument, accept: boolean) => {
  const editor = createEditor({ document: d });
  editor.run(accept ? acceptAllChanges() : rejectAllChanges());
  return editor.getDocument();
};
const resolved = (d: FoliDocument, accept: boolean) => settled(d, accept).content;
const wordsOf = (node: NodeJSON | undefined): string =>
  node ? (node.text ?? (node.content ?? []).map(wordsOf).join("")) : "";

/**
 * A body as compared: kept ids and verbatim XML (`attributes`, `ext`, `runExt`) aside, and a
 * placeholder's run (accepting a control inserted whole makes it again: its style only); with
 * `restored` false, also what rejecting does not bring back (section breaks, the paragraph mark's
 * formatting, markers and block controls, numbering the revised document lacks, the keys of the original's notes and
 * pictures kept under their own, a table's properties), adjacent text merged again.
 */
function normal(node: NodeJSON, restored: boolean): NodeJSON {
  const attrs = !restored && TABLE.test(node.type) ? {} : { ...node.attrs };
  delete attrs.attributes;
  delete attrs.ext;
  if (!restored) {
    delete attrs.section;
    delete attrs.markFormat;
    delete attrs.numbering;
    delete attrs.controls;
    delete attrs.story;
    delete attrs.resource;
  }
  const placeholder = node.marks?.some(
    (m) => m.type === "characterStyle" && m.attrs?.id === "PlaceholderText",
  );
  const marks = node.marks?.filter(
    (m) => m.type !== "runExt" && !(placeholder && m.type === "lang"),
  );
  const content: NodeJSON[] = [];
  for (const child of node.content ?? []) {
    if (!restored && MARKERS.has(child.type)) continue;
    const next = normal(child, restored);
    const last = content[content.length - 1];
    if (
      last?.type === "text" &&
      next.type === "text" &&
      JSON.stringify(last.marks) === JSON.stringify(next.marks)
    )
      last.text = `${last.text}${next.text}`;
    else content.push(next);
  }
  const out: NodeJSON = { ...node };
  delete out.attrs;
  delete out.marks;
  if (Object.keys(attrs).length) out.attrs = attrs;
  if (marks?.length) out.marks = marks;
  if (node.content) out.content = content;
  return out;
}
/** Where `x` first differs from `y`, or "". */
function differs(x: unknown, y: unknown, path = ""): string {
  if (JSON.stringify(x) === JSON.stringify(y)) return "";
  if (x && y && typeof x === "object" && typeof y === "object")
    for (const k of new Set([...Object.keys(x), ...Object.keys(y)])) {
      const at = differs(
        (x as Record<string, unknown>)[k],
        (y as Record<string, unknown>)[k],
        `${path}.${k}`,
      );
      if (at) return at;
    }
  return `${path}: ${JSON.stringify(x)?.slice(0, 120)} for ${JSON.stringify(y)?.slice(0, 120)}`;
}

/** What is wrong with comparing `a` with `b`, if anything. */
function check(a: FoliDocument, b: FoliDocument): string[] {
  const result = compare(a, b);
  parseDocument(JSON.parse(JSON.stringify(result)));
  const accepted = differs(normal(resolved(result, true), true), normal(resolved(b, true), true));
  const rejected = differs(
    normal(resolved(result, false), false),
    normal(resolved(a, true), false),
  );
  // Its headers, notes and boxes: the revised document's, and the original's words in its headers.
  const stories: string[] = [];
  const after = settled(result, true).stories ?? {};
  for (const [id, story] of Object.entries(settled(b, true).stories ?? {})) {
    const at = differs(after[id] && normal(after[id].content, true), normal(story.content, true));
    if (at) stories.push(`accept ${id} ${at}`);
  }
  const before = settled(result, false).stories ?? {};
  for (const side of ["headers", "footers"] as const) {
    const [ours, theirs] = [a.section[side]?.default, result.section[side]?.default];
    // Where each has one section, the two are in one place.
    if (!ours || !theirs || JSON.stringify([a.content, b.content]).includes('"section":{'))
      continue;
    const words = wordsOf(settled(a, true).stories?.[ours]?.content);
    if (wordsOf(before[theirs]?.content) !== words) stories.push(`reject ${side}`);
  }
  return [
    ...stories,
    ...(accepted ? [`accept ${accepted}`] : []),
    ...(rejected ? [`reject ${rejected}`] : []),
  ];
}

let docs: [string, FoliDocument, DocxImport | null][] = [];
beforeAll(async () => {
  docs = [["empty", createDocument(), null]];
  for (const name of NAMES) {
    const imported = await importDocx(new Uint8Array(readFileSync(new URL(name, CORPUS))));
    docs.push([name.slice(0, 2), imported.document, imported]);
  }
});

describe("compareDocuments on the corpus", () => {
  it("compares pairs of its documents: accepting gives the revised, rejecting the original", () => {
    const failures: string[] = [];
    docs.forEach(([an, a], i) => {
      docs.forEach(([bn, b], j) => {
        // The ring: each with the next two and with the empty document, both ways.
        const ring = (j - i + docs.length) % docs.length;
        if (!ALL && ring !== 1 && ring !== 2 && i !== 0 && j !== 0) return;
        for (const what of check(a, b)) failures.push(`${an} -> ${bn}: ${what}`);
      });
    });
    expect(failures).toEqual([]);
  }, 300_000);

  it("compares random edits of its documents, and saves the comparison as .docx", async () => {
    const random = rng(407);
    const failures: string[] = [];
    for (let n = 0; n < (ALL ? 250 : 40); n++) {
      const k = 1 + Math.floor(random() * (docs.length - 1));
      const [name, document, imported] = docs[k] as [string, FoliDocument, DocxImport];
      const editor = createEditor({ document });
      editor.run(acceptAllChanges());
      const original = editor.getDocument();
      const styles = original.styles.filter((s) => s.type === "paragraph").map((s) => s.id);
      const json = structuredClone(original);
      const done: string[] = [];
      for (let e = 1 + Math.floor(random() * 6); e > 0; e--)
        done.push(edit(json.content, random, styles));
      let revised: FoliDocument;
      try {
        revised = parseDocument(json);
      } catch {
        continue; // an edit Word's rules refuse (a table after a table): not a case
      }
      try {
        for (const what of check(original, revised))
          failures.push(`#${n} ${name} [${done}]: ${what}`);
        await importDocx(await exportDocx(compare(original, revised), imported.package));
      } catch (error) {
        failures.push(`#${n} ${name} [${done}]: ${(error as Error).message.slice(0, 200)}`);
      }
    }
    expect(failures).toEqual([]);
  }, 600_000);

  it("combines two people's random edits of its documents, and saves them as .docx", async () => {
    const random = rng(563);
    const failures: string[] = [];
    for (let n = 0; n < (ALL ? 250 : 40); n++) {
      const k = 1 + Math.floor(random() * (docs.length - 1));
      const [name, document, imported] = docs[k] as [string, FoliDocument, DocxImport];
      const original = settled(document, true);
      const styles = original.styles.filter((s) => s.type === "paragraph").map((s) => s.id);
      const done: string[] = [];
      const by = (author: string): FoliDocument | null => {
        const json = structuredClone(original);
        for (let e = 1 + Math.floor(random() * 4); e > 0; e--)
          done.push(`${author} ${edit(json.content, random, styles)}`);
        try {
          return compareDocuments(original, parseDocument(json), { author });
        } catch {
          return null; // as above: not a case
        }
      };
      const [ana, bob] = [by("Ana"), by("Bob")];
      if (!ana || !bob) continue;
      const fail = (what: string) => what && failures.push(`#${n} ${name} [${done}]: ${what}`);
      try {
        const both = combineDocuments(ana, bob, { author: "Me" });
        parseDocument(JSON.parse(JSON.stringify(both)));
        const same = (what: string, x: FoliDocument, y: FoliDocument) => {
          const at = differs(normal(x.content, false), normal(y.content, false));
          if (at) fail(`${what} ${at}`);
        };
        same("reject all", settled(both, false), settled(ana, false));
        const editor = createEditor({ document: both });
        editor.run(rejectAllChanges("Bob"));
        same("Ana's", settled(editor.getDocument(), true), settled(ana, true));
        same("itself", combineDocuments(ana, ana, { author: "Me" }), ana);
        await importDocx(await exportDocx(both, imported.package));
      } catch (error) {
        fail((error as Error).message.slice(0, 200));
      }
    }
    expect(failures).toEqual([]);
  }, 600_000);
});

/** A seeded random number generator (mulberry32). */
function rng(seed: number): () => number {
  let s = seed;
  return () => {
    s = (s + 0x6d2b79f5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function walk(node: NodeJSON, visit: (node: NodeJSON) => void): void {
  visit(node);
  for (const child of node.content ?? []) walk(child, visit);
}
const WORDS = ["alpha", "beta", "gamma", "delta", "Lorem", "ipsum", "dolor", "42", "."];

/** One random edit of `content`: a paragraph, word, style, bold run or table row changed. */
function edit(content: NodeJSON, random: () => number, styles: string[]): string {
  const pick = <T>(xs: readonly T[]) => xs[Math.floor(random() * xs.length)] as T;
  const lists: NodeJSON[][] = [];
  const texts: NodeJSON[] = [];
  const tables: NodeJSON[] = [];
  walk(content, (node) => {
    if ((node.type === "doc" || node.type === "tableCell") && node.content?.length)
      lists.push(node.content);
    // A control's placeholder aside: accepting an edit of it shows the placeholder again.
    if (
      node.type === "text" &&
      !node.marks?.some((m) => m.type === "characterStyle" && m.attrs?.id === "PlaceholderText")
    )
      texts.push(node);
    if (node.type === "table") tables.push(node);
  });
  const list = pick(lists);
  const i = Math.floor(random() * list.length);
  const block = list[i] as NodeJSON;
  const paragraph = block.type === "paragraph";
  switch (Math.floor(random() * 9)) {
    case 0:
      if (!paragraph || list.length < 2) return "";
      list.splice(i, 1);
      return "delete a paragraph";
    case 1:
      list.splice(i, 0, {
        type: "paragraph",
        content: [{ type: "text", text: `${pick(WORDS)} ${pick(WORDS)} new` }],
      });
      return "insert a paragraph";
    case 2:
      if (paragraph) list.splice(i, 0, structuredClone(block));
      return "copy a paragraph";
    case 3: {
      if (!texts.length) return "";
      const text = pick(texts);
      const words = (text.text as string).split(" ");
      words[Math.floor(random() * words.length)] = pick(WORDS);
      if (words.join(" ")) text.text = words.join(" ");
      return "change a word";
    }
    case 4: {
      if (!texts.length) return "";
      const text = pick(texts);
      if (!text.marks?.some((m) => m.type === "bold"))
        text.marks = [...(text.marks ?? []), { type: "bold" }];
      return "bold";
    }
    case 5:
      if (paragraph && styles.length) block.attrs = { ...block.attrs, style: pick(styles) };
      return "style";
    case 6: {
      const many = tables.filter((t) => (t.content?.length ?? 0) > 1);
      if (!many.length) return "";
      const rows = pick(many).content as NodeJSON[];
      rows.splice(Math.floor(random() * rows.length), 1);
      return "delete a row";
    }
    case 7: {
      if (!tables.length) return "";
      const rows = pick(tables).content as NodeJSON[];
      const k = Math.floor(random() * rows.length);
      rows.splice(k, 0, structuredClone(rows[k] as NodeJSON));
      return "copy a row";
    }
    default:
      if (!paragraph || list[i + 1]?.type !== "paragraph") return "";
      list[i] = list[i + 1] as NodeJSON;
      list[i + 1] = block;
      return "swap paragraphs";
  }
}
