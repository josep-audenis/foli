/**
 * Accepting and rejecting tracked changes (9.4), as Word does. A change is a run of content with
 * one `insertion`, `deletion` or `formatChange` mark, a paragraph mark inserted or deleted
 * (`revision`), or a paragraph's, table's, row's or cell's recorded formatting (`formatChange`).
 * Accepting an insertion or
 * a formatting change drops its record; accepting a deletion removes the content (a deleted
 * paragraph mark joins the paragraph with the next, keeping the first one's properties, as an
 * untracked join). Rejecting does the reverse: inserted content goes (an inserted paragraph mark
 * joins the paragraph with the next, which keeps its own properties: the original mark's), a
 * deletion's record is dropped, recorded formatting comes back. Both ends of a tracked move go
 * together. These edits are not tracked themselves, and undo takes them back.
 */
import type { Attrs, Mark, Node } from "../model/index.js";
import { Fragment, Slice } from "../model/index.js";
import { Mapping } from "../transform/stepmap.js";
import { TransformError } from "../transform/transform.js";
import type { SectionJSON } from "../v3/document.js";
import { RUN_PROPERTY_MARKS } from "../v3/schema.js";
import { controlEdit, controlsPlugin, readOnlyAt } from "./controls.js";
import { closeHistory } from "./history.js";
import { MARK_ATTRS } from "./mark.js";
import { documentProtection } from "./protecteddoc.js";
import {
  changesOfEntries,
  type EntryToSettle,
  entriesIn,
  type ReviewEntry,
  reviewList,
} from "./reviewlist.js";
import { absorbSection, lastSection, resolveSectionChange } from "./sections.js";
import { NodeSelection, TextSelection } from "./selection.js";
import { type Command, EditorState, type Transaction } from "./state.js";
import { keepTablesApart, rowRestartingMerges } from "./tables.js";
import {
  deletionHidden,
  inLine,
  RECORDED,
  type ReviewLook,
  reviewLook,
  shownAs,
  TABLE_RECORDED,
  trackState,
  untracked,
} from "./track.js";
import {
  type Story,
  setEnvelopeValue,
  storyAfter,
  storyBody,
  storyEdit,
  storyState,
  type WordEnvelope,
  withEnvelope,
  wordContext,
} from "./word.js";

export type ChangeKind =
  | "insertion"
  | "deletion"
  | "formatting"
  | "paragraphInsertion"
  | "paragraphDeletion"
  | "paragraphFormatting"
  | "sectionFormatting"
  | "rowInsertion"
  | "rowDeletion"
  | "tableFormatting";

/** One tracked change of the document, where it is. */
export interface Change {
  readonly kind: ChangeKind;
  readonly id: number;
  readonly author: string;
  readonly date: string | null;
  /** The content it covers; for a paragraph mark, the paragraph's closing token. */
  readonly from: number;
  readonly to: number;
  /** A tracked move's name, shared by both ends (`w:moveFrom`, `w:moveTo`). */
  readonly move: string | null;
}

export interface ChangeFilter {
  /** Only this author's changes. */
  author?: string;
}

const MARK_KINDS: Record<string, ChangeKind> = {
  insertion: "insertion",
  deletion: "deletion",
  formatChange: "formatting",
};
const RUN_MARKS = new Set<string>(RUN_PROPERTY_MARKS);

interface Revision {
  id: number;
  author: string;
  date?: string | null;
  /** A paragraph mark's tracked move: its name. */
  move?: string;
}

/**
 * Every tracked change of `doc`, in document order; with `last` (the envelope's section) the
 * change of the last section's setup too, at the document's last paragraph mark.
 */
export function trackedChanges(doc: Node, last?: SectionJSON): Change[] {
  const changes: Change[] = [];
  doc.forEach((block, offset) => {
    for (const c of changesOfBlock(block))
      changes.push({ ...c, from: c.from + offset, to: c.to + offset });
  });
  const end = doc.content.size;
  if (last?.change && doc.lastChild?.isTextblock)
    changes.push({
      kind: "sectionFormatting",
      id: last.change.id,
      author: last.change.author,
      date: last.change.date ?? null,
      from: end - 1,
      to: end,
      move: null,
    });
  return changes.sort((a, b) => a.from - b.from || a.to - b.to);
}

const inBlocks = new WeakMap<Node, readonly Change[]>();
const NO_CHANGES: readonly Change[] = [];

/**
 * @internal The changes of a top-level block, from its start: kept, so a key reads one block again.
 */
export function changesOfBlock(top: Node): readonly Change[] {
  const kept = inBlocks.get(top);
  if (kept) return kept;
  const changes: Change[] = [];
  const flush = (run: { mark: Mark; from: number; to: number }) => {
    const attrs = run.mark.attrs;
    changes.push({
      kind: MARK_KINDS[run.mark.type.name] as ChangeKind,
      id: attrs.id as number,
      author: attrs.author as string,
      date: (attrs.date as string | null) ?? null,
      from: run.from,
      to: run.to,
      move: (attrs.move as string | null | undefined) ?? null,
    });
  };
  // Every paragraph, those in table cells too; a table row's own insertion or deletion.
  const visit = (block: Node, offset: number): boolean => {
    // A table's, row's or cell's recorded formatting: the whole node.
    const format = TABLE_RECORDED[block.type.name] && (block.attrs.formatChange as Revision | null);
    if (format)
      changes.push({
        kind: "tableFormatting",
        id: format.id,
        author: format.author,
        date: format.date ?? null,
        from: offset,
        to: offset + block.nodeSize,
        move: null,
      });
    if (block.type.name === "tableRow") {
      const revision = block.attrs.revision as { insertion?: Revision; deletion?: Revision } | null;
      for (const [kind, r] of [
        ["rowInsertion", revision?.insertion],
        ["rowDeletion", revision?.deletion],
      ] as const)
        if (r)
          changes.push({
            kind,
            id: r.id,
            author: r.author,
            date: r.date ?? null,
            from: offset,
            to: offset + block.nodeSize,
            move: null,
          });
      return true;
    }
    if (!block.isTextblock) return true;
    const change = block.attrs.formatChange as Revision | null;
    if (change) changes.push(paragraphChange("paragraphFormatting", change, offset, block));
    const setup = (block.attrs.section as SectionJSON | null | undefined)?.change;
    if (setup) changes.push(paragraphChange("sectionFormatting", setup, offset, block));
    // Runs of content with the same change mark, extended while the next node has it too.
    let open: { mark: Mark; from: number; to: number }[] = [];
    block.forEach((inline, at) => {
      const pos = offset + 1 + at;
      const next: typeof open = [];
      for (const mark of inline.marks) {
        if (!MARK_KINDS[mark.type.name]) continue;
        const run = open.find((r) => r.to === pos && r.mark.eq(mark));
        if (run) run.to = pos + inline.nodeSize;
        next.push(run ?? { mark, from: pos, to: pos + inline.nodeSize });
      }
      for (const run of open) if (!next.includes(run)) flush(run);
      open = next;
    });
    for (const run of open) flush(run);
    const revision = block.attrs.revision as { insertion?: Revision; deletion?: Revision } | null;
    if (revision?.insertion)
      changes.push(paragraphChange("paragraphInsertion", revision.insertion, offset, block));
    if (revision?.deletion)
      changes.push(paragraphChange("paragraphDeletion", revision.deletion, offset, block));
    return false;
  };
  if (visit(top, 0)) top.descendants((node, pos) => visit(node, pos + 1));
  const found = changes.length ? changes : NO_CHANGES;
  inBlocks.set(top, found);
  return found;
}

/** A paragraph's change: its mark (the closing token), or its content for its formatting. */
function paragraphChange(
  kind: ChangeKind,
  revision: Revision,
  offset: number,
  block: Node,
): Change {
  const end = offset + block.nodeSize;
  return {
    kind,
    id: revision.id,
    author: revision.author,
    date: revision.date ?? null,
    from: kind === "paragraphFormatting" ? offset + 1 : end - 1,
    to: kind === "paragraphFormatting" ? end - 1 : end,
    move: revision.move ?? null,
  };
}
const INLINE: ReadonlySet<ChangeKind> = new Set(["insertion", "deletion", "formatting"]);
/** Changes of a whole table, row or cell: their range is the node. */
const NODE_KINDS: ReadonlySet<ChangeKind> = new Set([
  "tableFormatting",
  "rowInsertion",
  "rowDeletion",
]);
/** Inline nodes no change marks: they stay when the text around them goes. */
const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "controlStart",
  "controlEnd",
]);

/**
 * The changes `from..to` touches, with their moves' other ends. At a caret: the ones around it,
 * the paragraph's formatting only when nothing else is. In a selection, changes to content only
 * as far as the selection goes (Word accepts the selected part).
 */
function changesIn(
  doc: Node,
  last: SectionJSON | undefined,
  from: number,
  to: number,
  filter: ChangeFilter = {},
): Change[] {
  const all = trackedChanges(doc, last).filter((c) => !filter.author || c.author === filter.author);
  let picked: Change[];
  if (from === to) {
    const around = all.filter((c) => c.from <= from && from <= c.to);
    const own = around.filter(
      (c) =>
        c.kind !== "paragraphFormatting" &&
        c.kind !== "sectionFormatting" &&
        c.kind !== "tableFormatting",
    );
    // Else the paragraph's or section's formatting; else the innermost table node's (the cell's
    // before its row's and table's).
    const formats = around.filter((c) => c.kind !== "tableFormatting");
    const nodes = around
      .filter((c) => c.kind === "tableFormatting")
      .sort((a, b) => a.to - a.from - (b.to - b.from));
    picked = own.length ? own : formats.length ? formats : nodes.slice(0, 1);
  } else if (all.some((c) => NODE_KINDS.has(c.kind) && c.from === from && c.to === to))
    // Exactly a table's, row's or cell's change (what `nextChange` selects): that one only.
    picked = all.filter((c) => NODE_KINDS.has(c.kind) && c.from === from && c.to === to);
  else
    picked = all
      .filter((c) => c.from < to && from < c.to)
      .map((c) =>
        INLINE.has(c.kind) ? { ...c, from: Math.max(c.from, from), to: Math.min(c.to, to) } : c,
      );
  const moves = new Set(picked.map((c) => c.move).filter((m) => m !== null));
  const partners = all.filter(
    (c) =>
      c.move !== null &&
      moves.has(c.move) &&
      // Not one picked (or its part): runs of one change in other paragraphs are partners too.
      !picked.some((p) => p.id === c.id && p.kind === c.kind && c.from <= p.from && p.to <= c.to),
  );
  return [...picked, ...partners];
}

/** Applies accepting (or rejecting) `changes` to `tr`. */
function resolve(
  state: EditorState,
  tr: Transaction,
  resolving: readonly Change[],
  accept: boolean,
): void {
  const changes = dropMoveRanges(tr, resolving);
  const schema = tr.doc.type.schema;
  const removed: [number, number][] = [];
  const joins: { pos: number; keepFirst: boolean; emptied: boolean }[] = [];
  /** Rows that go, by their table (its position): a table losing every row goes whole. */
  const rowsGoing = new Map<number, [number, number][]>();
  /** Whether whole rows or paragraphs go: what lies inside them must not be removed again. */
  let wholes = false;
  /** Paragraphs (their positions) kept, empty, where all around them goes. */
  const kept = new Set<number>();
  /** The rows that go (their positions), and whether `node` at `pos` is a table they all are. */
  const goingRows = new Set(
    changes.filter((c) => c.kind === (accept ? "rowDeletion" : "rowInsertion")).map((c) => c.from),
  );
  const goesWhole = (node: Node, pos: number) => {
    if (node.type.name !== "table") return false;
    let at = pos + 1;
    let all = true;
    node.forEach((row) => {
      if (!goingRows.has(at)) all = false;
      at += row.nodeSize;
    });
    return all;
  };
  // Setups first: a section break that goes then hands the next section what is restored.
  const ordered = [
    ...changes.filter((c) => c.kind === "sectionFormatting"),
    ...changes.filter((c) => c.kind !== "sectionFormatting"),
  ];
  for (const change of ordered) {
    const { kind, from, to } = change;
    const markType = schema.marks[kind === "formatting" ? "formatChange" : kind];
    switch (kind) {
      case "insertion":
      case "deletion": {
        if (!markType) break;
        if ((kind === "insertion") === accept) removeMarkOf(tr, from, to, markType.name, change.id);
        else removed.push([from, to]);
        break;
      }
      case "formatting": {
        tr.doc.nodesBetween(from, to, (node, pos) => {
          if (!node.isInline) return true;
          const record = node.marks.find((m) => m.type.name === "formatChange");
          if (!record || record.attrs.id !== change.id) return false;
          const s = Math.max(pos, from);
          const e = Math.min(pos + node.nodeSize, to);
          if (!accept) {
            for (const mark of node.marks)
              if (RUN_MARKS.has(mark.type.name)) tr.removeMark(s, e, mark);
            for (const json of record.attrs.previous as { type: string; attrs?: Attrs }[])
              tr.addMark(s, e, schema.mark(json.type, json.attrs ?? null));
          }
          tr.removeMark(s, e, record);
          return false;
        });
        break;
      }
      case "paragraphFormatting": {
        const start = tr.doc.resolve(from).before();
        const node = tr.doc.nodeAt(start);
        if (!node?.isTextblock) break;
        const attrs: Attrs = { ...node.attrs, formatChange: null };
        if (!accept) {
          const previous = (node.attrs.formatChange as { previous: Attrs }).previous;
          for (const key of RECORDED)
            (attrs as Record<string, unknown>)[key] = previous[key] ?? null;
        }
        tr.setNodeMarkup(start, node.type, attrs);
        break;
      }
      case "tableFormatting": {
        const node = tr.doc.nodeAt(from);
        const keys = node && TABLE_RECORDED[node.type.name];
        if (!node || !keys) break;
        const attrs: Attrs = { ...node.attrs, formatChange: null };
        if (!accept) {
          const previous = (node.attrs.formatChange as { previous: Attrs }).previous;
          for (const key of keys) (attrs as Record<string, unknown>)[key] = previous[key] ?? null;
        }
        tr.setNodeMarkup(from, node.type, attrs);
        break;
      }
      case "sectionFormatting": {
        const start = tr.doc.resolve(from).before();
        const node = tr.doc.nodeAt(start);
        const own = node?.attrs.section as SectionJSON | null | undefined;
        if (node && own?.change?.id === change.id)
          tr.setNodeMarkup(start, node.type, {
            ...node.attrs,
            section: resolveSectionChange(own, accept),
          });
        else
          setEnvelopeValue(
            state,
            tr,
            "section",
            resolveSectionChange(lastSection(state, tr), accept),
          );
        break;
      }
      case "rowInsertion":
      case "rowDeletion": {
        const row = tr.doc.nodeAt(from);
        if (row?.type.name !== "tableRow") break;
        if ((kind === "rowDeletion") === accept) {
          const table = tr.doc.resolve(from).before();
          rowsGoing.set(table, [...(rowsGoing.get(table) ?? []), [from, to]]);
        } else {
          const revision = { ...(row.attrs.revision as Record<string, unknown>) };
          delete revision[kind === "rowInsertion" ? "insertion" : "deletion"];
          const next = Object.keys(revision).length ? revision : null;
          tr.setNodeMarkup(from, row.type, { ...row.attrs, revision: next });
        }
        break;
      }
      case "paragraphInsertion":
      case "paragraphDeletion": {
        const start = tr.doc.resolve(from).before();
        const node = tr.doc.nodeAt(start);
        if (!node?.isTextblock) break;
        const revision = { ...(node.attrs.revision as Record<string, unknown>) };
        const goes = (kind === "paragraphDeletion") === accept;
        delete revision[kind === "paragraphInsertion" ? "insertion" : "deletion"];
        const next = Object.keys(revision).length ? revision : null;
        tr.setNodeMarkup(start, node.type, { ...node.attrs, revision: next });
        // The mark goes: the paragraph joins the next one, when there is one to join.
        const end = start + node.nodeSize;
        // A paragraph whose text goes too is removed whole: the next one stays as it is.
        const emptied = covered(node, start + 1, removed);
        const joining = goes && !!tr.doc.resolve(end).nodeAfter?.isTextblock;
        // A section break that goes: the next section takes over. Without a paragraph to join
        // (a table follows) the mark stays, no longer ending a section.
        const section = node.attrs.section as SectionJSON | null | undefined;
        if (goes && section) {
          absorbSection(state, tr, section, end);
          if (!joining)
            tr.setNodeMarkup(start, node.type, { ...node.attrs, revision: next, section: null });
        }
        if (joining) joins.push({ pos: end, keepFirst: accept && !emptied, emptied });
        // Nothing to join with (a table follows, or a cell ends): a paragraph left empty goes
        // whole, inserted and rejected or deleted and accepted (Word's rules are restored after:
        // `keepTablesApart`). (Never a cell's only paragraph: a cell ends with one.)
        // An accepted one goes only after a paragraph that stays and does not join it: where it
        // is what keeps a table from another or from the start, or what the paragraphs before
        // join into, it stays itself (not removed and made again, or left for another to take
        // its place, which would be another paragraph to whoever holds on to it).
        // Paragraphs joining it that are all emptied go with it (each order of accepting then
        // gives the same): `first` is where they start, -1 when one of them keeps its text.
        let first = start;
        for (let into = joins.find((j) => j.pos === first); into; ) {
          if (into.keepFirst) {
            first = -1;
            break;
          }
          first -= (tr.doc.resolve(first).nodeBefore as Node).nodeSize;
          into = joins.find((j) => j.pos === first);
        }
        // Tables going whole keep nothing apart (a compared table deleted and inserted): look
        // past them, and past paragraphs going whole, for the paragraph that stays before.
        let back = first;
        let before = first >= 0 ? tr.doc.resolve(first).nodeBefore : null;
        let pastTable = false;
        while (
          before &&
          (goesWhole(before, back - before.nodeSize) ||
            (before.isTextblock && !staysBefore(before, back, removed)))
        ) {
          pastTable ||= before.type.name === "table";
          back -= before.nodeSize;
          before = tr.doc.resolve(back).nodeBefore;
        }
        const after = tr.doc.resolve(end).nodeAfter;
        // A table going whole after it, or before it up to the start: nothing it keeps apart.
        const pastAfter =
          (!!after && goesWhole(after, end) && !!tr.doc.resolve(end + after.nodeSize).nodeAfter) ||
          (pastTable && !before && first >= 0);
        if (
          goes &&
          !joining &&
          (!node.content.size || emptied) &&
          tr.doc.resolve(start).parent.childCount > 1 &&
          (!accept || (first >= 0 && (staysBefore(before, back, removed) || pastAfter)))
        ) {
          // Rejected: the emptied paragraphs joining it go with it (else the first stays, empty).
          let gone = start;
          for (
            let into = joins.find((j) => j.pos === gone);
            into?.emptied;
            into = joins.find((j) => j.pos === gone)
          )
            gone -= (tr.doc.resolve(gone).nodeBefore as Node).nodeSize;
          removed.push([accept ? first : gone, end]);
          wholes = true;
        }
        break;
      }
    }
  }
  // Rows that go, or their table when every row does; what lies inside them is not removed again.
  for (const [table, rows] of rowsGoing) {
    const node = tr.doc.nodeAt(table);
    if (node && rows.length === node.childCount) removed.push([table, table + node.nodeSize]);
    else removed.push(...rows);
  }
  if (rowsGoing.size || wholes) {
    const outer = removed.filter(
      ([s, e]) => !removed.some(([s2, e2]) => (s2 < s && e <= e2) || (s2 <= s && e < e2)),
    );
    removed.length = 0;
    removed.push(...outer);
    // A cell (or the document) losing every block keeps the last, empty: it ends with one.
    for (const range of outer) {
      const [s, e] = range;
      const $end = tr.doc.resolve(e);
      const last = $end.nodeBefore;
      if (!last?.isTextblock || $end.nodeAfter || !covered($end.parent, $end.start(), outer))
        continue;
      const at = e - last.nodeSize;
      kept.add(at);
      removed.splice(removed.indexOf(range), 1);
      if (s < at) removed.push([s, at]);
      if (last.content.size) removed.push([at + 1, e - 1]);
    }
  }
  // A vertical merge starting in rows that go is restarted in the row after them, before they
  // go (from the document as it is then: what was accepted inside that row is kept).
  const restarts: { at: number; run: () => void }[] = [];
  for (const [table, rows] of rowsGoing) {
    const node = tr.doc.nodeAt(table);
    if (!node || rows.length === node.childCount) continue;
    const going = new Set(rows.map(([from]) => from));
    let pos = table + 1;
    let top = -1;
    node.forEach((row, _offset, index) => {
      const goes = going.has(pos);
      if (goes && top < 0) top = index;
      if (!goes && top >= 0) {
        const first = top;
        const at = pos;
        restarts.push({
          at,
          run: () => {
            const now = tr.doc.nodeAt(table);
            const next = now && rowRestartingMerges(now, first, index - 1);
            const old = tr.doc.nodeAt(at);
            if (next && old)
              tr.replace(at, at + old.nodeSize, new Slice(Fragment.from(next), 0, 0));
          },
        });
        top = -1;
      }
      pos += row.nodeSize;
    });
  }
  // Content removed and paragraphs joined, from the end so earlier positions stay.
  const ops = [
    ...restarts,
    ...removed.map(([s, e]) => ({ at: s, run: () => tr.delete(s, e) })),
    ...joins
      .filter(
        ({ pos }) =>
          !(rowsGoing.size || wholes) ||
          (!kept.has(pos) && !removed.some(([s, e]) => s < pos && pos < e)),
      )
      .map(({ pos, keepFirst }) => ({ at: pos - 1, run: () => join(tr, pos, keepFirst) })),
  ].sort((a, b) => b.at - a.at);
  for (const op of ops) op.run();
  keepTablesApart(tr);
}

/** An attribute of a kept element's start tag, whatever its prefix. */
const xmlAttr = (xml: string, name: string) =>
  new RegExp(`^<[^>]*?\\s(?:\\w+:)?${name}="([^"]*)"`).exec(xml)?.[1];

/**
 * A move resolved whole: its ranges kept as read (`w:moveFromRangeStart`, `…End`, the same for
 * `w:moveTo`) go first, so they do not wrap other content nor name a later move, and a moved
 * paragraph accepted away joins the paragraph after it, not the range's end. `changes` as they
 * are then.
 */
function dropMoveRanges(tr: Transaction, changes: readonly Change[]): readonly Change[] {
  const names = new Set(changes.flatMap((c) => (c.move === null ? [] : [c.move])));
  // A change of the move not resolved (in part) keeps its ranges.
  for (const c of trackedChanges(tr.doc))
    if (
      c.move !== null &&
      !changes.some((p) => p.kind === c.kind && p.id === c.id && p.from <= c.from && c.to <= p.to)
    )
      names.delete(c.move);
  if (!names.size) return changes;
  const escaped = new Set(
    [...names].map((n) => n.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")),
  );
  const ranges = new Set<string>();
  const markers: { pos: number; size: number; xml: string; side: string }[] = [];
  tr.doc.descendants((node, pos) => {
    const xml = node.attrs.xml;
    const side = typeof xml === "string" && /^<(?:\w+:)?move(From|To)Range(Start|End)\b/.exec(xml);
    if (!side) return true;
    markers.push({ pos, size: node.nodeSize, xml: xml as string, side: side[1] as string });
    const name = xmlAttr(xml as string, "name");
    if (side[2] === "Start" && name !== undefined && escaped.has(name))
      ranges.add(`${side[1]}:${xmlAttr(xml as string, "id")}`);
    return false;
  });
  for (const { pos, size, xml, side } of markers.reverse())
    if (ranges.has(`${side}:${xmlAttr(xml, "id")}`)) tr.delete(pos, pos + size);
  return changes.map((c) => {
    const from = tr.mapping.map(c.from, 1);
    return { ...c, from, to: Math.max(from, tr.mapping.map(c.to, -1)) };
  });
}

/** Whether `before`, the block ending at `end`, is a paragraph that is not itself removed. */
function staysBefore(
  before: Node | null,
  end: number,
  removed: readonly [number, number][],
): boolean {
  if (!before?.isTextblock) return false;
  const start = end - before.nodeSize;
  return !removed.some(([s, e]) => s <= start && e >= end);
}

/** Whether every child of `node` (content at `start`) but markers lies in `removed`. */
function covered(node: Node, start: number, removed: readonly [number, number][]): boolean {
  let all = true;
  node.forEach((child, offset) => {
    const pos = start + offset;
    if (MARKERS.has(child.type.name)) return;
    if (!removed.some(([s, e]) => s <= pos && pos + child.nodeSize <= e)) all = false;
  });
  return all;
}

/** Removes `type`'s mark with `id` from `from..to`. */
function removeMarkOf(tr: Transaction, from: number, to: number, type: string, id: number): void {
  tr.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isInline) return true;
    const mark = node.marks.find((m) => m.type.name === type && m.attrs.id === id);
    if (mark) tr.removeMark(Math.max(pos, from), Math.min(pos + node.nodeSize, to), mark);
    return false;
  });
}

/**
 * Joins the paragraph ending at `pos` with the next one. Accepting a deleted mark keeps the first
 * one's properties and the last one's mark (as an untracked join), unless the first one is left
 * with nothing (then it is gone); rejecting an inserted mark keeps the last one whole: its mark
 * is the original's.
 */
function join(tr: Transaction, pos: number, keepFirst: boolean): void {
  const $pos = tr.doc.resolve(pos);
  const first = $pos.nodeBefore;
  const last = $pos.nodeAfter;
  if (!first?.isTextblock || !last?.isTextblock) return;
  const start = pos - first.nodeSize;
  tr.join(pos);
  const attrs: Attrs = keepFirst ? { ...first.attrs } : { ...last.attrs };
  if (keepFirst)
    for (const key of MARK_ATTRS) (attrs as Record<string, unknown>)[key] = last.attrs[key] ?? null;
  tr.setNodeMarkup(start, first.type, attrs);
}

/**
 * Accepts or rejects every insertion or deletion recorded in story `id`, in `tr`: a note's, when
 * the reference's own record is settled and the note stays.
 * @internal
 */
export function resolveStoryChanges(
  state: EditorState,
  tr: Transaction,
  id: string,
  accept: boolean,
  kind: "insertion" | "deletion",
): void {
  const story = storyAfter(state, tr, id);
  if (!story) return;
  const paragraph = kind === "insertion" ? "paragraphInsertion" : "paragraphDeletion";
  const changes = changesIn(story.doc, undefined, 0, story.doc.content.size).filter(
    (c) => c.kind === kind || c.kind === paragraph,
  );
  if (!changes.length) return;
  const inner = storyState(state, story.doc);
  const storyTr = inner.tr;
  resolve(inner, storyTr, changes, accept);
  tr.step(storyEdit(id, story, [storyTr], storyTr.doc));
}

function command(
  accept: boolean,
  range: (state: EditorState) => readonly { from: number; to: number }[],
  filter?: ChangeFilter,
  /** Every story too: accepting or rejecting all changes of the document. */
  everywhere = false,
  /** The changes themselves, in place of those `range` touches. */
  pick?: (state: EditorState) => readonly Change[],
  /** With `everywhere`: those of a story. */
  pickIn?: (id: string, story: Story) => readonly Change[],
): Command {
  const run: Command = (state, dispatch) => {
    // No kind of protection lets a change be accepted or rejected.
    if (!state.schema.marks.insertion || documentProtection(state)) return false;
    const body = everywhere ? storyBody(state) : null;
    if (body) return dispatch ? body.run(run) : body.can(run);
    const controls = wordContext(state)?.envelope.controls;
    // As Word, in content that may not be edited: what leaves its text as it shows goes through
    // (accepting an insertion, rejecting a deletion); the opposite is refused.
    const open = (doc: Node) => (c: Change) =>
      c.kind.toLowerCase().includes("deletion") !== accept ||
      !readOnlyAt(doc, controls, c.from, c.to);
    // A change around several selected cells (a row revision, a move's partner) counts once.
    const seen = new Set<string>();
    const changes = (
      pick
        ? pick(state)
        : range(state).flatMap((r) =>
            changesIn(state.doc, wordContext(state)?.envelope.section, r.from, r.to, filter),
          )
    )
      .filter(open(state.doc))
      .filter((c) => {
        const key = `${c.kind} ${c.id} ${c.from} ${c.to}`;
        return !seen.has(key) && !!seen.add(key);
      });
    const stories = everywhere
      ? [...(wordContext(state)?.stories ?? [])].flatMap(([id, story]) => {
          const inStory = (
            pickIn?.(id, story) ??
            changesIn(story.doc, undefined, 0, story.doc.content.size, filter)
          ).filter(open(story.doc));
          return inStory.length ? [{ id, story, changes: inStory }] : [];
        })
      : [];
    if (!changes.length && !stories.length) return false;
    if (dispatch) {
      // Its own undo step, never merged with the typing before it.
      const tr = state.tr.setMeta(untracked, true).setMeta(closeHistory, true);
      const edit = accept ? "accept" : "reject";
      tr.setMeta(controlEdit, edit);
      let envelope = wordContext(state)?.envelope;
      const base = envelope;
      // A document the result would not fit (a structure Word allows and Foli cannot change
      // yet): nothing is changed.
      try {
        if (changes.length) resolve(state, tr, changes, accept);
        for (const { id, story, changes: inStory } of stories) {
          // With the controls' rules, as in the story's own editor.
          const inner = EditorState.create({
            doc: story.doc,
            plugins: [...storyState(state, story.doc, envelope).plugins, controlsPlugin()],
          });
          const storyTr = inner.tr.setMeta(controlEdit, edit);
          resolve(inner, storyTr, inStory, accept);
          const result = inner.applyTransaction(storyTr);
          const done = result.state;
          envelope = wordContext(done)?.envelope;
          tr.step(storyEdit(id, story, result.transactions, done.doc));
        }
        if (envelope && envelope !== base) {
          if (envelope.styles !== base?.styles)
            withEnvelope(tr, { ...(base as WordEnvelope), styles: envelope.styles });
          if (envelope.controls !== base?.controls)
            setEnvelopeValue(state, tr, "controls", envelope.controls);
        }
      } catch (error) {
        if (error instanceof TransformError) return false;
        throw error;
      }
      dispatch(tr);
    }
    return true;
  };
  return run;
}

const selected = (state: EditorState) => state.selection.ranges;
const everything = (state: EditorState) => [{ from: 0, to: state.doc.content.size }];

/** Accepts the change at the caret, or the changes in the selection. */
export const acceptChange: Command = command(true, selected);
/** Rejects the change at the caret, or the changes in the selection. */
export const rejectChange: Command = command(false, selected);
/** The changes with these ids (as `trackedChanges` gives them), with a move's other end. */
const byId = (ids: readonly number[]) => (state: EditorState) =>
  withIds(trackedChanges(state.doc, wordContext(state)?.envelope.section), ids);

function withIds(all: readonly Change[], ids: readonly number[]): Change[] {
  const wanted = new Set(ids);
  const moves = new Set<string>();
  for (const c of all) if (c.move !== null && wanted.has(c.id)) moves.add(c.move);
  return all.filter((c) => wanted.has(c.id) || (c.move !== null && moves.has(c.move)));
}

/** Accepts or rejects entries of `reviewList`, wherever they are: one undo step. */
const resolveEntries = (accept: boolean, entries: readonly EntryToSettle[]): Command => {
  const parts = new Map<string | null, EntryToSettle[]>();
  for (const e of entries) {
    const part = parts.get(e.story);
    if (part) part.push(e);
    else parts.set(e.story, [e]);
  }
  const pick = (
    tree: Node,
    section: SectionJSON | undefined,
    story: string | null,
    part: ReviewEntry["part"],
  ) => {
    const wanted = parts.get(story);
    if (!wanted) return [];
    return changesOfEntries(
      trackedChanges(tree, section),
      entriesIn(tree, section, story, part),
      wanted,
    );
  };
  return command(
    accept,
    () => [],
    undefined,
    true,
    (state) => pick(state.doc, wordContext(state)?.envelope.section, null, "body"),
    (id, story) => pick(story.doc, undefined, id, story.kind),
  );
};
/**
 * Accepts entries of `reviewList` (Word's Reviewing Pane), in any part of the document: an entry
 * with its place (`from`) only there, one without wherever its ids are.
 */
export const acceptEntries = (entries: readonly EntryToSettle[]): Command =>
  resolveEntries(true, entries);
/** Rejects them, as `acceptEntries` accepts them. */
export const rejectEntries = (entries: readonly EntryToSettle[]): Command =>
  resolveEntries(false, entries);

/**
 * Accepts the changes with these ids (`Change.id`, from `trackedChanges`), and only those (with a
 * tracked move's other end), in the editor's own tree. False when there is none of them.
 */
export const acceptChangesById = (ids: readonly number[]): Command =>
  command(true, () => [], undefined, false, byId(ids));
/** Rejects the changes with these ids, as `acceptChangesById` accepts them. */
export const rejectChangesById = (ids: readonly number[]): Command =>
  command(false, () => [], undefined, false, byId(ids));
/** Accepts every change (of `author`, if given). */
export const acceptAllChanges = (author?: string): Command =>
  command(true, everything, author === undefined ? {} : { author }, true);
/** Rejects every change (of `author`, if given). */
export const rejectAllChanges = (author?: string): Command =>
  command(false, everything, author === undefined ? {} : { author }, true);

/** Accepts (rejects) the changes Show Markup shows; false where it leaves none out. */
const resolveShown =
  (accept: boolean): Command =>
  (state, dispatch) => {
    const look: ReviewLook = trackState(state) ?? {};
    const all = reviewList(state);
    const shown = all.filter(
      (e) =>
        shownAs(
          { markup: look.markup },
          e.author,
          /formatting$/i.test(e.kind) ? "formatting" : "changes",
        ) !== "final",
    );
    return shown.length < all.length && resolveEntries(accept, shown)(state, dispatch);
  };
/**
 * Word's Accept All Changes Shown: every change but those Show Markup leaves out
 * (`setShownMarkup`); false where it leaves none out (`acceptAllChanges` is for all).
 */
export const acceptShownChanges: Command = resolveShown(true);
/** Word's Reject All Changes Shown, as `acceptShownChanges`. */
export const rejectShownChanges: Command = resolveShown(false);

/**
 * Meta of a transaction that went to a change: the view scrolls to the selection with room
 * around it, as find does, not just into the window's edge.
 */
export const revealSelection = "revealSelection";

/** The changes `nextChange` stops at, each with the selection it makes, in that order. */
function stops(state: EditorState): { change: Change; from: number; to: number }[] {
  // Deleted content the view does not show is passed over (no caret where nobody sees it); what
  // else Show Markup leaves out is a stop all the same. In a balloon, the place it was deleted at.
  const look = reviewLook(state);
  const shown = inLine(look);
  const gone = (c: Change) => c.kind === "deletion" || c.kind === "paragraphDeletion";
  return trackedChanges(state.doc, wordContext(state)?.envelope.section)
    .filter((c) => !gone(c) || !deletionHidden(shown, c.author))
    .map((change) => {
      // A paragraph mark: the caret at the end of its paragraph.
      const mark =
        change.kind === "paragraphInsertion" ||
        change.kind === "paragraphDeletion" ||
        change.kind === "sectionFormatting" ||
        (change.kind === "deletion" && deletionHidden(look, change.author));
      return { change, from: change.from, to: mark ? change.from : change.to };
    })
    .sort((a, b) => a.from - b.from || a.to - b.to);
}

/**
 * The stop after (`forward`) or before the selection `from..to`, by the selection each stop makes
 * (not the change's range: a paragraph mark's caret is at its start, and would be found again);
 * `at`: one making this very selection counts too. With `wrap`, past the end the first one (the
 * last one going back).
 */
function stopFrom(
  state: EditorState,
  from: number,
  to: number,
  forward: boolean,
  wrap: boolean,
  at = false,
) {
  const all = stops(state);
  const order = (s: { from: number; to: number }) => s.from - from || s.to - to;
  const found = forward
    ? all.find((s) => order(s) > 0 || (at && order(s) === 0))
    : [...all].reverse().find((s) => order(s) < 0 || (at && order(s) === 0));
  return found ?? (wrap ? (forward ? all[0] : all.at(-1)) : undefined);
}

/** Selects `stop` in `tr` (of `doc`), marked to be scrolled to. */
function select(tr: Transaction, stop: { change: Change; from: number; to: number }): Transaction {
  // A table's, row's or cell's change: the node, which accepting then resolves alone.
  return tr
    .setSelection(
      NODE_KINDS.has(stop.change.kind)
        ? NodeSelection.create(tr.doc, stop.from)
        : TextSelection.create(tr.doc, stop.from, stop.to),
    )
    .setMeta(revealSelection, true);
}

/** Selects the next (or previous) change after (before) the selection. */
function goTo(forward: boolean, wrap: boolean): Command {
  return (state, dispatch) => {
    const { from, to } = state.selection;
    const target = stopFrom(state, from, to, forward, wrap);
    if (!target) return false;
    if (dispatch) dispatch(select(state.tr, target));
    return true;
  };
}

/** Selects the next change after the selection; false after the last one. */
export const nextChange: Command = goTo(true, false);
/** Selects the previous change before the selection; false before the first one. */
export const previousChange: Command = goTo(false, false);
/** `nextChange`, going on from the first change after the last one (Word's Next). */
export const nextChangeWrapping: Command = goTo(true, true);
/** `previousChange`, going on from the last change before the first one. */
export const previousChangeWrapping: Command = goTo(false, true);

/**
 * Word's Accept (Reject) button: accepts (rejects) the change at the caret or the changes selected,
 * and selects the next change, in one step. Where there is none to resolve, goes to the next one.
 */
function resolveAndNext(resolveChange: Command): Command {
  return (state, dispatch) => {
    let resolved: Transaction | undefined;
    if (!resolveChange(state, (tr) => (resolved = tr))) return nextChangeWrapping(state, dispatch);
    if (!dispatch || !resolved) return true;
    const tr = resolved;
    const { state: after, transactions } = state.applyTransaction(tr);
    // Plugins may add steps of their own (a comment whose reference went loses its anchors):
    // the next change is found after them, and selected in `tr`, before them.
    const back = new Mapping(
      transactions
        .slice(1)
        .flatMap((t) => t.mapping.maps)
        .reverse()
        .map((map) => map.invert()),
    );
    // From where the resolved change was: the change right there next.
    const at = transactions
      .slice(1)
      .reduce((pos, t) => t.mapping.map(pos, -1), tr.mapping.map(state.selection.from, -1));
    const found = stopFrom(after, at, at, true, true, true);
    const target = found && { ...found, from: back.map(found.from), to: back.map(found.to) };
    dispatch(target ? select(tr, target) : tr);
    return true;
  };
}

/** Accepts the change at the caret, or the changes selected, and selects the next change. */
export const acceptChangeAndNext: Command = resolveAndNext(acceptChange);
/** Rejects the change at the caret, or the changes selected, and selects the next change. */
export const rejectChangeAndNext: Command = resolveAndNext(rejectChange);
