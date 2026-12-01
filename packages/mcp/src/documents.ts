/**
 * The documents a server has open (ADR-0009): each a `.docx` read from under the root and an
 * `@folijs/agent` session over it, kept in memory under an id until it is closed.
 */
import { basename, dirname, extname, join } from "node:path";
import { openSession, type Refusal, type Session } from "@folijs/agent";
import {
  compareDocuments,
  exportHtml,
  exportMarkdown,
  exportText,
  type FoliDocument,
} from "@folijs/core";
import { type DocxPackage, exportDocx, importDocx } from "@folijs/docx";
import {
  type FileRules,
  MAX_PICTURE_BYTES,
  PICTURE_KINDS,
  read,
  same,
  shown,
  stamp,
  standing,
  target,
  write,
} from "./files.js";
import type { ToolResult } from "./protocol.js";
import { MAX_GROWTH, weight } from "./weight.js";

/**
 * @internal
 * What one `.docx` may unpack to and hold, well below `@folijs/docx`'s own limits: a document
 * of a few hundred pages passes, a file made to be large does not.
 */
export const READ_LIMITS = { maxSize: 64 * 1024 * 1024, maxNodes: 400_000 };

/** @internal At most this many documents open at once. */
export const MAX_DOCUMENTS = 16;

/**
 * @internal
 * The most the open documents may hold together, in positions of their bodies (a character or
 * a block's edge each). With `READ_LIMITS`, what bounds the server's memory: a body of empty
 * paragraphs costs about 600 bytes a position.
 */
export const MAX_OPEN_SIZE = 3_000_000;

/** @internal */
export interface OpenDocument {
  id: string;
  /** The file it was read from, as its real path. */
  file: string;
  session: Session;
  package: DocxPackage;
  /** It has edits no save has written. */
  dirty: boolean;
  /** Its body's size when opened, in positions: its share of `MAX_OPEN_SIZE`. */
  size: number;
  /** The weight (`weight.ts`) it may not go past: what it weighed when opened, and `MAX_GROWTH`. */
  heaviest: number;
}

/** @internal What `save` writes, by `format`: the extensions taken, its default first. */
export const FORMATS = {
  docx: [".docx"],
  html: [".html", ".htm"],
  markdown: [".md"],
  text: [".txt"],
} as const;
type Format = keyof typeof FORMATS;
type Exported = Exclude<Format, "docx">;
/** core's exports (37.1), tracked changes as accepted, comments left out (said in the answer). */
const EXPORTS = { html: exportHtml, markdown: exportMarkdown, text: exportText } as const;

/** A reader's error on one line: its message may hold a name from the file. */
const oneLine = (text: string) => text.replace(/[\r\n\u0085\u2028\u2029]+/g, " ").slice(0, 300);

const refusal = (text: string): ToolResult => ({ text, isError: true });

/** @internal */
export class Documents {
  readonly #rules: FileRules;
  readonly #author: () => string;
  readonly #open = new Map<string, OpenDocument>();
  /**
   * The files this server wrote, each as it left it (`stamp`) and by which document: that
   * document's save may write over one again while it is still that file.
   */
  readonly #written = new Map<string, { stamp: string | null; by: string }>();
  readonly #budget: number;
  #issued = 0;

  readonly #review: boolean;
  readonly #untracked: boolean;

  constructor(
    rules: FileRules,
    author: () => string,
    budget = MAX_OPEN_SIZE,
    options: { review?: boolean; untracked?: boolean } = {},
  ) {
    this.#review = options.review === true;
    this.#untracked = options.untracked === true;
    this.#rules = rules;
    this.#author = author;
    this.#budget = budget;
  }
  /**
   * A picture's bytes for `insert` (23.6): a .png, .jpg or .gif under the root, read as a
   * document is (links followed), at most `MAX_PICTURE_BYTES`.
   */
  picture(path: unknown): { ok: true; data: Uint8Array } | Refusal {
    const checked = read(this.#rules, path, PICTURE_KINDS, MAX_PICTURE_BYTES);
    return checked.ok
      ? { ok: true, data: checked.bytes }
      : { ok: false, code: "invalid", message: checked.message };
  }

  /**
   * The document a tool call is about: the one with this id, or the only one open when no id
   * is given. A refusal otherwise, saying which there are.
   */
  get(id: unknown): OpenDocument | ToolResult {
    const all = [...this.#open.values()];
    if (id === undefined || id === null) {
      if (all.length === 1) return all[0] as OpenDocument;
      return refusal(
        all.length
          ? `Several documents are open: say which with document (${all.map((d) => d.id).join(", ")}).`
          : "No document is open. Open one first: open, with the .docx file's path.",
      );
    }
    const found = typeof id === "string" ? this.#open.get(id) : undefined;
    if (found) return found;
    return refusal(
      all.length
        ? `There is no open document ${JSON.stringify(id)}. Open: ${all.map((d) => d.id).join(", ")}.`
        : `There is no open document ${JSON.stringify(id)}: none is open. Open one first.`,
    );
  }

  /** A `.docx` under the root, read: its file, its name as told, and what it holds. */
  async #read(
    path: unknown,
  ): Promise<
    { file: string; name: string; document: FoliDocument; package: DocxPackage } | ToolResult
  > {
    const checked = read(this.#rules, path);
    if (!checked.ok) return refusal(checked.message);
    const name = shown(this.#rules, checked.file);
    try {
      const imported = await importDocx(checked.bytes, READ_LIMITS);
      return { file: checked.file, name, ...imported };
    } catch (error) {
      // Not a .docx Word wrote, damaged, or over the reader's limits: said, not thrown.
      const why = error instanceof Error ? oneLine(error.message) : "it could not be read";
      return refusal(`${name} could not be opened as a .docx: ${why}`);
    }
  }

  async open(path: unknown): Promise<OpenDocument | ToolResult> {
    if (this.#open.size >= MAX_DOCUMENTS)
      return refusal(`${MAX_DOCUMENTS} documents are open already: close one first.`);
    const loaded = await this.#read(path);
    if ("text" in loaded) return loaded;
    // One session a file: two would each save over the other's edits.
    const already = [...this.#open.values()].find((d) => same(d.file, loaded.file));
    if (already) return refusal(`${loaded.name} is open already, as ${already.id}.`);
    return this.#add(loaded.file, loaded.document, loaded.package, true);
  }

  /**
   * Word's Compare (42.13): a new document, the revised file with what changed since the
   * original as tracked changes in the author's name; it saves beside the revised file.
   */
  async compare(original: unknown, revised: unknown): Promise<OpenDocument | ToolResult> {
    if (this.#open.size >= MAX_DOCUMENTS)
      return refusal(`${MAX_DOCUMENTS} documents are open already: close one first.`);
    const a = await this.#read(original);
    if ("text" in a) return a;
    const b = await this.#read(revised);
    if ("text" in b) return b;
    // The result saves beside the revised file, and is its session: one session a file.
    const open = [...this.#open.values()].find((d) => same(d.file, b.file));
    if (open)
      return refusal(
        `${b.name} is open as ${open.id}: save it if it has changes, close it, then compare (the files are compared as saved).`,
      );
    let compared: FoliDocument;
    try {
      compared = compareDocuments(a.document, b.document, { author: this.#author() });
    } catch (error) {
      const why = error instanceof Error ? oneLine(error.message) : "they could not be compared";
      return refusal(`${a.name} and ${b.name} could not be compared: ${why}`);
    }
    const document = this.#add(b.file, compared, b.package, false);
    if ("session" in document) document.dirty = true;
    return document;
  }

  /**
   * A document read, opened as a session under a new id, within the server's limits. `file`'s:
   * it may take over the saves of a copy the server wrote there.
   */
  #add(
    file: string,
    read: FoliDocument,
    pkg: DocxPackage,
    own: boolean,
  ): OpenDocument | ToolResult {
    const name = shown(this.#rules, file);
    let session: Session;
    try {
      session = openSession(read, {
        author: this.#author(),
        ...(this.#review ? { review: true } : {}),
        ...(this.#untracked ? { untracked: true } : {}),
      });
    } catch (error) {
      const why = error instanceof Error ? oneLine(error.message) : "it could not be read";
      return refusal(`${name} could not be opened as a .docx: ${why}`);
    }
    const size = session.editor.state.doc.content.size;
    const held = [...this.#open.values()].reduce((sum, d) => sum + d.size, 0);
    if (held + size > this.#budget)
      return refusal(
        held
          ? `${name} is too large to open beside the documents open now: close one first.`
          : `${name} is too large to open.`,
      );
    const document: OpenDocument = {
      id: `d${++this.#issued}`,
      file,
      session,
      package: pkg,
      dirty: false,
      size,
      heaviest: weight(session) + MAX_GROWTH,
    };
    // What `state.doc` does not show: a header's or footer's field updated, its control filled.
    session.editor.subscribe((_state, transactions) => {
      if (transactions.some((tr) => tr.docChanged)) document.dirty = true;
    });
    this.#open.set(document.id, document);
    // A copy this server saved, opened: it holds all of it, so its saves may write over it now.
    if (own)
      for (const [written, left] of this.#written)
        if (same(written, file) && left.stamp === stamp(written)) left.by = document.id;
    return document;
  }

  /**
   * Writes a document: to `path`, or beside the file it came from as `<name>.agent.docx`
   * (`<name>.agent-2.docx`… when that is someone else's).
   */
  async save(document: OpenDocument, path: unknown, format: unknown = "docx"): Promise<ToolResult> {
    if (!Object.hasOwn(FORMATS, String(format)))
      return refusal(`format is one of ${Object.keys(FORMATS).join(", ")}.`);
    const kinds = FORMATS[format as Format];
    const extension = kinds[0] as string;
    let wanted = path;
    if (wanted === undefined || wanted === null) {
      const base = basename(document.file, extname(document.file)).replace(/\.agent(-\d+)?$/i, "");
      const beside = (n: number) =>
        join(dirname(document.file), `${base}.agent${n > 1 ? `-${n}` : ""}${extension}`);
      let n = 1;
      const taken = (file: string) =>
        this.#openAs(file, document) !== undefined ||
        (standing(file) !== "nothing" && !this.#mine(file, document));
      // The first name that is free, or this document's own from an earlier save.
      while (n < 100 && taken(beside(n))) n++;
      // All taken: the last is not the server's to write over for having run out of names.
      if (taken(beside(n)))
        return refusal(
          `The names beside ${shown(this.#rules, document.file)} are taken, up to .agent-${n}${extension}: save with a path.`,
        );
      // Checked as a path given: the folder may not be what it was when the file was opened.
      wanted = shown(this.#rules, beside(n));
    }
    const checked = target(this.#rules, wanted, kinds);
    if (!checked.ok) return refusal(checked.message);
    const file = checked.file;
    // Another open document's own file: writing it would lose that document's saved edits.
    const other = this.#openAs(file, document);
    if (other)
      return refusal(
        `${shown(this.#rules, file)} is open as ${other.id}: saving ${document.id} there would write over it. Save with another path.`,
      );
    let bytes: Uint8Array;
    let dropped: readonly string[] = [];
    try {
      if (format === "docx")
        bytes = await exportDocx(document.session.document(), document.package);
      else {
        const exported = EXPORTS[format as Exported](document.session.document());
        bytes = new TextEncoder().encode(exported.content);
        dropped = exported.dropped;
      }
    } catch (error) {
      const why = error instanceof Error ? oneLine(error.message) : "it could not be written";
      return refusal(`${document.id} could not be saved: ${why}`);
    }
    const written = write(file, bytes, this.#rules.overwrite || this.#mine(file, document));
    if (!written.ok) return refusal(written.message);
    for (const known of this.#written.keys()) if (same(known, file)) this.#written.delete(known);
    this.#written.set(file, { stamp: stamp(file), by: document.id });
    // An export is a copy: the edits are still to save as a .docx.
    if (format === "docx") document.dirty = false;
    const left = dropped.length ? ` It leaves out: ${dropped.join(", ")}.` : "";
    return { text: `Saved ${document.id} as ${shown(this.#rules, file)}.${left}` };
  }

  /**
   * Whether `file` is as `document` wrote it in this run: it may write over it again. Not when
   * another document wrote it since, even one closed now: that would lose its saved edits.
   */
  #mine(file: string, document: OpenDocument): boolean {
    // By `same`: in other capitals (Windows, macOS) it is still the file the server wrote.
    for (const [written, left] of this.#written)
      if (left.stamp !== null && same(written, file) && left.stamp === stamp(file))
        return left.by === document.id;
    return false;
  }

  /** The other open document read from `file`, whose saved edits a save there would lose. */
  #openAs(file: string, document: OpenDocument): OpenDocument | undefined {
    return [...this.#open.values()].find((d) => d !== document && same(d.file, file));
  }

  close(document: OpenDocument, discard: boolean): ToolResult {
    if (document.dirty && !discard)
      return refusal(
        `${document.id} has changes that are not saved. Save it first, or close it with discard: true to lose them.`,
      );
    this.#open.delete(document.id);
    return { text: `Closed ${document.id}.` };
  }

  list(): ToolResult {
    const all = [...this.#open.values()];
    if (!all.length) return { text: "No document is open." };
    return {
      text: all
        .map(
          (d) => `${d.id}: ${shown(this.#rules, d.file)}${d.dirty ? " (changes not saved)" : ""}`,
        )
        .join("\n"),
    };
  }

  /** `file` as a model is told it. */
  name(document: OpenDocument): string {
    return shown(this.#rules, document.file);
  }
}
