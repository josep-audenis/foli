/**
 * Schema v3 to `.docx` (ADR-0005): the parts the editor owns are written from the document
 * (`document.xml`, `styles.xml`, `numbering.xml`, `comments.xml`, `commentsExtended.xml` and
 * the relationships new hyperlinks need); every other part is copied from the original package
 * byte for byte. Without a package, a new one is made.
 */

import {
  type ControlJSON,
  type Extension,
  type FoliDocument,
  type NodeJSON,
  parseDocument,
  type ResourceJSON,
  type SectionJSON,
  type StoryJSON,
  type WatermarkJSON,
} from "@folijs/core";
import { PROTECTION } from "@folijs/core/internal";
import { backgroundXml, noBackground, withBackground } from "../background.js";
import { customToWord } from "../custom.js";
import {
  CORE_PROPERTIES_REL,
  CORE_PROPERTIES_TYPE,
  newPropertiesXml,
  withProperties,
} from "../docprops.js";
import { controlsUsed, packageStories } from "../import/index.js";
import { child, isW, REL, W } from "../import/ooxml.js";
import { noteIds } from "../import/stories.js";
import { DocxError, type DocxPackage, type NewPart, readPackage } from "../package.js";
import { newSettingsXml, withProtection, withSettings, withTrackRevisions } from "../settings.js";
import { readWatermark, watermarkXml } from "../watermark.js";
import { parseXml, type XmlElement } from "../xml.js";
import { deflateEntry, writeZip } from "../zip.js";
import { balanced } from "./balance.js";
import { writeCharts } from "./chartdata.js";
import { blocksXml, type WriteContext } from "./content.js";
import { graphicXml } from "./graphics.js";
import {
  commentsExtendedXml,
  commentsXml,
  notesXml,
  numberingXml,
  type OriginalPart,
  stylesXml,
  wrapPart,
} from "./parts.js";
import { drawingXml, Media, pictureBytes } from "./pictures.js";
import { same, sectionXml } from "./properties.js";
import { textBoxXml } from "./textboxes.js";
import { editedThemeXml, newThemeXml, refreshedColors, themeChanged, themeOfNew } from "./theme.js";
import { adoptKeptTints } from "./tints.js";
import {
  DEFAULT_NAMESPACES,
  declarationsOf,
  escapeAttribute,
  fragment,
  type Namespaces,
  NEW_ROOT_ATTRIBUTES,
  namespacesOf,
  scoped,
  wordScope,
} from "./xmlout.js";

const CT = {
  main: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  styles: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
  numbering: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
  comments: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
  commentsExtended:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
  settings: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
  header: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
  footer: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
  footnotes: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  endnotes: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
  theme: "application/vnd.openxmlformats-officedocument.theme+xml",
  rels: "application/vnd.openxmlformats-package.relationships+xml",
};

/** The parts whose colors may be links to the theme (beside the document, whose type varies). */
const WITH_COLORS: ReadonlySet<string | undefined> = new Set([
  CT.main,
  CT.styles,
  CT.numbering,
  CT.comments,
  CT.header,
  CT.footer,
  CT.footnotes,
  CT.endnotes,
]);

const encoder = new TextEncoder();

/** New relationships of a source part (hyperlink targets), allocated as content is written. */
class Relationships {
  readonly added: { id: string; type: string; target: string; external: boolean }[] = [];
  readonly #ids: Set<string>;
  readonly #byTarget = new Map<string, string>();
  readonly #existing: ReadonlyMap<
    string,
    { type: string; target: string; external: boolean; partName?: string }
  >;
  /** The part each internal relationship points to (resolved, as the package resolves it). */
  readonly #parts = new Map<string, string>();

  constructor(
    existing: readonly {
      id: string;
      type: string;
      target: string;
      external: boolean;
      partName?: string;
    }[],
  ) {
    this.#existing = new Map(existing.map((r) => [r.id, r]));
    for (const r of existing) if (!r.external && r.partName) this.#parts.set(r.id, r.partName);
    this.#ids = new Set(existing.map((r) => r.id));
    for (const r of existing)
      if (r.type === REL.hyperlink && r.external) this.#byTarget.set(r.target, r.id);
  }

  /** Relationship `id` as the part had it, if it did. */
  relationship(id: string): { type: string; external: boolean; partName?: string } | undefined {
    return this.#existing.get(id);
  }

  /** The part relationship `id` points to (one it had, or one added), if internal. */
  target(id: string): string | undefined {
    return this.#parts.get(id);
  }

  /**
   * The relationship to image part `part` (absolute; `target` as this part refers to it):
   * `current` when it is one, else a known or new one. Compared by part, not by the target's
   * text (`/word/media/x.png`, `./media/x.png` and `media/x.png` are one part).
   */
  image(part: string, target: string, current: string | undefined): string {
    const isImage = (id: string) => {
      const r = this.#existing.get(id) ?? this.added.find((a) => a.id === id);
      return r?.type === REL_IMAGE && this.#parts.get(id)?.toLowerCase() === part.toLowerCase();
    };
    if (current !== undefined && isImage(current)) return current;
    for (const id of this.#parts.keys()) if (isImage(id)) return id;
    const id = this.add(REL_IMAGE, target, false);
    this.#parts.set(id, part);
    return id;
  }

  hyperlink(href: string, id: string | undefined): string {
    const own = id === undefined ? undefined : this.#existing.get(id);
    if (own && own.type === REL.hyperlink && own.target === href) return id as string;
    const known = this.#byTarget.get(href);
    if (known) return known;
    return this.add(REL.hyperlink, href, true);
  }

  /** Adds a relationship; `wanted` is its id (a story's), refused if another has it. */
  add(type: string, target: string, external: boolean, wanted?: string): string {
    if (wanted !== undefined && this.#ids.has(wanted))
      throw new DocxError(`Relationship id ${wanted} is already in use`);
    let n = this.#ids.size + 1;
    while (this.#ids.has(`rId${n}`)) n++;
    const id = wanted ?? `rId${n}`;
    this.#ids.add(id);
    this.added.push({ id, type, target, external });
    if (type === REL.hyperlink && external) this.#byTarget.set(target, id);
    return id;
  }

  /** The relationships part with the added ones (`original` the part, if it exists). */
  xml(original: OriginalPart | undefined): string {
    // Its elements are named as its root is (`<rel:Relationships>`).
    const prefix = original?.root.prefix ? `${original.root.prefix}:` : "";
    const entries = this.added
      .map(
        (r) =>
          `<${prefix}Relationship Id="${r.id}" Type="${escapeAttribute(r.type)}" Target="${escapeAttribute(r.target)}"${r.external ? ' TargetMode="External"' : ""}/>`,
      )
      .join("");
    if (original === undefined) {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries}</Relationships>`;
    }
    const { root, source } = original;
    return wrapPart(
      original,
      root.name,
      DEFAULT_NAMESPACES,
      source.slice(root.openEnd, root.closeStart) + entries,
    );
  }
}

const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

function contextFor(
  namespaces: Namespaces,
  relationships: Relationships,
  media: Media,
  source: string,
): WriteContext {
  return {
    namespaces,
    controls: media.controls,
    hyperlink: (href, id) => relationships.hyperlink(href, id),
    picture: (attrs) =>
      drawingXml(
        attrs,
        {
          image: (part, current) => relationships.image(part, relative(source, part), current),
          target: (id) => relationships.target(id),
        },
        namespaces,
        media,
      ),
    graphic: (attrs) =>
      graphicXml(attrs, namespaces, media, source, {
        relationship: (id) => {
          const r = relationships.relationship(id);
          return r && { type: r.type, partName: relationships.target(id) };
        },
        add: (type, partName) => relationships.add(type, relative(source, partName), false),
      }),
    textBox: (attrs, context, shape) => {
      // A shape without text: nothing to write into it.
      if (shape && !attrs.story)
        return textBoxXml(attrs, undefined, context.namespaces, media, true);
      const story = media.doc.stories?.[String(attrs.story)];
      // A box whose story is missing writes the text its file had (none for a new one).
      const blocks =
        story && Object.hasOwn(media.doc.stories ?? {}, String(attrs.story))
          ? (story.content.content ?? [])
          : undefined;
      const kept =
        typeof attrs.ext === "string" && (!blocks || media.unchangedStory(String(attrs.story)));
      const inner = kept ? undefined : blocksXml(blocks ?? [], context);
      return textBoxXml(attrs, inner, context.namespaces, media, shape);
    },
    watermark: (attrs) => {
      const wanted = attrs.watermark as WatermarkJSON;
      const xml = String(attrs.xml ?? "");
      if (xml) {
        const { element } = fragment(xml, namespaces);
        const read = readWatermark(element, {
          relationship: (id) => relationships.relationship(id),
          partOf: (name) => media.pkg?.part(name),
        });
        if (read && same(read, wanted)) return xml;
      }
      return watermarkXml(
        wanted,
        namespaces,
        (key) => {
          const part = media.part(key);
          return relationships.image(part, relative(source, part), undefined);
        },
        media.shapeNumber(),
      );
    },
  };
}

/** `/word/_rels/document.xml.rels` for `/word/document.xml`. */
function relationshipsPartName(source: string): string {
  const slash = source.lastIndexOf("/");
  return `${source.slice(0, slash)}/_rels/${source.slice(slash + 1)}.rels`;
}

/** A part path relative to the main document's folder (`/word/styles.xml` → `styles.xml`). */
function relative(from: string, to: string): string {
  const folder = from.slice(0, from.lastIndexOf("/") + 1);
  return to.startsWith(folder) ? to.slice(folder.length) : to;
}

export interface ExportOptions {
  /**
   * Whether Word records edits as tracked changes (`w:trackRevisions`). Left out: as the
   * document's settings say (`settings.trackRevisions`), else as the original package has it
   * (off in a new one).
   */
  trackRevisions?: boolean;
  /**
   * The bytes of a picture's image the package does not hold and its resource gives no `data:`
   * URL for (an app's upload, by its URL). Undefined: in a browser the resource's web or `blob:`
   * URL is fetched (with no referrer; another site's must allow it by CORS, the page's Content Security
   * Policy by `connect-src`), on a server never.
   * With no bytes, or `null` (do not fetch it), the export fails: it never drops a picture.
   */
  resource?: (
    key: string,
    resource: ResourceJSON,
  ) => Promise<Uint8Array | null | undefined> | Uint8Array | null | undefined;
  /**
   * The custom node and mark types the document may hold (ADR-0008): validated by them, and a
   * node's text in its content control is their `text(attrs)`. A custom type none declares is
   * written as it was read (a `.docx` control's text, else `[type]`).
   */
  extensions?: readonly Extension[];
  /**
   * With `original` a macro-enabled document (`.docm`) or a template (`.dotx`, `.dotm`): written
   * as a plain `.docx` instead, its main part a document's and its VBA project (the project,
   * its data and their relationships) left out. Each part left out is passed to `dropped`.
   */
  asDocument?: boolean;
  /** The parts `asDocument` left out (a `.docm`'s macros): say so to the user. */
  dropped?: (parts: readonly string[]) => void;
}

const DOCUMENT_MAIN =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const VBA = /\/relationships\/vbaProject$/;

/**
 * `pkg`'s macros: the VBA project the main part relates and every part it relates in turn (its
 * data, its signatures), with their relationships parts. What a `.docx` cannot hold.
 */
function macroParts(pkg: DocxPackage): string[] {
  const out = new Set<string>();
  const visit = (source: string, all: boolean) => {
    for (const r of pkg.relationships(source)) {
      if (r.external || !r.partName || out.has(r.partName) || !(all || VBA.test(r.type))) continue;
      out.add(r.partName);
      const rels = relationshipsPartName(r.partName);
      if (pkg.part(rels)) out.add(rels);
      visit(r.partName, true);
    }
  };
  visit(pkg.mainDocument, false);
  return [...out].filter((name) => pkg.part(name));
}

/**
 * The document as a `.docx`. With `original` (the package it was imported from), the parts
 * Foli does not edit come back byte for byte and unchanged elements verbatim.
 */
export async function exportDocx(
  document: FoliDocument,
  original?: DocxPackage,
  options: ExportOptions = {},
): Promise<Uint8Array<ArrayBuffer>> {
  // Custom nodes and marks become tagged content controls first (ADR-0008).
  // A document saved before schema 13 gets the theme tints its elements kept (ADR-0019).
  const parsed = adoptKeptTints(parseDocument(document, { extensions: options.extensions ?? [] }));
  const doc = balanced(withThreadIds(customToWord(parsed, options.extensions), original), original);
  // Before the app is asked for any picture's bytes.
  const reference = original ? undefined : packageReference(doc);
  if (reference) {
    throw new DocxError(
      `The document refers to a part of its original package (${reference}): export it with that package`,
    );
  }
  const referenced = noteReferences(doc);
  const read =
    original && (doc.stories || referenced.modeled.size)
      ? packageStories(
          original,
          Object.keys(doc.stories ?? {}).some((id) => /^textbox:\d+$/.test(id)),
        )
      : { stories: {}, controls: new Map<string, ControlJSON>() };
  const originals: Readonly<Record<string, StoryJSON>> = read.stories;
  // A story is unchanged if its tree is, the controls in it say what they said, and so do the
  // text boxes it holds (Phase 33).
  const unchanged = (id: string): boolean =>
    Object.hasOwn(originals, id) &&
    same(doc.stories?.[id], originals[id]) &&
    [...controlsUsed(doc.stories?.[id])].every((c) =>
      same(doc.controls?.[c], read.controls.get(c)),
    ) &&
    [...boxesIn(doc.stories?.[id])].every((box) => box !== id && unchanged(box));
  // Notes the model does not hold (an unknown `w:type`) stay in their part: they count too.
  const inPart = original && referenced.modeled.size ? noteIds(original) : new Set<string>();
  for (const key of referenced.modeled)
    if (!Object.hasOwn(doc.stories ?? {}, key) && !inPart.has(key))
      throw new DocxError(`A note reference has no note: ${key.slice(0, 64)}`);
  // The parts written from the model: their drawings are the document's own.
  const rewritten = original
    ? [
        original.mainDocument,
        ...original
          .relationships(original.mainDocument)
          .filter(
            (r) =>
              r.partName &&
              (r.type === REL.comments ||
                (doc.stories && Object.hasOwn(doc.stories, r.id) && !unchanged(r.id))),
          )
          .map((r) => r.partName as string),
      ]
    : [];
  const bytes = await pictureBytes(doc, original, options.resource);
  const media = new Media(doc, original, bytes, rewritten);
  // A text box whose story is as read keeps the text its file has (Phase 33).
  media.unchangedStory = unchanged;
  media.styleShadowsUnread =
    typeof document.schemaVersion === "number" && document.schemaVersion < 17;
  media.linksUnread = typeof document.schemaVersion === "number" && document.schemaVersion < 20;
  if (!original) return newPackage(doc, referenced.isReferenced, options, media);
  const written = await intoPackage(
    doc,
    original,
    originals,
    unchanged,
    referenced.isReferenced,
    options,
    media,
  );
  const main = original.part(original.mainDocument)?.contentType;
  if (!options.asDocument || main === DOCUMENT_MAIN) return written;
  // The written package again: the main part's relationships to the macros go with them.
  const out = await readPackage(written);
  const drop = macroParts(out);
  const relsName = relationshipsPartName(out.mainDocument);
  const replace = new Map<string, Uint8Array>();
  if (drop.length && out.part(relsName)) {
    const { root, source } = out.xml(relsName);
    let text = source;
    for (const child of [...root.children].reverse())
      if (
        child.kind === "element" &&
        child.local === "Relationship" &&
        VBA.test(child.attributes.find((a) => a.local === "Type")?.value ?? "")
      )
        text = text.slice(0, child.start) + text.slice(child.end);
    replace.set(relsName, new TextEncoder().encode(text));
  }
  // What a user would miss: the parts, not their relationships parts.
  const said = drop.filter((name) => !name.endsWith(".rels"));
  if (said.length) options.dropped?.(said);
  return out.write(replace, [], { drop, main: DOCUMENT_MAIN });
}

/**
 * The notes the document refers to, as story ids: `modeled` by `noteReference` nodes. `isReferenced`
 * also says yes to every note of a kind that verbatim XML refers to: which one it means is not
 * worth guessing, and removing a note still referred to makes Word refuse the file.
 */
function noteReferences(doc: FoliDocument): {
  modeled: Set<string>;
  isReferenced: (key: string) => boolean;
} {
  const modeled = new Set<string>();
  const verbatim = new Set<string>();
  JSON.stringify([doc.content, doc.comments, doc.stories], (key, value) => {
    if (key === "xml" && typeof value === "string")
      for (const [, kind] of value.matchAll(/(foot|end)noteReference/g))
        verbatim.add(`${kind}note`);
    const node = value as { type?: unknown; attrs?: { story?: unknown } } | null;
    if (node?.type === "noteReference" && typeof node.attrs?.story === "string")
      modeled.add(node.attrs.story);
    return value;
  });
  return {
    modeled,
    isReferenced: (key) => modeled.has(key) || verbatim.has(key.split(":")[0] as string),
  };
}

/** `text` if it is a well-formed part whose `w:` content is WordprocessingML; DocxError if not. */
function checkedPart(name: string, text: string): string {
  let root: XmlElement;
  try {
    root = parseXml(text).root;
  } catch (error) {
    throw new DocxError(`${name}: its namespaces do not fit what is written: ${error}`, {
      cause: error,
    });
  }
  for (const child of root.children)
    if (child.kind === "element" && child.prefix === "w" && child.ns !== W)
      throw new DocxError(`${name}: its w: prefix is not WordprocessingML`);
  return text;
}

const PARA_ID = "w14:paraId";
type Json = Record<string, unknown>;

/** A comment's last paragraph's `w14:paraId`: what `commentsExtended` keys its thread state by. */
function paraIdOf(comment: FoliDocument["comments"][number]): string | undefined {
  const last = comment.content.filter((b) => b.type === "paragraph").at(-1);
  return (last?.attrs?.attributes as Record<string, string> | undefined)?.[PARA_ID];
}

/**
 * The document with a `w14:paraId` on the last paragraph of each comment that is in a thread
 * (a reply, replied to, or resolved) and has none (a comment made in the editor), so its thread
 * state can be written. Unique, below 0x80000000 as Word requires. Not when the comments part
 * cannot declare it (an existing part without the `w14` namespace).
 */
function withThreadIds(doc: FoliDocument, pkg: DocxPackage | undefined): FoliDocument {
  const parents = new Set(doc.comments.map((c) => c.parent).filter((p) => p !== undefined));
  const needs = doc.comments.filter(
    (c) =>
      (c.parent !== undefined || c.done !== undefined || parents.has(c.id)) &&
      !paraIdOf(c) &&
      c.content.some((b) => b.type === "paragraph"),
  );
  if (!needs.length) return doc;
  if (pkg) {
    const name = pkg
      .relationships(pkg.mainDocument)
      .find((r) => r.type === REL.comments && !r.external)?.partName;
    const part = name ? pkg.part(name) : undefined;
    if (
      part &&
      !namespacesOf(pkg.xml(part.name).root, pkg.xml(part.name).source).prefixes.has("w14")
    )
      return doc;
  }
  const used = new Set<string>();
  JSON.stringify(doc, (key, value) => {
    if (key === PARA_ID && typeof value === "string") used.add(value.toUpperCase());
    return value;
  });
  let next = 0x10000000;
  const fresh = () => {
    let id: string;
    do id = (next++).toString(16).toUpperCase().padStart(8, "0");
    while (used.has(id));
    used.add(id);
    return id;
  };
  const copy = structuredClone(doc);
  for (const comment of copy.comments) {
    if (!needs.some((c) => c.id === comment.id) || paraIdOf(comment)) continue;
    const last = comment.content.filter((b) => b.type === "paragraph").at(-1) as { attrs?: Json };
    last.attrs = {
      ...(last.attrs ?? {}),
      attributes: { ...((last.attrs?.attributes as Json) ?? {}), [PARA_ID]: fresh() },
    };
  }
  return copy;
}

/** A free name for a new part: `/word/header1.xml`, `/word/header2.xml`… */
function freePart(stem: string, taken: (name: string) => boolean): string {
  let n = 1;
  while (taken(`/word/${stem}${n}.xml`)) n++;
  return `/word/${stem}${n}.xml`;
}

const HEADER_FOOTER = {
  header: { root: "w:hdr", rel: REL.header, contentType: CT.header },
  footer: { root: "w:ftr", rel: REL.footer, contentType: CT.footer },
} as const;
const NOTES = {
  footnote: { rel: REL.footnotes, contentType: CT.footnotes, name: "/word/footnotes.xml" },
  endnote: { rel: REL.endnotes, contentType: CT.endnotes, name: "/word/endnotes.xml" },
} as const;
const NOTE_KINDS = ["footnote", "endnote"] as const;

async function intoPackage(
  doc: FoliDocument,
  pkg: DocxPackage,
  originals: Readonly<Record<string, StoryJSON>>,
  unchanged: (id: string) => boolean,
  isReferenced: (key: string) => boolean,
  options: ExportOptions,
  media: Media,
): Promise<Uint8Array<ArrayBuffer>> {
  const mainName = pkg.mainDocument;
  const main = pkg.xml(mainName);
  const body = child(main.root, "body");
  if (!body) throw new DocxError(`${mainName}: no w:body`);
  const declared = { ...declarationsOf(main.root), ...declarationsOf(body) };
  if ((declared["xmlns:w"] ?? W) !== W)
    throw new DocxError(`${mainName}: its w: prefix is not WordprocessingML`);
  // Content is written with `w:` and `r:`: where the part does not declare one, the body's start
  // tag does.
  const word = wordScope(
    scoped(
      { ...namespacesOf(main.root, main.source), linksUnread: media.linksUnread },
      declarationsOf(body),
    ),
    main.root,
    body,
  );
  const { namespaces } = word;
  const rels = new Relationships(pkg.relationships(mainName));
  const context = contextFor(namespaces, rels, media, mainName);

  const content = blocksXml(doc.content.content ?? [], context) + bodySection(doc, namespaces);
  const added = word.declare(content);
  const empty = body.openEnd === body.end;
  const open = withBackground(
    main.source.slice(0, empty ? body.end - 2 : body.openEnd - 1),
    main.root,
    body,
    doc.settings?.background,
  );
  const documentXml = `${open}${added}>${content}${empty ? `</${body.name}>${main.source.slice(body.end)}` : main.source.slice(body.closeStart)}`;

  const replace = new Map<string, Uint8Array>();
  const add: NewPart[] = [];
  const set = (name: string, text: string) => {
    // Whatever is rewritten is checked: never an ill-formed part.
    if (pkg.text(name) !== text)
      replace.set(name, encoder.encode(utf8Declaration(checkedPart(name, text))));
  };
  set(mainName, documentXml);
  /** An existing part to write into: `w:` and `r:` in scope, declared by its root where needed. */
  const originalOf = (name: string): { o: OriginalPart; ns: Namespaces } => {
    const { root, source } = pkg.xml(name);
    const scope = wordScope(
      { ...namespacesOf(root, source), linksUnread: media.linksUnread },
      root,
    );
    return { o: { root, source, declare: scope.declare }, ns: scope.namespaces };
  };

  /** The main document's related part of `type`, or a new one at `defaultName`. */
  const part = (
    type: string,
    defaultName: string,
    contentType: string,
    write: (o: OriginalPart | undefined, ns: Namespaces) => string,
    needed: boolean,
  ) => {
    const relationship = pkg.relationships(mainName).find((r) => r.type === type && !r.external);
    const existing = relationship?.partName ? pkg.part(relationship.partName) : undefined;
    if (existing) {
      const { o, ns } = originalOf(existing.name);
      set(existing.name, write(o, ns));
      return existing.name;
    }
    if (!needed) return undefined;
    const pointed = relationship?.partName;
    if (
      pointed &&
      /^\/[^/]/.test(pointed) &&
      !pointed.endsWith("/") &&
      !/\/_rels\/|^\/\[content_types\]\.xml$/i.test(pointed)
    ) {
      // Related, but the package lacks the part: made where the relationship points.
      add.push({ name: pointed, data: encoder.encode(write(undefined, namespaces)), contentType });
      return pointed;
    }
    if (pkg.part(defaultName)) {
      // There, but not related to the document: written in place, then related.
      const { o, ns } = originalOf(defaultName);
      set(defaultName, write(o, ns));
      rels.add(type, relative(mainName, defaultName), false);
      return defaultName;
    }
    add.push({
      name: defaultName,
      data: encoder.encode(write(undefined, namespaces)),
      contentType,
    });
    rels.add(type, relative(mainName, defaultName), false);
    return defaultName;
  };

  part(
    REL.styles,
    "/word/styles.xml",
    CT.styles,
    (o, ns) => stylesXml(doc, o, ns),
    doc.styles.length > 0 || Object.keys(doc.defaults).length > 0,
  );
  const numbered = doc.numbering.abstracts.length + doc.numbering.instances.length > 0;
  part(
    REL.numbering,
    "/word/numbering.xml",
    CT.numbering,
    (o, ns) => numberingXml(doc, o, ns),
    numbered,
  );

  // The theme (Phase 55): a document without one leaves the package's, if any, as it is.
  const { theme } = doc;
  const relatedTo = (type: string) =>
    pkg.relationships(mainName).find((r) => r.type === type && !r.external)?.partName;
  const retheme = !!theme && themeChanged(pkg, relatedTo(REL.theme), theme);
  if (theme && retheme)
    part(
      REL.theme,
      "/word/theme/theme1.xml",
      CT.theme,
      (o) => (o ? editedThemeXml(o.source, o.root, theme) : newThemeXml(theme)),
      true,
    );

  // Comments: their hyperlinks resolve against the comments part's relationships.
  const commentsName = pkg
    .relationships(mainName)
    .find((r) => r.type === REL.comments && !r.external)?.partName;
  const commentRels = new Relationships(commentsName ? pkg.relationships(commentsName) : []);
  const comments = part(
    REL.comments,
    "/word/comments.xml",
    CT.comments,
    (o, ns) =>
      commentsXml(doc, o, contextFor(ns, commentRels, media, commentsName ?? "/word/comments.xml")),
    doc.comments.length > 0,
  );
  if (comments && commentRels.added.length) writeRelationships(comments, commentRels);
  // Replies and resolved state: rewritten only when they changed.
  if (comments && changedThreads(doc, pkg)) {
    part(
      REL.commentsExtended,
      "/word/commentsExtended.xml",
      CT.commentsExtended,
      (o) => commentsExtendedXml(doc, o),
      true,
    );
  }

  // Stories: none in the document (schema v4, or none read) leaves their parts as they are.
  const stories = doc.stories ?? {};
  const ownRelationships = (name: string, existing: boolean) =>
    new Relationships(existing ? pkg.relationships(name) : []);
  const newNames = new Set<string>();
  const writtenStories = new Map<string, string>();
  for (const [id, story] of Object.entries(stories)) {
    if (story.kind !== "header" && story.kind !== "footer") continue;
    const { root, rel, contentType } = HEADER_FOOTER[story.kind];
    const related = pkg.relationships(mainName).find((r) => r.id === id);
    // Only a part this story was read from: an id can name any relationship of the package.
    if (related && (related.type !== rel || !Object.hasOwn(originals, id)))
      throw new DocxError(`Story ${id.slice(0, 64)} has the id of another relationship`);
    if (!related && !/^[A-Za-z_][\w.-]*$/.test(id))
      throw new DocxError(`Not a relationship id: ${id.slice(0, 64)}`);
    const existing = related?.partName ? pkg.part(related.partName) : undefined;
    if (existing && unchanged(id)) continue;
    const name = existing?.name ?? freePart(story.kind, (n) => !!pkg.part(n) || newNames.has(n));
    const { o, ns } = existing ? originalOf(existing.name) : { o: undefined, ns: namespaces };
    const partRels = ownRelationships(name, !!existing);
    // A part two relationships share is written for each: its graphics are not copies.
    media.forgetGraphics(name);
    const inner = blocksXml(story.content.content ?? [], contextFor(ns, partRels, media, name));
    const text = checkedPart(name, wrapPart(o, root, ns, inner));
    // Two relationships can share a part: both stories must then say the same.
    const earlier = writtenStories.get(name);
    if (earlier !== undefined && earlier !== text)
      throw new DocxError(`${name} is shared by stories that differ`);
    writtenStories.set(name, text);
    if (existing) set(name, text);
    else {
      newNames.add(name);
      add.push({ name, data: encoder.encode(text), contentType });
      rels.add(rel, relative(mainName, name), false, id);
    }
    if (partRels.added.length) writeRelationships(name, partRels);
  }
  for (const kind of NOTE_KINDS) {
    const { rel, contentType, name: defaultName } = NOTES[kind];
    const name = pkg.relationships(mainName).find((r) => r.type === rel)?.partName;
    const held = Object.values(stories).some((s) => s.kind === kind);
    if (!name && !held) continue;
    if (name && !doc.stories) continue;
    const target = name ?? defaultName;
    if (name && !isW(pkg.xml(name).root, `${kind}s`)) {
      if (held) throw new DocxError(`${name} is not a ${kind}s part`);
      continue;
    }
    const partRels = ownRelationships(target, !!name);
    const write = (o: OriginalPart | undefined, ns: Namespaces) =>
      notesXml(kind, stories, originals, unchanged, isReferenced, o, {
        ...contextFor(ns, partRels, media, target),
        note: kind,
      });
    part(rel, defaultName, contentType, write, held);
    if (partRels.added.length) writeRelationships(target, partRels);
  }

  const { settings } = doc;
  const protection = doc.controls?.[PROTECTION];
  // The document's switch when not told otherwise (ADR-0012); neither: the package's.
  const trackRevisions = options.trackRevisions ?? settings?.trackRevisions;
  if (trackRevisions !== undefined || settings || protection) {
    part(
      REL.settings,
      "/word/settings.xml",
      CT.settings,
      (o) => {
        if (!o) return newSettingsXml(!!trackRevisions, settings, false, protection);
        const guarded = withProtection(o.source, o.root, protection);
        const source =
          trackRevisions === undefined
            ? guarded
            : withTrackRevisions(guarded, parseXml(guarded).root, trackRevisions);
        return settings ? withSettings(source, parseXml(source).root, settings) : source;
      },
      !!trackRevisions || !!settings || !!protection,
    );
  }

  // The document's properties (37.3): left out, the package's core.xml stays as it is.
  if (doc.properties) {
    const rootRels = new Relationships(pkg.relationships("/"));
    const name = pkg
      .relationships("/")
      .find((r) => r.type === CORE_PROPERTIES_REL && !r.external)?.partName;
    if (name && pkg.part(name)) {
      let text: string;
      try {
        const { root, source } = pkg.xml(name);
        text = withProperties(source, root, doc.properties);
        if (text === source) text = "";
      } catch (error) {
        if (!(error instanceof DocxError)) throw error;
        // A part import could not read (and so read as none): made anew from the document's.
        text = newPropertiesXml(doc.properties);
      }
      if (text) replace.set(name, encoder.encode(utf8Declaration(checkedPart(name, text))));
    } else if (name && /^\/[^/]/.test(name) && !/\/_rels\//.test(name)) {
      // Related, but the package lacks the part: made where the relationship points (OPC
      // allows one core properties relationship).
      if (Object.keys(doc.properties).length)
        add.push({
          name,
          data: encoder.encode(newPropertiesXml(doc.properties)),
          contentType: CORE_PROPERTIES_TYPE,
        });
    } else if (Object.keys(doc.properties).length) {
      let partName = "/docProps/core.xml";
      for (let n = 2; pkg.part(partName) || add.some((p) => p.name === partName); n++)
        partName = `/docProps/core${n}.xml`;
      add.push({
        name: partName,
        data: encoder.encode(newPropertiesXml(doc.properties)),
        contentType: CORE_PROPERTIES_TYPE,
      });
      rootRels.add(CORE_PROPERTIES_REL, relative("/", partName), false);
      writeRelationships("/", rootRels);
    }
  }
  if (rels.added.length) writeRelationships(mainName, rels);
  if (theme && retheme) {
    // The colors beside links to the theme, for readers that do not know themes (Word writes
    // them too), in every part of text, those written above or not.
    const decoder = new TextDecoder();
    const names = new Set([mainName]);
    for (const { partName, external } of pkg.relationships(mainName))
      if (partName && !external && WITH_COLORS.has(pkg.part(partName)?.contentType))
        names.add(partName);
    for (const name of names) {
      const written = replace.get(name);
      const text = written ? decoder.decode(written) : pkg.text(name);
      const now = refreshedColors(text, theme);
      if (now !== text) replace.set(name, encoder.encode(utf8Declaration(now)));
    }
    for (const [i, one] of add.entries())
      if (WITH_COLORS.has(one.contentType))
        add[i] = {
          ...one,
          data: encoder.encode(refreshedColors(decoder.decode(one.data), theme)),
        };
  }
  // Charts whose data or title changed: their parts and workbooks (Phase 45).
  await writeCharts(media, replace);
  add.push(...media.added);
  return pkg.write(replace, add);

  function writeRelationships(source: string, relationships: Relationships): void {
    const relsName = relationshipsPartName(source);
    if (pkg.part(relsName)) set(relsName, relationships.xml(pkg.xml(relsName)));
    else
      add.push({
        name: relsName,
        data: encoder.encode(relationships.xml(undefined)),
        contentType: CT.rels,
      });
  }
}

/** Whether the comments' replies or resolved state differ from what the package says. */
function changedThreads(doc: FoliDocument, pkg: DocxPackage): boolean {
  const extended = pkg
    .relationships(pkg.mainDocument)
    .find((r) => r.type === REL.commentsExtended && !r.external)?.partName;
  const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
  const states = new Map<string, { parent: string | undefined; done: string | undefined }>();
  if (extended && pkg.part(extended)) {
    for (const c of pkg.xml(extended).root.children) {
      if (c.kind !== "element" || c.ns !== W15 || c.local !== "commentEx") continue;
      const get = (local: string) =>
        c.attributes.find((a) => a.ns === W15 && a.local === local)?.value;
      states.set(get("paraId") ?? "", { parent: get("paraIdParent"), done: get("done") });
    }
  }
  const byId = new Map<number, string | undefined>();
  for (const c of doc.comments) if (!byId.has(c.id)) byId.set(c.id, paraIdOf(c));
  const paraId = (id: number | undefined) => (id === undefined ? undefined : byId.get(id));
  for (const comment of doc.comments) {
    const id = paraId(comment.id);
    if (!id) continue;
    const state = states.get(id);
    const done = state?.done === "1" || state?.done === "true" || state?.done === "on";
    if (!state && (comment.done || comment.parent !== undefined)) return true;
    if (
      state &&
      (done !== !!comment.done || (state.parent ?? undefined) !== paraId(comment.parent))
    )
      return true;
  }
  return false;
}

/** A new package: content types, relationships, the document and the parts it needs. */
async function newPackage(
  doc: FoliDocument,
  isReferenced: (key: string) => boolean,
  options: ExportOptions,
  media: Media,
): Promise<Uint8Array<ArrayBuffer>> {
  const rels = new Relationships([]);
  const namespaces = { ...DEFAULT_NAMESPACES, linksUnread: media.linksUnread };
  const context = contextFor(namespaces, rels, media, "/word/document.xml");
  const { ext: _ext, ...color } = doc.settings?.background ?? {};
  const wanted = doc.settings?.background;
  const background = wanted && !noBackground(wanted) ? backgroundXml("w:", color) : "";
  const main = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document ${NEW_ROOT_ATTRIBUTES}>${background}<w:body>${blocksXml(doc.content.content ?? [], context)}${bodySection(doc, namespaces)}</w:body></w:document>`;
  const parts: { name: string; text: string; contentType: string }[] = [
    { name: "/word/document.xml", text: main, contentType: CT.main },
  ];
  const add = (name: string, type: string, contentType: string, text: string) => {
    parts.push({ name, text, contentType });
    rels.add(type, relative("/word/document.xml", name), false);
  };
  add("/word/styles.xml", REL.styles, CT.styles, stylesXml(doc, undefined, namespaces));
  const theme = themeOfNew(doc);
  if (theme) add("/word/theme/theme1.xml", REL.theme, CT.theme, newThemeXml(theme));
  if (doc.numbering.abstracts.length + doc.numbering.instances.length) {
    add(
      "/word/numbering.xml",
      REL.numbering,
      CT.numbering,
      numberingXml(doc, undefined, namespaces),
    );
  }
  for (const [id, story] of Object.entries(doc.stories ?? {})) {
    if (story.kind !== "header" && story.kind !== "footer") continue;
    if (!/^[A-Za-z_][\w.-]*$/.test(id))
      throw new DocxError(`Not a relationship id: ${id.slice(0, 64)}`);
    const { root, rel, contentType } = HEADER_FOOTER[story.kind];
    const name = freePart(story.kind, (n) => parts.some((p) => p.name === n));
    const partRels = new Relationships([]);
    const inner = blocksXml(
      story.content.content ?? [],
      contextFor(namespaces, partRels, media, name),
    );
    parts.push({
      name,
      text: wrapPart(undefined, root, namespaces, inner),
      contentType,
    });
    rels.add(rel, relative("/word/document.xml", name), false, id);
    if (partRels.added.length)
      parts.push({
        name: relationshipsPartName(name),
        text: partRels.xml(undefined),
        contentType: CT.rels,
      });
  }
  for (const kind of NOTE_KINDS) {
    const stories = doc.stories ?? {};
    if (!Object.values(stories).some((s) => s.kind === kind)) continue;
    const { rel, contentType, name } = NOTES[kind];
    const partRels = new Relationships([]);
    add(
      name,
      rel,
      contentType,
      notesXml(kind, stories, {}, () => false, isReferenced, undefined, {
        ...contextFor(namespaces, partRels, media, name),
        note: kind,
      }),
    );
    if (partRels.added.length)
      parts.push({
        name: relationshipsPartName(name),
        text: partRels.xml(undefined),
        contentType: CT.rels,
      });
  }
  if (doc.comments.length) {
    const commentRels = new Relationships([]);
    add(
      "/word/comments.xml",
      REL.comments,
      CT.comments,
      commentsXml(doc, undefined, contextFor(namespaces, commentRels, media, "/word/comments.xml")),
    );
    if (commentRels.added.length)
      parts.push({
        name: "/word/_rels/comments.xml.rels",
        text: commentRels.xml(undefined),
        contentType: CT.rels,
      });
    if (doc.comments.some((c) => paraIdOf(c) && (c.parent !== undefined || c.done !== undefined))) {
      add(
        "/word/commentsExtended.xml",
        REL.commentsExtended,
        CT.commentsExtended,
        commentsExtendedXml(doc, undefined),
      );
    }
  }
  // Always: it says which Word the package is for (not compatibility mode).
  add(
    "/word/settings.xml",
    REL.settings,
    CT.settings,
    newSettingsXml(
      !!(options.trackRevisions ?? doc.settings?.trackRevisions),
      doc.settings,
      true,
      doc.controls?.[PROTECTION],
    ),
  );
  parts.push({
    name: "/word/_rels/document.xml.rels",
    text: rels.xml(undefined),
    contentType: CT.rels,
  });
  // The document's properties (37.3) as the package's core properties.
  const properties =
    doc.properties && Object.keys(doc.properties).length ? doc.properties : undefined;
  if (properties)
    parts.push({
      name: "/docProps/core.xml",
      text: newPropertiesXml(properties),
      contentType: CORE_PROPERTIES_TYPE,
    });
  // The colors beside links as the theme has them now, for readers that do not know themes.
  if (doc.theme)
    for (const one of parts)
      if (WITH_COLORS.has(one.contentType)) one.text = refreshedColors(one.text, doc.theme);
  const overrides = [...parts, ...media.added]
    .filter((p) => p.contentType !== CT.rels)
    .map(
      (p) =>
        `<Override PartName="${escapeAttribute(p.name)}" ContentType="${escapeAttribute(p.contentType)}"/>`,
    )
    .join("");
  const files: [string, string][] = [
    [
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="${CT.rels}"/><Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`,
    ],
    [
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>${properties ? `<Relationship Id="rId2" Type="${CORE_PROPERTIES_REL}" Target="docProps/core.xml"/>` : ""}</Relationships>`,
    ],
    ...parts.map((p): [string, string] => [p.name.slice(1), p.text]),
  ];
  const entries = [];
  for (const [name, text] of files) entries.push(await deflateEntry(name, encoder.encode(text)));
  for (const part of media.added) entries.push(await deflateEntry(part.name.slice(1), part.data));
  return writeZip(entries);
}

/** The body's last section: written when the document has one or read one (an empty `{}` read
 * from nothing is Word's default page, written as no `w:sectPr`). */
function bodySection(doc: FoliDocument, namespaces: Namespaces): string {
  const section = doc.section as Record<string, unknown>;
  return Object.keys(section).length ? sectionXml(section, namespaces) : "";
}

/**
 * Where the document refers to a part of a package by relationship id (headers, footers,
 * pictures and other content kept verbatim): such a document needs that package to export.
 */
function packageReference(doc: FoliDocument): string | undefined {
  const sections = [doc.section, ...(doc.content.content ?? []).map((b) => b.attrs?.section)];
  for (const s of sections) {
    const section = s as
      | { headers?: Record<string, string>; footers?: Record<string, string> }
      | undefined;
    const ids = [
      ...Object.values(section?.headers ?? {}),
      ...Object.values(section?.footers ?? {}),
    ];
    if (ids.some((id) => !doc.stories || !Object.hasOwn(doc.stories, id)))
      return "a header or footer";
  }
  let found: string | undefined;
  JSON.stringify([doc.content, doc.comments, doc.stories], function (this: unknown, key, value) {
    // A watermark is modeled: without its package it is written anew (its image as a picture's).
    if (
      !found &&
      key === "xml" &&
      typeof value === "string" &&
      !(this as { watermark?: unknown }).watermark &&
      /\sr:[A-Za-z]+="/.test(value)
    )
      found = "content kept verbatim";
    // A chart's or SmartArt's parts (Phase 40) are the package's.
    const graphic = value as { type?: string; attrs?: { kind?: unknown } } | null;
    if (!found && graphic?.type === "graphic")
      found = graphic.attrs?.kind === "chart" ? "a chart" : "a SmartArt graphic";
    const link = value as {
      type?: string;
      attrs?: { href?: unknown; attributes?: Record<string, string> };
    };
    // A link with a target gets a new relationship; one without keeps its reference.
    if (
      !found &&
      link?.type === "link" &&
      link.attrs?.href == null &&
      link.attrs?.attributes?.["r:id"]
    ) {
      found = "a hyperlink";
    }
    return value;
  });
  return found;
}

/** A part's text with an encoding declaration of UTF-8, the encoding it is written in. */
function utf8Declaration(text: string): string {
  return text.replace(/^(<\?xml[^?]*?encoding=)(["'])[^"']*\2/, "$1$2UTF-8$2");
}

/** The stories of the text boxes in `content` (Phase 33). */
function boxesIn(content: unknown): Set<string> {
  const out = new Set<string>();
  JSON.stringify(content, (_key, value) => {
    const node = value as { type?: unknown; attrs?: { story?: unknown } } | null;
    if (
      (node?.type === "textBox" || node?.type === "shape") &&
      typeof node.attrs?.story === "string"
    )
      out.add(node.attrs.story);
    return value;
  });
  return out;
}
