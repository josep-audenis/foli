import {
  type ControlJSON,
  type DocumentPropertiesJSON,
  type FoliDocument,
  parseDocument,
  type ResourceJSON,
  SCHEMA_VERSION,
  type StoryJSON,
  type WordSettingsJSON,
} from "@folijs/core";
import { PROTECTION } from "@folijs/core/internal";
import { readBackground } from "../background.js";
import { customFromWord } from "../custom.js";
import { CORE_PROPERTIES_REL, readProperties } from "../docprops.js";
import {
  DocxError,
  type DocxPackage,
  type ReadPackageOptions,
  type Relationship,
  readPackage,
} from "../package.js";
import { readProtection, readSettings, trackRevisionsOf } from "../settings.js";
import type { XmlElement } from "../xml.js";
import { blocks, type ContentContext, Moves, preservedIn } from "./content.js";
import { child, isW, REL } from "./ooxml.js";
import { comments, numbering, styles, theme } from "./parts.js";
import { section } from "./properties.js";
import { type ImportReport, Recorder } from "./report.js";
import { canonicalStories, noteIds, readStories } from "./stories.js";

export interface DocxImport {
  /** The document in the current schema (v5), validated. */
  readonly document: FoliDocument;
  /**
   * The package it was read from. Export (8.5) writes the parts Foli does not edit back from
   * it, unchanged; keep it with the document.
   */
  readonly package: DocxPackage;
  readonly report: ImportReport;
  /**
   * Whether Word records edits to it as tracked changes (`w:trackRevisions` in its settings).
   * Also the document's `settings.trackRevisions` (schema 7), which the editor and `exportDocx`
   * read: passing it to them is no longer needed.
   */
  readonly trackRevisions: boolean;
}

/** Reads a `.docx` into schema v3, keeping its package for export. */
export async function importDocx(
  bytes: Uint8Array,
  options: ReadPackageOptions = {},
): Promise<DocxImport> {
  return importPackage(await readPackage(bytes, options));
}

/**
 * The document of a package in schema v3: paragraphs with their properties, runs as text with
 * marks, tracked changes, comments, styles, numbering, the theme and sections. Every element
 * Foli does not model is kept verbatim (opaque nodes, `ext`, attribute bags) and counted in the
 * report; a value the model cannot hold stays in its verbatim element and is reported
 * (`unmodeled`); not imported is only what Word recomputes or shows nothing (`dropped`).
 * Every failure is a `DocxError` (or the package's `ZipError`).
 */
export function importPackage(pkg: DocxPackage): DocxImport {
  const report = new Recorder();
  const main = pkg.xml(pkg.mainDocument);
  if (!isW(main.root, "document"))
    throw new DocxError(
      `${pkg.mainDocument}: not a WordprocessingML document (its root is <${main.root.name}>)`,
    );
  const body = child(main.root, "body");
  if (!body) throw new DocxError(`${pkg.mainDocument}: no w:body`);

  const resources = new Map<string, ResourceJSON>();
  const controls = new Map<string, ControlJSON>();
  const notes = noteIds(pkg);
  const contextFor = (part: string, source: string): ContentContext => {
    report.part = part;
    // One lookup table per part: hyperlinks resolve in constant time.
    let byId: Map<string, Relationship> | undefined;
    const relationship = (id: string) => {
      byId ??= new Map(pkg.relationships(part).map((r) => [r.id, r]));
      return byId.get(id);
    };
    // Read once a part, when a text first asks.
    let preserved: WeakSet<XmlElement> | undefined;
    return {
      source,
      report,
      pkg,
      part,
      preserved: (el: XmlElement) => {
        preserved ??= preservedIn(pkg.xml(part).root);
        return preserved.has(el);
      },
      moves: new Moves(),
      relationship,
      resources,
      controls,
      ordinals: { next: 0 },
      notes,
    };
  };
  const related = (
    type: string,
  ): { name: string; root: XmlElement; source: string } | undefined => {
    const relationship = pkg
      .relationships(pkg.mainDocument)
      .find((r) => r.type === type && !r.external);
    const part = relationship?.partName ? pkg.part(relationship.partName) : undefined;
    if (!part) return undefined;
    const xml = pkg.xml(part.name);
    return { name: part.name, root: xml.root, source: xml.source };
  };

  // Text boxes (Phase 33): the body's are `textbox:<n>`, a header's or footer's prefixed by its id.
  const boxes = new Map<string, StoryJSON>();
  const mainContext = {
    ...contextFor(pkg.mainDocument, main.source),
    textBoxes: { stories: boxes, prefix: "textbox:" },
  };
  // The body's section: its last `w:sectPr`, whatever follows it (a bookmark end…).
  const sectPr = body.children
    .filter((c): c is XmlElement => c.kind === "element" && isW(c, "sectPr"))
    .at(-1);
  let content = blocks(body.children, mainContext, sectPr);
  if (content.length === 0) content = [{ type: "paragraph" }];
  const lastSection = sectPr ? section(sectPr, mainContext) : {};

  const stylesPart = related(REL.styles);
  const styled = stylesPart
    ? styles(stylesPart.root, contextFor(stylesPart.name, stylesPart.source))
    : { defaults: {}, styles: [] };
  const numberingPart = related(REL.numbering);
  const numbered = numberingPart
    ? numbering(numberingPart.root, contextFor(numberingPart.name, numberingPart.source))
    : { abstracts: [], instances: [] };
  const themePart = related(REL.theme);
  const themed = themePart
    ? theme(themePart.root, contextFor(themePart.name, themePart.source))
    : undefined;
  const commentsPart = related(REL.comments);
  const extended = related(REL.commentsExtended);
  const commented = commentsPart
    ? comments(
        commentsPart.root,
        extended?.root,
        contextFor(commentsPart.name, commentsPart.source),
      )
    : [];
  const stories = readStories(pkg, contextFor, boxes);
  Object.assign(stories, Object.fromEntries(boxes));
  const usedControls = controlsUsed([content, commented, stories]);
  // A settings part Foli cannot read is kept as it is, and read as saying nothing.
  let trackRevisions = false;
  let settings: WordSettingsJSON | undefined;
  let protection: ControlJSON | undefined;
  try {
    const root = related(REL.settings)?.root;
    trackRevisions = trackRevisionsOf(root);
    settings = readSettings(root);
    protection = readProtection(root);
  } catch (error) {
    if (!(error instanceof DocxError)) throw error;
  }
  const background = readBackground(main.root, main.source);
  if (background) settings = { ...settings, background };
  // The package's core properties (37.3): a part Foli cannot read is kept, read as saying none.
  let properties: DocumentPropertiesJSON | undefined;
  try {
    const name = pkg
      .relationships("/")
      .find((r) => r.type === CORE_PROPERTIES_REL && !r.external)?.partName;
    const read = name && pkg.part(name) ? readProperties(pkg.xml(name).root) : {};
    if (Object.keys(read).length) properties = read;
  } catch (error) {
    if (!(error instanceof DocxError)) throw error;
  }

  let document: FoliDocument;
  try {
    // Controls Foli tagged for custom nodes and marks are those again (ADR-0008).
    document = parseDocument(
      customFromWord({
        schemaVersion: SCHEMA_VERSION,
        section: lastSection,
        ...(settings ? { settings } : {}),
        defaults: styled.defaults,
        styles: styled.styles,
        numbering: numbered,
        ...(themed ? { theme: themed } : {}),
        comments: commented,
        ...(resources.size ? { resources: Object.fromEntries(resources) } : {}),
        ...(Object.keys(stories).length ? { stories } : {}),
        ...(settings ? { settings } : {}),
        ...(properties ? { properties } : {}),
        ...(usedControls.size || protection
          ? {
              controls: {
                ...Object.fromEntries([...controls].filter(([id]) => usedControls.has(id))),
                ...(protection ? { [PROTECTION]: protection } : {}),
              },
            }
          : {}),
        content: { type: "doc", content },
      } as FoliDocument),
    );
  } catch (error) {
    // Each value was checked as it was read; what is left is beyond the model's limits (an
    // element over 16 MiB kept verbatim…). A DocxError like every other import failure.
    throw new DocxError(`Cannot import: ${(error as Error).message}`, { cause: error });
  }
  // A part read through its `mc:AlternateContent` root: what Word leaves out of it, Foli too.
  // shortcut: only the parts import read; one read first by export is not reported here, add a
  // report on export if that ever matters.
  for (const names of pkg.alternateRoots().values()) for (const name of names) report.dropped(name);
  return { document, package: pkg, report: report.report(), trackRevisions };
}

/**
 * The ids of the controls `content` holds (one read but kept verbatim after all has none).
 * @internal
 */
export function controlsUsed(content: unknown): Set<string> {
  const used = new Set<string>();
  JSON.stringify(content, (key, value) => {
    if (key === "controls" && Array.isArray(value)) for (const id of value) used.add(id);
    const node = value as { type?: unknown; attrs?: { id?: unknown } } | null;
    if (node?.type === "controlStart" && typeof node.attrs?.id === "string")
      used.add(node.attrs.id);
    return value;
  });
  return used;
}

/**
 * The package's stories and their controls, as a validated document holds them.
 * @internal
 */
export function packageStories(
  pkg: DocxPackage,
  /** The body's text boxes too. */
  body = false,
): {
  stories: Record<string, StoryJSON>;
  controls: Map<string, ControlJSON>;
} {
  const report = new Recorder();
  const resources = new Map<string, ResourceJSON>();
  const controls = new Map<string, ControlJSON>();
  const stories = canonicalStories(
    pkg,
    (part, source) => {
      const byId = new Map(pkg.relationships(part).map((r) => [r.id, r]));
      // Read once a part, when a text first asks.
      let preserved: WeakSet<XmlElement> | undefined;
      return {
        source,
        report,
        pkg,
        part,
        preserved: (el: XmlElement) => {
          preserved ??= preservedIn(pkg.xml(part).root);
          return preserved.has(el);
        },
        moves: new Moves(),
        relationship: (id) => byId.get(id),
        resources,
        controls,
        ordinals: { next: 0 },
      };
    },
    body,
  );
  return { stories, controls };
}

export type { ImportReport } from "./report.js";
