/**
 * Charts and SmartArt back to DrawingML (Phase 40, ADR-0022): a `graphic` node is its
 * `w:drawing` as read, with only what the model changed written into it: its frame (size,
 * position, wrapping: `frameEdits`), its alt text and title, and a new id when another drawing
 * of the document has its id (a copy). Unchanged, it comes back byte for byte; its chart or
 * diagram parts are the package's, never touched. A copy (a second drawing naming the same parts:
 * Word does not open that) gets copies of its parts, and of what they relate to, of its own.
 */
import { R } from "../import/ooxml.js";
import { WP } from "../import/pictures.js";
import { DocxError } from "../package.js";
import type { XmlElement } from "../xml.js";
import { applyEdits, attrOf, type Edit, frameEdits, setAttr } from "./frames.js";
import type { Media } from "./pictures.js";
import { escapeAttribute, fragment, type Namespaces } from "./xmlout.js";

type Json = Record<string, unknown>;

const WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";

const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

/**
 * The relationship attributes naming the graphic's parts: a chart's `c:chart r:id`, a diagram's
 * `dgm:relIds` `r:dm`, `r:lo`, `r:qs`, `r:cs` (not a click's hyperlink on its frame).
 */
function partAttributes(
  el: XmlElement,
  out: { element: XmlElement; attr: XmlElement["attributes"][number] }[] = [],
) {
  if ((el.ns === CHART && el.local === "chart") || (el.ns === DIAGRAM && el.local === "relIds"))
    for (const attr of el.attributes) if (attr.ns === R) out.push({ element: el, attr });
  for (const c of el.children) if (c.kind === "element") partAttributes(c, out);
  return out;
}

/**
 * A part's relationships as a graphic's drawing needs them.
 * @internal
 */
export interface GraphicRelations {
  /** Relationship `id` of the part: its type and the part it points to, if it has one. */
  relationship(id: string): { type: string; partName?: string | undefined } | undefined;
  /** A new relationship of `type` from the part to part `partName`; its id. */
  add(type: string, partName: string): string;
}

const RELS = "application/vnd.openxmlformats-package.relationships+xml";
/** What each relationship attribute of a chart's or diagram's graphic must point to. */
const TYPES: Record<string, RegExp> = {
  id: /\/chart$/,
  dm: /\/diagramData$/,
  lo: /\/diagramLayout$/,
  qs: /\/diagramQuickStyle$/,
  cs: /\/diagramColors$/,
};
const DRAWING_REL = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

/** `/word/charts/_rels/chart1.xml.rels` for `/word/charts/chart1.xml`. */
function relsName(name: string): string {
  const slash = name.lastIndexOf("/");
  return `${name.slice(0, slash)}/_rels/${name.slice(slash + 1)}.rels`;
}

/** A part name beside `name` that neither the package nor the export has: `foli-chart1-2.xml`. */
function freeName(name: string, media: Media): string {
  const slash = name.lastIndexOf("/");
  const dot = name.lastIndexOf(".");
  const stem = name.slice(slash + 1, dot > slash ? dot : undefined);
  const ext = dot > slash ? name.slice(dot) : "";
  const taken = (n: string) =>
    !!media.pkg?.part(n) || media.added.some((p) => p.name.toLowerCase() === n.toLowerCase());
  let i = 1;
  while (taken(`${name.slice(0, slash)}/foli-${stem}-${i}${ext}`)) i++;
  return `${name.slice(0, slash)}/foli-${stem}-${i}${ext}`;
}

/** `to` as a relative target from part `from`, as Word writes one (`../embeddings/x.xlsx`). */
function targetFrom(from: string, to: string): string {
  const a = from.split("/").slice(1, -1);
  const b = to.split("/").slice(1);
  let same = 0;
  while (same < a.length && same < b.length - 1 && a[same] === b[same]) same++;
  return [...a.slice(same).map(() => ".."), ...b.slice(same)].join("/");
}

/**
 * What a chart's or a diagram's part owns, and is copied with it: its workbook, style, colors,
 * theme override, drawn shapes and pictures, and a diagram's drawing (never the document).
 */
const OWNED =
  /\/(package|oleObject|chartStyle|chartColorStyle|themeOverride|chartUserShapes|image|diagramDrawing)$/;

/**
 * A copy of package part `name` added to the export under a new name, and of the parts it owns
 * (`OWNED`, two levels down at most; once each, `copies` by the package's spelling of the name);
 * its new name.
 */
function copyPart(name: string, media: Media, copies: Map<string, string>, depth = 0): string {
  const pkg = media.pkg;
  const part = pkg?.part(name);
  if (!pkg || !part) throw new DocxError(`${name}: a graphic's part is not in its package`);
  const known = copies.get(part.name);
  if (known) return known;
  const fresh = freeName(part.name, media);
  copies.set(part.name, fresh);
  media.added.push({ name: fresh, data: part.data, contentType: part.contentType });
  const rels = pkg.relationships(part.name);
  if (rels.length) {
    const entries = rels.map((r) => {
      const target =
        r.external || !r.partName || !pkg.part(r.partName) || depth >= 2 || !OWNED.test(r.type)
          ? r.external || !r.partName || !pkg.part(r.partName)
            ? r.target
            : targetFrom(fresh, (pkg.part(r.partName) as { name: string }).name)
          : targetFrom(fresh, copyPart(r.partName, media, copies, depth + 1));
      return `<Relationship Id="${escapeAttribute(r.id)}" Type="${escapeAttribute(r.type)}" Target="${escapeAttribute(target)}"${r.external ? ' TargetMode="External"' : ""}/>`;
    });
    media.added.push({
      name: relsName(fresh),
      data: new TextEncoder().encode(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.join("")}</Relationships>`,
      ),
      contentType: RELS,
    });
  }
  return fresh;
}

const isRecord = (v: unknown): v is Json => typeof v === "object" && v !== null;

const kid = (el: XmlElement | undefined, ns: string, local: string) =>
  el?.children.find(
    (c): c is XmlElement => c.kind === "element" && c.ns === ns && c.local === local,
  );

/**
 * The `w:drawing` of graphic `attrs` in part `part`: its `ext` with the model's frame, alt text
 * and title. A second drawing of the same chart or diagram parts in a part (a copy) is refused:
 * Word does not open a file with one.
 * @internal
 */
export function graphicXml(
  attrs: Json,
  namespaces: Namespaces,
  media: Media,
  part: string,
  relations: GraphicRelations,
): string {
  const { element, source } = fragment(String(attrs.ext), namespaces);
  const frame = kid(element, WP, "inline") ?? kid(element, WP, "anchor");
  if (!frame) return String(attrs.ext);
  const edits: Edit[] = [];
  // Its parts: a chart's, or a diagram's data, of the kind they are named (else it was read in
  // another package); a diagram's layout, style and colors as they are (import needs none).
  const named = partAttributes(element).filter(({ attr }) => {
    const rel = relations.relationship(attr.value);
    const wanted = TYPES[attr.local];
    const found = !!rel?.partName && !!media.pkg?.part(rel.partName) && !!wanted?.test(rel.type);
    if (!found && (attr.local === "id" || attr.local === "dm"))
      throw new DocxError(
        `A chart or SmartArt graphic refers to a part this document does not have (${attr.value}): it was read from another document`,
      );
    return found;
  });
  const copy = named.some(({ attr }) => media.graphicParts.has(`${part}|${attr.value}`));
  if (copy) {
    // A copy: its parts copied, related to this part anew.
    const copies = new Map<string, string>();
    let drawing: { from: string; to: string } | undefined;
    if (attrs.kind === "smartArt") {
      // Word's cached drawing: named by the data part's `dsp:dataModelExt`, related to this part.
      const data = named.find(({ attr }) => attr.local === "dm");
      const dataPart = data && relations.relationship(data.attr.value)?.partName;
      const text = dataPart ? (media.pkg?.text(dataPart) ?? "") : "";
      const from = /\bdataModelExt\b[^>]*\brelId="([^"]+)"/.exec(text)?.[1];
      const drawingPart = from ? relations.relationship(from)?.partName : undefined;
      if (from && drawingPart) {
        const to = relations.add(DRAWING_REL, copyPart(drawingPart, media, copies));
        drawing = { from, to };
      }
    }
    for (const { element: el, attr } of named) {
      const rel = relations.relationship(attr.value) as { type: string; partName: string };
      const fresh = copyPart(rel.partName, media, copies);
      if (attr.local === "id" && isRecord(attrs.chart))
        media.charts.push({ part: fresh, chart: attrs.chart });
      if (drawing && attr.local === "dm") {
        // The copied data part names the copied drawing.
        const added = media.added.find((p) => p.name === fresh);
        if (added)
          added.data = new TextEncoder().encode(
            new TextDecoder()
              .decode(added.data)
              .replace(
                /(\bdataModelExt\b[^>]*\brelId=")([^"]+)"/,
                (all, start: string, id: string) =>
                  id === drawing?.from ? `${start}${drawing.to}"` : all,
              ),
          );
      }
      setAttr(source, el, attr.local, relations.add(rel.type, fresh), edits, R);
    }
  } else
    for (const { attr } of named) {
      media.graphicParts.add(`${part}|${attr.value}`);
      const chartPart = relations.relationship(attr.value)?.partName;
      if (attr.local === "id" && chartPart && isRecord(attrs.chart))
        media.charts.push({ part: chartPart, chart: attrs.chart });
    }
  const docPr = kid(frame, WP, "docPr");
  for (const [local, value] of [
    ["descr", attrs.alt],
    ["title", attrs.title],
  ] as const) {
    const wanted = typeof value === "string" ? value : undefined;
    if (attrOf(docPr, local)?.value !== wanted) setAttr(source, docPr, local, wanted, edits);
  }
  const id = attrOf(docPr, "id")?.value;
  if (!media.claim(id !== undefined && /^\d+$/.test(id) ? Number(id) : undefined)) {
    // A copy (pasted twice): its own id, Word's anchor ids left to Word.
    setAttr(source, docPr, "id", String(media.freshId()), edits);
    setAttr(source, frame, "anchorId", undefined, edits, WP14);
    setAttr(source, frame, "editId", undefined, edits, WP14);
  }
  const shift = edits.reduce((sum, e) => sum + e.text.length - (e.to - e.from), 0);
  const inner = edits.length
    ? applyEdits(source, edits).slice(element.start, element.end + shift)
    : String(attrs.ext);
  // The frame last: it may be written anew from its children (in line or floating).
  const float = attrs.float && typeof attrs.float === "object" ? (attrs.float as Json) : null;
  const framed = fragment(inner, namespaces);
  const outer = kid(framed.element, WP, "inline") ?? kid(framed.element, WP, "anchor");
  const frameChanges: Edit[] = [];
  if (outer)
    frameEdits(
      framed.source,
      outer,
      float,
      String(attrs.width),
      String(attrs.height),
      frameChanges,
    );
  if (!frameChanges.length) return inner;
  const grown = frameChanges.reduce((sum, e) => sum + e.text.length - (e.to - e.from), 0);
  return applyEdits(framed.source, frameChanges).slice(
    framed.element.start,
    framed.element.end + grown,
  );
}
