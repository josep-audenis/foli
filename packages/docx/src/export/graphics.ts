/**
 * Charts and SmartArt back to DrawingML (Phase 40, ADR-0022): a `graphic` node is its
 * `w:drawing` as read, with only what the model changed written into it: its frame (size,
 * position, wrapping: `frameEdits`), its alt text and title, and a new id when another drawing
 * of the document has its id (a copy). Unchanged, it comes back byte for byte; its chart or
 * diagram parts are the package's, never touched.
 */
import { WP } from "../import/pictures.js";
import type { XmlElement } from "../xml.js";
import { applyEdits, attrOf, type Edit, frameEdits, setAttr } from "./frames.js";
import type { Media } from "./pictures.js";
import { fragment, type Namespaces } from "./xmlout.js";

type Json = Record<string, unknown>;

const WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";

const kid = (el: XmlElement | undefined, ns: string, local: string) =>
  el?.children.find(
    (c): c is XmlElement => c.kind === "element" && c.ns === ns && c.local === local,
  );

/**
 * The `w:drawing` of graphic `attrs`: its `ext` with the model's frame, alt text and title.
 * @internal
 */
export function graphicXml(attrs: Json, namespaces: Namespaces, media: Media): string {
  const { element, source } = fragment(String(attrs.ext), namespaces);
  const frame = kid(element, WP, "inline") ?? kid(element, WP, "anchor");
  if (!frame) return String(attrs.ext);
  const edits: Edit[] = [];
  const docPr = kid(frame, WP, "docPr");
  for (const [local, value] of [
    ["descr", attrs.alt],
    ["title", attrs.title],
  ] as const) {
    const wanted = typeof value === "string" ? value : undefined;
    if (attrOf(docPr, local)?.value !== wanted) setAttr(source, docPr, local, wanted, edits);
  }
  const id = attrOf(docPr, "id")?.value;
  if (!media.claim(id === undefined ? undefined : Number(id))) {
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
