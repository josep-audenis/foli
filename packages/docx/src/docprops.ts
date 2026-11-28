/**
 * The document's properties (37.3, schema 14): `docProps/core.xml`, the package's core
 * properties (OPC part 2). Read into the envelope's `properties`; written back into the part,
 * which keeps what Foli does not model (`cp:revision`, `cp:contentStatus`…) as it was.
 */
import type { DocumentPropertiesJSON } from "@folijs/core";
import { checkProperties } from "@folijs/core/internal";
import { escapeText } from "./export/xmlout.js";
import type { XmlElement } from "./xml.js";

/** @internal */
export const CORE_PROPERTIES_REL =
  "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
/** @internal */
export const CORE_PROPERTIES_TYPE = "application/vnd.openxmlformats-package.core-properties+xml";

const CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DC = "http://purl.org/dc/elements/1.1/";
const DCTERMS = "http://purl.org/dc/terms/";
const XSI = "http://www.w3.org/2001/XMLSchema-instance";

/** Each modelled property: its element's namespace, conventional prefix and local name. */
const ELEMENTS: readonly [keyof DocumentPropertiesJSON, string, string, string][] = [
  ["title", DC, "dc", "title"],
  ["subject", DC, "dc", "subject"],
  ["creator", DC, "dc", "creator"],
  ["keywords", CP, "cp", "keywords"],
  ["description", DC, "dc", "description"],
  ["category", CP, "cp", "category"],
  ["lastModifiedBy", CP, "cp", "lastModifiedBy"],
  ["created", DCTERMS, "dcterms", "created"],
  ["modified", DCTERMS, "dcterms", "modified"],
];
const DATES = new Set<keyof DocumentPropertiesJSON>(["created", "modified"]);

const textOf = (element: XmlElement): string =>
  element.children.map((c) => (c.kind === "text" ? c.text : "")).join("");

const find = (root: XmlElement, ns: string, local: string) =>
  root.children.find(
    (c): c is XmlElement => c.kind === "element" && c.ns === ns && c.local === local,
  );

/**
 * The properties `core.xml` gives (its root `root`): each modelled element with text, its text
 * (an empty one, as Word writes them, is none). One the document cannot hold (a date W3CDTF
 * allows but not as a date-time, `2026-11`) is read as none: the element stays as it is.
 * @internal
 */
export function readProperties(root: XmlElement): DocumentPropertiesJSON {
  const out: DocumentPropertiesJSON = {};
  for (const [key, ns, , local] of ELEMENTS) {
    const element = find(root, ns, local);
    const value = element ? textOf(element).trim() : "";
    if (!value || checkProperties({ [key]: value })) continue;
    out[key] = value;
  }
  return out;
}

/** The prefix `root` binds to `ns`, if any. */
function prefixOf(root: XmlElement, ns: string): string | undefined {
  for (const a of root.attributes) if (a.prefix === "xmlns" && a.value === ns) return a.local;
  return undefined;
}

/** A modelled element anew: its prefix bound where the root does not bind it. */
function elementXml(
  root: XmlElement | undefined,
  key: keyof DocumentPropertiesJSON,
  ns: string,
  prefix: string,
  local: string,
  value: string,
): string {
  const own = root ? prefixOf(root, ns) : prefix;
  const name = `${own ?? prefix}:${local}`;
  let attributes = own === undefined ? ` xmlns:${prefix}="${ns}"` : "";
  if (DATES.has(key)) {
    const xsi = root ? prefixOf(root, XSI) : "xsi";
    attributes +=
      xsi === undefined
        ? ` xmlns:xsi="${XSI}" xsi:type="${name.split(":")[0]}:W3CDTF"`
        : ` ${xsi}:type="${own ?? prefix}:W3CDTF"`;
  }
  return value ? `<${name}${attributes}>${escapeText(value)}</${name}>` : `<${name}${attributes}/>`;
}

/**
 * `core.xml` saying `wanted`: unchanged while it already does (read as `readProperties` reads
 * it); else each modelled element that differs given the wanted text (emptied for none), a
 * missing one added before the end tag, the rest of the part as it was.
 * @internal
 */
export function withProperties(
  source: string,
  root: XmlElement,
  wanted: DocumentPropertiesJSON,
): string {
  const now = readProperties(root);
  if (ELEMENTS.every(([key]) => (now[key] ?? "") === (wanted[key] ?? ""))) return source;
  const edits: { start: number; end: number; text: string }[] = [];
  let added = "";
  for (const [key, ns, prefix, local] of ELEMENTS) {
    const value = wanted[key] ?? "";
    if ((now[key] ?? "") === value) continue;
    const element = find(root, ns, local);
    if (element && DATES.has(key) && !value) {
      // An empty W3CDTF date is no date: the element goes.
      edits.push({ start: element.start, end: element.end, text: "" });
    } else if (element) {
      // Its own tags kept (attributes, prefix); only the text changes.
      const open = source.slice(element.start, element.openEnd);
      const start = element.openEnd === element.end ? open.replace(/\s*\/>$/, ">") : open;
      edits.push({
        start: element.start,
        end: element.end,
        text: `${start}${escapeText(value)}</${element.name}>`,
      });
    } else if (value) added += elementXml(root, key, ns, prefix, local, value);
  }
  let out = source;
  if (added) {
    const at = root.openEnd === root.end ? root.end : root.closeStart;
    edits.push(
      root.openEnd === root.end
        ? {
            start: root.start,
            end: root.end,
            text: `${source.slice(root.start, root.end).replace(/\s*\/>$/, ">")}${added}</${root.name}>`,
          }
        : { start: at, end: at, text: added },
    );
  }
  for (const edit of edits.sort((a, b) => b.start - a.start))
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  return out;
}

/** A new `core.xml` saying `properties`. @internal */
export function newPropertiesXml(properties: DocumentPropertiesJSON): string {
  const body = ELEMENTS.filter(([key]) => properties[key])
    .map(([key, ns, prefix, local]) =>
      elementXml(undefined, key, ns, prefix, local, properties[key] as string),
    )
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<cp:coreProperties xmlns:cp="${CP}" xmlns:dc="${DC}" xmlns:dcterms="${DCTERMS}" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="${XSI}">${body}</cp:coreProperties>`;
}
