/**
 * Pictures in pasted HTML (48.2): where each one's image is (in the HTML, on the web, or in the
 * RTF Word puts beside it) and the box shown for one that has none here.
 */
import { lengthOf } from "./clipboard-table.js";

const EMU_PER_PX = 9525;
const PX_PER_TWIP = 1 / 15;

/** An image of pasted HTML, named in the content by `key`. @internal */
export interface PastedPicture {
  key: string;
  /** Its `data:` or web URL; undefined when nothing here can read it (`file:`, `cid:`…). */
  src?: string;
  /** A file of the application the copy was made in (Word's): its image is in the RTF. */
  file?: boolean;
  /** Its alt text: null when it has none, "" when it is decorative. */
  alt: string | null;
  /** The size the HTML gives, in CSS px; one that is missing follows the image's own. */
  width?: number;
  height?: number;
}

/** The first bytes of the image types Word opens, in base64. */
const SIGNATURES: [start: string, type: string][] = [
  ["iVBORw0KGgo", "png"],
  ["/9j/", "jpeg"],
  ["R0lGOD", "gif"],
];

/** A `data:` URL under its bytes' own type: Word writes JPEGs as `data:image/png`. */
function named(src: string): string {
  const found = /^data:image\/[^,]{0,100};base64,\s*/i.exec(src.slice(0, 200))?.[0];
  if (!found) return src;
  const type = SIGNATURES.find(([start]) => src.startsWith(start, found.length))?.[1];
  return type ? `data:image/${type};base64,${src.slice(found.length)}` : src;
}

/** The size a picture with none is drawn at until its image is known, in CSS px. */
const UNKNOWN = 96;

/**
 * An `<img>`'s picture, or null for one that shows nothing: no address, or the one pixel pages
 * and mails are measured with.
 * @internal
 */
export function pictureOf(img: Element, key: string): PastedPicture | null {
  const address = (img.getAttribute("src") ?? "").trim();
  if (!address) return null;
  const style = (img as HTMLElement).style;
  const px = (name: "width" | "height") => {
    const given = lengthOf(style?.[name]) ?? lengthOf(img.getAttribute(name));
    return given?.type === "dxa" ? given.value * PX_PER_TWIP : undefined;
  };
  const width = px("width");
  const height = px("height");
  if ((width !== undefined && width <= 1) || (height !== undefined && height <= 1)) return null;
  const src = address.startsWith("//") ? `https:${address}` : named(address);
  const alt = img.getAttribute("alt");
  return {
    key,
    ...(/^(?:https?:\/\/|data:image\/)/i.test(src) ? { src } : {}),
    ...(/^file:/i.test(src) ? { file: true } : {}),
    alt: alt === null ? null : alt.trim().slice(0, 65_535),
    ...(width ? { width } : {}),
    ...(height ? { height } : {}),
  };
}

/**
 * A picture's size in EMU no wider than `text` twips, from what the HTML gives and, for what it
 * does not, its image's `natural` size.
 * @internal
 */
export function pictureSize(
  { width, height }: Pick<PastedPicture, "width" | "height">,
  text: number,
  natural?: { width: number; height: number },
): { width: number; height: number } {
  const ratio = natural ? natural.width / natural.height : 1;
  const w = width ?? (height !== undefined ? height * ratio : (natural?.width ?? UNKNOWN));
  const h = height ?? (width !== undefined ? width / ratio : (natural?.height ?? UNKNOWN));
  const scale = Math.min(1, (text * PX_PER_TWIP) / w);
  const emu = (px: number) =>
    Math.min(Math.max(Math.round(px * scale * EMU_PER_PX), 1), 20_116_800);
  return { width: emu(w), height: emu(h) };
}

/** A gray pixel: the box where the page has no canvas (tests). */
const GRAY =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGP4DwABAQEAG7buVgAAAABJRU5ErkJggg==";

/**
 * The box shown for a picture whose image is not here, with its alt text: an image of its own,
 * so the document prints and is saved with it, and Word shows the same.
 * @internal
 */
export function pictureBox(
  alt: string,
  size: { width: number; height: number },
  doc: Document,
): string {
  const canvas = doc.createElement("canvas");
  const scale = Math.min(1, 1200 / Math.max(size.width, size.height));
  canvas.width = Math.max(1, Math.round(size.width * scale));
  canvas.height = Math.max(1, Math.round(size.height * scale));
  let context: CanvasRenderingContext2D | null = null;
  try {
    context = canvas.getContext("2d");
  } catch {
    // No canvas here.
  }
  if (!context) return GRAY;
  const { width, height } = canvas;
  context.fillStyle = "#f3f3f3";
  context.fillRect(0, 0, width, height);
  context.strokeStyle = "#8a8a8a";
  context.strokeRect(0.5, 0.5, width - 1, height - 1);
  context.fillStyle = "#444444";
  context.font = "12px sans-serif";
  context.textBaseline = "top";
  let line = "";
  let y = 6;
  const words = alt.slice(0, 1000).split(/\s+/);
  for (const [i, word] of words.entries()) {
    const longer = line ? `${line} ${word}` : word;
    if (line && context.measureText(longer).width > width - 12) {
      if (y + 14 > height) break;
      context.fillText(line, 6, y);
      y += 15;
      line = word;
    } else line = longer;
    if (i === words.length - 1 && y + 14 <= height) context.fillText(line, 6, y);
  }
  const data = canvas.toDataURL("image/png");
  return data.startsWith("data:image/png") ? data : GRAY;
}

/** The image types Word opens; any other a browser shows is drawn again as a PNG. @internal */
export const WORD_IMAGES: ReadonlySet<string> = new Set([
  "image/png",
  "image/jpeg",
  "image/gif",
  "image/bmp",
]);

/** A `data:` URL's media type. @internal */
export const dataType = (src: string) =>
  (/^data:([^;,]{1,100})/i.exec(src)?.[1] ?? "").toLowerCase().replace("image/jpg", "image/jpeg");

/** The end of the RTF group that opens at `start` (past its brace), or -1. */
function groupEnd(rtf: string, start: number): number {
  let depth = 0;
  const token = /[{}]|\\[\s\S]/g;
  token.lastIndex = start;
  for (let match = token.exec(rtf); match; match = token.exec(rtf)) {
    if (match[0] === "{") depth++;
    else if (match[0] === "}" && --depth === 0) return token.lastIndex;
  }
  return -1;
}

/**
 * The pictures of the RTF beside Word's HTML, in order, as `data:` URLs: Word's HTML names files
 * of its own on the person's disk, and the RTF holds their bytes (`\shppict`). Null for one in a
 * format browsers do not show.
 * @internal
 */
export function rtfPictures(rtf: string): (string | null)[] {
  const out: (string | null)[] = [];
  const open = "{\\*\\shppict";
  for (let at = rtf.indexOf(open); at >= 0; at = rtf.indexOf(open, at)) {
    const end = groupEnd(rtf, at);
    if (end < 0) break;
    // In its own group only: a search on to the next would read the rest again for each.
    const own = rtf.slice(at, end);
    at = end;
    const start = own.indexOf("{\\pict");
    if (start < 0) continue;
    // Its settings are groups before the bytes: what follows the last of them is the image.
    const group = own.slice(start + 6, groupEnd(own, start) - 1);
    const type = /\\(png|jpeg)blip/.exec(group)?.[1];
    const digits = group
      .slice(group.lastIndexOf("}") + 1)
      .replace(/\\[a-z]+-?\d*\s?/g, "")
      .replace(/\s+/g, "");
    if (!type || !digits || digits.length % 2 || /[^0-9a-f]/i.test(digits)) {
      out.push(null);
      continue;
    }
    let bytes = "";
    for (let i = 0; i < digits.length; i += 2)
      bytes += String.fromCharCode(Number.parseInt(digits.slice(i, i + 2), 16));
    out.push(`data:image/${type};base64,${btoa(bytes)}`);
  }
  return out;
}
