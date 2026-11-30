/**
 * SmartArt drawn (40.3, ADR-0022): a `graphic`'s `drawing`, Word's cached `dsp:drawing` as
 * `@folijs/docx` read it, as SVG in its box: each shape through Phase 34's shapes (`shapeSvg`:
 * its geometry, fill, gradient and line) at its place, turned and flipped, and its text in its
 * text box, wrapped to it. Resized, the drawing is scaled to the graphic's box (Word lays it out
 * anew on opening).
 */

import { measure } from "./charts.js";
import { shapeSvg } from "./shapes.js";

const SVG = "http://www.w3.org/2000/svg";
const EMU_PER_PX = 9525;
const PX_PER_PT = 96 / 72;

interface Run {
  text: string;
  size?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}
interface Paragraph {
  align?: string;
  spacing?: number;
  indent?: number;
  bullet?: string;
  runs: Run[];
}
interface Shape extends Record<string, unknown> {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number;
  text?: Paragraph[];
  textBox?: { x: number; y: number; width: number; height: number; rotation?: number };
  inset?: { left?: number; top?: number; right?: number; bottom?: number };
  verticalAlign?: string;
  font?: string;
}
/**
 * SmartArt's cached drawing as the model holds it (core's `checkDiagram`).
 * @internal
 */
export interface Diagram {
  width: number;
  height: number;
  shapes: Shape[];
}

const el = (doc: Document, name: string, attrs: Record<string, string | number> = {}) => {
  const e = doc.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  return e;
};

/** A line of a paragraph: its pieces (a run's words), each with its run's look. */
type Piece = { text: string; run: Run; width: number };

/** A paragraph's runs broken into lines no wider than `width` px (a word longer is its own). */
function lines(paragraph: Paragraph, width: number, font: string | undefined): Piece[][] {
  const out: Piece[][] = [[]];
  let used = 0;
  const words: { text: string; run: Run }[] = [];
  for (const run of paragraph.runs)
    for (const part of run.text.split(/(\s+|\n)/)) if (part) words.push({ text: part, run });
  for (const word of words) {
    const line = out[out.length - 1] as Piece[];
    if (word.text === "\n") {
      out.push([]);
      used = 0;
      continue;
    }
    const size = ((word.run.size ?? 1800) / 100) * PX_PER_PT;
    const w = measure(word.text, size, font, word.run.bold);
    if (/^\s+$/.test(word.text)) {
      if (line.length) {
        line.push({ ...word, width: w });
        used += w;
      }
      continue;
    }
    if (used + w > width && line.length) {
      // Trailing spaces do not count.
      while (line.length && /^\s+$/.test((line[line.length - 1] as Piece).text)) line.pop();
      out.push([{ ...word, width: w }]);
      used = w;
    } else {
      line.push({ ...word, width: w });
      used += w;
    }
  }
  return out;
}

/**
 * A shape's text in its text box (px of the drawing), wrapped, aligned, set where its anchor says.
 * `budget` counts the words a drawing may still set (an untrusted one may hold millions).
 */
function textOf(shape: Shape, doc: Document, budget: { words: number }): SVGElement | null {
  const paragraphs: Paragraph[] = [];
  for (const paragraph of shape.text ?? []) {
    const words = paragraph.runs.reduce((n, r) => n + r.text.length, 0);
    if (budget.words <= 0) break;
    budget.words -= words;
    paragraphs.push(paragraph);
  }
  if (!paragraphs.length) return null;
  const box = shape.textBox ?? { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
  const inset = shape.inset ?? {};
  const left = (box.x + (inset.left ?? 91_440)) / EMU_PER_PX;
  const top = (box.y + (inset.top ?? 45_720)) / EMU_PER_PX;
  const width = Math.max(
    (box.width - (inset.left ?? 91_440) - (inset.right ?? 91_440)) / EMU_PER_PX,
    1,
  );
  const height = Math.max(
    (box.height - (inset.top ?? 45_720) - (inset.bottom ?? 45_720)) / EMU_PER_PX,
    1,
  );
  const group = el(doc, "g");
  // Laid out first: each line's height (its largest size, the paragraph's spacing).
  const laid: {
    pieces: Piece[];
    height: number;
    size: number;
    paragraph: Paragraph;
    first: boolean;
  }[] = [];
  for (const paragraph of paragraphs) {
    const indent = (paragraph.indent ?? 0) / EMU_PER_PX;
    const broken = lines(paragraph, width - indent, shape.font);
    broken.forEach((pieces, i) => {
      const size = Math.max(
        ...(pieces.length ? pieces : paragraph.runs.slice(0, 1).map((run) => ({ run }))).map(
          (p) => ((p.run.size ?? 1800) / 100) * PX_PER_PT,
        ),
        1,
      );
      laid.push({
        pieces,
        size,
        height: size * 1.2 * ((paragraph.spacing ?? 100_000) / 100_000),
        paragraph,
        first: i === 0,
      });
    });
  }
  const total = laid.reduce((sum, l) => sum + l.height, 0);
  let y =
    shape.verticalAlign === "center"
      ? top + (height - total) / 2
      : shape.verticalAlign === "bottom"
        ? top + height - total
        : top;
  for (const line of laid) {
    const indent = (line.paragraph.indent ?? 0) / EMU_PER_PX;
    const lineWidth = line.pieces.reduce((sum, p) => sum + p.width, 0);
    const room = width - indent;
    const align = line.paragraph.align;
    let x =
      left +
      indent +
      (align === "center" ? (room - lineWidth) / 2 : align === "right" ? room - lineWidth : 0);
    // The baseline: four fifths of the line's font size below its top, the spacing above.
    const baseline = y + line.height - line.size * 0.3;
    if (line.first && line.paragraph.bullet) {
      const first = line.paragraph.runs[0];
      const bullet = el(doc, "text", {
        x: left + indent - line.size * 0.8,
        y: baseline,
        "font-size": line.size,
        fill: `#${first?.color ?? "000000"}`,
        ...(shape.font ? { "font-family": shape.font } : {}),
      });
      bullet.textContent = line.paragraph.bullet;
      group.append(bullet);
    }
    for (const piece of line.pieces) {
      if (!/^\s+$/.test(piece.text)) {
        const t = el(doc, "text", {
          x,
          y: baseline,
          "font-size": ((piece.run.size ?? 1800) / 100) * PX_PER_PT,
          fill: `#${piece.run.color ?? "000000"}`,
          "xml:space": "preserve",
          ...(piece.run.bold ? { "font-weight": "bold" } : {}),
          ...(piece.run.italic ? { "font-style": "italic" } : {}),
          ...(shape.font ? { "font-family": shape.font } : {}),
        });
        t.textContent = piece.text;
        group.append(t);
      }
      x += piece.width;
    }
    y += line.height;
  }
  const turn = (box.rotation ?? 0) / 60_000;
  if (turn) {
    const cx = (box.x + box.width / 2) / EMU_PER_PX;
    const cy = (box.y + box.height / 2) / EMU_PER_PX;
    group.setAttribute("transform", `rotate(${turn} ${cx} ${cy})`);
  }
  return group;
}

/**
 * The SVG drawing of SmartArt `diagram` in a `w` by `h` px box: its shapes, scaled from the
 * drawing's space to the box.
 * @internal
 */
export function diagramSvg(diagram: Diagram, w: number, h: number, doc: Document): SVGSVGElement {
  const svg = el(doc, "svg", {
    width: w,
    height: h,
    "aria-hidden": "true",
    focusable: "false",
  }) as SVGSVGElement;
  svg.style.overflow = "visible";
  const sx = diagram.width > 0 ? w / (diagram.width / EMU_PER_PX) : 1;
  const sy = diagram.height > 0 ? h / (diagram.height / EMU_PER_PX) : 1;
  // Characters a drawing sets at most: SmartArt holds a few words per shape.
  const budget = { words: 20_000 };
  const all = el(doc, "g", sx !== 1 || sy !== 1 ? { transform: `scale(${sx} ${sy})` } : {});
  for (const shape of diagram.shapes) {
    const x = shape.x / EMU_PER_PX;
    const y = shape.y / EMU_PER_PX;
    const drawn = shapeSvg(shape, doc);
    // Nested in the drawing at its place (the shape's own SVG has its box's size).
    drawn.removeAttribute("style");
    drawn.setAttribute("x", String(x));
    drawn.setAttribute("y", String(y));
    drawn.setAttribute("overflow", "visible");
    const turn = (shape.rotation ?? 0) / 60_000;
    const holder = el(
      doc,
      "g",
      turn
        ? {
            transform: `rotate(${turn} ${x + shape.width / EMU_PER_PX / 2} ${y + shape.height / EMU_PER_PX / 2})`,
          }
        : {},
    );
    holder.append(drawn);
    all.append(holder);
    const text = textOf(shape, doc, budget);
    if (text) all.append(text);
  }
  svg.append(all);
  return svg;
}
