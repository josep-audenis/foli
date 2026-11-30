/**
 * Word's tab stops on the pages (42.4). A tab is a span (`TAB_ATTR`) holding its "\t"; once its
 * paragraph is laid out, `layoutTabs` makes it an inline block as wide as the gap to the stop it
 * goes to: the paragraph's own stops (`STOPS_ATTR`, resolved through its styles), the hanging
 * indent's implicit stop on the first line, else the document's default stops, measured from the
 * paragraph's left edge (the text margin) as Word measures them. Left, centre, right and decimal
 * stops; a leader is drawn in the gap. The "\t" stays the tab's one text node, so positions,
 * the caret, selection, copying and finding meet the text as it is.
 */

/**
 * Marks the span holding a tab character.
 * @internal
 */
export const TAB_ATTR = "data-foli-tab";
/**
 * A paragraph's element: its stops, `<twips>:<kind>:<leader>` space-separated (bar stops left
 * out: `styleParagraph` draws them), and `|<twips>`, its left indent, when it has a hanging indent.
 * @internal
 */
export const STOPS_ATTR = "data-foli-tabs";

const PX_PER_TWIP = 96 / 1440;

/** A tab stop, its position in twips from the paragraph's left edge. @internal */
export interface Stop {
  position: number;
  kind: string;
  leader: string;
}

/** A paragraph's stops as `STOPS_ATTR` holds them. @internal */
export function stopsAttr(
  tabs: readonly { position: number; kind: string; leader: string | null }[],
  hanging: number | null,
): string {
  const own = tabs
    .filter((t) => t.kind !== "bar" && t.kind !== "clear")
    .map((t) => `${t.position}:${t.kind}:${t.leader ?? "none"}`)
    .join(" ");
  return hanging === null ? own : `${own}|${hanging}`;
}

function parseStops(value: string): { stops: Stop[]; hanging: number | null } {
  const [own = "", hanging] = value.split("|");
  const stops = own
    ? own.split(" ").map((s) => {
        const [position, kind = "left", leader = "none"] = s.split(":");
        return { position: Number(position), kind, leader };
      })
    : [];
  return { stops, hanging: hanging === undefined ? null : Number(hanging) };
}

/**
 * The stop a tab at `x` (twips from the paragraph's left edge) goes to, as Word finds it: the
 * first of the paragraph's stops after it, or of the hanging indent (`hanging`, the left indent,
 * where the first line's text starts); after the last of its own stops, the next default stop
 * (every `interval` twips; Word clears the default stops before a stop of the paragraph's).
 * @internal
 */
export function nextStop(
  x: number,
  stops: readonly Stop[],
  interval: number,
  hanging: number | null = null,
): Stop {
  // A twip's slack: a tab that ends on a stop goes on to the next one.
  const after = x + 1;
  let found: Stop | undefined;
  for (const stop of stops)
    if (stop.position > after && (!found || stop.position < found.position)) found = stop;
  if (hanging !== null && hanging > after && (!found || hanging < found.position))
    found = { position: hanging, kind: "left", leader: "none" };
  if (found) return found;
  const step = interval > 0 ? interval : 720;
  return { position: (Math.floor(after / step) + 1) * step, kind: "left", leader: "none" };
}

/** Font measures per family, at 1px: the baseline's offset from a line's middle, a period's width. */
const metrics = new Map<string, { baseline: number; period: number }>();

/** Measures the families of `tabs` not measured yet (probes added together, read, removed). */
function measureFonts(doc: Document, families: Iterable<string>): void {
  const body = doc.body ?? doc.documentElement;
  const probes = [...new Set(families)]
    .filter((family) => !metrics.has(family))
    .map((family) => {
      const probe = doc.createElement("div");
      const { style } = probe;
      style.position = "absolute";
      style.visibility = "hidden";
      style.fontFamily = family;
      style.fontSize = "100px";
      style.lineHeight = "normal";
      style.whiteSpace = "pre";
      // An empty inline block's bottom is the baseline.
      const baseline = doc.createElement("span");
      baseline.style.display = "inline-block";
      const period = doc.createElement("span");
      period.textContent = ".";
      probe.append(baseline, period);
      body.append(probe);
      return { family, probe, baseline, period };
    });
  for (const { family, probe, baseline, period } of probes) {
    const box = probe.getBoundingClientRect();
    const at = baseline.getBoundingClientRect().bottom - box.top;
    metrics.set(family, {
      baseline: box.height ? (at - box.height / 2) / 100 : 0.3,
      period: period.getBoundingClientRect().width / 100 || 0.25,
    });
  }
  for (const { probe } of probes) probe.remove();
}

/** The decimal separator of a language ("." unless it writes ","). */
const separators = new Map<string, string>();
function decimalOf(element: Element): string {
  const lang = element.closest("[lang]")?.getAttribute("lang") ?? "";
  let found = separators.get(lang);
  if (found === undefined) {
    try {
      found = lang && new Intl.NumberFormat(lang).format(1.5).includes(",") ? "," : ".";
    } catch {
      found = ".";
    }
    separators.set(lang, found);
  }
  return found;
}

/** Whether two client rects share a line. */
const sameLine = (a: DOMRect, b: DOMRect) => a.top < b.bottom - 0.5 && a.bottom > b.top + 0.5;

/**
 * The width of what follows `tab` on its line: up to the next tab (`next`), the decimal
 * separator for a decimal stop, or the line's end.
 */
function following(
  tab: HTMLElement,
  next: HTMLElement | undefined,
  paragraph: HTMLElement,
  line: DOMRect,
  decimal: boolean,
): number {
  const doc = tab.ownerDocument;
  const range = doc.createRange();
  range.setStartAfter(tab);
  if (next) range.setEndBefore(next);
  else range.setEnd(paragraph, paragraph.childNodes.length);
  if (decimal) {
    const separator = decimalOf(tab);
    const walker = doc.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    // From the tab's own "\t" on.
    walker.currentNode = tab.lastChild ?? tab;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!range.intersectsNode(node)) break;
      const at = (node as Text).data.indexOf(separator);
      if (at < 0) continue;
      const char = doc.createRange();
      char.setStart(node, at);
      char.setEnd(node, at + 1);
      const rect = char.getClientRects()[0];
      if (rect && sameLine(rect, line)) return rect.left - line.right;
      break;
    }
  }
  let end = line.right;
  for (const rect of range.getClientRects())
    if (rect.width > 0 && sameLine(rect, line)) end = Math.max(end, rect.right);
  return end - line.right;
}

/** The background that draws a leader in a tab's gap. */
function leaderStyle(
  style: CSSStyleDeclaration,
  leader: string,
  box: { height: number; size: number; family: string },
): void {
  const font = metrics.get(box.family) ?? { baseline: 0.3, period: 0.25 };
  const { size } = box;
  // The baseline, from the box's top: its middle plus the font's offset.
  const baseline = box.height / 2 + font.baseline * size;
  const thin = Math.max(1, size * 0.07);
  let image = "linear-gradient(currentColor, currentColor)";
  let tile = `100% ${thin}px`;
  let top = baseline + size * 0.08;
  let repeat = "no-repeat";
  if (leader === "dot" || leader === "middleDot") {
    const dot = Math.max(1.2, size * 0.09);
    image = `radial-gradient(circle, currentColor ${dot / 2}px, transparent ${dot / 2 + 0.5}px)`;
    tile = `${font.period * size}px ${dot + 1}px`;
    top = (leader === "dot" ? baseline : baseline - size * 0.28) - dot - 0.5;
    repeat = "repeat-x";
  } else if (leader === "hyphen") {
    image = "linear-gradient(to right, currentColor 60%, transparent 60%)";
    tile = `${font.period * size * 1.25}px ${thin}px`;
    top = baseline - size * 0.27;
    repeat = "repeat-x";
  } else if (leader === "heavy") tile = `100% ${Math.max(2, size * 0.12)}px`;
  style.backgroundImage = image;
  style.backgroundSize = tile;
  style.backgroundRepeat = repeat;
  // Anchored at the stop: the dots of tabs to one stop line up, as in Word.
  style.backgroundPosition = `right 0 top ${top}px`;
  style.setProperty("print-color-adjust", "exact");
  style.setProperty("-webkit-print-color-adjust", "exact");
}

const LEADERS = new Set(["dot", "hyphen", "underscore", "heavy", "middleDot"]);

/** A tab as an inline block `width` px wide, its leader drawn (or none). */
function setTab(
  tab: HTMLElement,
  width: number,
  leader?: { kind: string; height: number; size: number; family: string },
): void {
  const { style } = tab;
  style.display = "inline-block";
  style.width = `${width}px`;
  // The "\t" spans the block: the caret after it is at the stop.
  style.tabSize = `${width}px`;
  style.textIndent = "0";
  style.whiteSpace = "pre";
  if (leader && LEADERS.has(leader.kind)) leaderStyle(style, leader.kind, leader);
  else if (style.backgroundImage) {
    for (const property of [
      "background-image",
      "background-size",
      "background-repeat",
      "background-position",
      "print-color-adjust",
      "-webkit-print-color-adjust",
    ])
      style.removeProperty(property);
  }
}

interface Item {
  paragraph: HTMLElement;
  tabs: HTMLElement[];
  stops: Stop[];
  hanging: number | null;
  /** Client px per layout px (a zoomed page). */
  scale?: number;
}

/**
 * Sets the width of every tab in `roots` (laid out, in their final width) to reach its stop
 * (`interval`: the default stops' interval, twips). Each paragraph's tabs go in order, one per
 * round, a round reading every paragraph's next tab then writing their widths: one layout per
 * round, as many rounds as a paragraph has tabs. A tab not shown (inside hidden content) is
 * left empty.
 * @internal
 */
export function layoutTabs(roots: Iterable<Element>, interval: number): void {
  const items = new Map<HTMLElement, Item>();
  for (const root of roots)
    for (const tab of root.querySelectorAll<HTMLElement>(`[${TAB_ATTR}]`)) {
      const paragraph = tab.parentElement?.closest<HTMLElement>(`[${STOPS_ATTR}]`);
      // Hidden text's tab (`display: none`) stays hidden.
      if (!paragraph || tab.style.display === "none") continue;
      let item = items.get(paragraph);
      if (!item) {
        item = { paragraph, tabs: [], ...parseStops(paragraph.getAttribute(STOPS_ATTR) ?? "") };
        items.set(paragraph, item);
      }
      item.tabs.push(tab);
    }
  if (!items.size) return;
  const all = [...items.values()];
  // Leaders are drawn in their fonts' measures.
  const families = new Map<HTMLElement, { family: string; size: number }>();
  for (const item of all) {
    if (!item.stops.some((s) => LEADERS.has(s.leader))) continue;
    for (const tab of item.tabs) {
      const computed = tab.ownerDocument.defaultView?.getComputedStyle(tab);
      families.set(tab, {
        family: computed?.fontFamily ?? "",
        size: Number.parseFloat(computed?.fontSize ?? "") || 16,
      });
    }
  }
  const doc = (all[0] as Item).paragraph.ownerDocument;
  if (families.size)
    measureFonts(
      doc,
      [...families.values()].map((f) => f.family),
    );
  // Every tab empty first: what follows a tab starts where it does.
  for (const item of all) for (const tab of item.tabs) setTab(tab, 0);
  for (let k = 0; ; k++) {
    const now = all.filter((item) => item.tabs.length > k);
    if (!now.length) break;
    const widths = now.map((item) => measureTab(item, k, interval));
    now.forEach((item, i) => {
      const found = widths[i];
      if (!found) return;
      const tab = item.tabs[k] as HTMLElement;
      const font = families.get(tab);
      setTab(
        tab,
        found.width,
        found.leader !== "none" && font
          ? { kind: found.leader, height: found.height, ...font }
          : undefined,
      );
    });
  }
}

/** The `k`th tab's width and leader, read from the layout; null when it is not shown. */
function measureTab(
  item: Item,
  k: number,
  interval: number,
): { width: number; leader: string; height: number } | null {
  const tab = item.tabs[k] as HTMLElement;
  const line = tab.getClientRects()[0];
  if (!line) return null;
  const { paragraph } = item;
  const box = paragraph.getBoundingClientRect();
  item.scale ??= paragraph.offsetWidth ? box.width / paragraph.offsetWidth || 1 : 1;
  const scale = item.scale;
  const x = (line.left - box.left) / scale;
  const stop = nextStop(x / PX_PER_TWIP, item.stops, interval, item.hanging);
  let width = stop.position * PX_PER_TWIP - x;
  if (stop.kind === "right" || stop.kind === "end" || stop.kind === "decimal") {
    const decimal = stop.kind === "decimal";
    width -= following(tab, item.tabs[k + 1], paragraph, line, decimal) / scale;
  } else if (stop.kind === "center")
    width -= following(tab, item.tabs[k + 1], paragraph, line, false) / scale / 2;
  return { width: Math.max(0, width), leader: stop.leader, height: line.height / scale };
}
