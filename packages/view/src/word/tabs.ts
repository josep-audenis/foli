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

/**
 * Marks a tab's leader (its kind), and holds its text (`LEADER_TEXT_ATTR`): drawn in the run's
 * font as the generated content of `LEADER_STYLES` (not document text: never read back, copied
 * or found; text, not an image, in a PDF).
 * @internal
 */
export const LEADER_ATTR = "data-foli-leader";
const LEADER_TEXT_ATTR = "data-foli-leader-text";
/** Each leader's character, and the narrowest it is in a font (em): how many fill a gap. */
const LEADER_CHARS: Readonly<Record<string, readonly [string, number]>> = {
  dot: [".", 0.2],
  hyphen: ["-", 0.25],
  underscore: ["_", 0.4],
  heavy: ["_", 0.4],
  middleDot: ["\u00b7", 0.2],
};
/**
 * The leaders' rule: the characters in a box over the tab, ending at its stop (right to left,
 * the overflow clipped on the left), on the tab's own line and baseline. The second `content`
 * has no alternative text: screen readers say nothing of it.
 */
const LEADER_STYLES = `[${LEADER_ATTR}]::before{content:attr(${LEADER_TEXT_ATTR});content:attr(${LEADER_TEXT_ATTR}) / "";display:inline-block;width:100%;margin-right:-100%;vertical-align:top;overflow:hidden;direction:rtl;pointer-events:none;user-select:none;-webkit-user-select:none}[${LEADER_ATTR}=heavy]::before{font-weight:bold}`;

/** The documents and shadow roots that adopted `LEADER_STYLES`. */
const adopted = new WeakSet<Document | ShadowRoot>();

/**
 * Adds `LEADER_STYLES` once to the document or shadow root `node` is in: as a constructed,
 * adopted stylesheet, else (no `adoptedStyleSheets`) a `<style data-foli-leaders>`.
 */
function leaderStyles(node: Node): void {
  const root = node.getRootNode() as Document | ShadowRoot;
  if (root.nodeType !== Node.DOCUMENT_NODE && root.nodeType !== Node.DOCUMENT_FRAGMENT_NODE) return;
  // A constructed stylesheet: a Content Security Policy without 'unsafe-inline' allows it.
  const View = node.ownerDocument?.defaultView as (Window & typeof globalThis) | null;
  if (View?.CSSStyleSheet && Array.isArray(root.adoptedStyleSheets)) {
    if (adopted.has(root)) return;
    const sheet = new View.CSSStyleSheet();
    sheet.replaceSync(LEADER_STYLES);
    root.adoptedStyleSheets = [...root.adoptedStyleSheets, sheet];
    adopted.add(root);
    return;
  }
  const parent =
    root.nodeType === Node.DOCUMENT_FRAGMENT_NODE
      ? (root as ShadowRoot)
      : ((root as Document).head ?? (root as Document).documentElement);
  if (!parent || parent.querySelector("style[data-foli-leaders]")) return;
  const style = node.ownerDocument?.createElement("style");
  if (!style) return;
  style.setAttribute("data-foli-leaders", "");
  style.textContent = LEADER_STYLES;
  parent.append(style);
}

/**
 * A tab as an inline block `width` px wide, with `leader` (or none), its characters as many as
 * fill it in a font of `size` px.
 */
function setTab(tab: HTMLElement, width: number, leader = "none", size = 16): void {
  const { style } = tab;
  style.display = "inline-block";
  style.width = `${width}px`;
  // The "\t" spans the block: the caret after it is at the stop.
  style.tabSize = `${width}px`;
  style.textIndent = "0";
  style.whiteSpace = "pre";
  const kind = Object.hasOwn(LEADER_CHARS, leader) ? LEADER_CHARS[leader] : undefined;
  if (kind && width > 0) {
    const text = kind[0].repeat(Math.ceil(width / (kind[1] * size)) + 1);
    if (tab.getAttribute(LEADER_ATTR) !== leader) tab.setAttribute(LEADER_ATTR, leader);
    if (tab.getAttribute(LEADER_TEXT_ATTR) !== text) tab.setAttribute(LEADER_TEXT_ATTR, text);
  } else if (tab.hasAttribute(LEADER_ATTR)) {
    tab.removeAttribute(LEADER_ATTR);
    tab.removeAttribute(LEADER_TEXT_ATTR);
  }
}

/** A tab's width as worked out, and where it was to start. */
type Plan = {
  width: number;
  leader: string;
  x: number;
  size?: number;
  /** A tab still drawn as the browser draws it, as wide already: left so (no layout to redo). */
  kept?: boolean;
};

interface Item {
  paragraph: HTMLElement;
  tabs: HTMLElement[];
  stops: Stop[];
  hanging: number | null;
  /** Client px per layout px (a zoomed page). */
  scale?: number;
}

/** Where an item's paragraph starts, in client px, and its scale (read once). */
function edgeOf(item: Item): number {
  const box = item.paragraph.getBoundingClientRect();
  item.scale ??= item.paragraph.offsetWidth ? box.width / item.paragraph.offsetWidth || 1 : 1;
  return box.left;
}

/** A tab's width and leader once at `x` (layout px from the paragraph's edge). */
function widthAt(
  item: Item,
  k: number,
  x: number,
  line: DOMRect,
  interval: number,
): { width: number; leader: string } {
  const tab = item.tabs[k] as HTMLElement;
  const scale = item.scale ?? 1;
  const stop = nextStop(x / PX_PER_TWIP, item.stops, interval, item.hanging);
  let width = stop.position * PX_PER_TWIP - x;
  const after = (decimal: boolean) =>
    following(tab, item.tabs[k + 1], item.paragraph, line, decimal) / scale;
  if (stop.kind === "right" || stop.kind === "end") width -= after(false);
  else if (stop.kind === "decimal") width -= after(true);
  else if (stop.kind === "center") width -= after(false) / 2;
  return { width: Math.max(0, width), leader: stop.leader };
}

/**
 * Sets the width of every tab in `roots` (laid out, in their final width) to reach its stop
 * (`interval`: the default stops' interval, twips), every paragraph at once. A pass empties the
 * tabs not yet placed, reads where each starts and what follows it, works their widths out
 * along each line, writes them and reads them back: tabs up to the first one not where it was
 * worked out to be (a widened tab moved text to another line) are placed; the next pass goes on
 * from it. Passes: about as many as the lines a paragraph's tabs wrap over, two layouts each. A
 * tab not shown (inside hidden content) is left empty.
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
  let open = [...items.values()];
  if (open.some((item) => item.stops.some((s) => Object.hasOwn(LEADER_CHARS, s.leader))))
    leaderStyles((open[0] as Item).paragraph);
  /** Per paragraph, its first tab not placed yet. */
  const from = new Map<Item, number>(open.map((item) => [item, 0]));
  while (open.length) {
    // Read: each tab's place as laid out now (the text between tabs is as wide whatever their
    // widths), then its width worked out along its line, up to where the line would wrap
    // (worked out on the next pass, from the layout). No layout of its own: the one any reading
    // of the page needs.
    const planned = open.map((item) => {
      const edge = edgeOf(item);
      const scale = item.scale ?? 1;
      const { paragraph } = item;
      // The text's right edge (none known: not laid out, as in tests).
      const end = paragraph.clientWidth
        ? paragraph.clientLeft +
          paragraph.clientWidth -
          (Number.parseFloat(paragraph.style.paddingRight) || 0)
        : Number.POSITIVE_INFINITY;
      const first = from.get(item) as number;
      const plan: (Plan | null | undefined)[] = [];
      /** The tab before as laid out now; where it ends as worked out; whether it ends its line. */
      let before: { right: number; line: DOMRect; tab: HTMLElement } | undefined;
      let cursor = 0;
      let endsLine = false;
      for (let k = first; k < item.tabs.length; k++) {
        const tab = item.tabs[k] as HTMLElement;
        const line = tab.getClientRects()[0];
        if (!line) {
          plan[k] = null;
          continue;
        }
        const left = (line.left - edge) / scale;
        let x = left;
        if (before) {
          // The text from the tab before, on one line as laid out now (else its wrapping is the
          // next pass's, from the layout).
          if (!sameLine(before.line, line)) break;
          const text = left - before.right;
          x = endsLine ? text : cursor + text;
          if (x > end) {
            // Past the line's end: a word with no break in it starts the next line.
            const range = paragraph.ownerDocument.createRange();
            range.setStartAfter(before.tab);
            range.setEndBefore(tab);
            if (/[\s\u00ad-]/.test(range.toString()) || text > end) break;
            x = text;
          }
        }
        const found = widthAt(item, k, x, line, interval);
        // Past the text's edge: the tab ends its line (Word's tab reaches the margin).
        endsLine = x + found.width > end - 0.5;
        if (endsLine) found.width = Math.max(0, end - x - 0.5);
        cursor = x + found.width;
        before = { right: (line.right - edge) / scale, line, tab };
        const size = Object.hasOwn(LEADER_CHARS, found.leader)
          ? Number.parseFloat(getComputedStyle(tab).fontSize) || 16
          : undefined;
        // The browser's own stops (every half inch from the text's start) often are the stop.
        const kept =
          !size &&
          tab.style.display !== "inline-block" &&
          Math.abs(left - x) < 0.05 &&
          Math.abs(line.width / scale - found.width) < 0.05;
        plan[k] = { ...found, x, ...(size ? { size } : {}), ...(kept ? { kept } : {}) };
      }
      return plan;
    });
    open.forEach((item, i) => {
      item.tabs.forEach((tab, k) => {
        const found = planned[i]?.[k];
        if (found && !found.kept) setTab(tab, found.width, found.leader, found.size);
      });
    });
    // Check: placed up to the first tab not where it was worked out to be, or not worked out.
    open = open.filter((item, i) => {
      const edge = edgeOf(item);
      const first = from.get(item) as number;
      const plan = planned[i] ?? [];
      let next = item.tabs.findIndex((tab, k) => {
        if (k < first || plan[k] === null) return false;
        const found = plan[k];
        if (!found) return true;
        const line = tab.getClientRects()[0];
        return !!line && Math.abs((line.left - edge) / (item.scale ?? 1) - found.x) > 0.5;
      });
      if (next < 0) return false;
      // The first tab itself moved (its line's end): it stays there, empty, the text after it
      // on the next line.
      if (next === first) {
        setTab(item.tabs[next] as HTMLElement, 0);
        next++;
      }
      from.set(item, next);
      return next < item.tabs.length;
    });
  }
}
