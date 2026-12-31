import type { Node as ModelNode, StyleJSON } from "@folijs/core";
import { Resolver, type WordContext } from "@folijs/core/internal";
import { textBoxesIn } from "./edit.js";

type Envelope = WordContext["envelope"];

/** `envelope` with the theme, defaults, styles and lists of `look`. @internal */
export function withLookOf(envelope: Envelope, look: Envelope): Envelope {
  const { theme: _, ...rest } = envelope;
  const { theme, defaults, styles, numbering } = look;
  return { ...rest, ...(theme ? { theme } : {}), defaults, styles, numbering };
}

/** What a style gives the text that uses it: its name, its place in the gallery and what follows it do not. */
const LOOK = [
  ...(["type", "basedOn", "isDefault", "paragraph", "run"] as const),
  // A table style's.
  ...(["table", "row", "cell", "conditions"] as const),
];

/** Styles by id: with duplicate ids the first wins, as the resolver reads them. */
function byId(styles: readonly StyleJSON[]): Map<string, StyleJSON> {
  const out = new Map<string, StyleJSON>();
  for (const style of styles) if (!out.has(style.id)) out.set(style.id, style);
  return out;
}

const looksAlike = (a: StyleJSON | undefined, b: StyleJSON | undefined) =>
  a === b || (!!a && !!b && LOOK.every((key) => JSON.stringify(a[key]) === JSON.stringify(b[key])));

/** What a list level gives the paragraph and its number, but the number's text (the block's key has it). */
const LEVEL_LOOK = ["run", "paragraph", "suffix", "justification"] as const;

/**
 * Whether a paragraph's list level looks otherwise once `before`'s lists are `after`'s; null when
 * none does (51.6). A list only added, or whose numbers start elsewhere, changes no look.
 */
function relisted(
  before: Envelope,
  after: Envelope,
): ((attrs: ModelNode["attrs"]) => boolean) | null {
  const [was, now] = [new Resolver(before), new Resolver(after)];
  const looks = (resolver: Resolver, id: number) =>
    new Map(
      resolver
        .list(id)
        ?.levels.map((l) => [l.level, JSON.stringify(LEVEL_LOOK.map((key) => l[key]))] as const),
    );
  const changed = new Set<string>();
  const lists = [...before.numbering.instances, ...after.numbering.instances].map((n) => n.id);
  for (const id of new Set(lists)) {
    const [a, b] = [looks(was, id), looks(now, id)];
    for (let level = 0; level < 9; level++)
      if (a.get(level) !== b.get(level)) changed.add(`${id}/${level}`);
  }
  if (!changed.size) return null;
  return (attrs) =>
    [was, now].some((resolver) => {
      const at = resolver.numbering(attrs);
      return !!at && changed.has(`${at.id}/${at.level}`);
    });
}

/**
 * Which blocks look otherwise once `before`'s styles are `after`'s (50.7): the paragraphs of a
 * paragraph style that changed or is based on one that did, those with text in such a character
 * style, those in a list level that changed, and any block drawn from more than its own text (a
 * text box's, content shown from its XML). Null when any block may: the defaults, the theme or
 * settings changed, a table or numbering style, or which style is the default.
 * @internal
 */
export function restyled(before: Envelope, after: Envelope): ((node: ModelNode) => boolean) | null {
  if (
    before.defaults !== after.defaults ||
    before.theme !== after.theme ||
    before.settings !== after.settings
  )
    return null;
  const was = byId(before.styles);
  const now = byId(after.styles);
  const changed = new Set<string>();
  let character = false;
  for (const id of new Set([...was.keys(), ...now.keys()])) {
    const pair = [was.get(id), now.get(id)] as const;
    if (looksAlike(...pair)) continue;
    changed.add(id);
    for (const style of pair) {
      if (!style) continue;
      if (style.type !== "paragraph" && style.type !== "character") return null;
      if (style.type === "character") character = true;
    }
    if (!!pair[0]?.isDefault !== !!pair[1]?.isDefault) return null;
  }
  // A list level's number may be in a character style.
  if (character && JSON.stringify(after.numbering).includes('"characterStyle"')) return null;
  const listed = before.numbering === after.numbering ? null : relisted(before, after);
  /** Each style asked for, and whether its look changed: its own, or one it is based on. */
  const known = new Map<string, boolean>();
  const affected = (id: string): boolean => {
    const path: string[] = [];
    let found = false;
    const seen = new Set<string>();
    for (let at: string | undefined = id; at !== undefined && !seen.has(at); ) {
      const answer = known.get(at);
      if (answer !== undefined || changed.has(at)) {
        found = answer ?? true;
        if (answer === undefined) path.push(at);
        break;
      }
      seen.add(at);
      path.push(at);
      at = now.get(at)?.basedOn;
    }
    for (const at of path) known.set(at, found);
    return found;
  };
  // The last default style of its type applies, and to a paragraph whose style is not there.
  const normal = after.styles.filter((s) => s.type === "paragraph" && s.isDefault).at(-1)?.id;
  const paragraph = (id: string | null | undefined) =>
    (id != null && affected(id)) ||
    (normal !== undefined && (id == null || now.get(id)?.type !== "paragraph") && affected(normal));
  const inStyle = (marks: readonly { type: unknown; attrs?: Record<string, unknown> }[]) =>
    marks.some((mark) => {
      const type = mark.type as string | { name: string };
      return (
        (typeof type === "string" ? type : type.name) === "characterStyle" &&
        affected(String(mark.attrs?.id))
      );
    });
  return (node) => {
    if (node.type.name !== "paragraph" || textBoxesIn(node).length)
      return changed.size > 0 || !!listed;
    if (paragraph(node.attrs.style as string | null) || listed?.(node.attrs)) return true;
    if (!character) return false;
    if (inStyle((node.attrs.markFormat ?? []) as { type: string }[])) return true;
    let found = false;
    node.descendants((child) => {
      found ||= inStyle(child.marks);
      return !found;
    });
    return found;
  };
}
