/**
 * A tracked equation (43.4). Foli tracks an inserted or deleted equation as a whole (an
 * `insertion` or `deletion` mark on its node); Word records it inside the equation: each math
 * run's content in a `w:ins` (or `w:del`), each structure's (a fraction, a script…) in its
 * control properties (`m:ctrlPr`). Word reads a `w:ins` around an `m:oMath` as its runs' alone
 * (rejecting it leaves the structures' empty boxes), and one inside a change around it not at
 * all, so the export writes Word's form and the import reads it back as the node's mark.
 */

/** OMML's structures, each with properties `m:{name}Pr` holding `m:ctrlPr`. */
const STRUCTURES =
  "acc|bar|borderBox|box|d|eqArr|f|func|groupChr|limLow|limUpp|m|nary|phant|rad|sPre|sSubSup|sSub|sSup";
const OPEN = new RegExp(`<([\\w.-]+):(${STRUCTURES})(\\s[^>]*)?>`, "g");
const CHANGE = /<[\w.-]+:(?:ins|del)[\s>/]/;
/** A math run: its own properties (`m:rPr`), then what a change wraps. */
const RUN = /<([\w.-]+):r>((?:<\1:rPr\/>|<\1:rPr>[\s\S]*?<\/\1:rPr>)?)([\s\S]*?)<\/\1:r>/g;

/**
 * @internal `xml` with its runs' and structures' change as Word writes it: `change` is the empty element
 * (`<w:ins w:id=… w:author=… w:date=…/>`). What already records a change keeps it.
 */
export function markEquation(xml: string, change: string): string {
  const open = change.replace(/\/>$/, ">");
  const close = `</${/^<([\w.:-]+)/.exec(change)?.[1] ?? "w:ins"}>`;
  const runs = xml.replace(RUN, (whole, prefix: string, props: string, inner: string) =>
    !inner || CHANGE.test(inner.slice(0, 8))
      ? whole
      : `<${prefix}:r>${props}${open}${inner}${close}</${prefix}:r>`,
  );
  let out = "";
  let at = 0;
  for (const match of runs.matchAll(OPEN)) {
    const [tag, prefix, name] = match as unknown as [string, string, string];
    const end = (match.index ?? 0) + tag.length;
    out += runs.slice(at, end);
    at = end;
    const pr = `${prefix}:${name}Pr`;
    const ctrl = `${prefix}:ctrlPr`;
    const marked = `<${ctrl}>${change}</${ctrl}>`;
    const rest = runs.slice(end);
    const self = new RegExp(`^<${pr}(\\s[^>]*)?/>`).exec(rest);
    if (self) {
      out += `<${pr}${self[1] ?? ""}>${marked}</${pr}>`;
      at += self[0].length;
      continue;
    }
    if (!new RegExp(`^<${pr}[\\s>]`).test(rest)) {
      out += `<${pr}>${marked}</${pr}>`;
      continue;
    }
    const props = rest.slice(0, Math.max(0, rest.indexOf(`</${pr}>`)));
    const ctrlAt = props.indexOf(`<${ctrl}`);
    const control =
      ctrlAt < 0
        ? null
        : /^<[\w.-]+:ctrlPr(\s[^>]*)?(?:\/>|>([\s\S]*?)<\/[\w.-]+:ctrlPr>)/.exec(
            props.slice(ctrlAt),
          );
    const inner = control?.[2] ?? "";
    out +=
      ctrlAt < 0
        ? `${props}${marked}`
        : !control || CHANGE.test(inner)
          ? props
          : `${props.slice(0, ctrlAt)}<${ctrl}${control[1] ?? ""}>${inner ? `${open}${inner}${close}` : change}</${ctrl}>${props.slice(ctrlAt + control[0].length)}`;
    at += props.length;
  }
  return out + runs.slice(at);
}

/**
 * @internal The change an equation's runs and structures all record, as Word records a tracked equation
 * (an insertion or a deletion, one author): its first element's source, and the equation's XML
 * without them; null when they do not all record one.
 */
export function equationChange(xml: string): { change: string; xml: string } | null {
  const runs = [...xml.matchAll(RUN)];
  const marks: string[] = [];
  for (const [, , , inner] of runs) {
    const mark = /^<[\w.-]+:(?:ins|del)\s[^>]*>/.exec(inner ?? "");
    if (!mark) return null;
    marks.push(mark[0]);
  }
  for (const [control] of xml.matchAll(/<[\w.-]+:ctrlPr>[\s\S]*?<\/[\w.-]+:ctrlPr>/g)) {
    const mark = /^<[\w.-]+:ctrlPr><([\w.-]+:(?:ins|del)\s[^>]*?)\/?>/.exec(control);
    if (mark) marks.push(`<${mark[1]}>`);
  }
  // Every structure records it too, or rejecting would leave its box.
  const structures = [...xml.matchAll(OPEN)].length;
  const kind = (m: string) => /^<[\w.-]+:(ins|del)/.exec(m)?.[1];
  const author = (m: string) => /\bw:author="([^"]*)"/.exec(m)?.[1];
  const first = marks[0];
  if (
    !first ||
    !runs.length ||
    marks.length !== runs.length + structures ||
    marks.some((m) => kind(m) !== kind(first) || author(m) !== author(first))
  )
    return null;
  const bare = xml
    .replace(RUN, (_, prefix: string, props: string, inner: string) => {
      const body = inner
        .replace(/^<[\w.-]+:(?:ins|del)\s[^>]*>/, "")
        .replace(/<\/[\w.-]+:(?:ins|del)>$/, "");
      return `<${prefix}:r>${props}${body}</${prefix}:r>`;
    })
    // A control that held only the change, then the change around its run properties.
    .replace(/<([\w.-]+:ctrlPr)><[\w.-]+:(?:ins|del)\s[^>]*\/><\/\1>/g, "")
    .replace(
      /(<[\w.-]+:ctrlPr>)<[\w.-]+:(?:ins|del)\s[^>]*>([\s\S]*?)<\/[\w.-]+:(?:ins|del)>(<\/[\w.-]+:ctrlPr>)/g,
      "$1$2$3",
    )
    // Properties that held only that control.
    .replace(new RegExp(`<([\\w.-]+:(?:${STRUCTURES})Pr)></\\1>`, "g"), "");
  return { change: first, xml: bare };
}
