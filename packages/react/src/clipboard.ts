import { type Editor, openDialog, type PasteMode } from "@folijs/core";
import { wordContext } from "@folijs/core/internal";

/** The editor being typed in: the open story's, or the body's. */
const active = (body: Editor): Editor => {
  const open = body.storyView?.open;
  return (open && body.story(open.id)) || body;
};

/** The browser keeps its clipboard from the page: the keys that work anyway (a toolbar's dialog). */
const refused = (body: Editor) => {
  active(body).run(openDialog("clipboard"));
};

/** @internal Cut or Copy as its key does: the document takes the focus, the browser gives the event. */
export function cutOrCopy(body: Editor, name: "cut" | "copy"): void {
  body.storyView?.focus();
  if (!document.execCommand?.(name)) refused(body);
}

/** @internal
 * What the clipboard holds, through the Clipboard API (the browser may ask first); null when,
 * meanwhile, the document was replaced, its view went, another story than the one asked in is open
 * (or none), or `wanted` says no longer. Refused, the keys' dialog opens.
 */
export async function readClipboard(
  body: Editor,
  wanted: () => boolean = () => true,
): Promise<DataTransfer | null> {
  const of = (editor: Editor) => wordContext(editor.state)?.id;
  // `body` may be the open story's editor (the right-click menu's), which keeps its document once
  // that is replaced: the open story's editor now is then another.
  const typedIn = () => {
    const open = body.storyView?.open;
    return open ? body.story(open.id) : null;
  };
  const id = of(body);
  const story = typedIn();
  const same = () => wanted() && of(body) === id && typedIn() === story;
  const data = new DataTransfer();
  try {
    for (const item of await navigator.clipboard.read())
      for (const type of item.types) {
        const text = type === "text/html" || type === "text/plain";
        if (!text && !type.startsWith("image/")) continue;
        const blob = await item.getType(type);
        if (text) data.setData(type, await blob.text());
        else data.items.add(new File([blob], `image.${type.slice(6)}`, { type }));
      }
  } catch {
    if (body.storyView && same()) refused(body);
    return null;
  }
  return same() ? data : null;
}

/** @internal
 * Paste through the Clipboard API: what it holds goes where the selection is once it answers, as a
 * paste of the keyboard's; `mode`: how it looks (the view's own way when not given).
 */
export async function pasteClipboard(body: Editor, mode?: PasteMode): Promise<void> {
  body.storyView?.focus();
  const data = await readClipboard(body);
  if (data) body.storyView?.paste?.(data, mode);
}
