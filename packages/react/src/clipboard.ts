import { type Editor, openDialog } from "@folijs/core";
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
 * Paste through the Clipboard API (the browser may ask first): what it holds goes where the
 * selection is once it answers, as a paste of the keyboard's. Nothing when, meanwhile, the document
 * was replaced, its view went, or another story than the one asked in is open (or none).
 */
export async function pasteClipboard(body: Editor, plain = false): Promise<void> {
  const of = (editor: Editor) => wordContext(editor.state)?.id;
  // `body` may be the open story's editor (the right-click menu's), which keeps its document once
  // that is replaced: the open story's editor now is then another.
  const typedIn = () => {
    const open = body.storyView?.open;
    return open ? body.story(open.id) : null;
  };
  const id = of(body);
  const story = typedIn();
  const same = () => of(body) === id && typedIn() === story;
  body.storyView?.focus();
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
    return;
  }
  if (same()) body.storyView?.paste?.(data, plain);
}
