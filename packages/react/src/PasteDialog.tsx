import { type Editor, PASTE_MODES, type PasteMode } from "@folijs/core";
import { type FormEvent, useEffect, useId, useRef, useState } from "react";
import { readClipboard } from "./clipboard.js";
import { type ToolbarMessage, useT } from "./messages.js";

/** Word's names for the ways to paste (52.4), in Paste's menu, its options button and Paste Special. @internal */
export const PASTE_LABELS: Readonly<Record<PasteMode, ToolbarMessage>> = {
  source: "Keep source formatting",
  styles: "Use destination styles",
  merge: "Merge formatting",
  text: "Keep text only",
};

type Way = PasteMode | "picture";

const WAY_LABELS: Readonly<Record<Way, ToolbarMessage>> = {
  ...PASTE_LABELS,
  picture: "Picture",
};

/** What the clipboard can be pasted as. */
const waysOf = (data: DataTransfer): Way[] => [
  ...PASTE_MODES.filter((mode) => data.getData(mode === "text" ? "text/plain" : "text/html")),
  ...(data.files.length ? (["picture"] as const) : []),
];

/**
 * Word's Paste Special (52.4): what the clipboard holds, pasted the way picked here, which can
 * become the default. Where the browser keeps the clipboard from the page the keys' dialog opens
 * instead (`readClipboard`). @internal
 */
export function PasteSpecialDialog({
  body,
  onClose,
}: {
  /** The document's editor: it pastes where the selection is, in the open header or note too. */
  body: Editor;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [data, setData] = useState<DataTransfer | null>(null);
  const usual = body.storyView?.pasteMode ?? "styles";
  const [way, setWay] = useState<Way>(usual);
  const [asDefault, setAsDefault] = useState(false);
  const box = useRef<HTMLDivElement>(null);
  // Once, as the button's press lets it: the browser may ask first.
  // biome-ignore lint/correctness/useExhaustiveDependencies: read when it opens.
  useEffect(() => {
    let open = true;
    box.current?.focus();
    void readClipboard(body, () => open).then((read) => {
      if (!open || !read) return;
      const ways = waysOf(read);
      setData(read);
      setWay(ways.includes(usual) ? usual : (ways[0] ?? usual));
    });
    return () => {
      open = false;
    };
  }, []);
  const ways = data ? waysOf(data) : [];
  // biome-ignore lint/correctness/useExhaustiveDependencies: once it is read.
  useEffect(() => {
    if (data) box.current?.querySelector<HTMLElement>("input:checked, button")?.focus();
  }, [data]);
  const apply = (event: FormEvent) => {
    event.preventDefault();
    const view = body.storyView;
    if (!data || !ways.includes(way) || !view?.paste) return;
    if (way === "picture") {
      const picture = new DataTransfer();
      for (const file of data.files) picture.items.add(file);
      view.paste(picture);
    } else {
      if (asDefault) view.setPasteMode?.(way);
      view.paste(data, way);
    }
    onClose(true);
  };
  return (
    <div
      ref={box}
      role="dialog"
      tabIndex={-1}
      aria-label={t("Paste Special")}
      className="foli-link-dialog foli-word-dialog foli-paste-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <p role="status">
          {data === null
            ? t("Reading the clipboard…")
            : ways.length
              ? ""
              : t("There is nothing to paste.")}
        </p>
        {ways.length > 0 && (
          <fieldset>
            <legend>{t("Paste as")}</legend>
            {ways.map((each) => (
              <label key={each}>
                <input
                  type="radio"
                  name={`${id}-way`}
                  checked={way === each}
                  onChange={() => setWay(each)}
                />
                {t(WAY_LABELS[each])}
              </label>
            ))}
          </fieldset>
        )}
        {ways.length > 0 && way !== "picture" && (
          <label>
            <input
              type="checkbox"
              checked={asDefault || way === usual}
              disabled={way === usual}
              onChange={(event) => setAsDefault(event.target.checked)}
            />
            {t("Use as default")}
          </label>
        )}
        <div className="foli-dialog-buttons">
          {ways.length > 0 && <button type="submit">{t("OK")}</button>}
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
      </form>
    </div>
  );
}
