import {
  createEditor,
  type Editor,
  type EditorState,
  type Field,
  type FoliDocument,
  type ResourceJSON,
  sectionAt,
  trackState,
  updateFields,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { type DocumentPages, renderDocument } from "@folijs/view";
import { useEffect, useId, useRef, useState } from "react";
import { useEditorOrContext, useEditorState, useIsomorphicLayoutEffect } from "./editor.js";
import { useLang, useMessages } from "./messages.js";
import { defaultUnit, formatLength, type LengthUnit } from "./units.js";

/** Every string the print preview shows, in English; each is its own key in `messages`. */
export const printPreviewMessages = [
  "Print",
  "Print preview",
  "The printer, the pages, the copies and two-sided printing are chosen in the browser's print dialog.",
  "Settings",
  "Orientation",
  "Portrait",
  "Landscape",
  "Paper size",
  "Margins",
  "Top {top}, bottom {bottom}, left {left}, right {right}",
  "Page count",
  "Page {page} of {pages}",
  "Previous page",
  "Next page",
] as const;

/** Translations of the print preview's strings, by their English text (`printPreviewMessages`). */
export type PrintPreviewMessages = Partial<
  Readonly<Record<(typeof printPreviewMessages)[number], string>>
>;

export interface FoliPrintPreviewProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /**
   * Prints. Default: the editor's view prints (`editor.storyView.print()`: fields updated, one
   * undo step, then the browser's dialog).
   */
  onPrint?: (() => void) | undefined;
  /** The URL a picture is drawn from, as `FoliCanvas`'s `resource`. */
  resource?: ((key: string, resource: ResourceJSON) => string | null | undefined) | undefined;
  /** Lengths in inches or centimetres (default: the locale's). */
  units?: LengthUnit | undefined;
  messages?: PrintPreviewMessages | undefined;
  className?: string | undefined;
}

/** Fields whose results come from the pages: updated again once the first update moved them. */
const PAGE_DEPENDENT = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES", "PAGEREF"]);

/** Word's paper sizes (portrait), in twips: a page of one of them is called by its name. */
const PAPER = [
  { name: "Letter", width: 12_240, height: 15_840 },
  { name: "Legal", width: 12_240, height: 20_160 },
  { name: "A3", width: 16_838, height: 23_811 },
  { name: "A4", width: 11_906, height: 16_838 },
  { name: "A5", width: 8_391, height: 11_906 },
  { name: "Executive", width: 10_440, height: 15_120 },
];

const versionOf = (state: EditorState) => state.doc;
/** The envelope: headers, footers, notes, styles and the last section's setup change it. */
const envelopeOf = (state: EditorState) => wordContext(state)?.envelope ?? null;
const reviewOf = (state: EditorState) => trackState(state)?.view ?? "markup";
const markupOf = (state: EditorState) => trackState(state)?.markup;
const setupOf = (state: EditorState) => sectionAt(state)?.setup ?? null;

/**
 * Lays `document` out as printing does: on pages, its fields updated from those pages (on a
 * copy: the document stays as it is), again for what that update moved.
 */
function printedPages(
  document: FoliDocument,
  container: HTMLElement,
  options: Parameters<typeof renderDocument>[2],
): DocumentPages {
  let pages = renderDocument(document, container, options);
  const copy = createEditor({ document, extensions: options?.extensions ?? [] });
  if (updateFields(copy, { layout: pages.fieldLayout }).updated) {
    pages.destroy();
    pages = renderDocument(copy.getDocument(), container, options);
    const only = (field: Field) => PAGE_DEPENDENT.has(field.name);
    if (updateFields(copy, { layout: pages.fieldLayout, only }).updated) {
      pages.destroy();
      pages = renderDocument(copy.getDocument(), container, options);
    }
  }
  return pages;
}

/**
 * Word's Print pane: the pages as they print, one at a time, beside the Print button and the
 * page setup they print with. The printer, the pages and the copies are the browser's print
 * dialog's. The pages are drawn by the read-only renderer (`renderDocument`) with the tracked
 * changes as the editor shows them, drawn again when the document changes.
 */
export function FoliPrintPreview({
  editor: given,
  onPrint,
  resource,
  units = defaultUnit(),
  messages: ownMessages,
  className,
}: FoliPrintPreviewProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const editor = useEditorOrContext(given, "FoliPrintPreview");
  const t = (
    message: (typeof printPreviewMessages)[number],
    values?: Record<string, string | number>,
  ) => {
    const text = messages?.[message] ?? message;
    return values
      ? text.replace(/\{(\w+)\}/g, (all, name: string) => String(values[name] ?? all))
      : text;
  };
  const doc = useEditorState(versionOf, { editor });
  const envelope = useEditorState(envelopeOf, { editor });
  const review = useEditorState(reviewOf, { editor });
  const markup = useEditorState(markupOf, { editor });
  const setup = useEditorState(setupOf, { editor });
  const pagesRef = useRef<HTMLDivElement>(null);
  const areaRef = useRef<HTMLElement>(null);
  const [count, setCount] = useState(0);
  /** Counts the drawings: each new one shows its current page. */
  const [drawn, setDrawn] = useState(0);
  const [page, setPage] = useState(0);
  /** The page shown, for `fit` (called from an observer). */
  const pageRef = useRef(0);
  pageRef.current = page;
  const [scale, setScale] = useState(1);
  const rendered = useRef<DocumentPages | null>(null);
  const heading = useId();

  // biome-ignore lint/correctness/useExhaustiveDependencies: drawn again for a new document (`doc`, `envelope`).
  useIsomorphicLayoutEffect(() => {
    const container = pagesRef.current;
    if (!container) return;
    let cancelled = false;
    const draw = () => {
      if (cancelled) return;
      rendered.current?.destroy();
      container.style.zoom = "";
      const pages = printedPages(editor.getDocument(), container, {
        review,
        markup,
        ...(resource ? { resource } : {}),
        extensions: editor.extensions ?? [],
        // Text with no language in the page's, as the editor's (not the dialog's UI locale).
        ...(container.ownerDocument.documentElement.lang
          ? { lang: container.ownerDocument.documentElement.lang }
          : {}),
      });
      rendered.current = pages;
      setCount(pages.pages.length);
      setDrawn((n) => n + 1);
      setPage((p) => Math.min(p, Math.max(0, pages.pages.length - 1)));
      fit();
    };
    draw();
    // Laid out again in the document's fonts once they have loaded (not again when they have).
    const fonts = container.ownerDocument.fonts;
    if (fonts && fonts.status !== "loaded") void fonts.ready.then(draw);
    return () => {
      cancelled = true;
      rendered.current?.destroy();
      rendered.current = null;
    };
  }, [editor, doc, envelope, review, markup, resource]);

  /** The zoom that shows the page shown whole in the preview's area. */
  const fit = () => {
    const area = areaRef.current;
    const pages = rendered.current?.pages ?? [];
    const shown = pages[Math.min(pageRef.current, pages.length - 1)];
    if (!area || !shown) return;
    // Measured as laid out: shown, at 100% (the container's zoom does not count).
    const display = shown.style.display;
    shown.style.display = "";
    const width = shown.offsetWidth || 1;
    const height = shown.offsetHeight || 1;
    shown.style.display = display;
    const room = { width: area.clientWidth - 32, height: area.clientHeight - 32 };
    setScale(Math.max(0.1, Math.min(1, room.width / width, room.height / height)));
  };
  // biome-ignore lint/correctness/useExhaustiveDependencies: `fit` reads refs only.
  useEffect(() => {
    const area = areaRef.current;
    if (!area || typeof ResizeObserver === "undefined") return;
    const observer = new ResizeObserver(fit);
    observer.observe(area);
    return () => observer.disconnect();
  }, []);

  // One page shows; the zoom is set on the container once the pages are measured (`drawn`).
  // biome-ignore lint/correctness/useExhaustiveDependencies: `drawn` says the pages are new.
  useIsomorphicLayoutEffect(() => {
    const pages = rendered.current?.pages ?? [];
    pages.forEach((p, i) => {
      p.style.display = i === page ? "" : "none";
    });
    if (pagesRef.current) pagesRef.current.style.zoom = scale === 1 ? "" : String(scale);
  }, [page, scale, drawn]);
  // A page of another size (a landscape section) is fitted when it shows, before it is painted.
  // biome-ignore lint/correctness/useExhaustiveDependencies: `fit` reads refs only.
  useIsomorphicLayoutEffect(() => fit(), [page]);

  const width = setup?.pageSize?.width ?? 12_240;
  const height = setup?.pageSize?.height ?? 15_840;
  const landscape =
    (setup?.pageSize?.orientation ?? (width > height ? "landscape" : "portrait")) === "landscape";
  const portrait = landscape ? { width: height, height: width } : { width, height };
  const paper = PAPER.find(
    (p) => Math.abs(p.width - portrait.width) <= 20 && Math.abs(p.height - portrait.height) <= 20,
  );
  const size = `${formatLength(width, units)} × ${formatLength(height, units)}`;
  const margins = setup?.margins;
  // Without a view that prints (none mounted, or one older than 37.2), the browser's own print.
  const print = () => {
    if (onPrint) onPrint();
    else if (editor.storyView?.print) editor.storyView.print();
    else (areaRef.current?.ownerDocument.defaultView ?? window).print();
  };
  return (
    <section
      aria-labelledby={heading}
      lang={lang}
      className={className ? `foli-print-preview ${className}` : "foli-print-preview"}
    >
      <div className="foli-print-settings">
        <h2 id={heading}>{t("Print")}</h2>
        <button type="button" className="foli-print-button" onClick={print}>
          {t("Print")}
        </button>
        <p className="foli-print-note">
          {t(
            "The printer, the pages, the copies and two-sided printing are chosen in the browser's print dialog.",
          )}
        </p>
        <h3>{t("Settings")}</h3>
        <dl className="foli-print-setup">
          <dt>{t("Page count")}</dt>
          <dd>{count}</dd>
          <dt>{t("Orientation")}</dt>
          <dd>{t(landscape ? "Landscape" : "Portrait")}</dd>
          <dt>{t("Paper size")}</dt>
          <dd>{paper ? `${paper.name}, ${size}` : size}</dd>
          <dt>{t("Margins")}</dt>
          <dd>
            {t("Top {top}, bottom {bottom}, left {left}, right {right}", {
              top: formatLength(margins?.top ?? 1440, units),
              bottom: formatLength(margins?.bottom ?? 1440, units),
              left: formatLength(margins?.left ?? 1440, units),
              right: formatLength(margins?.right ?? 1440, units),
            })}
          </dd>
        </dl>
      </div>
      <div className="foli-print-pane">
        <section
          ref={areaRef}
          className="foli-print-pages"
          aria-label={t("Print preview")}
          // biome-ignore lint/a11y/noNoninteractiveTabindex: a scrolling region takes the focus to scroll by keys.
          tabIndex={0}
        >
          <div ref={pagesRef} className="foli-print-sheets" />
        </section>
        <div className="foli-print-nav">
          <button
            type="button"
            aria-label={t("Previous page")}
            title={t("Previous page")}
            aria-disabled={page <= 0}
            onClick={() => setPage((p) => Math.max(0, p - 1))}
          >
            ‹
          </button>
          <span aria-live="polite">
            {t("Page {page} of {pages}", { page: Math.min(page + 1, count), pages: count })}
          </span>
          <button
            type="button"
            aria-label={t("Next page")}
            title={t("Next page")}
            aria-disabled={page >= count - 1}
            onClick={() => setPage((p) => Math.max(0, Math.min(count - 1, p + 1)))}
          >
            ›
          </button>
        </div>
      </div>
    </section>
  );
}
