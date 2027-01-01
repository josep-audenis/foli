import {
  compareDocuments,
  createDocument,
  type Editor,
  type EditorDocument,
  type ExportResult,
  wordKeymap,
} from "@folijs/core";
import type { DocxPackage, PackageImages } from "@folijs/docx";
import {
  developerTab,
  type FoliChange,
  FoliEditor,
  type FoliEditorHandle,
  type FoliEditorProps,
  FoliTitleBar,
  type SaveFormat,
  type ToolbarCompare,
  wordRibbonTabs,
} from "@folijs/react";
import "@folijs/react/styles.css";
import { type ChangeEvent, StrictMode, useCallback, useEffect, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import sampleUrl from "../../../corpus/word/02-services-agreement-redlined.docx?url";
import { sample } from "./sample.js";
import {
  currentFile,
  keepFile,
  keepVersion,
  recentFiles,
  type StoredFile,
  type StoredVersion,
  versionsOf,
} from "./store.js";
import { webImage } from "./webImage.js";
import "./fonts.js";
import "./site.css";
import "./test.css";

const SAMPLE_NAME = "services-agreement-redlined.docx";
const DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

interface Opened {
  id: number;
  /** Its id in this browser's memory (39.4). */
  file: string;
  name: string;
  document: EditorDocument;
  pkg?: DocxPackage;
  /** The .docx it was opened from, kept to open it again from memory. */
  source?: Uint8Array;
  trackChanges: boolean;
}

/** How long typing pauses before the document is kept in this browser, in ms. */
const KEEP_DELAY = 500;

const newId = () =>
  typeof crypto !== "undefined" && "randomUUID" in crypto
    ? crypto.randomUUID()
    : `${Date.now()}-${Math.random()}`;

/** A time as the reader's browser writes it. */
const when = (time: number) =>
  new Date(time).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" });

/** Word's keys for what Foli's default keymap gives to something else (Shift+F3, Ctrl+Shift+8…). */
const PLUGINS = [wordKeymap()];

type Theme = "system" | "light" | "dark";
const THEME_KEY = "foli-try-theme";

/** The reader's theme, kept in this browser (storage may be blocked: then Word's light). */
function keptTheme(): Theme {
  try {
    const kept = localStorage.getItem(THEME_KEY);
    return kept === "system" || kept === "dark" ? kept : "light";
  } catch {
    return "light";
  }
}

/** Light (Word's look) unless the reader picked otherwise; the page's head applied it first. */
function useTheme(): [Theme, (theme: Theme) => void] {
  const [theme, setTheme] = useState<Theme>(keptTheme);
  useEffect(() => {
    const root = document.documentElement;
    if (theme === "system") root.removeAttribute("data-theme");
    else root.dataset.theme = theme;
    try {
      localStorage.setItem(THEME_KEY, theme);
    } catch {
      // Not kept: the choice lasts while the page is open.
    }
  }, [theme]);
  return [theme, setTheme];
}

const QUICK_KEY = "foli-try-quick-access";

/** What the reader chose for the title bar's quick access, kept in this browser. */
function useQuickAccess(): [readonly string[] | undefined, (keys: readonly string[]) => void] {
  const [keys, setKeys] = useState<readonly string[] | undefined>(() => {
    try {
      const kept: unknown = JSON.parse(localStorage.getItem(QUICK_KEY) ?? "null");
      return Array.isArray(kept) ? kept.filter((key) => typeof key === "string") : undefined;
    } catch {
      return undefined;
    }
  });
  return [
    keys,
    (next) => {
      setKeys(next);
      try {
        localStorage.setItem(QUICK_KEY, JSON.stringify(next));
      } catch {
        // Not kept: the choice lasts while the page is open.
      }
    },
  ];
}

/** Word's tabs, the Developer one before Help. */
const TABS = wordRibbonTabs.flatMap((tab) => (tab.key === "help" ? [developerTab, tab] : [tab]));

/** Asks for a file of this computer; null when none was chosen. */
const askFile = () =>
  new Promise<File | null>((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = `.docx,${DOCX_TYPE}`;
    input.addEventListener("change", () => resolve(input.files?.[0] ?? null));
    input.addEventListener("cancel", () => resolve(null));
    input.click();
  });

function Try() {
  const host = useRef<HTMLDivElement>(null);
  const editorRef = useRef<FoliEditorHandle>(null);
  // The title bar is over the document and over a version of it: outside `FoliEditor`.
  const [editor, setEditor] = useState<Editor | null>(null);
  const editorHandle = useCallback((handle: FoliEditorHandle | null) => {
    editorRef.current = handle;
    setEditor(handle?.editor ?? null);
  }, []);
  const [quickAccess, setQuickAccess] = useQuickAccess();
  const fileRef = useRef<HTMLInputElement>(null);
  const saveRef = useRef<HTMLButtonElement>(null);
  // The latest open or reset: an import that finishes after a newer one is dropped.
  const request = useRef(0);
  const images = useRef<PackageImages | null>(null);
  const [opened, setOpened] = useState<Opened | null>(null);
  const [message, setMessage] = useState("");
  const [saved, setSaved] = useState<{ same: number; total: number; changed: string[] } | null>(
    null,
  );
  const [theme, setTheme] = useTheme();
  // 39.4: the files kept in this browser, the versions panel, a version shown read-only.
  const [recent, setRecent] = useState<StoredFile[]>([]);
  const [versions, setVersions] = useState<StoredVersion[] | null>(null);
  const [viewing, setViewing] = useState<StoredVersion | null>(null);
  const versionsButton = useRef<HTMLButtonElement>(null);
  const versionsHeading = useRef<HTMLHeadingElement>(null);
  const backButton = useRef<HTMLButtonElement>(null);
  /** The latest change not kept yet, the file it was made in, and its timer. */
  const pending = useRef<{
    change: FoliChange;
    file: Opened;
    timer: ReturnType<typeof setTimeout>;
  } | null>(null);
  const openedRef = useRef<Opened | null>(null);
  openedRef.current = opened;

  /** Keeps `file` as the current one, and lists the files again. */
  const keep = useCallback(async (file: StoredFile) => {
    await keepFile(file);
    setRecent(await recentFiles());
  }, []);
  /** Keeps the document as typed so far, now. */
  const flush = useCallback(async () => {
    const latest = pending.current;
    pending.current = null;
    if (!latest) return;
    clearTimeout(latest.timer);
    // The file the change was made in, whatever is open now.
    const now = latest.file;
    await keep({
      id: now.file,
      name: now.name,
      document: latest.change.document,
      ...(now.source ? { source: now.source } : {}),
      trackChanges: latest.change.editor.trackingChanges,
      changed: Date.now(),
    });
  }, [keep]);
  const onChange = useCallback(
    (change: FoliChange) => {
      const file = openedRef.current;
      if (!file) return;
      if (pending.current) clearTimeout(pending.current.timer);
      pending.current = { change, file, timer: setTimeout(() => void flush(), KEEP_DELAY) };
    },
    [flush],
  );
  // Leaving the page keeps what was typed (as far as the browser lets it finish).
  useEffect(() => {
    const leave = () => void flush();
    addEventListener("pagehide", leave);
    return () => removeEventListener("pagehide", leave);
  }, [flush]);
  // Word's pages are wider than small screens: they start smaller there (the status bar, the
  // View tab and Ctrl+wheel change it; the view knows the zoom, so fitting works).
  const [zoom, setZoom] = useState(() =>
    typeof matchMedia === "undefined"
      ? 1
      : matchMedia("(max-width: 620px)").matches
        ? 0.42
        : matchMedia("(max-width: 1000px)").matches
          ? 0.72
          : 1,
  );

  // An opened file shows only images it contains: one linked from the web stays a box, unfetched.
  const resource = useCallback<NonNullable<FoliEditorProps["resource"]>>(
    (key, entry) =>
      images.current
        ? (images.current.url(key, entry) ?? (entry.data ? undefined : null))
        : undefined,
    [],
  );

  /**
   * Shows `file` (a .docx read from `source`, or a document): the page's current one, unless a
   * later request (`id`, taken when it began) came first. Whether it showed it.
   */
  const show = useCallback(
    async (file: StoredFile, pkg?: DocxPackage, id = ++request.current) => {
      setMessage("");
      setSaved(null);
      setViewing(null);
      setVersions(null);
      await flush();
      let read = pkg;
      if (!read && file.source)
        read = await (await import("@folijs/docx")).readPackage(file.source);
      if (id !== request.current) return false;
      const previous = images.current;
      images.current = read ? (await import("@folijs/docx")).packageImages(read) : null;
      setOpened({
        id,
        file: file.id,
        name: file.name,
        document: file.document,
        ...(read ? { pkg: read } : {}),
        ...(file.source ? { source: file.source } : {}),
        trackChanges: file.trackChanges,
      });
      // After the editor showing the previous file's pictures has gone.
      setTimeout(() => previous?.revoke(), 0);
      await keep({ ...file, changed: Date.now() });
      return true;
    },
    [flush, keep],
  );

  const load = useCallback(
    async (
      name: string,
      read: () => Promise<ArrayBuffer>,
      id = newId(),
      ticket = ++request.current,
    ) => {
      const docx = await import("@folijs/docx");
      const source = new Uint8Array(await read());
      const imported = await docx.importDocx(source);
      // The latest open wins, not the last to finish reading.
      if (ticket !== request.current) return;
      await show(
        {
          id,
          name,
          document: imported.document,
          source,
          trackChanges: imported.trackRevisions,
          changed: Date.now(),
        },
        imported.package,
        ticket,
      );
    },
    [show],
  );

  const openSample = useCallback(
    async (ticket = ++request.current) => {
      try {
        await load(
          SAMPLE_NAME,
          async () => {
            const response = await fetch(sampleUrl);
            if (!response.ok) throw new Error(`The sample answered ${response.status}`);
            return response.arrayBuffer();
          },
          "sample",
          ticket,
        );
      } catch (cause) {
        console.warn(cause);
        // A file opened meanwhile keeps its pictures.
        if (ticket !== request.current) return;
        images.current?.revoke();
        images.current = null;
        await show(
          {
            id: "sample",
            name: "On pages",
            document: sample,
            trackChanges: false,
            changed: Date.now(),
          },
          undefined,
          ticket,
        );
      }
    },
    [load, show],
  );

  // The document left here last time, else the sample (39.4).
  useEffect(() => {
    void (async () => {
      // A file opened meanwhile wins.
      const ticket = ++request.current;
      const last = await currentFile();
      if (ticket !== request.current) return;
      if (last) {
        try {
          await show(last, undefined, ticket);
          return;
        } catch (cause) {
          console.warn(cause);
        }
      }
      await openSample(ticket);
    })();
  }, [openSample, show]);

  async function open(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    try {
      await load(file.name, () => file.arrayBuffer());
    } catch (cause) {
      console.warn(cause);
      setMessage(`Could not open ${file.name}. It is not a .docx Foli can read.`);
    }
  }

  /** Word's File ▸ New: an empty document (the opened file's pictures stay until another opens). */
  function startNew() {
    void show({
      id: newId(),
      name: "New document",
      document: createDocument(),
      trackChanges: false,
      changed: Date.now(),
    });
  }

  /** File ▸ Save As: `.docx` as Save does; HTML, Markdown and text as Foli made them. */
  function saveAs(format: SaveFormat, exported?: ExportResult) {
    if (format === "docx") {
      void save();
      return;
    }
    if (!exported) return;
    setSaved(null);
    const [extension, type] =
      format === "html"
        ? ["html", "text/html"]
        : format === "markdown"
          ? ["md", "text/markdown"]
          : ["txt", "text/plain"];
    const base = (opened?.name ?? "document").replace(/\.docx$/i, "");
    const url = URL.createObjectURL(
      new Blob([exported.content], { type: `${type};charset=utf-8` }),
    );
    const link = document.createElement("a");
    link.href = url;
    link.download = `${base}.${extension}`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setMessage(
      exported.dropped.length
        ? `Saved ${link.download}. Left out: ${exported.dropped.join(", ")}.`
        : `Saved ${link.download}.`,
    );
  }

  /** Saves the .docx (a download), keeps a version of it here (39.4); false when it could not. */
  async function save(): Promise<boolean> {
    const editor = editorRef.current?.editor;
    if (!editor || !opened) return false;
    setMessage("");
    const began = editor.state;
    // What is saved, the .docx and its version alike: the document when Save was asked.
    const saving = editor.getDocument();
    try {
      const { exportDocx, readPackage } = await import("@folijs/docx");
      const bytes = await exportDocx(saving, opened.pkg, {
        trackRevisions: editor.trackingChanges,
      });
      const url = URL.createObjectURL(new Blob([bytes], { type: DOCX_TYPE }));
      const link = document.createElement("a");
      link.href = url;
      link.download = opened.name.endsWith(".docx") ? opened.name : `${opened.name}.docx`;
      link.click();
      // Revoked once the download has started (at once, Firefox and Safari may cancel it).
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      if (opened.pkg) {
        const before = new Map(opened.pkg.parts.map((part) => [part.name, part.data]));
        const after = (await readPackage(bytes)).parts;
        const changed = after.filter((part) => {
          const old = before.get(part.name);
          return old?.length !== part.data.length || !old.every((b, i) => b === part.data[i]);
        });
        setSaved({
          same: after.length - changed.length,
          total: after.length,
          changed: changed.map((part) => part.name.replace(/^\//, "")),
        });
      } else {
        setMessage(`Saved ${link.download}.`);
      }
      await keepVersion(opened.file, saving);
      editor.markSaved(began);
      return true;
    } catch (cause) {
      console.warn(cause);
      setMessage("Could not save this document as .docx.");
      return false;
    }
  }

  /** The versions panel: this file's versions, the latest first. */
  async function showVersions() {
    if (!opened) return;
    setVersions(await versionsOf(opened.file));
  }

  /**
   * Makes `version` the document again; what is unsaved is kept as a version first. Compared
   * (Word's Compare, 42.13): the document becomes what changed since `version`, as tracked
   * changes, and the document as it was is kept as a version first.
   */
  async function restore(version: StoredVersion, compared = false) {
    const editor = editorRef.current?.editor;
    const now = openedRef.current;
    if (!now) return;
    const current = editor?.getDocument();
    let document = version.document;
    if (compared && current)
      try {
        document = compareDocuments(version.document, current, { author: "Compare" });
      } catch (cause) {
        console.warn(cause);
        setMessage("Could not compare this version with the document.");
        return;
      }
    if (current && (compared || editor?.dirty)) await keepVersion(now.file, current);
    const shown = await show(
      {
        id: now.file,
        name: now.name,
        document,
        ...(now.source ? { source: now.source } : {}),
        trackChanges: editor?.trackingChanges ?? now.trackChanges,
        changed: Date.now(),
      },
      now.pkg,
    );
    if (!shown) return;
    setMessage(
      compared
        ? `Changes since the version saved ${when(version.saved)} are tracked; the document as it was is kept as a version.`
        : `Restored the version saved ${when(version.saved)}.`,
    );
    versionsButton.current?.focus();
  }

  /** The document Review ▸ Compare opened, until it is compared. */
  const other = useRef<{ name: string; pkg: DocxPackage; source: Uint8Array } | null>(null);
  /** The file it is compared with: another may be open when that is done. */
  const mine = useRef<Opened | null>(null);
  /** Review ▸ Compare (49.5) with a file of this computer. */
  const compare: ToolbarCompare = {
    open: async () => {
      const file = await askFile();
      if (!file) return null;
      const source = new Uint8Array(await file.arrayBuffer());
      const docx = await import("@folijs/docx");
      const read = await docx.importDocx(source);
      other.current = { name: file.name, pkg: read.package, source };
      // Each document's pictures in it: two files may have different ones under one part name.
      return {
        name: file.name,
        document: docx.embedImages(read.document, read.package).document,
      };
    },
    current: async (document) => {
      mine.current = openedRef.current;
      const pkg = mine.current?.pkg;
      return pkg ? (await import("@folijs/docx")).embedImages(document, pkg).document : document;
    },
    // Shown as a file of its own, with the revised document's pictures: the one open stays under
    // Recent as it is. In its place when asked, kept as a version first.
    replaces: true,
    show: async (made, revised, { combined, replace }) => {
      const now = mine.current;
      const chosen = other.current;
      if (!now || !chosen) return;
      const from = revised === "other" ? chosen : now;
      const current = replace && editorRef.current?.editor?.getDocument();
      if (current) await keepVersion(now.file, current);
      const shown = await show(
        {
          id: replace ? now.file : newId(),
          name: replace ? now.name : `${combined ? "Combined" : "Compared"} ${from.name}`,
          document: made,
          ...(from.source ? { source: from.source } : {}),
          trackChanges: false,
          changed: Date.now(),
        },
        from.pkg,
      );
      if (!shown) return;
      const names = `${now.name} and ${chosen.name}`;
      const kept = current ? " The document as it was is kept as a version." : "";
      setMessage(
        (combined
          ? `The tracked changes of ${names}, in one document.`
          : `What changed between ${names}, as tracked changes.`) + kept,
      );
    },
  };

  // The panel takes the focus when it opens; a version shown, its way back.
  useEffect(() => {
    if (versions) versionsHeading.current?.focus();
  }, [versions]);
  useEffect(() => {
    if (viewing) backButton.current?.focus();
  }, [viewing]);

  const brand = (
    <a className="brand" href="/" aria-label="Foli home">
      <svg className="brand-mark" viewBox="0 0 28 32" aria-hidden="true">
        <path className="brand-back" d="M7 1h15v24H7z" />
        <path className="brand-front" d="M2 6h12l5 5v20H2z" />
        <path className="brand-fold" d="M14 6v5h5" />
      </svg>
      <span className="brand-name">Foli</span>
    </a>
  );
  const actions = (
    <span className="try-actions">
      {opened?.name === SAMPLE_NAME && (
        <span className="try-guide">
          Try this: accept both edits in clause 2.1, save, then open the file in Word.
        </span>
      )}
      <label className="try-theme">
        <span className="try-theme-label">Theme</span>
        <select value={theme} onChange={(event) => setTheme(event.target.value as Theme)}>
          <option value="light">Light</option>
          <option value="dark">Dark</option>
          <option value="system">System</option>
        </select>
      </label>
      {recent.length > 1 && (
        <label className="try-theme">
          <span className="try-theme-label">Recent</span>
          <select
            value=""
            onChange={(event) => {
              const file = recent.find((f) => f.id === event.target.value);
              if (file)
                show(file).catch((cause) => {
                  console.warn(cause);
                  setMessage(`Could not open ${file.name} again.`);
                });
            }}
          >
            <option value="">Recent files…</option>
            {recent
              .filter((file) => file.id !== opened?.file)
              .map((file) => (
                <option key={file.id} value={file.id}>
                  {`${file.name} · ${when(file.changed)}`}
                </option>
              ))}
          </select>
        </label>
      )}
      <button
        ref={versionsButton}
        type="button"
        className="try-link"
        aria-haspopup="dialog"
        aria-expanded={versions !== null}
        onClick={() => (versions ? setVersions(null) : void showVersions())}
        disabled={!opened}
      >
        Versions
      </button>
      <button type="button" className="try-link" onClick={() => void openSample()}>
        Reset
      </button>
      <button type="button" className="button" onClick={() => fileRef.current?.click()}>
        Open .docx
      </button>
      <button
        ref={saveRef}
        type="button"
        className="button button-primary"
        onClick={save}
        disabled={!opened || viewing !== null}
      >
        Save .docx
      </button>
    </span>
  );

  return (
    <div className="try-app" ref={host}>
      <header className="try-bar">
        {editor && opened ? (
          <FoliTitleBar
            editor={editor}
            name={opened.name}
            onSave={save}
            quickAccess={quickAccess}
            onQuickAccessChange={setQuickAccess}
            disabled={viewing !== null}
            onClickCommand={() => editorRef.current?.focus()}
            start={brand}
            end={actions}
          />
        ) : (
          <>
            {brand}
            <span>Opening the sample…</span>
          </>
        )}
        <input
          ref={fileRef}
          type="file"
          aria-label="Open a .docx file"
          accept={`.docx,${DOCX_TYPE}`}
          hidden
          onChange={open}
        />
      </header>
      {saved && (
        <div className="try-result" role="status">
          <button
            type="button"
            aria-label="Dismiss"
            onClick={() => {
              setSaved(null);
              saveRef.current?.focus();
            }}
          >
            ×
          </button>
          <strong>
            {saved.same} of {saved.total} parts byte-identical
          </strong>
          <span>
            {saved.changed.length === 0
              ? "Nothing in the file changed."
              : `Only ${saved.changed.slice(0, 3).join(", ")}${saved.changed.length > 3 ? ` and ${saved.changed.length - 3} more` : ""} changed.`}
          </span>
        </div>
      )}
      {versions && (
        // biome-ignore lint/a11y/noStaticElementInteractions: Escape closes it, as a dialog's.
        <section
          className="try-versions"
          role="dialog"
          aria-label="Versions"
          onKeyDown={(event) => {
            if (event.key !== "Escape") return;
            setVersions(null);
            versionsButton.current?.focus();
          }}
        >
          <h2 ref={versionsHeading} tabIndex={-1}>
            Versions
          </h2>
          {versions.length === 0 ? (
            <p>None yet: each Save keeps one here.</p>
          ) : (
            <ul>
              {versions.map((version) => (
                <li key={version.key}>
                  <span>{when(version.saved)}</span>
                  <button
                    type="button"
                    onClick={() => {
                      setViewing(version);
                      setVersions(null);
                    }}
                  >
                    View
                  </button>
                  <button type="button" onClick={() => void restore(version)}>
                    Restore
                  </button>
                  <button type="button" onClick={() => void restore(version, true)}>
                    Compare with current
                  </button>
                </li>
              ))}
            </ul>
          )}
          <button
            type="button"
            className="try-link"
            onClick={() => {
              setVersions(null);
              versionsButton.current?.focus();
            }}
          >
            Close
          </button>
        </section>
      )}
      {viewing && (
        <div className="try-viewing" role="status">
          <span>Viewing the version saved {when(viewing.saved)} (read-only).</span>
          <button type="button" onClick={() => void restore(viewing)}>
            Restore it
          </button>
          <button
            ref={backButton}
            type="button"
            onClick={() => {
              setViewing(null);
              versionsButton.current?.focus();
            }}
          >
            Back to the document
          </button>
        </div>
      )}
      <main className="try-main">
        {viewing && (
          <FoliEditor
            key={`version-${viewing.key}`}
            initialContent={viewing.document}
            readOnly
            // Ctrl+S saves nothing here (and is not the browser's Save Page).
            onSaveRequest={() => false}
            author="You"
            resource={resource}
            className="try-canvas"
            toolbar={false}
            statusBar
            zoom={zoom}
            onZoomChange={setZoom}
          />
        )}
        {opened ? (
          // The document stays while a version shows: what was typed is there after.
          <div className="try-current" hidden={viewing !== null}>
            <FoliEditor
              key={opened.id}
              ref={editorHandle}
              initialContent={opened.document}
              trackChanges={opened.trackChanges}
              onChange={onChange}
              onSaveRequest={save}
              author="You"
              resource={resource}
              webImage={webImage}
              className="try-canvas"
              toolbar={TABS}
              toolbarProps={{
                overflow: "menu",
                compare,
                // Word's File tab (37.3): no PDF here (it needs a headless browser, an app's server).
                backstage: {
                  onNew: startNew,
                  onOpen: () => fileRef.current?.click(),
                  onSave: save,
                  onSaveAs: saveAs,
                  formats: ["docx", "html", "markdown", "text"],
                  resource,
                },
              }}
              plugins={PLUGINS}
              // The title bar says whether it is saved.
              statusBar={{ saved: false }}
              zoom={zoom}
              onZoomChange={setZoom}
              contextMenu
              miniToolbar
            />
          </div>
        ) : (
          <div className="try-loading" role="status">
            Opening a redlined services agreement…
          </div>
        )}
      </main>
      <footer className="try-status">
        <span className="try-message" role="status">
          {message}
        </span>
        <span className="try-private">
          Built from main · Your files stay in this browser, kept as you type
        </span>
      </footer>
    </div>
  );
}

const mount = document.getElementById("try");
if (mount) {
  createRoot(mount).render(
    <StrictMode>
      <Try />
    </StrictMode>,
  );
}
