/**
 * The try page's memory (39.4): the documents opened in this browser, in IndexedDB. Each file
 * keeps its document as it is now (saved as the reader types), the .docx it was opened from (its
 * package, read again to save losslessly), and a version at each save. Nothing leaves the
 * browser. Storage may be refused (private windows, blocked storage): every call then does
 * nothing and answers empty, and the page works as before, from the sample.
 */
import type { EditorDocument } from "@folijs/core";

/** A document of the try page. */
export interface StoredFile {
  id: string;
  name: string;
  document: EditorDocument;
  /** The bytes of the .docx it was opened from (none for the built-in sample or a new one). */
  source?: Uint8Array;
  trackChanges: boolean;
  /** When it was last changed (opened, typed in, restored), ms since the epoch. */
  changed: number;
}

/** The document as it was saved. */
export interface StoredVersion {
  key?: number;
  file: string;
  saved: number;
  document: EditorDocument;
}

/** How many recent files are kept (the oldest go, with their versions). */
export const RECENT = 10;
/** How many versions a file keeps (the oldest go). */
export const VERSIONS = 20;

const NAME = "foli-try";
let opening: Promise<IDBDatabase | null> | null = null;

function database(): Promise<IDBDatabase | null> {
  opening ??= new Promise((resolve) => {
    try {
      const request = indexedDB.open(NAME, 1);
      request.onupgradeneeded = () => {
        const db = request.result;
        // Each store made once: a later version adds its own.
        if (!db.objectStoreNames.contains("files"))
          db.createObjectStore("files", { keyPath: "id" });
        if (!db.objectStoreNames.contains("versions"))
          db.createObjectStore("versions", { keyPath: "key", autoIncrement: true }).createIndex(
            "file",
            "file",
          );
        if (!db.objectStoreNames.contains("state")) db.createObjectStore("state");
      };
      request.onsuccess = () => {
        // A newer page upgrading the database: this one lets go (and keeps nothing after).
        request.result.onversionchange = () => request.result.close();
        resolve(request.result);
      };
      request.onerror = () => resolve(null);
      request.onblocked = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
  return opening;
}

/** Runs `work` in a transaction over `stores`; its result once committed, or `fallback`. */
async function run<T>(
  stores: string[],
  mode: IDBTransactionMode,
  work: (tx: IDBTransaction) => IDBRequest<T> | undefined,
  fallback: T,
): Promise<T> {
  const db = await database();
  if (!db) return fallback;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(stores, mode);
      const request = work(tx);
      tx.oncomplete = () => resolve(request ? request.result : fallback);
      tx.onerror = () => resolve(fallback);
      tx.onabort = () => resolve(fallback);
    } catch {
      resolve(fallback);
    }
  });
}

const all = <T>(store: string) =>
  run<T[]>([store], "readonly", (tx) => tx.objectStore(store).getAll() as IDBRequest<T[]>, []);

/** Keeps `file`, the current one: the newest RECENT files stay, the others go with their versions. */
export async function keepFile(file: StoredFile): Promise<void> {
  await run(
    ["files", "state"],
    "readwrite",
    (tx) => {
      tx.objectStore("files").put(file);
      tx.objectStore("state").put(file.id, "current");
      return undefined;
    },
    undefined,
  );
  const files = await all<StoredFile>("files");
  const gone = files.sort((a, b) => b.changed - a.changed).slice(RECENT);
  if (gone.length)
    await run(
      ["files", "versions"],
      "readwrite",
      (tx) => {
        for (const old of gone) {
          tx.objectStore("files").delete(old.id);
          const versions = tx.objectStore("versions").index("file").openKeyCursor(old.id);
          versions.onsuccess = () => {
            const cursor = versions.result;
            if (!cursor) return;
            tx.objectStore("versions").delete(cursor.primaryKey);
            cursor.continue();
          };
        }
        return undefined;
      },
      undefined,
    );
}

/** The file open when the page was last left, or null. */
export async function currentFile(): Promise<StoredFile | null> {
  const id = await run<unknown>(
    ["state"],
    "readonly",
    (tx) => tx.objectStore("state").get("current"),
    null,
  );
  if (typeof id !== "string") return null;
  return (
    (await run<StoredFile | undefined>(
      ["files"],
      "readonly",
      (tx) => tx.objectStore("files").get(id),
      undefined,
    )) ?? null
  );
}

/** The kept files, the latest changed first. */
export async function recentFiles(): Promise<StoredFile[]> {
  return (await all<StoredFile>("files")).sort((a, b) => b.changed - a.changed);
}

/** Keeps a version of `file` as saved now (the oldest beyond VERSIONS go). */
export async function keepVersion(file: string, document: EditorDocument): Promise<void> {
  await run(
    ["versions"],
    "readwrite",
    (tx) => {
      tx.objectStore("versions").add({ file, saved: Date.now(), document });
      return undefined;
    },
    undefined,
  );
  const old = (await versionsOf(file)).slice(VERSIONS);
  if (old.length)
    await run(
      ["versions"],
      "readwrite",
      (tx) => {
        for (const version of old) tx.objectStore("versions").delete(version.key as number);
        return undefined;
      },
      undefined,
    );
}

/** A file's versions, the latest first. */
export async function versionsOf(file: string): Promise<StoredVersion[]> {
  const versions = await run<StoredVersion[]>(
    ["versions"],
    "readonly",
    (tx) => tx.objectStore("versions").index("file").getAll(file) as IDBRequest<StoredVersion[]>,
    [],
  );
  return versions.sort((a, b) => b.saved - a.saved);
}
