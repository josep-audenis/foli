/**
 * An opened .docx with its images in the document (46.4): what the editing page (`?keep`) has
 * again after a reload, and the collaboration page gives to both editors.
 */
import type { FoliDocument } from "@folijs/core";
import { embedImages, importDocx } from "@folijs/docx";

/** `?image-budget=<bytes>`: a small budget, to see what is over it. */
const budget = new URLSearchParams(location.search).get("image-budget");

/** A .docx read, its images embedded, and a line about the ones left in its package. */
export async function openDocx(bytes: Uint8Array) {
  const imported = await importDocx(bytes);
  const { document, skipped } = embedImages(
    imported.document,
    imported.package,
    budget === null ? {} : { perDocument: Number(budget) },
  );
  return {
    ...imported,
    document,
    notice: skipped.length
      ? `${skipped.length} image(s) not kept with the document: ${skipped.map((s) => `${s.key} (${s.reason})`).join(", ")}`
      : "",
  };
}

/** The document `?keep` keeps, in this browser's IndexedDB. */
function store<T>(
  mode: IDBTransactionMode,
  ask: (documents: IDBObjectStore) => IDBRequest<T>,
): Promise<T> {
  return new Promise((resolve, reject) => {
    const opening = indexedDB.open("foli-playground", 1);
    opening.onupgradeneeded = () => opening.result.createObjectStore("documents");
    opening.onerror = () => reject(opening.error);
    opening.onsuccess = () => {
      const database = opening.result;
      const transaction = database.transaction("documents", mode);
      const request = ask(transaction.objectStore("documents"));
      transaction.oncomplete = () => {
        database.close();
        resolve(request.result);
      };
      transaction.onabort = () => {
        database.close();
        reject(transaction.error);
      };
    };
  });
}

export const keptDocument = () =>
  store<FoliDocument | undefined>("readonly", (documents) => documents.get("edit"));
export const keepDocument = (document: FoliDocument) =>
  store("readwrite", (documents) => documents.put(document, "edit"));
