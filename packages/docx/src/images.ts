import type { FoliDocument, ResourceJSON } from "@folijs/core";
import { checkResource, IMAGE_BUDGET, imageDataSize } from "@folijs/core/internal";
import { ownPart } from "./export/pictures.js";
import { DocxError, type DocxPackage } from "./package.js";

/** URLs for the images of a package's pictures, for the view to show them. */
export interface PackageImages {
  /**
   * An object URL for the image of resource `key` when it is a part of the package, by its name and
   * the `size` import recorded (made once, then reused); undefined otherwise. Fits `EditorViewOptions.resource`.
   */
  url(key: string, resource?: ResourceJSON): string | undefined;
  /** Frees every URL made (they stop working). */
  revoke(): void;
}

/** Image types browsers show in an `img`; EMF, WMF and TIFF parts are shown as a box. */
// `image/jpg` as some producers write it.
const RASTER = new Set([
  "image/png",
  "image/jpeg",
  "image/jpg",
  "image/gif",
  "image/webp",
  "image/bmp",
]);

function dataUrl(contentType: string, data: Uint8Array): string {
  let binary = "";
  // In pieces: an engine takes a limited number of arguments.
  for (let i = 0; i < data.length; i += 8192)
    binary += String.fromCharCode(...data.subarray(i, i + 8192));
  return `data:${contentType};base64,${btoa(binary)}`;
}

/**
 * URLs for the pictures' images that live in `pkg` (`word/media/…`): the view cannot show a
 * package part otherwise. Raster images get object URLs (`blob:`); an SVG gets a `data:` URL,
 * never a `blob:` one (opened on its own, a `blob:` SVG would run its scripts as the app's
 * origin; a `data:` document has none). Types browsers cannot show, and where there are no
 * object URLs (no DOM), none.
 */
export function packageImages(pkg: DocxPackage): PackageImages {
  const urls = new Map<string, string>();
  const blobs: string[] = [];
  return {
    url(key, resource) {
      const known = urls.get(key);
      if (known) return known;
      // Not a part of the same name of another package's (a comparison keeps the original's).
      const part = resource && ownPart(resource, pkg);
      if (!part) return undefined;
      let url: string;
      if (part.contentType === "image/svg+xml") {
        url = dataUrl("image/svg+xml", part.data);
      } else if (RASTER.has(part.contentType) && typeof URL.createObjectURL === "function") {
        url = URL.createObjectURL(new Blob([part.data as BlobPart], { type: part.contentType }));
        blobs.push(url);
      } else return undefined;
      urls.set(key, url);
      return url;
    },
    revoke() {
      for (const url of blobs) URL.revokeObjectURL(url);
      blobs.length = 0;
      urls.clear();
    },
  };
}

/** An image a helper left as it was: the document shows it only where its package is. */
export interface SkippedImage {
  /** Its key in the document's `resources`. */
  key: string;
  /**
   * `too-large`: over the budget per image. `over-budget`: the document's would be passed.
   * `missing`: the package does not hold it (another package, or a part taken out).
   * `invalid`: its type is not one a document holds. `failed`: its upload did (`error`).
   */
  reason: "too-large" | "over-budget" | "missing" | "invalid" | "failed";
  /** Its bytes, when the package holds it. */
  size?: number;
  /** What its upload threw, or that it gave no web URL. */
  error?: unknown;
}

/** A document with its images kept with it, and the ones that are not. */
export interface KeptImages {
  document: FoliDocument;
  skipped: SkippedImage[];
}

export interface EmbedImagesOptions {
  /** The largest image embedded, in bytes. Default 3 000 000; at most 50 000 000. */
  perImage?: number;
  /** The most image data in the document, in bytes, what it already has counted. Default 10 000 000. */
  perDocument?: number;
}

/**
 * `document` with its package's images in it: each resource without a `url` or `data` gets its
 * part's bytes as a `data:` URL, so the pictures show (and export) wherever the document goes
 * without `pkg`. One over the budget is left as it was and reported in `skipped`
 * (`packageImages` still shows it); smaller ones after it are still embedded. The document given
 * is not changed.
 */
export function embedImages(
  document: FoliDocument,
  pkg: DocxPackage,
  options: EmbedImagesOptions = {},
): KeptImages {
  // A document holds a `data:` URL of at most 64 Mi characters.
  const perImage = Math.min(options.perImage ?? IMAGE_BUDGET.perImage, 50_000_000);
  const perDocument = options.perDocument ?? IMAGE_BUDGET.perDocument;
  const skipped: SkippedImage[] = [];
  const entries = Object.entries(document.resources ?? {});
  let total = entries.reduce((sum, [, resource]) => sum + imageDataSize(resource), 0);
  const resources = entries.map(([key, resource]): [string, ResourceJSON] => {
    if (resource.url !== undefined || resource.data !== undefined) return [key, resource];
    const part = ownPart(resource, pkg);
    const size = part?.data.length ?? 0;
    const skip = (reason: SkippedImage["reason"]): [string, ResourceJSON] => {
      skipped.push({ key, reason, ...(part ? { size } : {}) });
      return [key, resource];
    };
    if (!part) return skip("missing");
    if (checkResource(resource) !== undefined) return skip("invalid");
    // Not `>`: a budget that is NaN (a setting missing) holds nothing.
    if (!(size <= perImage)) return skip("too-large");
    if (!(total + size <= perDocument)) return skip("over-budget");
    total += size;
    return [key, { ...resource, data: dataUrl(resource.contentType, part.data) }];
  });
  return {
    document: document.resources
      ? { ...document, resources: Object.fromEntries(resources) }
      : document,
    skipped,
  };
}

/** Uploads at a time. */
const UPLOADS = 4;

/**
 * `document` with its package's images where the app stores them: `upload` is given each image a
 * resource without a `url` or `data` names (a copy of its bytes, its type) and returns the
 * `http:` or `https:` URL it is served from, written as the resource's `url`. A few at a time; one
 * that fails is left as it was and reported in `skipped`, the others go on: call again with the
 * document returned to try only those. The document given is not changed.
 */
export async function uploadImages(
  document: FoliDocument,
  pkg: DocxPackage,
  upload: (bytes: Uint8Array<ArrayBuffer>, contentType: string) => Promise<string> | string,
): Promise<KeptImages> {
  const entries = Object.entries(document.resources ?? {});
  const skipped: (SkippedImage | undefined)[] = [];
  let next = 0;
  const work = async () => {
    for (let i = next++; i < entries.length; i = next++) {
      const [key, resource] = entries[i] as [string, ResourceJSON];
      if (resource.url !== undefined || resource.data !== undefined) continue;
      const part = ownPart(resource, pkg);
      const size = part?.data.length ?? 0;
      if (!part) skipped[i] = { key, reason: "missing" };
      // Its type first: an app serves what it stores as the type it was told.
      else if (checkResource(resource) !== undefined) skipped[i] = { key, reason: "invalid", size };
      else
        try {
          const url = await upload(part.data.slice(), resource.contentType);
          const stored = { ...resource, url };
          if (!/^https?:\/\//i.test(url) || checkResource(stored) !== undefined)
            throw new DocxError(`The upload of ${key} gave no http: or https: URL`);
          entries[i] = [key, stored];
        } catch (error) {
          skipped[i] = { key, reason: "failed", size, error };
        }
    }
  };
  await Promise.all(Array.from({ length: UPLOADS }, work));
  return {
    document: document.resources
      ? { ...document, resources: Object.fromEntries(entries) }
      : document,
    skipped: skipped.filter((s) => s !== undefined),
  };
}
