---
"@folijs/core": patch
"@folijs/docx": minor
"@folijs/collab": patch
---

Images kept with the document (Phase 46):

- `embedImages(document, pkg, { perImage, perDocument })` puts an imported `.docx`'s images in the document as `data:` URLs, so its pictures show after a reload and for collaborators, and export without the package. The default budget is 3 MB per image and 10 MB per document. Images over it are left as they were and listed in `skipped`.
- `uploadImages(document, pkg, upload)` stores them where your app does instead: `upload(bytes, contentType)` returns an `http:` or `https:` URL, written into the resource. A failed upload is left as it was and listed with its error.
- **Changed:** in a browser, `exportDocx` now fetches a picture's `http:`, `https:` or `blob:` URL when the package, the document and `ExportOptions.resource` do not give its bytes. Before, the export failed. Return `null` from `resource` to refuse the fetch. On a server nothing is fetched. A picture whose bytes cannot be had still fails the export; it is never dropped.
- **Changed:** the collaboration authority bounds the images held as `data:` URLs: `limits.imageSize` (3 MB each) and `limits.imagesSize` (10 MB in all). A step past them is refused as `too-large`. Raise them if your sessions hold more. A deleted picture's image, kept for undo, counts only past four times the limit. `limits.messageSize` no longer counts the images a message carries, so let your transport carry messages of about 18 MB (the WebSocket server's `maxPayload`).
- Security: the collaboration authority checks the key of a step's entry. A hostile client allowed to edit could send one (`__proto__`, or over 255 characters) that made the document unreadable to everyone who joined later.
- Fixed: a document with a picture watermark exports without its package, from the image's own bytes.
- Fixed: undoing a document's first picture did nothing once someone else had added another picture.

The getting-started guide's new "Images" section says which to use when.
