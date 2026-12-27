/** The most an image fetched for a paste may weigh, in bytes: what the document then holds. */
const MOST = 3_000_000;

/**
 * The image at `url`, which pasted content names, as a `data:` URL the document keeps; null (a
 * box with its alt text) when its site does not let other pages read it, or it is too large.
 */
export async function webImage(url: string): Promise<string | null> {
  try {
    const response = await fetch(url, {
      referrerPolicy: "no-referrer",
      credentials: "omit",
      signal: AbortSignal.timeout(15_000),
    });
    const image = await response.blob();
    if (!response.ok || !image.type.startsWith("image/") || image.size > MOST) return null;
    return await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(image);
    });
  } catch {
    return null;
  }
}
