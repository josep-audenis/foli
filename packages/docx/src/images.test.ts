import { readFileSync } from "node:fs";
import { compareDocuments, type FoliDocument, parseDocument } from "@folijs/core";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  embedImages,
  exportDocx,
  importDocx,
  packageImages,
  readPackage,
  uploadImages,
} from "./index.js";
import { deflateEntry, writeZip } from "./zip.js";

/** Object URLs for a package's pictures (10.8b), and its images kept with the document (46). */

async function packageOf(parts: Record<string, [string, Uint8Array]>) {
  const types = Object.entries(parts)
    .map(([name, [type]]) => `<Override PartName="/${name}" ContentType="${type}"/>`)
    .join("");
  const files: [string, Uint8Array][] = [
    [
      "[Content_Types].xml",
      new TextEncoder().encode(
        `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${types}</Types>`,
      ),
    ],
    [
      "_rels/.rels",
      new TextEncoder().encode(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
      ),
    ],
    [
      "word/document.xml",
      new TextEncoder().encode(
        `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>`,
      ),
    ],
    ...Object.entries(parts).map(([name, [, data]]): [string, Uint8Array] => [name, data]),
  ];
  const entries = [];
  for (const [name, data] of files) entries.push(await deflateEntry(name, data));
  return readPackage(await writeZip(entries));
}

describe("packageImages", () => {
  afterEach(() => vi.restoreAllMocks());

  it("gives raster images object URLs once each, and revokes them", async () => {
    let n = 0;
    const create = vi.spyOn(URL, "createObjectURL").mockImplementation(() => `blob:${++n}`);
    const revoke = vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => undefined);
    const pkg = await packageOf({ "word/media/a.png": ["image/png", new Uint8Array([1])] });
    const images = packageImages(pkg);
    const resource = { contentType: "image/png", size: 1, part: "word/media/a.png" };
    expect(images.url("a", resource)).toBe("blob:1");
    expect(images.url("a", resource)).toBe("blob:1");
    expect(create).toHaveBeenCalledTimes(1);
    images.revoke();
    expect(revoke).toHaveBeenCalledWith("blob:1");
  });

  it("gives an SVG a data: URL, never a blob: one; none for what browsers cannot show", async () => {
    const create = vi.spyOn(URL, "createObjectURL").mockImplementation(() => "blob:x");
    const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
    const pkg = await packageOf({
      "word/media/a.svg": ["image/svg+xml", svg],
      "word/media/b.emf": ["image/x-emf", new Uint8Array([1])],
    });
    const images = packageImages(pkg);
    const url = images.url("a", {
      contentType: "image/svg+xml",
      size: svg.length,
      part: "word/media/a.svg",
    });
    expect(url?.startsWith("data:image/svg+xml;base64,")).toBe(true);
    expect(atob((url as string).split(",")[1] as string)).toBe(new TextDecoder().decode(svg));
    expect(
      images.url("b", { contentType: "image/x-emf", size: 1, part: "word/media/b.emf" }),
    ).toBeUndefined();
    // A resource that names no part is not looked up by its key.
    expect(images.url("word/media/a.svg", { contentType: "image/svg+xml" })).toBeUndefined();
    expect(create).not.toHaveBeenCalled();
  });
});

describe("packageImages of a comparison (49.5)", () => {
  it("shows no other picture for one of the original's: none, as its part is not in the package", async () => {
    vi.spyOn(URL, "createObjectURL").mockImplementation(() => "blob:logo");
    const image = "word/media/image1.png";
    const pkg = await packageOf({ [image]: ["image/png", new Uint8Array(5)] });
    const { document } = await importDocx(corpus("05-business-letter.docx"));
    const paragraph = (key: string, alt: string) => ({
      type: "paragraph",
      content: [{ type: "picture", attrs: { resource: key, width: 914400, height: 914400, alt } }],
    });
    const of = (size: number, alt: string) =>
      parseDocument({
        ...document,
        resources: { [image]: { contentType: "image/png", size, part: image } },
        content: { type: "doc", content: [paragraph(image, alt)] },
      } as FoliDocument) as FoliDocument;
    const compared = compareDocuments(of(9, "signature"), of(5, "logo"), { author: "Ana" });
    const images = packageImages(pkg);
    const shown = Object.entries(compared.resources ?? {}).map(([key, r]) => images.url(key, r));
    expect(shown).toHaveLength(2);
    expect(shown.filter(Boolean)).toEqual(["blob:logo"]);
  });
});

const corpus = (name: string) =>
  readFileSync(new URL(`../../../corpus/word/${name}`, import.meta.url));

/** A document naming images `sizes` (bytes) of a package, and the package. */
async function withImages(sizes: Record<string, number>) {
  const pkg = await packageOf(
    Object.fromEntries(
      Object.entries(sizes).map(([name, size]) => [
        `word/media/${name}`,
        ["image/png", new Uint8Array(size).fill(7)] as [string, Uint8Array],
      ]),
    ),
  );
  const { document } = await importDocx(corpus("05-business-letter.docx"));
  const resources = Object.fromEntries(
    Object.entries(sizes).map(([name, size]) => [
      name,
      { contentType: "image/png", size, part: `word/media/${name}` },
    ]),
  );
  return { pkg, document: { ...document, resources } as FoliDocument };
}

describe("embedImages", () => {
  it("puts each image of an imported document in it, its part's bytes unchanged", async () => {
    const { document, package: pkg } = await importDocx(corpus("07-picture-report.docx"));
    const before = JSON.stringify(document);
    const { document: kept, skipped } = embedImages(document, pkg);
    expect(skipped).toEqual([]);
    expect(Object.keys(kept.resources ?? {}).length).toBeGreaterThan(0);
    for (const resource of Object.values(kept.resources ?? {})) {
      const [head, body] = (resource.data as string).split(",") as [string, string];
      expect(head).toBe(`data:${resource.contentType};base64`);
      const bytes = Uint8Array.from(atob(body), (c) => c.charCodeAt(0));
      expect(bytes).toEqual(new Uint8Array(pkg.part(`/${resource.part}`)?.data ?? []));
    }
    expect(JSON.stringify(document)).toBe(before);
    // Saved and loaded again it is the same document; with its package the file is as without.
    expect(parseDocument(JSON.parse(JSON.stringify(kept)))).toEqual(kept);
    expect(await exportDocx(kept, pkg)).toEqual(await exportDocx(document, pkg));
    // Without it, every image is written from the document.
    const again = await importDocx(await exportDocx(kept));
    const images = (d: FoliDocument, p: typeof pkg) =>
      Object.values(d.resources ?? {}).map((r) => [...(p.part(`/${r.part}`)?.data ?? [])]);
    expect(images(again.document, again.package)).toEqual(images(document, pkg));
  });

  it("leaves and reports what is over the budget, and embeds the smaller ones after it", async () => {
    const { pkg, document } = await withImages({ a: 60, b: 101, c: 60, d: 40 });
    const { document: kept, skipped } = embedImages(document, pkg, {
      perImage: 100,
      perDocument: 100,
    });
    expect(skipped).toEqual([
      { key: "b", reason: "too-large", size: 101 },
      { key: "c", reason: "over-budget", size: 60 },
    ]);
    expect(kept.resources?.b).toEqual(document.resources?.b);
    expect(kept.resources?.c).toEqual(document.resources?.c);
    expect(kept.resources?.a?.data).toMatch(/^data:image\/png;base64,/);
    expect(kept.resources?.d?.data).toBeDefined();
    // What is in the document already counts.
    expect(embedImages(kept, pkg, { perDocument: 159 }).skipped.map((s) => s.key)).toEqual([
      "b",
      "c",
    ]);
    expect(embedImages(kept, pkg, { perDocument: 160 }).skipped.map((s) => s.key)).toEqual(["b"]);
    // A budget that is no number is none to spend; a `data:` URL's head weighs too.
    for (const options of [{ perImage: Number.NaN }, { perDocument: Number.NaN }])
      expect(embedImages(document, pkg, options).skipped).toHaveLength(4);
    const data = `data:image/png;x=${"a".repeat(1000)};base64,AAAA`;
    const heavy = { ...document.resources, heavy: { contentType: "image/png", data } };
    expect(
      embedImages({ ...document, resources: heavy }, pkg, { perDocument: 500 }).skipped,
    ).toHaveLength(4);
  });

  it("leaves images with a place of their own, other packages' and types it cannot hold", async () => {
    const { pkg, document } = await withImages({ a: 5, b: 5, c: 5, d: 5 });
    const resources = {
      a: { contentType: "image/png", part: "word/media/a", size: 5, url: "https://a.test/a.png" },
      b: { contentType: "image/png", part: "word/media/b", size: 6 },
      c: { contentType: "image/png", part: "word/document.xml", size: 5 },
      d: { contentType: "text/html", part: "word/media/d", size: 5 },
    };
    const result = embedImages({ ...document, resources } as FoliDocument, pkg);
    expect(result.document.resources).toEqual(resources);
    expect(result.skipped).toEqual([
      { key: "b", reason: "missing" },
      { key: "c", reason: "missing" },
      { key: "d", reason: "invalid", size: 5 },
    ]);
    const { resources: _, ...none } = document;
    expect(embedImages(none as FoliDocument, pkg)).toEqual({ document: none, skipped: [] });
  });
});

describe("uploadImages", () => {
  it("writes each image's URL into its resource, given a copy of its bytes and its type", async () => {
    const { document, package: pkg } = await importDocx(corpus("07-picture-report.docx"));
    const before = JSON.stringify(document);
    const stored = new Map<string, Uint8Array>();
    const { document: kept, skipped } = await uploadImages(document, pkg, async (bytes, type) => {
      expect(type).toMatch(/^image\//);
      expect(bytes.buffer.byteLength).toBe(bytes.length);
      const url = `https://img.test/${stored.size}`;
      stored.set(url, bytes);
      return url;
    });
    expect(skipped).toEqual([]);
    expect(stored.size).toBe(Object.keys(document.resources ?? {}).length);
    for (const [key, resource] of Object.entries(kept.resources ?? {})) {
      expect(resource).toEqual({ ...document.resources?.[key], url: resource.url });
      expect(stored.get(resource.url as string)).toEqual(
        new Uint8Array(pkg.part(`/${resource.part}`)?.data ?? []),
      );
    }
    expect(JSON.stringify(document)).toBe(before);
    expect(parseDocument(kept)).toEqual(kept);
    // Without its package, exported with the uploads' bytes.
    const again = await importDocx(
      await exportDocx(kept, undefined, { resource: (_, r) => stored.get(r.url as string) }),
    );
    expect(Object.values(again.document.resources ?? {}).map((r) => r.size)).toEqual(
      Object.values(document.resources ?? {}).map((r) => r.size),
    );
  });

  it("leaves and reports a failed upload, the others done; again, only those are tried", async () => {
    const { pkg, document } = await withImages({ a: 1, b: 2, c: 3, d: 4, e: 5, f: 6 });
    const resources = {
      ...document.resources,
      html: { contentType: "text/html", part: "word/media/f", size: 6 },
      gone: { contentType: "image/png", part: "word/media/gone", size: 6 },
    };
    const boom = new Error("503");
    const answers: Record<number, string> = {
      3: "blob:https://a.test/1",
      4: "/relative.png",
      5: "javascript:alert(1)",
    };
    const asked: number[] = [];
    const first = await uploadImages({ ...document, resources } as FoliDocument, pkg, (bytes) => {
      asked.push(bytes.length);
      if (bytes.length === 2) throw boom;
      return answers[bytes.length] ?? `https://img.test/${bytes.length}`;
    });
    expect(asked.sort()).toEqual([1, 2, 3, 4, 5, 6]);
    expect(first.skipped.map((s) => [s.key, s.reason])).toEqual([
      ["b", "failed"],
      ["c", "failed"],
      ["d", "failed"],
      ["e", "failed"],
      ["html", "invalid"],
      ["gone", "missing"],
    ]);
    expect(first.skipped[0]?.error).toBe(boom);
    expect(first.document.resources?.b).toEqual(document.resources?.b);
    expect(Object.keys(first.document.resources ?? {})).toEqual(Object.keys(resources));
    expect(first.document.resources?.f?.url).toBe("https://img.test/6");
    const again: number[] = [];
    const second = await uploadImages(first.document, pkg, (bytes) => {
      again.push(bytes.length);
      return "https://img.test/x";
    });
    expect(again.sort()).toEqual([2, 3, 4, 5]);
    expect(second.skipped.map((s) => s.key)).toEqual(["html", "gone"]);
  });
});

describe("exportDocx without the package's part", () => {
  afterEach(() => vi.unstubAllGlobals());
  const PNG = new Uint8Array([137, 80, 78, 71]);
  const browser = () => {
    vi.stubGlobal("location", new URL("https://app.test/"));
    vi.stubGlobal("process", Object.create(process, { versions: { value: {} } }));
  };
  const uploaded = async (url = "https://img.test/a.png") => {
    const { document } = await importDocx(corpus("07-picture-report.docx"));
    const resources = Object.entries(document.resources ?? {}).map(([k, r]) => [k, { ...r, url }]);
    return { ...document, resources: Object.fromEntries(resources) } as FoliDocument;
  };
  const answer = (type: string | null, body: Uint8Array<ArrayBuffer> | null = PNG, status = 200) =>
    vi.fn(async (_url: string, _init?: RequestInit) => {
      const response = new Response(body, { status });
      response.headers.delete("content-type");
      if (type) response.headers.set("content-type", type);
      return response;
    });

  it.each(["https://img.test/a.png", "blob:https://app.test/1"])(
    "fetches %s in a browser",
    async (url) => {
      const fetch = answer("image/png");
      browser();
      vi.stubGlobal("fetch", fetch);
      const { document, package: pkg } = await importDocx(await exportDocx(await uploaded(url)));
      const resources = Object.values(document.resources ?? {});
      expect(resources.length).toBeGreaterThan(0);
      for (const r of resources) expect(pkg.part(`/${r.part}`)?.data).toEqual(PNG);
      expect(fetch.mock.calls[0]?.[0]).toBe(url);
      expect(fetch.mock.calls[0]?.[1]).toMatchObject({
        referrerPolicy: "no-referrer",
        cache: "reload",
      });
    },
  );

  it("never fetches on a server, or against the app's word, and never drops the picture", async () => {
    const fetch = answer("image/png");
    vi.stubGlobal("fetch", fetch);
    const document = await uploaded();
    await expect(exportDocx(document)).rejects.toThrow(/refers to a part/);
    // With a DOM put in Node (jsdom), it is still a server.
    vi.stubGlobal("location", new URL("https://app.test/"));
    await expect(exportDocx(document)).rejects.toThrow(/refers to a part/);
    browser();
    await expect(exportDocx(document, undefined, { resource: () => null })).rejects.toThrow(
      /refers to a part/,
    );
    // The view shows no relative URL either.
    await expect(exportDocx(await uploaded("/a.png"))).rejects.toThrow(/refers to a part/);
    expect(fetch).not.toHaveBeenCalled();
  });

  it.each([
    ["an error", answer("image/png", PNG, 404), /HTTP 404/],
    ["a page", answer("text/html; charset=utf-8"), /not an image/],
    ["a file", answer("application/octet-stream"), /not an image/],
    ["no type", answer(null), /not given/],
    ["nothing", answer("image/png", null), /empty/],
    ["no answer", vi.fn(async () => Promise.reject(new TypeError("CORS"))), /CORS/],
  ])("fails, naming the picture, when its URL gives %s", async (_, fetch, message) => {
    browser();
    vi.stubGlobal("fetch", fetch);
    await expect(exportDocx(await uploaded())).rejects.toThrow(message);
    await expect(exportDocx(await uploaded())).rejects.toThrow(/word\/media\/image/);
  });

  it("stops reading an image over the limit", async () => {
    let sent = 0;
    const endless = new ReadableStream<Uint8Array<ArrayBuffer>>({
      pull(controller) {
        sent++;
        controller.enqueue(new Uint8Array(1_000_000));
      },
    });
    browser();
    vi.stubGlobal(
      "fetch",
      async () => new Response(endless, { headers: { "content-type": "image/png" } }),
    );
    await expect(exportDocx(await uploaded())).rejects.toThrow(/over 50000000 bytes/);
    expect(sent).toBeLessThan(60);
  });
});
