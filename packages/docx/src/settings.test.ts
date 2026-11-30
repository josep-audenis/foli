import { readFileSync } from "node:fs";
import { createDocument, createEditor } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
import {
  newSettingsXml,
  readSettings,
  trackRevisionsOf,
  withSettings,
  withTrackRevisions,
} from "./settings.js";
import { parseXml } from "./xml.js";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const settings = (inner: string, open = `<w:settings xmlns:w="${W_NS}">`) =>
  `${open}${inner}</w:settings>`;
const toggle = (source: string, on: boolean) =>
  withTrackRevisions(source, parseXml(source).root, on);
const read = (source: string) => trackRevisionsOf(parseXml(source).root);

describe("settings in the model", () => {
  const change = (source: string, value: Parameters<typeof withSettings>[2]) =>
    withSettings(source, parseXml(source).root, value);

  it("reads even and odd headers and note properties, not the separators", () => {
    expect(readSettings(undefined)).toBeUndefined();
    expect(readSettings(parseXml(settings('<w:zoom w:percent="100"/>')).root)).toBeUndefined();
    const part = settings(
      '<w:evenAndOddHeaders/><w:footnotePr><w:pos w:val="beneathText"/><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/></w:footnotePr><w:endnotePr><w:endnote w:id="0"/></w:endnotePr>',
    );
    expect(readSettings(parseXml(part).root)).toEqual({
      evenAndOddHeaders: true,
      footnotes: { position: "beneathText", format: "lowerRoman", start: 3, restart: "eachPage" },
    });
    // What the model cannot hold is left to the file.
    const odd = settings('<w:footnotePr><w:pos w:val="sideways"/></w:footnotePr>');
    expect(readSettings(parseXml(odd).root)).toBeUndefined();
  });

  it("writes changes in their place, the separators and the rest kept", () => {
    const source = settings(
      '<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="x"/><w:footnotePr><w:footnote w:id="-1"/></w:footnotePr><w:compat/>',
    );
    expect(change(source, {})).toBe(source);
    const even = change(source, { evenAndOddHeaders: true });
    expect(even).toBe(
      source.replace("<w:characterSpacing", "<w:evenAndOddHeaders/><w:characterSpacing"),
    );
    expect(change(even, { evenAndOddHeaders: true })).toBe(even);
    expect(change(even, { evenAndOddHeaders: false })).toBe(source);
    const notes = change(source, {
      footnotes: { format: "upperRoman" },
      endnotes: { position: "sectEnd" },
    });
    expect(notes).toContain(
      '<w:footnotePr><w:numFmt w:val="upperRoman"/><w:footnote w:id="-1"/></w:footnotePr><w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr><w:compat/>',
    );
    expect(readSettings(parseXml(notes).root)?.endnotes).toEqual({ position: "sectEnd" });
  });

  it("makes a new part, and goes through a package and back", async () => {
    const made = newSettingsXml(false, { evenAndOddHeaders: true });
    expect(readSettings(parseXml(made).root)).toEqual({ evenAndOddHeaders: true });
    const bytes = await exportDocx({ ...createDocument(), settings: { evenAndOddHeaders: true } });
    expect((await importDocx(bytes)).document.settings).toEqual({ evenAndOddHeaders: true });

    const corpus = new URL("../../../corpus/word/08-newsletter.docx", import.meta.url);
    const read = await importDocx(new Uint8Array(readFileSync(corpus)));
    expect(read.document.settings?.evenAndOddHeaders).toBe(true);
    const part = async (b: Uint8Array) => (await readPackage(b)).text("/word/settings.xml");
    expect(await part(await exportDocx(read.document, read.package))).toBe(
      read.package.text("/word/settings.xml"),
    );
    const off = await exportDocx(
      { ...read.document, settings: { evenAndOddHeaders: false } },
      read.package,
    );
    expect(await part(off)).not.toContain("evenAndOddHeaders");
    expect((await importDocx(off)).document.settings).toEqual({ defaultTabStop: 708 });
  });
});

describe("w:trackRevisions", () => {
  it("reads on, off and Word's false values", () => {
    expect(read(settings(""))).toBe(false);
    expect(read(settings("<w:trackRevisions/>"))).toBe(true);
    expect(read(settings('<w:trackRevisions w:val="0"/>'))).toBe(false);
    expect(read(settings('<w:trackRevisions w:val="true"/>'))).toBe(true);
  });

  it("is written in its place among the settings, and removed", () => {
    const source = settings(
      '<w:zoom w:percent="100"/><w:proofState w:spelling="clean"/><w:defaultTabStop w:val="720"/>',
    );
    const on = toggle(source, true);
    expect(on).toBe(
      settings(
        '<w:zoom w:percent="100"/><w:proofState w:spelling="clean"/><w:trackRevisions/><w:defaultTabStop w:val="720"/>',
      ),
    );
    expect(toggle(on, true)).toBe(on);
    expect(toggle(on, false)).toBe(source);
    // First when nothing comes before it; into an empty element.
    expect(toggle(settings('<w:defaultTabStop w:val="720"/>'), true)).toBe(
      settings('<w:trackRevisions/><w:defaultTabStop w:val="720"/>'),
    );
    expect(toggle(`<w:settings xmlns:w="${W_NS}"/>`, true)).toBe(settings("<w:trackRevisions/>"));
    // An explicit "off" is replaced.
    expect(read(toggle(settings('<w:trackRevisions w:val="false"/>'), true))).toBe(true);
  });

  it("comes from the file and goes back to it", async () => {
    const corpus = new URL("../../../corpus/word/", import.meta.url);
    const bytes = (name: string) => new Uint8Array(readFileSync(new URL(name, corpus)));
    const redlined = await importDocx(bytes("02-services-agreement-redlined.docx"));
    expect(redlined.trackRevisions).toBe(true);
    const plain = await importDocx(bytes("05-business-letter.docx"));
    expect(plain.trackRevisions).toBe(false);

    // Unchanged: the settings part is the original's, byte for byte.
    const kept = await exportDocx(plain.document, plain.package);
    const readSettings = async (b: Uint8Array) => (await readPackage(b)).text("/word/settings.xml");
    expect(await readSettings(kept)).toBe(plain.package.text("/word/settings.xml"));
    const on = await exportDocx(plain.document, plain.package, { trackRevisions: true });
    expect((await importDocx(on)).trackRevisions).toBe(true);
    const off = await exportDocx(redlined.document, redlined.package, { trackRevisions: false });
    expect((await importDocx(off)).trackRevisions).toBe(false);
  });

  it("keeps changes recorded by the editor through export and import", async () => {
    const corpus = new URL("../../../corpus/word/", import.meta.url);
    const plain = await importDocx(
      new Uint8Array(readFileSync(new URL("05-business-letter.docx", corpus))),
    );
    const editor = createEditor({
      document: plain.document,
      author: "Reviewer",
      trackChanges: true,
    });
    const first = editor.state.doc.firstChild as NonNullable<typeof editor.state.doc.firstChild>;
    editor.select(1, 1 + Math.min(3, first.content.size));
    editor.commands.insertText("New");
    // A formatting change on original text, and on the paragraph.
    // After the deleted "Nor" and the inserted "New": original text.
    editor.select(1 + 6, 1 + 9);
    editor.commands.toggleMark("bold");
    editor.commands.setAlign("center");
    const exported = await exportDocx(editor.getDocument(), plain.package, {
      trackRevisions: editor.trackingChanges,
    });
    const again = await importDocx(exported);
    expect(again.trackRevisions).toBe(true);
    const marks = JSON.stringify(again.document.content.content?.[0]);
    expect(marks).toContain('"type":"insertion"');
    expect(marks).toContain('"author":"Reviewer"');
    expect(marks).toContain('"type":"formatChange"');
    expect(again.document.content.content?.[0]?.attrs?.formatChange).toMatchObject({
      author: "Reviewer",
    });
    // The same text and changes; only the verbatim XML Foli keeps is the new file's.
    const review = (d: { content: { content?: unknown[] } }) =>
      JSON.stringify(d.content.content?.[0], (key, value) =>
        key === "ext" || (key === "attrs" && value?.xml) ? undefined : value,
      );
    expect(review(again.document)).toEqual(review(editor.getDocument()));
  });

  it("reads a settings part it cannot parse as tracking off, and keeps it", async () => {
    const corpus = new URL("../../../corpus/word/", import.meta.url);
    const pkg = await readPackage(
      new Uint8Array(readFileSync(new URL("05-business-letter.docx", corpus))),
    );
    const broken = await pkg.write(
      new Map([
        ["/word/settings.xml", new TextEncoder().encode("<w:settings><oops></w:settings>")],
      ]),
      [],
    );
    const imported = await importDocx(broken);
    expect(imported.trackRevisions).toBe(false);
    const again = await readPackage(await exportDocx(imported.document, imported.package));
    expect(again.text("/word/settings.xml")).toBe("<w:settings><oops></w:settings>");
  });

  it("is written into a new package only when on", async () => {
    const document = createDocument();
    expect((await importDocx(await exportDocx(document))).trackRevisions).toBe(false);
    const on = await exportDocx(document, undefined, { trackRevisions: true });
    expect((await importDocx(on)).trackRevisions).toBe(true);
  });
});

describe("spelling marks hidden (38.3)", () => {
  const change = (source: string, value: Parameters<typeof withSettings>[2]) =>
    withSettings(source, parseXml(source).root, value);

  it("reads and writes w:hideSpellingErrors in CT_Settings' order, the rest as it was", () => {
    const hidden = settings(
      '<w:zoom w:percent="100"/><w:hideSpellingErrors/><w:hideGrammaticalErrors/><w:defaultTabStop w:val="720"/>',
    );
    expect(readSettings(parseXml(hidden).root)).toEqual({
      hideSpellingErrors: true,
      defaultTabStop: 720,
    });
    expect(readSettings(parseXml(settings('<w:hideSpellingErrors w:val="0"/>')).root)).toBe(
      undefined,
    );
    // Left out, or as it is: unchanged.
    expect(change(hidden, {})).toBe(hidden);
    expect(change(hidden, { hideSpellingErrors: true })).toBe(hidden);
    expect(change(hidden, { hideSpellingErrors: false })).toBe(
      settings(
        '<w:zoom w:percent="100"/><w:hideGrammaticalErrors/><w:defaultTabStop w:val="720"/>',
      ),
    );
    expect(
      change(settings('<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>'), {
        hideSpellingErrors: true,
      }),
    ).toBe(
      settings('<w:zoom w:percent="100"/><w:hideSpellingErrors/><w:defaultTabStop w:val="720"/>'),
    );
    expect(newSettingsXml(true, { hideSpellingErrors: true })).toContain(
      "<w:hideSpellingErrors/><w:trackRevisions/>",
    );
  });
});

describe("automatic hyphenation (38.4)", () => {
  it("reads and writes w:autoHyphenation after the default tab stop, the rest as it was", () => {
    const plain = settings(
      '<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>',
    );
    const on = settings(
      '<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:autoHyphenation/><w:characterSpacingControl w:val="doNotCompress"/>',
    );
    const change = (source: string, value: Parameters<typeof withSettings>[2]) =>
      withSettings(source, parseXml(source).root, value);
    expect(readSettings(parseXml(on).root)).toEqual({
      autoHyphenation: true,
      defaultTabStop: 720,
    });
    expect(change(plain, { autoHyphenation: true })).toBe(on);
    expect(change(on, { autoHyphenation: true })).toBe(on);
    expect(change(on, { autoHyphenation: false })).toBe(plain);
    expect(newSettingsXml(false, { autoHyphenation: true })).toContain("<w:autoHyphenation/>");
  });
});
