import {
  createDocument,
  createEditor,
  documentProtection,
  protectDocument,
  protectionOf,
  unprotectDocument,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";

/** What Word 16 writes for `Document.Protect(wdAllowOnlyFormFields, , "Secret1")`. */
const WORD =
  '<w:documentProtection w:edit="forms" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="e7eHQHDbVaFrBuDhHuHOlK/w5vc+7Bk3uA05SQPZHHpo++JH2Lj7mpr0t/MEDDZzHe1nxSlT+8Nbx9vmnpUq3w==" w:salt="lsynGi73tKc8JOYO2jY6bw=="/>';
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const settingsOf = async (bytes: Uint8Array) =>
  (await readPackage(bytes)).text("/word/settings.xml") as string;

/** A file whose settings are `inner`. */
async function file(inner: string): Promise<Uint8Array> {
  const pkg = await readPackage(await exportDocx(createDocument()));
  const part = `<w:settings xmlns:w="${W}"><w:zoom w:percent="100"/>${inner}<w:defaultTabStop w:val="720"/></w:settings>`;
  return pkg.write(new Map([["/word/settings.xml", new TextEncoder().encode(part)]]), []);
}

describe("a document's protection (ADR-0032)", () => {
  it("is read from a file of Word's, and left as it is when nothing of it changes", async () => {
    const bytes = await file(WORD);
    const { document, package: pkg } = await importDocx(bytes);
    expect(protectionOf(document)).toEqual({ kind: "forms", password: "set", formatting: false });
    const again = await exportDocx(document, pkg);
    expect(await settingsOf(again)).toBe(await settingsOf(bytes));
    // Without the package it came in, too.
    expect(await settingsOf(await exportDocx(document))).toContain(WORD);
  });

  it("is none where the element says nothing, which opens and stays as it is", async () => {
    const bytes = await file("<w:documentProtection/>");
    const { document, package: pkg } = await importDocx(bytes);
    expect(protectionOf(document)).toBeNull();
    expect(await settingsOf(await exportDocx(document, pkg))).toBe(await settingsOf(bytes));
  });

  it("is stopped with the password Word gave it, and is then gone from the file", async () => {
    const { document, package: pkg } = await importDocx(await file(WORD));
    const editor = createEditor({ document });
    expect(await unprotectDocument(editor, "secret")).toBe("wrongPassword");
    expect(await unprotectDocument(editor, "Secret1")).toBe("stopped");
    const settings = await settingsOf(await exportDocx(editor.getDocument(), pkg));
    expect(settings).not.toContain("documentProtection");
    expect(settings).toContain('<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>');
  }, 20_000);

  it("is written in its place, its formatting limit kept", async () => {
    const limited = '<w:trackRevisions/><w:documentProtection w:formatting="1" w:enforcement="0"/>';
    const { document, package: pkg } = await importDocx(await file(limited));
    expect(protectionOf(document)).toBeNull();
    const editor = createEditor({ document });
    await protectDocument(editor, "trackedChanges");
    expect(await settingsOf(await exportDocx(editor.getDocument(), pkg))).toContain(
      '<w:trackRevisions/><w:documentProtection w:formatting="1" w:edit="trackedChanges" w:enforcement="1"/><w:defaultTabStop',
    );
  });

  it("with a password comes back as it went, and turns tracking on as Word does", async () => {
    const editor = createEditor({ document: createDocument() });
    await protectDocument(editor, "trackedChanges", "Ünïcode");
    const bytes = await exportDocx(editor.getDocument());
    const settings = await settingsOf(bytes);
    expect(settings).toMatch(
      /<w:trackRevisions\/><w:documentProtection w:edit="trackedChanges" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="[\w+/]{86}==" w:salt="[\w+/]{22}=="\/>/,
    );
    expect(settings).not.toContain("nicode");
    const again = createEditor({ document: (await importDocx(bytes)).document });
    expect(documentProtection(again.state)?.kind).toBe("trackedChanges");
    expect(await unprotectDocument(again, "Ünïcode")).toBe("stopped");
  }, 20_000);

  it("in ISO/IEC 29500's words is read and kept too", async () => {
    const iso =
      '<w:documentProtection w:edit="readOnly" w:enforcement="1" w:algorithmName="SHA-512" w:hashValue="AAAA" w:saltValue="AAAA" w:spinCount="1000"/>';
    const { document, package: pkg } = await importDocx(await file(iso));
    expect(protectionOf(document)).toMatchObject({ kind: "readOnly", password: "set" });
    expect(await settingsOf(await exportDocx(document, pkg))).toContain(iso);
  });
});
