/**
 * A document's protection as it is kept (ADR-0032): Word's `w:documentProtection`, in the entry
 * `PROTECTION` of the envelope's `controls`, a control no text names. There, and not among the
 * settings, because the releases before this one stop a shared session at a setting they do not
 * know, and take, keep and ignore such an entry.
 */

import type { ControlJSON, FoliDocument } from "../v3/document.js";
import { MAX_SPIN_COUNT, type PasswordAlgorithm, type PasswordHash } from "./passwordhash.js";
import { type EditorState, PluginKey } from "./state.js";
import { wordContext } from "./word.js";

/** What a protected document still lets its readers do, as `w:edit` says it. */
export type ProtectionKind = "readOnly" | "comments" | "trackedChanges" | "forms";

/** A document's protection, as Word's Restrict Editing starts it. A guard against slips, not security. */
export interface DocumentProtection {
  /**
   * `readOnly`: nothing changes. `comments`: only comments do. `trackedChanges`: every change is
   * tracked, none accepted or rejected. `forms`: only content controls are filled in.
   */
  readonly kind: ProtectionKind;
  /**
   * Whether stopping it takes a password. `unknown`: one hashed in a way Foli does not check, kept
   * as it is, so only Word stops it.
   */
  readonly password: "none" | "set" | "unknown";
  /** It also limits formatting to some styles (`w:formatting`), which Foli keeps and does not follow. */
  readonly formatting: boolean;
}

/** @internal The entry of the envelope's `controls` that says it. */
export const PROTECTION = "foli:protection";

const KINDS: ReadonlySet<string> = new Set<ProtectionKind>([
  "readOnly",
  "comments",
  "trackedChanges",
  "forms",
]);

/** `w:cryptAlgorithmSid`'s numbers Foli checks (ECMA-376 part 4, 14.7.1). */
const SIDS: Readonly<Record<string, PasswordAlgorithm>> = {
  "3": "MD5",
  "4": "SHA-1",
  "12": "SHA-256",
  "13": "SHA-384",
  "14": "SHA-512",
};
const NAMES: ReadonlySet<string> = new Set(Object.values(SIDS));
const sidOf = (algorithm: PasswordAlgorithm) =>
  Object.keys(SIDS).find((sid) => SIDS[sid] === algorithm) as string;

/** @internal What the kept XML says, enforced or not. */
export interface KeptProtection {
  readonly protection: DocumentProtection | null;
  readonly formatting: boolean;
  /** The password's hash, when it can be checked. */
  readonly hash: PasswordHash | null;
}

const ENTITIES: Readonly<Record<string, string>> = {
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  amp: "&",
};

/** The attributes of the one element of `xml`, by local name. @internal */
export function protectionAttributes(xml: string): Record<string, string> {
  const out: Record<string, string> = Object.create(null);
  // One element without children: bounded by the length the model takes.
  for (const [, name, value] of xml.matchAll(/\s(?:[\w.-]+:)?([\w.-]+)="([^"]*)"/g))
    out[name as string] = (value as string).replace(
      /&(lt|gt|quot|apos|amp);/g,
      (_, entity) => ENTITIES[entity] as string,
    );
  return out;
}

const isOn = (value: string | undefined) => value === "1" || value === "true" || value === "on";

function parse(control: ControlJSON): KeptProtection {
  const a = protectionAttributes(control.ext ?? "");
  const formatting = isOn(a.formatting);
  // Word 2007's names, or ISO/IEC 29500's.
  const named = a.hashValue !== undefined || a.algorithmName !== undefined;
  const value = (named ? a.hashValue : a.hash) ?? "";
  const algorithm = named ? a.algorithmName : SIDS[a.cryptAlgorithmSid ?? ""];
  const spins = (named ? a.spinCount : a.cryptSpinCount) ?? "0";
  const spinCount = /^\d{1,9}$/.test(spins) ? Number(spins) : Number.POSITIVE_INFINITY;
  const hash =
    value && algorithm && NAMES.has(algorithm) && spinCount <= MAX_SPIN_COUNT
      ? {
          algorithm: algorithm as PasswordAlgorithm,
          hash: value,
          salt: (named ? a.saltValue : a.salt) ?? "",
          spinCount,
        }
      : null;
  const followed = isOn(a.enforcement) && KINDS.has(a.edit ?? "");
  return {
    protection: followed
      ? {
          kind: a.edit as ProtectionKind,
          password: hash ? "set" : value || algorithm ? "unknown" : "none",
          formatting,
        }
      : null,
    formatting,
    hash,
  };
}

const parsed = new WeakMap<ControlJSON, KeptProtection>();

/** @internal What `controls` keep of a protection, null when nothing. Cheap: asked at every key. */
export function keptProtection(
  controls: Readonly<Record<string, ControlJSON>> | undefined,
): KeptProtection | null {
  const control = controls && Object.hasOwn(controls, PROTECTION) ? controls[PROTECTION] : null;
  if (!control) return null;
  let kept = parsed.get(control);
  if (!kept) {
    kept = parse(control);
    parsed.set(control, kept);
  }
  return kept;
}

/** @internal The plugin that follows it (`protectionPlugin`). */
export const protectionKey = new PluginKey<never>("protection");

/** @internal What `state`'s document keeps, followed or not. */
export const keptOf = (state: EditorState): KeptProtection | null =>
  keptProtection(wordContext(state)?.envelope.controls);

/**
 * The protection `state`'s document has and this editor follows, null for none (and with
 * `createEditor({ protection: "ignore" })`). The same in the body's editor and its stories'.
 */
export const documentProtection = (state: EditorState): DocumentProtection | null => {
  const protection = keptOf(state)?.protection ?? null;
  return protection && state.plugins.some((plugin) => plugin.key === protectionKey)
    ? protection
    : null;
};

/** The protection `document` opens with, null for none (also one that is set but not enforced). */
export const protectionOf = (document: FoliDocument): DocumentProtection | null =>
  keptProtection(document.controls)?.protection ?? null;

/**
 * @internal The entry for protection of `kind` (null: none, said so, since the file it came from
 * may say another), its password's hash written as Word writes it.
 */
export function protectionEntry(
  kind: ProtectionKind | null,
  hash: PasswordHash | null,
  formatting: boolean,
): ControlJSON {
  const attributes: [string, string][] = [
    ...(formatting ? [["formatting", "1"] as [string, string]] : []),
    ...(kind
      ? ([
          ["edit", kind],
          ["enforcement", "1"],
        ] as [string, string][])
      : []),
    ...(kind && hash
      ? ([
          ["cryptProviderType", "rsaAES"],
          ["cryptAlgorithmClass", "hash"],
          ["cryptAlgorithmType", "typeAny"],
          ["cryptAlgorithmSid", sidOf(hash.algorithm)],
          ["cryptSpinCount", String(hash.spinCount)],
          ["hash", hash.hash],
          ["salt", hash.salt],
        ] as [string, string][])
      : []),
  ];
  return {
    kind: "other",
    ext: `<w:documentProtection${attributes.map(([n, v]) => ` w:${n}="${v}"`).join("")}/>`,
  };
}
