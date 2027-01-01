import { describe, expect, it, vi } from "vitest";
import {
  checkPassword,
  digest,
  hashPassword,
  type PasswordAlgorithm,
  SPIN_COUNT,
} from "./passwordhash.js";

// A password's 100,000 rounds take seconds while every test runs.
vi.setConfig({ testTimeout: 30_000 });

const text = (s: string) => new TextEncoder().encode(s);
const hex = (bytes: Uint8Array) => [...bytes].map((b) => b.toString(16).padStart(2, "0")).join("");

describe("the digests", () => {
  // The browser's own, over every length around the block sizes.
  it.each<PasswordAlgorithm>(["SHA-1", "SHA-256", "SHA-384", "SHA-512"])(
    "%s is the standard's",
    async (name) => {
      for (const length of [0, 1, 3, 55, 56, 63, 64, 65, 111, 112, 127, 128, 200, 300]) {
        const message = text("aZ9é".repeat(100)).slice(0, length);
        const wanted = new Uint8Array(await crypto.subtle.digest(name, message));
        expect(hex(digest(name, message))).toBe(hex(wanted));
      }
    },
  );

  it("MD5 is the standard's (RFC 1321)", () => {
    const md5 = (s: string) => hex(digest("MD5", text(s)));
    expect(md5("")).toBe("d41d8cd98f00b204e9800998ecf8427e");
    expect(md5("message digest")).toBe("f96b697d7cb7938d525a2f31aaf161d0");
    expect(md5("1234567890".repeat(8))).toBe("57edf4a22be3c955ac49da2e2107b67a");
  });
});

// A hundred thousand rounds each: seconds while every other test runs beside them.
describe("Word's passwords", { timeout: 30_000 }, () => {
  // Written by Word 16 (`Document.Protect`), the password "Secret1".
  const word = {
    algorithm: "SHA-512",
    hash: "6igKb/GGTqapT4yNkoIxkpCJRXacSQHAWakSdVVc5J/ZNJnOPl0gpM6fsers/HgFQDnNfW4FzbF9ZK+cvbi6tA==",
    salt: "jsHk/syK0z1E1qhYXOPqUQ==",
    spinCount: 100_000,
  } as const;

  it("takes the one Word hashed, and no other", async () => {
    expect(await checkPassword("Secret1", word)).toBe(true);
    expect(await checkPassword("secret1", word)).toBe(false);
    expect(await checkPassword("", word)).toBe(false);
  });

  it("hashes with a new salt each time, and keeps nothing of the password", async () => {
    const [a, b] = await Promise.all([
      hashPassword("Ünïcode ✓ 123"),
      hashPassword("Ünïcode ✓ 123"),
    ]);
    expect(a.spinCount).toBe(SPIN_COUNT);
    expect(a.salt).not.toBe(b.salt);
    expect(a.hash).not.toBe(b.hash);
    expect(JSON.stringify(a)).not.toContain("123");
    expect(await checkPassword("Ünïcode ✓ 123", a)).toBe(true);
  });

  it("does not hash more often than the format allows, nor with what is no base64", async () => {
    expect(await checkPassword("Secret1", { ...word, spinCount: 1e12 })).toBe(false);
    expect(await checkPassword("Secret1", { ...word, salt: "%%" })).toBe(false);
    expect(await checkPassword("Secret1", { ...word, hash: "" })).toBe(false);
  });

  it("leaves the page alive while it hashes", async () => {
    let turns = 0;
    const timer = setInterval(() => turns++);
    await hashPassword("x");
    clearInterval(timer);
    expect(turns).toBeGreaterThan(2);
  });
});
