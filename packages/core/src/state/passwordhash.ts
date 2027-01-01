/**
 * The hash Word keeps of a protection's password (`w:documentProtection`; ECMA-376 part 1,
 * 17.15.1.29, and part 4, 14.7.1): the password made a 32-bit key as Word has done since 1997, the
 * key's hexadecimal text hashed with a salt, and the result hashed again with a counter as many
 * times as the file says. It is not encryption: the document is readable without the password, and
 * a 32-bit key hides little.
 *
 * Done here and not with the browser's `crypto.subtle`: a hundred thousand calls of it take seconds,
 * and it has no MD5, nor is there one on a page without https.
 */

/** The algorithms Foli checks, as `w:algorithmName` writes them. */
export type PasswordAlgorithm = "MD5" | "SHA-1" | "SHA-256" | "SHA-384" | "SHA-512";

/** What a file keeps of a password: never the password. */
export interface PasswordHash {
  readonly algorithm: PasswordAlgorithm;
  /** Base64. */
  readonly hash: string;
  /** Base64; "" for none. */
  readonly salt: string;
  readonly spinCount: number;
}

/** @internal Word's own count, and the most a file may ask for (the format's limit). */
export const SPIN_COUNT = 100_000;
/** @internal */
export const MAX_SPIN_COUNT = 10_000_000;
/** Word looks at this many characters. */
const PASSWORD_LENGTH = 15;

// ---------- the algorithms ----------

/** The first `count` primes. */
function primes(count: number): number[] {
  const found: number[] = [];
  for (let n = 2; found.length < count; n++) if (found.every((p) => n % p)) found.push(n);
  return found;
}

/** The first 64 bits of the fraction of the `root`-th root of `n`. */
function fraction(n: number, root: 2 | 3): bigint {
  const target = BigInt(n) << BigInt(64 * root);
  let low = 0n;
  let high = 1n << 72n;
  while (low < high) {
    const mid = (low + high + 1n) >> 1n;
    if (mid ** BigInt(root) <= target) low = mid;
    else high = mid - 1n;
  }
  return low & 0xffffffffffffffffn;
}

const high = (n: bigint) => Number(n >> 32n) | 0;
const low = (n: bigint) => Number(n & 0xffffffffn) | 0;

interface Tables {
  /** SHA-512's round constants, high and low halves; SHA-256's are the first 64 high ones. */
  readonly kh: Int32Array;
  readonly kl: Int32Array;
  /** The starting values: of SHA-512 (its high halves are SHA-256's) and of SHA-384. */
  readonly sha512: readonly bigint[];
  readonly sha384: readonly bigint[];
}
let made: Tables | undefined;
/** Worked out when first needed: 80 cube roots and 16 square roots, as the standard defines them. */
function tables(): Tables {
  if (!made) {
    const all = primes(80);
    const k = all.map((p) => fraction(p, 3));
    const h = all.slice(0, 16).map((p) => fraction(p, 2));
    made = {
      kh: Int32Array.from(k, high),
      kl: Int32Array.from(k, low),
      sha512: h.slice(0, 8),
      sha384: h.slice(8),
    };
  }
  return made;
}

/** `message` with a one bit, zeros and its length, in blocks of `block` bytes. */
function padded(message: Uint8Array, block: number, littleEndian = false): DataView {
  const lengthBytes = block / 8;
  const size = Math.ceil((message.length + 1 + lengthBytes) / block) * block;
  const bytes = new Uint8Array(size);
  bytes.set(message);
  bytes[message.length] = 0x80;
  const view = new DataView(bytes.buffer);
  // Messages here are far under 2^29 bytes: the length fits its low 32 bits.
  view.setUint32(littleEndian ? size - 8 : size - 4, message.length * 8, littleEndian);
  return view;
}

function bytesOf(words: ArrayLike<number>, count: number, littleEndian = false): Uint8Array {
  const view = new DataView(new ArrayBuffer(words.length * 4));
  for (let i = 0; i < words.length; i++) view.setInt32(i * 4, words[i] as number, littleEndian);
  return new Uint8Array(view.buffer, 0, count);
}

const rotateLeft = (x: number, n: number) => (x << n) | (x >>> (32 - n));
const rotateRight = (x: number, n: number) => (x >>> n) | (x << (32 - n));

const MD5_SHIFTS = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21];
const MD5_SINES = Int32Array.from({ length: 64 }, (_, i) =>
  Math.floor(Math.abs(Math.sin(i + 1)) * 2 ** 32),
);

function md5(message: Uint8Array): Uint8Array {
  const view = padded(message, 64, true);
  const h = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476].map((x) => x | 0);
  for (let at = 0; at < view.byteLength; at += 64) {
    let [a, b, c, d] = h as [number, number, number, number];
    for (let i = 0; i < 64; i++) {
      const round = i >> 4;
      const f = [(b & c) | (~b & d), (d & b) | (~d & c), b ^ c ^ d, c ^ (b | ~d)][round] as number;
      const g = [i, 5 * i + 1, 3 * i + 5, 7 * i][round] as number;
      const sum = (a + f + (MD5_SINES[i] as number) + view.getInt32(at + (g % 16) * 4, true)) | 0;
      a = d;
      d = c;
      c = b;
      b = (b + rotateLeft(sum, MD5_SHIFTS[round * 4 + (i % 4)] as number)) | 0;
    }
    [a, b, c, d].forEach((x, i) => {
      h[i] = ((h[i] as number) + x) | 0;
    });
  }
  return bytesOf(h, 16, true);
}

function sha1(message: Uint8Array): Uint8Array {
  const view = padded(message, 64);
  const h = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0].map((x) => x | 0);
  const w = new Int32Array(80);
  for (let at = 0; at < view.byteLength; at += 64) {
    for (let i = 0; i < 16; i++) w[i] = view.getInt32(at + i * 4);
    for (let i = 16; i < 80; i++)
      w[i] = rotateLeft(
        (w[i - 3] as number) ^ (w[i - 8] as number) ^ (w[i - 14] as number) ^ (w[i - 16] as number),
        1,
      );
    let [a, b, c, d, e] = h as [number, number, number, number, number];
    for (let i = 0; i < 80; i++) {
      const f =
        i < 20 ? (b & c) | (~b & d) : i < 40 || i >= 60 ? b ^ c ^ d : (b & c) | (d & (b | c));
      const k = i < 20 ? 0x5a827999 : i < 40 ? 0x6ed9eba1 : i < 60 ? 0x8f1bbcdc : 0xca62c1d6;
      const sum = (rotateLeft(a, 5) + f + e + k + (w[i] as number)) | 0;
      e = d;
      d = c;
      c = rotateLeft(b, 30);
      b = a;
      a = sum;
    }
    [a, b, c, d, e].forEach((x, i) => {
      h[i] = ((h[i] as number) + x) | 0;
    });
  }
  return bytesOf(h, 20);
}

function sha256(message: Uint8Array): Uint8Array {
  const { kh: k, sha512 } = tables();
  const view = padded(message, 64);
  const h = Int32Array.from(sha512, high);
  const w = new Int32Array(64);
  for (let at = 0; at < view.byteLength; at += 64) {
    for (let i = 0; i < 16; i++) w[i] = view.getInt32(at + i * 4);
    for (let i = 16; i < 64; i++) {
      const x = w[i - 15] as number;
      const y = w[i - 2] as number;
      w[i] =
        (w[i - 16] as number) +
        (rotateRight(x, 7) ^ rotateRight(x, 18) ^ (x >>> 3)) +
        (w[i - 7] as number) +
        (rotateRight(y, 17) ^ rotateRight(y, 19) ^ (y >>> 10));
    }
    let a = h[0] as number;
    let b = h[1] as number;
    let c = h[2] as number;
    let d = h[3] as number;
    let e = h[4] as number;
    let f = h[5] as number;
    let g = h[6] as number;
    let last = h[7] as number;
    for (let i = 0; i < 64; i++) {
      const one =
        (last +
          (rotateRight(e, 6) ^ rotateRight(e, 11) ^ rotateRight(e, 25)) +
          ((e & f) ^ (~e & g)) +
          (k[i] as number) +
          (w[i] as number)) |
        0;
      const two =
        ((rotateRight(a, 2) ^ rotateRight(a, 13) ^ rotateRight(a, 22)) +
          ((a & b) ^ (a & c) ^ (b & c))) |
        0;
      last = g;
      g = f;
      f = e;
      e = (d + one) | 0;
      d = c;
      c = b;
      b = a;
      a = (one + two) | 0;
    }
    [a, b, c, d, e, f, g, last].forEach((x, i) => {
      h[i] = (h[i] as number) + x;
    });
  }
  return bytesOf(h, 32);
}

/** One message's words: the same arrays for each, as a hash is made a hundred thousand times. */
const wordsHigh = new Int32Array(80);
const wordsLow = new Int32Array(80);

/** SHA-512, or SHA-384 (`length` 48): on halves of 32 bits, as big integers are far slower. */
function sha512(message: Uint8Array, length: 48 | 64): Uint8Array {
  const t = tables();
  const { kh, kl } = t;
  const start = length === 48 ? t.sha384 : t.sha512;
  const hh = Int32Array.from(start, high);
  const hl = Int32Array.from(start, low);
  const view = padded(message, 128);
  const wh = wordsHigh;
  const wl = wordsLow;
  for (let at = 0; at < view.byteLength; at += 128) {
    for (let i = 0; i < 16; i++) {
      wh[i] = view.getInt32(at + i * 8);
      wl[i] = view.getInt32(at + i * 8 + 4);
    }
    for (let i = 16; i < 80; i++) {
      const xh = wh[i - 15] as number;
      const xl = wl[i - 15] as number;
      const yh = wh[i - 2] as number;
      const yl = wl[i - 2] as number;
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
      const s1l =
        ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));
      const sum =
        (s0l >>> 0) + (s1l >>> 0) + ((wl[i - 7] as number) >>> 0) + ((wl[i - 16] as number) >>> 0);
      wl[i] = sum;
      wh[i] = s0h + s1h + (wh[i - 7] as number) + (wh[i - 16] as number) + ((sum / 2 ** 32) | 0);
    }
    let ah = hh[0] as number;
    let al = hl[0] as number;
    let bh = hh[1] as number;
    let bl = hl[1] as number;
    let ch = hh[2] as number;
    let cl = hl[2] as number;
    let dh = hh[3] as number;
    let dl = hl[3] as number;
    let eh = hh[4] as number;
    let el = hl[4] as number;
    let fh = hh[5] as number;
    let fl = hl[5] as number;
    let gh = hh[6] as number;
    let gl = hl[6] as number;
    let ih = hh[7] as number;
    let il = hl[7] as number;
    for (let i = 0; i < 80; i++) {
      const s1h =
        ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
      const s1l =
        ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const oneLow =
        (il >>> 0) +
        (s1l >>> 0) +
        (((el & fl) ^ (~el & gl)) >>> 0) +
        ((kl[i] as number) >>> 0) +
        ((wl[i] as number) >>> 0);
      const oneHigh =
        (ih +
          s1h +
          ((eh & fh) ^ (~eh & gh)) +
          (kh[i] as number) +
          (wh[i] as number) +
          ((oneLow / 2 ** 32) | 0)) |
        0;
      const s0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
      const s0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const twoLow = (s0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0);
      const twoHigh = (s0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + ((twoLow / 2 ** 32) | 0)) | 0;
      ih = gh;
      il = gl;
      gh = fh;
      gl = fl;
      fh = eh;
      fl = el;
      const e = (dl >>> 0) + (oneLow >>> 0);
      eh = (dh + oneHigh + ((e / 2 ** 32) | 0)) | 0;
      el = e | 0;
      dh = ch;
      dl = cl;
      ch = bh;
      cl = bl;
      bh = ah;
      bl = al;
      const a = (oneLow >>> 0) + (twoLow >>> 0);
      ah = (oneHigh + twoHigh + ((a / 2 ** 32) | 0)) | 0;
      al = a | 0;
    }
    const add = (i: number, top: number, bottom: number) => {
      const sum = ((hl[i] as number) >>> 0) + (bottom >>> 0);
      hl[i] = sum;
      hh[i] = (hh[i] as number) + top + ((sum / 2 ** 32) | 0);
    };
    add(0, ah, al);
    add(1, bh, bl);
    add(2, ch, cl);
    add(3, dh, dl);
    add(4, eh, el);
    add(5, fh, fl);
    add(6, gh, gl);
    add(7, ih, il);
  }
  const words = new Int32Array(16);
  for (let i = 0; i < 8; i++) {
    words[i * 2] = hh[i] as number;
    words[i * 2 + 1] = hl[i] as number;
  }
  return bytesOf(words, length);
}

const DIGESTS: Readonly<Record<PasswordAlgorithm, (message: Uint8Array) => Uint8Array>> = {
  MD5: md5,
  "SHA-1": sha1,
  "SHA-256": sha256,
  "SHA-384": (message) => sha512(message, 48),
  "SHA-512": (message) => sha512(message, 64),
};

/** `message` hashed once. @internal */
export const digest = (algorithm: PasswordAlgorithm, message: Uint8Array): Uint8Array =>
  DIGESTS[algorithm](message);

// ---------- Word's key ----------

/** ECMA-376 part 4, 14.7.1: a start for each length, and what each bit of each character flips. */
const INITIAL = [
  0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9,
  0x280c, 0xa96a, 0x4ec3,
];
const FLIPS = [
  [0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09],
  [0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7, 0x9dcf, 0x2bbf],
  [0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0],
  [0x0375, 0x06ea, 0x0dd4, 0x1ba8, 0x3750, 0x6ea0, 0xdd40],
  [0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5],
  [0x6f45, 0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a],
  [0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc, 0x5fd9],
  [0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0],
  [0xb861, 0x60e3, 0xc1c6, 0x93ad, 0x377b, 0x6ef6, 0xddec],
  [0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10],
  [0xaa51, 0x4483, 0x8906, 0x022d, 0x045a, 0x08b4, 0x1168],
  [0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c],
  [0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad],
  [0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373, 0x06e6, 0x0dcc],
  [0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4],
];

/** `password` as Word hashes it: its key's bytes, the lowest first, in hexadecimal, as UTF-16. */
function keyText(password: string): Uint8Array {
  const chars = password.slice(0, PASSWORD_LENGTH);
  const bytes = Array.from({ length: chars.length }, (_, i) => {
    const code = chars.charCodeAt(i);
    return code & 0xff || code >> 8;
  });
  let top = INITIAL[bytes.length - 1] ?? 0;
  bytes.forEach((byte, i) => {
    const flips = FLIPS[PASSWORD_LENGTH - bytes.length + i] as number[];
    flips.forEach((flip, bit) => {
      if (byte & (1 << bit)) top ^= flip;
    });
  });
  let bottom = 0;
  const turn = (by: number) => {
    bottom = (((bottom >> 14) & 1) | ((bottom << 1) & 0x7fff)) ^ by;
  };
  for (const byte of [...bytes].reverse()) turn(byte);
  turn(bytes.length ^ 0xce4b);
  const text = [bottom & 0xff, bottom >> 8, top & 0xff, top >> 8]
    .map((byte) => byte.toString(16).toUpperCase().padStart(2, "0"))
    .join("");
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) out[i * 2] = text.charCodeAt(i);
  return out;
}

// ---------- hashing ----------

/** How long it hashes before it lets the page do something else, in ms. */
const SLICE = 12;

/** The bytes of a base64 text, null when it is none. @internal */
export function fromBase64(text: string): Uint8Array | null {
  try {
    return Uint8Array.from(atob(text), (c) => c.charCodeAt(0));
  } catch {
    return null;
  }
}
const toBase64 = (bytes: Uint8Array) => btoa(String.fromCharCode(...bytes));

/** The hash of `password`, in slices the page stays alive between. */
async function spin(
  password: string,
  algorithm: PasswordAlgorithm,
  salt: Uint8Array,
  spinCount: number,
): Promise<Uint8Array> {
  const key = keyText(password);
  const first = new Uint8Array(salt.length + key.length);
  first.set(salt);
  first.set(key, salt.length);
  let hash = digest(algorithm, first);
  const message = new Uint8Array(hash.length + 4);
  const view = new DataView(message.buffer);
  let since = Date.now();
  for (let i = 0; i < spinCount; i++) {
    message.set(hash);
    view.setUint32(hash.length, i, true);
    hash = digest(algorithm, message);
    if (i % 256 === 255 && Date.now() - since > SLICE) {
      await new Promise((resolve) => setTimeout(resolve));
      since = Date.now();
    }
  }
  return hash;
}

/** What a file keeps of `password`, hashed with `algorithm` and a new random salt of 16 bytes. @internal */
export async function hashPasswordWith(
  password: string,
  algorithm: PasswordAlgorithm,
  spinCount: number,
): Promise<PasswordHash> {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const hash = await spin(password, algorithm, salt, spinCount);
  return { algorithm, hash: toBase64(hash), salt: toBase64(salt), spinCount };
}

/**
 * @internal What a file keeps of `password`, as Word writes it: SHA-512, 100,000 times. Word looks at the
 * first 15 characters.
 */
export const hashPassword = (password: string): Promise<PasswordHash> =>
  hashPasswordWith(password, "SHA-512", SPIN_COUNT);

/** @internal Whether `password` is the one `kept` was made of. */
export async function checkPassword(password: string, kept: PasswordHash): Promise<boolean> {
  const salt = fromBase64(kept.salt);
  const wanted = fromBase64(kept.hash);
  if (!salt || !wanted?.length || !(kept.spinCount >= 0 && kept.spinCount <= MAX_SPIN_COUNT))
    return false;
  const hash = await spin(password, kept.algorithm, salt, kept.spinCount);
  return hash.length === wanted.length && hash.every((byte, i) => byte === wanted[i]);
}
