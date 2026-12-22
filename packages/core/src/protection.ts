import { sha1 } from "@noble/hashes/legacy";
import { sha256, sha384, sha512 } from "@noble/hashes/sha2";
import { randomBytes } from "@noble/hashes/utils";
import { utf16le } from "./password.js";

/**
 * Password verifiers of w:documentProtection (ECMA-376 Part 1 §17.15.1.29)
 * and w:writeProtection (§17.15.1.93).
 *
 * These are editing restrictions, not encryption: the document stays
 * readable, and the hash only decides whether the application lets the user
 * stop the restriction.
 *
 * For w:documentProtection, Word hashes a password in two stages. First it
 * reduces the password to the 32-bit key of the legacy binary format
 * (ECMA-376 Part 4 §14.7.1; the low word is the MS-OFFCRYPTO §2.3.7.1 XOR
 * verifier and the high word the §2.3.7.2 XOR key). Then it hashes the salt
 * followed by that key written as a UTF-16LE hex string, and re-hashes the
 * result spinCount times with a little-endian counter appended (MS-OI29500
 * §2.1.402 a, b, e). For w:writeProtection, Word skips the first stage and
 * hashes the password itself as UTF-16LE (found from files Word for Mac
 * 16.115 saved: test/fixtures/encryption/word-write-password.docx). Both
 * attribute spellings carry this same value: the transitional one
 * (w:cryptAlgorithmSid, w:cryptSpinCount, w:hash, w:salt), which Word still
 * writes by default, and the ISO one (w:algorithmName, w:spinCount,
 * w:hashValue, w:saltValue), which it writes when its UseIsoPasswordVerifier
 * registry setting is on (§2.1.402 f).
 */

/** ECMA-376 Part 4 §14.7.1, "InitialCode": the high word for an all-zero
 * password of each length 1..15. */
const INITIAL_CODE = [
  0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e,
  0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3,
];

/** ECMA-376 Part 4 §14.7.1, "EncryptionMatrix": one row per character
 * position (the last character uses the last row), one column per bit 0..6. */
const ENCRYPTION_MATRIX = [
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

const MAX_LEGACY_PASSWORD_LENGTH = 15;

/**
 * The legacy 32-bit Word password key (ECMA-376 Part 4 §14.7.1). The
 * password is cut to 15 characters and each character becomes one byte: its
 * low byte, or its high byte when the low byte is zero. An empty password
 * gives 0.
 */
export function legacyPasswordKey(password: string): number {
  const bytes: number[] = [];
  for (let i = 0; i < Math.min(password.length, MAX_LEGACY_PASSWORD_LENGTH); i++) {
    const unit = password.charCodeAt(i);
    bytes.push(unit & 0xff || unit >> 8);
  }
  if (bytes.length === 0) return 0;

  let high = INITIAL_CODE[bytes.length - 1];
  bytes.forEach((byte, i) => {
    const row = ENCRYPTION_MATRIX[MAX_LEGACY_PASSWORD_LENGTH - bytes.length + i];
    for (let bit = 0; bit < 7; bit++) if (byte & (1 << bit)) high ^= row[bit];
  });

  // The verifier runs over the bytes in reverse, then over the length.
  let low = 0;
  for (const byte of [...bytes].reverse().concat(bytes.length)) {
    low = (((low >> 14) & 1) | ((low << 1) & 0x7fff)) ^ byte;
  }
  low ^= 0xce4b;

  return ((high << 16) | low) >>> 0;
}

const HASHES = { "SHA-1": sha1, "SHA-256": sha256, "SHA-384": sha384, "SHA-512": sha512 } as const;
type HashName = keyof typeof HASHES;

/** w:cryptAlgorithmSid values (§17.15.1.29) of the hashes this reads. */
const HASH_OF_SID: Record<string, HashName> = { "4": "SHA-1", "12": "SHA-256", "13": "SHA-384", "14": "SHA-512" };

/** Word accepts spin counts from 0 to 10,000,000 (MS-OI29500 §2.1.402 d). */
const MAX_SPIN_COUNT = 10_000_000;

/** The element whose password a hash checks: Word hashes them differently. */
export type HashedElement = "documentProtection" | "writeProtection";

/** A legacy key as Word prints it to hash it: byte-reversed, upper-case hex. */
function legacyKeyText(key: number): string {
  return [0, 8, 16, 24].map((shift) => ((key >>> shift) & 0xff).toString(16).padStart(2, "0")).join("").toUpperCase();
}

/** The text Word hashes for `password` in `element`. */
function hashedText(password: string, element: HashedElement): string {
  return element === "documentProtection" ? legacyKeyText(legacyPasswordKey(password)) : password;
}

/** The spun hash Word stores for `password` in `element`. */
export function wordPasswordHash(password: string, algorithm: HashName, salt: Uint8Array, spinCount: number, element: HashedElement): Uint8Array {
  return spunHash(hashedText(password, element), algorithm, salt, spinCount);
}

function spunHash(text: string, algorithm: HashName, salt: Uint8Array, spinCount: number): Uint8Array {
  const hash = HASHES[algorithm];
  const encoded = utf16le(text);
  const input = new Uint8Array(salt.length + encoded.length);
  input.set(salt);
  input.set(encoded, salt.length);

  let digest = hash(input);
  const round = new Uint8Array(digest.length + 4);
  const counter = new DataView(round.buffer, digest.length);
  for (let i = 0; i < spinCount; i++) {
    round.set(digest);
    counter.setUint32(0, i, true);
    digest = hash(round);
  }
  return digest;
}

function toBase64(bytes: Uint8Array): string {
  return btoa(String.fromCharCode(...bytes));
}

function fromBase64(text: string): Uint8Array | null {
  try {
    return Uint8Array.from(atob(text), (ch) => ch.charCodeAt(0));
  } catch {
    return null;
  }
}

/** The password attributes Word writes: SHA-512, a 16-byte random salt and
 * 100,000 spins, in Word's attribute order. Keys are local names. */
export function passwordHashAttrs(password: string, element: HashedElement): Record<string, string> {
  return hashAttrs(hashedText(password, element));
}

/** The w:documentProtection password attributes for a Word 97-2003 .doc's
 * 32-bit protection key (the DOP's lKeyProtDoc), as Word writes them when it
 * saves the .doc as .docx: the key is the password's first stage. */
export function legacyKeyHashAttrs(key: number): Record<string, string> {
  return hashAttrs(legacyKeyText(key));
}

function hashAttrs(text: string): Record<string, string> {
  const salt = randomBytes(16);
  const spinCount = 100000;
  return {
    cryptProviderType: "rsaAES",
    cryptAlgorithmClass: "hash",
    cryptAlgorithmType: "typeAny",
    cryptAlgorithmSid: "14",
    cryptSpinCount: String(spinCount),
    hash: toBase64(spunHash(text, "SHA-512", salt, spinCount)),
    salt: toBase64(salt),
  };
}

/** The attribute local names that hold a password verifier, in both
 * spellings, with the vendor-extension attributes that go with them. */
export const PASSWORD_HASH_ATTRS = [
  "cryptProviderType", "cryptAlgorithmClass", "cryptAlgorithmType", "cryptAlgorithmSid",
  "cryptSpinCount", "cryptProvider", "algIdExt", "algIdExtSource", "cryptProviderTypeExt",
  "cryptProviderTypeExtSource", "hash", "salt",
  "algorithmName", "hashValue", "saltValue", "spinCount",
] as const;

/** True when the attributes (local name → value) hold a password hash. */
export function hasPasswordHash(attrs: Record<string, string | undefined>): boolean {
  return !!(attrs.hashValue ?? attrs.hash);
}

/**
 * Check `password` against an element's password attributes (local name →
 * value), in either spelling. With no stored hash every password passes:
 * the restriction has no password. A hash this cannot compute (an algorithm
 * outside SHA-1/256/384/512, an out-of-range spin count) fails.
 */
export function verifyPasswordHash(attrs: Record<string, string | undefined>, password: string, element: HashedElement): boolean {
  const stored = attrs.hashValue ?? attrs.hash;
  if (!stored) return true;
  const iso = attrs.hashValue !== undefined;
  const algorithm = iso ? attrs.algorithmName : HASH_OF_SID[attrs.cryptAlgorithmSid ?? ""];
  const salt = fromBase64((iso ? attrs.saltValue : attrs.salt) ?? "");
  const spinCount = Number((iso ? attrs.spinCount : attrs.cryptSpinCount) ?? "0");
  if (!algorithm || !(algorithm in HASHES) || !salt) return false;
  if (!Number.isInteger(spinCount) || spinCount < 0 || spinCount > MAX_SPIN_COUNT) return false;
  return toBase64(wordPasswordHash(password, algorithm as HashName, salt, spinCount, element)) === stored;
}
