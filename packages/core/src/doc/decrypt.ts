// A password-encrypted Word 6.0-2003 .doc ([MS-DOC] 2.2.6.2, [MS-OFFCRYPTO]
// 2.3.5 and 2.3.6). The FIB's fEncrypted says so, and its lKey is the size
// of the encryption header at the start of the Table stream. The WordDocument
// stream after its first 68 bytes (the FibBase), the Table stream after the
// header, and the Data stream are RC4-encrypted in 512-byte blocks, each with
// its own key made from the password, the salt and the block number.
import { md5, sha1 } from "@noble/hashes/legacy";
import { PasswordError, utf16le } from "../password.js";
import { u16, u32 } from "./bytes.js";
import { deobfuscate, xorArrayFor } from "./xor.js";

/** The bytes of the FibBase, which are never encrypted. */
const FIB_BASE_SIZE = 0x44;
const BLOCK_SIZE = 512;

export function rc4(key: Uint8Array, data: Uint8Array): Uint8Array {
  const s = new Uint8Array(256);
  for (let i = 0; i < 256; i++) s[i] = i;
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + s[i] + key[i % key.length]) & 255;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
  }
  const out = new Uint8Array(data.length);
  for (let n = 0, i = 0, j = 0; n < data.length; n++) {
    i = (i + 1) & 255;
    j = (j + s[i]) & 255;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
    out[n] = data[n] ^ s[(s[i] + s[j]) & 255];
  }
  return out;
}

function concat(...parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

function le32(value: number): Uint8Array {
  const out = new Uint8Array(4);
  new DataView(out.buffer).setUint32(0, value, true);
  return out;
}

function equal(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, i) => byte === b[i]);
}

/** The key of each 512-byte block, after the password is checked against the header. */
function blockKeys(header: Uint8Array, password: string): (block: number) => Uint8Array {
  const major = u16(header, 0);
  const minor = u16(header, 2);
  if (major === 1 && minor === 1) {
    // Office 97 RC4 (2.3.6.1, 2.3.6.2): MD5 of the password, mixed with the salt.
    const salt = header.subarray(4, 20);
    const truncated = md5(utf16le(password)).subarray(0, 5);
    const mixed = md5(concat(...Array.from({ length: 16 }, () => concat(truncated, salt)))).subarray(0, 5);
    const keyFor = (block: number): Uint8Array => md5(concat(mixed, le32(block)));
    const verifier = rc4(keyFor(0), header.subarray(20, 52));
    if (!equal(md5(verifier.subarray(0, 16)), verifier.subarray(16))) throw new PasswordError("incorrect");
    return keyFor;
  }
  if (major >= 2 && major <= 4 && minor === 2) {
    // RC4 CryptoAPI (2.3.5.1, 2.3.5.2): SHA-1 of the salted password.
    const headerSize = u32(header, 8);
    const algId = u32(header, 12 + 8);
    if (algId !== 0x6801) throw new Error(`unsupported format: a password-protected document encrypted with algorithm 0x${algId.toString(16)}`);
    const keyBits = u32(header, 12 + 16) || 40;
    const verifierAt = 12 + headerSize;
    const saltSize = u32(header, verifierAt);
    const salt = header.subarray(verifierAt + 4, verifierAt + 4 + saltSize);
    const hashed = sha1(concat(salt, utf16le(password)));
    // A 40-bit key is used as 128 bits with the last 11 bytes zero.
    const keyFor = (block: number): Uint8Array => {
      const key = sha1(concat(hashed, le32(block)));
      return keyBits === 40 ? concat(key.subarray(0, 5), new Uint8Array(11)) : key.subarray(0, keyBits / 8);
    };
    const encryptedVerifier = header.subarray(verifierAt + 4 + saltSize, verifierAt + 20 + saltSize);
    const hashSize = u32(header, verifierAt + 20 + saltSize);
    const encryptedHash = header.subarray(verifierAt + 24 + saltSize, verifierAt + 24 + saltSize + hashSize);
    const verifier = rc4(keyFor(0), concat(encryptedVerifier, encryptedHash));
    if (!equal(sha1(verifier.subarray(0, 16)), verifier.subarray(16))) throw new PasswordError("incorrect");
    return keyFor;
  }
  throw new Error(`unsupported format: a password-protected document with encryption version ${major}.${minor}`);
}

/** `data` decrypted block by block, its first `keep` bytes left as they are. */
function decryptStream(data: Uint8Array, keyFor: (block: number) => Uint8Array, keep: number): Uint8Array {
  const out = new Uint8Array(data.length);
  for (let at = 0; at < data.length; at += BLOCK_SIZE) {
    out.set(rc4(keyFor(at / BLOCK_SIZE), data.subarray(at, Math.min(at + BLOCK_SIZE, data.length))), at);
  }
  out.set(data.subarray(0, keep));
  return out;
}

/** The bytes of a Word 6.0/95 FIB up to ccpText, which its encryption leaves as they are. */
const WORD6_CLEAR_SIZE = 0x34;

/**
 * The WordDocument stream of an encrypted Word 6.0/95 .doc, decrypted, with
 * fEncrypted cleared. Word 6.0 and Word 95 have one encryption: the XOR
 * obfuscation that Word 97 kept (its lKey is the password verifier), from
 * byte 0x34 of the one stream (as LibreOffice's ww8 filter reads it).
 * Throws a PasswordError for a missing or wrong password.
 */
export function decryptWord6Stream(word: Uint8Array, password: string | undefined): Uint8Array {
  if (word.length < WORD6_CLEAR_SIZE) throw new Error("damaged: the WordDocument stream is shorter than the FIB");
  if (password === undefined) throw new PasswordError("required");
  const array = xorArrayFor(password, u32(word, 0x0e));
  const out = deobfuscate(word, array, WORD6_CLEAR_SIZE);
  new DataView(out.buffer).setUint16(0x0a, u16(word, 0x0a) & ~0x0100, true);
  return out;
}

/**
 * The streams of an encrypted or XOR-obfuscated .doc, decrypted, with fEncrypted cleared
 * so the FIB reads as a plain document's. Throws a PasswordError for a
 * missing or wrong password.
 */
export function decryptDocStreams(
  streams: { wordDocument: Uint8Array; table: Uint8Array; data: Uint8Array | null },
  password: string | undefined,
): { wordDocument: Uint8Array; table: Uint8Array; data: Uint8Array | null } {
  const word = streams.wordDocument;
  if (word.length < FIB_BASE_SIZE) throw new Error("damaged: the WordDocument stream is shorter than the FIB");
  if (password === undefined) throw new PasswordError("required");
  const flags = u16(word, 0x0a) & ~0x0100;
  if (u16(word, 0x0a) & 0x8000) {
    // fObfuscated: lKey is the password verifier, and the streams are XORed
    // from their first byte, the FibBase excepted.
    const array = xorArrayFor(password, u32(word, 0x0e));
    const wordDocument = deobfuscate(word, array, FIB_BASE_SIZE);
    new DataView(wordDocument.buffer).setUint16(0x0a, flags & ~0x8000, true);
    return { wordDocument, table: deobfuscate(streams.table, array, 0), data: streams.data && deobfuscate(streams.data, array, 0) };
  }
  const headerSize = u32(word, 0x0e);
  if (headerSize > streams.table.length) throw new Error("damaged: the encryption header is longer than the Table stream");
  const keyFor = blockKeys(streams.table.subarray(0, headerSize), password);
  const wordDocument = decryptStream(word, keyFor, FIB_BASE_SIZE);
  new DataView(wordDocument.buffer).setUint16(0x0a, flags, true);
  return {
    wordDocument,
    table: decryptStream(streams.table, keyFor, headerSize),
    data: streams.data && decryptStream(streams.data, keyFor, 0),
  };
}
