// XOR obfuscation of a Word 97-2003 .doc ([MS-OFFCRYPTO] 2.3.7, Method 2,
// the one [MS-DOC] uses): the FIB's lKey holds a 32-bit password verifier,
// and every byte of the streams is XORed with a 16-byte array made from the
// password, except a byte that is 0x00 or that equals its array element.
import { PasswordError } from "../password.js";

const PAD_ARRAY = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00];

const INITIAL_CODE = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];

const XOR_MATRIX = [
  0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7, 0x9dcf, 0x2bbf,
  0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0, 0x0375, 0x06ea, 0x0dd4, 0x1ba8, 0x3750, 0x6ea0, 0xdd40,
  0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5, 0x6f45, 0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a,
  0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc, 0x5fd9, 0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0,
  0xb861, 0x60e3, 0xc1c6, 0x93ad, 0x377b, 0x6ef6, 0xddec, 0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10,
  0xaa51, 0x4483, 0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c,
  0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373, 0x06e6, 0x0dcc,
  0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4,
];

/** Windows-1252 bytes 0x80-0x9F as Unicode (encoding.spec.whatwg.org). */
const C1 = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ";

/** CreateXorKey_Method1 (2.3.7.2). */
function xorKey(password: number[]): number {
  let key = INITIAL_CODE[password.length - 1];
  let element = 0x68;
  for (let i = password.length - 1; i >= 0; i--) {
    let char = password[i];
    for (let bit = 0; bit < 7; bit++) {
      if (char & 0x40) key ^= XOR_MATRIX[element];
      char *= 2;
      element--;
    }
  }
  return key;
}

/** CreatePasswordVerifier_Method1 (2.3.7.1). */
function verifier16(password: number[]): number {
  let verifier = 0;
  for (const byte of [password.length, ...password].reverse()) {
    verifier = (((verifier & 0x4000) === 0 ? 0 : 1) | ((verifier * 2) & 0x7fff)) ^ byte;
  }
  return verifier ^ 0xce4b;
}

/** CreatePasswordVerifier_Method2 (2.3.7.4). */
function verifier32(password: number[]): number {
  return ((xorKey(password) << 16) | verifier16(password)) >>> 0;
}

function ror(byte: number): number {
  return ((byte >> 1) | (byte << 7)) & 0xff;
}

/** CreateXorArray_Method2 (2.3.7.5). */
function xorArray(password: number[]): Uint8Array {
  const key = xorKey(password);
  const keyHigh = key >> 8;
  const keyLow = key & 0xff;
  const array = new Uint8Array(16);
  for (let i = 0; i < 16; i++) array[i] = i < password.length ? password[i] : PAD_ARRAY[i - password.length];
  for (let i = 0; i < 16; i++) array[i] = ror(array[i] ^ (i % 2 === 0 ? keyLow : keyHigh));
  return array;
}

/**
 * The two single-byte forms of a password that 2.3.7.4 says a reader tries:
 * each character's low byte (its high byte when the low one is 0), and the
 * Windows-1252 bytes. Both are cut to 15 characters.
 */
function singleBytePasswords(password: string): number[][] {
  const chars = [...password.slice(0, 15)].map((c) => c.charCodeAt(0));
  const lowBytes = chars.map((code) => (code & 0xff) || code >> 8);
  const ansi = chars.map((code) => (code < 0x80 || (code >= 0xa0 && code <= 0xff) ? code : C1.indexOf(String.fromCharCode(code)) >= 0 ? 0x80 + C1.indexOf(String.fromCharCode(code)) : 0x3f));
  return [lowBytes, ansi];
}

/** The XOR array for `password`, after its check against the FIB's lKey. */
export function xorArrayFor(password: string, verifier: number): Uint8Array {
  const match = singleBytePasswords(password).find((bytes) => bytes.length > 0 && verifier32(bytes) === verifier >>> 0);
  if (!match) throw new PasswordError("incorrect");
  return xorArray(match);
}

/** `data` XORed back (2.3.7.6), the array index following the stream offset, its first `keep` bytes left as they are. */
export function deobfuscate(data: Uint8Array, array: Uint8Array, keep: number): Uint8Array {
  const out = new Uint8Array(data);
  for (let i = keep; i < out.length; i++) {
    const key = array[i % 16];
    if (out[i] !== 0 && out[i] !== key) out[i] ^= key;
  }
  return out;
}
