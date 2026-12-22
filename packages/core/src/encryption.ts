// Password-encrypted Office packages ([MS-OFFCRYPTO] 2.3.4). Word's
// "Encrypt with Password" saves a .docx as an OLE compound file: the zip,
// encrypted, in the EncryptedPackage stream, and how its key is made from
// the password in the EncryptionInfo stream. Word 2010 and later write Agile
// encryption (2.3.4.10); Word 2007 wrote Standard encryption (2.3.4.5).
import * as CFB from "cfb";
import { cbc, ecb } from "@noble/ciphers/aes";
import { hmac } from "@noble/hashes/hmac";
import { md5, sha1 } from "@noble/hashes/legacy";
import { sha256, sha384, sha512 } from "@noble/hashes/sha2";
import { randomBytes, type CHash } from "@noble/hashes/utils";
import { parseXml, children, localName, type XmlElement } from "./xml.js";
import { readCompoundFile, streamBytes, isOleFile } from "./doc/streams.js";
import { PasswordError, utf16le } from "./password.js";

type Hash = CHash;

/** The hashAlgorithm values of [MS-OFFCRYPTO] 2.3.4.10 that Office writes. */
const HASHES: Record<string, Hash> = { "SHA-1": sha1, SHA1: sha1, SHA256: sha256, SHA384: sha384, SHA512: sha512, MD5: md5 };

// The blockKey constants of [MS-OFFCRYPTO] 2.3.4.11 and 2.3.4.14.
const VERIFIER_INPUT_BLOCK = bytes(0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79);
const VERIFIER_VALUE_BLOCK = bytes(0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e);
const KEY_VALUE_BLOCK = bytes(0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6);
const HMAC_KEY_BLOCK = bytes(0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6);
const HMAC_VALUE_BLOCK = bytes(0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33);

/** The EncryptedPackage stream is encrypted in segments of this size (2.3.4.15). */
const SEGMENT_SIZE = 4096;

/** What Word 2013 and later write: AES-256, SHA-512, 100000 spins. */
const SPIN_COUNT = 100000;

function bytes(...values: number[]): Uint8Array {
  return new Uint8Array(values);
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

function u32le(value: number): Uint8Array {
  const out = new Uint8Array(4);
  new DataView(out.buffer).setUint32(0, value, true);
  return out;
}

function readU32(data: Uint8Array, at: number): number {
  return new DataView(data.buffer, data.byteOffset, data.byteLength).getUint32(at, true);
}

function equal(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, i) => byte === b[i]);
}

/** `data` cut or padded to `size` bytes ([MS-OFFCRYPTO] 2.3.4.11 pads with 0x36). */
function fit(data: Uint8Array, size: number): Uint8Array {
  if (data.length >= size) return data.slice(0, size);
  const out = new Uint8Array(size).fill(0x36);
  out.set(data);
  return out;
}

/** `data` zero-padded to a whole number of `block`-byte blocks. */
function padToBlock(data: Uint8Array, block: number): Uint8Array {
  const size = Math.ceil(data.length / block) * block;
  if (size === data.length) return data;
  const out = new Uint8Array(size);
  out.set(data);
  return out;
}

function base64(data: Uint8Array): string {
  let text = "";
  for (const byte of data) text += String.fromCharCode(byte);
  return btoa(text);
}

function fromBase64(text: string): Uint8Array {
  return Uint8Array.from(atob(text), (c) => c.charCodeAt(0));
}

/** Whether `data` is a password-encrypted Office package. */
export function isEncryptedPackage(data: Uint8Array): boolean {
  if (!isOleFile(data)) return false;
  try {
    const cfb = readCompoundFile(data);
    return streamBytes(cfb, "EncryptionInfo") !== null && streamBytes(cfb, "EncryptedPackage") !== null;
  } catch {
    return false;
  }
}

/**
 * The zip inside a password-encrypted package. Throws a PasswordError for a
 * wrong password, and "unsupported format: ..." for an encryption Word does
 * not write.
 */
export function decryptPackage(data: Uint8Array, password: string): Uint8Array {
  const cfb = readCompoundFile(data);
  const info = streamBytes(cfb, "EncryptionInfo");
  const encrypted = streamBytes(cfb, "EncryptedPackage");
  if (!info || !encrypted) throw new Error("not an encrypted package: it has no EncryptionInfo or EncryptedPackage stream");
  if (info.length < 8 || encrypted.length < 8) throw new Error("damaged: the encryption streams are too short");
  const major = info[0] | (info[1] << 8);
  const minor = info[2] | (info[3] << 8);
  if (major === 4 && minor === 4) return decryptAgile(info, encrypted, password);
  if (major >= 2 && major <= 4 && minor === 2) return decryptStandard(info, encrypted, password);
  throw new Error(`unsupported format: a password-protected document with encryption version ${major}.${minor}`);
}

/** The StreamSize at the start of the EncryptedPackage stream (2.3.4.4). */
function streamSize(encrypted: Uint8Array): number {
  return readU32(encrypted, 0) + readU32(encrypted, 4) * 2 ** 32;
}

/* --------------------------------- Agile --------------------------------- */

interface AgileParams {
  saltValue: Uint8Array;
  blockSize: number;
  keyBits: number;
  hashSize: number;
  hash: Hash;
}

function agileParams(el: XmlElement): AgileParams {
  const a = el.attrs;
  if (a.cipherAlgorithm !== "AES") throw new Error(`unsupported format: a password-protected document encrypted with ${a.cipherAlgorithm}`);
  if (a.cipherChaining !== "ChainingModeCBC") throw new Error(`unsupported format: a password-protected document encrypted with ${a.cipherChaining}`);
  const hash = HASHES[a.hashAlgorithm];
  if (!hash) throw new Error(`unsupported format: a password-protected document hashed with ${a.hashAlgorithm}`);
  return {
    saltValue: fromBase64(a.saltValue),
    blockSize: Number(a.blockSize),
    keyBits: Number(a.keyBits),
    hashSize: Number(a.hashSize),
    hash,
  };
}

/** H(n) of [MS-OFFCRYPTO] 2.3.4.11: the salted password hash, spun. */
function spunPasswordHash(hash: Hash, salt: Uint8Array, password: string, spinCount: number): Uint8Array {
  let h = hash(concat(salt, utf16le(password)));
  const buffer = new Uint8Array(4 + h.length);
  const view = new DataView(buffer.buffer);
  for (let i = 0; i < spinCount; i++) {
    view.setUint32(0, i, true);
    buffer.set(h, 4);
    h = hash(buffer);
  }
  return h;
}

function aesCbc(key: Uint8Array, iv: Uint8Array, data: Uint8Array, decrypt: boolean): Uint8Array {
  const cipher = cbc(key, iv, { disablePadding: true });
  return decrypt ? cipher.decrypt(data) : cipher.encrypt(data);
}

/** The IV of a data-key encryption: the keyData salt hashed with `blockKey` (2.3.4.12). */
function dataIv(params: AgileParams, blockKey: Uint8Array): Uint8Array {
  return fit(params.hash(concat(params.saltValue, blockKey)), params.blockSize);
}

/** The EncryptedPackage stream's segments, en- or decrypted (2.3.4.15). */
function cryptSegments(params: AgileParams, key: Uint8Array, data: Uint8Array, decrypt: boolean): Uint8Array {
  const out = new Uint8Array(data.length);
  for (let i = 0, at = 0; at < data.length; i++, at += SEGMENT_SIZE) {
    const segment = data.subarray(at, Math.min(at + SEGMENT_SIZE, data.length));
    out.set(aesCbc(key, dataIv(params, u32le(i)), segment, decrypt), at);
  }
  return out;
}

function decryptAgile(info: Uint8Array, encrypted: Uint8Array, password: string): Uint8Array {
  const root = parseXml(new TextDecoder().decode(info.subarray(8)));
  const keyDataEl = root.children.find((el) => localName(el.name) === "keyData");
  const integrityEl = root.children.find((el) => localName(el.name) === "dataIntegrity");
  const passwordKey = children(root.children.find((el) => localName(el.name) === "keyEncryptors"), "keyEncryptor")
    .filter((el) => el.attrs.uri === "http://schemas.microsoft.com/office/2006/keyEncryptor/password")
    .flatMap((el) => el.children)
    .find((el) => localName(el.name) === "encryptedKey");
  if (!keyDataEl) throw new Error("damaged: the EncryptionInfo has no keyData");
  if (!passwordKey) throw new Error("unsupported format: a document encrypted with a certificate, not a password");
  const keyData = agileParams(keyDataEl);
  const keyParams = agileParams(passwordKey);
  const spun = spunPasswordHash(keyParams.hash, keyParams.saltValue, password, Number(passwordKey.attrs.spinCount));
  const keyBytes = keyParams.keyBits / 8;
  const iv = fit(keyParams.saltValue, keyParams.blockSize);
  const unwrap = (blockKey: Uint8Array, attr: string): Uint8Array =>
    aesCbc(fit(keyParams.hash(concat(spun, blockKey)), keyBytes), iv, fromBase64(passwordKey.attrs[attr]), true);

  // 2.3.4.13: the password is right when the hash of the decrypted verifier
  // input matches the decrypted verifier hash.
  const verifierInput = unwrap(VERIFIER_INPUT_BLOCK, "encryptedVerifierHashInput").subarray(0, keyParams.saltValue.length);
  const verifierHash = unwrap(VERIFIER_VALUE_BLOCK, "encryptedVerifierHashValue").subarray(0, keyParams.hashSize);
  if (!equal(keyParams.hash(verifierInput), verifierHash)) throw new PasswordError("incorrect");
  const key = unwrap(KEY_VALUE_BLOCK, "encryptedKeyValue").subarray(0, keyData.keyBits / 8);

  // 2.3.4.14: Office refuses a package whose HMAC does not match.
  if (integrityEl) {
    const hmacKey = aesCbc(key, dataIv(keyData, HMAC_KEY_BLOCK), fromBase64(integrityEl.attrs.encryptedHmacKey), true).subarray(0, keyData.hashSize);
    const hmacValue = aesCbc(key, dataIv(keyData, HMAC_VALUE_BLOCK), fromBase64(integrityEl.attrs.encryptedHmacValue), true).subarray(0, keyData.hashSize);
    const actual = hmac(keyData.hash, hmacKey, encrypted);
    if (!equal(actual, hmacValue)) throw new Error("damaged: the encrypted package fails its integrity check");
  }

  const size = streamSize(encrypted);
  const body = encrypted.subarray(8, 8 + Math.floor((encrypted.length - 8) / keyData.blockSize) * keyData.blockSize);
  if (body.length < size) throw new Error("damaged: the EncryptedPackage stream is shorter than its declared size");
  return cryptSegments(keyData, key, body, true).subarray(0, size);
}

/* -------------------------------- Standard -------------------------------- */

const AES_ALG_IDS = new Set([0x660e, 0x660f, 0x6610]);

function decryptStandard(info: Uint8Array, encrypted: Uint8Array, password: string): Uint8Array {
  // 2.3.4.5: Version, Flags, HeaderSize, EncryptionHeader, EncryptionVerifier.
  const headerSize = readU32(info, 8);
  const header = 12;
  const algId = readU32(info, header + 8);
  const keyBits = readU32(info, header + 16);
  if (!AES_ALG_IDS.has(algId)) throw new Error(`unsupported format: a password-protected document encrypted with algorithm 0x${algId.toString(16)}`);
  const verifier = header + headerSize;
  const saltSize = readU32(info, verifier);
  const salt = info.subarray(verifier + 4, verifier + 4 + saltSize);
  const encryptedVerifier = info.subarray(verifier + 4 + saltSize, verifier + 20 + saltSize);
  const encryptedVerifierHash = info.subarray(verifier + 24 + saltSize, verifier + 56 + saltSize);

  const key = standardKey(salt, password, keyBits / 8);
  const decipher = ecb(key, { disablePadding: true });
  const plainVerifier = decipher.decrypt(encryptedVerifier);
  const plainHash = ecb(key, { disablePadding: true }).decrypt(encryptedVerifierHash).subarray(0, 20);
  if (!equal(sha1(plainVerifier), plainHash)) throw new PasswordError("incorrect");

  const size = streamSize(encrypted);
  const body = encrypted.subarray(8, 8 + Math.floor((encrypted.length - 8) / 16) * 16);
  if (body.length < size) throw new Error("damaged: the EncryptedPackage stream is shorter than its declared size");
  return ecb(key, { disablePadding: true }).decrypt(body).subarray(0, size);
}

/** The key of [MS-OFFCRYPTO] 2.3.4.7: SHA-1 spun 50000 times, then the CryptDeriveKey expansion. */
function standardKey(salt: Uint8Array, password: string, keyBytes: number): Uint8Array {
  const h = concat(spunPasswordHash(sha1, salt, password, 50000), u32le(0));
  const final = sha1(h);
  const derive = (fill: number): Uint8Array => {
    const buffer = new Uint8Array(64).fill(fill);
    for (let i = 0; i < final.length; i++) buffer[i] ^= final[i];
    return sha1(buffer);
  };
  return concat(derive(0x36), derive(0x5c)).subarray(0, keyBytes);
}

/* ------------------------------- Encryption ------------------------------- */

/**
 * `zip` encrypted with `password` as Word 2013 and later encrypt it: Agile
 * encryption with AES-256 and SHA-512, the HMAC data integrity check, and the
 * \x06DataSpaces storage Office expects beside the two streams.
 */
export function encryptPackage(zip: Uint8Array, password: string): Uint8Array {
  const keyData: AgileParams = { saltValue: randomBytes(16), blockSize: 16, keyBits: 256, hashSize: 64, hash: sha512 };
  const keySalt = randomBytes(16);
  const key = randomBytes(32);

  const spun = spunPasswordHash(sha512, keySalt, password, SPIN_COUNT);
  const iv = fit(keySalt, 16);
  const wrap = (blockKey: Uint8Array, value: Uint8Array): string =>
    base64(aesCbc(fit(sha512(concat(spun, blockKey)), 32), iv, padToBlock(value, 16), false));
  const verifierInput = randomBytes(16);

  const size = new Uint8Array(8);
  new DataView(size.buffer).setUint32(0, zip.length % 2 ** 32, true);
  new DataView(size.buffer).setUint32(4, Math.floor(zip.length / 2 ** 32), true);
  const encrypted = concat(size, cryptSegments(keyData, key, padToBlock(zip, 16), false));

  const hmacKey = randomBytes(64);
  const hmacValue = hmac(sha512, hmacKey, encrypted);
  const encryptedHmacKey = base64(aesCbc(key, dataIv(keyData, HMAC_KEY_BLOCK), hmacKey, false));
  const encryptedHmacValue = base64(aesCbc(key, dataIv(keyData, HMAC_VALUE_BLOCK), hmacValue, false));

  const cipher = 'blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
    `<keyData saltSize="16" ${cipher} saltValue="${base64(keyData.saltValue)}"/>` +
    `<dataIntegrity encryptedHmacKey="${encryptedHmacKey}" encryptedHmacValue="${encryptedHmacValue}"/>` +
    '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">' +
    `<p:encryptedKey spinCount="${SPIN_COUNT}" saltSize="16" ${cipher} saltValue="${base64(keySalt)}"` +
    ` encryptedVerifierHashInput="${wrap(VERIFIER_INPUT_BLOCK, verifierInput)}"` +
    ` encryptedVerifierHashValue="${wrap(VERIFIER_VALUE_BLOCK, sha512(verifierInput))}"` +
    ` encryptedKeyValue="${wrap(KEY_VALUE_BLOCK, key)}"/>` +
    "</keyEncryptor></keyEncryptors></encryption>";
  // 2.3.4.10: version 4.4, flags 0x40 (fAgile), then the XML.
  const info = concat(bytes(4, 0, 4, 0, 0x40, 0, 0, 0), new TextEncoder().encode(xml));

  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, "/EncryptionInfo", info);
  CFB.utils.cfb_add(cfb, "/EncryptedPackage", encrypted);
  for (const [path, content] of dataSpaces()) CFB.utils.cfb_add(cfb, path, content);
  const out = CFB.write(cfb, { type: "array" }) as Uint8Array;
  return new Uint8Array(out.buffer, out.byteOffset, out.length);
}

/** A UNICODE-LP-P4 string ([MS-OFFCRYPTO] 2.1.2): byte length, UTF-16LE, padded to 4 bytes. */
function lengthPrefixed(text: string): Uint8Array {
  const chars = utf16le(text);
  return concat(u32le(chars.length), padToBlock(chars, 4));
}

/** Reader, updater and writer version 1.0 ([MS-OFFCRYPTO] 2.1.4). */
const VERSIONS_1_0 = bytes(1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0);

/** The \x06DataSpaces storage that names the encryption transform ([MS-OFFCRYPTO] 2.1). */
function dataSpaces(): [string, Uint8Array][] {
  const root = "/\u0006DataSpaces";
  const entry = concat(u32le(1), u32le(0), lengthPrefixed("EncryptedPackage"), lengthPrefixed("StrongEncryptionDataSpace"));
  const transformId = lengthPrefixed("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
  return [
    [`${root}/Version`, concat(lengthPrefixed("Microsoft.Container.DataSpaces"), VERSIONS_1_0)],
    [`${root}/DataSpaceMap`, concat(u32le(8), u32le(1), u32le(4 + entry.length), entry)],
    [`${root}/DataSpaceInfo/StrongEncryptionDataSpace`, concat(u32le(8), u32le(1), lengthPrefixed("StrongEncryptionTransform"))],
    [
      `${root}/TransformInfo/StrongEncryptionTransform/\u0006Primary`,
      concat(
        // TransformInfoHeader (2.1.8): its length up to TransformName, type 1, id, name, versions.
        u32le(8 + transformId.length), u32le(1), transformId, lengthPrefixed("Microsoft.Container.EncryptionTransform"), VERSIONS_1_0,
        // EncryptionTransformInfo (2.1.9): empty name, block size 0, cipher mode 0, reserved 4.
        u32le(0), u32le(0), u32le(0), u32le(4),
      ),
    ],
  ];
}
