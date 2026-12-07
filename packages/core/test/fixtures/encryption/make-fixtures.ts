// Makes the encrypted fixtures that msoffcrypto-tool cannot write, from
// plain.docx and plain.doc, with the password "Password1":
//   standard.docx       Word 2007 Standard encryption, AES-128 ([MS-OFFCRYPTO] 2.3.4.5)
//   rc4.doc             Office 97 RC4 encryption ([MS-OFFCRYPTO] 2.3.6)
//   rc4-cryptoapi.doc   RC4 CryptoAPI encryption, 128-bit ([MS-OFFCRYPTO] 2.3.5)
// agile.docx comes from msoffcrypto-tool (`OfficeFile.encrypt`). Check every
// output with msoffcrypto-tool's decryptor (check-fixtures.py) before use:
// this script shares nothing with the code under test but its primitives.
//
//   npx tsx packages/core/test/fixtures/encryption/make-fixtures.ts
//   python3 packages/core/test/fixtures/encryption/check-fixtures.py
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import * as CFB from "cfb";
import { ecb } from "@noble/ciphers/aes";
import { md5, sha1 } from "@noble/hashes/legacy";

const dir = fileURLToPath(new URL(".", import.meta.url));
const PASSWORD = "Password1";
const SALT = Uint8Array.from({ length: 16 }, (_, i) => i * 7 + 3);
const VERIFIER = Uint8Array.from({ length: 16 }, (_, i) => 200 - i * 5);

const utf16 = (s: string): Buffer => Buffer.from(s, "utf16le");
const le32 = (n: number): Buffer => {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(n);
  return b;
};

function rc4(key: Uint8Array, data: Uint8Array): Uint8Array {
  const s = Uint8Array.from({ length: 256 }, (_, i) => i);
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + s[i] + key[i % key.length]) & 255;
    [s[i], s[j]] = [s[j], s[i]];
  }
  const out = new Uint8Array(data.length);
  for (let n = 0, i = 0, j = 0; n < data.length; n++) {
    i = (i + 1) & 255;
    j = (j + s[i]) & 255;
    [s[i], s[j]] = [s[j], s[i]];
    out[n] = data[n] ^ s[(s[i] + s[j]) & 255];
  }
  return out;
}

/* ------------------------------ standard.docx ----------------------------- */

function standardDocx(): void {
  const zip = readFileSync(join(dir, "plain.docx"));
  let h = sha1(Buffer.concat([SALT, utf16(PASSWORD)]));
  for (let i = 0; i < 50000; i++) h = sha1(Buffer.concat([le32(i), h]));
  const final = sha1(Buffer.concat([h, le32(0)]));
  const x = (fill: number): Uint8Array => sha1(Uint8Array.from({ length: 64 }, (_, i) => (i < 20 ? final[i] ^ fill : fill)));
  const key = Buffer.concat([x(0x36), x(0x5c)]).subarray(0, 16);
  const aes = (data: Uint8Array): Uint8Array => ecb(key, { disablePadding: true }).encrypt(data);

  const csp = utf16("Microsoft Enhanced RSA and AES Cryptographic Provider\0");
  const header = Buffer.concat([le32(0x24), le32(0), le32(0x660e), le32(0x8004), le32(128), le32(0x18), le32(0), le32(0), csp]);
  const verifierHash = Buffer.concat([sha1(VERIFIER), Buffer.alloc(12)]);
  const info = Buffer.concat([
    Buffer.from([4, 0, 2, 0]), le32(0x24), le32(header.length), header,
    le32(16), SALT, aes(VERIFIER), le32(20), aes(verifierHash),
  ]);
  const padded = Buffer.concat([zip, Buffer.alloc((16 - (zip.length % 16)) % 16)]);
  const size = Buffer.alloc(8);
  size.writeUInt32LE(zip.length);
  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, "/EncryptionInfo", info);
  CFB.utils.cfb_add(cfb, "/EncryptedPackage", Buffer.concat([size, aes(padded)]));
  writeFileSync(join(dir, "standard.docx"), CFB.write(cfb, { type: "buffer" }) as Buffer);
}

/* ------------------------------- RC4 .doc -------------------------------- */

/** Block keys of [MS-OFFCRYPTO] 2.3.6.2 (RC4) and 2.3.5.2 (CryptoAPI). */
function rc4Key(block: number): Uint8Array {
  const h0 = md5(utf16(PASSWORD)).subarray(0, 5);
  const buffer = Buffer.concat(Array.from({ length: 16 }, () => Buffer.concat([h0, SALT])));
  return md5(Buffer.concat([md5(buffer).subarray(0, 5), le32(block)]));
}

function cryptoApiKey(block: number): Uint8Array {
  return sha1(Buffer.concat([sha1(Buffer.concat([SALT, utf16(PASSWORD)])), le32(block)])).subarray(0, 16);
}

/** `data` RC4-encrypted in 512-byte blocks, rekeyed per block, the first `keep` bytes left plain. */
function encryptStream(data: Uint8Array, keyFor: (block: number) => Uint8Array, keep: number): Buffer {
  const out = Buffer.alloc(data.length);
  for (let at = 0; at < data.length; at += 512) {
    out.set(rc4(keyFor(at / 512), data.subarray(at, Math.min(at + 512, data.length))), at);
  }
  out.set(data.subarray(0, keep), 0);
  return out;
}

function encryptedDoc(name: string, header: Buffer, keyFor: (block: number) => Uint8Array): void {
  const cfb = CFB.read(readFileSync(join(dir, "plain.doc")), { type: "buffer" });
  const stream = (path: string): Buffer => Buffer.from(CFB.find(cfb, path)!.content as Uint8Array);
  const word = stream("/WordDocument");
  const flags = word.readUInt16LE(0x0a);
  const tableName = flags & 0x0200 ? "1Table" : "0Table";
  // The encryption header goes at the start of the Table stream, so every
  // FIB offset into that stream moves by its size; lKey holds the size.
  word.writeUInt16LE(flags | 0x0100, 0x0a);
  word.writeUInt32LE(header.length, 0x0e);
  const csw = word.readUInt16LE(0x20);
  const cslw = word.readUInt16LE(0x22 + csw * 2);
  const at = 0x22 + csw * 2 + 2 + cslw * 4;
  const pairs = word.readUInt16LE(at);
  for (let i = 0; i < pairs; i++) {
    const fc = at + 2 + i * 8;
    if (word.readUInt32LE(fc + 4) !== 0) word.writeUInt32LE(word.readUInt32LE(fc) + header.length, fc);
  }
  const table = Buffer.concat([header, stream("/" + tableName)]);
  CFB.utils.cfb_del(cfb, "/WordDocument");
  CFB.utils.cfb_del(cfb, "/" + tableName);
  CFB.utils.cfb_add(cfb, "/WordDocument", encryptStream(word, keyFor, 0x44));
  CFB.utils.cfb_add(cfb, "/" + tableName, encryptStream(table, keyFor, header.length));
  const data = CFB.find(cfb, "/Data");
  if (data) {
    const plain = stream("/Data");
    CFB.utils.cfb_del(cfb, "/Data");
    CFB.utils.cfb_add(cfb, "/Data", encryptStream(plain, keyFor, 0));
  }
  writeFileSync(join(dir, name), CFB.write(cfb, { type: "buffer" }) as Buffer);
}

function rc4Doc(): void {
  // Version 1.1, Salt, EncryptedVerifier, EncryptedVerifierHash (2.3.6.1),
  // the last two from one RC4 stream under the block 0 key.
  const verifier = rc4(rc4Key(0), Buffer.concat([VERIFIER, md5(VERIFIER)]));
  encryptedDoc("rc4.doc", Buffer.concat([Buffer.from([1, 0, 1, 0]), SALT, verifier]), rc4Key);
}

function cryptoApiDoc(): void {
  const csp = utf16("Microsoft Enhanced Cryptographic Provider v1.0\0");
  const header = Buffer.concat([le32(0x04), le32(0), le32(0x6801), le32(0x8004), le32(128), le32(0x01), le32(0), le32(0), csp]);
  const verifier = rc4(cryptoApiKey(0), Buffer.concat([VERIFIER, sha1(VERIFIER)]));
  const info = Buffer.concat([
    Buffer.from([4, 0, 2, 0]), le32(0x04), le32(header.length), header,
    le32(16), SALT, verifier.subarray(0, 16), le32(20), verifier.subarray(16),
  ]);
  encryptedDoc("rc4-cryptoapi.doc", info, cryptoApiKey);
}

standardDocx();
rc4Doc();
cryptoApiDoc();
