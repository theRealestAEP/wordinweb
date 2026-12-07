// Password-encrypted documents. The fixtures in fixtures/encryption are
// plain.docx and plain.doc encrypted with "Password1" by msoffcrypto-tool
// (agile.docx) and by make-fixtures.ts (the others); check-fixtures.py
// confirms each with msoffcrypto-tool's decryptor.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import * as CFB from "cfb";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/docx.js";
import { decryptPackage, encryptPackage, isEncryptedPackage } from "../src/encryption.js";
import { PasswordError } from "../src/password.js";
import { openStreamingDocument } from "../src/stream/body.js";
import { bytesSource } from "../src/stream/source.js";

const fixtures = join(fileURLToPath(new URL(".", import.meta.url)), "fixtures", "encryption");
const bytes = (name: string): Uint8Array => new Uint8Array(readFileSync(join(fixtures, name)));
const PASSWORD = "Password1";

const documentXml = (doc: DocxDocument): string => strFromU8(unzipSync(doc.save())["word/document.xml"]);

function passwordError(open: () => unknown): PasswordError["reason"] | undefined {
  try {
    open();
  } catch (error) {
    if (error instanceof PasswordError) return error.reason;
    throw error;
  }
  return undefined;
}

describe("opening password-encrypted documents", () => {
  const plainDocx = documentXml(DocxDocument.load(bytes("plain.docx")));
  const plainDoc = documentXml(DocxDocument.load(bytes("plain.doc")));

  it.each([
    ["agile.docx", plainDocx],
    ["standard.docx", plainDocx],
    ["rc4.doc", plainDoc],
    ["rc4-cryptoapi.doc", plainDoc],
    ["xor.doc", plainDoc],
  ])("%s needs the password, refuses a wrong one, and opens with the right one", (name, plain) => {
    expect(passwordError(() => DocxDocument.load(bytes(name)))).toBe("required");
    expect(passwordError(() => DocxDocument.load(bytes(name), { password: "password1" }))).toBe("incorrect");
    const doc = DocxDocument.load(bytes(name), { password: PASSWORD });
    expect(documentXml(doc)).toBe(plain);
    expect(doc.password).toBe(PASSWORD);
  });

  it("knows an encrypted package from a plain one", () => {
    expect(isEncryptedPackage(bytes("agile.docx"))).toBe(true);
    expect(isEncryptedPackage(bytes("standard.docx"))).toBe(true);
    expect(isEncryptedPackage(bytes("plain.docx"))).toBe(false);
    expect(isEncryptedPackage(bytes("plain.doc"))).toBe(false);
  });

  it("ignores a password for a document that has none", () => {
    expect(DocxDocument.load(bytes("plain.docx"), { password: PASSWORD }).password).toBeUndefined();
    expect(DocxDocument.load(bytes("plain.doc"), { password: PASSWORD }).password).toBeUndefined();
  });

  it("refuses a package whose HMAC does not match", () => {
    const cfb = CFB.read(Buffer.from(bytes("agile.docx")), { type: "buffer" });
    const stream = CFB.find(cfb, "/EncryptedPackage")!;
    (stream.content as Uint8Array)[100] ^= 1;
    const tampered = new Uint8Array(CFB.write(cfb, { type: "buffer" }) as Buffer);
    expect(() => decryptPackage(tampered, PASSWORD)).toThrow(/integrity check/);
  });

  it("opens an encrypted document for streaming with its password", async () => {
    await expect(openStreamingDocument(bytesSource(bytes("agile.docx")))).rejects.toThrow(PasswordError);
    const opened = await openStreamingDocument(bytesSource(bytes("agile.docx")), { password: PASSWORD });
    expect(opened).toBeTruthy();
  });
});

describe("encrypting a document", () => {
  it("writes Word's Agile encryption, which opens with the password", () => {
    const zip = bytes("plain.docx");
    const encrypted = encryptPackage(zip, PASSWORD);
    expect(isEncryptedPackage(encrypted)).toBe(true);
    expect(passwordError(() => decryptPackage(encrypted, "wrong"))).toBe("incorrect");
    expect(decryptPackage(encrypted, PASSWORD)).toEqual(zip);

    const cfb = CFB.read(Buffer.from(encrypted), { type: "buffer" });
    const info = CFB.find(cfb, "/EncryptionInfo")!.content as Uint8Array;
    expect([...info.subarray(0, 8)]).toEqual([4, 0, 4, 0, 0x40, 0, 0, 0]);
    const xml = new TextDecoder().decode(info.subarray(8));
    expect(xml).toContain('keyBits="256"');
    expect(xml).toContain('hashAlgorithm="SHA512"');
    expect(xml).toContain('spinCount="100000"');
    for (const path of ["Version", "DataSpaceMap", "DataSpaceInfo/StrongEncryptionDataSpace", "TransformInfo/StrongEncryptionTransform/\u0006Primary"]) {
      expect(CFB.find(cfb, `/\u0006DataSpaces/${path}`), path).toBeTruthy();
    }
  });

  it("saveFile encrypts a document with a password and leaves save() plain", () => {
    const doc = DocxDocument.load(bytes("agile.docx"), { password: PASSWORD });
    expect(isEncryptedPackage(doc.save())).toBe(false);
    const file = doc.saveFile();
    expect(isEncryptedPackage(file)).toBe(true);
    expect(documentXml(DocxDocument.load(file, { password: PASSWORD }))).toBe(documentXml(doc));

    doc.password = undefined;
    expect(isEncryptedPackage(doc.saveFile())).toBe(false);
  });
});
