import { readFileSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { DocxDocument } from "../src/docx.js";
import { legacyPasswordKey, verifyPasswordHash, wordPasswordHash } from "../src/protection.js";
import { makeDocx, p, wrapDocument, W_NS } from "./helpers.js";

/**
 * Known answers from an independent Python implementation (hashlib, with the
 * MS-OFFCRYPTO XOR tables of msoffcrypto-tool). The first key is also the
 * worked example of ECMA-376 Part 4 §14.7.1: "Example" gives 7EEDCE64 once
 * the bytes are reversed. Every salt is the bytes 0..15.
 */
const SALT = "AAECAwQFBgcICQoLDA0ODw==";
const VECTORS = [
  { password: "Example", key: 0x64ceed7e, algorithm: "SHA-512", sid: "14", spin: 100000, hash: "zSViQTZZkgb6lsOMrmMptQGwJQFzgT20w2v9BTDj/fEq0fzZU/xgF9/oXKRxzRAF1Ce9k7x77MgJpsvdFf0eCA==" },
  { password: "password", key: 0x147a83af, algorithm: "SHA-1", sid: "4", spin: 100000, hash: "QzuOhrRyol7WPaeLV9/sWyuJCw0=" },
  { password: "P@ssw0rd", key: 0xcb7a94ab, algorithm: "SHA-256", sid: "12", spin: 1000, hash: "ab68wK/wck/nQlNZevYzCGgRpUMuPjQEyhKEqA4DU8M=" },
  { password: "a", key: 0x9d77ce88, algorithm: "SHA-384", sid: "13", spin: 1, hash: "njUAJFLd2aDqiCNbVKMSOLJOVkTFZw4ozGo1BPzId6cpF/RU+6tj5emsJKz75qyE" },
  // Longer than 15 characters: only the first 15 count.
  { password: "a-much-longer-password-than-15", key: 0x2624a898, algorithm: "SHA-512", sid: "14", spin: 0, hash: "5639Cf5qFm+bNGil0JFEwe4VG1ksOLNS8Q0zD0Iu2LlhgQjW3KmQTIMuGRpJBAduh+y2PXm/7wmzhz/peCwDvg==" },
  // Non-ASCII: each character gives its low byte, or its high byte when the low byte is zero.
  { password: "päss中", key: 0xb634cc36, algorithm: "SHA-1", sid: "4", spin: 50000, hash: "UYnLId8NlEv8V/93WKHi5MCZr5A=" },
] as const;

const base64 = (bytes: Uint8Array) => Buffer.from(bytes).toString("base64");

describe("Word password hash", () => {
  it("derives the legacy 32-bit key", () => {
    for (const v of VECTORS) expect(legacyPasswordKey(v.password)).toBe(v.key);
    expect(legacyPasswordKey("")).toBe(0);
  });

  it("spins the hash to the known answers", () => {
    const salt = Uint8Array.from({ length: 16 }, (_, i) => i);
    for (const v of VECTORS) expect(base64(wordPasswordHash(v.password, v.algorithm, salt, v.spin, "documentProtection"))).toBe(v.hash);
  });

  it("verifies the ISO attribute form (w:algorithmName, w:hashValue, w:saltValue, w:spinCount)", () => {
    for (const v of VECTORS) {
      const attrs = { algorithmName: v.algorithm, hashValue: v.hash, saltValue: SALT, spinCount: String(v.spin) };
      expect(verifyPasswordHash(attrs, v.password, "documentProtection")).toBe(true);
      expect(verifyPasswordHash(attrs, v.password + "x", "documentProtection")).toBe(v.password.length >= 15);
    }
  });

  it("verifies the transitional attribute form (w:cryptAlgorithmSid, w:cryptSpinCount, w:hash, w:salt)", () => {
    for (const v of VECTORS) {
      const attrs = {
        cryptProviderType: "rsaAES", cryptAlgorithmClass: "hash", cryptAlgorithmType: "typeAny",
        cryptAlgorithmSid: v.sid, cryptSpinCount: String(v.spin), hash: v.hash, salt: SALT,
      };
      expect(verifyPasswordHash(attrs, v.password, "documentProtection")).toBe(true);
      expect(verifyPasswordHash(attrs, "wrong", "documentProtection")).toBe(false);
    }
  });

  it("passes any password when there is no hash, and fails a hash it cannot compute", () => {
    expect(verifyPasswordHash({ edit: "readOnly", enforcement: "1" }, "anything", "documentProtection")).toBe(true);
    expect(verifyPasswordHash({ algorithmName: "WHIRLPOOL", hashValue: "AAAA", saltValue: SALT, spinCount: "1" }, "a", "documentProtection")).toBe(false);
    expect(verifyPasswordHash({ algorithmName: "SHA-1", hashValue: "AAAA", saltValue: SALT, spinCount: "99999999999" }, "a", "documentProtection")).toBe(false);
  });
});

const SETTINGS_RELS =
  `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`;

function load(settingsChildren?: string, extra: Record<string, string> = {}): DocxDocument {
  return DocxDocument.load(
    makeDocx({
      "word/document.xml": wrapDocument(p("hello")),
      ...(settingsChildren !== undefined
        ? {
            "word/settings.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:settings ${W_NS}>${settingsChildren}</w:settings>`,
            "word/_rels/document.xml.rels": SETTINGS_RELS,
          }
        : {}),
      ...extra,
    }),
  );
}

const part = (doc: DocxDocument, name: string) => {
  const bytes = unzipSync(doc.save())[name];
  return bytes ? strFromU8(bytes) : undefined;
};
const reload = (doc: DocxDocument) => DocxDocument.load(doc.save());

describe("w:documentProtection", () => {
  it("reads every restriction, and no element as null", () => {
    expect(load().documentProtection()).toBeNull();
    expect(load("<w:zoom w:percent=\"100\"/>").documentProtection()).toBeNull();
    for (const edit of ["none", "readOnly", "comments", "trackedChanges", "forms"] as const) {
      expect(load(`<w:documentProtection w:edit="${edit}" w:enforcement="1"/>`).documentProtection()).toEqual({
        edit, enforced: true, hasPassword: false, formattingRestricted: false,
      });
    }
    expect(load(`<w:documentProtection w:edit="forms" w:enforcement="0"/>`).documentProtection()?.enforced).toBe(false);
    // Word enforces when w:enforcement is missing (MS-OI29500 §2.1.402 c).
    expect(load(`<w:documentProtection w:edit="forms"/>`).documentProtection()?.enforced).toBe(true);
    expect(load(`<w:documentProtection w:formatting="1" w:enforcement="1"/>`).documentProtection()).toEqual({
      edit: "none", enforced: true, hasPassword: false, formattingRestricted: true,
    });
  });

  it("round-trips every restriction through save() and load()", () => {
    for (const edit of ["none", "readOnly", "comments", "trackedChanges", "forms"] as const) {
      const doc = load();
      doc.protectDocument({ edit, formattingRestricted: edit === "comments" });
      expect(reload(doc).documentProtection()).toEqual({
        edit, enforced: true, hasPassword: false, formattingRestricted: edit === "comments",
      });
    }
  });

  it("writes the password as Word does: SHA-512, 16-byte salt, 100000 spins, Word's attribute order", () => {
    const doc = load(`<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>`);
    doc.protectDocument({ edit: "readOnly", formattingRestricted: true, password: "Example" });
    const xml = part(doc, "word/settings.xml")!;
    const el = /<w:documentProtection [^>]*\/>/.exec(xml)![0];
    expect(el).toMatch(
      /^<w:documentProtection w:edit="readOnly" w:formatting="1" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="[A-Za-z0-9+/]{86}==" w:salt="[A-Za-z0-9+/]{22}=="\/>$/,
    );
    // Schema position: after w:zoom, before w:defaultTabStop (§17.15.1.78).
    expect(xml.indexOf("<w:zoom")).toBeLessThan(xml.indexOf("<w:documentProtection"));
    expect(xml.indexOf("<w:documentProtection")).toBeLessThan(xml.indexOf("<w:defaultTabStop"));

    const back = reload(doc);
    expect(back.documentProtection()).toEqual({ edit: "readOnly", enforced: true, hasPassword: true, formattingRestricted: true });
    expect(back.unprotectDocument("wrong")).toBe(false);
    expect(back.unprotectDocument()).toBe(false);
    expect(back.documentProtection()?.enforced).toBe(true);
    expect(back.unprotectDocument("Example")).toBe(true);
    expect(back.documentProtection()).toEqual({ edit: "readOnly", enforced: false, hasPassword: false, formattingRestricted: true });
    expect(part(back, "word/settings.xml")).toContain('<w:documentProtection w:edit="readOnly" w:formatting="1" w:enforcement="0"/>');
  });

  it("stops a protection that has no password for anyone", () => {
    const doc = load(`<w:documentProtection w:edit="forms" w:enforcement="1"/>`);
    expect(doc.unprotectDocument()).toBe(true);
    expect(doc.documentProtection()).toEqual({ edit: "forms", enforced: false, hasPassword: false, formattingRestricted: false });
  });

  it("unprotects a document Word hashed in either attribute form", () => {
    const v = VECTORS[0];
    const iso = load(`<w:documentProtection w:edit="comments" w:enforcement="1" w:algorithmName="${v.algorithm}" w:hashValue="${v.hash}" w:saltValue="${SALT}" w:spinCount="${v.spin}"/>`);
    expect(iso.documentProtection()?.hasPassword).toBe(true);
    expect(iso.unprotectDocument("example")).toBe(false);
    expect(iso.unprotectDocument("Example")).toBe(true);
    const old = VECTORS[1];
    const legacy = load(`<w:documentProtection w:edit="forms" w:enforcement="1" w:cryptProviderType="rsaFull" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="${old.sid}" w:cryptSpinCount="${old.spin}" w:hash="${old.hash}" w:salt="${SALT}"/>`);
    expect(legacy.unprotectDocument("Password")).toBe(false);
    expect(legacy.unprotectDocument("password")).toBe(true);
  });
});

describe("w:writeProtection", () => {
  it("round-trips the recommendation and the password to modify", () => {
    const doc = load(`<w:zoom w:percent="100"/>`);
    expect(doc.writeProtection()).toBeNull();
    doc.setWriteProtection({ recommended: true });
    expect(reload(doc).writeProtection()).toEqual({ hasPassword: false, recommended: true });
    expect(part(doc, "word/settings.xml")).toContain('<w:writeProtection w:recommended="1"/><w:zoom');

    doc.setWriteProtection({ recommended: false, password: "Example" });
    const back = reload(doc);
    expect(back.writeProtection()).toEqual({ hasPassword: true, recommended: false });
    expect(back.checkWriteProtectionPassword("Example")).toBe(true);
    expect(back.checkWriteProtectionPassword("example")).toBe(false);
    expect(part(doc, "word/settings.xml")).toMatch(
      /<w:writeProtection w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="[^"]+" w:salt="[^"]+"\/><w:zoom/,
    );

    back.setWriteProtection(null);
    expect(reload(back).writeProtection()).toBeNull();
    expect(back.checkWriteProtectionPassword("anything")).toBe(true);
  });
});

const CORE =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></cp:coreProperties>`;

describe("Mark as Final", () => {
  it("writes _MarkAsFinal and cp:contentStatus, and removes them again", () => {
    const doc = load(undefined, { "docProps/core.xml": CORE });
    expect(doc.markedAsFinal()).toBe(false);
    expect(doc.setMarkedAsFinal(true)).toBe(true);
    expect(doc.setMarkedAsFinal(true)).toBe(false);

    const back = reload(doc);
    expect(back.markedAsFinal()).toBe(true);
    expect(part(doc, "docProps/custom.xml")).toContain(
      '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="_MarkAsFinal"><vt:bool>true</vt:bool></property>',
    );
    expect(part(doc, "docProps/core.xml")).toContain("<cp:contentStatus>Final</cp:contentStatus>");
    expect(part(doc, "_rels/.rels")).toContain('relationships/custom-properties" Target="docProps/custom.xml"');
    expect(part(doc, "[Content_Types].xml")).toContain('PartName="/docProps/custom.xml"');

    back.setMarkedAsFinal(false);
    const cleared = reload(back);
    expect(cleared.markedAsFinal()).toBe(false);
    expect(part(back, "docProps/core.xml")).not.toContain("contentStatus");
  });

  it("keeps the other custom properties and takes the next property id", () => {
    const custom =
      `<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
      `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Acme</vt:lpwstr></property></Properties>`;
    const doc = load(undefined, { "docProps/custom.xml": custom });
    doc.setMarkedAsFinal(true);
    const xml = part(doc, "docProps/custom.xml")!;
    expect(xml).toContain('name="Client"><vt:lpwstr>Acme</vt:lpwstr>');
    expect(xml).toContain('pid="3" name="_MarkAsFinal"');
  });
});

describe("untouched parts stay byte-identical", () => {
  it("keeps settings.xml, core.xml and custom.xml bytes when protection is only read", () => {
    const settings = `<w:documentProtection w:edit="forms" w:enforcement="1"/>\r\n  <w:zoom w:percent="90"  />`;
    const custom = `<?xml version="1.0"?>\r\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="_MarkAsFinal"><vt:bool>true</vt:bool></property></Properties>`;
    const doc = load(settings, { "docProps/core.xml": CORE, "docProps/custom.xml": custom });
    expect(doc.documentProtection()?.edit).toBe("forms");
    expect(doc.writeProtection()).toBeNull();
    expect(doc.markedAsFinal()).toBe(true);
    // Calls that change nothing leave the parts alone too.
    expect(doc.setMarkedAsFinal(true)).toBe(false);
    expect(doc.setProtectionAttrs("documentProtection", { edit: "forms", enforcement: "1" })).toBe(false);
    expect(doc.checkWriteProtectionPassword("x")).toBe(true);
    expect(part(doc, "word/settings.xml")).toBe(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:settings ${W_NS}>${settings}</w:settings>`);
    expect(part(doc, "docProps/core.xml")).toBe(CORE);
    expect(part(doc, "docProps/custom.xml")).toBe(custom);
  });
});

// plain.docx protected and saved by Word for Mac 16.115 (AppleScript's
// protect and save as), with the password "Password1" unless named.
describe("protection that Word wrote", () => {
  const fixtures = join(fileURLToPath(new URL(".", import.meta.url)), "fixtures", "encryption");
  const word = (name: string, password?: string) => DocxDocument.load(new Uint8Array(readFileSync(join(fixtures, name))), { password });

  it.each([
    ["word-protect-readonly.docx", "readOnly"],
    ["word-protect-comments.docx", "comments"],
    ["word-protect-revisions.docx", "trackedChanges"],
    ["word-protect-forms.docx", "forms"],
  ] as const)("%s restricts editing to %s until the password stops it", (name, edit) => {
    const doc = word(name);
    expect(doc.documentProtection()).toEqual({ edit, enforced: true, hasPassword: true, formattingRestricted: false });
    expect(doc.unprotectDocument("password1")).toBe(false);
    expect(doc.documentProtection()?.enforced).toBe(true);
    expect(doc.unprotectDocument("Password1")).toBe(true);
    expect(reload(doc).documentProtection()).toEqual({ edit, enforced: false, hasPassword: false, formattingRestricted: false });
  });

  it("stops protection without a password when Word set none", () => {
    const doc = word("word-protect-nopassword.docx");
    expect(doc.documentProtection()).toEqual({ edit: "readOnly", enforced: true, hasPassword: false, formattingRestricted: false });
    expect(doc.unprotectDocument()).toBe(true);
  });

  it("checks a non-ASCII password as Word hashed it", () => {
    const doc = word("word-protect-unicode.docx");
    expect(doc.unprotectDocument("Passwörd1")).toBe(false);
    expect(doc.unprotectDocument("Pässwörd1")).toBe(true);
  });

  it("reads the password to modify and the read-only recommendation", () => {
    const doc = word("word-write-password.docx");
    expect(doc.writeProtection()).toEqual({ hasPassword: true, recommended: true });
    expect(doc.checkWriteProtectionPassword("password1")).toBe(false);
    expect(doc.checkWriteProtectionPassword("Password1")).toBe(true);
  });

  it("reads protection inside an encrypted package", () => {
    const doc = word("word-protect-agile.docx", "Password1");
    expect(doc.documentProtection()).toEqual({ edit: "readOnly", enforced: true, hasPassword: true, formattingRestricted: false });
    expect(doc.unprotectDocument("Password1")).toBe(true);
  });

  it.each([
    ["word-protect-readonly.doc", "readOnly"],
    ["word-protect-comments.doc", "comments"],
    ["word-protect-revisions.doc", "trackedChanges"],
    ["word-protect-forms.doc", "forms"],
  ] as const)("reads Restrict Editing from a Word 97-2003 .doc: %s allows %s, until its password stops it", (name, edit) => {
    const doc = word(name);
    expect(doc.documentProtection()).toEqual({ edit, enforced: true, hasPassword: true, formattingRestricted: false });
    expect(doc.unprotectDocument("password1")).toBe(false);
    expect(doc.unprotectDocument("Password1")).toBe(true);
  });

  it("reads a .doc's Restrict Editing without a password", () => {
    expect(word("word-protect-nopassword.doc").documentProtection()).toEqual({ edit: "readOnly", enforced: true, hasPassword: false, formattingRestricted: false });
    expect(word("plain.doc").documentProtection()).toBeNull();
  });
});
