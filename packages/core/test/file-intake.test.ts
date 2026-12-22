import * as CFB from "cfb";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/index.js";
import { makeDocx } from "./helpers.js";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const documentXml = (body: string) => `<w:document ${W}><w:body>${body}</w:body></w:document>`;
const PLAIN = "<w:p><w:r><w:t>text</w:t></w:r></w:p>";

function compoundFile(stream: string): Uint8Array {
  const file = CFB.utils.cfb_new();
  CFB.utils.cfb_add(file, stream, new Uint8Array(64));
  return new Uint8Array(CFB.write(file, { type: "array", fileType: "cfb" }) as ArrayBuffer);
}

describe("files that are not .docx", () => {
  it.each([
    [".doc", compoundFile("WordDocument"), /older Word \(\.doc\)/],
    ["encrypted .docx", compoundFile("EncryptedPackage"), /password-protected/],
    ["another compound file", compoundFile("Workbook"), /not a Word \.docx/],
    ["a damaged compound file", new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2]), /not a Word \.docx/],
    [".rtf", strToU8("{\\rtf1 text}"), /Rich Text/],
    [".odt", zipSync({ mimetype: strToU8("application/vnd.oasis.opendocument.text") }), /OpenDocument/],
    ["plain text", strToU8("text"), /not a Word \.docx/],
    ["an empty file", new Uint8Array(), /not a Word \.docx/],
  ])("names %s", (_kind, bytes, message) => {
    expect(() => DocxDocument.load(bytes)).toThrow(message);
  });
});

describe("zip limits", () => {
  it("refuses an oversized entry before unpacking it", () => {
    const bytes = zipSync({ "word/document.xml": strToU8("x".repeat(1000)) });
    const view = new DataView(bytes.buffer, bytes.byteOffset);
    let central = 0;
    while (view.getUint32(central, true) !== 0x02014b50) central++;
    view.setUint32(central + 24, 600 * 1024 * 1024, true);
    // Damage the data: unpacking it would fail with another error.
    bytes.fill(0xff, 30 + "word/document.xml".length, central);
    expect(() => DocxDocument.load(bytes)).toThrow(/uncompressed size exceeds/);
  });
});

describe("lengths with units", () => {
  const body =
    '<w:p><w:pPr><w:spacing w:before="12pt" w:after="0.5in"/><w:ind w:left="36pt"/></w:pPr>' +
    '<w:r><w:rPr><w:sz w:val="10.5pt"/></w:rPr><w:t>text</w:t></w:r></w:p>' +
    `<w:sdt><w:sdtPr><w:alias w:val="12pt"/></w:sdtPr><w:sdtContent>${PLAIN}</w:sdtContent></w:sdt>` +
    '<w:sectPr><w:pgSz w:w="8.5in" w:h="792pt"/><w:pgMar w:top="2.54cm" w:left="25.4mm" w:right="6pc" w:bottom="6pi"/></w:sectPr>';

  it("reads them as the lengths they are", () => {
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": documentXml(body) }));
    expect(doc.sections[0].props).toMatchObject({
      pageWidth: 816, pageHeight: 1056, marginTop: 96, marginLeft: 96, marginRight: 96, marginBottom: 96,
    });
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected a paragraph");
    expect(para.props).toMatchObject({ spacingBefore: 16, spacingAfter: 48, indentLeft: 48 });
    expect(para.children[0]).toMatchObject({ props: { size: 14 } });
  });

  it("keeps free text, and keeps an unedited part byte for byte", () => {
    const bytes = makeDocx({ "word/document.xml": documentXml(body) });
    const saved = unzipSync(DocxDocument.load(bytes).save());
    expect(strFromU8(saved["word/document.xml"])).toBe(documentXml(body));
  });

  it("finds the main part through a Strict relationship type", () => {
    const doc = DocxDocument.load(zipSync({
      "_rels/.rels": strToU8(
        '<Relationships><Relationship Id="r1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="word/document2.xml"/></Relationships>',
      ),
      "word/document2.xml": strToU8(documentXml(PLAIN)),
    }));
    expect(doc.sections[0].blocks).toHaveLength(1);
  });
});

describe("saving images", () => {
  it("stores a compressed format as it is, in both save paths", async () => {
    const image = new Uint8Array(5000); // would deflate to almost nothing
    const doc = DocxDocument.load(zipSync({
      ...unzipSync(makeDocx({ "word/document.xml": documentXml(PLAIN) })),
      "word/media/image1.png": image,
    }));
    const saved = doc.save();
    let packedSize = 0;
    const files = unzipSync(saved, { filter: (f) => { if (f.name.endsWith(".png")) packedSize = f.size; return true; } });
    expect(packedSize).toBe(5000);
    expect(files["word/media/image1.png"]).toEqual(image);
    expect(await doc.saveAsync()).toEqual(saved);
  });
});
