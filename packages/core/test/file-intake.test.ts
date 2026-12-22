import { strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/index.js";
import { makeDocx } from "./helpers.js";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const documentXml = (body: string) => `<w:document ${W}><w:body>${body}</w:body></w:document>`;
const PLAIN = "<w:p><w:r><w:t>text</w:t></w:r></w:p>";

describe("files that are not Word documents", () => {
  it.each([
    [".rtf", strToU8("{\\rtf1 text}"), /Rich Text/],
    [".odt", zipSync({ mimetype: strToU8("application/vnd.oasis.opendocument.text") }), /OpenDocument/],
    ["plain text", strToU8("text"), /not a Word document/],
    ["an empty file", new Uint8Array(), /not a Word document/],
  ])("names %s", (_kind, bytes, message) => {
    expect(() => DocxDocument.load(bytes)).toThrow(message);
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
