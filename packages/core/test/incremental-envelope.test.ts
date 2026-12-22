/**
 * Incremental layout across sections, page totals and notes. Every case checks
 * the one rule that matters: the result is identical to a full layout.
 */
import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/docx.js";
import { __incrStats, layoutDocument } from "../src/layout/engine.js";
import { invalidateParagraphSignature } from "../src/layout/inline.js";
import { ApproxMeasurer } from "../src/layout/measure.js";
import type { LayoutResult } from "../src/layout/types.js";
import type { Paragraph, Run, TextContent } from "../src/model.js";
import type { XmlElement } from "../src/xml.js";
import { makeDocx, p, wrapDocument } from "./helpers.js";

const measurer = new ApproxMeasurer();
const GEOMETRY = `<w:pgSz w:w="7200" w:h="4000"/><w:pgMar w:top="720" w:right="240" w:bottom="720" w:left="240" w:header="100" w:footer="100"/>`;
const LONG = " alpha bravo charlie delta echo foxtrot golf hotel india juliet".repeat(14);

const prose = (tag: string, count: number) =>
  Array.from({ length: count }, (_, i) => p(`${tag}-${i} alpha bravo charlie delta echo foxtrot golf`)).join("");
const sectionEnd = (extra = "") => `<w:p><w:pPr><w:sectPr>${extra}${GEOMETRY}</w:sectPr></w:pPr></w:p>`;

function load(body: string, extra: { rels?: string; parts?: Record<string, string> } = {}): DocxDocument {
  return DocxDocument.load(makeDocx({
    "word/document.xml": wrapDocument(body),
    "word/_rels/document.xml.rels":
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${extra.rels ?? ""}</Relationships>`,
    ...extra.parts,
  }));
}

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
const footer = (field: string) => ({
  rels: `<Relationship Id="rIdF" Type="${REL}/footer" Target="footer1.xml"/>`,
  parts: {
    "word/footer1.xml": `<w:ftr ${NS}><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t> of </w:t></w:r><w:fldSimple w:instr=" ${field} "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>`,
  },
});
const FOOTER_REF = `<w:footerReference xmlns:r="${REL}" w:type="default" r:id="rIdF"/>`;

/** Append text to a body block, counted across sections, as typing does. */
function type(doc: DocxDocument, index: number, text: string) {
  const block = doc.sections.flatMap((s) => s.blocks)[index] as Paragraph;
  const content = (block.children[0] as Run).content[0] as TextContent;
  content.text += text;
  content.srcT!.text = content.text;
  invalidateParagraphSignature(block.src!);
  return { dirtyHint: block.src, dirtySource: content.srcT as XmlElement | undefined };
}

const paint = (result: LayoutResult) =>
  JSON.stringify(result.pages, (key, value) => (key === "src" || key === "tbl" ? undefined : value));

/** Lay out an edit incrementally and compare it with a full layout. */
function relay(doc: DocxDocument, prev: LayoutResult, edit: ReturnType<typeof type>): LayoutResult {
  const next = layoutDocument(doc, { measurer, prev, ...edit });
  expect(paint(next)).toBe(paint(layoutDocument(doc, { measurer })));
  return next;
}

describe("several sections", () => {
  const body = prose("a", 60) + sectionEnd() + prose("b", 60) + sectionEnd(`<w:pgNumType w:start="1"/>`) +
    prose("c", 60) + `<w:sectPr>${GEOMETRY}</w:sectPr>`;

  it("lays only the blocks near an edit, in every section", () => {
    const doc = load(body);
    let layout = layoutDocument(doc, { measurer });
    for (const index of [5, 75, 170]) {
      layout = relay(doc, layout, type(doc, index, "x"));
      expect(layout._incremental).toBe(true);
      expect(__incrStats.blocksLaid).toBeLessThan(40);
    }
  });

  it("shifts later pages, but not the numbers after a restart", () => {
    const doc = load(body);
    const first = layoutDocument(doc, { measurer });
    const next = relay(doc, first, type(doc, 30, LONG.repeat(3)));
    expect(next._incremental).toBe(true);
    expect(next.totalPages).toBeGreaterThan(first.totalPages);
    expect(next.pages.at(-1)!.number).toBe(first.pages.at(-1)!.number);
    // The shifted resume points must serve the next edit too.
    expect(relay(doc, next, type(doc, 150, "x"))._incremental).toBe(true);
  });

  it("rereads the section break when the section's first block changes", () => {
    const doc = load(body);
    expect(relay(doc, layoutDocument(doc, { measurer }), type(doc, 61, "x"))._incremental).toBe(true);
  });

  it("reuses a page that continuous sections share", () => {
    const continuous = Array.from({ length: 8 }, (_, i) => prose(`s${i}`, 7) + sectionEnd(`<w:type w:val="continuous"/>`)).join("");
    const doc = load(continuous + prose("z", 7) + `<w:sectPr><w:type w:val="continuous"/>${GEOMETRY}</w:sectPr>`);
    let layout = layoutDocument(doc, { measurer });
    for (const index of [2, 20, 44]) {
      layout = relay(doc, layout, type(doc, index, "x"));
      expect(layout._incremental).toBe(true);
    }
  });
});

describe("page totals in a footer", () => {
  const doc = () => load(prose("a", 300) + `<w:sectPr>${FOOTER_REF}${GEOMETRY}</w:sectPr>`, footer("NUMPAGES"));

  it("stays incremental while the total holds", () => {
    const d = doc();
    expect(relay(d, layoutDocument(d, { measurer }), type(d, 40, "x"))._incremental).toBe(true);
    expect(__incrStats.blocksLaid).toBeLessThan(40);
  });

  it("lays everything when the total changes, because every page shows it", () => {
    const d = doc();
    const first = layoutDocument(d, { measurer });
    const next = relay(d, first, type(d, 40, LONG.repeat(3)));
    expect(next.totalPages).toBeGreaterThan(first.totalPages);
    expect(next._incremental).toBeUndefined();
    expect(__incrStats.fallbackReason).toBe("page-total");
  });

  it("shows the document's total on a page the window rebuilds", () => {
    const d = doc();
    const full = layoutDocument(d, { measurer });
    const windowed = layoutDocument(d, { measurer, windowModel: true });
    expect(windowed._window).toBeDefined();
    windowed._window!.releaseExcept([0]);
    windowed._window!.materialize(windowed.pages.keys());
    expect(paint(windowed)).toBe(paint(full));
  });
});

describe("notes", () => {
  const ref = (kind: string, id: number) =>
    `<w:p><w:r><w:t>cites ${id}</w:t></w:r><w:r><w:${kind}Reference w:id="${id}"/></w:r></w:p>`;
  const notes = (kind: string) =>
    `<w:${kind}s ${NS}>${[1, 2, 3].map((id) => `<w:${kind} w:id="${id}"><w:p><w:r><w:t>note ${id}</w:t></w:r></w:p></w:${kind}>`).join("")}</w:${kind}s>`;
  const doc = (kind: string) =>
    load([1, 2, 3].map((id) => prose(`p${id}`, 30) + ref(kind, id)).join("") + prose("z", 30) + `<w:sectPr>${GEOMETRY}</w:sectPr>`, {
      rels: `<Relationship Id="rIdN" Type="${REL}/${kind}s" Target="${kind}s.xml"/>`,
      parts: { [`word/${kind}s.xml`]: notes(kind) },
    });

  it.each(["footnote", "endnote"])("stays incremental in a document with %ss", (kind) => {
    const d = doc(kind);
    let layout = layoutDocument(d, { measurer });
    for (const [index, text] of [[10, "x"], [30, "x"], [45, LONG], [100, "x"]] as const) {
      layout = relay(d, layout, type(d, index, text));
      expect(layout._incremental).toBe(true);
    }
  });

  it("carries a footnote that continues over several pages", () => {
    const long = `<w:footnotes ${NS}>${[1, 2, 3].map((id) => `<w:footnote w:id="${id}">${prose(`note${id}`, 30)}</w:footnote>`).join("")}</w:footnotes>`;
    const d = load([1, 2, 3].map((id) => prose(`p${id}`, 30) + ref("footnote", id)).join("") + `<w:sectPr>${GEOMETRY}</w:sectPr>`, {
      rels: `<Relationship Id="rIdN" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
      parts: { "word/footnotes.xml": long },
    });
    let layout = layoutDocument(d, { measurer });
    expect(layout._incr).toBeDefined();
    // Before, on and after the marks; the last note continues past the body.
    for (const [index, text] of [[10, "x"], [29, LONG], [30, "x"], [31, "x"], [45, LONG], [91, "x"], [92, LONG]] as const) {
      layout = relay(d, layout, type(d, index, text));
      expect(layout._incremental).toBe(true);
    }
  });

  it("lays everything after an edit inside a note", () => {
    const d = doc("footnote");
    const first = layoutDocument(d, { measurer });
    const note = d.footnotes.get(2)![0] as Paragraph;
    const content = (note.children.at(-1) as Run).content[0] as TextContent;
    content.text += " edited";
    content.srcT!.text = content.text;
    invalidateParagraphSignature(note.src!);
    const next = relay(d, first, { dirtyHint: note.src, dirtySource: content.srcT });
    expect(paint(next)).toContain("edited");
  });
});

describe("linked text boxes", () => {
  it("get a full layout, because one box's text can move into another", () => {
    const box = `<w:p><w:r><w:t>box</w:t></w:r><w:r><w:pict><linkedTxbx id="1" seq="1"/></w:pict></w:r></w:p>`;
    const doc = load(box + prose("a", 40) + `<w:sectPr>${GEOMETRY}</w:sectPr>`);
    expect(layoutDocument(doc, { measurer })._incr).toBeUndefined();
  });
});

describe("cross-references", () => {
  it("lays everything when the text a REF field shows changes", () => {
    const target = `<w:p><w:bookmarkStart w:id="1" w:name="_Ref1"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;
    const field = `<w:p><w:r><w:t>see </w:t></w:r><w:fldSimple w:instr=" REF _Ref1 \\h "><w:r><w:t>Target</w:t></w:r></w:fldSimple></w:p>`;
    const doc = load(field + prose("a", 40) + target + prose("b", 40) + `<w:sectPr>${GEOMETRY}</w:sectPr>`);
    let layout = layoutDocument(doc, { measurer });
    layout = relay(doc, layout, type(doc, 20, "x"));
    expect(layout._incremental).toBe(true);
    layout = relay(doc, layout, type(doc, 41, "Renamed"));
    expect(paint(layout).match(/TargetRenamed/g)!.length).toBeGreaterThan(1);
  });
});

describe("a Backspace merge", () => {
  it("keeps the merged text when the removed block had a resume point", () => {
    const doc = load(prose("a", 60) + `<w:sectPr>${GEOMETRY}</w:sectPr>`);
    const layout = layoutDocument(doc, { measurer });
    const points = (layout._incr as { points: { blockIdx: number }[] }).points.map((pt) => pt.blockIdx);
    const removed = points.find((index) => index > 20)!;
    const blocks = doc.sections[0].blocks;
    const [before, after] = [blocks[removed - 1].src!, blocks[removed].src!];
    before.children.push(...after.children);
    const body = doc.docRoot.children[0];
    body.children.splice(body.children.indexOf(after), 1);
    expect(doc.reparseDirectBodyParagraphMerge(before, after, before)).not.toBeNull();
    invalidateParagraphSignature(before);
    const next = relay(doc, layout, { dirtyHint: before, dirtySource: undefined });
    expect(next._incremental).toBe(true);
    // Points above the edit survive, so an earlier edit is incremental too.
    expect(relay(doc, next, type(doc, 2, "x"))._incremental).toBe(true);
  });
});

describe("resume points count body items only", () => {
  it("keeps paragraph shading in place on a page laid in part", () => {
    const shaded = (i: number) => `<w:p><w:pPr><w:shd w:val="clear" w:fill="FFEE00"/></w:pPr><w:r><w:t>shaded ${i}</w:t></w:r></w:p>`;
    const doc = load(Array.from({ length: 80 }, (_, i) => shaded(i)).join("") + `<w:sectPr>${GEOMETRY}</w:sectPr>`);
    let layout = layoutDocument(doc, { measurer });
    for (const index of [18, 34, 50]) {
      layout = relay(doc, layout, type(doc, index, "x"));
      expect(layout._incremental).toBe(true);
    }
  });
});

describe("a windowed edit on a page the window discarded", () => {
  it("rebuilds that page whole", () => {
    const table = (i: number) => `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${p(`cell ${i}`)}</w:tc></w:tr></w:tbl>`;
    const doc = load(Array.from({ length: 200 }, (_, i) => p(`para ${i} alpha bravo charlie`) + table(i)).join("") + `<w:sectPr>${GEOMETRY}</w:sectPr>`);
    let prev = layoutDocument(doc, { measurer, windowModel: true });
    expect(prev._window).toBeDefined();
    for (const index of [200, 206, 212]) {
      prev._window!.releaseExcept([0]);
      const next = layoutDocument(doc, { measurer, windowModel: true, prev, ...type(doc, index, LONG) });
      expect(next._incremental).toBe(true);
      next._window!.materialize(next.pages.keys());
      expect(paint(next)).toBe(paint(layoutDocument(doc, { measurer })));
      prev = next;
    }
  });
});
