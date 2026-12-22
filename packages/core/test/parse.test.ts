import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/docx.js";
import { parseXml, child, attr } from "../src/xml.js";
import { makeDocx, wrapDocument, p } from "./helpers.js";
import { layoutDocument } from "../src/layout/engine.js";
import { ApproxMeasurer } from "../src/layout/measure.js";

describe("xml parser", () => {
  it("parses elements, attributes, entities", () => {
    const root = parseXml(`<?xml version="1.0"?><w:p w:val="a&amp;b"><w:t>hi &lt;there&gt;</w:t></w:p>`);
    expect(root.name).toBe("w:p");
    expect(attr(root, "val")).toBe("a&b");
    expect(child(root, "t")?.text).toBe("hi <there>");
  });

  it("handles self-closing tags and CDATA", () => {
    const root = parseXml(`<a><b/><c><![CDATA[x<y]]></c></a>`);
    expect(root.children.length).toBe(2);
    expect(child(root, "c")?.text).toBe("x<y");
  });
});

describe("document parsing", () => {
  it("decodes private-use text written in the legacy Symbol font", () => {
    const doc = DocxDocument.load(makeDocx({
      "word/document.xml": wrapDocument(
        `<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>` +
          `<w:t>\uF067\uF020\uF071\uF02E</w:t></w:r></w:p>`,
      ),
    }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    expect(run.content[0]).toMatchObject({ kind: "text", text: "γ θ." });
  });

  it("parses the VML preview inside an embedded OLE object", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:t>before</w:t></w:r><w:r><w:object>
            <v:shape style="width:56.5pt;height:21.4pt">
              <v:imagedata r:id="rId7"/>
            </v:shape>
          </w:object></w:r><w:r><w:t>after</w:t></w:r></w:p>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/equation.wmf"/>
</Relationships>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const objectRun = para.children[1];
    if (objectRun.type !== "run") throw new Error("expected run");
    // A VML pict keeps its style extent unrounded (56.5pt, 21.4pt). An
    // earlier rule rounded both axes to whole points; it was measured on a
    // stale wild2-math-eq-as-images reference, and the re-exported one places
    // the same rasters on quarter-points instead (31.45->31.50, 15.05->14.75).
    expect(objectRun.content[0]).toMatchObject({
      kind: "image",
      part: "word/media/equation.wmf",
      width: 56.5 * (4 / 3),
      height: 21.4 * (4 / 3),
    });
  });

  it("uses a QUOTE field's raster preview instead of duplicating its OLE object", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:r><w:object><v:shape style="width:200pt;height:40pt"><v:imagedata r:id="rId7"/></v:shape></w:object></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>
            <w:r><w:pict><v:shape style="width:170pt;height:25pt"><v:imagedata r:id="rId8"/></v:shape></w:pict></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:pict><v:shape style="width:190pt;height:30pt"><v:imagedata r:id="rId9"/></v:shape></w:pict></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/equation.wmf"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/stale.png"/>
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/equation.png"/>
</Relationships>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const images = para.children.flatMap((child) =>
      child.type === "run" ? child.content.filter((content) => content.kind === "image") : [],
    );
    expect(images).toHaveLength(1);
    expect(images[0]).toMatchObject({ part: "word/media/equation.png" });
  });

  it("preserves the OLE object when a QUOTE field has no picture result", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:r><w:object><v:shape style="width:200pt;height:40pt"><v:imagedata r:id="rIdOutside"/></v:shape></w:object></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>
            <w:r><w:pict><v:shape style="width:170pt;height:25pt"><v:imagedata r:id="rIdStale1"/></v:shape></w:pict></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>
          <w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> QUOTE </w:instrText></w:r>
            <w:r><w:pict><v:shape style="width:170pt;height:25pt"><v:imagedata r:id="rIdStale2"/></v:shape></w:pict></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:object><v:shape style="width:190pt;height:30pt"><v:imagedata r:id="rIdResult"/></v:shape></w:object></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOutside" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/outside.wmf"/>
  <Relationship Id="rIdStale1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/stale1.png"/>
  <Relationship Id="rIdStale2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/stale2.png"/>
  <Relationship Id="rIdResult" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/result.wmf"/>
</Relationships>`,
      }),
    );
    const outsidePara = doc.sections[0].blocks[0];
    const resultPara = doc.sections[0].blocks[1];
    if (outsidePara.type !== "paragraph" || resultPara.type !== "paragraph") {
      throw new Error("expected paragraphs");
    }
    const outsideImages = outsidePara.children.flatMap((child) =>
      child.type === "run" ? child.content.filter((content) => content.kind === "image") : [],
    );
    const resultImages = resultPara.children.flatMap((child) =>
      child.type === "run" ? child.content.filter((content) => content.kind === "image") : [],
    );
    expect(outsideImages).toHaveLength(1);
    expect(outsideImages[0]).toMatchObject({ part: "word/media/outside.wmf" });
    expect(resultImages).toHaveLength(1);
    expect(resultImages[0]).toMatchObject({ part: "word/media/result.wmf" });
  });

  it("parses paragraphs and runs with formatting", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>Bold text</w:t></w:r></w:p>`,
        ),
      }),
    );
    expect(doc.sections.length).toBe(1);
    const para = doc.sections[0].blocks[0];
    expect(para.type).toBe("paragraph");
    if (para.type !== "paragraph") return;
    const run = para.children[0];
    expect(run.type).toBe("run");
    if (run.type !== "run") return;
    expect(run.props.bold).toBe(true);
    expect(run.props.size).toBeCloseTo((14 * 4) / 3, 3); // 28 half-points = 14pt
    expect(run.content[0]).toMatchObject({ kind: "text", text: "Bold text" });
  });

  it("parses section properties (page size, margins)", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          p("hello") +
            `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="850" w:header="708" w:footer="708"/></w:sectPr>`,
        ),
      }),
    );
    const sp = doc.sections[0].props;
    expect(sp.pageWidth).toBeCloseTo((11906 / 20) * (4 / 3), 1); // A4 width
    expect(sp.pageHeight).toBeCloseTo((16838 / 20) * (4 / 3), 1);
    expect(sp.marginTop).toBeCloseTo((1134 / 20) * (4 / 3), 1);
  });

  it("parses complex fields (PAGE) across runs", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>7</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const fields = para.children.flatMap((c) =>
      c.type === "run" ? c.content.filter((x) => x.kind === "field") : [],
    );
    expect(fields.length).toBe(1);
    expect(fields[0]).toMatchObject({ instruction: " PAGE ", cachedResult: "7" });
  });

  it("parses tables with grid and spans", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:tbl>
            <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>
            <w:tr>
              <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Merged</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>` + p("after"),
        ),
      }),
    );
    const tbl = doc.sections[0].blocks[0];
    expect(tbl.type).toBe("table");
    if (tbl.type !== "table") return;
    expect(tbl.grid.length).toBe(2);
    expect(tbl.rows[0].cells[0].props.gridSpan).toBe(2);
    expect(tbl.rows[1].cells.length).toBe(2);
  });

  it("parses vertical table cell text directions (btLr and tbRl)", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
            <w:tr>
              <w:tc><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr>${p("up")}</w:tc>
              <w:tc><w:tcPr><w:textDirection w:val="tbRl"/></w:tcPr>${p("other")}</w:tc>
            </w:tr>
          </w:tbl>`,
        ),
      }),
    );
    const table = doc.sections[0].blocks[0];
    if (table.type !== "table") throw new Error("expected table");

    expect(table.rows[0].cells[0].props.textDirection).toBe("btLr");
    expect(table.rows[0].cells[1].props.textDirection).toBe("tbRl");
  });

  it("parses a w:ruby cluster into base and annotation runs", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:ruby>
            <w:rubyPr><w:hpsRaise w:val="11"/><w:rubyAlign w:val="distributeSpace"/></w:rubyPr>
            <w:rt><w:r><w:rPr><w:sz w:val="8"/></w:rPr><w:t>かんじ</w:t></w:r></w:rt>
            <w:rubyBase><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>漢字</w:t></w:r></w:rubyBase>
          </w:ruby></w:r></w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const ruby = para.children
      .flatMap((c) => (c.type === "run" ? c.content : []))
      .find((x) => x.kind === "ruby");
    if (ruby?.kind !== "ruby") throw new Error("expected ruby content");
    expect(ruby.base.content[0]).toMatchObject({ kind: "text", text: "漢字" });
    expect(ruby.rt.content[0]).toMatchObject({ kind: "text", text: "かんじ" });
    expect(ruby.hpsRaise).toBe(11);
    expect(ruby.align).toBe("distributeSpace");
  });

  it("parses section-level vertical writing (textDirection tbRl)", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `${p("vertical")}<w:sectPr><w:textDirection w:val="tbRl"/></w:sectPr>`,
        ),
      }),
    );
    expect(doc.sections[0].props.textDirection).toBe("tbRl");
  });

  it("resolves styles through basedOn chains", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:pPr><w:pStyle w:val="Child"/></w:pPr><w:r><w:t>styled</w:t></w:r></w:p>`,
        ),
        "word/styles.xml": `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Base">
    <w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Child">
    <w:basedOn w:val="Base"/>
    <w:rPr><w:color w:val="0000FF"/></w:rPr>
  </w:style>
</w:styles>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const props = doc.effectiveRunProps(para, run.props);
    expect(props.bold).toBe(true); // inherited from Base
    expect(props.color).toBe("#0000FF"); // overridden by Child
  });

  it("keeps re-declared toggles ON through a basedOn chain (Word does not XOR within one chain)", () => {
    // S0 sets b; S1 re-declares b and adds i; S2 re-declares i. Word renders
    // S1 and S2 bold+italic (verified against Word PDF output for
    // staging-styles): re-asserting a toggle in a derived style of the SAME
    // chain is a no-op, not an XOR flip.
    const styles = `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="S0"><w:rPr><w:b/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="S1"><w:basedOn w:val="S0"/><w:rPr><w:b/><w:i/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="S2"><w:basedOn w:val="S1"/><w:rPr><w:i/><w:caps/></w:rPr></w:style>
</w:styles>`;
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:pPr><w:pStyle w:val="S1"/></w:pPr><w:r><w:t>s1</w:t></w:r></w:p>` +
            `<w:p><w:pPr><w:pStyle w:val="S2"/></w:pPr><w:r><w:t>s2</w:t></w:r></w:p>`,
        ),
        "word/styles.xml": styles,
      }),
    );
    const [p1, p2] = doc.sections[0].blocks;
    if (p1.type !== "paragraph" || p2.type !== "paragraph") throw new Error("expected paragraphs");
    const r1 = p1.children[0];
    const r2 = p2.children[0];
    if (r1.type !== "run" || r2.type !== "run") throw new Error("expected runs");
    const s1 = doc.effectiveRunProps(p1, r1.props);
    expect(s1.bold).toBe(true);
    expect(s1.italic).toBe(true);
    const s2 = doc.effectiveRunProps(p2, r2.props);
    expect(s2.bold).toBe(true);
    expect(s2.italic).toBe(true); // i re-declared: stays on
    expect(s2.caps).toBe(true);
  });

  it("layers a basedOn character style chain under direct formatting with explicit toggles off", () => {
    // CEmph basedOn CStrong: chain gives b + color C00000 + i + u. Direct
    // w:b w:val="0" turns bold OFF (explicit false, not a toggle) and a direct
    // color wins; the chain's underline/italic survive.
    const styles = `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="character" w:styleId="CStrong"><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="CEmph"><w:basedOn w:val="CStrong"/><w:rPr><w:i/><w:u w:val="single"/></w:rPr></w:style>
</w:styles>`;
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:rPr><w:rStyle w:val="CEmph"/></w:rPr><w:t>styled</w:t></w:r>` +
            `<w:r><w:rPr><w:rStyle w:val="CEmph"/><w:b w:val="0"/><w:color w:val="2E7D32"/></w:rPr><w:t>direct</w:t></w:r></w:p>`,
        ),
        "word/styles.xml": styles,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const [rA, rB] = para.children;
    if (rA.type !== "run" || rB.type !== "run") throw new Error("expected runs");
    const a = doc.effectiveRunProps(para, rA.props);
    expect(a.bold).toBe(true);
    expect(a.italic).toBe(true);
    expect(a.underline).toBe("single");
    expect(a.color).toBe("#C00000");
    const b = doc.effectiveRunProps(para, rB.props);
    expect(b.bold).toBe(false);
    expect(b.italic).toBe(true);
    expect(b.underline).toBe("single");
    expect(b.color).toBe("#2E7D32");
  });

  it("applies conditional table-style run formats (firstRow/firstCol) gated by tblLook", () => {
    const styles = `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="table" w:styleId="CondGrid">
    <w:tblPr/>
    <w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr></w:tblStylePr>
    <w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>
  </w:style>
</w:styles>`;
    const cell = (t: string) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:tbl><w:tblPr><w:tblStyle w:val="CondGrid"/>` +
            `<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>` +
            `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
            `<w:tr>${cell("h1")}${cell("h2")}</w:tr>` +
            `<w:tr>${cell("a1")}${cell("a2")}</w:tr>` +
            `</w:tbl><w:p/>`,
        ),
        "word/styles.xml": styles,
      }),
    );
    const tbl = doc.sections[0].blocks[0];
    if (tbl.type !== "table") throw new Error("expected table");
    const runProps = (row: number, col: number) => {
      const block = tbl.rows[row].cells[col].blocks[0];
      if (block.type !== "paragraph") throw new Error("expected paragraph");
      const run = block.children[0];
      if (run.type !== "run") throw new Error("expected run");
      return doc.effectiveRunProps(block, run.props);
    };
    expect(runProps(0, 0).bold).toBe(true); // header: firstRow rPr
    expect(runProps(0, 0).color).toBe("#FFFFFF");
    expect(runProps(0, 1).bold).toBe(true);
    expect(runProps(1, 0).bold).toBe(true); // firstCol rPr
    expect(runProps(1, 1).bold).toBeUndefined(); // plain body cell
  });

  it("resolves bidi theme fonts without changing the Latin or East Asian channels", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:rtl/></w:rPr><w:t>text</w:t></w:r></w:p>
           <w:p><w:r><w:rPr><w:rFonts w:cstheme="minorBidi"/><w:rtl/></w:rPr><w:t>more</w:t></w:r></w:p>`,
        ),
        "word/settings.xml": `<?xml version="1.0"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:themeFontLang w:bidi="he-IL"/>
</w:settings>`,
        "word/theme/theme1.xml": `<?xml version="1.0"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements><a:fontScheme name="Test">
    <a:majorFont>
      <a:latin typeface="Cambria"/><a:ea typeface="MS Mincho"/><a:cs typeface=""/>
      <a:font script="Hebr" typeface="Times New Roman"/>
    </a:majorFont>
    <a:minorFont>
      <a:latin typeface="Calibri"/><a:ea typeface="MS Gothic"/><a:cs typeface="Tahoma"/>
      <a:font script="Hebr" typeface="Arial"/>
    </a:minorFont>
  </a:fontScheme><a:clrScheme name="Test"/></a:themeElements>
</a:theme>`,
      }),
    );
    const first = doc.sections[0].blocks[0];
    const second = doc.sections[0].blocks[1];
    if (first.type !== "paragraph" || second.type !== "paragraph") throw new Error("expected paragraphs");
    const firstRun = first.children[0];
    const secondRun = second.children[0];
    if (firstRun.type !== "run" || secondRun.type !== "run") throw new Error("expected runs");

    const firstProps = doc.effectiveRunProps(first, firstRun.props);
    const secondProps = doc.effectiveRunProps(second, secondRun.props);
    expect(firstProps.font).toBe("Cambria");
    // eastAsiaTheme="majorEastAsia" resolves through the theme's <a:ea> face
    // (majorFont ea = "MS Mincho"), NOT the Latin major font — a CJK run must
    // never inherit the glyphless Latin theme face for its East Asian channel.
    expect(firstProps.fontEastAsia).toBe("MS Mincho");
    expect(firstProps.fontComplex).toBe("Times New Roman");
    expect(secondProps.fontComplex).toBe("Tahoma");

    const saved = DocxDocument.load(doc.save()).pkg.text("word/document.xml");
    expect(saved).toContain('w:cstheme="majorBidi"');
    expect(saved).not.toContain('w:cs="Times New Roman"');
  });

  it("picks the bidi theme font for a language written with underscores or as a language id, and none for x-none", () => {
    const complexFont = (language: string) => {
      const doc = DocxDocument.load(
        makeDocx({
          "word/document.xml": wrapDocument(`<w:p><w:r><w:rPr><w:rFonts w:cstheme="majorBidi"/><w:rtl/></w:rPr><w:t>text</w:t></w:r></w:p>`),
          "word/settings.xml": `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:themeFontLang w:bidi="${language}"/></w:settings>`,
          "word/theme/theme1.xml": `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Test">
  <a:majorFont><a:latin typeface="Cambria"/><a:cs typeface=""/><a:font script="Arab" typeface="Times New Roman"/><a:font script="Hebr" typeface="David"/></a:majorFont>
</a:fontScheme></a:themeElements></a:theme>`,
        }),
      );
      const paragraph = doc.sections[0].blocks[0];
      if (paragraph.type !== "paragraph" || paragraph.children[0].type !== "run") throw new Error("expected a run");
      return doc.effectiveRunProps(paragraph, paragraph.children[0].props).fontComplex;
    };
    expect(complexFont("ar_SA")).toBe("Times New Roman");
    expect(complexFont("040D")).toBe("David");
    // Word's "no language": the run takes the Latin theme font, as with no w:bidi.
    expect(complexFont("x-none")).toBe("Cambria");
  });

  it("suppresses generated TOC hyperlink styling and sizes cached tabs from the paragraph mark", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
            <w:hyperlink w:anchor="_Toc1">
              <w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:sz w:val="36"/></w:rPr><w:t>Generated entry</w:t></w:r>
              <w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:tab/></w:r>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> PAGEREF _Toc1 \\h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>4</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>
          </w:p>
          <w:p><w:pPr><w:pStyle w:val="TOC1"/><w:rPr><w:sz w:val="22"/></w:rPr></w:pPr>
            <w:hyperlink w:anchor="_Toc2">
              <w:r><w:t>Marked entry</w:t></w:r>
              <w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:tab/></w:r>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> PAGEREF _Toc2 \\h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>5</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>
          </w:p>
          <w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
            <w:hyperlink w:anchor="manual">
              <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Manual link</w:t></w:r>
            </w:hyperlink>
          </w:p>
          <w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
            <w:hyperlink w:anchor="_Toc3">
              <w:r><w:rPr><w:rStyle w:val="Hyperlink-toc"/></w:rPr><w:t>Custom blue entry</w:t></w:r>
              <w:r><w:tab/></w:r>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> PAGEREF _Toc3 \\h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>6</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:hyperlink>
          </w:p>`,
        ),
        "word/styles.xml": `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
  <w:style w:type="paragraph" w:styleId="TOC1"><w:basedOn w:val="Normal"/></w:style>
  <w:style w:type="character" w:styleId="Hyperlink">
    <w:rPr><w:rFonts w:ascii="Arial"/><w:i/><w:color w:val="0000FF"/><w:sz w:val="24"/><w:u w:val="single"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="Hyperlink-toc">
    <w:name w:val="Hyperlink-toc"/><w:rPr><w:color w:val="0000FF"/></w:rPr>
  </w:style>
</w:styles>`,
      }),
    );
    const generated = doc.sections[0].blocks[0];
    const marked = doc.sections[0].blocks[1];
    const manual = doc.sections[0].blocks[2];
    const custom = doc.sections[0].blocks[3];
    if (
      generated.type !== "paragraph" ||
      marked.type !== "paragraph" ||
      manual.type !== "paragraph" ||
      custom.type !== "paragraph"
    ) {
      throw new Error("expected paragraphs");
    }
    const generatedLink = generated.children[0];
    const markedLink = marked.children[0];
    const manualLink = manual.children[0];
    const customLink = custom.children[0];
    if (
      generatedLink.type !== "hyperlink" ||
      markedLink.type !== "hyperlink" ||
      manualLink.type !== "hyperlink" ||
      customLink.type !== "hyperlink"
    ) {
      throw new Error("expected hyperlinks");
    }

    const generatedProps = doc.effectiveRunProps(generated, generatedLink.runs[0].props);
    const tabProps = doc.effectiveRunProps(generated, generatedLink.runs[1].props);
    const pageProps = doc.effectiveRunProps(generated, generatedLink.runs.at(-1)!.props);
    expect(generatedProps).toMatchObject({ font: "Arial", color: "auto", underline: "none" });
    expect(generatedProps.size).toBe(24);
    expect(generatedProps.italic).toBeUndefined();
    expect(tabProps.font).toBe("Calibri");
    expect(tabProps.size).toBeCloseTo((10 * 4) / 3);
    expect(pageProps.font).toBe("Calibri");

    const markedTabProps = doc.effectiveRunProps(marked, markedLink.runs[1].props);
    expect(markedTabProps.size).toBeCloseTo((11 * 4) / 3);

    const manualProps = doc.effectiveRunProps(manual, manualLink.runs[0].props);
    expect(manualProps).toMatchObject({ font: "Arial", size: 16, italic: true });

    const customProps = doc.effectiveRunProps(custom, customLink.runs[0].props);
    const customPageProps = doc.effectiveRunProps(custom, customLink.runs.at(-1)!.props);
    expect(customProps).toMatchObject({ color: "#0000FF", underline: "none" });
    expect(customPageProps).toMatchObject({ color: "auto" });
  });

  it("parses headers and footers", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          p("body") +
            `<w:sectPr>
              <w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rId5"/>
              <w:pgSz w:w="12240" w:h="15840"/>
            </w:sectPr>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>`,
        "word/header1.xml": `<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p("My Header")}</w:hdr>`,
      }),
    );
    expect(doc.headers.size).toBe(1);
    expect(doc.sections[0].props.headerRefs.default).toBe("rId5");
    const hdr = doc.headers.get("rId5")!;
    expect(hdr.blocks.length).toBe(1);
  });

  it("flags a docGrid charsAndLines section without a line-snap pitch", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          p("body") +
            `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
            `<w:docGrid w:type="charsAndLines" w:linePitch="360" w:charSpace="3072"/></w:sectPr>`,
        ),
      }),
    );
    const sp = doc.sections[0].props;
    expect(sp.docGridCharGrid).toBe(true);
    // charsAndLines keeps natural East Asian line pitch (no snap-up to linePitch).
    expect(sp.docGridLinePitch).toBeUndefined();
  });

  it("parses review comments and maps their anchor ranges", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:r><w:t>before </w:t></w:r>
            <w:commentRangeStart w:id="7"/>
            <w:r><w:t>flagged</w:t></w:r>
            <w:r><w:t> words</w:t></w:r>
            <w:commentRangeEnd w:id="7"/>
            <w:r><w:commentReference w:id="7"/></w:r>
            <w:r><w:t> after</w:t></w:r>
          </w:p>` +
            `<w:p>
            <w:r><w:t>point anchor</w:t></w:r>
            <w:r><w:commentReference w:id="8"/></w:r>
          </w:p>`,
        ),
        "word/comments.xml": `<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="7" w:author="Ada" w:initials="A" w:date="2026-06-01T10:00:00Z">
    <w:p><w:r><w:t>First line.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second line.</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="8" w:author="Bob">
    <w:p><w:r><w:t>Point comment.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`,
      }),
    );
    expect(doc.comments.length).toBe(2);
    expect(doc.comments[0]).toMatchObject({ id: "7", author: "Ada", initials: "A" });
    expect(doc.comments[0].text).toBe("First line.\nSecond line.");
    expect(doc.comments[1]).toMatchObject({ id: "8", author: "Bob", text: "Point comment." });

    const anchors = doc.commentAnchors();
    const ranged = anchors.get("7")!;
    expect(ranged.map((t) => t.text)).toEqual(["flagged", " words"]);
    // Point comment (no range) anchors to the nearest preceding w:t.
    expect(anchors.get("8")!.map((t) => t.text)).toEqual(["point anchor"]);
  });

  it("deletes a comment with undo and save round-trip", async () => {
    const { deleteComment } = await import("../src/edit/comments.js");
    const { EditHistory } = await import("../src/edit/history.js");
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:commentRangeStart w:id="7"/>
            <w:r><w:t>flagged</w:t></w:r>
            <w:commentRangeEnd w:id="7"/>
            <w:r><w:commentReference w:id="7"/></w:r>
          </w:p>`,
        ),
        "word/comments.xml": `<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="7" w:author="Ada"><w:p><w:r><w:t>Note.</w:t></w:r></w:p></w:comment>
</w:comments>`,
      }),
    );
    const history = new EditHistory(doc);
    expect(doc.comments.length).toBe(1);

    history.checkpoint();
    expect(deleteComment(doc, "7")).toBe(true);
    expect(doc.comments.length).toBe(0);
    expect(doc.commentAnchors().size).toBe(0);
    // Markers are gone from the document part; text survives.
    const saved = DocxDocument.load(doc.save());
    expect(saved.comments.length).toBe(0);
    expect(saved.pkg.text("word/document.xml")).not.toContain("commentRangeStart");
    expect(saved.pkg.text("word/document.xml")).toContain("flagged");

    // Undo restores both the markers and the comment body.
    expect(history.undo()).toBe(true);
    expect(doc.comments.length).toBe(1);
    expect(doc.commentAnchors().get("7")!.map((t) => t.text)).toEqual(["flagged"]);
  });

  it("replies thread under the parent and round-trip; thread delete cascades", async () => {
    const { replyToComment, deleteComment } = await import("../src/edit/comments.js");
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
            <w:commentRangeStart w:id="0"/>
            <w:r><w:t>flagged</w:t></w:r>
            <w:commentRangeEnd w:id="0"/>
            <w:r><w:commentReference w:id="0"/></w:r>
          </w:p>`,
        ),
        "word/comments.xml": `<?xml version="1.0"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Ada"><w:p><w:r><w:t>Parent note.</w:t></w:r></w:p></w:comment>
</w:comments>`,
      }),
    );
    expect(replyToComment(doc, "0", "I agree.", "Bob", "B")).toBe(true);
    expect(doc.comments.length).toBe(2);
    const reply = doc.comments.find((c) => c.author === "Bob")!;
    expect(reply.parentId).toBe("0");
    expect(reply.text).toBe("I agree.");
    // The reply is anchored to the same text as the parent.
    expect(doc.commentAnchors().get(reply.id)!.map((t) => t.text)).toEqual(["flagged"]);

    // Round-trip: threading survives save/load (via commentsExtended).
    const reloaded = DocxDocument.load(doc.save());
    const rr = reloaded.comments.find((c) => c.author === "Bob")!;
    expect(rr.parentId).toBe("0");
    expect(reloaded.pkg.text("word/commentsExtended.xml")).toContain("paraIdParent");

    // Deleting the parent removes the whole thread and all markers.
    expect(deleteComment(doc, "0")).toBe(true);
    expect(doc.comments.length).toBe(0);
    expect(doc.commentAnchors().size).toBe(0);
    const saved = DocxDocument.load(doc.save());
    expect(saved.pkg.text("word/document.xml")).not.toContain("commentReference");
  });
});

describe("tracked changes", () => {
  const XML = `<w:p>
    <w:r><w:t xml:space="preserve">kept </w:t></w:r>
    <w:ins w:id="1" w:author="A"><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>
    <w:del w:id="2" w:author="A"><w:r><w:delText xml:space="preserve">removed </w:delText></w:r></w:del>
    <w:r><w:t>tail</w:t></w:r>
  </w:p>`;
  const textOf = (doc: DocxDocument): string => {
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    let out = "";
    for (const c of para.children) {
      const runs = c.type === "run" ? [c] : c.runs;
      for (const r of runs) for (const t of r.content) if (t.kind === "text") out += t.text;
    }
    return out;
  };

  it("final view keeps insertions and hides deletions", () => {
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML) }));
    expect(textOf(doc)).toBe("kept added tail");
  });

  it("markup view shows both, styled", () => {
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML) }));
    doc.setRevisionView("markup");
    expect(textOf(doc)).toBe("kept added removed tail");
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    const runs = para.children.filter((c) => c.type === "run");
    const added = runs.find((r) => r.type === "run" && r.content.some((c) => c.kind === "text" && c.text.includes("added")));
    const removed = runs.find((r) => r.type === "run" && r.content.some((c) => c.kind === "text" && c.text.includes("removed")));
    expect(added && added.type === "run" ? added.props.underline : "").toBe("single");
    expect(removed && removed.type === "run" ? removed.props.strike : false).toBe(true);
    // back to final
    doc.setRevisionView("final");
    expect(textOf(doc)).toBe("kept added tail");
  });
});

describe("OMML math", () => {
  const XML = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
    <w:r><w:t xml:space="preserve">Euler: </w:t></w:r>
    <m:oMath>
      <m:sSup><m:e><m:r><m:t>e</m:t></m:r></m:e><m:sup><m:r><m:t>x</m:t></m:r></m:sup></m:sSup>
      <m:r><m:t>=1+</m:t></m:r>
      <m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>
    </m:oMath>
  </w:p>`;

  it("parses equations into a math AST", () => {
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML) }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    const math = para.children.flatMap((c) => (c.type === "run" ? c.content : [])).find((c) => c.kind === "math");
    if (!math || math.kind !== "math") throw new Error("no math content");
    expect(math.nodes[0].t).toBe("sup");
    expect(math.nodes[1]).toEqual({ t: "run", text: "=1+" });
    expect(math.nodes[2].t).toBe("frac");
  });

  it("keeps normal math runs upright", () => {
    const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMath>
        <m:r><m:rPr><m:nor/></m:rPr><m:t>sin</m:t></m:r>
        <m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>cos</m:t></m:r>
        <m:r><m:t>x</m:t></m:r>
      </m:oMath>
    </w:p>`;
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    const math = para.children.flatMap((c) => (c.type === "run" ? c.content : [])).find((c) => c.kind === "math");
    if (!math || math.kind !== "math") throw new Error("no math content");
    expect(math.nodes).toEqual([
      { t: "run", text: "sincos", normal: true },
      { t: "run", text: "x" },
    ]);

    const texts = layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
      .filter((item) => item.kind === "text")
      .map((item) => item.text);
    expect(texts).toContain("sincos");
    expect(texts).toContain("𝑥");
  });

  it("lays math out 2D with Word's measured geometry", () => {
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML) }));
    const result = layoutDocument(doc, { measurer: new ApproxMeasurer() });
    const items = result.pages[0].items;
    const texts = items.filter((i) => i.kind === "text");
    const piece = (t: string) => {
      const it = texts.find((i) => i.kind === "text" && i.text === t);
      if (!it || it.kind !== "text") throw new Error("missing piece " + t);
      return it;
    };
    const base = piece("𝑒");
    const sup = piece("𝑥"); // first 𝑥 = the superscript
    // script raised by 4/11 of the base size, scaled to 8/11
    expect(base.baseline - sup.baseline).toBeCloseTo(base.font.size * (4 / 11), 1);
    expect(sup.font.size).toBeCloseTo(base.font.size * (8 / 11), 2);
    // fraction: numerator above, denominator below, rule between
    const den = piece("2");
    expect(den.baseline - base.baseline).toBeCloseTo(base.font.size * (5.5 / 11), 1);
    const rule = items.find((i) => i.kind === "rect" && i.fill === "#000000" && i.height < 2);
    expect(rule).toBeTruthy();
  });

  it("floors recursively nested math at scriptscript size without changing simple scripts", () => {
    const render = (script: string) => {
      const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:oMath><m:f>
          <m:num><m:r><m:t>N</m:t></m:r></m:num>
          <m:den><m:sSup>
            <m:e><m:r><m:t>B</m:t></m:r></m:e>
            <m:sup>${script}</m:sup>
          </m:sSup></m:den>
        </m:f></m:oMath>
      </w:p>`;
      const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
      return layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
        .filter((item) => item.kind === "text");
    };
    const piece = (items: ReturnType<typeof render>, text: string) => {
      const found = items.find((item) => item.kind === "text" && item.text === text);
      if (found?.kind !== "text") throw new Error(`missing ${text}`);
      return found;
    };

    const simple = render(`<m:r><m:t>S</m:t></m:r>`);
    const nested = render(
      `<m:f><m:num><m:r><m:t>X</m:t></m:r></m:num>` +
        `<m:den><m:r><m:t>Y</m:t></m:r></m:den></m:f>`,
    );
    const simpleBase = piece(simple, "𝐵");
    const simpleScript = piece(simple, "𝑆");
    const nestedNumerator = piece(nested, "𝑋");
    const nestedDenominator = piece(nested, "𝑌");

    // Word computes script sizes from Cambria Math's MATH percents (73% /
    // 60% scriptscript) and FLOORS to a half point (dense p7: 12pt base
    // renders 8.5pt fractions with 7pt t²r² superscripts). At the default
    // 11pt the fraction part is 8pt (11x0.73 = 8.03) and anything nested
    // deeper sits on the scriptscript floor, 6.5pt (11x0.60 = 6.6).
    const halfPt = (px: number) => Math.floor(px * 0.75 * 2 + 1e-6) / 2 / 0.75;
    const scriptscript = halfPt((44 / 3) * 0.6);
    expect(simpleBase.font.size).toBeCloseTo(halfPt((44 / 3) * 0.73), 5);
    expect(simpleScript.font.size).toBeCloseTo(scriptscript, 5);
    // A fraction inside that script is already in scriptscript style. Its
    // children stay at the same floor instead of shrinking again.
    expect(nestedNumerator.font.size).toBeCloseTo(scriptscript, 5);
    expect(nestedDenominator.font.size).toBeCloseTo(scriptscript, 5);
  });

  it("spreads display integral limits without changing inline limits", () => {
    const integral =
      `<m:nary><m:naryPr><m:limLoc m:val="subSup"/></m:naryPr>` +
      `<m:sub><m:r><m:t>0</m:t></m:r></m:sub>` +
      `<m:sup><m:r><m:t>1</m:t></m:r></m:sup>` +
      `<m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>`;
    const pieces = (display: boolean) => {
      const equation = display
        ? `<m:oMathPara><m:oMath>${integral}</m:oMath></m:oMathPara>`
        : `<m:oMath>${integral}</m:oMath>`;
      const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${equation}</w:p>`;
      const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
      const texts = layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
        .filter((item) => item.kind === "text");
      const piece = (text: string) => {
        const item = texts.find((candidate) => candidate.kind === "text" && candidate.text === text);
        if (item?.kind !== "text") throw new Error(`missing ${text}`);
        return item;
      };
      return { integral: piece("∫"), upper: piece("1"), lower: piece("0") };
    };

    const inline = pieces(false);
    const display = pieces(true);
    const inlineUpperGap = inline.integral.baseline - inline.upper.baseline;
    const inlineLowerGap = inline.lower.baseline - inline.integral.baseline;
    const displayUpperGap = display.integral.baseline - display.upper.baseline;
    const displayLowerGap = display.lower.baseline - display.integral.baseline;

    // Dense p7 Word control: display limits extend 5.36pt farther upward and
    // 7.37pt farther downward than the current, already-accurate inline stack.
    expect(inlineUpperGap).toBeCloseTo(inline.integral.font.size * (7.25 / 11), 3);
    expect(inlineLowerGap).toBeCloseTo(inline.integral.font.size * (4 / 11), 3);
    expect(displayUpperGap - inlineUpperGap).toBeCloseTo(
      inline.integral.font.size * (5.359 / 12),
      3,
    );
    expect(displayLowerGap - inlineLowerGap).toBeCloseTo(
      inline.integral.font.size * (7.369 / 12),
      3,
    );
  });

  it("marks m:oMathPara as a display equation and honors noBar", () => {
    const XML_DISPLAY = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMathPara><m:oMath>
        <m:f><m:fPr><m:type m:val="noBar"/></m:fPr>
          <m:num><m:r><m:t>n</m:t></m:r></m:num><m:den><m:r><m:t>k</m:t></m:r></m:den></m:f>
      </m:oMath></m:oMathPara></w:p>`;
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML_DISPLAY) }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    const math = para.children.flatMap((c) => (c.type === "run" ? c.content : [])).find((c) => c.kind === "math");
    if (!math || math.kind !== "math") throw new Error("no math content");
    expect(math.display).toBe(true);
    const frac = math.nodes[0];
    if (frac.t !== "frac") throw new Error("expected frac");
    expect(frac.bar).toBe(false);
  });

  it("renders a linear fraction inline while keeping a default fraction stacked", () => {
    const render = (type = "") => {
      const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:oMath><m:f>${type}<m:num><m:r><m:t>1</m:t></m:r></m:num>` +
        `<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>
      </w:p>`;
      const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
      const para = doc.sections[0].blocks[0];
      if (para.type !== "paragraph") throw new Error();
      const math = para.children.flatMap((c) => (c.type === "run" ? c.content : []))
        .find((content) => content.kind === "math");
      if (!math || math.kind !== "math") throw new Error("no math content");
      return {
        math,
        items: layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items,
      };
    };

    const linear = render(`<m:fPr><m:type m:val="lin"/></m:fPr>`);
    expect(linear.math.nodes).toEqual([
      { t: "run", text: "1" },
      { t: "run", text: "/", normal: true },
      { t: "run", text: "2" },
    ]);
    const linearNumbers = linear.items.filter(
      (item) => item.kind === "text" && (item.text === "1" || item.text === "2"),
    );
    expect(linearNumbers[0]?.kind).toBe("text");
    expect(linearNumbers[1]?.kind).toBe("text");
    if (linearNumbers[0]?.kind !== "text" || linearNumbers[1]?.kind !== "text") return;
    expect(linearNumbers[0].baseline).toBeCloseTo(linearNumbers[1].baseline, 3);

    const stacked = render();
    expect(stacked.math.nodes[0]?.t).toBe("frac");
    const stackedRule = stacked.items.find(
      (item) => item.kind === "rect" && item.fill === "#000000" && item.height < 2,
    );
    expect(stackedRule).toBeDefined();
  });

  it("adds text leading to tall inline math under double spacing", () => {
    const render = (equation: string, multiple: 1 | 2) => {
      const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:pPr><w:spacing w:after="0" w:line="${multiple * 240}" w:lineRule="auto"/></w:pPr>
        <m:oMath>${equation}</m:oMath><w:r><w:t> equation</w:t></w:r>
      </w:p><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
        <w:r><w:t>NEXT</w:t></w:r></w:p>`;
      const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
      const next = layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
        .find((item) => item.kind === "text" && item.text === "NEXT");
      if (next?.kind !== "text") throw new Error("next paragraph missing");
      return next.lineTop;
    };
    const simple = `<m:r><m:t>x</m:t></m:r>`;
    const inner = `<m:f><m:num><m:r><m:t>1</m:t></m:r></m:num>` +
      `<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>`;
    const tall = `<m:f><m:num>${inner}</m:num>` +
      `<m:den><m:r><m:t>3</m:t></m:r></m:den></m:f>`;

    const simpleLead = render(simple, 2) - render(simple, 1);
    const tallLead = render(tall, 2) - render(tall, 1);
    expect(tallLead).toBeCloseTo(simpleLead, 3);
  });

  it("preserves explicit line breaks inside OMML runs", () => {
    const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMath>
        <m:r><m:t>A</m:t></m:r>
        <m:r><w:br/></m:r>
        <m:r><m:t>B</m:t></m:r>
      </m:oMath>
    </w:p>`;
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error();
    const run = para.children[0];
    if (run.type !== "run") throw new Error();
    expect(run.content.map((content) => content.kind)).toEqual(["math", "break", "math"]);

    const texts = layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
      .filter((item) => item.kind === "text");
    const a = texts.find((item) => item.kind === "text" && item.text === "𝐴");
    const b = texts.find((item) => item.kind === "text" && item.text === "𝐵");
    expect(a?.kind).toBe("text");
    expect(b?.kind).toBe("text");
    if (a?.kind !== "text" || b?.kind !== "text") return;
    expect(b.lineTop).toBeGreaterThan(a.lineTop);
  });

  it("wraps display math at an exposed operator but keeps nested math atomic", () => {
    const a = "A".repeat(36);
    const b = "B".repeat(36);
    const render = (equation: string) => {
      const xml = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:oMathPara><m:oMath>${equation}</m:oMath></m:oMathPara>
      </w:p>`;
      const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(xml) }));
      return layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0].items
        .filter((item) => item.kind === "text");
    };
    const pieces = (items: ReturnType<typeof render>) => {
      const left = items.find((item) => item.kind === "text" && item.text.includes("𝐴"));
      const plus = items.find((item) => item.kind === "text" && item.text === "+");
      const right = items.find((item) => item.kind === "text" && item.text.includes("𝐵"));
      if (left?.kind !== "text" || plus?.kind !== "text" || right?.kind !== "text") {
        throw new Error("missing equation pieces");
      }
      return { left, plus, right };
    };

    const exposed = pieces(render(
      `<m:d><m:e><m:r><m:t>${a}</m:t></m:r><m:r><m:t>+</m:t></m:r><m:r><m:t>${b}</m:t></m:r></m:e></m:d>`,
    ));
    expect(exposed.right.lineTop).toBeGreaterThan(exposed.left.lineTop);
    expect(exposed.plus.lineTop).toBe(exposed.right.lineTop);

    const nested = pieces(render(
      `<m:f><m:num><m:r><m:t>${a}</m:t></m:r><m:r><m:t>+</m:t></m:r><m:r><m:t>${b}</m:t></m:r></m:num>` +
        `<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>`,
    ));
    expect(nested.right.lineTop).toBe(nested.left.lineTop);
  });

  it("display fractions use full-size num/den and center the equation", () => {
    const XML_DISPLAY = `<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMathPara><m:oMath>
        <m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>
      </m:oMath></m:oMathPara></w:p>`;
    const doc = DocxDocument.load(makeDocx({ "word/document.xml": wrapDocument(XML_DISPLAY) }));
    const result = layoutDocument(doc, { measurer: new ApproxMeasurer() });
    const texts = result.pages[0].items.filter((i) => i.kind === "text");
    const numX = texts.find((i) => i.kind === "text" && i.text === "𝑥");
    const denN = texts.find((i) => i.kind === "text" && i.text === "2");
    if (!numX || numX.kind !== "text" || !denN || denN.kind !== "text") throw new Error("missing pieces");
    // Full base size (not the 8/11 inline-fraction script scale).
    expect(numX.font.size).toBeCloseTo(denN.font.size, 5);
    expect(numX.font.size).toBeGreaterThan(14); // ~11pt in px
    // Centered on the content column: left edge well past the left margin.
    expect(numX.x).toBeGreaterThan(150);
  });
});

describe("SmartArt cached drawing", () => {
  const DGM_DRAWING = `<w:p><w:r><w:drawing>
    <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <wp:extent cx="5905500" cy="5076825"/>
      <wp:effectExtent l="38100" t="38100" r="57150" b="0"/>
      <wp:docPr id="100" name="Diagram 100"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
          <dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="rId61" r:lo="rId62" r:qs="rId63" r:cs="rId64"/>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing></w:r></w:p>`;

  const DATA1 = `<?xml version="1.0"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst/><dgm:cxnLst/><dgm:bg/><dgm:whole/>
  <dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">
    <dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId65"/>
  </a:ext></dgm:extLst>
</dgm:dataModel>`;

  // A pill (round2SameRect, blue fill, centered white 11pt text), an
  // underline (a:prstGeom line) and a plain text label - the three shape
  // species of the phase23 "tab list" SmartArt.
  const DRAWING1 = `<?xml version="1.0"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree>
  <dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>
  <dsp:sp><dsp:spPr>
    <a:xfrm><a:off x="0" y="223136"/><a:ext cx="5905500" cy="0"/></a:xfrm>
    <a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:noFill/>
    <a:ln w="12700"><a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill></a:ln>
  </dsp:spPr></dsp:sp>
  <dsp:sp><dsp:spPr>
    <a:xfrm><a:off x="0" y="3361"/><a:ext cx="1535430" cy="219775"/></a:xfrm>
    <a:prstGeom prst="round2SameRect"><a:avLst><a:gd name="adj1" fmla="val 16670"/><a:gd name="adj2" fmla="val 0"/></a:avLst></a:prstGeom>
    <a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill>
    <a:ln w="12700"><a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill></a:ln>
  </dsp:spPr>
  <dsp:txBody>
    <a:bodyPr lIns="20955" tIns="20955" rIns="20955" bIns="20955" anchor="ctr"/><a:lstStyle/>
    <a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr>
      <a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:sysClr val="window" lastClr="FFFFFF"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>Week/Day</a:t></a:r>
    </a:p>
  </dsp:txBody>
  <dsp:txXfrm><a:off x="10730" y="14091"/><a:ext cx="1513970" cy="209045"/></dsp:txXfrm>
  </dsp:sp>
</dsp:spTree></dsp:drawing>`;

  const RELS = `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId61" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="diagrams/data1.xml"/>
  <Relationship Id="rId65" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="diagrams/drawing1.xml"/>
</Relationships>`;

  it("resolves the dsp drawing part via the data part's dataModelExt and renders its shapes", () => {
    const doc = DocxDocument.load(makeDocx({
      "word/document.xml": wrapDocument(DGM_DRAWING),
      "word/_rels/document.xml.rels": RELS,
      "word/diagrams/data1.xml": DATA1,
      "word/diagrams/drawing1.xml": DRAWING1,
    }));
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const drawing = run.content[0];
    if (drawing.kind !== "drawing") throw new Error("expected drawing, got " + drawing.kind);

    // Extent + effectExtent (l=38100 t=38100 r=57150 -> 4px/4px/6px @96dpi).
    expect(drawing.width).toBeCloseTo(5905500 / 9525 + 4 + 6, 1);
    expect(drawing.height).toBeCloseTo(5076825 / 9525 + 4, 1);

    // The blue divider line, shifted right/down by the effectExtent origin.
    expect(drawing.lines).toHaveLength(1);
    expect(drawing.lines[0]).toMatchObject({ color: "#5b9bd5" });
    expect(drawing.lines[0].x1).toBeCloseTo(4, 1);
    expect(drawing.lines[0].y1).toBeCloseTo(4 + 223136 / 9525, 1);

    // The pill: a filled round2SameRect path with rounded TOP corners only.
    expect(drawing.paths).toHaveLength(1);
    const pill = drawing.paths![0];
    expect(pill.fill).toBe("#5b9bd5");
    expect(pill.width).toBeCloseTo(1535430 / 9525, 1);
    const r = Math.round(Math.min(1535430, 219775) * 0.1667 * 100) / 100;
    expect(pill.d).toContain(`A ${r} ${r}`);

    // The pill's text: white 11pt Calibri, centered, box from dsp:txXfrm.
    expect(drawing.texts).toHaveLength(1);
    const ts = drawing.texts![0];
    expect(ts.textAnchor).toBe("middle");
    expect(ts.x).toBeCloseTo(4 + 10730 / 9525, 1);
    expect(ts.width).toBeCloseTo(1513970 / 9525, 1);
    const tpara = ts.blocks[0];
    if (tpara.type !== "paragraph") throw new Error("expected paragraph");
    expect(tpara.props.alignment).toBe("center");
    expect(tpara.props.lineSpacing).toMatchObject({ rule: "auto", value: 0.9 });
    const trun = tpara.children[0];
    if (trun.type !== "run") throw new Error("expected run");
    expect(trun.props).toMatchObject({ font: "Calibri", color: "#ffffff" });
    expect(trun.props.size).toBeCloseTo(11 * (4 / 3), 3);
    expect(trun.content[0]).toMatchObject({ kind: "text", text: "Week/Day" });

    // End to end: the pill text reaches the page.
    const result = layoutDocument(doc, { measurer: new ApproxMeasurer() });
    const text = result.pages[0].items.find((i) => i.kind === "text" && i.text.includes("Week/Day"));
    expect(text).toBeDefined();
  });
});

describe("phase23 fidelity rules", () => {
  it("tints theme-colored borders (themeTint) instead of using the raw accent", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:pPr><w:pBdr>
             <w:top w:val="single" w:sz="24" w:space="0" w:color="DBE5F1" w:themeColor="accent1" w:themeTint="33"/>
           </w:pBdr></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>`,
        ),
        "word/theme/theme1.xml": `<?xml version="1.0"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements><a:clrScheme name="Test">
    <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
    <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
    <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
    <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
    <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
    <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
    <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
    <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
    <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
    <a:accent6><a:srgbClr val="F79646"/></a:accent6>
    <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
    <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
  </a:clrScheme></a:themeElements>
</a:theme>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const pp = doc.effectiveParaProps(para);
    // accent1 #4F81BD at tint 0x33 -> a light wash (~#dce6f2), not the raw accent.
    expect(pp.borders?.top?.color).toBe("#dce6f2");
  });

  it("merges tab stops down the style chain and honors w:val=clear", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:pPr><w:pStyle w:val="Footer"/><w:tabs>
             <w:tab w:val="clear" w:pos="4680"/>
             <w:tab w:val="center" w:pos="5670"/>
           </w:tabs></w:pPr><w:r><w:t>text</w:t><w:tab/><w:tab/><w:t>61</w:t></w:r></w:p>`,
        ),
        "word/styles.xml": `<?xml version="1.0"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/>
    <w:pPr><w:tabs>
      <w:tab w:val="center" w:pos="4680"/>
      <w:tab w:val="right" w:pos="9360"/>
    </w:tabs></w:pPr>
  </w:style>
</w:styles>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const tabs = doc.effectiveParaProps(para).tabs!;
    const live = tabs.filter((t) => !t.clear);
    // The style's right stop SURVIVES the paragraph's clear-of-4680:
    // Word merges tab lists, it never replaces them wholesale.
    expect(live.map((t) => [Math.round(t.pos), t.align])).toEqual([
      [378, "center"],
      [624, "right"],
    ]);
    // The cleared position is dropped from the live set.
    expect(live.some((t) => Math.round(t.pos) === 312)).toBe(false);
  });

  it("renders HYPERLINK complex-field results with the result runs' own formatting", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
             <w:r><w:rPr><w:i/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
             <w:r><w:rPr><w:i/></w:rPr><w:instrText xml:space="preserve"> HYPERLINK "https://example.com/" </w:instrText></w:r>
             <w:r><w:rPr><w:i/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
             <w:r><w:rPr><w:i w:val="0"/><w:color w:val="0000FF"/></w:rPr><w:t>Blue upright link</w:t></w:r>
             <w:r><w:fldChar w:fldCharType="end"/></w:r>
           </w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    // The result runs are a hyperlink child's, with the field's URL.
    const link = para.children.find((c) => c.type === "hyperlink");
    if (!link || link.type !== "hyperlink") throw new Error("expected hyperlink");
    expect(link.href).toBe("https://example.com/");
    const runs = para.children.flatMap((c) => (c.type === "run" ? [c] : c.runs));
    // No opaque field content is emitted - the result run itself renders.
    const fieldContents = runs.flatMap((r) => r.content).filter((c) => c.kind === "field");
    expect(fieldContents).toEqual([]);
    const textRun = link.runs.find((r) => r.content.some((c) => c.kind === "text" && c.text === "Blue upright link"));
    if (!textRun) throw new Error("expected result run");
    expect(textRun.props.color).toBe("#0000FF");
    expect(textRun.props.italic).toBe(false);
  });

  it("keeps computed fields (PAGE) as field content", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p>
             <w:r><w:fldChar w:fldCharType="begin"/></w:r>
             <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
             <w:r><w:fldChar w:fldCharType="separate"/></w:r>
             <w:r><w:t>99</w:t></w:r>
             <w:r><w:fldChar w:fldCharType="end"/></w:r>
           </w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const contents = para.children.flatMap((c) => (c.type === "run" ? c.content : []));
    expect(contents.some((c) => c.kind === "field" && /PAGE/.test(c.instruction))).toBe(true);
    expect(contents.some((c) => c.kind === "text" && c.text === "99")).toBe(false);
  });

  it("parses an anchored oval textbox with its geometry, text-rect insets and clipping", () => {
    // Oval 37 from phase23 p12: white ellipse, black 0.75pt stroke, noAutofit.
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:drawing>
            <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0" allowOverlap="1">
              <wp:positionH relativeFrom="column"><wp:posOffset>876300</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="paragraph"><wp:posOffset>123190</wp:posOffset></wp:positionV>
              <wp:extent cx="1343025" cy="590550"/><wp:wrapNone/>
              <wp:docPr id="37" name="Oval 37"/>
              <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                  <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    <wps:spPr>
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="1343025" cy="590550"/></a:xfrm>
                      <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
                      <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
                      <a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
                    </wps:spPr>
                    <wps:txbx><w:txbxContent>
                      <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Was 0</w:t></w:r></w:p>
                    </w:txbxContent></wps:txbx>
                    <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"><a:noAutofit/></wps:bodyPr>
                  </wps:wsp>
                </a:graphicData>
              </a:graphic>
            </wp:anchor>
          </w:drawing></w:r></w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const anchor = run.content.find((c) => c.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "textbox") throw new Error("expected textbox anchor");
    const shape = anchor.shape;
    // Real ellipse outline (arc commands), white fill + black stroke.
    expect(shape.geom?.paths[0]?.d).toContain("A");
    expect(shape.geom?.paths[0]?.fill?.toLowerCase()).toBe("#ffffff");
    expect(shape.fill?.toLowerCase()).toBe("#ffffff");
    expect(shape.stroke?.color).toBe("#000000");
    // Insets = bodyPr insets + the ellipse's inscribed text rectangle
    // (0.146447 x each dimension) - the wrap that puts "B" alone on line 2.
    const w = 1343025 / 9525;
    const h = 590550 / 9525;
    expect(shape.insets!.l).toBeCloseTo(9.6 + 0.146447 * w, 2);
    expect(shape.insets!.t).toBeCloseTo(4.8 + 0.146447 * h, 2);
    // noAutofit: lines past the shape bottom are hidden, whole-line.
    expect(shape.clipText).toBe(true);
  });
});

describe("header-owned VML textbox stories", () => {
  const documentXml = wrapDocument(
    `<w:p><w:r><w:t>Body survives</w:t></w:r></w:p>` +
      `<w:sectPr><w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rIdH"/>` +
      `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`,
  );
  const relationships = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>` +
    `</Relationships>`;
  const headerXml = `<?xml version="1.0"?>
    <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml">
      <w:p><w:r><w:pict><v:shape id="GutterNumbers" style="position:absolute;margin-left:-47.15pt;margin-top:0;width:36pt;height:669.6pt;mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin" filled="f" stroked="f">
        <v:textbox inset="0,0,0,0"><w:txbxContent>
          <w:p><w:r><w:t>1</w:t></w:r></w:p><w:p><w:r><w:t>2</w:t></w:r></w:p>
        </w:txbxContent></v:textbox>
      </v:shape></w:pict></w:r></w:p>
    </w:hdr>`;
  const load = () => DocxDocument.load(makeDocx({
    "word/document.xml": documentXml,
    "word/_rels/document.xml.rels": relationships,
    "word/header1.xml": headerXml,
  }));

  it("retains the source shape and emits a transparent object hit plus tagged story text", () => {
    const doc = load();
    const header = doc.headers.get("rIdH");
    const paragraph = header?.blocks[0];
    if (!paragraph || paragraph.type !== "paragraph") throw new Error("header paragraph missing");
    const run = paragraph.children[0];
    if (run.type !== "run") throw new Error("header run missing");
    const anchor = run.content.find((content) => content.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "textbox") throw new Error("textbox missing");
    expect(anchor.shape.srcDrawing?.attrs.id).toBe("GutterNumbers");

    const page = layoutDocument(doc, { measurer: new ApproxMeasurer() }).pages[0];
    const hit = page.items.find(
      (item) => item.kind === "drawingHit" && item.src === anchor.shape.srcDrawing,
    );
    expect(hit).toMatchObject({ kind: "drawingHit", textboxStory: true });
    const story = page.items.filter(
      (item) => item.kind === "text" && item.textboxStory === anchor.shape.srcDrawing,
    );
    expect(story.map((item) => item.kind === "text" ? item.text : "").join(""))
      .toContain("12");
  });

  it("saves edited story text in the same header-owned VML shape", () => {
    const doc = load();
    const header = doc.headers.get("rIdH");
    const paragraph = header?.blocks[0];
    if (!paragraph || paragraph.type !== "paragraph") throw new Error("header paragraph missing");
    const run = paragraph.children[0];
    if (run.type !== "run") throw new Error("header run missing");
    const anchor = run.content.find((content) => content.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "textbox") throw new Error("textbox missing");
    const storyParagraph = anchor.shape.blocks[0];
    if (storyParagraph.type !== "paragraph") throw new Error("story paragraph missing");
    const storyRun = storyParagraph.children[0];
    if (storyRun.type !== "run") throw new Error("story run missing");
    const text = storyRun.content.find((content) => content.kind === "text")?.srcT;
    if (!text) throw new Error("story text missing");
    text.text = "ONE";

    const reopened = DocxDocument.load(doc.save());
    const saved = reopened.pkg.text("word/header1.xml");
    expect(saved).toContain('id="GutterNumbers"');
    expect(saved).toContain("margin-left:-47.15pt");
    expect(saved).toContain("<w:t>ONE</w:t>");
    expect(reopened.pkg.text("word/document.xml")).toContain("Body survives");
  });
});

describe("VML picture watermark", () => {
  const headerXml = (imagedataAttrs: string) => `<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:v="urn:schemas-microsoft-com:vml"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict>
    <v:shape id="PictureWatermark1" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:300pt;height:300pt;z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin">
      <v:imagedata r:id="rIdWm" ${imagedataAttrs}/>
    </v:shape>
  </w:pict></w:r><w:r><w:t>Header text</w:t></w:r></w:p>
</w:hdr>`;
  const load = (imagedataAttrs: string) =>
    DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          p("body") +
            `<w:sectPr>
              <w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rId5"/>
              <w:pgSz w:w="12240" w:h="15840"/>
            </w:sectPr>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>`,
        "word/header1.xml": headerXml(imagedataAttrs),
        "word/_rels/header1.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdWm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/watermark.png"/>
</Relationships>`,
      }),
    );
  const watermarkShape = (doc: DocxDocument) => {
    const hdr = doc.headers.get("rId5")!;
    const para = hdr.blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const anchor = run.content.find((c) => c.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "image") throw new Error("expected image anchor");
    return anchor.shape;
  };

  it("floats a position:absolute header picture (no height in header flow), page-centered behind text", () => {
    // Word's picture watermark: the VML shape takes NO space in the header
    // paragraph — it must parse as an anchor, not an inline image, or the
    // 300pt picture inflates the header and spawns extra pages.
    const shape = watermarkShape(load('o:title="watermark"'));
    expect(shape).toMatchObject({
      type: "image",
      part: "word/media/watermark.png",
      width: 400,
      height: 400,
      hRel: "margin",
      vRel: "margin",
      hAlign: "center",
      vAlign: "center",
      wrap: "none",
      behind: true, // negative z-index: painted under the body text
    });
    expect(shape.washout).toBeUndefined(); // no gain/blacklevel: full strength
  });

  it("parses washout gain/blacklevel as 1/65536 'f' fractions", () => {
    // Word's washout preset writes gain="19661f" blacklevel="22938f"
    // (fractions of 65536): gain 0.3, blacklevel 0.35. The renderer maps
    // out = in*gain + 255*(blacklevel*(1+gain) + (1-gain)/2), measured from
    // the probe2-picture-watermark Word PDF (32->215, 74->227, 135->246).
    const shape = watermarkShape(load('gain="19661f" blacklevel="22938f"'));
    expect(shape.washout!.gain).toBeCloseTo(0.3, 3);
    expect(shape.washout!.blacklevel).toBeCloseTo(0.35, 3);
  });

  it("keeps non-absolute VML pictures inline", () => {
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:pict><v:shape style="width:170pt;height:25pt"><v:imagedata r:id="rId8"/></v:shape></w:pict></w:r></w:p>`,
        ),
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/inline.png"/>
</Relationships>`,
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    expect(run.content[0]).toMatchObject({ kind: "image", part: "word/media/inline.png" });
  });

  it("parses WordArt v:fill opacity in 'f' fraction form and keeps its rotation", () => {
    // probe2-picture-watermark header3: rotation:-40 (not the -45 default),
    // <v:fill opacity="40000f"/> = 40000/65536 = 0.6104.
    const doc = DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:pict>
            <v:shape type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:420pt;height:180pt;rotation:-40;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" fillcolor="#c0c0c0" stroked="f">
              <v:fill opacity="40000f"/>
              <v:textpath style="font-family:&quot;Calibri&quot;" string="CONFIDENTIAL"/>
            </v:shape>
          </w:pict></w:r></w:p>`,
        ),
      }),
    );
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const anchor = run.content.find((c) => c.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "wordart") throw new Error("expected wordart anchor");
    expect(anchor.shape.opacity).toBeCloseTo(40000 / 65536, 4);
    expect(anchor.shape.rotation).toBe(-40);
    expect(anchor.shape.behind).toBe(true);
  });

  const wordArtFromShapetype = (shapetypePath: string, textpathStyle: string) =>
    DocxDocument.load(
      makeDocx({
        "word/document.xml": wrapDocument(
          `<w:p><w:r><w:pict>
            <v:shapetype id="_x0000_t136" o:spt="136" path="${shapetypePath}"></v:shapetype>
            <v:shape type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:420pt;height:180pt;rotation:-40;z-index:-251657216;mso-position-horizontal:center;mso-position-vertical:center" fillcolor="#c0c0c0" stroked="f">
              <v:fill opacity="40000f"/>
              <v:textpath style="${textpathStyle}" string="CONFIDENTIAL"/>
            </v:shape>
          </w:pict></w:r></w:p>`,
        ),
      }),
    );
  const wordArtShape = (doc: DocxDocument) => {
    const para = doc.sections[0].blocks[0];
    if (para.type !== "paragraph") throw new Error("expected paragraph");
    const run = para.children[0];
    if (run.type !== "run") throw new Error("expected run");
    const anchor = run.content.find((c) => c.kind === "anchor");
    if (!anchor || anchor.kind !== "anchor" || anchor.shape.type !== "wordart") throw new Error("expected wordart anchor");
    return anchor.shape;
  };

  it("marks a malformed shapetype guide path noFit (Word draws nominal font-size, near-invisible)", () => {
    // probe2-picture-watermark header3 shapetype: path="m@7,l@8,m@5,21600l@6,21600e"
    // — the top guide line's y-coords are missing (",l"/",m" instead of ",0l").
    // Word can't compute the fitshape scale, so it renders CONFIDENTIAL at its
    // literal 1pt size (a faint mark) rather than a box-filling watermark.
    const shape = wordArtShape(
      wordArtFromShapetype("m@7,l@8,m@5,21600l@6,21600e", 'font-family:Calibri;font-size:1pt'),
    );
    expect(shape.noFit).toBe(true);
    expect(shape.fontSize).toBeCloseTo((1 * 4) / 3, 3); // 1pt -> px
  });

  it("keeps a well-formed shapetype guide path fitted (box-filling watermark)", () => {
    // parity2-watermark shapetype: path="m@7,0l@8,0m@5,21600l@6,21600e" — every
    // coordinate present, so Word fits the text to the shape box. noFit stays off.
    const shape = wordArtShape(
      wordArtFromShapetype("m@7,0l@8,0m@5,21600l@6,21600e", 'font-family:Calibri;font-size:1pt'),
    );
    expect(shape.noFit).toBeUndefined();
    expect(shape.fontSize).toBeUndefined();
  });
});
