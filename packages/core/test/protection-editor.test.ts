// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { DocxDocument } from "../src/docx.js";
import { DocxEditor, type EditorHost, type EditorIntent } from "../src/edit/editor.js";
import { EditHistory } from "../src/edit/history.js";
import { applyRegisteredOperation, validateRegisteredOperation } from "../src/edit/registry.js";
import { collectRevisions } from "../src/edit/suggest.js";
import { protectionBlockReason } from "../src/edit/protection.js";
import { Paragraph } from "../src/model.js";
import { XmlElement, localName, serializeXml } from "../src/xml.js";
import { makeDocx, p, wrapDocument, W_NS } from "./helpers.js";

/** Enforcement of document protection in the editor, as Word applies it. */

const RELS =
  `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  `<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
  `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`;

const STYLES =
  `<?xml version="1.0"?><w:styles ${W_NS}>` +
  `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
  `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>` +
  `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:locked/></w:style>` +
  `</w:styles>`;

function load(body: string, settings = "", extra: Record<string, string> = {}): DocxDocument {
  return DocxDocument.load(
    makeDocx({
      "word/document.xml": wrapDocument(body),
      "word/settings.xml": `<?xml version="1.0"?><w:settings ${W_NS}>${settings}</w:settings>`,
      "word/styles.xml": STYLES,
      "word/_rels/document.xml.rels": RELS,
      ...extra,
    }),
  );
}

type Internals = {
  caret: { t: XmlElement; run: unknown; offset: number } | null;
  splitParagraph(): void;
  deleteContents(direction?: -1 | 1): void;
  insertSeparatorAtCaret(separator: "br" | "tab"): void;
};

function open(doc: DocxDocument) {
  const intents: EditorIntent[] = [];
  const history = new EditHistory(doc);
  const host: EditorHost = {
    doc,
    container: document.createElement("div"),
    getHandle: () => null,
    rerender: () => {},
    history,
    onIntent: (intent) => intents.push(intent),
    onLocalHistory: () => {},
  };
  const editor = new DocxEditor(host);
  const internals = editor as unknown as Internals;
  /** Put the caret in the w:t whose text is `text`. */
  const caretIn = (text: string, offset = 0) => {
    const t = texts(doc).find((el) => el.text === text);
    if (!t) throw new Error(`no w:t "${text}"`);
    internals.caret = { t, run: {}, offset };
  };
  return { editor, internals, intents, history, caretIn };
}

function texts(doc: DocxDocument): XmlElement[] {
  const found: XmlElement[] = [];
  const walk = (el: XmlElement) => {
    for (const c of el.children) {
      if (localName(c.name) === "t") found.push(c);
      walk(c);
    }
  };
  walk(doc.docRoot);
  return found;
}

const bodyXml = (doc: DocxDocument) => serializeXml(doc.docRoot);
const enforce = (edit: string, more = "") => `<w:documentProtection w:edit="${edit}" ${more} w:enforcement="1"/>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** Every text gesture the editor owns, at the current caret. */
function tryEveryTextEdit(editor: DocxEditor, internals: Internals): void {
  editor.insertText("X");
  internals.deleteContents(-1);
  internals.deleteContents(1);
  internals.splitParagraph();
  internals.insertSeparatorAtCaret("tab");
}

describe("an unprotected document", () => {
  it("edits as before and reports no block", () => {
    const { editor, caretIn, intents } = open(load(p("hello")));
    enableIds(editor);
    caretIn("hello", 5);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.canEdit("formatting")).toBe(true);
    expect(editor.insertText("!")).toBe(true);
    expect(intents.map((i) => i.kind)).toEqual(["insertText"]);
    expect(editor.editableRanges()).toEqual([]);
  });
});

/** Turn stable ids on, so an allowed edit emits its collaboration intent. */
function enableIds(editor: DocxEditor): void {
  (editor as unknown as { host: EditorHost }).host.doc.enableStableIds();
}

describe("read-only protection (w:edit=\"readOnly\")", () => {
  it("refuses every edit with no undo step and no intent", () => {
    const doc = load(p("hello"), enforce("readOnly"));
    const { editor, internals, intents, history, caretIn } = open(doc);
    enableIds(editor);
    const before = bodyXml(doc);
    caretIn("hello", 2);
    expect(editor.editBlockReason()).toBe("readOnly");
    expect(editor.editBlockReason("formatting")).toBe("readOnly");
    expect(editor.editBlockReason("comment")).toBe("readOnly");
    expect(editor.editBlockReason("review")).toBe("readOnly");
    expect(editor.insertText("X")).toBe(false);
    tryEveryTextEdit(editor, internals);
    expect(bodyXml(doc)).toBe(before);
    expect(intents).toEqual([]);
    expect(history.canUndo).toBe(false);
  });

  it("allows edits inside a permission range open to everyone, and nowhere else", () => {
    const doc = load(
      `<w:p>${run("locked ")}<w:permStart w:id="7" w:edGrp="everyone"/>${run("open")}<w:permEnd w:id="7"/>${run(" tail")}</w:p>`,
      enforce("readOnly"),
    );
    const { editor, internals, intents, caretIn } = open(doc);
    enableIds(editor);
    caretIn("open", 4);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.insertText("!")).toBe(true);
    expect(texts(doc).map((t) => t.text)).toContain("open!");
    expect(intents.map((i) => i.kind)).toEqual(["insertText"]);
    expect(editor.editableRanges().map((r) => [r.t.text, r.start, r.end])).toEqual([["open!", 0, 5]]);
    // Accept and Reject stay off even inside the range.
    expect(editor.editBlockReason("review")).toBe("readOnly");

    const before = bodyXml(doc);
    for (const text of ["locked ", " tail"]) {
      caretIn(text, 1);
      expect(editor.editBlockReason()).toBe("readOnly");
      tryEveryTextEdit(editor, internals);
    }
    expect(bodyXml(doc)).toBe(before);
    expect(intents).toHaveLength(1);
  });

  it("shades the rendered text of the editable ranges, and keeps a highlight", () => {
    const doc = load(
      `<w:p>${run("locked ")}<w:permStart w:id="7" w:edGrp="everyone"/>${run("open")}${run("marked")}<w:permEnd w:id="7"/></w:p>`,
      enforce("readOnly"),
    );
    const spans = texts(doc).map((t) => ({ el: document.createElement("span"), item: { src: { t } } }));
    spans[2].el.style.backgroundColor = "yellow";
    const host = {
      doc,
      container: document.createElement("div"),
      getHandle: () => ({ bindings: spans }),
      rerender: () => {},
    } as unknown as EditorHost;
    const editor = new DocxEditor(host);
    const shade = () => (editor as unknown as { shadeEditableRanges(): void }).shadeEditableRanges();
    shade();
    expect(spans.map((s) => s.el.style.backgroundColor)).toEqual(["", "var(--dxw-editable-range, #fff2ab)", "yellow"]);
    editor.unprotectDocument();
    expect(spans.map((s) => s.el.style.backgroundColor)).toEqual(["", "", "yellow"]);
  });

  it("opens a w:ed range to the named user only", () => {
    const doc = load(
      `<w:p><w:permStart w:id="1" w:ed="alex@example.com"/>${run("mine")}<w:permEnd w:id="1"/>${run(" rest")}</w:p>`,
      enforce("readOnly"),
    );
    const { editor, caretIn } = open(doc);
    caretIn("mine", 0);
    expect(editor.editBlockReason()).toBe("readOnly");
    editor.setSuggesting(false, "Sam");
    expect(editor.editBlockReason()).toBe("readOnly");
    expect(editor.editableRanges()).toEqual([]);
    editor.setSuggesting(false, "Alex@Example.com");
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.editableRanges().map((r) => r.t.text)).toEqual(["mine"]);
  });

  it("does not join an editable paragraph to a protected neighbour", () => {
    const doc = load(
      p("locked") +
        `<w:p><w:permStart w:id="1" w:edGrp="everyone"/>${run("open")}</w:p>` +
        `<w:p>${run("also open")}<w:permEnd w:id="1"/></w:p>` +
        p("end"),
      enforce("readOnly"),
    );
    const { internals, caretIn, history } = open(doc);
    const before = bodyXml(doc);
    caretIn("open", 0);
    internals.deleteContents(-1); // would merge into "locked"
    caretIn("also open", 9);
    internals.deleteContents(1); // would pull "end" up
    expect(bodyXml(doc)).toBe(before);
    expect(history.canUndo).toBe(false);
    internals.deleteContents(-1); // inside the range: deletes "n"
    caretIn("also ope", 0);
    internals.deleteContents(-1); // both paragraphs are in the range
    expect(doc.sections[0].blocks).toHaveLength(3);
  });
});

describe("comments-only protection (w:edit=\"comments\")", () => {
  it("allows comments and refuses content, formatting and review", () => {
    const doc = load(
      `<w:p>${run("locked ")}<w:permStart w:id="1" w:edGrp="everyone"/>${run("open")}<w:permEnd w:id="1"/></w:p>`,
      enforce("comments"),
    );
    const { editor, internals, intents, caretIn } = open(doc);
    const before = bodyXml(doc);
    caretIn("locked ", 3);
    expect(editor.editBlockReason("comment")).toBeNull();
    expect(editor.editBlockReason()).toBe("comments");
    expect(editor.editBlockReason("formatting")).toBe("comments");
    expect(editor.editBlockReason("review")).toBe("comments");
    tryEveryTextEdit(editor, internals);
    expect(bodyXml(doc)).toBe(before);
    expect(intents).toEqual([]);
    caretIn("open", 0);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.insertText("re")).toBe(true);
  });
});

describe("tracked-changes protection (w:edit=\"trackedChanges\")", () => {
  it("forces suggesting on and blocks accept and reject", () => {
    const doc = load(p("hello"), enforce("trackedChanges"));
    const { editor, caretIn, intents } = open(doc);
    expect(editor.isSuggesting()).toBe(true);
    editor.setSuggesting(false, "Alex");
    expect(editor.isSuggesting()).toBe(true);
    expect(editor.suggestionMeta()?.author).toBe("Alex");

    caretIn("hello", 5);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.editBlockReason("comment")).toBeNull();
    expect(editor.insertText("!")).toBe(true);
    const revisions = collectRevisions(doc);
    expect(revisions.map((r) => r.kind)).toEqual(["insertion"]);

    intents.length = 0;
    expect(editor.editBlockReason("review")).toBe("trackedChanges");
    expect(editor.acceptRevisionRef(revisions[0])).toBe(false);
    expect(editor.rejectRevisionRef(revisions[0])).toBe(false);
    expect(editor.acceptAllRevisions()).toBe(0);
    expect(editor.rejectAllRevisions()).toBe(0);
    expect(collectRevisions(doc)).toHaveLength(1);
    expect(intents).toEqual([]);

    // Protection stopped: the choice is the user's again.
    expect(editor.unprotectDocument()).toBe(true);
    expect(editor.isSuggesting()).toBe(false);
    expect(editor.acceptAllRevisions()).toBe(1);
  });
});

describe("forms protection (w:edit=\"forms\")", () => {
  const formText =
    `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:enabled/><w:textInput/></w:ffData></w:fldChar></w:r>` +
    `<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
    run("field") + `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const body =
    `<w:p>${run("label ")}${formText}${run(" after")}</w:p>` +
    `<w:p>${run("name: ")}<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>${run("control")}</w:sdtContent></w:sdt></w:p>` +
    `<w:p><w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>${run("fixed")}</w:sdtContent></w:sdt></w:p>` +
    `<w:p><w:pPr><w:sectPr/></w:pPr>${run("section one")}</w:p>` +
    `<w:p><w:pPr><w:sectPr><w:formProt w:val="0"/></w:sectPr></w:pPr>${run("free text")}</w:p>` +
    p("section three") +
    `<w:sectPr/>`;

  it("allows only form fields, content controls and unprotected sections", () => {
    const doc = load(body, enforce("forms"));
    const { editor, internals, intents, caretIn } = open(doc);
    const before = bodyXml(doc);
    // A section without w:formProt is protected (§17.6.6).
    for (const text of ["label ", " after", "name: ", "fixed", "section one", "section three"]) {
      caretIn(text, 1);
      expect(editor.editBlockReason(), text).toBe("forms");
      expect(editor.editBlockReason("comment"), text).toBe("forms");
      tryEveryTextEdit(editor, internals);
    }
    expect(bodyXml(doc)).toBe(before);
    expect(intents).toEqual([]);

    for (const text of ["field", "control", "free text"]) {
      caretIn(text, 1);
      expect(editor.editBlockReason(), text).toBeNull();
      expect(editor.insertText("+")).toBe(true);
    }
    expect(texts(doc).map((t) => t.text)).toEqual(
      expect.arrayContaining(["f+ield", "c+ontrol", "f+ree text"]),
    );
    caretIn("f+ree text", 0);
    expect(editor.editBlockReason("comment")).toBeNull();
    caretIn("c+ontrol", 0);
    expect(editor.editBlockReason("comment")).toBe("forms");
    expect(editor.editBlockReason("review")).toBe("forms");
  });

  it("lets a legacy check box be ticked, through the run its glyph hangs on", () => {
    const checkBox =
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const doc = load(`<w:p>${checkBox}${run(" agree")}</w:p>`, enforce("forms"));
    const paragraph = doc.sections[0].blocks[0] as Paragraph;
    const runs = paragraph.children.flatMap((c) => (c.type === "run" ? [c] : c.runs));
    const glyph = runs.find((r) => r.content.some((c) => c.kind === "field" && c.checkbox));
    expect(glyph?.src).toBeTruthy();
    expect(protectionBlockReason(doc, "", "content", [glyph!.src!])).toBeNull();
    expect(protectionBlockReason(doc, "", "content", [texts(doc).find((t) => t.text === " agree")!])).toBe("forms");
  });

  it("does not restrict a document whose forms protection is not enforced", () => {
    const doc = load(body, `<w:documentProtection w:edit="forms" w:enforcement="0"/>`);
    const { editor, caretIn } = open(doc);
    caretIn("label ", 1);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.insertText("x")).toBe(true);
  });
});

describe("formatting restrictions (w:formatting=\"1\")", () => {
  it("refuses direct formatting and locked styles, and allows content", () => {
    const doc = load(p("hello"), enforce("none", `w:formatting="1"`));
    const { editor, caretIn } = open(doc);
    caretIn("hello", 5);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.editBlockReason("formatting")).toBe("formatting");
    expect(editor.editBlockReason("review")).toBeNull();
    expect(editor.styleBlockReason("Heading1")).toBeNull();
    expect(editor.styleBlockReason(null)).toBeNull();
    expect(editor.styleBlockReason("Heading2")).toBe("lockedStyle");
    expect(editor.insertText("!")).toBe(true);
  });

  it("leaves a locked style usable when the restriction is not enforced", () => {
    const doc = load(p("hello"), `<w:documentProtection w:formatting="1" w:enforcement="0"/>`);
    const { editor, caretIn } = open(doc);
    caretIn("hello", 0);
    expect(editor.editBlockReason("formatting")).toBeNull();
    expect(editor.styleBlockReason("Heading2")).toBeNull();
  });

  it("names the place first when the document is also read-only", () => {
    const doc = load(p("hello"), enforce("readOnly", `w:formatting="1"`));
    const { editor, caretIn } = open(doc);
    caretIn("hello", 0);
    expect(editor.editBlockReason("formatting")).toBe("readOnly");
    expect(editor.styleBlockReason("Heading1")).toBe("readOnly");
  });
});

describe("read-only sessions", () => {
  it("opens a marked-as-final document read-only until Edit Anyway, and keeps the mark", () => {
    const doc = load(p("hello"));
    doc.setMarkedAsFinal(true);
    const { editor, internals, intents, history, caretIn } = open(doc);
    const before = bodyXml(doc);
    caretIn("hello", 5);
    for (const action of ["content", "formatting", "comment", "review"] as const) {
      expect(editor.editBlockReason(action)).toBe("markedAsFinal");
    }
    tryEveryTextEdit(editor, internals);
    expect(bodyXml(doc)).toBe(before);
    expect(intents).toEqual([]);
    expect(history.canUndo).toBe(false);

    expect(editor.liftReadOnly()).toBe(true);
    expect(editor.editBlockReason()).toBeNull();
    expect(editor.insertText("!")).toBe(true);
    expect(doc.markedAsFinal()).toBe(true);
    expect(DocxDocument.load(doc.save()).markedAsFinal()).toBe(true);
  });

  it("marking as final in the editor locks the session at once and tells collaborators", () => {
    const doc = load(p("hello"));
    const { editor, intents, caretIn } = open(doc);
    caretIn("hello", 5);
    editor.setMarkedAsFinal(true);
    editor.setMarkedAsFinal(true);
    expect(intents).toEqual([{ kind: "setMarkedAsFinal", final: true }]);
    expect(editor.editBlockReason()).toBe("markedAsFinal");
    expect(editor.insertText("!")).toBe(false);
    editor.setMarkedAsFinal(false);
    expect(editor.editBlockReason()).toBeNull();
  });

  it("opens a document with a password to modify read-only until the password is given", () => {
    const doc = load(p("hello"));
    doc.setWriteProtection({ recommended: false, password: "Example" });
    const { editor, caretIn } = open(doc);
    caretIn("hello", 5);
    expect(editor.editBlockReason()).toBe("writeProtection");
    expect(editor.insertText("!")).toBe(false);
    expect(editor.liftReadOnly()).toBe(false);
    expect(editor.liftReadOnly("example")).toBe(false);
    expect(editor.editBlockReason()).toBe("writeProtection");
    expect(editor.liftReadOnly("Example")).toBe(true);
    expect(editor.insertText("!")).toBe(true);
    expect(doc.writeProtection()).toEqual({ hasPassword: true, recommended: false });
  });

  it("only recommends read-only without a password, and honours the user's yes", () => {
    const doc = load(p("hello"), `<w:writeProtection w:recommended="1"/>`);
    const { editor, caretIn } = open(doc);
    caretIn("hello", 5);
    expect(editor.editBlockReason()).toBeNull();
    editor.openReadOnly();
    expect(editor.editBlockReason()).toBe("writeProtection");
    expect(editor.liftReadOnly()).toBe(true);
    expect(editor.editBlockReason()).toBeNull();
  });

  it("keeps the user who sets the password editing", () => {
    const doc = load(p("hello"));
    const { editor, caretIn } = open(doc);
    caretIn("hello", 5);
    editor.setWriteProtection({ recommended: true, password: "Example" });
    expect(editor.editBlockReason()).toBeNull();
  });
});

describe("protection changes made in the editor", () => {
  it("travel as a setProtection operation that carries the hash, never the password", () => {
    const doc = load(p("hello"));
    const { editor, intents, caretIn } = open(doc);
    caretIn("hello", 5);
    editor.protectDocument({ edit: "readOnly", password: "Example" });
    expect(intents).toHaveLength(1);
    const body = intents[0] as Extract<EditorIntent, { kind: "setProtection" }>;
    expect(body.kind).toBe("setProtection");
    expect(body.element).toBe("documentProtection");
    expect(Object.keys(body.attrs!)).toEqual([
      "edit", "enforcement", "cryptProviderType", "cryptAlgorithmClass", "cryptAlgorithmType",
      "cryptAlgorithmSid", "cryptSpinCount", "hash", "salt",
    ]);
    expect(JSON.stringify(body)).not.toContain("Example");
    expect(validateRegisteredOperation(body)).toBeNull();
    expect(editor.insertText("!")).toBe(false);

    // A collaborator applies the operation and is protected the same way.
    const peer = load(p("hello"));
    const target = { el: peer.docRoot, t: null, run: null, cellParagraph: null, drawing: null };
    expect(applyRegisteredOperation(peer, target, body)).toBe(true);
    expect(applyRegisteredOperation(peer, target, body)).toBe(false);
    expect(peer.documentProtection()).toEqual(doc.documentProtection());
    const peerEditor = open(peer);
    peerEditor.caretIn("hello", 0);
    expect(peerEditor.editor.insertText("!")).toBe(false);
    expect(peer.unprotectDocument("Example")).toBe(true);

    // A wrong password changes nothing and sends nothing.
    intents.length = 0;
    expect(editor.unprotectDocument("wrong")).toBe(false);
    expect(intents).toEqual([]);
    expect(editor.unprotectDocument("Example")).toBe(true);
    expect(intents).toEqual([
      { kind: "setProtection", element: "documentProtection", attrs: { edit: "readOnly", enforcement: "0" } },
    ]);
    expect(editor.insertText("!")).toBe(true);
  });

  it("rejects a malformed setProtection payload", () => {
    const bad = (payload: object) => validateRegisteredOperation({ kind: "setProtection", ...payload } as never);
    expect(bad({ element: "zoom", attrs: null })).toContain("bad element");
    expect(bad({ element: "writeProtection", attrs: { edit: "readOnly" } })).toContain("bad attribute");
    expect(bad({ element: "documentProtection", attrs: { edit: 1 } })).toContain("bad attribute value");
    expect(bad({ element: "documentProtection", attrs: null })).toBeNull();
    expect(validateRegisteredOperation({ kind: "setMarkedAsFinal", final: "yes" } as never)).toContain("bad final");
  });

  it("cannot be undone: the undo history ends where protection starts", () => {
    const doc = load(p("hello"));
    const { editor, history, caretIn } = open(doc);
    caretIn("hello", 5);
    editor.insertText("!");
    expect(history.canUndo).toBe(true);
    editor.protectDocument({ edit: "trackedChanges" });
    expect(history.canUndo).toBe(false);
    expect(editor.isSuggesting()).toBe(true);
    caretIn("hello!", 6);
    editor.insertText("?");
    editor.applyHistory("undo");
    expect(collectRevisions(doc)).toHaveLength(0);
    expect(doc.documentProtection()?.enforced).toBe(true);
    editor.applyHistory("undo");
    expect(doc.documentProtection()?.enforced).toBe(true);
    expect(texts(doc).map((t) => t.text).join("")).toBe("hello!");
  });
});
