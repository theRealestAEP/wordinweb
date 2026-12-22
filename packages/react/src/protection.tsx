import { useEffect, useReducer, useState } from "react";
import type { DocxEditor, EditAction, EditBlockReason } from "@wordinweb/core";
import type { DocxViewApi } from "./index.js";

/**
 * Document protection in the view: the gate on the view API's own mutations,
 * and Word's message bar for a protected document.
 *
 * The editor refuses typing, deletes and its other gestures itself. The view
 * API applies toolbar commands (formatting, comments, inserts) without the
 * editor, so each of them asks the editor first.
 */

/** How each mutating view-API method is checked. "style" asks about the
 * style it is given; "session" refuses only while the whole session is
 * read-only (Mark as Final, password to modify), as Word's undo does. Every
 * method not listed only reads. */
const GATES: Partial<Record<keyof DocxViewApi, EditAction | "style" | "session">> = {
  // Comments
  addComment: "comment",
  resolveComment: "comment",
  editComment: "comment",
  // Tracked changes
  acceptRevisionAtCaret: "review",
  rejectRevisionAtCaret: "review",
  acceptAllRevisions: "review",
  rejectAllRevisions: "review",
  // Styles
  setParagraphStyle: "style",
  setCharacterStyle: "style",
  // Undo
  undo: "session",
  redo: "session",
  // Formatting
  applyFormat: "formatting",
  applyCopiedFormatting: "formatting",
  clearFormatting: "formatting",
  setAlignment: "formatting",
  adjustIndent: "formatting",
  setParagraphSpacing: "formatting",
  setParagraphDivider: "formatting",
  setTabStops: "formatting",
  setParagraphBorders: "formatting",
  setDropCap: "formatting",
  toggleList: "formatting",
  setNumberingLevel: "formatting",
  applyNumberingPreset: "formatting",
  setNumberingRestart: "formatting",
  createStyle: "formatting",
  modifyStyle: "formatting",
  deleteStyle: "formatting",
  setTableBorders: "formatting",
  setTableStyle: "formatting",
  setTableLook: "formatting",
  setTableWidth: "formatting",
  setTableColumnWidth: "formatting",
  setTableLayout: "formatting",
  setTableCellMargins: "formatting",
  setTableHeaderRows: "formatting",
  setSelectedSmartArtTextFormat: "formatting",
  setPageLayout: "formatting",
  setLineNumbering: "formatting",
  setHyphenation: "formatting",
  setPageNumberFormat: "formatting",
  setFootnoteOptions: "formatting",
  setEndnoteOptions: "formatting",
  setDifferentFirstPage: "formatting",
  setOddEvenHeaders: "formatting",
  setCitationStyle: "formatting",
  // Content
  addFootnote: "content",
  addEndnote: "content",
  insertPageNumber: "content",
  insertField: "content",
  insertDateTime: "content",
  addBookmark: "content",
  insertCrossReference: "content",
  insertCrossRefToTarget: "content",
  insertCaption: "content",
  updateFields: "content",
  insertToc: "content",
  refreshTocs: "content",
  createCitationSource: "content",
  editCitationSource: "content",
  deleteCitationSource: "content",
  insertCitation: "content",
  insertBibliography: "content",
  createBuildingBlock: "content",
  insertBuildingBlock: "content",
  deleteBuildingBlock: "content",
  addIndexEntry: "content",
  insertIndex: "content",
  insertEquation: "content",
  insertSymbol: "content",
  insertShape: "content",
  insertWordArt: "content",
  insertChart: "content",
  updateSelectedChart: "content",
  insertSmartArt: "content",
  updateSelectedSmartArt: "content",
  insertModel3D: "content",
  insertOnlineVideo: "content",
  insertEmbeddedObject: "content",
  arrangeObject: "content",
  runSelectedObjectCommand: "content",
  insertTable: "content",
  tableOp: "content",
  sortTableRows: "content",
  convertTextToTable: "content",
  convertTableToText: "content",
  insertTableFormula: "content",
  insertImage: "content",
  insertScreenshot: "content",
  setLink: "content",
  changeCase: "content",
  replaceCurrent: "content",
  replaceAll: "content",
  insertWatermark: "content",
  insertPictureWatermark: "content",
  removeWatermark: "content",
  insertBreak: "content",
  insertBlankPage: "content",
  insertCoverPage: "content",
  openHeaderFooter: "content",
  insertPageNumberPosition: "content",
  removePageNumbers: "content",
  insertHeaderFooterPreset: "content",
};

/** What a refused method returns, where false does not fit its type. */
const REFUSED: Partial<Record<keyof DocxViewApi, unknown>> = {
  acceptAllRevisions: 0,
  rejectAllRevisions: 0,
  replaceCurrent: 0,
  replaceAll: { total: 0, byStory: {} },
  insertImage: Promise.resolve("no-caret"),
  insertPictureWatermark: Promise.resolve("no-caret"),
  insertScreenshot: Promise.resolve("no-caret"),
  insertModel3D: Promise.resolve(false),
  insertOnlineVideo: Promise.resolve(false),
  insertEmbeddedObject: Promise.resolve(false),
};

const SESSION_REASONS: readonly EditBlockReason[] = ["markedAsFinal", "writeProtection"];

/** Why the editor refuses `action` now, as guardEdits checks it. */
export function refusal(editor: DocxEditor, action: EditAction | "session"): EditBlockReason | null {
  if (action !== "session") return editor.editBlockReason(action);
  const reason = editor.editBlockReason("content");
  return reason && SESSION_REASONS.includes(reason) ? reason : null;
}

/** Wrap each mutating method of `api` so that it does nothing, and calls
 * `onBlocked`, when protection refuses it. */
export function guardEdits(api: DocxViewApi, editor: DocxEditor, onBlocked: (reason: EditBlockReason) => void): void {
  const methods = api as unknown as Record<string, (...args: unknown[]) => unknown>;
  for (const [name, gate] of Object.entries(GATES)) {
    const method = methods[name];
    methods[name] = (...args: unknown[]) => {
      const reason = gate === "style" ? editor.styleBlockReason(args[0] as string | null) : refusal(editor, gate);
      if (reason === null) return method(...args);
      onBlocked(reason);
      return name in REFUSED ? REFUSED[name as keyof DocxViewApi] : false;
    };
  }
}

/** The message Word shows for a refused edit. */
export function blockedMessage(reason: EditBlockReason): string {
  if (reason === "markedAsFinal") return "This document is marked as final. Choose Edit Anyway to change it.";
  if (reason === "writeProtection") return "This document is read-only.";
  if (reason === "lockedStyle") return "This style is locked.";
  return "This modification is not allowed because the selection is locked.";
}

const RESTRICTION_TEXT = {
  none: "You can only change the document as its protection allows.",
  readOnly: "You can only view this document, except in the shaded regions.",
  comments: "You can only insert comments in this document, except in the shaded regions.",
  trackedChanges: "All changes you make are tracked.",
  forms: "You can only fill in forms in this document.",
} as const;

const bar: React.CSSProperties = {
  display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap",
  padding: "6px 10px", background: "#fff4ce", borderBottom: "1px solid #e6d28a",
  font: "13px system-ui, sans-serif", color: "#3b3b3b",
};
const button: React.CSSProperties = {
  font: "inherit", padding: "3px 10px", borderRadius: 4, border: "1px solid #b9a75a", background: "#fff", cursor: "pointer",
};
const input: React.CSSProperties = { font: "inherit", padding: "2px 6px", width: 150 };

/**
 * Word's message bar for a protected document: Mark as Final with Edit
 * Anyway, the password to modify, the read-only recommendation, and the
 * Restrict Editing state with Stop Protection. `blocked` is the message of
 * the last refused edit.
 */
export function ProtectionBar({ api, blocked }: { api: DocxViewApi; blocked: string | null }) {
  const [, refresh] = useReducer((n: number) => n + 1, 0);
  const [password, setPassword] = useState("");
  const [wrong, setWrong] = useState(false);
  const [askStop, setAskStop] = useState(false);
  const [answered, setAnswered] = useState(false);
  useEffect(() => {
    document.addEventListener("dxw-selection", refresh);
    return () => document.removeEventListener("dxw-selection", refresh);
  }, []);

  const reason = api.editBlockReason();
  const session = reason === "markedAsFinal" || reason === "writeProtection" ? reason : null;
  const write = api.writeProtection();
  const protection = api.documentProtection();
  const passwordField = (label: string, submit: () => void) => (
    <form
      style={{ display: "contents" }}
      onSubmit={(event) => {
        event.preventDefault();
        submit();
      }}
    >
      <input
        type="password"
        aria-label={label}
        placeholder={label}
        autoComplete="current-password"
        value={password}
        onChange={(event) => {
          setPassword(event.target.value);
          setWrong(false);
        }}
        style={input}
      />
      <button type="submit" style={button}>OK</button>
      {wrong && <span style={{ color: "#b00020" }}>The password is incorrect.</span>}
    </form>
  );
  const tryPassword = (check: (password: string) => boolean) => {
    if (check(password)) {
      setPassword("");
      setAskStop(false);
    } else setWrong(true);
    refresh();
  };

  let content: React.ReactNode = null;
  if (session === "markedAsFinal") {
    content = (
      <>
        <strong>MARKED AS FINAL</strong>
        <span>An author has marked this document as final to discourage editing.</span>
        {/* As in Word, Edit Anyway takes the Marked as Final status off. */}
        <button type="button" style={button} onClick={() => { api.setMarkedAsFinal(false); refresh(); }}>Edit Anyway</button>
      </>
    );
  } else if (session === "writeProtection" && write?.hasPassword) {
    content = (
      <>
        <strong>READ-ONLY</strong>
        <span>Enter the password to modify this document, or keep it read-only.</span>
        {passwordField("Password to modify", () => tryPassword((pw) => api.liftReadOnly(pw)))}
      </>
    );
  } else if (session === "writeProtection") {
    content = (
      <>
        <strong>READ-ONLY</strong>
        <span>You opened this document read-only.</span>
        <button type="button" style={button} onClick={() => { api.liftReadOnly(); refresh(); }}>Edit Anyway</button>
      </>
    );
  } else if (write?.recommended && !answered) {
    content = (
      <>
        <strong>READ-ONLY RECOMMENDED</strong>
        <span>The author would like you to open this document as read-only, unless you need to make changes.</span>
        <button type="button" style={button} onClick={() => { api.openReadOnly(); setAnswered(true); }}>Open Read-Only</button>
        <button type="button" style={button} onClick={() => setAnswered(true)}>Edit</button>
      </>
    );
  } else if (protection?.enforced) {
    content = (
      <>
        <strong>RESTRICTED EDITING</strong>
        <span>{RESTRICTION_TEXT[protection.edit]}</span>
        {protection.formattingRestricted && <span>Formatting is limited.</span>}
        {askStop
          ? passwordField("Password", () => tryPassword((pw) => api.unprotectDocument(pw)))
          : (
            <button
              type="button"
              style={button}
              onClick={() => {
                if (protection.hasPassword) setAskStop(true);
                else api.unprotectDocument();
                refresh();
              }}
            >
              Stop Protection
            </button>
          )}
      </>
    );
  }
  if (!content && !blocked) return null;
  return (
    <div data-dxw-protection-bar="" role="status" style={bar}>
      {content}
      {blocked && <span style={{ marginLeft: "auto", color: "#8a5a00" }}>{blocked}</span>}
    </div>
  );
}
