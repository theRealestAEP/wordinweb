import { DocxDocument } from "../docx.js";
import { readWordDate } from "../word-date.js";
import { Run, type Block, type RunContent } from "../model.js";
import { XmlElement, attr, cloneXml, localName, serializeXml } from "../xml.js";
import { checkboxStateElement, toggleCheckbox } from "../checkbox.js";
import { DrawingBinding, GripBinding, ImageBinding, RenderHandle, TextBinding } from "../render/dom.js";
import { TextItem } from "../layout/types.js";
import { selectionToSegments } from "./selection.js";
import { runWireLength, wireOffsetOf, wireOffsetOfSeparator, type EncodedCaret } from "./ids.js";
import { EditHistory } from "./history.js";
import { advanceCell, applyTableOp, isLastCellOfTable, cellRangeBetween, moveDrawingTo, moveTableTo, resizeDrawing, resizeTableColumn, resizeTableRow, setTableTextWrapping } from "./tables.js";
import { pxToTwips } from "../units.js";
import { listLevelAt, listTypeAt, setListLevel, setListType } from "./lists.js";
import { insertBreakAt } from "./sections.js";
import { isApplePlatform, matchShortcut, type EditorCommand, type HostCommand } from "./shortcuts.js";
import { documentOperationBody, operationBody, type RegisteredOperationBody } from "./registry.js";
import {
  permittedElements,
  protectionBlockReason,
  styleBlockReason,
  type EditAction,
  type EditBlockReason,
} from "./protection.js";
import type { EditRestriction, ProtectionElement } from "../docx.js";
import { deleteMath, isLinearSafe, linearizeMath, mathLinearOf, moveMath, parseMathLinear, setMathLinear } from "./math.js";
import {
  drawingFillColor,
  drawingLineStyle,
  drawingWordArtText,
  insertInkAt,
  isDrawingLine,
  isDrawingWordArt,
  setDrawingFill,
  setDrawingLineStyle,
  setDrawingTextFit,
  setDrawingWordArtText,
  type DrawingTool,
} from "./drawings.js";
import { ensureParagraphAfterTerminalBlock, exactLineHeightAt, firstTextOf, insertImageAt, lastTextOf, mergeParagraphBackward, paragraphOf, siblingParagraph, topLevelBlockOf } from "./blocks.js";
import { applyRunFormat, SelectionSegment, selectionTextLogical } from "./commands.js";
import {
  adjustFloatingPosition,
  drawingRotation,
  imageAltText,
  imageCrop,
  isFloatingDrawing,
  replaceImageBlip,
  setDrawingOrder,
  setDrawingRotation,
  setFloatingPagePosition,
  setFloatingPosition,
  setImageAltText,
  setImageCrop,
  setImageWrap,
  type ImageCrop,
} from "./images.js";
import { deleteWatermark, headerWatermarks, removeWatermark, setWordArtOpacity, setWordArtRotation, setWordArtText, wordArtOpacity, wordArtRotation, wordArtText } from "./watermark.js";
import { requestColorDialog, requestLineStyleDialog, requestNumberPairDialog, requestTextInputDialog } from "./dialog.js";
import { setModel3DRotation, type Model3DRotation } from "./objects.js";
import {
  setSmartArtFill,
  setSmartArtNodeText,
  setSmartArtTextFormat,
  smartArtFillColor,
  smartArtTextFormat,
  type SmartArtTextFormat,
} from "./smartart.js";

export type ObjectArrangeAction =
  | "alignLeft"
  | "alignCenter"
  | "alignRight"
  | "alignTop"
  | "alignMiddle"
  | "alignBottom"
  | "rotateLeft"
  | "rotateRight"
  | "bringToFront"
  | "sendToBack";

export type SelectedObjectKind = "shape" | "line" | "smartArt" | "chart" | "image" | "model3d";

export type SelectedObjectCommand =
  | "altText"
  | "editText"
  | "fill"
  | "outline"
  | "lineStyle"
  | "rotate"
  | "size"
  | "position"
  | "crop"
  | "wrapInline"
  | "wrapSquare"
  | "wrapTopAndBottom"
  | "wrapFront"
  | "wrapBehind"
  | "autofitNone"
  | "autofitResizeShape"
  | "autofitShrinkText"
  | "bringForward"
  | "sendBackward"
  | "reset3d"
  | "delete";

/** What the selection is, as far as the object-command surface is concerned. */
export interface SelectedObjectContext {
  kind: SelectedObjectKind;
  canEditText: boolean;
  smartArtNodeSelected?: boolean;
  smartArtNodeIndex?: number;
  /** Anchored (wp:anchor) vs inline — inline objects have no z-order, so
   * the arrange commands are only offered when floating. */
  floating?: boolean;
}

/** Every selected-object command, in the order the contextual tab shows them.
 * The capability matrix iterates this, so a new command is covered the moment
 * it joins the union. */
export const SELECTED_OBJECT_COMMANDS: readonly SelectedObjectCommand[] = [
  "editText",
  "fill",
  "outline",
  "lineStyle",
  "altText",
  "wrapInline",
  "wrapSquare",
  "wrapTopAndBottom",
  "wrapFront",
  "wrapBehind",
  "autofitNone",
  "autofitResizeShape",
  "autofitShrinkText",
  "size",
  "position",
  "crop",
  "rotate",
  "bringForward",
  "sendBackward",
  "reset3d",
  "delete",
];

/**
 * Which commands the UI OFFERS for a selected object — the single source of
 * truth shared by the contextual Shape Format tab, the Layout ribbon's Rotate
 * menu, and the capability-matrix test. Keeping one function means an offered
 * control can never drift away from what the tests audit (the SmartArt
 * "Rotate" button that silently no-op'd on graphic frames was exactly that
 * drift). Pure: no DOM, no document.
 *
 * `arrange` mirrors the host's "arrange" toolbar feature flag; when it is off
 * the stacking-order commands are not offered.
 */
export function availableObjectCommands(
  context: SelectedObjectContext,
  options: { arrange?: boolean } = {},
): SelectedObjectCommand[] {
  const { kind, canEditText } = context;
  const arrange = options.arrange ?? true;
  const commands: SelectedObjectCommand[] = [];
  if (canEditText) commands.push("editText");
  if (kind === "shape" || kind === "smartArt") commands.push("fill");
  if (kind === "shape") commands.push("outline");
  if (kind === "line") commands.push("lineStyle");
  if (kind === "image" || kind === "model3d") commands.push("altText");
  commands.push("wrapInline", "wrapSquare", "wrapTopAndBottom", "wrapFront", "wrapBehind");
  // bodyPr autofit is a property of a SHAPE's text body. Word offers it for
  // every shape, whether or not one holds text yet; a picture, chart, SmartArt
  // frame or connector has no text body to write it into.
  if (kind === "shape") commands.push("autofitNone", "autofitResizeShape", "autofitShrinkText");
  commands.push("size", "position");
  // Cropping selects part of a BITMAP. A shape, line, chart or SmartArt frame
  // has no bitmap behind it, and a 3D model is re-projected rather than
  // clipped, so none of them carry an a:srcRect to write.
  if (kind === "image") commands.push("crop");
  // Rotation only exists for shape-geometry objects; SmartArt/chart graphic
  // frames have no rotatable xfrm, so rotate is not offered for them.
  if (kind === "shape" || kind === "line" || kind === "image" || kind === "model3d") commands.push("rotate");
  // Inline objects have no z-order (setDrawingOrder needs a wp:anchor):
  // Word greys the arrange controls for them; we withhold them (matrix
  // finding — they were offered-but-dead for every inline default insert).
  if (arrange && context.floating !== false) commands.push("bringForward", "sendBackward");
  if (kind === "model3d") commands.push("reset3d");
  commands.push("delete");
  return commands;
}
import { graphemeStep } from "./grapheme.js";
import { EditProvenance, defaultProvenance } from "./provenance.js";
import { applyDeleteSeparator, applyInsertText, applySplitParagraph, applyDeleteRange, applyInsertSeparator, MutationCtx } from "./mutations.js";
import { invalidateParagraphSignature } from "../layout/inline.js";
import { resolveParagraphStyleChain } from "../parse/styles.js";
import {
  clipboardBlocksHtml,
  htmlClipboardBlocks,
  inlinePasteSpans,
  selectionClipboardBlocks,
  type InlinePasteSpan,
} from "./clipboard.js";
import {
  insertSuggestedText,
  deleteSuggestedRange,
  markParagraphGlyph,
  paragraphGlyphRevision,
  revisionForText,
  acceptRevision,
  rejectRevision,
  collectRevisions,
  acceptAllRevisions,
  rejectAllRevisions,
  RevisionMeta,
  RevisionKind,
  RevisionRef,
} from "./suggest.js";

/**
 * What the accept/reject card calls each kind of tracked change, and the ink
 * it wears. Insertion green and deletion red match the markup renderer, which
 * underlines and strikes those. A FORMATTING change has no ink there — the
 * renderer paints it as the new formatting, the way Word does — so its card
 * takes the editor's accent rather than claim text was added or removed, and
 * names WHAT was reformatted, which is the only clue the reviewer gets.
 */
const REVISION_LABEL: Record<RevisionKind, { text: string; ink: string }> = {
  insertion: { text: "Suggested insertion", ink: "#188038" },
  markInsertion: { text: "Suggested paragraph split", ink: "#188038" },
  deletion: { text: "Suggested deletion", ink: "#D93025" },
  markDeletion: { text: "Suggested paragraph merge", ink: "#D93025" },
  rowInsertion: { text: "Suggested row insertion", ink: "#188038" },
  rowDeletion: { text: "Suggested row deletion", ink: "#D93025" },
  runFormat: { text: "Suggested text formatting", ink: "#1a73e8" },
  paragraphFormat: { text: "Suggested paragraph formatting", ink: "#1a73e8" },
  tableFormat: { text: "Suggested table formatting", ink: "#1a73e8" },
  rowFormat: { text: "Suggested row formatting", ink: "#1a73e8" },
  cellFormat: { text: "Suggested cell formatting", ink: "#1a73e8" },
  sectionFormat: { text: "Suggested page setup", ink: "#1a73e8" },
};

function drawingCursor(kind: "pen" | "highlighter" | "eraser" | "lasso"): string {
  const svg = {
    pen: '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20"><path d="M3 17l3-1 10-10-2-2L4 14z" fill="white" stroke="black"/><path d="M12.5 5.5l2 2" stroke="black"/></svg>',
    highlighter: '<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22"><path d="M3 17l5 2 11-11-5-5z" fill="#F9D949" stroke="#6b5b00"/><path d="M2 20h14" stroke="#F9D949" stroke-width="3"/></svg>',
    eraser: '<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22"><path d="M4 14l8-9 6 6-6 7H7z" fill="#f5b7c7" stroke="#4b5563"/><path d="M10 18h9" stroke="#4b5563"/></svg>',
    lasso: '<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22"><ellipse cx="10" cy="9" rx="7" ry="5" fill="none" stroke="#1a73e8" stroke-dasharray="2 2"/><path d="M14 13c1 4 4 4 5 2" fill="none" stroke="#1a73e8"/></svg>',
  }[kind];
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") 2 18, crosshair`;
}

function ensureDrawingCursorStyle(): void {
  if (document.getElementById("dxw-drawing-cursor-style")) return;
  const style = document.createElement("style");
  style.id = "dxw-drawing-cursor-style";
  style.textContent = '[data-dxw-drawing-tool] .dxw-page, [data-dxw-drawing-tool] .dxw-page * { cursor: var(--dxw-drawing-cursor) !important; }';
  document.head.appendChild(style);
}

/**
 * Interactive text editing: caret placement, typing, Backspace/Delete,
 * arrow keys. Mutates `w:t` text in the source XML, then asks the host to
 * refresh + re-layout + re-render (full relayout is single-digit ms).
 */

export interface EditorHost {
  doc: DocxDocument;
  /** Scroll container that hosts the rendered pages. */
  container: HTMLElement;
  getHandle(): RenderHandle | null;
  /** Re-layout and re-render after a model change (host updates its handle).
   * `dirtyBlock` is the single top-level block element (w:p / w:tbl) changed
   * in place by a character-level edit; the host forwards it to the layout
   * engine's incremental scan as a hint. Omitted for structural or multi-block
   * changes, which take the engine's full block scan. */
  rerender(dirtyBlock?: XmlElement, scope?: "local" | "global" | "background", dirtySource?: XmlElement): void;
  zoom?: number;
  /** Shared undo/redo stack (also fed by toolbar formatting commands). */
  history?: EditHistory;
  /** Cmd+B/I/U handler (host applies formatting and persists selection). */
  onFormatShortcut?: (kind: "bold" | "italic" | "underline") => void;
  /** Cmd/Ctrl+Alt+1..6 / 0 handler: apply Heading N / Normal (null). */
  onStyleShortcut?: (styleId: string | null) => void;
  /** Text-context and keyboard commands implemented by the public editor API.
   * The host runs each one through the same call the toolbar button makes, so
   * a shortcut and its button emit the same collaboration intent. */
  onTextCommand?: (command: HostCommand) => void;
  /**
   * Collaboration hook (plan doc 06): called after a local edit that maps to a
   * replicable intent, with the intent's kind, its position(s) as stable ids
   * (from doc.stableIds), and any payload. Only fires when doc.stableIds is
   * populated (collab mode) and the edit position is id-addressable. The host
   * forwards it to the collab connection. Local-only editors leave it unset.
   */
  onIntent?: (intent: EditorIntent) => void;
  /**
   * Collaborative undo (plan doc 03 Phase 8). In a shared session the LOCAL
   * history stack must never drive the document: replaying it mutates this
   * replica with no intent on the wire, which forks the room. The host
   * supplies this hook to reverse the user's last SEQUENCED action instead
   * (the inverse rides the wire as an ordinary intent). Absent ⇒ undo is an
   * honest no-op in collab, never a local mutation.
   */
  onCollabUndo?: () => void;
  /**
   * Single-process session marker (LocalDocumentSession). The session emits
   * intents (onIntent is set, stable ids are on) but has NO peers, so the
   * fork-the-room argument behind the collab undo gate does not apply: the
   * local history stack is authoritative and undo/redo replay it. The hook
   * fires after each applied undo/redo so the session can bump its revision
   * (its agent-facing caches key on it). A REAL room must leave this unset —
   * there undo routes to onCollabUndo (or declines).
   */
  onLocalHistory?: () => void;
  /** Collaboration presence hook: called when the local caret moves, with its
   * stable-id address (null when the caret leaves id-tracked content). The
   * host forwards it to the collab connection's setPresence so remote
   * participants can draw this user's cursor. Fires only in collab mode
   * (doc.stableIds populated); deduplicated against the last sent position. */
  onCaretMove?: (pos: { blockId: number; runId: number; offset: number } | null) => void;
  /** Collaboration id allocator: returns n fresh ids from this client's
   * DISJOINT id block (from the collab connection). The editor uses it for
   * carried ids on node-creating intents (paragraph split). Without it the
   * split fell back to the local table's sequential counter — two clients
   * would mint the SAME ids and the second split was rejected everywhere
   * (typing after Enter went dead in the demo). */
  allocIds?: (n: number) => number[];
}

/** A local edit expressed as a replicable intent, emitted by the editor for
 * the collab layer. Positions are stable ids; the connection adds wire
 * bookkeeping (clientId/clientSeq/base). Mirrors the @wordinweb/collab intent
 * shapes without a dependency on that package — except for the registered
 * operations, whose single declaration in registry.ts feeds BOTH this type
 * and the collab intent union, so there is nothing left to mirror. */
export type EditorIntent =
  | RegisteredOperationBody
  | { kind: "insertText"; at: { blockId: number; runId: number; offset: number }; text: string; suggest?: { author: string; date: string } }
  | { kind: "insertSeparator"; at: { blockId: number; runId: number; offset: number }; separator: "br" | "tab"; suggest?: { author: string; date: string } }
  | { kind: "deleteSeparator"; at: { blockId: number; runId: number; offset: number }; suggest?: { author: string; date: string } }
  | { kind: "deleteText"; blockId: number; runId: number; start: number; end: number }
  | { kind: "splitParagraph"; at: { blockId: number; runId: number; offset: number }; newBlockId: number; newRunId: number; suggest?: { author: string; date: string } }
  | { kind: "formatRun"; blockId: number; runId: number; patch: Record<string, unknown> }
  | { kind: "formatRange"; blockId: number; runId: number; start: number; end: number; patch: Record<string, unknown>; beforeId?: number; middleId: number; afterId?: number }
  | { kind: "formatParagraph"; blockId: number; align?: "left" | "center" | "right" | "justify"; styleId?: string | null }
  | { kind: "mergeParagraph"; blockId: number }
  | { kind: "setListLevel"; blockId: number; delta: 1 | -1 }
  | { kind: "pasteBlocks"; afterBlockId: number; blocksXml: string; nodeIds: number[] }
  | {
      kind: "suggestRevision";
      ranges?: { blockId: number; runId: number; start: number; end: number }[];
      marks?: { blockId: number; glyph: "ins" | "del" }[];
      suggest: { author: string; date: string };
    }
  | { kind: "acceptRevision"; index: number }
  | { kind: "rejectRevision"; index: number }
  | { kind: "acceptAllRevisions"; author?: string }
  | { kind: "rejectAllRevisions"; author?: string }
  | { kind: "setImageWrap"; runId: number; objectIndex?: number; mode: "inline" | "square" | "topAndBottom" | "none" | "behind" }
  | { kind: "setFloatingPagePosition"; runId: number; objectIndex?: number; xPx: number; yPx: number }
  | { kind: "resizeDrawing"; runId: number; objectIndex?: number; widthPx: number; heightPx: number }
  | { kind: "setDrawingRotation"; runId: number; objectIndex?: number; degrees: number }
  | { kind: "setDrawingOrder"; runId: number; objectIndex?: number; order: "front" | "back" }
  | { kind: "setDrawingLineStyle"; runId: number; objectIndex?: number; color: string; widthPx: number; dash: "solid" | "dashed" | "dotted" }
  | { kind: "setImageAltText"; runId: number; objectIndex?: number; alt: string }
  | { kind: "setDrawingFill"; runId: number; objectIndex?: number; color: string | null }
  | { kind: "setSmartArtFill"; runId: number; objectIndex?: number; color: string | null; nodeIndex?: number }
  | { kind: "setSmartArtNodeText"; runId: number; objectIndex?: number; index: number; text: string }
  | { kind: "setDrawingWordArtText"; runId: number; objectIndex?: number; text: string }
  | { kind: "insertBreak"; runId: number; breakKind: "page" | "column"; nodeIds: number[] }
  | { kind: "resizeTableColumn"; cellParagraphId: number; boundary: number; deltaPx: number; renderedWidths?: number[] }
  | { kind: "moveTable"; cellParagraphId: number; xPx: number; yPx: number; preservePageStart: boolean; pageDelta: number }
  | { kind: "tableOp"; cellParagraphId: number; op: "deleteTable" | { kind: "textWrapping"; wrapping: "none" | "around"; xPx: number; yPx: number } }
  | { kind: "removeDrawing"; runId: number; objectIndex?: number }
  | { kind: "setMathLinear"; blockId: number; mathIndex: number; mathText: string }
  | { kind: "deleteMath"; blockId: number; mathIndex: number }
  | { kind: "moveMath"; blockId: number; mathIndex: number; at: { blockId: number; runId: number; offset: number }; nodeIds: number[] }
  | { kind: "ensureHeaderFooter"; hfKind: "header" | "footer"; nodeIds: number[] };

/** What each host command edits, for the protection check before the host
 * runs it; null edits nothing. Track Changes is settled by setSuggesting. */
const HOST_COMMAND_ACTION: Record<HostCommand, EditAction | null> = {
  link: "content",
  comment: "comment",
  nextComment: null,
  previousComment: null,
  trackChanges: null,
  alignLeft: "formatting",
  alignCenter: "formatting",
  alignRight: "formatting",
  justify: "formatting",
  bullet: "formatting",
  number: "formatting",
  indentIn: "formatting",
  indentOut: "formatting",
  lineSpacingSingle: "formatting",
  lineSpacingOneAndHalf: "formatting",
  lineSpacingDouble: "formatting",
  strikethrough: "formatting",
  superscript: "formatting",
  subscript: "formatting",
  clearFormatting: "formatting",
  copyFormatting: null,
  pasteFormatting: "formatting",
  growFont: "formatting",
  shrinkFont: "formatting",
  goToPage: null,
  tableRowBelow: "content",
};

interface Caret {
  t: XmlElement;
  run: Run;
  /** Char offset within t.text. */
  offset: number;
  /** Wrap-boundary affinity. "end" binds the caret to the span ENDING at the
   * offset (set after typing/deleting, so the caret stays at the end of the
   * upper line - Word's behavior); undefined keeps the default binding to the
   * following span (clicking the start of a wrapped line). */
  bias?: "end";
}

interface SelPoint {
  t: XmlElement;
  offset: number;
  /** Wrap-boundary affinity carried into the caret (see Caret.bias). */
  bias?: "end";
}

/** First text node under a binding element - small-caps reduced segments
 * nest theirs inside an inner sizing span. */
function deepTextNode(el: HTMLElement): Node | null {
  let n: Node | null = el.firstChild;
  while (n && n.nodeType !== Node.TEXT_NODE) n = n.firstChild;
  return n;
}

/** How many nodes in a subtree carry a stable id (p/tbl/r) — the number of
 * carried ids a node-creating intent has to allocate. Written as a reducer so
 * a block LIST folds in one call. Must stay in step with the apply path's
 * walk, which is what consumes the ids. */
function trackedNodeCount(total: number, el: XmlElement): number {
  const ln = localName(el.name);
  return el.children.reduce(trackedNodeCount, total + (ln === "p" || ln === "tbl" || ln === "r" ? 1 : 0));
}

/** First w:p under `el` in document order (the wire address a tableOp needs:
 * a paragraph inside the target table's first cell). */
function firstParagraphIn(el: XmlElement): XmlElement | null {
  if (localName(el.name) === "p") return el;
  for (const c of el.children) {
    const p = firstParagraphIn(c);
    if (p) return p;
  }
  return null;
}

function textElements(el: XmlElement): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlElement): void => {
    if (localName(node.name) === "t") out.push(node);
    for (const child of node.children) walk(child);
  };
  walk(el);
  return out;
}

/** Every m:oMath under `el`, in document order. Must stay identical to the
 * collab apply's helper of the same name: the position in this list is how an
 * equation edit names its target on the wire (see mathIntentTarget). */
function mathsIn(el: XmlElement): XmlElement[] {
  if (localName(el.name) === "oMath") return [el];
  return el.children.flatMap(mathsIn);
}

function clearListParagraphFormatting(doc: DocxDocument, paragraph: XmlElement): boolean {
  const pPr = paragraph.children.find((child) => localName(child.name) === "pPr");
  if (!pPr) return false;
  const style = pPr.children.find((child) => localName(child.name) === "pStyle");
  const styleHasNumbering = !!resolveParagraphStyleChain(doc.styles, attr(style, "val"), false).pPr.numbering;
  const hasDirectNumbering = pPr.children.some((child) => localName(child.name) === "numPr");
  if (!hasDirectNumbering && !styleHasNumbering) return false;
  pPr.children = pPr.children.filter((child) => {
    const name = localName(child.name);
    return name !== "numPr" && !(name === "pStyle" && styleHasNumbering);
  });
  return true;
}

function emptyParagraphLike(el: XmlElement): { paragraph: XmlElement; text: XmlElement } {
  const prefix = el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "";
  const text: XmlElement = {
    name: `${prefix}t`,
    attrs: { "xml:space": "preserve" },
    children: [],
    text: "",
  };
  return {
    paragraph: {
      name: `${prefix}p`,
      attrs: {},
      children: [{ name: `${prefix}r`, attrs: {}, children: [text], text: "" }],
      text: "",
    },
    text,
  };
}

export function removeDrawingRun(doc: DocxDocument, src: XmlElement): boolean {
  let emptiedVmlPict: XmlElement | undefined;
  const vmlName = localName(src.name);
  if (vmlName === "shape" || vmlName === "rect" || vmlName === "line") {
    let pict: XmlElement | undefined = src;
    while (pict && localName(pict.name) !== "pict") pict = doc.findParentOf(pict);
    const parent = doc.findParentOf(src);
    if (pict && parent) {
      parent.children.splice(parent.children.indexOf(src), 1);
      const hasDrawing = (element: XmlElement): boolean => element.children.some((child) => {
        const name = localName(child.name);
        return name === "shape" || name === "rect" || name === "line" || hasDrawing(child);
      });
      if (hasDrawing(pict)) return true;
      emptiedVmlPict = pict;
    }
  }
  // A text-box selection can resolve to an element inside w:txbxContent.
  // Climb out to the drawing container first so the first nested text run is
  // never mistaken for the outer run that owns the object.
  let drawing: XmlElement | undefined = emptiedVmlPict ?? src;
  while (drawing) {
    const name = localName(drawing.name);
    if (name === "drawing" || name === "pict" || name === "object" || name === "AlternateContent") break;
    drawing = doc.findParentOf(drawing);
  }
  if (!drawing) return false;
  let run: XmlElement | undefined = doc.findParentOf(drawing);
  while (run && localName(run.name) !== "r") run = doc.findParentOf(run);
  const parent = run ? doc.findParentOf(run) : undefined;
  if (!run || !parent) return false;
  const drawingParent = doc.findParentOf(drawing);
  const hasOtherContent = run.children.some((child) => child !== drawing && localName(child.name) !== "rPr");
  if (drawingParent && hasOtherContent) {
    drawingParent.children.splice(drawingParent.children.indexOf(drawing), 1);
    return true;
  }
  parent.children.splice(parent.children.indexOf(run), 1);
  return true;
}

function pointInPolygon(point: { x: number; y: number }, polygon: readonly { x: number; y: number }[]): boolean {
  let inside = false;
  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i++) {
    const a = polygon[i];
    const b = polygon[j];
    if (
      (a.y > point.y) !== (b.y > point.y) &&
      point.x < ((b.x - a.x) * (point.y - a.y)) / (b.y - a.y) + a.x
    ) inside = !inside;
  }
  return inside;
}

export class DocxEditor {
  private caret: Caret | null = null;
  /** Source of edit-time nondeterministic values (dates, random ids).
   * Replicated editing swaps in a recorded provenance so every replica
   * writes identical XML; local editing keeps the ambient default. */
  provenance: EditProvenance = defaultProvenance();
  /** Header/footer editing is gated behind double-click, like Word. */
  private inHeaderFooter = false;
  /** Page whose header/footer is being edited. The same hdr/ftr XML renders
   * on every page, so the caret needs this to pick the right page's copy. */
  private hfPage: string | null = null;
  /** Independently edited text-box story. The drawing stays owned by its
   * source part (including a header), while caret/selection scope stays
   * inside its txbxContent instead of entering header/footer mode. */
  private textboxStory: XmlElement | null = null;
  private textboxStoryPage: string | null = null;
  /** Owned selection (native selection is disabled in edit mode — we paint
   * our own highlight, which kills the flicker and survives toolbar focus). */
  private selection: { anchor: SelPoint; focus: SelPoint } | null = null;
  private selectionRects: HTMLElement[] = [];
  private selectedAll = false;
  /** Header/footer membership for hit-testing and caret movement. Rebuilt only
   * when refresh() replaces the parsed model; header/footer trees are tiny. */
  private regionModelVersion = -1;
  private headerFooterElements = new WeakSet<XmlElement>();
  /** A click-and-type placement in body whitespace has already recorded the undo
   * snapshot that the following text insertion belongs to. */
  private pendingClickTypeCheckpoint = false;
  private clickTypeCheckpointUntil = 0;
  /** The caret's text node at the end of the previous commit(). When the next
   * commit's caret sits in a DIFFERENT node, the caret moved (click / arrow /
   * programmatic) rather than advanced by typing, so that commit must take the
   * full refresh() path — the in-place fast text sync otherwise leaves the DOM
   * stale until the following keystroke (see commit()). */
  private lastCommitCaretT: XmlElement | null = null;
  private textContextMenu: HTMLDivElement | null = null;
  /** True while a drag-selection is in progress (checked by onMouseUp, which
   * bubbles from the container BEFORE the document-level drag-end listener). */
  private dragSelecting = false;
  private caretEl: HTMLDivElement;
  private blinkTimer: ReturnType<typeof setInterval> | null = null;
  /** Hidden textarea that carries keyboard focus: IME composition needs an
   * editable target (a plain div never gets compositionstart). Keydown,
   * copy/cut/paste all bubble from it to the container listeners. */
  private imeEl: HTMLTextAreaElement;
  private imeOverlay: HTMLSpanElement | null = null;
  private composing = false;

  /** Word's pending format: Cmd+B/I/U at a COLLAPSED caret queues a toggle
   * that applies to the next typed text. Members are toggle keys (pressing
   * the same shortcut twice cancels). Consumed by insertText; cleared by any
   * other gesture (caret movement, clicks, deletes — Word's behavior). */
  private pendingFormat: Set<"bold" | "italic" | "underline"> | null = null;

  /** Suggesting mode: edits record as OOXML revisions (w:ins/w:del) instead of
   * mutating text directly. Toggled via setSuggesting; forces markup view so a
   * pending suggestion shows live (underlined/struck) as you type. */
  private suggestingChosen = false;
  /** Tracked-changes protection keeps recording on whatever the user chose. */
  private get suggesting(): boolean {
    return this.suggestingChosen || this.trackingEnforced();
  }
  /** Word opens a document read-only when it is marked as final or has a
   * password to modify. liftReadOnly ends that for this session; the file
   * keeps its marks. */
  private readOnlyLifted = false;
  /** The user took the read-only recommendation (openReadOnly). */
  private openedReadOnly = false;
  private revisionAuthor = "You";
  /**
   * The view the reader chose, held from the moment suggesting first forces
   * markup until the restore is actually made. It survives a suggesting
   * session that ends with changes still pending, because that restore is
   * only deferred — re-reading the view at the start of the next session
   * would capture the forced "markup" and owe the reader their own view back
   * forever.
   */
  private viewBeforeSuggesting: "final" | "markup" | null = null;
  /** Accept/reject popover for a clicked suggestion. */
  private suggestionPopover: HTMLElement | null = null;

  constructor(private host: EditorHost) {
    this.caretEl = document.createElement("div");
    this.caretEl.dataset.dxwCaret = "1";
    const s = this.caretEl.style;
    s.position = "absolute";
    s.width = "1.5px";
    s.background = "var(--dxw-caret, #1a1a1a)";
    s.pointerEvents = "none";
    s.display = "none";
    s.zIndex = "10";
    this.imeEl = document.createElement("textarea");
    const t = this.imeEl.style;
    t.position = "absolute";
    t.left = "0";
    t.top = "0";
    t.width = "1px";
    t.height = "1px";
    t.opacity = "0";
    t.border = "0";
    t.padding = "0";
    t.resize = "none";
    t.overflow = "hidden";
    this.imeEl.setAttribute("autocorrect", "off");
    this.imeEl.setAttribute("autocapitalize", "off");
    this.imeEl.setAttribute("spellcheck", "false");
    this.imeEl.tabIndex = -1;
  }

  /** Focus the hidden text target (keeps IME working); falls back to the
   * container if the textarea is not attached yet. */
  private focusText(): void {
    if (!this.imeEl.isConnected) this.host.container.appendChild(this.imeEl);
    if (this.imeEl.isConnected) this.imeEl.focus({ preventScroll: true });
    else this.host.container.focus({ preventScroll: true });
  }

  private onCompositionStart = (): void => {
    this.composing = true;
    const surface = this.caretEl.parentElement;
    if (surface && this.caretEl.style.display !== "none") {
      this.imeOverlay = document.createElement("span");
      const o = this.imeOverlay.style;
      o.position = "absolute";
      o.left = this.caretEl.style.left;
      const h = parseFloat(this.caretEl.style.height || "16");
      o.top = this.caretEl.style.top;
      o.font = `${Math.round(h * 0.82)}px sans-serif`;
      o.lineHeight = this.caretEl.style.height;
      o.textDecoration = "underline";
      o.whiteSpace = "pre";
      o.background = "rgba(26,115,232,0.08)";
      o.zIndex = "10";
      surface.appendChild(this.imeOverlay);
    }
  };

  private onCompositionUpdate = (e: CompositionEvent): void => {
    if (this.imeOverlay) this.imeOverlay.textContent = e.data;
  };

  private onCompositionEnd = (e: CompositionEvent): void => {
    this.composing = false;
    this.imeOverlay?.remove();
    this.imeOverlay = null;
    this.imeEl.value = "";
    if (e.data) this.insertText(e.data);
  };

  /** Re-apply editing chrome after the host re-renders the pages. */
  afterRender(): void {
    this.dismissTableToolbar();
    this.applyHfChrome();
    this.shadeEditableRanges();
    this.paintSelection();
    this.positionCaret();
    if (this.caret || this.selection) this.focusText();
  }

  /** Repaint only state affected by virtualized page mounts. Scrolling keeps
   * the current focus and skips header/footer mode notifications in body mode. */
  afterViewportChange(): void {
    if (this.inHeaderFooter) this.applyHfChrome();
    this.shadeEditableRanges();
    if (this.selection) this.paintSelection();
    if (this.caret) this.positionCaret();
  }

  // ---------- owned selection ----------

  hasSelection(): boolean {
    return this.selection !== null;
  }

  clearSelection(): void {
    this.selection = null;
    this.selectedAll = false;
    this.paintSelection();
    this.notifySelection();
  }

  /** Last presence position sent, as a cheap dedup key. */
  private lastPresenceKey: string | null = null;

  /** Report the caret's stable-id address to the collab presence hook when it
   * changed. Called from both selection notifications and caret positioning —
   * a plain click places a caret without a selection change, and remote
   * participants must see that cursor too. Deduped, so repeated positioning
   * (e.g. after every repaint) sends nothing new. */
  private reportPresence(): void {
    if (!this.host.onCaretMove || !this.host.doc.stableIds) return;
    const pos = this.caret ? this.encodeCaretForIntent() : null;
    const key = pos ? `${pos.blockId}:${pos.runId}:${pos.offset}` : "null";
    if (key !== this.lastPresenceKey) {
      this.lastPresenceKey = key;
      this.host.onCaretMove(pos);
    }
  }

  private notifySelection(): void {
    document.dispatchEvent(new CustomEvent("dxw-selection"));
    this.reportPresence();
  }

  /** Ordinal position of a selection point in paint order. */
  private pointIndex(pt: SelPoint): number | null {
    const handle = this.host.getHandle();
    if (!handle) return null;
    // Prefer the binding that contains the offset strictly inside its range;
    // a boundary offset (end of one span == start of the next) would
    // otherwise resolve to the preceding span — usually a space.
    let boundary: number | null = null;
    for (let i = 0; i < handle.bindings.length; i++) {
      const src = handle.bindings[i].item.src;
      if (!src?.t || src.t !== pt.t) continue;
      const start = src.offset;
      const end = src.offset + handle.bindings[i].item.text.length;
      if (pt.offset >= start && pt.offset < end) return i * 1e6 + (pt.offset - start);
      if (pt.offset === end && boundary === null) boundary = i * 1e6 + (pt.offset - start);
    }
    return boundary;
  }

  private activeTextItems(): TextItem[] {
    const handle = this.host.getHandle();
    if (!handle) return [];
    if (this.textboxStory) {
      return handle.bindings
        .filter(
          (binding) =>
            !!binding.item.src?.t &&
            binding.item.textboxStory === this.textboxStory &&
            (!this.textboxStoryPage ||
              (binding.el.closest(".dxw-page") as HTMLElement | null)?.dataset.page === this.textboxStoryPage),
        )
        .map((binding) => binding.item);
    }
    const activeTexts = new Set<XmlElement>();
    const collect = (element: XmlElement): void => {
      if (localName(element.name) === "t") activeTexts.add(element);
      for (const child of element.children) collect(child);
    };
    for (const root of this.host.doc.editableRoots()) {
      const name = localName(root.name);
      const headerFooter = name === "hdr" || name === "ftr";
      if (headerFooter === this.inHeaderFooter) collect(root);
    }
    const items = handle._pages
      ? handle._pages.flatMap((page) => page.page.items)
      : handle.bindings.map((binding) => binding.item);
    return items.filter(
      (item): item is TextItem =>
        item.kind === "text" &&
        !!item.src?.t &&
        !item.textboxStory &&
        activeTexts.has(item.src.t as XmlElement),
    );
  }

  private belongsToTextboxStory(t: XmlElement, story = this.textboxStory): boolean {
    if (!story) return false;
    let current: XmlElement | undefined = t;
    while (current) {
      if (current === story) return true;
      current = this.host.doc.findParentOf(current);
    }
    return false;
  }

  /**
   * The effective run formatting AT THE CARET, as a zero-width segment.
   *
   * A collapsed caret covers no text, so it produces no selection segments and
   * the toolbar had nothing to summarize: click into a paragraph and the font
   * box, the size box and every toggle went blank until you selected a range.
   * Word fills them the moment the caret lands, because what they report is
   * the formatting the next typed character would take.
   *
   * The props come from the LAID-OUT item rather than the run's own rPr, so
   * what the boxes show is the font actually in force — resolved through the
   * style chain and docDefaults — not just whatever direct formatting the run
   * happens to carry (usually none, which is why a blank document could never
   * have named its own font).
   *
   * A caret at a span boundary takes the PRECEDING span's formatting, which is
   * both Word's rule and the one the bindings scan gives for free: bindings
   * are in paint order, so the span ENDING at the offset is met first.
   */
  caretFormatSegment(): SelectionSegment | null {
    const caret = this.caret;
    const handle = this.host.getHandle();
    if (!caret || !handle) return null;
    for (const binding of handle.bindings) {
      const src = binding.item.src;
      if (!src?.t || src.t !== caret.t) continue;
      const start = src.offset;
      if (caret.offset < start || caret.offset > start + binding.item.text.length) continue;
      return {
        run: src.run,
        t: src.t,
        start: caret.offset,
        end: caret.offset,
        props: binding.item.props,
      };
    }
    return null;
  }

  /** Segments covered by the owned selection, in document paint order. */
  getSelectionSegments(): SelectionSegment[] {
    const sel = this.selection;
    const handle = this.host.getHandle();
    if (!sel || !handle) return [];
    if (this.selectedAll) {
      const segments: SelectionSegment[] = [];
      for (const item of this.activeTextItems()) {
        const src = item.src!;
        if (item.text.length === 0) continue;
        const segment: SelectionSegment = {
          run: src.run,
          t: src.t,
          start: src.offset,
          end: src.offset + item.text.length,
          props: item.props,
        };
        const previous = segments[segments.length - 1];
        if (previous && previous.t === segment.t && segment.start <= previous.end + 1) {
          previous.end = Math.max(previous.end, segment.end);
        } else {
          segments.push(segment);
        }
      }
      return segments;
    }
    let a = this.pointIndex(sel.anchor);
    let f = this.pointIndex(sel.focus);
    if (a === null || f === null) return [];
    let [startPt, endPt] = a <= f ? [sel.anchor, sel.focus] : [sel.focus, sel.anchor];
    if (a > f) [a, f] = [f, a];
    const segments: SelectionSegment[] = [];
    const startIdx = Math.floor(a / 1e6);
    const endIdx = Math.floor(f / 1e6);
    for (let i = startIdx; i <= endIdx; i++) {
      const b = handle.bindings[i];
      const src = b.item.src;
      if (!src?.t || b.item.text.length === 0) continue;
      let s0 = src.offset;
      let e0 = src.offset + b.item.text.length;
      if (i === startIdx) s0 = Math.max(s0, startPt.offset);
      if (i === endIdx) e0 = Math.min(e0, endPt.offset);
      if (s0 >= e0) continue;
      segments.push({
        run: src.run,
        t: src.t,
        start: s0,
        end: e0,
        props: b.item.props,
      });
    }
    // merge adjacent on same t
    const merged: SelectionSegment[] = [];
    for (const seg of segments) {
      const prev = merged[merged.length - 1];
      if (prev && prev.t === seg.t && seg.start <= prev.end + 1) prev.end = Math.max(prev.end, seg.end);
      else merged.push(seg);
    }
    return merged;
  }

  /** Current caret or selection-focus as a point (for keyboard extension). */
  private focusPoint(): SelPoint | null {
    if (this.selection) return this.selection.focus;
    if (this.caret) return { t: this.caret.t, offset: this.caret.offset };
    return null;
  }

  private anchorPoint(): SelPoint | null {
    if (this.selection) return this.selection.anchor;
    if (this.caret) return { t: this.caret.t, offset: this.caret.offset };
    return null;
  }

  /** The owned selection's anchor and focus in paint order (a keyboard
   * selection extended leftward has its focus before its anchor). Falls back
   * to anchor-then-focus when either point cannot be ranked (unpainted). */
  private orderedSelectionPoints(): [SelPoint, SelPoint] {
    const sel = this.selection!;
    const a = this.pointIndex(sel.anchor);
    const f = this.pointIndex(sel.focus);
    return a !== null && f !== null && f < a ? [sel.focus, sel.anchor] : [sel.anchor, sel.focus];
  }

  /** Step a point by one character across item boundaries in paint order. */
  private stepPoint(pt: SelPoint, delta: -1 | 1): SelPoint | null {
    // Grapheme-cluster step (see moveCaret): shift+arrow selection extends by
    // whole clusters, so a selection edge never splits a conjunct.
    const next = graphemeStep(pt.t.text, pt.offset, delta);
    if (next !== null) return { t: pt.t, offset: next };
    const handle = this.host.getHandle();
    if (!handle) return null;
    const bindings = handle.bindings.filter((b) => b.item.src?.t);
    const idx = bindings.findIndex(
      (b) =>
        b.item.src!.t === pt.t &&
        pt.offset >= b.item.src!.offset &&
        pt.offset <= b.item.src!.offset + b.item.text.length,
    );
    const neighbor = bindings[idx + delta];
    if (idx === -1 || !neighbor?.item.src?.t) return null;
    const src = neighbor.item.src;
    // Paint order interleaves body and header/footer items — don't step
    // across the region boundary.
    if (!this.inActiveRegion(src.t as XmlElement)) return null;
    return {
      t: src.t as XmlElement,
      offset: delta === -1 ? src.offset + neighbor.item.text.length : src.offset,
    };
  }

  /** Point one visual line above/below the focus, keeping the x position. */
  private stepPointVertically(pt: SelPoint, dir: -1 | 1): SelPoint | null {
    const handle = this.host.getHandle();
    if (!handle) return null;
    const binding = handle.bindings.find(
      (b) =>
        b.item.src?.t === pt.t &&
        pt.offset >= b.item.src.offset &&
        pt.offset <= b.item.src.offset + b.item.text.length,
    );
    if (!binding) return null;
    const rect = binding.el.getBoundingClientRect();
    const localFrac = binding.item.text.length
      ? (pt.offset - binding.item.src!.offset) / binding.item.text.length
      : 0;
    const x = rect.left + rect.width * localFrac;
    const lineH = Math.max(rect.height, 8);
    for (let step = 1; step <= 6; step++) {
      const y = dir === -1 ? rect.top - step * lineH * 0.9 : rect.bottom + step * lineH * 0.9 - lineH / 2;
      const c = this.caretFromPoint(x, y) ?? this.nearestCaret(x, y);
      if (c && !this.inActiveRegion(c.t)) continue; // don't cross into the dimmed region
      if (c && !(c.t === pt.t && c.offset === pt.offset)) return { t: c.t, offset: c.offset };
    }
    return null;
  }

  /** First/last point of the focus's visual line. */
  private lineEdgePoint(pt: SelPoint, edge: "start" | "end"): SelPoint | null {
    const handle = this.host.getHandle();
    if (!handle) return null;
    const bindings = handle.bindings;
    const idx = bindings.findIndex(
      (b) =>
        b.item.src?.t === pt.t &&
        pt.offset >= b.item.src.offset &&
        pt.offset <= b.item.src.offset + b.item.text.length,
    );
    if (idx === -1) return null;
    const surface = bindings[idx].el.parentElement;
    const top = bindings[idx].item.lineTop;
    // Neighbor cells in a table row share the same lineTop — Home/End stay
    // inside the cell, not the visual row (Word's behavior).
    const tcOf = (t: XmlElement): XmlElement | null => {
      let cur = this.host.doc.findParentOf(t);
      while (cur) {
        if (localName(cur.name) === "tc") return cur;
        cur = this.host.doc.findParentOf(cur);
      }
      return null;
    };
    const homeTc = tcOf(pt.t);
    let i = idx;
    const onSameLine = (k: number) =>
      k >= 0 && k < bindings.length &&
      bindings[k].el.parentElement === surface &&
      Math.abs(bindings[k].item.lineTop - top) < 0.5 &&
      !!bindings[k].item.src?.t &&
      tcOf(bindings[k].item.src!.t as XmlElement) === homeTc;
    if (edge === "start") {
      while (onSameLine(i - 1)) i--;
      const src = bindings[i].item.src!;
      return { t: src.t as XmlElement, offset: src.offset };
    }
    while (onSameLine(i + 1)) i++;
    const src = bindings[i].item.src!;
    // End of a wrapped line: bind to the span ending here, not the next
    // line's first span (which shares the same offset).
    return { t: src.t as XmlElement, offset: src.offset + bindings[i].item.text.length, bias: "end" };
  }

  /** Start of the current/adjacent paragraph in document order. Cmd+Up first
   * reaches the current paragraph start, then the previous one; Cmd+Down
   * reaches the next paragraph. */
  private paragraphPoint(pt: SelPoint, dir: -1 | 1): SelPoint | null {
    const handle = this.host.getHandle();
    if (!handle?._pages) return null;
    const byText = new Map<XmlElement, { point: SelPoint; page: number }>();
    for (let page = 0; page < handle._pages.length; page++) {
      for (const item of handle._pages[page].page.items) {
        if (item.kind !== "text" || !item.src?.t) continue;
        const previous = byText.get(item.src.t);
        if (!previous || item.src.offset < previous.point.offset) {
          byText.set(item.src.t, { point: { t: item.src.t, offset: item.src.offset }, page });
        }
      }
    }
    const starts: { paragraph: XmlElement; point: SelPoint; page: number }[] = [];
    const seen = new Set<XmlElement>();
    const walk = (element: XmlElement, paragraph: XmlElement | null): void => {
      if (localName(element.name) === "p") paragraph = element;
      const start = byText.get(element);
      if (paragraph && start && !seen.has(paragraph)) {
        seen.add(paragraph);
        starts.push({ paragraph, ...start });
      }
      for (const child of element.children) walk(child, paragraph);
    };
    const roots = this.textboxStory ? [this.textboxStory] : this.host.doc.editableRoots();
    for (const root of roots) {
      const name = localName(root.name);
      if (!this.textboxStory && (name === "hdr" || name === "ftr") !== this.inHeaderFooter) continue;
      walk(root, null);
    }
    const current = paragraphOf(this.host.doc, pt.t);
    const index = starts.findIndex((entry) => entry.paragraph === current);
    if (index === -1) return null;
    const atStart = pt.t === starts[index].point.t && pt.offset === starts[index].point.offset;
    const target = starts[dir === -1 && !atStart ? index : index + dir];
    if (!target) return null;
    const page = handle._pages[target.page];
    if (!page.mounted) {
      page.el.scrollIntoView({ block: "center", behavior: "instant" });
      handle.updateViewport?.();
    }
    return target.point;
  }

  private setSelectionOrCaret(anchor: SelPoint, focus: SelPoint): void {
    if (anchor.t === focus.t && anchor.offset === focus.offset) {
      this.clearSelection();
      this.caret = { t: focus.t, run: this.caret?.run ?? ({} as Caret["run"]), offset: focus.offset, bias: focus.bias };
      this.positionCaret();
      return;
    }
    this.hideCaret();
    this.selectedAll = false;
    this.selection = { anchor, focus };
    this.paintSelection();
    this.notifySelection();
  }

  /** Extend (shift) or move the focus; used by keyboard selection. */
  private moveFocus(compute: (pt: SelPoint) => SelPoint | null, extend: boolean): void {
    const focus = this.focusPoint();
    const anchor = this.anchorPoint();
    if (!focus || !anchor) return;
    const next = compute(focus);
    if (!next) return;
    if (extend) {
      this.setSelectionOrCaret(anchor, next);
    } else {
      this.clearSelection();
      this.caret = { t: next.t, run: this.caret?.run ?? ({} as Caret["run"]), offset: next.offset, bias: next.bias };
      this.positionCaret();
    }
  }

  selectAll(): void {
    const editable = this.activeTextItems();
    if (editable.length === 0) return;
    const first = editable[0].src!;
    const lastItem = editable[editable.length - 1];
    const last = lastItem.src!;
    this.hideCaret();
    this.selectedAll = true;
    this.selection = {
      anchor: { t: first.t as XmlElement, offset: first.offset },
      focus: { t: last.t as XmlElement, offset: last.offset + lastItem.text.length },
    };
    this.paintSelection();
    this.notifySelection();
  }

  isEntireDocumentSelected(): boolean {
    return this.selectedAll;
  }

  /** Select the given post-edit ranges (used after formatting to persist). */
  selectRanges(ranges: { t: XmlElement; start: number; end: number }[]): void {
    if (ranges.length === 0) return;
    this.selectedAll = false;
    const first = ranges[0];
    const last = ranges[ranges.length - 1];
    this.selection = {
      anchor: { t: first.t, offset: first.start },
      focus: { t: last.t, offset: last.end },
    };
    // Rebind the (hidden) caret into the post-edit tree. A format over a
    // selection SPLITS the caret's run (applyRunFormat), detaching the old
    // caret element — and every later history checkpoint records the caret
    // as a structural path, so a stale element made checkpoints fall back to
    // a path from the PRE-split tree shape. Undo then resolved that path to
    // a different element (an rPr), and the next Enter split the paragraph
    // around it, stranding a properties-only w:r (conformance G17, fuzz
    // seeds 6+7). The formatted range's start is the caret's honest home.
    const binding = this.host.getHandle()?.bindings.find((b) => b.item.src?.t === first.t);
    this.caret = {
      t: first.t,
      run: binding?.item.src?.run ?? this.caret?.run ?? ({} as Caret["run"]),
      offset: first.start,
    };
    this.paintSelection();
    this.notifySelection();
  }

  private paintSelection(): void {
    for (const r of this.selectionRects) r.remove();
    this.selectionRects = [];
    const sel = this.selection;
    const handle = this.host.getHandle();
    if (!sel || !handle) return;
    const activeTexts = this.selectedAll
      ? new Set(this.activeTextItems().map((item) => item.src!.t))
      : null;
    const bindings = activeTexts
      ? handle.bindings.filter((binding) => !!binding.item.src?.t && activeTexts.has(binding.item.src.t))
      : handle.bindings;
    if (bindings.length === 0) return;
    let a = this.selectedAll ? 0 : this.pointIndex(sel.anchor);
    let f = this.selectedAll
      ? (bindings.length - 1) * 1e6 + bindings[bindings.length - 1].item.text.length
      : this.pointIndex(sel.focus);
    if (a === null || f === null) return;
    const [startPt, endPt] = this.selectedAll
      ? [
          { t: bindings[0].item.src!.t as XmlElement, offset: bindings[0].item.src!.offset },
          {
            t: bindings[bindings.length - 1].item.src!.t as XmlElement,
            offset:
              bindings[bindings.length - 1].item.src!.offset +
              bindings[bindings.length - 1].item.text.length,
          },
        ]
      : a <= f
        ? [sel.anchor, sel.focus]
        : [sel.focus, sel.anchor];
    if (a > f) [a, f] = [f, a];
    const startIdx = Math.floor(a / 1e6);
    const endIdx = Math.floor(f / 1e6);
    const zoom = this.host.zoom ?? 1;

    // One rect per visual line, not per binding: word-granular documents
    // have thousands of bindings per page, and per-binding rects make
    // drag-selection unusably slow.
    let run: { surface: HTMLElement; top: number; height: number; x0: number; x1: number } | null = null;
    const lineRects: { surface: HTMLElement; top: number; height: number; x0: number; x1: number }[] = [];
    const flush = (selectionEndsHere: boolean): void => {
      if (!run) return;
      // A line that ends INSIDE the selection (it continues on a later line)
      // highlights its newline/paragraph mark as a small stub past the last
      // glyph, like Word - this is also what makes empty paragraphs between
      // selected text show as selected instead of leaving a bare gap.
      let x1 = run.x1;
      if (!selectionEndsHere) x1 = Math.max(x1, run.x0) + run.height * 0.3;
      if (x1 > run.x0) lineRects.push({ ...run, x1 });
      run = null;
    };

    for (let i = startIdx; i <= endIdx; i++) {
      const b = bindings[i];
      const item = b.item;
      const src = item.src;
      // A line the text box hides has no glyphs on screen; painting its rect
      // would put a selection block below the box's bottom edge.
      if (!src?.t || item.hidden) continue;
      let x0 = item.x;
      let x1 = item.x + item.width;
      const surface = b.el.parentElement;
      if (!surface) continue;
      const textNode = deepTextNode(b.el);
      // Partial-offset edges need real glyph positions — only ever the two
      // boundary bindings, so the DOM measurement cost stays constant.
      if ((i === startIdx || i === endIdx) && textNode) {
        const surfaceRect = surface.getBoundingClientRect();
        const localX = (client: number) => (client - surfaceRect.left) / zoom;
        try {
          if (i === startIdx && startPt.offset > src.offset) {
            const rg = document.createRange();
            rg.setStart(textNode, Math.min(startPt.offset - src.offset, item.text.length));
            rg.collapse(true);
            const r = rg.getBoundingClientRect();
            // Whitespace-only spans collapse to a zero rect at the viewport
            // origin — keep the span-geometry fallback in that case.
            if (r.height > 0) x0 = localX(r.left);
          }
          if (i === endIdx && endPt.offset < src.offset + item.text.length) {
            const rg = document.createRange();
            rg.setStart(textNode, Math.max(0, endPt.offset - src.offset));
            rg.collapse(true);
            const r = rg.getBoundingClientRect();
            if (r.height > 0) x1 = localX(r.left);
            else if (endPt.offset === src.offset) x1 = item.x; // boundary at span start
          }
        } catch {
          /* keep full-span rect */
        }
      }
      if (run && (run.surface !== surface || run.top !== item.lineTop)) flush(false);
      if (!run) {
        run = { surface, top: item.lineTop, height: item.lineHeight, x0, x1 };
      } else {
        run.x0 = Math.min(run.x0, x0);
        run.x1 = Math.max(run.x1, x1);
        run.height = Math.max(run.height, item.lineHeight);
      }
    }
    flush(true);

    // Word paints a CONTINUOUS block through paragraph spacing: stretch each
    // line rect down to the next selected line's top when the gap is small
    // (same surface, same flow - column/cell jumps keep their real height).
    for (let i = 0; i < lineRects.length - 1; i++) {
      const cur = lineRects[i];
      const next = lineRects[i + 1];
      if (cur.surface !== next.surface) continue;
      const gap = next.top - (cur.top + cur.height);
      if (gap > 0 && gap < cur.height * 2) cur.height += gap;
    }
    for (const r of lineRects) {
      const rect = document.createElement("div");
      rect.className = "dxw-sel";
      rect.style.cssText =
        `position:absolute;left:${r.x0}px;top:${r.top}px;width:${r.x1 - r.x0}px;` +
        `height:${r.height}px;background:var(--dxw-selection, rgba(26,115,232,.28));pointer-events:none;z-index:4;`;
      r.surface.appendChild(rect);
      this.selectionRects.push(rect);
    }
  }

  /** Word-style cue: dim the inactive region; dashed boundary + tab labels
   * while editing headers/footers. */
  /** Enter and, when needed, create a header/footer on the caret's page. */
  enterHeaderFooter(kind: "header" | "footer"): boolean {
    const handle = this.host.getHandle();
    if (!handle) return false;
    const caretBinding = this.caret
      ? handle.bindings.find((binding) => binding.item.src?.t === this.caret!.t)
      : undefined;
    const pageEl = (caretBinding?.el.closest(".dxw-page") ?? handle.root.querySelector(".dxw-page")) as HTMLElement | null;
    if (!pageEl) return false;
    const caret = this.hfCaretForBand(pageEl, kind);
    if (!caret) return false;
    this.textboxStory = null;
    this.textboxStoryPage = null;
    this.inHeaderFooter = true;
    this.hfPage = pageEl.dataset.page ?? null;
    this.clearSelection();
    this.deselectInkGroup();
    this.deselectImage();
    this.deselectWordArt();
    this.caret = caret;
    this.applyHfChrome();
    this.positionCaret();
    this.focusText();
    return true;
  }

  /** Leave header/footer editing and return to the body (hotbar Close). */
  exitHeaderFooter(): void {
    if (!this.inHeaderFooter) return;
    this.inHeaderFooter = false;
    this.caret = null;
    this.clearSelection();
    // Drop any header/footer image/WordArt selection so its chrome can't
    // linger (and be resized/dragged) once we're back in the body.
    this.deselectImage();
    this.deselectWordArt();
    this.applyHfChrome();
    this.focusText();
  }

  private enterTextboxStory(src: XmlElement, clientX: number, clientY: number): void {
    const handle = this.host.getHandle();
    if (!handle) return;
    const page = (document.elementFromPoint(clientX, clientY) as HTMLElement | null)?.closest(
      ".dxw-page",
    ) as HTMLElement | null;
    this.inHeaderFooter = false;
    this.hfPage = null;
    this.textboxStory = src;
    this.textboxStoryPage = page?.dataset.page ?? null;
    this.applyHfChrome();
    this.clearSelection();
    this.deselectImage();
    const pointed = this.caretFromPoint(clientX, clientY);
    const binding =
      (pointed && this.belongsToTextboxStory(pointed.t, src)
        ? handle.bindings.find((candidate) => candidate.item.src?.t === pointed.t)
        : undefined) ??
      handle.bindings.find(
        (candidate) =>
          candidate.item.textboxStory === src &&
          (!this.textboxStoryPage ||
            (candidate.el.closest(".dxw-page") as HTMLElement | null)?.dataset.page === this.textboxStoryPage),
      );
    const source = pointed && this.belongsToTextboxStory(pointed.t, src) ? pointed : binding?.item.src;
    if (!source?.t) {
      this.textboxStory = null;
      this.textboxStoryPage = null;
      return;
    }
    this.caret = {
      t: source.t as XmlElement,
      run: source.run,
      offset: source.offset,
    };
    this.positionCaret();
    this.focusText();
    this.notifySelection();
  }

  private exitTextboxStory(selectObject: boolean): void {
    const src = this.textboxStory;
    const page = this.textboxStoryPage;
    this.textboxStory = null;
    this.textboxStoryPage = null;
    this.clearSelection();
    this.hideCaret();
    if (selectObject && src) {
      const pageEl = page
        ? Array.from(this.host.getHandle()?.root.querySelectorAll<HTMLElement>(".dxw-page") ?? [])
            .find((candidate) => candidate.dataset.page === page)
        : null;
      const rect = pageEl?.getBoundingClientRect();
      this.reselectImage(src, rect ? { x: rect.left, y: rect.top } : undefined);
    }
    this.focusText();
  }

  private applyHfChrome(): void {
    const root = this.host.getHandle()?.root;
    if (!root) return;
    root.classList.toggle("dxw-hf-mode", this.inHeaderFooter);
    root.classList.toggle("dxw-body-mode", !this.inHeaderFooter);
    // Hosts show contextual header/footer tools (hotbar) off this signal.
    this.host.container.dispatchEvent(
      new CustomEvent("dxw-hfmode", { detail: { active: this.inHeaderFooter }, bubbles: true }),
    );
    root.querySelectorAll(".dxw-hf-marker").forEach((m) => m.remove());
    if (!this.inHeaderFooter) return;
    for (const pageEl of Array.from(root.querySelectorAll<HTMLElement>(".dxw-page"))) {
      const surface = pageEl.firstElementChild as HTMLElement | null;
      if (!surface) continue;
      const bodyTop = parseFloat(pageEl.dataset.bodyTop ?? "96");
      const bodyBottom = parseFloat(pageEl.dataset.bodyBottom ?? "0");
      const mk = (y: number, label: string, labelBelow: boolean) => {
        const line = document.createElement("div");
        line.className = "dxw-hf-marker";
        line.style.cssText = `position:absolute;left:0;right:0;top:${y}px;border-top:1.5px dashed #9aa0a6;pointer-events:none;z-index:8;`;
        const tag = document.createElement("div");
        tag.className = "dxw-hf-marker";
        tag.textContent = label;
        tag.style.cssText =
          `position:absolute;left:24px;top:${labelBelow ? y : y - 17}px;height:17px;line-height:17px;` +
          `padding:0 8px;font:11px system-ui,sans-serif;color:#fff;background:#9aa0a6;` +
          `border-radius:${labelBelow ? "0 0 4px 4px" : "4px 4px 0 0"};pointer-events:none;z-index:8;`;
        surface.appendChild(line);
        surface.appendChild(tag);
      };
      mk(bodyTop, "Header", true);
      if (bodyBottom > 0) mk(bodyBottom, "Footer", false);
    }
  }

  attach(): void {
    const addedTrailingParagraph = ensureParagraphAfterTerminalBlock(this.host.doc);
    if (this.host.history) {
      this.host.history.getCaret = () =>
        this.caret ? { t: this.caret.t, offset: this.caret.offset } : null;
      this.host.history.setCaret = (t, offset) => {
        this.caret = { t, run: this.caret?.run ?? ({} as Caret["run"]), offset };
      };
      this.host.history.applyTextChanges = (changes) => {
        for (const t of changes) if (!this.syncTextModel(t)) return false;
        return true;
      };
    }
    const c = this.host.container;
    c.tabIndex = 0;
    c.style.outline = "none";
    c.addEventListener("mousedown", this.onGripMouseDown, true);
    c.addEventListener("pointerdown", this.onModel3DPointerDown, true);
    c.addEventListener("mouseup", this.onMouseUp);
    c.addEventListener("dxw-model3d-rotate", this.onModel3DRotate as EventListener);
    c.addEventListener("keydown", this.onKeyDown);
    c.appendChild(this.imeEl);
    this.imeEl.addEventListener("compositionstart", this.onCompositionStart);
    this.imeEl.addEventListener("compositionupdate", this.onCompositionUpdate);
    this.imeEl.addEventListener("compositionend", this.onCompositionEnd);
    c.addEventListener("copy", this.onCopy);
    c.addEventListener("cut", this.onCut);
    c.addEventListener("paste", this.onPaste);
    c.addEventListener("contextmenu", this.onContextMenu);
    c.addEventListener("dragover", this.onDragOver);
    c.addEventListener("drop", this.onDrop);
    this.applyHfChrome();
    // A document that opens under tracked-changes protection records from
    // the first keystroke, and shows what it records.
    if (this.trackingEnforced()) this.setSuggesting(true);
    if (addedTrailingParagraph) this.host.rerender();
  }

  detach(): void {
    if (this.host.history) this.host.history.applyTextChanges = null;
    const c = this.host.container;
    c.removeEventListener("mousedown", this.onGripMouseDown, true);
    c.removeEventListener("pointerdown", this.onModel3DPointerDown, true);
    c.removeEventListener("mouseup", this.onMouseUp);
    c.removeEventListener("dxw-model3d-rotate", this.onModel3DRotate as EventListener);
    c.removeEventListener("keydown", this.onKeyDown);
    this.imeEl.removeEventListener("compositionstart", this.onCompositionStart);
    this.imeEl.removeEventListener("compositionupdate", this.onCompositionUpdate);
    this.imeEl.removeEventListener("compositionend", this.onCompositionEnd);
    this.imeEl.remove();
    this.imeOverlay?.remove();
    c.removeEventListener("copy", this.onCopy);
    c.removeEventListener("cut", this.onCut);
    c.removeEventListener("paste", this.onPaste);
    c.removeEventListener("contextmenu", this.onContextMenu);
    c.removeEventListener("dragover", this.onDragOver);
    c.removeEventListener("drop", this.onDrop);
    this.dismissTextContextMenu();
    this.dismissSuggestionPopover();
    this.dismissTableToolbar();
    this.setDrawingTool(null);
    this.deselectInkGroup();
    this.hideCaret();
  }

  private drawingTool: DrawingTool | null = null;

  /** Activate or leave freehand drawing mode. */
  setDrawingTool(tool: DrawingTool | null): void {
    if (tool) this.deselectInkGroup();
    this.drawingTool = tool
      ? tool.kind === "eraser"
        ? { kind: "eraser", size: tool.size }
        : tool.kind === "lasso"
          ? { kind: "lasso" }
          : { kind: tool.kind === "highlighter" ? "highlighter" : "pen", color: tool.color, width: tool.width }
      : null;
    if (this.drawingTool) {
      const kind = this.drawingTool.kind ?? "pen";
      ensureDrawingCursorStyle();
      this.host.container.dataset.dxwDrawingTool = kind;
      this.host.container.style.setProperty("--dxw-drawing-cursor", drawingCursor(kind));
    } else {
      delete this.host.container.dataset.dxwDrawingTool;
      this.host.container.style.removeProperty("--dxw-drawing-cursor");
    }
    document.dispatchEvent(new CustomEvent("dxw-drawing-tool", { detail: this.drawingTool }));
  }

  getDrawingTool(): DrawingTool | null {
    return this.drawingTool ? { ...this.drawingTool } : null;
  }

  /** Source XML for the selected image, shape, chart, or drawing. */
  getSelectedDrawingSource(): XmlElement | null {
    return this.selectedImage?.src ?? null;
  }

  getSelectedChartData() {
    const src = this.selectedImage?.src;
    if (!src) return null;
    return this.host.getHandle()?.drawings.find((binding) => binding.item.src === src)?.item.chartData ?? null;
  }

  getSelectedSmartArtData() {
    const src = this.selectedImage?.src;
    if (!src) return null;
    return this.host.getHandle()?.drawings.find((binding) => binding.item.src === src)?.item.smartArtData ?? null;
  }

  getSelectedSmartArtTextFormat(): SmartArtTextFormat | null {
    const src = this.selectedImage?.src;
    if (!src || this.getSelectedObjectContext()?.kind !== "smartArt") return null;
    return smartArtTextFormat(this.host.doc, src, this.selectedSmartArtNodeIndex ?? 0);
  }

  setSelectedSmartArtTextFormat(patch: Partial<SmartArtTextFormat>): boolean {
    const src = this.selectedImage?.src;
    if (!src || this.getSelectedObjectContext()?.kind !== "smartArt") return false;
    if (this.refuses("content", [])) return false;
    const current = smartArtTextFormat(this.host.doc, src, this.selectedSmartArtNodeIndex ?? 0);
    if (!current) return false;
    const nodeIndex = this.selectedSmartArtNodeIndex;
    this.host.history?.checkpoint();
    if (!setSmartArtTextFormat(this.host.doc, src, { ...current, ...patch }, nodeIndex ?? undefined)) return false;
    this.host.rerender();
    this.reselectImage(src, undefined, nodeIndex);
    return true;
  }

  getSelectedObjectContext(): SelectedObjectContext | null {
    const selected = this.selectedImage;
    if (!selected) return null;
    // Inline objects have no z-order: the arrange commands only exist for
    // floating (anchored) drawings, so the context carries floatingness and
    // availableObjectCommands withholds them otherwise (matrix finding: the
    // Arrange buttons were live-but-dead for every inline default insert).
    const floating = isFloatingDrawing(selected.src);
    if (selected.kind === "image") {
      return { kind: selected.el.dataset.dxwModel3d ? "model3d" : "image", canEditText: false, floating };
    }
    const binding = this.host.getHandle()?.drawings.find((item) => item.item.src === selected.src);
    if (binding?.item.smartArtData) {
      return {
        kind: "smartArt",
        canEditText: this.selectedSmartArtNodeIndex !== null,
        smartArtNodeSelected: this.selectedSmartArtNodeIndex !== null,
        smartArtNodeIndex: this.selectedSmartArtNodeIndex ?? undefined,
        floating,
      };
    }
    if (binding?.item.chartData) return { kind: "chart", canEditText: false, floating };
    const kind = isDrawingLine(selected.src) ? "line" : "shape";
    return {
      kind,
      canEditText: kind === "shape" && !!binding?.item.textboxStory && !isDrawingWordArt(selected.src),
      floating,
    };
  }

  runSelectedObjectCommand(command: SelectedObjectCommand): boolean {
    const selected = this.selectedImage;
    const context = this.getSelectedObjectContext();
    if (!selected || !context) return false;
    if (this.refuses("content", [])) return false;
    const { src, el } = selected;
    const selectedSmartArtNodeIndex = this.selectedSmartArtNodeIndex;
    const reselect = () => this.reselectImage(src, undefined, selectedSmartArtNodeIndex);
    // Collab: object commands must ride the wire (the A17 pattern — local
    // apply is the canonical intent function with the same args, then the
    // intent is emitted). Commands with no wire form are honest no-ops in
    // collab mode rather than silent local-only divergences.
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    const collabTarget = inCollab ? this.drawingIntentTarget(src) : null;
    if (inCollab && collabTarget === null) return false; // unaddressable object
    if (command === "delete") {
      this.deleteSelectedImage(); // collab-aware: emits removeDrawing
      return true;
    }
    if (command === "bringForward" || command === "sendBackward") {
      return this.arrangeSelectedObject(command === "bringForward" ? "bringToFront" : "sendToBack");
    }
    if (command.startsWith("wrap")) {
      const mode = command === "wrapInline" ? "inline"
        : command === "wrapSquare" ? "square"
          : command === "wrapTopAndBottom" ? "topAndBottom"
            : command === "wrapBehind" ? "behind" : "none";
      this.host.history?.checkpoint();
      if (collabTarget !== null) {
        // Canonical form: no layout-derived overlap position (it reads THIS
        // window's binding geometry and would diverge the replicas).
        if (!setImageWrap(this.host.doc, src, mode)) return false;
        this.host.onIntent?.({ kind: "setImageWrap", ...collabTarget, mode });
        this.host.rerender(undefined, "global");
        reselect();
        return true;
      }
      const handle = this.host.getHandle();
      const binding = selected.kind === "image"
        ? handle?.images.find((item) => item.item.src === src)
        : handle?.drawings.find((item) => item.item.src === src);
      const marginLeft = this.host.doc.sections[0]?.props.marginLeft ?? 96;
      const position = binding ? { x: binding.item.x - marginLeft, y: 0 } : undefined;
      if (!setImageWrap(this.host.doc, src, mode, position)) return false;
      this.host.rerender(undefined, "global");
      reselect();
      return true;
    }
    if (command.startsWith("autofit")) {
      const mode = command === "autofitResizeShape" ? "resizeShape"
        : command === "autofitShrinkText" ? "shrinkText" : "none";
      this.host.history?.checkpoint();
      // The scale is left off: it is a:normAutofit's cache and Word neither
      // computes nor applies one (probe-shapefit).
      if (!setDrawingTextFit(this.host.doc, src, mode)) return false;
      if (collabTarget !== null) this.host.onIntent?.({ kind: "setDrawingTextFit", ...collabTarget, mode });
      // resizeShape changes the frame height, which reflows wrapped body text.
      this.host.rerender(undefined, "global");
      reselect();
      return true;
    }
    if (command === "crop") {
      // A toggle: pressing Crop again leaves the mode with whatever the
      // handle drags already committed.
      if (this.cropSession) {
        this.exitCropMode();
        return true;
      }
      return this.enterCropMode();
    }
    if (command === "size") {
      void requestNumberPairDialog(this.host.container, {
        title: "Exact size",
        firstLabel: "Width (pixels)",
        secondLabel: "Height (pixels)",
        value: {
          first: Math.round(parseFloat(el.style.width) || 0),
          second: Math.round(parseFloat(el.style.height) || 0),
        },
        min: 1,
        step: 1,
      }).then((next) => {
        if (!next) return;
        this.host.history?.checkpoint();
        if (resizeDrawing(this.host.doc, src, next.first, next.second)) {
          if (collabTarget !== null) {
            this.host.onIntent?.({ kind: "resizeDrawing", ...collabTarget, widthPx: next.first, heightPx: next.second });
          }
          this.host.rerender();
          reselect();
        }
      });
      return true;
    }
    if (command === "position") {
      void requestNumberPairDialog(this.host.container, {
        title: "Page position",
        firstLabel: "X (pixels)",
        secondLabel: "Y (pixels)",
        value: {
          first: Math.round(parseFloat(el.style.left) || 0),
          second: Math.round(parseFloat(el.style.top) || 0),
        },
        step: 1,
      }).then((next) => {
        if (!next) return;
        this.host.history?.checkpoint();
        if (!isFloatingDrawing(src)) {
          if (collabTarget !== null) {
            setImageWrap(this.host.doc, src, "square");
            this.host.onIntent?.({ kind: "setImageWrap", ...collabTarget, mode: "square" });
          } else {
            setImageWrap(this.host.doc, src, "square", { x: 0, y: 0 });
          }
        }
        const r = el.getBoundingClientRect();
        if (this.placeFloatingOnPage(src, collabTarget, next.first, next.second, { x: r.left, y: r.top })) {
          reselect();
        }
      });
      return true;
    }
    if (command === "rotate") {
      if (!["shape", "line", "image", "model3d"].includes(context.kind)) return false;
      void requestTextInputDialog(this.host.container, {
        title: "Rotation",
        label: "Degrees clockwise",
        value: String(drawingRotation(src)),
        inputType: "number",
        step: 1,
      }).then((next) => {
        if (next === null) return;
        const degrees = parseFloat(next);
        if (!Number.isFinite(degrees)) return;
        this.host.history?.checkpoint();
        if (setDrawingRotation(this.host.doc, src, degrees)) {
          if (collabTarget !== null) {
            this.host.onIntent?.({ kind: "setDrawingRotation", ...collabTarget, degrees });
          }
          this.host.rerender(undefined, "global");
          reselect();
        }
      });
      return true;
    }
    if (command === "altText") {
      if (context.kind !== "image" && context.kind !== "model3d") return false;
      void requestTextInputDialog(this.host.container, {
        title: "Alternative text",
        label: "Describe this object for screen readers",
        value: imageAltText(src),
      }).then((next) => {
        if (next === null) return;
        this.host.history?.checkpoint();
        if (setImageAltText(this.host.doc, src, next)) {
          if (collabTarget !== null) {
            this.host.onIntent?.({ kind: "setImageAltText", ...collabTarget, alt: next });
          }
          this.host.rerender();
          reselect();
        }
      });
      return true;
    }
    if (command === "editText") {
      if (!context.canEditText) return false;
      if (context.kind === "smartArt" && selectedSmartArtNodeIndex !== null) {
        this.editSmartArtNodeText(src, selectedSmartArtNodeIndex);
        return true;
      }
      const binding = this.host.getHandle()?.drawings.find((item) => item.item.src === src);
      if (!binding) return false;
      const rect = binding.el.getBoundingClientRect();
      this.enterTextboxStory(src, rect.left + rect.width / 2, rect.top + rect.height / 2);
      return true;
    }
    if (command === "fill") {
      if (context.kind !== "shape" && context.kind !== "smartArt") return false;
      void requestColorDialog(this.host.container, {
        title: "Fill",
        value: context.kind === "smartArt"
          ? smartArtFillColor(this.host.doc, src, selectedSmartArtNodeIndex ?? 0)
          : drawingFillColor(src),
        allowNone: true,
      }).then((next) => {
        if (next === undefined) return;
        this.host.history?.checkpoint();
        const changed = context.kind === "smartArt"
          ? setSmartArtFill(this.host.doc, src, next, selectedSmartArtNodeIndex ?? undefined)
          : setDrawingFill(this.host.doc, src, next);
        if (changed) {
          if (collabTarget !== null) {
            this.host.onIntent?.(
              context.kind === "smartArt"
                ? { kind: "setSmartArtFill", ...collabTarget, color: next, nodeIndex: selectedSmartArtNodeIndex ?? undefined }
                : { kind: "setDrawingFill", ...collabTarget, color: next },
            );
          }
          this.host.rerender();
          reselect();
        }
      });
      return true;
    }
    if (command === "outline" || command === "lineStyle") {
      if ((command === "outline" && context.kind !== "shape") || (command === "lineStyle" && context.kind !== "line")) return false;
      const style = drawingLineStyle(src) ?? { color: "#000000", width: 0.75, dash: "solid" as const };
      const title = command === "lineStyle" ? "Line style" : "Outline";
      void requestLineStyleDialog(this.host.container, {
        color: style.color,
        width: style.width,
        style: style.dash,
      }, title).then((next) => {
        if (!next) return;
        this.host.history?.checkpoint();
        if (setDrawingLineStyle(this.host.doc, src, next.color, next.width, next.style)) {
          if (collabTarget !== null) {
            this.host.onIntent?.({ kind: "setDrawingLineStyle", ...collabTarget, color: next.color, widthPx: next.width, dash: next.style });
          }
          this.host.rerender();
          reselect();
        }
      });
      return true;
    }
    if (command === "reset3d") {
      if (context.kind !== "model3d") return false;
      const rotation = { x: 0, y: 0, z: 0 };
      this.host.history?.checkpoint();
      if (!setModel3DRotation(this.host.doc, src, rotation)) return false;
      if (collabTarget !== null) {
        this.host.onIntent!(
          operationBody("setModel3DRotation", collabTarget.runId, {
            ...(collabTarget.objectIndex !== undefined ? { objectIndex: collabTarget.objectIndex } : {}),
            rotation,
          }),
        );
      }
      this.host.rerender(undefined, "local");
      reselect();
      return true;
    }
    return false;
  }

  /** Whether Layout's contextual object commands currently have a target. */
  hasSelectedObject(): boolean {
    return this.selectedImage !== null || this.selectedInkGroup !== null;
  }

  private notifyObjectSelection(): void {
    document.dispatchEvent(new CustomEvent("dxw-object-selection", { detail: this.hasSelectedObject() }));
  }

  /** Restore an object selection after a render replaced its DOM element. */
  reselectDrawing(src: XmlElement): void {
    this.reselectImage(src);
  }

  /** Arrange the selected image, shape, or lassoed ink like Word's Layout ribbon. */
  arrangeSelectedObject(action: ObjectArrangeAction): boolean {
    const group = this.selectedInkGroup;
    const selected = this.selectedImage;
    if (!group && !selected) return false;
    if (this.refuses("content", [])) return false;
    // Collab: ink-group arranging mutates several sources from THIS window's
    // overlay geometry — no wire form yet; honest no-op instead of a silent
    // local-only divergence. (Ink is disabled in the collab toolbar anyway.)
    if (group && this.host.onIntent && this.host.doc.stableIds) return false;
    this.host.history?.checkpoint();
    let changed = false;

    if (group) {
      if (action.startsWith("align")) {
        const page = group.overlay.closest(".dxw-page") as HTMLElement | null;
        const surface = page?.firstElementChild as HTMLElement | null;
        const pageW = parseFloat(surface?.style.width ?? "") || this.host.doc.sections[0]?.props.pageWidth || 816;
        const pageH = parseFloat(surface?.style.height ?? "") || this.host.doc.sections[0]?.props.pageHeight || 1056;
        const x = parseFloat(group.overlay.style.left) || 0;
        const y = parseFloat(group.overlay.style.top) || 0;
        const w = parseFloat(group.overlay.style.width) || 0;
        const h = parseFloat(group.overlay.style.height) || 0;
        const targetX = action === "alignLeft" ? 0 : action === "alignCenter" ? (pageW - w) / 2 : action === "alignRight" ? pageW - w : x;
        const targetY = action === "alignTop" ? 0 : action === "alignMiddle" ? (pageH - h) / 2 : action === "alignBottom" ? pageH - h : y;
        for (const src of group.sources) changed = adjustFloatingPosition(this.host.doc, src, targetX - x, targetY - y) || changed;
      } else if (action === "bringToFront" || action === "sendToBack") {
        for (const src of group.sources) changed = setDrawingOrder(this.host.doc, src, action === "bringToFront" ? "front" : "back") || changed;
      }
      if (changed) {
        this.host.rerender(undefined, "global");
        this.reselectInkGroup(group.sources);
      }
      return changed;
    }

    const src = selected!.src;
    const rect = selected!.el.getBoundingClientRect();
    const near = { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
    // Collab: arrange actions ride the wire — local apply is the canonical
    // intent function with the same args, then the intent is emitted (the
    // A17 pattern). Emission requires an addressable carrier run.
    const collabTarget = this.host.onIntent && this.host.doc.stableIds ? this.drawingIntentTarget(src) : null;
    const inCollab = this.host.onIntent !== undefined && this.host.doc.stableIds !== undefined;
    if (inCollab && collabTarget === null) return false; // unaddressable: honest no-op
    if (action.startsWith("align")) {
      const page = selected!.el.closest(".dxw-page") as HTMLElement | null;
      const surface = page?.firstElementChild as HTMLElement | null;
      const pageW = parseFloat(surface?.style.width ?? "") || this.host.doc.sections[0]?.props.pageWidth || 816;
      const pageH = parseFloat(surface?.style.height ?? "") || this.host.doc.sections[0]?.props.pageHeight || 1056;
      const x = parseFloat(selected!.el.style.left) || 0;
      const y = parseFloat(selected!.el.style.top) || 0;
      const w = parseFloat(selected!.el.style.width) || 0;
      const h = parseFloat(selected!.el.style.height) || 0;
      const targetX = action === "alignLeft" ? 0 : action === "alignCenter" ? (pageW - w) / 2 : action === "alignRight" ? pageW - w : x;
      const targetY = action === "alignTop" ? 0 : action === "alignMiddle" ? (pageH - h) / 2 : action === "alignBottom" ? pageH - h : y;
      if (!isFloatingDrawing(src)) {
        if (collabTarget !== null) {
          setImageWrap(this.host.doc, src, "square");
          this.host.onIntent?.({ kind: "setImageWrap", ...collabTarget, mode: "square" });
        } else {
          setImageWrap(this.host.doc, src, "square", { x: 0, y: 0 });
        }
      }
      changed = this.placeFloatingOnPage(src, collabTarget, targetX, targetY, near);
    } else if (action === "rotateLeft" || action === "rotateRight") {
      const degrees = drawingRotation(src) + (action === "rotateRight" ? 90 : -90);
      changed = setDrawingRotation(this.host.doc, src, degrees);
      if (changed && collabTarget !== null) {
        this.host.onIntent?.({ kind: "setDrawingRotation", ...collabTarget, degrees });
      }
    } else {
      const order = action === "bringToFront" ? "front" : "back";
      changed = setDrawingOrder(this.host.doc, src, order);
      if (changed && collabTarget !== null) {
        this.host.onIntent?.({ kind: "setDrawingOrder", ...collabTarget, order });
      }
    }
    if (changed) {
      this.host.rerender(undefined, "global");
      this.reselectImage(src, near);
    }
    return changed;
  }

  // ---------- clipboard ----------

  /** Selection text in LOGICAL (source) order, newlines at paragraph
   * boundaries — so copied bidi/RTL text isn't mirror-reversed. */
  private selectionText(): string {
    return selectionTextLogical(this.host.doc, this.getSelectionSegments());
  }

  private onCopy = (e: ClipboardEvent): void => {
    const text = this.selectionText();
    if (!text) return;
    e.preventDefault();
    e.clipboardData?.setData("text/plain", text);
    const blocks = selectionClipboardBlocks(this.host.doc, this.getSelectionSegments());
    if (blocks.length > 0) {
      const html = clipboardBlocksHtml(blocks);
      e.clipboardData?.setData("text/html", html);
    } else {
      const div = document.createElement("div");
      div.textContent = text;
      e.clipboardData?.setData("text/html", div.innerHTML);
    }
  };

  private onCut = (e: ClipboardEvent): void => {
    const text = this.selectionText();
    if (!text || this.refuses()) return;
    e.preventDefault();
    e.clipboardData?.setData("text/plain", text);
    const blocks = selectionClipboardBlocks(this.host.doc, this.getSelectionSegments());
    if (blocks.length > 0) {
      const html = clipboardBlocksHtml(blocks);
      e.clipboardData?.setData("text/html", html);
    } else {
      const div = document.createElement("div");
      div.textContent = text;
      e.clipboardData?.setData("text/html", div.innerHTML);
    }
    this.host.history?.checkpoint();
    this.removeSelectedText();
    this.commit();
  };

  private onPaste = (e: ClipboardEvent): void => {
    const text = e.clipboardData?.getData("text/plain");
    if (!this.caret && !this.hasSelection()) return;
    if (this.refuses()) return;
    if (!this.suggesting) {
      const html = e.clipboardData?.getData("text/html") ?? "";
      const sp = this.host.doc.sections[0]?.props;
      const width = sp ? sp.pageWidth - sp.marginLeft - sp.marginRight : 624;
      const blocks = htmlClipboardBlocks(html, width);
      if (blocks.length > 0) {
        e.preventDefault();
        this.pasteBlocks(blocks, html.length > 50_000 || blocks.length > 200);
        return;
      }
    }
    if (!text) return;
    e.preventDefault();
    this.pasteText(text);
  };

  /** Insert clipboard text at the caret. Newlines split into paragraph breaks;
   * both text and the new marks route through the suggesting-aware cores so
   * paste in suggesting mode records w:ins. One checkpoint + one commit —
   * except in a room, where each line is its own wire edit (see below). */
  private pasteText(text: string): void {
    const hadSelection = this.hasSelection();
    const chunks = text.replace(/\r\n?/g, "\n").split("\n");
    if (this.host.onIntent && this.host.doc.stableIds) {
      // Collab: plain-text paste reached the document through the NON-emitting
      // cores below (insertPlainTextParagraphs splices the paragraphs by hand;
      // insertTextCore is the core insert without its intent), so every
      // Cmd+V of plain text forked the room. It now runs on the same emitting
      // primitives typing and Enter use. That is one commit per line rather
      // than one for the paste — the cost of a wire edit per created
      // paragraph, and the same shape as click-and-type's collab path.
      // SUGGESTING rides the same loop: insertText records the tracked w:ins
      // exactly like typing, and splitParagraphNoHistory emits the tracked
      // paragraph split — the multiline expansion handles the paragraph parts.
      // (Suggesting paste used to be refused outright in a session.)
      this.host.history?.checkpoint();
      if (hadSelection) this.removeSelectedText();
      if (!this.caret) return;
      for (let i = 0; i < chunks.length; i++) {
        if (i > 0) this.splitParagraphNoHistory();
        if (!this.caret) break;
        if (chunks[i]) this.insertText(chunks[i]);
      }
      return;
    }
    this.host.history?.checkpoint();
    if (hadSelection) this.removeSelectedText();
    if (!this.caret) return;
    const large = text.length > 50_000 || chunks.length > 200;
    if (!this.suggesting && chunks.length > 1) {
      this.insertPlainTextParagraphs(chunks);
      this.commit(false, large ? "background" : "global");
      return;
    }
    for (let i = 0; i < chunks.length; i++) {
      if (i > 0) this.splitParagraphCore();
      if (!this.caret) break;
      if (chunks[i]) this.insertTextCore(chunks[i]);
    }
    const textOnly = !hadSelection && !this.suggesting && chunks.length === 1 && !!this.caret;
    this.commit(textOnly, large ? "background" : "local");
  }

  /** Insert a multi-paragraph plain-text paste with one tree splice. Repeating
   * splitParagraphCore for every newline turns a large paste into thousands of
   * full parent-tree walks and can exhaust the page before layout starts. */
  private insertPlainTextParagraphs(chunks: string[]): void {
    const caret = this.caret;
    if (!caret || chunks.length < 2 || checkboxStateElement(caret.run, caret.t)) return;
    const rEl = this.host.doc.findParentOf(caret.t);
    if (!rEl || localName(rEl.name) !== "r") return;
    let pEl: XmlElement | undefined = this.host.doc.findParentOf(rEl);
    while (pEl && localName(pEl.name) !== "p") pEl = this.host.doc.findParentOf(pEl);
    if (!pEl) return;
    const parent = this.host.doc.findParentOf(pEl);
    if (!parent) return;
    const runIdx = pEl.children.indexOf(rEl);
    const textIdx = rEl.children.indexOf(caret.t);
    if (runIdx === -1 || textIdx === -1) return;

    const w = pEl.name.includes(":") ? pEl.name.slice(0, pEl.name.indexOf(":") + 1) : "";
    const rPr = rEl.children.find((node) => localName(node.name) === "rPr");
    const pPr = pEl.children.find((node) => localName(node.name) === "pPr");
    const suffix = caret.t.text.slice(caret.offset);
    const afterRunChildren = rEl.children.slice(textIdx + 1);
    caret.t.text = caret.t.text.slice(0, caret.offset) + chunks[0];
    rEl.children = rEl.children.slice(0, textIdx + 1);

    const makeTextRun = (value: string): { run: XmlElement; text: XmlElement } => {
      const t = {
        name: caret.t.name,
        attrs: { ...caret.t.attrs, "xml:space": "preserve" },
        text: value,
        children: [],
      } satisfies XmlElement;
      return {
        text: t,
        run: {
          name: rEl.name,
          attrs: { ...rEl.attrs },
          text: "",
          children: [...(rPr ? [cloneXml(rPr)] : []), t],
        },
      };
    };
    const makeParagraph = (run: XmlElement): XmlElement => {
      const newPPr = pPr ? cloneXml(pPr) : undefined;
      if (newPPr) newPPr.children = newPPr.children.filter((node) => localName(node.name) !== "sectPr");
      return {
        name: pEl.name,
        attrs: {},
        text: "",
        children: [...(newPPr ? [newPPr] : []), run],
      };
    };

    const inserted: XmlElement[] = [];
    for (let i = 1; i < chunks.length - 1; i++) inserted.push(makeParagraph(makeTextRun(chunks[i]).run));
    const last = makeTextRun(chunks[chunks.length - 1] + suffix);
    last.run.children.push(...afterRunChildren);
    const moved = pEl.children.slice(runIdx + 1);
    const finalParagraph = makeParagraph(last.run);
    finalParagraph.children.push(...moved);
    pEl.children = pEl.children.slice(0, runIdx + 1);
    inserted.push(finalParagraph);
    parent.children.splice(parent.children.indexOf(pEl) + 1, 0, ...inserted);
    this.caret = { t: last.text, run: caret.run, offset: chunks[chunks.length - 1].length, bias: "end" };
  }

  /** The stable id of the paragraph a paste would split, read BEFORE the paste
   * touches anything so an unaddressable target can decline cleanly. */
  private pasteAnchorId(): number | null {
    const ids = this.host.doc.stableIds;
    if (!ids) return null;
    const t = this.caret?.t ?? this.getSelectionSegments().find((seg) => seg.t)?.t;
    const paragraph = t ? paragraphOf(this.host.doc, t) : null;
    return (paragraph ? ids.idOf(paragraph) : undefined) ?? null;
  }

  /**
   * Paste rich blocks at the caret with Word's FRAGMENT semantics: a leading
   * simple-text paragraph fragment joins the caret paragraph inline, middle
   * blocks stand alone between the split halves, and a trailing fragment
   * joins the moved tail — so a one-paragraph paste lands entirely inline
   * (no split, no stranded empty paragraph), which is what Word does.
   * Fragments an inline insert cannot express (tables, breaks, drawings)
   * keep the block-level splice.
   *
   * Collab: rich paste was a LOCAL-ONLY mutation — the whole fragment landed
   * on the pasting replica and nothing rode the wire, so one paste forked the
   * room permanently. Every part of the paste now emits: the delete of any
   * replaced selection (removeSelectedText), insertText/formatRun/formatRange
   * for the inline fragments (see insertInlineSpans), the split, and a
   * pasteBlocks carrying the same XML this replica just spliced plus carried
   * ids for every p/tbl/r in it, so every replica ends with the same tree AND
   * the same id table. Honest no-op: when the target paragraph has no stable
   * id, the caret is not id-addressable, or the split does not happen, the
   * paste does nothing rather than mutating this replica alone.
   */
  private pasteBlocks(blocks: XmlElement[], background: boolean): void {
    const doc = this.host.doc;
    const ids = doc.stableIds;
    const inCollab = !!(this.host.onIntent && ids);
    if (inCollab && this.pasteAnchorId() === null) return;
    this.host.history?.checkpoint();
    if (this.hasSelection()) this.removeSelectedText();
    if (!this.caret) return;

    const destProps = this.caret.run?.props ?? {};
    const head = inlinePasteSpans(blocks[0], destProps);
    if (blocks.length === 1 && head) {
      // Single-paragraph fragment: entirely inline at the caret.
      this.insertInlineSpans(head);
      this.commit(false, background ? "background" : "global");
      return;
    }
    const tailSpans = blocks.length > 1 ? inlinePasteSpans(blocks[blocks.length - 1], destProps) : null;
    const middles = blocks.slice(head ? 1 : 0, blocks.length - (tailSpans ? 1 : 0));

    const splitPos = inCollab ? this.encodeCaretForIntent() : null;
    if (inCollab && !splitPos) return;
    const headT = this.caret.t;
    const headOffset = this.caret.offset;
    const split = this.splitParagraphCore();
    if (!this.caret || (inCollab && !split)) return;
    if (ids && split && splitPos && this.host.onIntent) {
      // Carried ids for the new paragraph and its moved-tail run, exactly as
      // Enter's emitting split does — the allocation MUST come from the
      // connection's disjoint block, or two clients mint the same id.
      const alloc = this.host.allocIds?.(2) ?? [];
      const newBlockId = ids.assign(split.after, alloc[0]);
      const newRunEl = split.after.children.find((c) => localName(c.name) === "r");
      this.host.onIntent({
        kind: "splitParagraph",
        at: splitPos,
        newBlockId,
        newRunId: newRunEl ? ids.assign(newRunEl, alloc[1]) : newBlockId,
      });
    }
    if (split && head) {
      // First fragment: its runs join the caret paragraph at the split point.
      this.caret = { t: headT, run: this.caret.run, offset: headOffset, bias: "end" };
      this.insertInlineSpans(head);
    }
    const tail = split ? split.after : paragraphOf(doc, this.caret.t);
    const parent = tail ? doc.findParentOf(tail) : undefined;
    if (!tail || !parent) return;
    const afterBlockId = ids && split ? ids.idOf(split.before) : undefined;
    if (inCollab && afterBlockId === undefined) return;
    const spliced = split ? middles : blocks;
    const copies = spliced.map(cloneXml);
    if (copies.length) {
      const tracked = inCollab ? this.trackedNodeSet() : null;
      parent.children.splice(parent.children.indexOf(tail), 0, ...copies);
      if (tracked && afterBlockId !== undefined && this.host.onIntent) {
        const nodeIds = this.host.allocIds?.(copies.reduce(trackedNodeCount, 0)) ?? [];
        this.assignFreshTrackedIds(tracked, nodeIds);
        this.host.onIntent({
          kind: "pasteBlocks",
          afterBlockId,
          blocksXml: copies.map((block) => serializeXml(block)).join(""),
          nodeIds,
        });
      }
    }
    if (split && tailSpans) {
      // Last fragment: its runs join the tail the split moved down.
      const tailT = firstTextOf(split.after);
      if (tailT) {
        this.caret = { t: tailT, run: this.caret.run, offset: 0 };
        this.insertInlineSpans(tailSpans);
      }
    } else {
      for (let i = copies.length - 1; i >= 0; i--) {
        const t = lastTextOf(copies[i]);
        if (!t) continue;
        this.caret = { t, run: this.caret.run, offset: t.text.length, bias: "end" };
        break;
      }
    }
    this.commit(false, background ? "background" : "global");
  }

  /**
   * Insert simple-text spans inline at the caret, each span carrying the run
   * patch that reproduces its source character formatting (null = the
   * destination formatting already matches). One text splice, then one
   * run-format per formatted span — applied through the SAME core mutations
   * the collab apply path runs (applyInsertText, applyRunFormat) and emitted
   * as the matching insertText / formatRun / formatRange intents with carried
   * piece ids, so a replica replaying the emission converges byte-for-byte
   * with this one. Caller owns history and commit.
   */
  private insertInlineSpans(spans: InlinePasteSpan[]): void {
    const caret = this.caret;
    if (!caret || checkboxStateElement(caret.run, caret.t)) return;
    const whole = spans.map((span) => span.text).join("");
    if (!whole) return;
    const doc = this.host.doc;
    const ids = doc.stableIds;
    const inCollab = !!(this.host.onIntent && ids);
    const at = inCollab ? this.encodeCaretForIntent() : null;
    if (inCollab && !at) return; // honest no-op: caret not id-addressable
    const insT = caret.t;
    const insStart = caret.offset;
    this.insertTextCore(whole);
    if (at) this.host.onIntent?.({ kind: "insertText", at, text: whole });
    // Chain the formatted spans through the run splits applyRunFormat makes:
    // `cur` is the (w:t, local offset) where the REMAINING inserted text
    // begins. Every patch was computed against the destination formatting the
    // whole insertion inherited, so unformatted spans just stay in place.
    let cur = { t: insT, offset: insStart };
    for (const span of spans) {
      if (!span.text) continue;
      const end = cur.offset + span.text.length;
      if (!span.patch) {
        cur = { t: cur.t, offset: end };
        continue;
      }
      const rEl = doc.findParentOf(cur.t);
      const pEl = rEl ? doc.findParentOf(rEl) : undefined;
      if (!rEl || localName(rEl.name) !== "r" || !pEl || localName(pEl.name) !== "p") {
        cur = { t: cur.t, offset: end };
        continue;
      }
      const runLen = runWireLength(rEl);
      const wireStart = wireOffsetOf(rEl, cur.t, cur.offset);
      const blockId = ids?.idOf(pEl);
      const runId = ids?.idOf(rEl);
      if (wireStart === null || (inCollab && (blockId === undefined || runId === undefined))) {
        cur = { t: cur.t, offset: end };
        continue;
      }
      const wireEnd = wireStart + span.text.length;
      const patch = span.patch as Record<string, unknown>;
      const seg: SelectionSegment = {
        run: { type: "run", props: {}, content: [], src: rEl, srcParent: pEl } as Run,
        t: cur.t,
        start: cur.offset,
        end,
        props: {},
      };
      const soleT = rEl.children.filter((c) => localName(c.name) === "t").length === 1;
      if (wireStart === 0 && wireEnd === runLen && soleT) {
        // The span covers the whole run: format it in place (no split, run id
        // preserved) — the same decision applyRunFormat takes, mirrored so
        // the emission matches the local mutation exactly.
        applyRunFormat(doc, [seg], span.patch);
        if (inCollab) this.host.onIntent?.({ kind: "formatRun", blockId: blockId!, runId: runId!, patch });
        cur = { t: cur.t, offset: end };
        continue;
      }
      const hasBefore = wireStart > 0;
      const hasAfter = wireEnd < runLen;
      const alloc = inCollab ? this.host.allocIds?.((hasBefore ? 1 : 0) + 1 + (hasAfter ? 1 : 0)) ?? [] : [];
      let k = 0;
      const beforeId = hasBefore ? alloc[k++] : undefined;
      const middleId = alloc[k++];
      const afterId = hasAfter ? alloc[k++] : undefined;
      const formatted = applyRunFormat(doc, [seg], span.patch);
      const middleT = formatted[0]?.t;
      const middleRun = middleT ? doc.findParentOf(middleT) : undefined;
      const container = middleRun ? doc.findParentOf(middleRun) : undefined;
      if (!middleT || !middleRun || !container) break; // text landed; stop formatting
      const mIdx = container.children.indexOf(middleRun);
      if (inCollab && ids && middleId !== undefined) {
        // Re-key the local pieces to the carried ids — the same walk the
        // canonical apply performs, so every replica addresses them alike.
        const isRun = (el: XmlElement | undefined): boolean => !!el && localName(el.name) === "r";
        ids.reassign(middleRun, middleId);
        if (hasBefore && beforeId !== undefined && isRun(container.children[mIdx - 1])) {
          ids.reassign(container.children[mIdx - 1], beforeId);
        }
        if (hasAfter && afterId !== undefined && isRun(container.children[mIdx + 1])) {
          ids.reassign(container.children[mIdx + 1], afterId);
        }
        this.host.onIntent?.({
          kind: "formatRange",
          blockId: blockId!,
          runId: runId!,
          start: wireStart,
          end: wireEnd,
          patch,
          beforeId,
          middleId,
          afterId,
        });
      }
      if (hasAfter) {
        const afterRun = container.children[mIdx + 1];
        const afterT = afterRun?.children.find((c) => localName(c.name) === "t");
        if (!afterT) break;
        cur = { t: afterT, offset: 0 };
      } else {
        cur = { t: middleT, offset: middleT.text.length };
      }
    }
    this.caret = { t: cur.t, run: caret.run, offset: cur.offset, bias: "end" };
  }

  // ---------- table drag-move and resize ----------

  private suppressNextMouseUp = false;
  private tableToolbar: HTMLDivElement | null = null;

  private dismissTableToolbar(): void {
    this.tableToolbar?.remove();
    this.tableToolbar = null;
  }

  private showTableToolbar(grip: GripBinding): void {
    this.dismissTableToolbar();
    const surface = grip.el.parentElement;
    if (!surface) return;
    const tblPr = grip.item.tbl.children.find((child) => localName(child.name) === "tblPr");
    const floating = tblPr?.children.some((child) => localName(child.name) === "tblpPr") === true;
    const bar = document.createElement("div");
    bar.dataset.dxwTableToolbar = "1";
    bar.setAttribute("role", "toolbar");
    bar.setAttribute("aria-label", "Table text wrapping");
    bar.style.cssText =
      `position:absolute;left:${Math.max(0, grip.item.x)}px;top:${Math.max(0, grip.item.y1 - 34)}px;` +
      "display:flex;align-items:center;gap:2px;padding:3px;background:#fff;border:1px solid #dadce0;" +
      "border-radius:5px;box-shadow:0 2px 8px rgba(0,0,0,.18);pointer-events:auto;" +
      "font:11px system-ui,sans-serif;white-space:nowrap;z-index:2147483647;";
    const label = document.createElement("span");
    label.textContent = "Text wrapping";
    label.style.cssText = "padding:0 5px;color:#5f6368;";
    bar.appendChild(label);
    for (const [wrapping, text] of [["none", "None"], ["around", "Around"]] as const) {
      const button = document.createElement("button");
      const active = wrapping === "around" ? floating : !floating;
      button.type = "button";
      button.textContent = text;
      button.title = wrapping === "none"
        ? "Keep the table in normal document flow"
        : "Let document text wrap around the positioned table";
      button.setAttribute("aria-pressed", String(active));
      button.style.cssText =
        `border:1px solid ${active ? "#8ab4f8" : "transparent"};border-radius:4px;padding:3px 7px;` +
        `cursor:pointer;color:${active ? "#174ea6" : "#3c4043"};font-weight:${active ? "600" : "400"};` +
        `background:${active ? "#d2e3fc" : "transparent"};`;
      button.addEventListener("mousedown", (event) => {
        event.preventDefault();
        event.stopPropagation();
      });
      button.addEventListener("click", (event) => {
        event.stopPropagation();
        if (active) {
          this.dismissTableToolbar();
          return;
        }
        const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
        const cellParagraphId = inCollab ? this.tableParagraphId(grip.item.tbl) : null;
        if (inCollab && cellParagraphId === null) return;
        this.host.history?.checkpoint();
        const op = {
          kind: "textWrapping" as const,
          wrapping,
          xPx: grip.item.x,
          yPx: grip.item.y1,
        };
        const changed = setTableTextWrapping(
          this.host.doc,
          grip.item.tbl,
          op.wrapping,
          op.xPx,
          op.yPx,
        );
        this.dismissTableToolbar();
        if (!changed) return;
        if (inCollab && cellParagraphId !== null) {
          this.host.onIntent?.({ kind: "tableOp", cellParagraphId, op });
        }
        this.host.rerender(undefined, "global");
        this.positionCaret();
      });
      bar.appendChild(button);
    }
    surface.appendChild(bar);
    this.tableToolbar = bar;
  }

  private onGripMouseDown = (e: MouseEvent): void => {
    const target = e.target as HTMLElement;
    if (this.tableToolbar?.contains(target)) {
      this.suppressNextMouseUp = true;
      return;
    }
    if (this.wordArtTextEditor?.input.contains(target)) return;
    if (this.smartArtTextEditor?.input.contains(target)) return;
    // While protection restricts where the user edits, the pointer selects
    // text and fills in check boxes; objects, ink and table grips stay put.
    if (this.refuses("content", [])) {
      if (this.startCheckboxInteraction(e, target)) return;
      this.dismissTableToolbar();
      this.beginSelectionDrag(e);
      return;
    }
    if (this.startInkGroupInteraction(e, target)) return;
    if (this.startInkInteraction(e, target)) return;
    if (this.startCheckboxInteraction(e, target)) return;
    if (this.startWordArtInteraction(e, target)) return;
    if (this.startTextboxTextInteraction(e, target)) return;
    if (this.startImageInteraction(e, target)) return;
    const gripEl = target.closest?.("[data-dxw-grip]") as HTMLElement | null;
    if (!gripEl) {
      this.dismissTableToolbar();
      this.beginSelectionDrag(e);
      return;
    }
    const handle = this.host.getHandle();
    const grip = handle?.grips.find((binding) => binding.el === gripEl);
    if (!grip) return;
    e.preventDefault();
    e.stopPropagation();
    // The container receives this drag's mouseup before the document listener
    // below. Arm the suppression now so that release is consumed, then clear
    // it in onUp; otherwise the next real click is discarded.
    this.suppressNextMouseUp = true;

    const isCol = grip.item.axis === "col";
    const isMove = grip.item.axis === "move";
    const surface = grip.el.parentElement!;
    const guide = document.createElement("div");
    guide.style.position = "absolute";
    guide.style.zIndex = "20";
    guide.style.pointerEvents = "none";
    if (isCol) {
      guide.style.background = "#1a73e8";
      guide.style.left = `${grip.item.x}px`;
      guide.style.top = `${grip.item.y1}px`;
      guide.style.width = "1.5px";
      guide.style.height = `${grip.item.y2 - grip.item.y1}px`;
    } else if (!isMove) {
      guide.style.background = "#1a73e8";
      guide.style.left = `${grip.item.x}px`;
      guide.style.top = `${grip.item.y1}px`;
      guide.style.width = `${(grip.item.x2 ?? grip.item.x) - grip.item.x}px`;
      guide.style.height = "1.5px";
    } else {
      guide.style.left = `${grip.item.x}px`;
      guide.style.top = `${grip.item.y1}px`;
      guide.style.width = `${(grip.item.x2 ?? grip.item.x) - grip.item.x}px`;
      guide.style.height = `${grip.item.y2 - grip.item.y1}px`;
      guide.style.boxSizing = "border-box";
      guide.style.border = "1.5px dashed #1a73e8";
      guide.style.background = "rgba(26,115,232,.08)";
    }
    surface.appendChild(guide);

    const zoom = this.host.zoom ?? 1;
    const startX = e.clientX;
    const startY = e.clientY;
    const pages = Array.from(handle?.root.querySelectorAll<HTMLElement>(".dxw-page") ?? []);
    const sourcePage = surface.parentElement as HTMLElement | null;
    const sourcePageIndex = sourcePage ? pages.indexOf(sourcePage) : -1;
    const sourceRect = surface.getBoundingClientRect();
    const pointerOffsetX = (startX - sourceRect.left) / zoom - grip.item.x;
    const pointerOffsetY = (startY - sourceRect.top) / zoom - grip.item.y1;
    let dx = 0;
    let dy = 0;
    let targetPageIndex = sourcePageIndex;
    let targetX = grip.item.x;
    let targetY = grip.item.y1;
    let pointerX = startX;
    let pointerY = startY;
    let scrollParent = surface.parentElement;
    while (scrollParent) {
      const style = getComputedStyle(scrollParent);
      if (/(auto|scroll)/.test(style.overflowY) && scrollParent.scrollHeight > scrollParent.clientHeight) break;
      scrollParent = scrollParent.parentElement;
    }
    scrollParent ??= document.scrollingElement as HTMLElement | null;
    const updateMove = (clientX: number, clientY: number) => {
      dx = (clientX - startX) / zoom;
      dy = (clientY - startY) / zoom;
      if (isMove) {
        const width = (grip.item.x2 ?? grip.item.x) - grip.item.x;
        const height = grip.item.y2 - grip.item.y1;
        let targetSurface = surface;
        let bestDistance = Infinity;
        for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
          const candidate = pages[pageIndex].firstElementChild as HTMLElement | null;
          if (!candidate) continue;
          const rect = candidate.getBoundingClientRect();
          const distX =
            clientX < rect.left ? rect.left - clientX : clientX > rect.right ? clientX - rect.right : 0;
          const distY =
            clientY < rect.top ? rect.top - clientY : clientY > rect.bottom ? clientY - rect.bottom : 0;
          const distance = distX * distX + distY * distY;
          if (distance >= bestDistance) continue;
          bestDistance = distance;
          targetSurface = candidate;
          targetPageIndex = pageIndex;
        }
        const targetRect = targetSurface.getBoundingClientRect();
        const maxX = Math.max(0, targetRect.width / zoom - width);
        const maxY = Math.max(0, targetRect.height / zoom - height);
        targetX = Math.max(0, Math.min((clientX - targetRect.left) / zoom - pointerOffsetX, maxX));
        targetY = Math.max(0, Math.min((clientY - targetRect.top) / zoom - pointerOffsetY, maxY));
        dx = targetX - grip.item.x;
        dy = targetY - grip.item.y1;
        if (guide.parentElement !== targetSurface) targetSurface.appendChild(guide);
        guide.style.left = `${targetX}px`;
        guide.style.top = `${targetY}px`;
      } else if (isCol) {
        guide.style.left = `${grip.item.x + dx}px`;
      } else {
        guide.style.top = `${grip.item.y1 + dy}px`;
      }
    };
    const onMove = (me: MouseEvent) => {
      pointerX = me.clientX;
      pointerY = me.clientY;
      updateMove(pointerX, pointerY);
    };
    let autoScrollFrame: number | undefined;
    const autoScroll = () => {
      if (isMove && scrollParent) {
        const isDocumentScroll = scrollParent === document.documentElement || scrollParent === document.body;
        const rect = isDocumentScroll ? { top: 0, bottom: window.innerHeight } : scrollParent.getBoundingClientRect();
        const margin = 48;
        const amount =
          pointerY < rect.top + margin
            ? -Math.min(28, Math.ceil(rect.top + margin - pointerY))
            : pointerY > rect.bottom - margin
              ? Math.min(28, Math.ceil(pointerY - (rect.bottom - margin)))
              : 0;
        if (amount !== 0) {
          const before = scrollParent.scrollTop;
          scrollParent.scrollTop += amount;
          if (scrollParent.scrollTop !== before) updateMove(pointerX, pointerY);
        }
      }
      autoScrollFrame = requestAnimationFrame(autoScroll);
    };
    autoScrollFrame = requestAnimationFrame(autoScroll);
    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      if (autoScrollFrame !== undefined) cancelAnimationFrame(autoScrollFrame);
      guide.remove();
      this.suppressNextMouseUp = false;
      const delta = isCol ? dx : dy;
      const changed = isMove ? targetPageIndex !== sourcePageIndex || Math.hypot(dx, dy) >= 1 : Math.abs(delta) >= 1;
      if (!changed && isMove) {
        this.showTableToolbar(grip);
        this.focusText();
        return;
      }
      if (changed) {
        // Collab: table drags must ride the wire — these were silent
        // LOCAL-ONLY mutations (user repro: column/row resize and table
        // moves never synced). All the mutation inputs are plain data, so
        // the same call replicates exactly; an unaddressable table (no
        // id-tracked paragraph) is an honest no-op instead of a fork.
        const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
        const cellParagraphId = inCollab ? this.tableParagraphId(grip.item.tbl) : null;
        if (inCollab && cellParagraphId === null) return;
        this.host.history?.checkpoint();
        const bodyTop = parseFloat(sourcePage?.dataset.bodyTop ?? "");
        const preservePageStart =
          isMove &&
          sourcePage !== null &&
          sourcePageIndex > 0 &&
          Number.isFinite(bodyTop) &&
          Math.abs(grip.item.y1 - bodyTop) <= 1;
        const pageDelta = targetPageIndex - sourcePageIndex;
        // Clamp to the wire's floor so the local call and the validated
        // intent always agree.
        const rowHeightPx = Math.max(1, (grip.item.rowHeightPx ?? 0) + dy);
        const ok = isMove
          ? moveTableTo(
              this.host.doc,
              grip.item.tbl,
              targetX,
              targetY,
              preservePageStart,
              pageDelta,
            )
          : isCol
            ? resizeTableColumn(this.host.doc, grip.item.tbl, grip.item.boundary, dx, grip.item.renderedWidths)
            : resizeTableRow(this.host.doc, grip.item.tbl, grip.item.boundary, rowHeightPx);
        if (ok) {
          if (inCollab && cellParagraphId !== null) {
            this.host.onIntent?.(
              isMove
                ? { kind: "moveTable", cellParagraphId, xPx: targetX, yPx: targetY, preservePageStart, pageDelta }
                : isCol
                  ? { kind: "resizeTableColumn", cellParagraphId, boundary: grip.item.boundary, deltaPx: dx, renderedWidths: grip.item.renderedWidths }
                  : operationBody("resizeTableRow", cellParagraphId, { rowIdx: grip.item.boundary, heightPx: rowHeightPx }),
            );
          }
          this.host.rerender(undefined, isMove ? "global" : "local");
          if (isMove) {
            const movedGrip = this.host.getHandle()?.grips.find(
              (candidate) => candidate.item.axis === "move" && candidate.item.tbl === grip.item.tbl,
            );
            if (movedGrip) this.showTableToolbar(movedGrip);
          }
          this.positionCaret();
        }
      }
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  };

  private startInkInteraction(e: MouseEvent, target: HTMLElement): boolean {
    if (!this.drawingTool || e.button !== 0 || this.inHeaderFooter) return false;
    const tool = this.drawingTool;
    const page = target.closest?.(".dxw-page") as HTMLElement | null;
    const surface = page?.firstElementChild as HTMLElement | null;
    if (!page || !surface || !surface.contains(target)) return false;
    const zoom = this.host.zoom ?? 1;
    const rect = surface.getBoundingClientRect();
    const localY = (e.clientY - rect.top) / zoom;
    const bodyTop = parseFloat(page.dataset.bodyTop ?? "0");
    const bodyBottom = parseFloat(page.dataset.bodyBottom ?? "0");
    // Keep the header/footer bands available for their double-click entry
    // gesture even while a drawing tool is armed.
    if (localY < bodyTop || localY > bodyBottom) return false;
    this.deselectInkGroup();
    if (tool.kind === "eraser") return this.startInkEraser(e, page, tool.size);
    if (tool.kind === "lasso") return this.startInkLasso(e, page, surface);
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    this.deselectImage();
    this.deselectWordArt();
    this.hideCaret();

    const pointAt = (clientX: number, clientY: number) => ({
      x: Math.max(0, Math.min((clientX - rect.left) / zoom, rect.width / zoom)),
      y: Math.max(0, Math.min((clientY - rect.top) / zoom, rect.height / zoom)),
    });
    const points = [pointAt(e.clientX, e.clientY)];
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.style.cssText = "position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;z-index:20";
    const line = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
    line.setAttribute("fill", "none");
    line.setAttribute("stroke", tool.color);
    line.setAttribute("stroke-width", String(tool.width));
    if (tool.kind === "highlighter") line.setAttribute("stroke-opacity", "0.45");
    line.setAttribute("stroke-linecap", "round");
    line.setAttribute("stroke-linejoin", "round");
    svg.appendChild(line);
    surface.appendChild(svg);
    const paint = () => line.setAttribute("points", points.map((point) => `${point.x},${point.y}`).join(" "));
    paint();

    const onMove = (move: MouseEvent) => {
      const point = pointAt(move.clientX, move.clientY);
      const last = points[points.length - 1];
      if (Math.hypot(point.x - last.x, point.y - last.y) < 1) return;
      points.push(point);
      paint();
    };
    const onUp = (up: MouseEvent) => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      this.suppressNextMouseUp = false;
      svg.remove();
      const finalPoint = pointAt(up.clientX, up.clientY);
      const last = points[points.length - 1];
      if (Math.hypot(finalPoint.x - last.x, finalPoint.y - last.y) >= 1) points.push(finalPoint);
      if (points.length < 2) return;
      const anchor = this.nearestCaret(e.clientX, e.clientY, "body") ?? this.nearestCaret(up.clientX, up.clientY, "body");
      if (!anchor) return;
      const paragraph = paragraphOf(this.host.doc, anchor.t);
      const dirtyBlock = topLevelBlockOf(this.host.doc, anchor.t) ?? paragraph ?? undefined;
      this.host.history?.checkpoint();
      if (insertInkAt(this.host.doc, anchor.t, points, tool.color, tool.width, tool.kind === "highlighter" ? 0.45 : 1, false)) {
        const reparsed = paragraph ? this.host.doc.reparseBodyParagraph(paragraph) : null;
        if (reparsed) {
          invalidateParagraphSignature(paragraph!);
          this.host.rerender(dirtyBlock, "local", anchor.t);
        } else {
          this.host.doc.refresh();
          this.host.rerender(undefined, "global");
        }
      }
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
    return true;
  }

  private startInkLasso(e: MouseEvent, page: HTMLElement, surface: HTMLElement): boolean {
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    this.deselectImage();
    this.deselectWordArt();
    this.hideCaret();

    const zoom = this.host.zoom ?? 1;
    const rect = surface.getBoundingClientRect();
    const pointAt = (clientX: number, clientY: number) => ({
      x: Math.max(0, Math.min((clientX - rect.left) / zoom, rect.width / zoom)),
      y: Math.max(0, Math.min((clientY - rect.top) / zoom, rect.height / zoom)),
    });
    const points = [pointAt(e.clientX, e.clientY)];
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.style.cssText = "position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;z-index:20";
    const polygon = document.createElementNS("http://www.w3.org/2000/svg", "polygon");
    polygon.setAttribute("fill", "rgba(26,115,232,.08)");
    polygon.setAttribute("stroke", "#1a73e8");
    polygon.setAttribute("stroke-width", "1.5");
    polygon.setAttribute("stroke-dasharray", "5 4");
    svg.appendChild(polygon);
    surface.appendChild(svg);
    const paint = () => polygon.setAttribute("points", points.map((point) => `${point.x},${point.y}`).join(" "));
    paint();
    const onMove = (move: MouseEvent) => {
      const point = pointAt(move.clientX, move.clientY);
      const last = points[points.length - 1];
      if (Math.hypot(point.x - last.x, point.y - last.y) < 2) return;
      points.push(point);
      paint();
    };
    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      this.suppressNextMouseUp = false;
      svg.remove();
      this.setDrawingTool(null);
      const selected = points.length >= 3
        ? (this.host.getHandle()?.drawings ?? []).filter((binding) =>
            binding.item.ink &&
            binding.el.closest(".dxw-page") === page &&
            pointInPolygon({
              x: binding.item.x + binding.item.width / 2,
              y: binding.item.y + binding.item.height / 2,
            }, points),
          )
        : [];
      if (selected.length > 0) this.selectInkGroup(selected);
      else this.focusText();
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
    return true;
  }

  private startInkEraser(e: MouseEvent, page: HTMLElement, size: number): boolean {
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    this.deselectImage();
    this.deselectWordArt();
    this.hideCaret();

    const erased = new Set<XmlElement>();
    const radius = Math.max(size, 4) / 2;
    const mark = (clientX: number, clientY: number) => {
      for (const binding of this.host.getHandle()?.drawings ?? []) {
        if (!binding.item.ink || binding.el.closest(".dxw-page") !== page) continue;
        const rect = binding.el.getBoundingClientRect();
        if (
          clientX >= rect.left - radius && clientX <= rect.right + radius &&
          clientY >= rect.top - radius && clientY <= rect.bottom + radius
        ) {
          erased.add(binding.item.src);
          binding.el.style.outline = "2px solid rgba(220, 38, 38, .65)";
        }
      }
    };
    mark(e.clientX, e.clientY);
    const onMove = (move: MouseEvent) => mark(move.clientX, move.clientY);
    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      this.suppressNextMouseUp = false;
      if (erased.size === 0) return;
      // Erasing rides no wire form. deleteSelectedImage emits removeDrawing
      // for ONE addressed drawing; a stroke sweep removes several at once,
      // and each removal shifts the content indices of any later stroke in
      // the same run, so the addresses would have to be recomputed between
      // emissions. Honest no-op until that exists. The Draw ribbon is gated
      // off in a room, but setDrawingTool is public api — which is exactly
      // how the model3D/onlineVideo/embeddedObject forks were reachable.
      if (this.host.onIntent && this.host.doc.stableIds) return;
      this.host.history?.checkpoint();
      let changed = false;
      for (const src of erased) changed = removeDrawingRun(this.host.doc, src) || changed;
      if (changed) {
        this.host.doc.refresh();
        this.host.rerender(undefined, "global");
      }
      this.focusText();
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
    return true;
  }

  /** Track a potential drag-selection from a text mousedown. */
  private beginSelectionDrag(e: MouseEvent): void {
    if (e.button !== 0) return;
    this.pendingFormat = null; // clicking moves the caret: pending format dies
    const anchor = this.caretFromPoint(e.clientX, e.clientY) ?? this.nearestCaret(e.clientX, e.clientY);
    if (!anchor) return;
    // Respect the header/footer gate for selection too, in both directions:
    // no selecting hf text from body mode, no selecting dimmed body text
    // while editing a header/footer.
    if (!this.inActiveRegion(anchor.t)) return;
    let dragging = false;
    // Coalesce mousemoves to one update per frame — hit-testing and
    // repainting on every event lags badly on large documents.
    let raf = 0;
    let lastX = 0;
    let lastY = 0;
    const update = () => {
      raf = 0;
      const focus = this.caretFromPoint(lastX, lastY) ?? this.nearestCaret(lastX, lastY);
      if (!focus) return;
      // The selection never crosses the body/header-footer boundary: a drag
      // from body text that wanders over a footer keeps its last valid
      // focus instead of grabbing (and exposing to deletion) hf content.
      if (!this.inActiveRegion(focus.t)) return;
      if (!dragging && (focus.t !== anchor.t || focus.offset !== anchor.offset)) {
        dragging = true;
        this.dragSelecting = true;
      }
      if (dragging) {
        this.hideCaret();
        this.selectedAll = false;
        this.selection = {
          anchor: { t: anchor.t, offset: anchor.offset },
          focus: { t: focus.t, offset: focus.offset },
        };
        this.paintSelection();
      }
    };
    const onMove = (me: MouseEvent) => {
      lastX = me.clientX;
      lastY = me.clientY;
      if (!raf) raf = requestAnimationFrame(update);
    };
    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      // Apply the final pointer position so the selection never trails it.
      if (raf) {
        cancelAnimationFrame(raf);
        update();
      }
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  }

  /** Select the whole paragraph containing the caret (triple-click). */
  private selectParagraphAt(caret: Caret): void {
    const pEl = paragraphOf(this.host.doc, caret.t);
    if (!pEl) return;
    const first = firstTextOf(pEl);
    const last = lastTextOf(pEl);
    if (!first || !last) return;
    this.hideCaret();
    this.selectedAll = false;
    this.selection = {
      anchor: { t: first, offset: 0 },
      focus: { t: last, offset: last.text.length },
    };
    this.paintSelection();
    this.notifySelection();
  }

  /** Manual word selection on double-click (native selection is disabled). */
  private selectWordAt(caret: Caret): void {
    const text = caret.t.text;
    let s = caret.offset;
    let e = caret.offset;
    const isWord = (ch: string) => /[^\s]/.test(ch);
    while (s > 0 && isWord(text[s - 1])) s--;
    while (e < text.length && isWord(text[e])) e++;
    if (e > s) {
      this.hideCaret();
      this.selectedAll = false;
      this.selection = { anchor: { t: caret.t, offset: s }, focus: { t: caret.t, offset: e } };
      this.paintSelection();
      this.notifySelection();
    }
  }

  /** First footnote source w:t of note `id` (document order), or null. */
  private noteFirstT(id: number): XmlElement | null {
    const scan = (blocks: ReturnType<DocxDocument["footnotes"]["get"]> | undefined): XmlElement | null => {
      for (const b of blocks ?? []) {
        if (b.type === "paragraph") {
          for (const c of b.children) {
            for (const r of c.type === "run" ? [c] : c.runs) {
              for (const rc of r.content) if (rc.kind === "text" && rc.srcT) return rc.srcT;
            }
          }
        } else {
          for (const row of b.rows) for (const cell of row.cells) {
            const f = scan(cell.blocks);
            if (f) return f;
          }
        }
      }
      return null;
    };
    return scan(this.host.doc.footnotes.get(id));
  }

  /** Double-click-a-reference navigation: place the caret at the start of
   * footnote `id`'s content and scroll it into view. */
  private jumpToFootnote(id: number): boolean {
    const t = this.noteFirstT(id);
    if (!t) return false;
    const b = this.host.getHandle()?.bindings.find((bd) => bd.item.src?.t === t);
    if (!b?.item.src) return false;
    this.inHeaderFooter = false;
    this.hfPage = null;
    this.clearSelection();
    this.caret = { t, run: b.item.src.run, offset: 0 };
    this.positionCaret();
    this.focusText();
    this.caretEl.scrollIntoView({ block: "center" });
    return true;
  }

  // ---------- drop-position indicator ----------

  private dropIndicator: HTMLElement | null = null;
  private dropIndicatorRaf = 0;

  /** Blue insertion bar at the caret position nearest (x, y), like Docs.
   * Coalesced to one hit-test per frame — dragover fires per pointer event. */
  private showDropIndicator(x: number, y: number): void {
    this.dropIndicatorX = x;
    this.dropIndicatorY = y;
    if (this.dropIndicatorRaf) return;
    this.dropIndicatorRaf = requestAnimationFrame(() => {
      this.dropIndicatorRaf = 0;
      this.placeDropIndicator(this.dropIndicatorX, this.dropIndicatorY);
    });
  }

  private dropIndicatorX = 0;
  private dropIndicatorY = 0;

  private placeDropIndicator(x: number, y: number): void {
    const dest = this.caretFromPoint(x, y) ?? this.nearestCaret(x, y);
    const handle = this.host.getHandle();
    if (!dest || !handle) {
      this.hideDropIndicator();
      return;
    }
    const binding = handle.bindings.find((b) => {
      const src = b.item.src;
      return src?.t === dest.t && dest.offset >= src.offset && dest.offset <= src.offset + b.item.text.length;
    });
    if (!binding) {
      this.hideDropIndicator();
      return;
    }
    const surface = binding.el.parentElement!;
    let px = binding.item.x;
    const textNode = deepTextNode(binding.el);
    if (textNode) {
      try {
        const rg = document.createRange();
        rg.setStart(textNode, Math.min(dest.offset - binding.item.src!.offset, binding.item.text.length));
        rg.collapse(true);
        const zoom = this.host.zoom ?? 1;
        px = (rg.getBoundingClientRect().left - surface.getBoundingClientRect().left) / zoom;
      } catch {
        /* fall back to span start */
      }
    }
    if (!this.dropIndicator) {
      this.dropIndicator = document.createElement("div");
      this.dropIndicator.style.cssText =
        "position:absolute;width:2.5px;background:#1a73e8;border-radius:1px;pointer-events:none;z-index:30;";
    }
    if (this.dropIndicator.parentElement !== surface) surface.appendChild(this.dropIndicator);
    this.dropIndicator.style.left = `${px - 1}px`;
    this.dropIndicator.style.top = `${binding.item.lineTop}px`;
    this.dropIndicator.style.height = `${binding.item.lineHeight}px`;
  }

  private hideDropIndicator(): void {
    if (this.dropIndicatorRaf) {
      cancelAnimationFrame(this.dropIndicatorRaf);
      this.dropIndicatorRaf = 0;
    }
    this.dropIndicator?.remove();
    this.dropIndicator = null;
  }

  // ---------- OS drag-and-drop images ----------

  private onDragOver = (e: DragEvent): void => {
    if (e.dataTransfer?.types.includes("Files")) {
      e.preventDefault();
      e.dataTransfer.dropEffect = "copy";
      this.showDropIndicator(e.clientX, e.clientY);
    }
  };

  private onDrop = (e: DragEvent): void => {
    this.hideDropIndicator();
    const file = Array.from(e.dataTransfer?.files ?? []).find((f) => f.type.startsWith("image/"));
    if (!file) return;
    e.preventDefault();
    const dest = this.caretFromPoint(e.clientX, e.clientY) ?? this.nearestCaret(e.clientX, e.clientY);
    if (!dest || this.refuses("content", [dest.t])) return;
    const dropX = this.surfaceX(e.clientX, e.clientY);
    void (async () => {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const bmp = await createImageBitmap(new Blob([bytes.buffer as ArrayBuffer], { type: file.type }));
      const sp = this.host.doc.sections[0]?.props;
      const maxW = sp ? sp.pageWidth - sp.marginLeft - sp.marginRight : 624;
      const scale = Math.min(1, maxW / bmp.width);
      const ext = (file.type.split("/")[1] ?? "png").replace("jpeg", "jpg") === "jpg" ? "jpeg" : (file.type.split("/")[1] ?? "png");
      this.host.history?.checkpoint();
      const relId = this.host.doc.addImageResource(bytes, ext);
      const w = bmp.width * scale;
      const h = bmp.height * scale;
      const drawing = insertImageAt(this.host.doc, dest.t, relId, w, h);
      if (drawing) {
        this.floatIfClipped(drawing, dest.t, h, dropX !== null ? dropX - w / 2 : null);
        this.host.rerender();
      }
      bmp.close();
    })();
  };

  /**
   * Move a floating image by (dx, dy) client px. Like Word, the anchor
   * follows the drag: the image is re-anchored to the first paragraph whose
   * lines it now overlaps, so the wrap exclusion covers every affected line
   * (one-pass layout cannot wrap lines laid out before the anchor).
   */
  private moveFloatingDrawing(binding: ImageBinding | DrawingBinding, dxClient: number, dyClient: number): boolean {
    const doc = this.host.doc;
    const src = binding.item.src;
    if (!src) return false;
    const zoom = this.host.zoom ?? 1;
    const r = binding.el.getBoundingClientRect();
    const newLeftClient = r.left + dxClient;
    const newTopClient = r.top + dyClient;
    let pageEl = (document.elementFromPoint(newLeftClient + r.width / 2, newTopClient + r.height / 2) as HTMLElement | null)
      ?.closest(".dxw-page") as HTMLElement | null;
    if (!pageEl) {
      // Center released in the page gap / past a page edge: use the nearest
      // page so the drop still lands somewhere reachable (Word clamps drags
      // to the page — an image parked past the edge would render clipped or
      // fully invisible and become undraggable).
      let bestD = Infinity;
      for (const p of Array.from(this.host.getHandle()?.root.querySelectorAll<HTMLElement>(".dxw-page") ?? [])) {
        const pr = p.getBoundingClientRect();
        const cx = newLeftClient + r.width / 2;
        const cy = newTopClient + r.height / 2;
        const dx = cx < pr.left ? pr.left - cx : cx > pr.right ? cx - pr.right : 0;
        const dy = cy < pr.top ? pr.top - cy : cy > pr.bottom ? cy - pr.bottom : 0;
        const d = dx * dx + dy * dy;
        if (d < bestD) {
          bestD = d;
          pageEl = p;
        }
      }
    }
    const surface = pageEl?.firstElementChild as HTMLElement | null;
    const handle = this.host.getHandle();
    if (surface && handle) {
      const sourcePage = binding.el.closest(".dxw-page");
      const srect = surface.getBoundingClientRect();
      const pw = srect.width / zoom;
      const ph = srect.height / zoom;
      const h = binding.item.height;
      const w = binding.item.width;
      // Clamp fully onto the page (Word never lets a drag strand an object
      // outside the sheet).
      const x = Math.max(0, Math.min((newLeftClient - srect.left) / zoom, pw - w));
      const y = Math.max(0, Math.min((newTopClient - srect.top) / zoom, ph - h));
      // Anchor to the first line the image now overlaps; when it lands in
      // empty space, to the nearest line above (or below, at a page top) so
      // the anchor still lives on the drop page. Candidates come only from
      // the image's OWN region: a body float dropped over the footer stays
      // anchored in the body, an hf-anchored float stays in its part —
      // crossing parts dangles the picture's part-scoped r:embed rel.
      const imgRegion = this.regionOf(src);
      const isInsideMovingDrawing = (target: XmlElement): boolean => {
        for (let cur: XmlElement | undefined = target; cur; cur = doc.findParentOf(cur)) {
          if (cur === src) return true;
        }
        return false;
      };
      const isBodyStoryText = (target: XmlElement): boolean => {
        for (let cur: XmlElement | undefined = target; cur; cur = doc.findParentOf(cur)) {
          const name = localName(cur.name);
          if (name === "drawing" || name === "pict" || name === "txbxContent") return false;
          if (name === "body") return true;
        }
        return false;
      };
      const crossedBodyPage = imgRegion === "body" && sourcePage !== pageEl;
      let first: TextBinding | null = null;
      let above: TextBinding | null = null;
      let below: TextBinding | null = null;
      for (const b of handle.bindings) {
        if (!b.item.src?.t) continue;
        if (b.el.closest(".dxw-page") !== pageEl) continue;
        const targetT = b.item.src.t as XmlElement;
        if (this.regionOf(targetT) !== imgRegion) continue;
        if (isInsideMovingDrawing(targetT)) continue;
        if (crossedBodyPage && !isBodyStoryText(targetT)) continue;
        if (b.item.lineTop + b.item.lineHeight > y && b.item.lineTop < y + h) {
          if (!first || b.item.lineTop < first.item.lineTop) first = b;
        } else if (b.item.lineTop + b.item.lineHeight <= y) {
          if (!above || b.item.lineTop > above.item.lineTop) above = b;
        } else if (!below || b.item.lineTop < below.item.lineTop) {
          below = b;
        }
      }
      first = first ?? above ?? below;
      if (first?.item.src?.t) {
        const destT = first.item.src.t as XmlElement;
        const pEl = paragraphOf(doc, destT);
        let paraTop = first.item.lineTop;
        if (pEl) {
          for (const b of handle.bindings) {
            if (!b.item.src?.t || b.el.closest(".dxw-page") !== pageEl) continue;
            if (paragraphOf(doc, b.item.src.t as XmlElement) === pEl) {
              paraTop = Math.min(paraTop, b.item.lineTop);
            }
          }
        }
        const sp = doc.sections[0]?.props;
        const moved = moveDrawingTo(doc, src, destT); // no-op when already anchored there
        if (crossedBodyPage && !moved) return false;
        return setFloatingPosition(doc, src, Math.max(0, x - (sp?.marginLeft ?? 96)), y - paraTop);
      }
    }
    // No text under the new position (or off-page): plain offset nudge.
    return adjustFloatingPosition(doc, src, dxClient / zoom, dyClient / zoom);
  }

  /**
   * Put a floating object AT (xPx, yPx) on its page surface — the coordinate
   * space its own CSS position is reported in, and the space every caller
   * here is working in. Renders, and reports whether the object was moved.
   *
   * setFloatingPagePosition alone does not deliver that, and the gap is a
   * read/write asymmetry rather than a rounding error. Callers READ a
   * page-surface number (`el.style.left`, `binding.item.x`) and it WRITES
   * that number as relativeFrom="page" — but the layout resolves a floating
   * anchor from ITS OWN origins: an indented table cell's text area, the
   * anchor paragraph's top. So the object lands displaced by the anchor
   * origin, and `landed = requested + anchorOrigin`.
   *
   * Measured on the Word cover-letter template this was reported against
   * (#153), whose 3D model lives in the sidebar cell: asking Position for
   * (0,0) put the object at (78.800, 389.279) — exactly its anchor origin —
   * and (100,200) put it at (178.800, 589.279). Constant, non-compounding,
   * identical on both routes, and identical whether the number came from the
   * dialog or from a drag. A picture anchored in ordinary body text has
   * origins that coincide with the page's, which is why it lands exactly and
   * hid this.
   *
   * So write, then measure where it landed and correct once. One pass is
   * exact: the residual is the anchor's fixed origin, and none of these
   * callers re-anchors, so it does not move under the correction.
   *
   * The correction rides the wire as another absolute position, which is what
   * keeps it replica-safe: every replica applies the same two writes and ends
   * in the same place. Only the MEASUREMENT reads this window's layout, and it
   * never leaves this window.
   *
   * `near` picks the instance to measure: a header/footer object paints one
   * per page from this src, and the first page's copy is whole pages away —
   * "correcting" against it would fling the object off every sheet.
   */
  private placeFloatingOnPage(
    src: XmlElement,
    target: { runId: number; objectIndex?: number } | null,
    xPx: number,
    yPx: number,
    near?: { x: number; y: number },
  ): boolean {
    if (!setFloatingPagePosition(this.host.doc, src, xPx, yPx)) return false;
    if (target) this.host.onIntent?.({ kind: "setFloatingPagePosition", ...target, xPx, yPx });
    this.host.rerender();
    const handle = this.host.getHandle();
    const landed = nearestInstance(
      [
        ...(handle?.images ?? []).filter((b) => b.item.src === src),
        ...(handle?.drawings ?? []).filter((b) => b.item.src === src),
      ],
      near,
    );
    if (!landed) return true;
    const errX = xPx - (parseFloat(landed.el.style.left) || 0);
    const errY = yPx - (parseFloat(landed.el.style.top) || 0);
    // Half a pixel is under anything anyone can see, and well over the write's
    // own rounding: a position is stored in EMU (1px = 9525), so a round trip
    // costs about three thousandths of a pixel.
    if (Math.hypot(errX, errY) <= 0.5) return true;
    // Deliberately NOT clamped at zero. The corrected number is an offset from
    // the anchor's origin, so any page position left of or above that origin
    // is a negative offset, and clamping would strand the object ON the origin
    // — which is the bug. Keeping the object on the sheet is the caller's job,
    // and the callers already clamp the point they ask for.
    if (!setFloatingPagePosition(this.host.doc, src, xPx + errX, yPx + errY)) return true;
    if (target) {
      this.host.onIntent?.({ kind: "setFloatingPagePosition", ...target, xPx: xPx + errX, yPx: yPx + errY });
    }
    this.host.rerender();
    return true;
  }

  /** Layout-px x of a client point on its page surface, or null off-page. */
  private surfaceX(clientX: number, clientY: number): number | null {
    const pageEl = (document.elementFromPoint(clientX, clientY) as HTMLElement | null)?.closest(".dxw-page");
    const surface = pageEl?.firstElementChild as HTMLElement | null;
    if (!surface) return null;
    const zoom = this.host.zoom ?? 1;
    return (clientX - surface.getBoundingClientRect().left) / zoom;
  }

  /**
   * Word clips content taller than an "exact"-spaced line, so an image that
   * can't fit its destination line is converted to a floating image with
   * square wrap instead of being left inline (pleading paper, line grids).
   * xPx is the desired left edge in page coordinates (null → left margin).
   */
  private floatIfClipped(drawingEl: XmlElement, destT: XmlElement, heightPx: number, xPx: number | null): boolean {
    const exact = exactLineHeightAt(this.host.doc, destT);
    if (exact === null || heightPx <= exact + 0.5) return false;
    const sp = this.host.doc.sections[0]?.props;
    const marginLeft = sp?.marginLeft ?? 96;
    const x = Math.max(0, (xPx ?? marginLeft) - marginLeft);
    return setImageWrap(this.host.doc, drawingEl, "square", { x, y: 0 });
  }

  // ---------- ink group selection ----------

  private selectedInkGroup: { sources: XmlElement[]; bindings: DrawingBinding[]; overlay: HTMLDivElement } | null = null;

  private deselectInkGroup(): void {
    const changed = this.selectedInkGroup !== null;
    this.selectedInkGroup?.overlay.remove();
    this.selectedInkGroup = null;
    if (changed) this.notifyObjectSelection();
  }

  private selectInkGroup(bindings: DrawingBinding[]): void {
    this.deselectInkGroup();
    this.deselectImage();
    this.deselectWordArt();
    const surface = bindings[0]?.el.parentElement;
    if (!surface) return;
    const sources = [...new Set(bindings.map((binding) => binding.item.src))];
    const left = Math.min(...bindings.map((binding) => binding.item.x));
    const top = Math.min(...bindings.map((binding) => binding.item.y));
    const right = Math.max(...bindings.map((binding) => binding.item.x + binding.item.width));
    const bottom = Math.max(...bindings.map((binding) => binding.item.y + binding.item.height));
    const overlay = document.createElement("div");
    overlay.dataset.dxwInkSelection = "1";
    overlay.style.cssText =
      `position:absolute;left:${left}px;top:${top}px;width:${right - left}px;height:${bottom - top}px;` +
      "border:1.5px dashed #1a73e8;background:rgba(26,115,232,.04);box-sizing:border-box;" +
      "cursor:move;z-index:9;";
    surface.appendChild(overlay);
    this.selectedInkGroup = { sources, bindings, overlay };
    this.notifyObjectSelection();
    this.hideCaret();
    this.focusText();
  }

  private reselectInkGroup(sources: XmlElement[]): void {
    const sourceSet = new Set(sources);
    const bindings = (this.host.getHandle()?.drawings ?? []).filter((binding) => binding.item.ink && sourceSet.has(binding.item.src));
    if (bindings.length > 0) this.selectInkGroup(bindings);
    else this.deselectInkGroup();
  }

  private deleteSelectedInkGroup(): void {
    const selected = this.selectedInkGroup;
    if (!selected) return;
    // Several drawings in one gesture, with no wire form — same reasoning as
    // the eraser above.
    if (this.host.onIntent && this.host.doc.stableIds) return;
    this.host.history?.checkpoint();
    this.deselectInkGroup();
    let changed = false;
    for (const src of selected.sources) changed = removeDrawingRun(this.host.doc, src) || changed;
    if (changed) {
      this.host.doc.refresh();
      this.host.rerender(undefined, "global");
    }
    this.focusText();
  }

  private startInkGroupInteraction(e: MouseEvent, target: HTMLElement): boolean {
    const selected = this.selectedInkGroup;
    const overlay = target.closest?.("[data-dxw-ink-selection]") as HTMLElement | null;
    if (!selected || overlay !== selected.overlay || e.button !== 0) return false;
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    const zoom = this.host.zoom ?? 1;
    const startX = e.clientX;
    const startY = e.clientY;
    const left0 = parseFloat(overlay.style.left);
    const top0 = parseFloat(overlay.style.top);
    const surface = overlay.parentElement!;
    const maxX = Math.max(0, parseFloat(surface.style.width) - parseFloat(overlay.style.width));
    const maxY = Math.max(0, parseFloat(surface.style.height) - parseFloat(overlay.style.height));
    let dx = 0;
    let dy = 0;
    const onMove = (move: MouseEvent) => {
      dx = Math.max(-left0, Math.min((move.clientX - startX) / zoom, maxX - left0));
      dy = Math.max(-top0, Math.min((move.clientY - startY) / zoom, maxY - top0));
      overlay.style.left = `${left0 + dx}px`;
      overlay.style.top = `${top0 + dy}px`;
    };
    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      this.suppressNextMouseUp = false;
      if (Math.hypot(dx, dy) < 1) return;
      // Collab: ink-group drags have no wire form — honest no-op (restore
      // the preview) instead of a silent local-only divergence.
      if (this.host.onIntent && this.host.doc.stableIds) {
        this.reselectInkGroup(selected.sources);
        this.focusText();
        return;
      }
      this.host.history?.checkpoint();
      let changed = false;
      for (const src of selected.sources) changed = adjustFloatingPosition(this.host.doc, src, dx, dy) || changed;
      if (changed) {
        this.host.rerender(undefined, "global");
        this.reselectInkGroup(selected.sources);
      }
      this.focusText();
    };
    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
    return true;
  }

  // ---------- images: select, resize, drag-move ----------

  private selectedImage: { el: HTMLElement; src: XmlElement; kind: "image" | "drawing" } | null = null;
  private selectedSmartArtNodeIndex: number | null = null;
  private imageOverlay: HTMLDivElement | null = null;
  private imageToolbar: HTMLDivElement | null = null;
  private wordArtTextEditor: { input: HTMLInputElement; finish: (commit: boolean, reselect: boolean) => void } | null = null;
  private smartArtTextEditor: { input: HTMLInputElement; finish: (commit: boolean, reselect: boolean) => void } | null = null;

  /**
   * The model under an event, resolved from the OBJECT FRAME rather than from
   * the `<model-viewer>` inside it.
   *
   * It used to look for `[data-dxw-model3d-viewer]`, and that broke both
   * gestures at once the moment the viewer became `pointer-events: none`
   * (#147). A `pointer-events: none` element is never an event target, and the
   * frame is the viewer's PARENT, so walking up from the real target could
   * never reach it: selection died, and rotation died with it because the
   * rotate puck is the viewer's SIBLING and was never inside it either.
   *
   * The frame is the right anchor regardless — it is the binding element, and
   * it is what every part of the object is inside.
   */
  private model3DBinding(target: EventTarget | null): ImageBinding | undefined {
    const frame = (target as HTMLElement | null)?.closest?.("[data-dxw-model3d]");
    return frame
      ? this.host.getHandle()?.images.find((binding) => binding.el === frame || binding.el.contains(frame))
      : undefined;
  }

  /** First press selects a model; later presses fall through, so a drag on the
   * body moves the object and the centre puck rotates it. */
  private onModel3DPointerDown = (event: PointerEvent): void => {
    const binding = this.model3DBinding(event.target);
    const src = binding?.item.src;
    if (!binding || !src || this.selectedImage?.src === src) return;
    if ((this.regionOf(src) === "hf") !== this.inHeaderFooter) return;
    event.preventDefault();
    event.stopPropagation();
    this.selectImage(binding.el, src, binding.item);
  };

  private onModel3DRotate = (event: Event): void => {
    const binding = this.model3DBinding(event.target);
    const src = binding?.item.src;
    const detail = (event as CustomEvent<Model3DRotation>).detail;
    if (!binding || !src || !detail || ![detail.x, detail.y, detail.z].every(Number.isFinite)) return;
    event.stopPropagation();
    if (this.refuses("content", [])) return;
    // The model3D toolbar flag only hides INSERTION, so a model already in an
    // opened file is draggable in a room. Address it and emit.
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    const collabTarget = inCollab ? this.drawingIntentTarget(src) : null;
    if (inCollab && collabTarget === null) return; // unaddressable: honest no-op
    const rect = binding.el.getBoundingClientRect();
    const near = { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
    this.host.history?.checkpoint();
    if (!setModel3DRotation(this.host.doc, src, detail)) return;
    if (collabTarget !== null) {
      this.host.onIntent!(
        operationBody("setModel3DRotation", collabTarget.runId, {
          ...(collabTarget.objectIndex !== undefined ? { objectIndex: collabTarget.objectIndex } : {}),
          rotation: detail,
        }),
      );
    }
    this.host.rerender(undefined, "local");
    this.reselectImage(src, near);
  };

  /** First click selects a text box as an object; the second click edits only
   * its story, even when the source shape lives in a header part. */
  private startTextboxTextInteraction(e: MouseEvent, target: HTMLElement): boolean {
    if (e.button !== 0) return false;
    const textEl = target.closest?.("[data-dxw-textbox-story]") as HTMLElement | null;
    if (!textEl) return false;
    const handle = this.host.getHandle();
    const text = handle?.bindings.find((binding) => binding.el === textEl);
    const src = text?.item.textboxStory;
    if (!src) return false;
    if (this.textboxStory === src) {
      if (e.detail < 2) return false;
      e.preventDefault();
      e.stopPropagation();
      this.suppressNextMouseUp = true;
      return true;
    }
    const surface = textEl.parentElement;
    const drawing = handle?.drawings.find(
      (binding) => binding.item.src === src && binding.el.parentElement === surface,
    );
    if (!drawing) return false;
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    if (e.detail >= 2 || this.selectedImage?.src === src) this.enterTextboxStory(src, e.clientX, e.clientY);
    else this.selectImage(drawing.el, src, undefined, "drawing");
    return true;
  }

  private deselectImage(): void {
    const changed = this.selectedImage !== null;
    this.exitCropMode();
    this.wordArtTextEditor?.finish(true, false);
    this.smartArtTextEditor?.finish(true, false);
    this.imageOverlay?.remove();
    this.imageToolbar?.remove();
    this.imageOverlay = null;
    this.imageToolbar = null;
    this.selectedImage = null;
    this.selectedSmartArtNodeIndex = null;
    if (changed) this.notifyObjectSelection();
  }

  /** Re-select the same drawing after a re-render replaced its element.
   * A header/footer drawing paints one instance per page from the same src;
   * `near` (client px) picks the instance the user is actually working on
   * instead of the first page's copy. */
  private reselectImage(
    src: XmlElement,
    near?: { x: number; y: number },
    smartArtNodeIndex: number | null = this.selectedSmartArtNodeIndex,
  ): void {
    const handle = this.host.getHandle();
    if (!handle) return;
    const img = nearestInstance(handle.images.filter((b) => b.item.src === src), near);
    if (img) {
      this.selectImage(img.el, src, img.item);
      return;
    }
    const drw = nearestInstance(handle.drawings.filter((b) => b.item.src === src), near);
    if (drw) this.selectImage(drw.el, src, undefined, "drawing", smartArtNodeIndex);
  }

  /** Selection handle edge length, in px. The handle style below is built from
   * this, so the two cannot drift. */
  private static readonly HANDLE_PX = 9;
  /**
   * The smallest size a RESIZE DRAG may leave an object.
   *
   * THE FLOOR EXISTS SO THE OBJECT REMAINS GRABBABLE. Selection handles are
   * HANDLE_PX square; once an object is smaller than about three handle-widths
   * per axis there is nothing left to aim at, so it can no longer be selected
   * or resized back — the shrink is a ONE-WAY TRIP. `resizeDrawing` has no
   * inverse either (invert.ts covers only insertText/deleteText/
   * splitParagraph/insertImage), so undo cannot rescue it and this floor is
   * the only protection that exists.
   *
   * USER-REPORTED as "the image disappears when I move it": the handles sit on
   * the image's edges, which is exactly where you aim to drag a picture, so a
   * mis-grab collapsed a 624x351 photo to 624x8 in one gesture — measured, and
   * indistinguishable from the image being gone.
   *
   * Derived from the handle size on purpose: making the handles bigger without
   * moving the floor would silently re-open the hole.
   */
  private static readonly MIN_DRAG_SIZE_PX = DocxEditor.HANDLE_PX * 3;

  /** Word-style handle set: corners resize aspect-locked, edges stretch. */
  private static readonly HANDLE_DIRS: [string, number, number][] = [
    ["nw", 0, 0],
    ["n", 0.5, 0],
    ["ne", 1, 0],
    ["e", 1, 0.5],
    ["se", 1, 1],
    ["s", 0.5, 1],
    ["sw", 0, 1],
    ["w", 0, 0.5],
  ];

  private static handleCursor(dir: string): string {
    if (dir === "nw" || dir === "se") return "nwse-resize";
    if (dir === "ne" || dir === "sw") return "nesw-resize";
    if (dir === "n" || dir === "s") return "ns-resize";
    return "ew-resize";
  }

  private selectImage(
    el: HTMLElement,
    src: XmlElement,
    _item?: { x: number; y: number },
    kind: "image" | "drawing" = "image",
    smartArtNodeIndex: number | null = null,
  ): void {
    this.deselectInkGroup();
    this.deselectImage();
    this.hideCaret();
    this.selectedImage = { el, src, kind };
    this.selectedSmartArtNodeIndex = smartArtNodeIndex;
    const overlay = document.createElement("div");
    overlay.dataset.dxwObjectSelection = "1";
    overlay.style.position = "absolute";
    overlay.style.left = el.style.left;
    overlay.style.top = el.style.top;
    overlay.style.width = el.style.width;
    overlay.style.height = el.style.height;
    overlay.style.transform = el.style.transform;
    overlay.style.transformOrigin = el.style.transformOrigin;
    overlay.style.border = "1.5px solid #1a73e8";
    overlay.style.boxSizing = "border-box";
    overlay.style.pointerEvents = "none";
    overlay.style.zIndex = "2147483647";
    if (smartArtNodeIndex !== null) {
      const node = this.host.getHandle()?.drawings
        .find((binding) => binding.item.src === src && binding.el === el)
        ?.item.smartArtNodes?.find((candidate) => candidate.index === smartArtNodeIndex);
      if (node) {
        const nodeOutline = document.createElement("div");
        nodeOutline.dataset.dxwSmartArtNodeSelection = String(node.index);
        nodeOutline.style.cssText =
          `position:absolute;left:${node.x}px;top:${node.y}px;width:${node.width}px;height:${node.height}px;` +
          "box-sizing:border-box;border:2px solid #1a73e8;border-radius:3px;background:rgba(26,115,232,.08);";
        overlay.appendChild(nodeOutline);
      }
    }
    const line = kind === "drawing" && isDrawingLine(src);
    const verticalLine = line && (parseFloat(el.style.height) || 0) > (parseFloat(el.style.width) || 0);
    if (line) {
      const move = document.createElement("div");
      move.dataset.dxwObjectMove = "1";
      move.title = "Drag to move line";
      move.style.cssText = verticalLine
        ? "position:absolute;top:5px;bottom:5px;left:calc(50% - 7px);width:14px;pointer-events:auto;cursor:move;"
        : "position:absolute;left:5px;right:5px;top:calc(50% - 7px);height:14px;pointer-events:auto;cursor:move;";
      overlay.appendChild(move);
    }
    for (const [dir, fx, fy] of DocxEditor.HANDLE_DIRS) {
      if (line && (verticalLine ? dir !== "n" && dir !== "s" : dir !== "e" && dir !== "w")) continue;
      const h = document.createElement("div");
      const corner = dir.length === 2;
      h.style.cssText =
        `position:absolute;width:${DocxEditor.HANDLE_PX}px;height:${DocxEditor.HANDLE_PX}px;background:#fff;border:1.5px solid #1a73e8;` +
        `box-sizing:border-box;border-radius:${corner ? "50%" : "2px"};pointer-events:auto;` +
        `left:calc(${fx * 100}% - 5px);top:calc(${fy * 100}% - 5px);cursor:${DocxEditor.handleCursor(dir)};` +
        `box-shadow:0 1px 2px rgba(0,0,0,.25);`;
      h.dataset.dxwImgHandle = dir;
      overlay.appendChild(h);
    }
    if (el.dataset.dxwModel3d) {
      const move = document.createElement("button");
      move.type = "button";
      move.dataset.dxwObjectMove = "1";
      move.title = "Drag to move 3D object";
      move.setAttribute("aria-label", "Move 3D object");
      move.textContent = "Move";
      move.style.cssText =
        "position:absolute;left:6px;top:6px;border:1px solid #8ab4f8;border-radius:4px;" +
        "padding:3px 7px;background:rgba(255,255,255,.94);color:#174ea6;font:600 11px system-ui,sans-serif;" +
        "pointer-events:auto;cursor:move;box-shadow:0 1px 3px rgba(0,0,0,.2);";
      overlay.appendChild(move);
    }

    // Wrap-mode mini toolbar (Word: Inline / Square / Top and bottom).
    const bar = document.createElement("div");
    bar.style.cssText =
      "position:absolute;display:flex;gap:2px;background:#fff;" +
      "border:1px solid #dadce0;border-radius:5px;box-shadow:0 2px 8px rgba(0,0,0,.18);" +
      "padding:2px;pointer-events:auto;font:11px system-ui,sans-serif;white-space:nowrap;z-index:2147483647;";
    const isFloating = isFloatingDrawing(src);
    const modes: ["inline" | "square" | "topAndBottom" | "none" | "behind", string][] = [
      ["inline", "Inline"],
      ["square", "Wrap"],
      ["topAndBottom", "Top+Bottom"],
      ["none", "In front"],
      ["behind", "Behind"],
    ];
    for (const [mode, label] of modes) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = label;
      const active =
        (mode === "inline" && !isFloating) ||
        (isFloating && this.currentWrap(src) === mode);
      b.setAttribute("aria-pressed", String(active));
      b.style.cssText =
        `border:1px solid ${active ? "#8ab4f8" : "transparent"};border-radius:4px;padding:3px 7px;` +
        `cursor:pointer;color:${active ? "#174ea6" : "#3c4043"};font-weight:${active ? "600" : "400"};` +
        `background:${active ? "#d2e3fc" : "transparent"};`;
      b.addEventListener("mousedown", (me) => {
        me.preventDefault();
        me.stopPropagation();
      });
      b.addEventListener("click", (ce) => {
        ce.stopPropagation();
        const command: SelectedObjectCommand = mode === "inline" ? "wrapInline"
          : mode === "square" ? "wrapSquare"
            : mode === "topAndBottom" ? "wrapTopAndBottom"
              : mode === "behind" ? "wrapBehind" : "wrapFront";
        if (!this.runSelectedObjectCommand(command)) this.deselectImage();
      });
      bar.appendChild(b);
    }
    const sep = document.createElement("span");
    sep.style.cssText = "width:1px;background:#dadce0;margin:2px 2px;";
    bar.appendChild(sep);
    const extra = (label: string, title: string, fn: () => void) => {
      const b = document.createElement("button");
      b.textContent = label;
      b.title = title;
      b.style.cssText = "border:none;border-radius:3px;padding:3px 7px;cursor:pointer;color:#3c4043;background:transparent;";
      b.addEventListener("mousedown", (me) => {
        me.preventDefault();
        me.stopPropagation();
      });
      b.addEventListener("click", (ce) => {
        ce.stopPropagation();
        fn();
      });
      bar.appendChild(b);
    };
    const context = this.getSelectedObjectContext();
    if (context?.kind === "image" || context?.kind === "model3d") {
      extra("Alt", "Alternative text", () => { this.runSelectedObjectCommand("altText"); });
    }
    if (context?.kind === "image") {
      extra("Crop", "Crop to part of the picture", () => { this.runSelectedObjectCommand("crop"); });
    }
    extra("Size", "Exact size (px)", () => { this.runSelectedObjectCommand("size"); });
    extra("Position", "Exact page position (px)", () => { this.runSelectedObjectCommand("position"); });
    const drawingBinding = kind === "drawing"
      ? this.host.getHandle()?.drawings.find((binding) => binding.item.src === src)
      : undefined;
    if (kind === "drawing") {
      const drawingIsLine = isDrawingLine(src);
      if (context?.kind === "shape" || context?.kind === "line") {
        extra("Rotate", "Set rotation (degrees)", () => { this.runSelectedObjectCommand("rotate"); });
      }
      if (!drawingIsLine) {
        if (context?.kind === "shape" || context?.kind === "smartArt") {
          extra(
            context.kind === "smartArt" ? (context.smartArtNodeSelected ? "Node fill" : "Fill all") : "Fill",
            context.kind === "smartArt" ? (context.smartArtNodeSelected ? "Selected SmartArt node fill" : "All SmartArt node fills") : "Shape fill color",
            () => { this.runSelectedObjectCommand("fill"); },
          );
        }
      }
      if (context?.kind === "line") {
        extra("Line style", "Line color, weight, and style", () => { this.runSelectedObjectCommand("lineStyle"); });
      } else if (context?.kind === "shape") {
        extra("Outline", "Outline color, weight, and style", () => { this.runSelectedObjectCommand("outline"); });
      }
      extra("Delete", "Delete shape", () => { this.runSelectedObjectCommand("delete"); });
    }
    if (drawingBinding?.item.textboxStory && !isDrawingWordArt(src)) {
      extra("Edit text", "Edit shape text with the Home font controls", () => { this.runSelectedObjectCommand("editText"); });
    }
    if (context?.kind === "smartArt" && this.selectedSmartArtNodeIndex !== null) {
      extra("Edit text", "Edit selected SmartArt node text", () => { this.runSelectedObjectCommand("editText"); });
    }
    if (kind === "drawing" && isDrawingWordArt(src)) {
      extra("Edit text", "Edit WordArt text", () => this.editDrawingWordArt(src));
    }
    if (kind === "image") {
      extra("Replace", "Replace image\u2026", () => {
        const input = document.createElement("input");
        input.type = "file";
        input.accept = "image/png,image/jpeg,image/gif,image/webp";
        input.addEventListener("change", () => {
          const f = input.files?.[0];
          if (!f) return;
          void f.arrayBuffer().then((buf) => {
            const bytes = new Uint8Array(buf);
            const ext = (f.type.split("/")[1] ?? "png").replace("jpeg", "jpg");
            this.host.history?.checkpoint();
            const relId = this.host.doc.addImageResource(bytes, ext === "jpg" ? "jpeg" : ext);
            if (replaceImageBlip(this.host.doc, src, relId)) this.host.rerender();
          });
        });
        input.click();
        this.deselectImage();
      });
    }
    if (el.dataset.dxwModel3d) {
      extra("Reset 3D", "Reset 3D rotation", () => { this.runSelectedObjectCommand("reset3d"); });
    }
    const surface = el.parentElement!;
    surface.appendChild(overlay);
    const zoom = this.host.zoom ?? 1;
    const surfaceRect = surface.getBoundingClientRect();
    const objectRect = el.getBoundingClientRect();
    bar.style.left = `${(objectRect.left - surfaceRect.left) / zoom}px`;
    bar.style.top = `${(objectRect.top - surfaceRect.top) / zoom - 30}px`;
    surface.appendChild(bar);
    const pageWidth = parseFloat(surface.style.width) || surfaceRect.width / zoom;
    const left = Math.max(0, Math.min(parseFloat(bar.style.left), pageWidth - bar.offsetWidth));
    bar.style.left = `${left}px`;
    this.imageOverlay = overlay;
    this.imageToolbar = bar;
    this.notifyObjectSelection();
    this.focusText();
  }

  // ---------- crop mode ----------

  /**
   * Crop mode: the picture's whole bitmap is drawn DIMMED behind a bright
   * frame showing the part that survives, and the eight handles move that
   * frame's edges instead of the object's size. This is Word's crop idiom.
   *
   * Every measurement here is unzoomed page px in the SURFACE's coordinate
   * space, the same space the renderer positions image elements in.
   */
  private cropSession: {
    src: XmlElement;
    el: HTMLElement;
    overlay: HTMLDivElement;
    frame: HTMLDivElement;
    kept: HTMLImageElement;
    handles: { el: HTMLDivElement; fx: number; fy: number }[];
    /** The whole bitmap's drawn size at the current scale. */
    full: { w: number; h: number };
    /** The surviving region, relative to the bitmap's top-left. */
    keep: { x: number; y: number; w: number; h: number };
  } | null = null;

  private enterCropMode(): boolean {
    const selected = this.selectedImage;
    if (!selected || selected.kind !== "image") return false;
    const { el, src } = selected;
    // A cropped image renders as an overflow:hidden viewport wrapping an
    // oversized <img>; an uncropped one renders as the <img> itself.
    const source = el instanceof HTMLImageElement ? el : el.querySelector("img");
    const surface = el.parentElement;
    if (!source || !surface) return false;
    const boxW = parseFloat(el.style.width) || 0;
    const boxH = parseFloat(el.style.height) || 0;
    if (boxW <= 0 || boxH <= 0) return false;

    const crop = imageCrop(src);
    const full = {
      w: boxW / Math.max(1 - crop.l - crop.r, 0.01),
      h: boxH / Math.max(1 - crop.t - crop.b, 0.01),
    };
    const keep = { x: full.w * crop.l, y: full.h * crop.t, w: boxW, h: boxH };

    const overlay = document.createElement("div");
    overlay.dataset.dxwCropOverlay = "1";
    overlay.style.cssText =
      `position:absolute;left:${(parseFloat(el.style.left) || 0) - keep.x}px;` +
      `top:${(parseFloat(el.style.top) || 0) - keep.y}px;width:${full.w}px;height:${full.h}px;` +
      "pointer-events:none;z-index:2147483647;";
    if (el.style.transform) {
      // The overlay's box starts at the bitmap's corner rather than the
      // picture's, so the rotation centre has to move by the same offset to
      // stay on the same point of the page.
      const origin = /^([\d.-]+)px\s+([\d.-]+)px$/.exec(el.style.transformOrigin);
      const ox = origin ? parseFloat(origin[1]) : boxW / 2;
      const oy = origin ? parseFloat(origin[2]) : boxH / 2;
      overlay.style.transform = el.style.transform;
      overlay.style.transformOrigin = `${keep.x + ox}px ${keep.y + oy}px`;
    }

    const ghost = source.cloneNode() as HTMLImageElement;
    ghost.style.cssText = `position:absolute;left:0;top:0;width:${full.w}px;height:${full.h}px;opacity:.35;`;
    overlay.appendChild(ghost);

    const frame = document.createElement("div");
    frame.style.cssText = "position:absolute;overflow:hidden;box-sizing:border-box;border:1.5px solid #1a73e8;";
    const kept = source.cloneNode() as HTMLImageElement;
    kept.style.cssText = `position:absolute;width:${full.w}px;height:${full.h}px;`;
    frame.appendChild(kept);
    overlay.appendChild(frame);

    // The handles sit OUTSIDE the frame: the frame clips to the kept region,
    // and a handle drawn inside it would lose its outer half to that clip.
    const handles = DocxEditor.HANDLE_DIRS.map(([dir, fx, fy]) => {
      const handle = document.createElement("div");
      handle.style.cssText =
        `position:absolute;width:${DocxEditor.HANDLE_PX}px;height:${DocxEditor.HANDLE_PX}px;` +
        "background:#fff;border:1.5px solid #1a73e8;box-sizing:border-box;border-radius:2px;" +
        `pointer-events:auto;cursor:${DocxEditor.handleCursor(dir)};box-shadow:0 1px 2px rgba(0,0,0,.25);`;
      handle.dataset.dxwCropHandle = dir;
      overlay.appendChild(handle);
      return { el: handle, fx, fy };
    });

    surface.appendChild(overlay);
    // The document's own picture would show through the dimmed ghost.
    el.style.visibility = "hidden";
    if (this.imageOverlay) this.imageOverlay.style.display = "none";
    this.cropSession = { src, el, overlay, frame, kept, handles, full, keep };
    this.paintCrop();
    return true;
  }

  /** Move the crop chrome to the session's current keep rect. */
  private paintCrop(): void {
    const session = this.cropSession;
    if (!session) return;
    const { x, y, w, h } = session.keep;
    session.frame.style.left = `${x}px`;
    session.frame.style.top = `${y}px`;
    session.frame.style.width = `${w}px`;
    session.frame.style.height = `${h}px`;
    session.kept.style.left = `${-x}px`;
    session.kept.style.top = `${-y}px`;
    const half = DocxEditor.HANDLE_PX / 2;
    for (const handle of session.handles) {
      handle.el.style.left = `${x + w * handle.fx - half}px`;
      handle.el.style.top = `${y + h * handle.fy - half}px`;
    }
  }

  private exitCropMode(): void {
    const session = this.cropSession;
    if (!session) return;
    this.cropSession = null;
    session.overlay.remove();
    session.el.style.visibility = "";
    if (this.imageOverlay) this.imageOverlay.style.display = "";
  }

  /** Whether the picture is in crop mode (the toolbar toggles on this). */
  isCropping(): boolean {
    return this.cropSession !== null;
  }

  /**
   * Write the dragged frame as a:srcRect AND shrink the picture's frame to the
   * kept region, then re-enter crop mode on the re-rendered picture so the next
   * edge can be dragged without a round trip through the toolbar. `start` is
   * the frame the drag began from.
   *
   * The frame shrink is what makes this read as a crop rather than a zoom: it
   * is Word's behaviour, and it keeps the surviving content at the scale it was
   * drawn at instead of blowing it up to refill the old box. The gesture
   * therefore carries two intents — setCrop plus resizeDrawing, and for a
   * floating picture whose west or north edge moved, setFloatingPagePosition so
   * the edge that did NOT move stays put. One history checkpoint brackets them
   * all, so undo restores the srcRect and the extent together.
   */
  private commitCrop(start: { x: number; y: number; w: number; h: number }): void {
    const session = this.cropSession;
    if (!session) return;
    const { keep, full, src, el } = session;
    const moved = (["x", "y", "w", "h"] as const).some((k) => Math.abs(keep[k] - start[k]) > 0.5);
    if (!moved) return;
    const near = { x: el.getBoundingClientRect().left, y: el.getBoundingClientRect().top };
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    const collabTarget = inCollab ? this.drawingIntentTarget(src) : null;
    if (inCollab && collabTarget === null) {
      // Unaddressable in a room: an honest no-op rather than a local-only fork.
      this.exitCropMode();
      this.reselectImage(src, near);
      return;
    }
    const crop: ImageCrop = {
      l: keep.x / full.w,
      t: keep.y / full.h,
      r: (full.w - keep.x - keep.w) / full.w,
      b: (full.h - keep.y - keep.h) / full.h,
    };
    this.host.history?.checkpoint();
    if (!setImageCrop(this.host.doc, src, crop)) {
      // Nothing was written (a picture with no a:blipFill — a VML shape drawn
      // as an image). Put the frame back where the drag started.
      session.keep = start;
      this.paintCrop();
      return;
    }
    if (collabTarget) {
      const { runId, objectIndex } = collabTarget;
      this.host.onIntent?.(
        operationBody("setCrop", runId, objectIndex === undefined ? { crop } : { objectIndex, crop }),
      );
    }
    // The kept region is already drawn at the picture's scale, so its frame
    // size IS the new extent — no separate kept-fraction math.
    if (resizeDrawing(this.host.doc, src, keep.w, keep.h)) {
      if (collabTarget) {
        this.host.onIntent?.({ kind: "resizeDrawing", ...collabTarget, widthPx: keep.w, heightPx: keep.h });
      }
      // Only a west/north drag moves the surviving region's own corner; an
      // east/south one trims the far edge and leaves the anchor alone. An
      // inline picture has no anchor to move.
      const dx = keep.x - start.x;
      const dy = keep.y - start.y;
      if (isFloatingDrawing(src) && (dx !== 0 || dy !== 0)) {
        const x = (parseFloat(el.style.left) || 0) + dx;
        const y = (parseFloat(el.style.top) || 0) + dy;
        if (setFloatingPagePosition(this.host.doc, src, x, y) && collabTarget) {
          this.host.onIntent?.({ kind: "setFloatingPagePosition", ...collabTarget, xPx: x, yPx: y });
        }
      }
    }
    this.exitCropMode();
    this.host.rerender();
    this.reselectImage(src, near);
    this.enterCropMode();
  }

  private deleteSelectedImage(): void {
    if (!this.selectedImage) return;
    const src = this.selectedImage.src;
    // Collab: deleting a drawing rides the wire as removeDrawing (the A17
    // pattern — same core mutation locally, intent emitted; the carrier
    // runId is captured BEFORE the removal retires it). Unaddressable
    // drawings stay an honest no-op — including VML pict/object carriers,
    // which the remote apply cannot resolve (it walks for w:drawing only).
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    const target = inCollab ? this.drawingIntentTarget(src) : null;
    if (inCollab && target === null) return;
    this.host.history?.checkpoint();
    if (removeDrawingRun(this.host.doc, src)) {
      if (inCollab && target !== null) {
        this.host.doc.stableIds?.prune(this.host.doc.editableRoots());
        this.host.onIntent?.({ kind: "removeDrawing", ...target });
      }
      this.host.doc.refresh();
      this.host.rerender(undefined, "global");
    }
    this.deselectImage();
  }

  // ---------- watermarks / WordArt: select + edit ----------

  private selectedWordArt: { el: HTMLElement; src: XmlElement } | null = null;
  private wordArtOverlay: HTMLDivElement | null = null;

  private deselectWordArt(): void {
    this.wordArtOverlay?.remove();
    this.wordArtOverlay = null;
    this.selectedWordArt = null;
  }

  /** Re-select the same watermark after a re-render replaced its element. */
  private reselectWordArt(src: XmlElement): void {
    const handle = this.host.getHandle();
    const b = handle?.wordarts.find((w) => w.item.src === src);
    if (b?.item.src) this.selectWordArt(b.el, b.item.src);
    else this.deselectWordArt();
  }

  /**
   * Mousedown on a checkbox glyph (legacy form field or modern content
   * control): toggle its checked state instead of dropping a caret. Routed
   * through history so it undoes like any other edit. Suggesting mode toggles
   * directly too — a checkbox's checked state is form data, not tracked
   * prose, and Word does not record it as a w:ins/w:del revision. Returns true
   * if consumed.
   *
   * Collab: the toggle must ride the wire — it was a silent LOCAL-ONLY
   * mutation, so a human clicking a checkbox flipped their replica alone and
   * the room diverged for good (the agent path always emitted the intent). A
   * run with no stable id is an honest no-op instead of a fork.
   */
  private startCheckboxInteraction(e: MouseEvent, target: HTMLElement): boolean {
    if (e.button !== 0) return false;
    const cbNode = target.closest?.("[data-dxw-checkbox]") as HTMLElement | null;
    if (!cbNode) return false;
    const handle = this.host.getHandle();
    const binding = handle?.bindings.find((b) => b.el === cbNode);
    const src = binding?.item.src;
    const cbEl = checkboxStateElement(src?.run, src?.t);
    if (!cbEl) return false;
    const cbSource = src?.t ?? src?.run.src;
    if (this.refuses("content", cbSource ? [cbSource] : [])) return false;
    const ids = this.host.onIntent ? this.host.doc.stableIds : undefined;
    const runId = (src?.run.src && ids?.idOf(src.run.src)) ?? null;
    if (ids && runId === null) return false;
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    this.hideCaret();
    this.host.history?.checkpoint();
    toggleCheckbox(this.host.doc, cbEl);
    if (runId !== null) this.host.onIntent?.(operationBody("toggleCheckbox", runId, {}));
    this.host.doc.refresh();
    this.host.rerender();
    // Keep the editor focused so keyboard shortcuts (undo/redo) still land.
    this.focusText();
    return true;
  }

  /**
   * Mousedown on a WordArt / text watermark. Front watermarks capture the
   * click on their ink directly; behind ones sit under the text layer, so
   * (mirroring behind-image selection) we hit-test by the ink's box only
   * when the click didn't land on a glyph. Returns true if consumed.
   */
  private startWordArtInteraction(e: MouseEvent, target: HTMLElement): boolean {
    if (this.wordArtOverlay?.contains(target)) return false; // let the toolbar work
    const handle = this.host.getHandle();
    if (!handle || handle.wordarts.length === 0) return false;
    let binding = handle.wordarts.find((b) => b.el === target || b.el.contains(target));
    if (
      !binding &&
      !target.closest("button") &&
      !this.caretFromPoint(e.clientX, e.clientY)
    ) {
      binding = handle.wordarts.find((b) => {
        const ink = (b.el.querySelector("[data-dxw-wordart-ink]") as HTMLElement | null) ?? b.el;
        const r = ink.getBoundingClientRect();
        return e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom;
      });
    }
    if (!binding || !binding.item.src) return false;
    e.preventDefault();
    e.stopPropagation();
    this.suppressNextMouseUp = true;
    this.selectWordArt(binding.el, binding.item.src);
    return true;
  }

  private selectWordArt(el: HTMLElement, src: XmlElement): void {
    this.deselectImage();
    this.deselectWordArt();
    this.hideCaret();
    this.selectedWordArt = { el, src };

    const overlay = document.createElement("div");
    overlay.style.position = "absolute";
    overlay.style.left = el.style.left;
    overlay.style.top = el.style.top;
    overlay.style.width = el.style.width;
    overlay.style.height = el.style.height;
    // Match the art's rotation so the chrome hugs the rotated box.
    overlay.style.transform = el.style.transform;
    overlay.style.transformOrigin = el.style.transformOrigin || "50% 50%";
    overlay.style.border = "1.5px dashed #1a73e8";
    overlay.style.boxSizing = "border-box";
    overlay.style.pointerEvents = "none";
    overlay.style.zIndex = "9";

    // Floating toolbar (kept upright: it does NOT inherit the box rotation
    // because it's a child positioned by its own top/left, and we counter-
    // rotate it so the buttons read normally).
    const bar = document.createElement("div");
    bar.style.cssText =
      "position:absolute;top:-32px;left:0;display:flex;gap:2px;background:#fff;" +
      "border:1px solid #dadce0;border-radius:5px;box-shadow:0 2px 8px rgba(0,0,0,.18);" +
      "padding:2px;pointer-events:auto;font:11px system-ui,sans-serif;white-space:nowrap;";
    const rot = wordArtRotation(src);
    if (rot) bar.style.transform = `rotate(${-rot}deg)`;
    bar.style.transformOrigin = "0 100%";

    // WHAT THE OVERLAY OFFERS IN A ROOM. Editing a watermark's text, opacity
    // or rotation rewrites VML attributes on a shape inside a header part.
    // Header parts replicate, so applying that locally forks the document —
    // and the shape carries no stable id, so there is no wire form to route
    // it through either. Those three are ABSENT in collab rather than present
    // and inert. Removal survives: removeWatermark is document-scoped, so it
    // needs no address.
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);

    const button = (label: string, title: string, fn: () => void, localOnly = false): void => {
      if (localOnly && inCollab) return;
      const b = document.createElement("button");
      b.textContent = label;
      b.title = title;
      b.dataset.dxwWmBtn = title;
      b.style.cssText =
        "border:none;border-radius:3px;padding:3px 7px;cursor:pointer;color:#3c4043;background:transparent;";
      b.addEventListener("mousedown", (me) => {
        me.preventDefault();
        me.stopPropagation();
      });
      b.addEventListener("click", (ce) => {
        ce.stopPropagation();
        fn();
      });
      bar.appendChild(b);
    };
    const sep = (): void => {
      if (inCollab) return;
      const line = document.createElement("span");
      line.style.cssText = "width:1px;background:#dadce0;margin:2px 2px;";
      bar.appendChild(line);
    };

    button("Edit text", "Edit watermark text", () => {
      const cur = wordArtText(src);
      void requestTextInputDialog(this.host.container, {
        title: "Watermark text",
        value: cur,
      }).then((next) => {
        if (next === null || next === cur) return;
        this.host.history?.checkpoint();
        if (setWordArtText(this.host.doc, src, next)) {
          this.host.rerender();
          this.reselectWordArt(src);
        }
      });
    }, true);
    sep();
    button("−", "Less opaque", () => this.bumpWordArtOpacity(src, -0.1), true);
    button("+", "More opaque", () => this.bumpWordArtOpacity(src, +0.1), true);
    sep();
    button("Rotate", "Set rotation (degrees)", () => {
      const cur = wordArtRotation(src);
      void requestTextInputDialog(this.host.container, {
        title: "Watermark rotation",
        label: "Degrees clockwise",
        value: String(cur),
        inputType: "number",
        step: 1,
      }).then((next) => {
        if (next === null) return;
        const degrees = parseFloat(next);
        if (!Number.isFinite(degrees)) return;
        this.host.history?.checkpoint();
        if (setWordArtRotation(this.host.doc, src, degrees)) {
          this.host.rerender();
          this.reselectWordArt(src);
        }
      });
    }, true);
    sep();
    button("Delete", "Delete watermark", () => {
      this.host.history?.checkpoint();
      if (this.removeSelectedWatermark(src)) this.host.rerender();
      this.deselectWordArt();
    });

    overlay.appendChild(bar);
    el.parentElement!.appendChild(overlay);
    this.wordArtOverlay = overlay;
    this.focusText();
  }

  private bumpWordArtOpacity(src: XmlElement, delta: number): void {
    const cur = wordArtOpacity(src);
    const next = Math.max(0.1, Math.min(1, Math.round((cur + delta) * 10) / 10));
    if (next === cur) return;
    this.host.history?.checkpoint();
    if (setWordArtOpacity(this.host.doc, src, next)) {
      this.host.rerender();
      this.reselectWordArt(src);
    }
  }

  /**
   * Remove the selected WordArt, by the only route the room has.
   *
   * In collab that route is the document-scoped removeWatermark, which takes
   * the stamp off EVERY header part — Word's own Remove Watermark does the
   * same, and it is the only form with no address to resolve. A WordArt
   * anchored in the BODY is decorative art rather than a watermark: it is not
   * what removeWatermark removes and it has no wire form of its own, so in a
   * room it is an honest no-op instead of a local-only deletion.
   */
  private removeSelectedWatermark(src: XmlElement): boolean {
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    if (!inCollab) return deleteWatermark(this.host.doc, src);
    if (!headerWatermarks(this.host.doc).includes(src)) return false;
    if (!removeWatermark(this.host.doc)) return false;
    this.host.onIntent!(documentOperationBody("removeWatermark", {}));
    return true;
  }

  private deleteSelectedWordArt(): void {
    if (!this.selectedWordArt) return;
    const src = this.selectedWordArt.src;
    this.host.history?.checkpoint();
    if (this.removeSelectedWatermark(src)) this.host.rerender();
    this.deselectWordArt();
  }

  private currentWrap(drawingEl: XmlElement): "square" | "topAndBottom" | "none" | "behind" {
    const anchor = drawingEl.children.find((c) => localName(c.name) === "anchor");
    if (!anchor) return "none";
    const isBehind = Object.entries(anchor.attrs).some(([k, v]) => localName(k) === "behindDoc" && v === "1");
    if (isBehind && anchor.children.some((c) => localName(c.name) === "wrapNone")) return "behind";
    if (anchor.children.some((c) => localName(c.name) === "wrapTopAndBottom")) return "topAndBottom";
    if (anchor.children.some((c) => localName(c.name) === "wrapNone")) return "none";
    return "square";
  }

  /** Handle mousedown on images / their resize handle. Returns true if consumed. */
  private startImageInteraction(e: MouseEvent, target: HTMLElement): boolean {
    const zoom = this.host.zoom ?? 1;
    const objectMove = target.closest?.("[data-dxw-object-move]") as HTMLElement | null;

    // The capture-phase editor handler sees toolbar clicks before the button's
    // own mousedown listener. Leave them to the toolbar instead of starting a
    // text selection that removes the selected object and its controls.
    if (this.imageToolbar?.contains(target)) {
      this.suppressNextMouseUp = true;
      return true;
    }

    // The live 3D viewport owns drags once selected; its pointer handler
    // updates the native model orientation instead of moving the picture box.
    if (target.closest?.("[data-dxw-model3d-viewer]")) return true;

    // Crop handles move one edge of the surviving region. Same shape as the
    // resize drag below — preview in the DOM, write once on release — except
    // that the frame is bounded by the bitmap rather than by the page.
    if (target.dataset.dxwCropHandle && this.cropSession) {
      e.preventDefault();
      e.stopPropagation();
      const session = this.cropSession;
      const dir = target.dataset.dxwCropHandle;
      const start = { ...session.keep };
      const startX = e.clientX;
      const startY = e.clientY;
      // Leave a grabbable strip on each axis, capped at what is there now so
      // an already-narrow crop is never forcibly widened (see MIN_DRAG_SIZE_PX).
      const floorW = Math.min(DocxEditor.MIN_DRAG_SIZE_PX, start.w);
      const floorH = Math.min(DocxEditor.MIN_DRAG_SIZE_PX, start.h);
      const onMove = (me: MouseEvent) => {
        const dx = (me.clientX - startX) / zoom;
        const dy = (me.clientY - startY) / zoom;
        let left = start.x;
        let top = start.y;
        let right = start.x + start.w;
        let bottom = start.y + start.h;
        if (dir.includes("w")) left = Math.min(Math.max(0, start.x + dx), right - floorW);
        if (dir.includes("e")) right = Math.max(Math.min(session.full.w, right + dx), left + floorW);
        if (dir.includes("n")) top = Math.min(Math.max(0, start.y + dy), bottom - floorH);
        if (dir.includes("s")) bottom = Math.max(Math.min(session.full.h, bottom + dy), top + floorH);
        session.keep = { x: left, y: top, w: right - left, h: bottom - top };
        this.paintCrop();
      };
      const onUp = () => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
        this.suppressNextMouseUp = true;
        this.commitCrop(start);
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
      return true;
    }

    // Resize handles: corners aspect-locked, edges free-stretch (Word).
    // The element previews live; the model updates once on release, and the
    // selection chrome survives the re-render.
    if (target.dataset.dxwImgHandle && this.selectedImage) {
      e.preventDefault();
      e.stopPropagation();
      const dir = target.dataset.dxwImgHandle;
      const { el, src } = this.selectedImage;
      const line = this.selectedImage.kind === "drawing" && isDrawingLine(src);
      const nearPt = { x: el.getBoundingClientRect().left, y: el.getBoundingClientRect().top };
      const w0 = parseFloat(el.style.width);
      const h0 = parseFloat(el.style.height);
      const verticalLine = line && h0 > w0;
      const left0 = parseFloat(el.style.left) || 0;
      const top0 = parseFloat(el.style.top) || 0;
      const startX = e.clientX;
      const startY = e.clientY;
      let w = w0;
      let h = h0;
      const apply = (tgt: HTMLElement) => {
        tgt.style.width = `${w}px`;
        tgt.style.height = `${h}px`;
        // Keep the opposite edge fixed while dragging a west/north handle.
        tgt.style.left = `${dir.includes("w") ? left0 + (w0 - w) : left0}px`;
        tgt.style.top = `${dir.includes("n") ? top0 + (h0 - h) : top0}px`;
      };
      // The floor this drag may not cross (see MIN_DRAG_SIZE_PX). Capped at the
      // object's CURRENT size so an already-tiny picture is never forcibly
      // GROWN by grabbing its handle: the floor bounds what a drag may
      // produce, not what the document is allowed to contain.
      const floorW = Math.min(DocxEditor.MIN_DRAG_SIZE_PX, w0);
      const floorH = Math.min(DocxEditor.MIN_DRAG_SIZE_PX, h0);
      const onMove = (me: MouseEvent) => {
        const dx = (me.clientX - startX) / zoom;
        const dy = (me.clientY - startY) / zoom;
        w = dir.includes("e") ? w0 + dx : dir.includes("w") ? w0 - dx : w0;
        h = dir.includes("s") ? h0 + dy : dir.includes("n") ? h0 - dy : h0;
        if (dir.length === 2) {
          // Corner: aspect-locked, driven by the dominant cursor axis. The
          // floor applies to the SCALE rather than to each axis, or clamping
          // one side would silently break the aspect lock.
          const minScale = Math.max(floorW / w0, floorH / h0);
          const scale = Math.max(minScale, Math.abs(dx) > Math.abs(dy) ? w / w0 : h / h0);
          w = w0 * scale;
          h = h0 * scale;
        } else {
          w = verticalLine ? w0 : Math.max(floorW, w);
          h = line && !verticalLine ? h0 : Math.max(floorH, h);
        }
        apply(el);
        if (this.imageOverlay) apply(this.imageOverlay);
      };
      const onUp = () => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
        this.suppressNextMouseUp = true;
        if (Math.abs(w - w0) > 0.5 || Math.abs(h - h0) > 0.5) {
          this.host.history?.checkpoint();
          // Collab: resize rides the wire as resizeDrawing (+ the w/n-anchor
          // compensation as an absolute page position). Local apply = the
          // canonical intent functions with the same args; floatIfClipped is
          // skipped — it reads THIS window's layout and can't replicate.
          if (this.host.onIntent && this.host.doc.stableIds) {
            const target = this.drawingIntentTarget(src);
            if (target !== null) {
              if (resizeDrawing(this.host.doc, src, w, h)) {
                this.host.onIntent({ kind: "resizeDrawing", ...target, widthPx: w, heightPx: h });
                if (isFloatingDrawing(src) && (dir.includes("w") || dir.includes("n"))) {
                  const x = left0 + (dir.includes("w") ? w0 - w : 0);
                  const y = top0 + (dir.includes("n") ? h0 - h : 0);
                  if (setFloatingPagePosition(this.host.doc, src, x, y)) {
                    this.host.onIntent({ kind: "setFloatingPagePosition", ...target, xPx: x, yPx: y });
                  }
                }
                this.host.rerender();
                this.reselectImage(src, nearPt);
              } else {
                el.style.width = `${w0}px`;
                el.style.height = `${h0}px`;
                el.style.left = `${left0}px`;
                el.style.top = `${top0}px`;
                this.reselectImage(src, nearPt);
              }
              return;
            }
          }
          if (resizeDrawing(this.host.doc, src, w, h)) {
            const floating = isFloatingDrawing(src);
            if (floating && (dir.includes("w") || dir.includes("n"))) {
              // Keep the fixed edge fixed in the document too.
              adjustFloatingPosition(this.host.doc, src, dir.includes("w") ? w0 - w : 0, dir.includes("n") ? h0 - h : 0);
            }
            if (!floating) {
              this.floatIfClipped(src, src, h, parseFloat(el.style.left) || null);
            }
            this.host.rerender();
            this.reselectImage(src, nearPt);
            return;
          }
        }
        // No effective change: restore the preview geometry.
        el.style.width = `${w0}px`;
        el.style.height = `${h0}px`;
        el.style.left = `${left0}px`;
        el.style.top = `${top0}px`;
        this.reselectImage(src, nearPt);
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
      return true;
    }

    // Drag on an equation moves it; a plain click opens the math editor
    // (handled in onMouseUp).
    const mathTarget = target.closest?.("[data-dxw-math]") as HTMLElement | null;
    if (mathTarget) {
      const handle = this.host.getHandle();
      const mathBinding = handle?.bindings.find((b) => b.el === mathTarget);
      const oMathEl = mathBinding?.item.mathSrc;
      if (oMathEl) {
        e.preventDefault();
        const startX = e.clientX;
        const startY = e.clientY;
        let moved = false;
        const onMove = (me: MouseEvent) => {
          if (!moved && Math.hypot(me.clientX - startX, me.clientY - startY) > 5) moved = true;
          if (moved) this.showDropIndicator(me.clientX, me.clientY);
        };
        const onUp = (me: MouseEvent) => {
          document.removeEventListener("mousemove", onMove);
          document.removeEventListener("mouseup", onUp);
          this.hideDropIndicator();
          if (!moved) return; // mouseup opens the math editor
          this.suppressNextMouseUp = true;
          const dest = this.caretFromPoint(me.clientX, me.clientY) ?? this.nearestCaret(me.clientX, me.clientY);
          if (!dest) return;
          this.host.history?.checkpoint();
          if (this.host.onIntent && this.host.doc.stableIds) {
            // Collab: the drop position rides as a wire caret and the equation
            // as its block, both encoded BEFORE the move detaches anything.
            const target = this.mathIntentTarget(oMathEl);
            const at = this.encodeTextPos(dest.t, dest.offset);
            if (target && at) {
              const nodeIds = this.host.allocIds?.(4) ?? [];
              const before = this.trackedNodeSet();
              if (moveMath(this.host.doc, oMathEl, dest.t, dest.offset)) {
                // A mid-text drop splits the destination run; the tail takes a
                // carried id (same walk the remote apply performs).
                this.assignFreshTrackedIds(before, nodeIds);
                this.host.onIntent({ kind: "moveMath", ...target, at, nodeIds });
                this.host.rerender();
              }
            }
            return;
          }
          if (moveMath(this.host.doc, oMathEl, dest.t, dest.offset)) this.host.rerender();
        };
        document.addEventListener("mousemove", onMove);
        document.addEventListener("mouseup", onUp);
        return true;
      }
    }

    // Click selects a vector drawing group (icon/logo overlay); drag
    // re-anchors it to the drop position, same as an inline image.
    const drawingTarget = objectMove && this.selectedImage?.kind === "drawing"
      ? this.selectedImage.el
      : target.closest?.("[data-dxw-drawing]") as HTMLElement | null;
    const handle = this.host.getHandle();
    let drawingBinding = drawingTarget
      ? handle?.drawings.find((b) => b.el === drawingTarget)
      : undefined;
    const smartArtNodeTarget = target.closest?.("[data-dxw-smart-art-node]") as HTMLElement | null;
    const smartArtNodeIndex = smartArtNodeTarget
      ? Number.parseInt(smartArtNodeTarget.dataset.dxwSmartArtNode ?? "", 10)
      : null;
    if (!drawingBinding && !target.closest("button")) {
      const pointCaret = this.caretFromPoint(e.clientX, e.clientY);
      if (!pointCaret || !this.inActiveRegion(pointCaret.t)) {
        drawingBinding = handle?.drawings.find((candidate) => {
          if (!candidate.item.behind) return false;
          const rect = candidate.el.getBoundingClientRect();
          return e.clientX >= rect.left && e.clientX <= rect.right && e.clientY >= rect.top && e.clientY <= rect.bottom;
        });
      }
    }
    if (drawingBinding) {
      const binding = drawingBinding;
      if (!binding) return false;
      // Region gate (mirrors text): a header/footer drawing is only
      // selectable/draggable while editing that part, and body drawings are
      // inert while editing a header/footer. Without this a header image could
      // be grabbed from body mode and dragged — often into oblivion.
      const textboxStory = binding.item.textboxStory === true;
      if (!textboxStory && (this.regionOf(binding.item.src) === "hf") !== this.inHeaderFooter) return false;
      if (textboxStory && this.textboxStory === binding.item.src) return false;
      e.preventDefault();
      e.stopPropagation();
      this.suppressNextMouseUp = true;
      if (e.detail >= 2) {
        if (binding.item.smartArtData && smartArtNodeIndex !== null && Number.isFinite(smartArtNodeIndex)) {
          this.selectImage(binding.el, binding.item.src, undefined, "drawing", smartArtNodeIndex);
          this.editSmartArtNodeText(binding.item.src, smartArtNodeIndex);
          return true;
        }
        if (textboxStory) {
          this.enterTextboxStory(binding.item.src, e.clientX, e.clientY);
          return true;
        }
        if (isDrawingWordArt(binding.item.src)) {
          this.editDrawingWordArt(binding.item.src);
          return true;
        }
      }
      const startX = e.clientX;
      const startY = e.clientY;
      const el = binding.el;
      const left0 = parseFloat(el.style.left) || 0;
      const top0 = parseFloat(el.style.top) || 0;
      const rect0 = binding.el.getBoundingClientRect();
      let moved = false;
      let toolbarLeft0 = 0;
      let toolbarTop0 = 0;
      const onMove = (me: MouseEvent) => {
        if (!moved && Math.hypot(me.clientX - startX, me.clientY - startY) > 5) {
          moved = true;
          if (binding.item.anchored) {
            if (this.selectedImage?.src !== binding.item.src) {
              this.selectImage(el, binding.item.src, undefined, "drawing", Number.isFinite(smartArtNodeIndex) ? smartArtNodeIndex : null);
            }
            toolbarLeft0 = parseFloat(this.imageToolbar?.style.left ?? "") || 0;
            toolbarTop0 = parseFloat(this.imageToolbar?.style.top ?? "") || 0;
          }
        }
        if (!moved) return;
        if (binding.item.anchored) {
          const dx = (me.clientX - startX) / zoom;
          const dy = (me.clientY - startY) / zoom;
          el.style.left = `${left0 + dx}px`;
          el.style.top = `${top0 + dy}px`;
          if (this.imageOverlay) {
            this.imageOverlay.style.left = `${left0 + dx}px`;
            this.imageOverlay.style.top = `${top0 + dy}px`;
          }
          if (this.imageToolbar) {
            this.imageToolbar.style.left = `${toolbarLeft0 + dx}px`;
            this.imageToolbar.style.top = `${toolbarTop0 + dy}px`;
          }
        } else {
          this.showDropIndicator(me.clientX, me.clientY);
        }
      };
      const onUp = (me: MouseEvent) => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
        this.hideDropIndicator();
        this.suppressNextMouseUp = false;
        if (!moved) {
          this.selectImage(binding.el, binding.item.src, undefined, "drawing", Number.isFinite(smartArtNodeIndex) ? smartArtNodeIndex : null);
          return;
        }
        if (binding.item.anchored) {
          this.host.history?.checkpoint();
          const dxClient = me.clientX - startX;
          const dyClient = me.clientY - startY;
          const want = { x: rect0.left + dxClient, y: rect0.top + dyClient };
          const pageRect = el.closest(".dxw-page")?.getBoundingClientRect();
          const centerX = want.x + rect0.width / 2;
          const centerY = want.y + rect0.height / 2;
          const staysOnPage = !!pageRect &&
            centerX >= pageRect.left && centerX <= pageRect.right &&
            centerY >= pageRect.top && centerY <= pageRect.bottom;
          // The element moved only as a preview. Restore its source position
          // before applying the pointer delta to the document model.
          el.style.left = `${left0}px`;
          el.style.top = `${top0}px`;
          // Collab: the drag must ride the wire (see the image-drag branch) —
          // this was a silent local-only mutation ("drag a shape → desync").
          // Local apply = the canonical intent function with the same args.
          if (this.host.onIntent && this.host.doc.stableIds) {
            const target = this.drawingIntentTarget(binding.item.src);
            if (target !== null) {
              // Clamp onto the page sheet (Word never strands an object off
              // the page): without this a drag from low on the page emits a
              // y past the page height and the object jumps to the next
              // page. The clamped values ride the intent, so every replica
              // applies the identical position.
              const surfaceEl = el.closest(".dxw-page")?.firstElementChild as HTMLElement | null;
              const pageW = (surfaceEl && parseFloat(surfaceEl.style.width)) || this.host.doc.sections[0]?.props.pageWidth || 816;
              const pageH = (surfaceEl && parseFloat(surfaceEl.style.height)) || this.host.doc.sections[0]?.props.pageHeight || 1056;
              const objW = rect0.width / zoom;
              const objH = rect0.height / zoom;
              const x = Math.max(0, Math.min(left0 + dxClient / zoom, pageW - objW));
              const y = Math.max(0, Math.min(top0 + dyClient / zoom, pageH - objH));
              if (this.placeFloatingOnPage(binding.item.src, target, x, y, want)) {
                this.reselectImage(binding.item.src, want);
              } else {
                this.reselectImage(binding.item.src, { x: rect0.left, y: rect0.top });
              }
              return;
            }
          }
          const changed = staysOnPage
            ? setFloatingPagePosition(
                this.host.doc,
                binding.item.src,
                left0 + dxClient / zoom,
                top0 + dyClient / zoom,
              )
            : this.moveFloatingDrawing(binding, dxClient, dyClient);
          if (changed) {
            this.host.rerender();
            this.reselectImage(binding.item.src, want);
          } else {
            this.reselectImage(binding.item.src, { x: rect0.left, y: rect0.top });
          }
          return;
        }
        const dwRegion = this.regionOf(binding.item.src);
        let dest = this.caretFromPoint(me.clientX, me.clientY) ?? this.nearestCaret(me.clientX, me.clientY);
        if (dest && this.regionOf(dest.t) !== dwRegion) {
          dest = this.nearestCaret(me.clientX, me.clientY, dwRegion);
        }
        if (dest) {
          this.host.history?.checkpoint();
          // Collab: re-anchoring an inline drawing has no intent form; float
          // it at the drop point instead (Word-like wrap-on-drag) so the move
          // replicates instead of silently diverging.
          if (this.host.onIntent && this.host.doc.stableIds) {
            const target = this.drawingIntentTarget(binding.item.src);
            if (target !== null) {
              const x = binding.item.x + (me.clientX - startX) / zoom;
              const y = binding.item.y + (me.clientY - startY) / zoom;
              setImageWrap(this.host.doc, binding.item.src, "square");
              this.host.onIntent({ kind: "setImageWrap", ...target, mode: "square" });
              const want = { x: rect0.left + me.clientX - startX, y: rect0.top + me.clientY - startY };
              // Renders either way: the wrap change above still has to paint.
              if (!this.placeFloatingOnPage(binding.item.src, target, x, y, want)) this.host.rerender();
              return;
            }
          }
          if (moveDrawingTo(this.host.doc, binding.item.src, dest.t)) this.host.rerender();
        }
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
      return true;
    }

    // Click/drag on an image (the img may be nested in a crop viewport).
    // Behind-text images never receive the click directly — the text layer
    // paints above them — so when the click isn't on an actual glyph,
    // hit-test behind images by point (Word keeps them selectable this way).
    let imageBinding: ImageBinding | undefined;
    const pointCaret = this.caretFromPoint(e.clientX, e.clientY);
    if (objectMove && this.selectedImage?.kind === "image") {
      const selected = this.selectedImage;
      imageBinding = this.host.getHandle()?.images.find(
        (binding) => binding.el === selected.el && binding.item.src === selected.src,
      );
    } else if (target.tagName === "IMG" || target.closest("[data-dxw-media-state]")) {
      // A PENDING image renders as a skeleton DIV, not an <img> (doc 16 §5.2),
      // and it is already in the same `images` binding list — this branch was
      // the only thing keeping it unselectable, and therefore undeletable. A
      // participant whose bytes never arrive could not remove the box at all.
      // Matching on the media-state marker covers BOTH skeleton states:
      // "fetching" (still coming) and "unavailable" (nobody online has it).
      //
      // A 3D MODEL DELIBERATELY DOES NOT MATCH HERE. It paints as a
      // <model-viewer> in a frame div and has no <img>, so it has never been
      // draggable — before or after d618708. Adding it is one clause, and it
      // was tried: the object then lands in the wrong place. Measured on
      // coverletter-anon, a +100px horizontal drag moved it +178.8px
      // horizontally and +389.3px VERTICALLY, from a drag with no vertical
      // component at all; the same drag moves a plain floating image exactly
      // +100/0. So the move path needs work of its own before a model can use
      // it, and shipping the clause alone would trade "cannot move" for
      // "moves somewhere else". Tracked separately; rotation and selection
      // work.
      const handle = this.host.getHandle();
      const el = target.tagName === "IMG" ? target : target.closest<HTMLElement>("[data-dxw-media-state]")!;
      imageBinding = handle?.images.find((b) => b.el === el || b.el.contains(el));
    } else if (
      !target.closest("button") &&
      !target.dataset.dxwImgHandle &&
      !this.imageOverlay?.contains(target) &&
      (!pointCaret || !this.inActiveRegion(pointCaret.t))
    ) {
      const handle = this.host.getHandle();
      imageBinding = handle?.images.find((b) => {
        if (!b.item.behind) return false;
        const r = b.el.getBoundingClientRect();
        return e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom;
      });
    }
    if (imageBinding) {
      const binding = imageBinding;
      if (!binding?.item.src) return false;
      // Region gate (mirrors text): header/footer images are only
      // selectable/draggable in hf-edit mode; body images are inert while
      // editing a header/footer. Blocks the body-mode grab that let a header
      // image be dragged and lost.
      if ((this.regionOf(binding.item.src) === "hf") !== this.inHeaderFooter) return false;
      e.preventDefault();
      e.stopPropagation();
      // ARMED HERE, NOT ON RELEASE. The container's own mouseup runs BEFORE
      // this gesture's document-level one — the container is an ancestor of
      // the object and the document an ancestor of the container — so a flag
      // set on release arrives one handler too late and the caret path has
      // already run. It ran to the end: a picture is not a glyph, so
      // caretFromPoint finds nothing, the press is read as a click in empty
      // space, and click-and-type SPLIT A PARAGRAPH and re-rendered. That
      // cost a paragraph of the user's document (emitted to every peer in a
      // room) on a click that was only ever asking to select the object, and
      // the re-render replaced the object's node underneath this gesture.
      this.suppressNextMouseUp = true;
      const startX = e.clientX;
      const startY = e.clientY;
      const floating = isFloatingDrawing(binding.item.src!);
      const moveAsObject = !!objectMove;
      const el = binding.el;
      const left0 = parseFloat(el.style.left) || 0;
      const top0 = parseFloat(el.style.top) || 0;
      const rect0 = el.getBoundingClientRect();
      let moved = false;
      let ghost: HTMLElement | null = null;
      let toolbarLeft0 = parseFloat(this.imageToolbar?.style.left ?? "") || 0;
      let toolbarTop0 = parseFloat(this.imageToolbar?.style.top ?? "") || 0;
      const grabX = e.clientX - el.getBoundingClientRect().left;
      const grabY = e.clientY - el.getBoundingClientRect().top;
      const onMove = (me: MouseEvent) => {
        if (!moved && Math.hypot(me.clientX - startX, me.clientY - startY) > 5) {
          moved = true;
          if (!floating && !moveAsObject) {
            // Inline images re-anchor into text: a translucent ghost travels
            // with the cursor while the insertion point marks the drop.
            ghost = el.cloneNode(true) as HTMLElement;
            ghost.style.position = "fixed";
            ghost.style.opacity = "0.5";
            ghost.style.pointerEvents = "none";
            ghost.style.zIndex = "1000";
            document.body.appendChild(ghost);
          } else if (this.selectedImage?.src !== binding.item.src) {
            // Floating images move live: show the box while dragging.
            this.selectImage(el, binding.item.src!, binding.item);
          }
          if (floating || moveAsObject) {
            toolbarLeft0 = parseFloat(this.imageToolbar?.style.left ?? "") || 0;
            toolbarTop0 = parseFloat(this.imageToolbar?.style.top ?? "") || 0;
          }
        }
        if (!moved) return;
        if (floating || moveAsObject) {
          // Live move: the element (and its selection chrome) follows.
          const nl = left0 + (me.clientX - startX) / zoom;
          const nt = top0 + (me.clientY - startY) / zoom;
          el.style.left = `${nl}px`;
          el.style.top = `${nt}px`;
          if (this.imageOverlay) {
            this.imageOverlay.style.left = `${nl}px`;
            this.imageOverlay.style.top = `${nt}px`;
          }
          if (this.imageToolbar) {
            this.imageToolbar.style.left = `${toolbarLeft0 + (me.clientX - startX) / zoom}px`;
            this.imageToolbar.style.top = `${toolbarTop0 + (me.clientY - startY) / zoom}px`;
          }
        } else if (ghost) {
          ghost.style.left = `${me.clientX - grabX}px`;
          ghost.style.top = `${me.clientY - grabY}px`;
          this.showDropIndicator(me.clientX, me.clientY);
        }
      };
      const onUp = (me: MouseEvent) => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
        ghost?.remove();
        this.hideDropIndicator();
        if (!moved) {
          // By SRC, not by the element captured on press. A re-render between
          // press and release replaces the object's node, and selecting a
          // detached one appends the whole selection overlay — box, handles,
          // wrap bar — to a dead subtree, so the object reads as unselectable.
          // In a room the re-render need not be local at all: a peer's edit
          // arriving mid-gesture is enough.
          this.reselectImage(binding.item.src!, { x: rect0.left, y: rect0.top });
          return;
        }
        this.host.history?.checkpoint();
        // Collab: a drag must ride the wire like every other edit — this was
        // a silent LOCAL-ONLY mutation (drag a shape → instant divergence).
        // The local mutation is made IDENTICAL to the canonical intent apply
        // (same core functions, same args) so every replica's tree matches,
        // and the matching intents are emitted in apply order. The
        // single-window refinements below (re-anchoring via hit-testing,
        // residual correction, page clamping) read THIS window's layout and
        // are not reproducible from the intent stream, so collab mode uses
        // the absolute page-position form for every drag shape (an inline
        // drawing dragged in collab mode becomes floating, like Word's
        // wrap-on-drag).
        if (this.host.onIntent && this.host.doc.stableIds) {
          const src = binding.item.src!;
          const target = this.drawingIntentTarget(src);
          if (target !== null) {
            el.style.left = `${left0}px`;
            el.style.top = `${top0}px`;
            const dx = (me.clientX - startX) / zoom;
            const dy = (me.clientY - startY) / zoom;
            // Clamp onto the page sheet (see the drawingHit drag branch).
            const surfaceEl = el.closest(".dxw-page")?.firstElementChild as HTMLElement | null;
            const pageW = (surfaceEl && parseFloat(surfaceEl.style.width)) || this.host.doc.sections[0]?.props.pageWidth || 816;
            const pageH = (surfaceEl && parseFloat(surfaceEl.style.height)) || this.host.doc.sections[0]?.props.pageHeight || 1056;
            const objW = rect0.width / zoom;
            const objH = rect0.height / zoom;
            const x = Math.max(0, Math.min(binding.item.x + dx, pageW - objW));
            const y = Math.max(0, Math.min(binding.item.y + dy, pageH - objH));
            const want = { x: rect0.left + me.clientX - startX, y: rect0.top + me.clientY - startY };
            if (!floating) {
              setImageWrap(this.host.doc, src, "square");
              this.host.onIntent({ kind: "setImageWrap", ...target, mode: "square" });
            }
            // Renders either way: the setImageWrap above still has to paint
            // when the object has no anchor to position.
            if (!this.placeFloatingOnPage(src, target, x, y, want)) this.host.rerender();
            this.reselectImage(src, want);
            return;
          }
        }
        if (floating) {
          const src = binding.item.src!;
          // Desired landing spot in CLIENT space (valid across pages; the
          // scroll position survives re-renders). Clamp it fully onto the
          // drop page (nearest page when released in the gap/past an edge):
          // Word never lets a drag strand an object off the sheet, and the
          // closed-loop residual correction would otherwise faithfully drag
          // the image back to the off-page point.
          let wantClientLeft = rect0.left + (me.clientX - startX);
          let wantClientTop = rect0.top + (me.clientY - startY);
          {
            const cx = wantClientLeft + rect0.width / 2;
            const cy = wantClientTop + rect0.height / 2;
            let dropPage = (document.elementFromPoint(cx, cy) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
            if (!dropPage) {
              let bestD = Infinity;
              for (const p of Array.from(this.host.getHandle()?.root.querySelectorAll<HTMLElement>(".dxw-page") ?? [])) {
                const pr = p.getBoundingClientRect();
                const ddx = cx < pr.left ? pr.left - cx : cx > pr.right ? cx - pr.right : 0;
                const ddy = cy < pr.top ? pr.top - cy : cy > pr.bottom ? cy - pr.bottom : 0;
                const d = ddx * ddx + ddy * ddy;
                if (d < bestD) {
                  bestD = d;
                  dropPage = p;
                }
              }
            }
            if (dropPage) {
              const pr = dropPage.getBoundingClientRect();
              wantClientLeft = Math.max(pr.left, Math.min(wantClientLeft, pr.right - rect0.width));
              wantClientTop = Math.max(pr.top, Math.min(wantClientTop, pr.bottom - rect0.height));
            }
          }
          // moveFloatingDrawing reads the element's CURRENT rect - restore the
          // pre-drag position first so the client delta isn't applied twice.
          el.style.left = `${left0}px`;
          el.style.top = `${top0}px`;
          if (this.moveFloatingDrawing(binding, wantClientLeft - rect0.left, wantClientTop - rect0.top)) {
            this.host.rerender();
            // Re-anchoring resolves offsets from the NEW anchor's column
            // origin (a table cell's text area, not the page margin), which
            // moveFloatingDrawing cannot know. Measure the landing spot and
            // correct the residual once - exact for any anchor container,
            // including a drop on a DIFFERENT page. A header/footer image
            // paints one instance per page from this src — measure the
            // instance nearest the drop point, not the first page's copy,
            // or the "correction" is whole pages long and flings the image
            // off every sheet.
            const want = { x: wantClientLeft, y: wantClientTop };
            const landed = nearestInstance(
              (this.host.getHandle()?.images ?? []).filter((b) => b.item.src === src),
              want,
            );
            if (landed) {
              const lr = landed.el.getBoundingClientRect();
              const errX = (wantClientLeft - lr.left) / zoom;
              const errY = (wantClientTop - lr.top) / zoom;
              if (Math.hypot(errX, errY) > 1 && adjustFloatingPosition(this.host.doc, src, errX, errY)) {
                this.host.rerender();
              }
            }
            this.reselectImage(src, want);
          } else {
            // Drop rejected: snap the preview back.
            el.style.left = `${left0}px`;
            el.style.top = `${top0}px`;
            this.reselectImage(src, { x: rect0.left, y: rect0.top });
          }
        } else if (moveAsObject) {
          const src = binding.item.src!;
          const dx = (me.clientX - startX) / zoom;
          const dy = (me.clientY - startY) / zoom;
          const want = { x: rect0.left + me.clientX - startX, y: rect0.top + me.clientY - startY };
          el.style.left = `${left0}px`;
          el.style.top = `${top0}px`;
          setImageWrap(this.host.doc, src, "square", { x: 0, y: 0 });
          if (this.placeFloatingOnPage(src, null, binding.item.x + dx, binding.item.y + dy, want)) {
            this.reselectImage(src, want);
          }
        } else {
          // Keep the drop in the image's own region: a body image dropped on
          // footer text must land at the nearest BODY position, not move into
          // the footer part (part-scoped r:embed rels dangle there — the
          // image would silently vanish).
          const imgRegion = this.regionOf(binding.item.src!);
          let dest = this.caretFromPoint(me.clientX, me.clientY) ?? this.nearestCaret(me.clientX, me.clientY);
          if (dest && this.regionOf(dest.t) !== imgRegion) {
            dest = this.nearestCaret(me.clientX, me.clientY, imgRegion);
          }
          if (dest && moveDrawingTo(this.host.doc, binding.item.src!, dest.t)) {
            const dropX = this.surfaceX(me.clientX, me.clientY);
            this.floatIfClipped(
              binding.item.src!,
              dest.t,
              binding.item.height,
              dropX !== null ? dropX - binding.item.width / 2 : null,
            );
            this.host.rerender();
            this.reselectImage(binding.item.src!, { x: me.clientX, y: me.clientY });
          } else {
            this.deselectImage();
          }
        }
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
      return true;
    }
    return false;
  }

  private editSmartArtNodeText(src: XmlElement, nodeIndex: number, replacement?: string): void {
    if (this.smartArtTextEditor) {
      this.smartArtTextEditor.input.focus();
      this.smartArtTextEditor.input.select();
      return;
    }
    const binding = this.host.getHandle()?.drawings.find((item) => item.item.src === src);
    const node = binding?.item.smartArtNodes?.find((item) => item.index === nodeIndex);
    const surface = binding?.el.parentElement;
    const original = binding?.item.smartArtData?.items[nodeIndex];
    if (!binding || !node || !surface || original === undefined) return;

    const zoom = this.host.zoom ?? 1;
    const surfaceRect = surface.getBoundingClientRect();
    const drawingRect = binding.el.getBoundingClientRect();
    const input = document.createElement("input");
    input.dataset.dxwSmartArtNodeEditor = String(nodeIndex);
    input.value = replacement ?? original;
    input.setAttribute("aria-label", `Edit SmartArt node ${nodeIndex + 1}`);
    input.style.cssText =
      `position:absolute;left:${(drawingRect.left - surfaceRect.left) / zoom + node.x}px;` +
      `top:${(drawingRect.top - surfaceRect.top) / zoom + node.y}px;width:${node.width}px;height:${node.height}px;` +
      "box-sizing:border-box;border:2px solid #1a73e8;border-radius:4px;background:rgba(255,255,255,.96);" +
      "color:#202124;font:600 14px/1.2 system-ui,sans-serif;text-align:center;padding:4px 8px;" +
      "z-index:2147483647;outline:none;";

    const near = {
      x: drawingRect.left + (node.x + node.width / 2) * zoom,
      y: drawingRect.top + (node.y + node.height / 2) * zoom,
    };
    const finish = (commit: boolean, reselect: boolean) => {
      if (this.smartArtTextEditor?.input !== input) return;
      this.smartArtTextEditor = null;
      const next = input.value;
      input.remove();
      if (commit && next !== original) {
        this.host.history?.checkpoint();
        if (setSmartArtNodeText(this.host.doc, src, nodeIndex, next)) {
          // Collab: ride the wire (A17 pattern).
          if (this.host.onIntent && this.host.doc.stableIds) {
            const target = this.drawingIntentTarget(src);
            if (target !== null) this.host.onIntent({ kind: "setSmartArtNodeText", ...target, index: nodeIndex, text: next });
          }
          this.host.rerender();
        }
      }
      if (reselect) this.reselectImage(src, near, nodeIndex);
      this.focusText();
    };
    this.smartArtTextEditor = { input, finish };
    input.addEventListener("mousedown", (event) => event.stopPropagation());
    input.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.key === "Enter") {
        event.preventDefault();
        finish(true, true);
      } else if (event.key === "Escape") {
        event.preventDefault();
        finish(false, true);
      }
    });
    input.addEventListener("blur", () => finish(true, true));
    surface.appendChild(input);
    input.focus();
    if (replacement === undefined) input.select();
    else input.setSelectionRange(input.value.length, input.value.length);
  }

  private editDrawingWordArt(src: XmlElement): void {
    if (this.wordArtTextEditor) {
      this.wordArtTextEditor.input.focus();
      this.wordArtTextEditor.input.select();
      return;
    }
    const binding = this.host.getHandle()?.drawings.find((item) => item.item.src === src);
    const art = binding?.el ?? (this.selectedImage?.src === src ? this.selectedImage.el : null);
    const surface = art?.parentElement;
    if (!art || !surface) return;

    const original = drawingWordArtText(src);
    const input = document.createElement("input");
    input.dataset.dxwWordartEditor = "1";
    input.value = original;
    input.setAttribute("aria-label", "Edit WordArt text");
    input.style.cssText =
      `position:absolute;left:${art.style.left};top:${art.style.top};width:${art.style.width};height:${art.style.height};` +
      "box-sizing:border-box;border:2px solid #1a73e8;border-radius:3px;background:rgba(255,255,255,.94);" +
      "color:#2e74b5;font:700 20px/1.1 system-ui,sans-serif;padding:2px 6px;z-index:2147483647;outline:none;";
    input.style.transform = art.style.transform;
    input.style.transformOrigin = art.style.transformOrigin;

    const finish = (commit: boolean, reselect: boolean) => {
      if (this.wordArtTextEditor?.input !== input) return;
      this.wordArtTextEditor = null;
      const next = input.value;
      input.remove();
      if (commit && next !== original) {
        this.host.history?.checkpoint();
        if (setDrawingWordArtText(this.host.doc, src, next)) {
          // Collab: ride the wire (A17 pattern).
          if (this.host.onIntent && this.host.doc.stableIds) {
            const target = this.drawingIntentTarget(src);
            if (target !== null) this.host.onIntent({ kind: "setDrawingWordArtText", ...target, text: next });
          }
          this.host.rerender();
        }
      }
      if (reselect) this.reselectImage(src);
      this.focusText();
    };
    this.wordArtTextEditor = { input, finish };
    input.addEventListener("mousedown", (event) => event.stopPropagation());
    input.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.key === "Enter") {
        event.preventDefault();
        finish(true, true);
      } else if (event.key === "Escape") {
        event.preventDefault();
        finish(false, true);
      }
    });
    input.addEventListener("blur", () => finish(true, true));
    surface.appendChild(input);
    input.focus();
    input.select();
  }

  // ---------- caret placement ----------

  private onMouseUp = (e: MouseEvent): void => {
    if (this.suppressNextMouseUp) {
      this.suppressNextMouseUp = false;
      this.pendingClickTypeCheckpoint = false;
      this.clickTypeCheckpointUntil = 0;
      return;
    }
    this.pendingClickTypeCheckpoint = false;
    this.clickTypeCheckpointUntil = 0;
    this.pendingFormat = null; // clicking moves the caret: pending format dies
    if (this.dragSelecting) {
      // Finalize a drag-selection: keep it, don't collapse to a caret.
      this.dragSelecting = false;
      this.notifySelection();
      this.focusText();
      return;
    }
    // A mouseup inside the selection chrome (wrap bar, resize handles) must
    // not deselect: removing the bar between mousedown and mouseup detaches
    // the button and the browser never composes its click (the second wrap
    // change in a row silently did nothing).
    if (this.imageOverlay?.contains(e.target as Node) || this.imageToolbar?.contains(e.target as Node)) return;
    if (this.cropSession?.overlay.contains(e.target as Node)) return;
    if (this.wordArtOverlay?.contains(e.target as Node)) return;
    if (this.wordArtTextEditor?.input.contains(e.target as Node)) return;
    if (this.smartArtTextEditor?.input.contains(e.target as Node)) return;
    if (this.selectedInkGroup?.overlay.contains(e.target as Node)) return;
    if ((e.target as HTMLElement | null)?.closest?.("[data-dxw-model3d-viewer]")) return;
    this.deselectInkGroup();
    this.deselectImage();
    this.deselectWordArt();
    // A click on an equation opens the inline math editor (Word: math zone).
    const mathEl = (e.target as HTMLElement | null)?.closest?.("[data-dxw-math]") as HTMLElement | null;
    if (mathEl) {
      const binding = this.host.getHandle()?.bindings.find((b) => b.el === mathEl);
      if (binding?.item.mathSrc && !this.refuses("content", [])) {
        this.openMathEditor(binding.item.mathSrc, e.clientX, e.clientY);
        return;
      }
    }
    // Word UX: double-click a footnote/endnote reference mark to jump to its
    // note at the page bottom (the mark is synthetic; renderText tags it).
    if (e.detail >= 2) {
      const refEl = (document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null)?.closest(
        "[data-note-ref]",
      ) as HTMLElement | null;
      const noteId = refEl?.dataset.noteRef ? parseInt(refEl.dataset.noteRef, 10) : NaN;
      if (Number.isFinite(noteId) && this.jumpToFootnote(noteId)) return;
    }
    const onGlyph = this.caretFromPoint(e.clientX, e.clientY);
    let caret = onGlyph ?? this.nearestCaret(e.clientX, e.clientY);
    // Click-and-type adds paragraphs, which protection does not allow.
    const clickAndType = !onGlyph && e.detail === 1 && !e.shiftKey && !this.refuses("content", []);
    if (clickAndType && !this.inHeaderFooter) {
      caret = this.extendCaretAfterPageTable(e.clientX, e.clientY) ?? caret;
    }
    let region = caret ? this.regionOf(caret.t) : "body";
    const storyObject = (e.target as HTMLElement | null)?.closest?.(
      "[data-dxw-textbox-story-object]",
    ) as HTMLElement | null;
    const storyObjectSource = storyObject
      ? this.host.getHandle()?.drawings.find((binding) => binding.el === storyObject)?.item.src
      : undefined;
    let inTextboxStory =
      (!!onGlyph && this.belongsToTextboxStory(onGlyph.t)) ||
      (!!this.textboxStory && storyObjectSource === this.textboxStory);
    if (this.textboxStory) {
      if (inTextboxStory) {
        // Story text has its own editing scope even when its OOXML owner is a
        // header part; it never turns on ordinary header/footer chrome.
        region = "body";
      } else {
        this.textboxStory = null;
        this.textboxStoryPage = null;
        caret = onGlyph && this.regionOf(onGlyph.t) === "body"
          ? onGlyph
          : this.nearestCaret(e.clientX, e.clientY, "body");
        region = "body";
        inTextboxStory = false;
      }
    }
    // Word UX: a double-click in the top/bottom margin band is header/footer
    // intent even when the nearest text is body text (or there is none at
    // all - e.g. pleading paper, whose header is one VML sidebar and no
    // typed text). Give the part an editable caret target if it lacks one.
    if (!this.inHeaderFooter && !inTextboxStory && !onGlyph && e.detail >= 2) {
      const bandPage = (document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null)?.closest(
        ".dxw-page",
      ) as HTMLElement | null;
      const band = bandPage ? this.hfBandAt(bandPage, e.clientY) : null;
      if (band) {
        const hfCaret = this.hfCaretForBand(bandPage!, band);
        if (hfCaret) {
          caret = hfCaret;
          region = "hf";
        }
      }
    }
    if (region === "hf") {
      const pageEl = (document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null)?.closest(
        ".dxw-page",
      ) as HTMLElement | null;
      if (pageEl?.dataset.page) this.hfPage = pageEl.dataset.page;
    }

    if (region === "hf" && !this.inHeaderFooter) {
      // Word UX: double-click enters header/footer editing.
      if (e.detail >= 2 && caret) {
        this.textboxStory = null;
        this.textboxStoryPage = null;
        this.inHeaderFooter = true;
        this.applyHfChrome();
        this.clearSelection();
        this.caret = caret;
        this.positionCaret();
        this.focusText();
        return;
      }
      // A single click squarely ON header/footer text is gated (Word: the
      // header is inert until you double-click). Only a click in WHITESPACE
      // whose nearest text happens to be an hf span (page edges) retries the
      // nearest body text.
      if (onGlyph) {
        this.hideCaret();
        return;
      }
      const bodyCaret = this.nearestCaret(e.clientX, e.clientY, "body");
      if (bodyCaret) {
        caret = bodyCaret;
        region = "body";
      } else {
        this.hideCaret();
        return;
      }
    }
    if (region === "body" && this.inHeaderFooter) {
      // Word UX: the dimmed body is inert; double-click returns to body
      // editing (single clicks stay in the header/footer).
      if (e.detail < 2 || !caret) return;
      this.inHeaderFooter = false;
      this.hfPage = null;
      this.applyHfChrome();
      this.clearSelection();
      this.caret = caret;
      this.positionCaret();
      this.focusText();
      return;
    } else if (region === "body") {
      this.inHeaderFooter = false;
      this.hfPage = null;
    }

    if (caret && region === "body" && clickAndType) {
      const columnCaret = this.extendCaretIntoLaterColumn(caret, e.clientX, e.clientY);
      caret = columnCaret
        ? this.extendCaretIntoBodyWhitespace(columnCaret, e.clientX, e.clientY, false) ?? columnCaret
        : this.extendCaretBelowFloatingTable(caret, e.clientX, e.clientY) ??
          this.extendCaretIntoBodyWhitespace(caret, e.clientX, e.clientY) ??
          caret;
    }

    if (caret && e.shiftKey) {
      const anchor = this.anchorPoint();
      if (anchor) {
        this.setSelectionOrCaret(anchor, { t: caret.t, offset: caret.offset });
        return;
      }
    }
    if (caret && e.detail >= 3) {
      this.selectParagraphAt(caret);
      this.focusText();
      return;
    }
    if (caret && e.detail >= 2) {
      this.clearSelection();
      this.selectWordAt(caret);
      this.focusText();
      return;
    }
    // A plain click collapses any owned selection and places the caret.
    if (this.selection) this.clearSelection();
    this.dismissSuggestionPopover();
    if (caret) {
      this.caret = caret;
      this.positionCaret();
      this.focusText();
      // A click on a tracked change offers accept/reject (view-only or while
      // suggesting). Placing the caret still works so the text stays editable.
      const ref = this.revisionAtCaret();
      if (ref) this.showSuggestionPopover(ref, e.clientX, e.clientY);
    } else {
      this.hideCaret();
    }
    // Caret moves change toolbar state (current paragraph style etc.).
    this.notifySelection();
  };

  /** Accept/reject popover for a clicked suggestion. Styled to match the
   * editor chrome (DocxToolbar): white surface, 8px radius, soft shadow, a
   * revision-ink kind chip, and a primary/secondary pill button pair. */
  private showSuggestionPopover(ref: RevisionRef, clientX: number, clientY: number): void {
    this.dismissSuggestionPopover();
    const label = REVISION_LABEL[ref.kind];
    // Insertion green and deletion red match the markup renderer's revision
    // colors. A FORMATTING change gets neither: the renderer paints it as the
    // new formatting, with no ink of its own, so the card takes the editor's
    // accent rather than claim text was added or removed.
    const ink = label.ink;
    // Author + date come off the revision element (w:author / w:date). Word
    // stamps these on every w:ins/w:del; show them so a reviewer sees WHO
    // suggested the change and WHEN, like Google Docs' suggestion card.
    const attrEndingWith = (suffix: string): string | undefined => {
      const key = Object.keys(ref.el.attrs).find((k) => k.toLowerCase().endsWith(suffix));
      return key ? ref.el.attrs[key] : undefined;
    };
    const author = ref.author || attrEndingWith("author") || "Unknown";
    const rawDate = attrEndingWith("date");
    const when = readWordDate(rawDate, attrEndingWith("dateutc"));
    const dateText = when ? when.toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" }) : "";
    const initials = author
      .trim()
      .split(/\s+/)
      .filter(Boolean)
      .map((p) => p[0])
      .slice(0, 2)
      .join("")
      .toUpperCase() || "?";

    const box = document.createElement("div");
    box.dataset.dxwSuggestPopover = "1";
    box.style.cssText =
      "position:fixed;z-index:1000;display:flex;flex-direction:column;gap:8px;background:#fff;" +
      "border:1px solid #dadce0;border-radius:10px;box-shadow:0 4px 20px rgba(0,0,0,.18);" +
      "padding:10px 12px;font:12.5px system-ui,sans-serif;color:#3c4043;min-width:210px;max-width:280px;";
    box.style.left = `${Math.max(8, Math.min(clientX - 60, window.innerWidth - 292))}px`;
    box.style.top = `${clientY + 16}px`;

    // Header: avatar + author + kind/date.
    const head = document.createElement("div");
    head.style.cssText = "display:flex;align-items:center;gap:8px;";
    const avatar = document.createElement("span");
    avatar.style.cssText =
      `width:26px;height:26px;border-radius:50%;flex-shrink:0;background:${ink};color:#fff;` +
      `display:flex;align-items:center;justify-content:center;font:600 10.5px system-ui,sans-serif;`;
    avatar.textContent = initials;
    const who = document.createElement("div");
    who.style.cssText = "min-width:0;line-height:1.25;";
    const nameEl = document.createElement("div");
    nameEl.style.cssText = "font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;";
    nameEl.textContent = author;
    const sub = document.createElement("div");
    sub.style.cssText = `font-size:11px;color:${ink};`;
    sub.textContent = label.text + (dateText ? ` · ${dateText}` : "");
    who.append(nameEl, sub);
    head.append(avatar, who);
    box.appendChild(head);

    const btnRow = document.createElement("div");
    btnRow.style.cssText = "display:flex;gap:8px;justify-content:flex-end;";

    const mkBtn = (text: string, title: string, primary: boolean, fn: () => void): void => {
      const b = document.createElement("button");
      b.textContent = text;
      b.title = title;
      const base = primary
        ? "border:1px solid #1a73e8;background:#1a73e8;color:#fff;"
        : "border:1px solid #dadce0;background:#fff;color:#3c4043;";
      b.style.cssText =
        base + "border-radius:14px;padding:4px 14px;cursor:pointer;font:600 12px system-ui,sans-serif;";
      b.addEventListener("mouseenter", () => {
        b.style.background = primary ? "#1765cc" : "#f1f3f4";
      });
      b.addEventListener("mouseleave", () => {
        b.style.background = primary ? "#1a73e8" : "#fff";
      });
      b.addEventListener("mousedown", (me) => {
        me.preventDefault();
        me.stopPropagation();
      });
      b.addEventListener("click", (ce) => {
        ce.stopPropagation();
        fn();
      });
      btnRow.appendChild(b);
    };
    box.appendChild(btnRow);
    mkBtn("✓ Accept", "Accept this suggestion", true, () => this.acceptRevisionRef(ref));
    mkBtn("✗ Reject", "Reject this suggestion", false, () => this.rejectRevisionRef(ref));
    document.body.appendChild(box);
    this.suggestionPopover = box;
  }

  private dismissSuggestionPopover(): void {
    this.suggestionPopover?.remove();
    this.suggestionPopover = null;
  }

  /** True when the element belongs to the region currently being edited. */
  private inActiveRegion(t: XmlElement): boolean {
    const owner = (this.host.getHandle()?.bindingsByText.get(t) ?? [])
      .find((binding) => binding.item.textboxStory)?.item.textboxStory;
    if (owner) return this.textboxStory === owner;
    if (this.textboxStory) return false;
    return (this.regionOf(t) === "hf") === this.inHeaderFooter;
  }

  /** Which part tree the element lives in: document body or header/footer. */
  private mathEditorEl: HTMLDivElement | null = null;

  /**
   * The wire address of an equation edit, or null when the equation has none.
   * The math intents are BLOCK-addressed and a block may hold several
   * equations, so the address is the block plus the equation's position in
   * document order under it — the same order the remote apply counts in
   * (collab apply.ts mathIn).
   *
   * Must be called BEFORE the mutation: setMathLinear/deleteMath refresh the
   * document, and deleteMath detaches the subtree the walk starts from.
   */
  private mathIntentTarget(oMathEl: XmlElement): { blockId: number; mathIndex: number } | null {
    const ids = this.host.doc.stableIds;
    if (!ids) return null;
    let blockEl: XmlElement | null = null;
    for (let cur: XmlElement | null = oMathEl; cur; cur = this.host.doc.findParentOf(cur) ?? null) {
      const ln = localName(cur.name);
      if ((ln === "p" || ln === "tbl") && ids.idOf(cur) !== undefined) {
        blockEl = cur;
        break;
      }
    }
    const blockId = blockEl ? ids.idOf(blockEl) : undefined;
    if (!blockEl || blockId === undefined) return null;
    const mathIndex = mathsIn(blockEl).indexOf(oMathEl);
    return mathIndex < 0 ? null : { blockId, mathIndex };
  }

  /**
   * Inline equation editor. One consistent popover for every equation: it
   * shows the equation's linear form. Equations that round-trip losslessly
   * through that form are editable (linear text in, OMML back out); equations
   * whose structure the linear form can't represent (matrices, n-ary/limit
   * over-under groups, accents, equation arrays) open read-only so a stray
   * edit can never silently rewrite their OMML.
   */
  private openMathEditor(oMathEl: XmlElement, clientX: number, clientY: number): void {
    this.closeMathEditor();
    this.hideCaret();
    const original = mathLinearOf(this.host.doc, oMathEl);
    const editable = isLinearSafe(oMathEl);
    const box = document.createElement("div");
    box.style.cssText =
      "position:fixed;z-index:1000;background:#fff;border:1px solid #dadce0;border-radius:8px;" +
      "box-shadow:0 4px 16px rgba(0,0,0,.18);padding:8px;display:flex;flex-direction:column;gap:6px;" +
      "font:13px system-ui,sans-serif;";
    box.style.left = `${Math.max(8, clientX - 140)}px`;
    box.style.top = `${clientY + 14}px`;
    const row = document.createElement("div");
    row.style.cssText = "display:flex;gap:6px;align-items:center;";
    const input = document.createElement("input");
    input.value = original;
    input.title = "Linear math: x^2, x_i, {a+b}/{2}, √{x}, √[n]{x}";
    input.style.cssText =
      "width:260px;border:1px solid #dadce0;border-radius:6px;padding:5px 8px;outline:none;" +
      "font:14px 'Cambria Math','STIX Two Math',serif;transition:border-color .12s,background .12s;";
    const caption = document.createElement("div");
    caption.style.cssText = "font:11px system-ui,sans-serif;color:#5f6368;max-width:300px;";
    row.appendChild(input);
    box.appendChild(row);
    box.appendChild(caption);
    document.body.appendChild(box);
    this.mathEditorEl = box;

    const deleteEquation = () => {
      this.host.history?.checkpoint();
      if (this.host.onIntent && this.host.doc.stableIds) {
        // Collab (A17): encode the address BEFORE mutating, apply the exact
        // canonical intent function with the same args, then emit. An
        // unaddressable equation is an honest no-op — never a local-only
        // delete, which is what silently forked the room.
        const target = this.mathIntentTarget(oMathEl);
        if (target && deleteMath(this.host.doc, oMathEl)) {
          this.host.onIntent({ kind: "deleteMath", ...target });
          this.host.rerender();
        }
      } else if (deleteMath(this.host.doc, oMathEl)) {
        this.host.rerender();
      }
      this.closeMathEditor();
      this.focusText();
    };
    const remove = document.createElement("button");
    remove.textContent = "Delete";
    remove.setAttribute("aria-label", "Delete equation");
    remove.style.cssText =
      "border:1px solid #f1a7a2;border-radius:14px;padding:3px 12px;cursor:pointer;background:#fff;color:#b3261e;";
    remove.addEventListener("click", deleteEquation);

    if (!editable) {
      // Read-only: the structure can't be represented as linear text, so we
      // never let it be rewritten. Show the approximation for reference only.
      input.readOnly = true;
      input.style.background = "#f1f3f4";
      input.style.color = "#5f6368";
      caption.textContent = "Structured equation — text editing is disabled to protect its formatting.";
      row.appendChild(remove);
      setTimeout(() => input.select(), 0);
      input.addEventListener("keydown", (ke) => {
        ke.stopPropagation();
        if (ke.key === "Escape" || ke.key === "Enter") {
          this.closeMathEditor();
          this.focusText();
        }
      });
    } else {
      caption.textContent = "Linear math: x^2, x_i, {a+b}/{2}, √{x}, √[n]{x}. Enter to apply.";
      const apply = document.createElement("button");
      apply.textContent = "Apply";
      apply.style.cssText =
        "border:1px solid #dadce0;border-radius:14px;padding:3px 12px;cursor:pointer;background:#1a73e8;color:#fff;";
      row.appendChild(apply);
      row.appendChild(remove);
      const reject = () => {
        input.style.borderColor = "#d93025";
        input.style.background = "#fce8e6";
        caption.textContent = "That can't be turned into an equation — check the brackets and try again.";
        setTimeout(() => {
          input.style.borderColor = "#dadce0";
          input.style.background = "#fff";
        }, 900);
      };
      const commitMath = () => {
        const val = input.value.trim();
        if (!val) {
          deleteEquation();
          return;
        }
        // Unchanged text: never rewrite (an accidental Apply must be a no-op).
        if (val === original.trim()) {
          this.closeMathEditor();
          this.focusText();
          return;
        }
        // The text must be a representable equation before we touch the OMML.
        const parsed = parseMathLinear(val);
        if (parsed.length === 0 || !linearizeMath(parsed).trim()) {
          reject();
          return;
        }
        this.host.history?.checkpoint();
        if (this.host.onIntent && this.host.doc.stableIds) {
          // Collab (A17): same canonical function, same args, emitted — this
          // popover was the last equation edit that mutated locally and never
          // rode the wire (user repro: a fraction added here reached nobody).
          const target = this.mathIntentTarget(oMathEl);
          if (target && setMathLinear(this.host.doc, oMathEl, val)) {
            this.host.onIntent({ kind: "setMathLinear", ...target, mathText: val });
            this.host.rerender();
          }
        } else if (setMathLinear(this.host.doc, oMathEl, val)) {
          this.host.rerender();
        }
        this.closeMathEditor();
        // Return keyboard focus to the document so undo works immediately.
        this.focusText();
      };
      input.addEventListener("keydown", (ke) => {
        ke.stopPropagation();
        if (ke.key === "Enter") commitMath();
        if (ke.key === "Escape") {
          this.closeMathEditor();
          this.focusText();
        }
      });
      apply.addEventListener("click", commitMath);
      setTimeout(() => input.focus(), 0);
    }

    const close = (me: MouseEvent) => {
      if (!box.contains(me.target as Node)) {
        this.closeMathEditor();
        document.removeEventListener("mousedown", close);
      }
    };
    setTimeout(() => document.addEventListener("mousedown", close), 0);
  }

  private closeMathEditor(): void {
    this.mathEditorEl?.remove();
    this.mathEditorEl = null;
  }

  /** Header/footer margin band under a client-space y, if any. */
  private hfBandAt(pageEl: HTMLElement, clientY: number): "header" | "footer" | null {
    const rect = pageEl.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const y = (clientY - rect.top) / zoom;
    const bodyTop = parseFloat(pageEl.dataset.bodyTop ?? "0");
    const bodyBottom = parseFloat(pageEl.dataset.bodyBottom ?? "1e9");
    if (y < bodyTop) return "header";
    if (y > bodyBottom) return "footer";
    return null;
  }

  /** Root element kind of a node: header, footer, or body document. */
  private hfRootOf(t: XmlElement): { root: XmlElement; kind: "hdr" | "ftr" } | null {
    let cur: XmlElement | undefined = t;
    let root: XmlElement | undefined;
    while (cur) {
      root = cur;
      cur = this.host.doc.findParentOf(cur);
    }
    const ln = root ? localName(root.name) : "";
    return root && (ln === "hdr" || ln === "ftr") ? { root, kind: ln as "hdr" | "ftr" } : null;
  }

  /**
   * A caret target inside the header/footer rendered in the given band of a
   * page. When the part has no directly typed text (pleading paper: all its
   * text sits inside an anchored VML textbox), an empty run is added to its
   * last paragraph so a real header can be typed alongside the shapes.
   *
   * This is the single choke point for BOTH ways into header/footer editing
   * (the ribbon's Header/Footer buttons and the Word-style double-click in the
   * margin band), so it is where collab correctness is enforced: creating the
   * part rides the wire as ensureHeaderFooter, and the one remaining local-only
   * mutation below is an honest no-op in a room.
   */
  private hfCaretForBand(pageEl: HTMLElement, band: "header" | "footer"): Caret | null {
    const handle = this.host.getHandle();
    if (!handle) return null;
    const inCollab = !!(this.host.onIntent && this.host.doc.stableIds);
    const wantKind = band === "header" ? "hdr" : "ftr";
    let part: XmlElement | null = null;
    for (const b of handle.bindings) {
      if (!b.item.src?.t) continue;
      if (b.el.closest(".dxw-page") !== pageEl) continue;
      const hf = this.hfRootOf(b.item.src.t as XmlElement);
      if (hf?.kind === wantKind) {
        part = hf.root;
        break;
      }
    }
    if (!part) {
      // No header/footer exists yet - create one like Word does on first
      // entry into the band. In collab this creates a whole PART (rel +
      // content-type override + sectPr references), so it must ride the wire:
      // canonical function, same arg, carried ids for the part's paragraph and
      // run, then emit.
      if (this.refuses("content", [])) return null;
      if (inCollab) {
        const nodeIds = this.host.allocIds?.(8) ?? [];
        const before = this.trackedNodeSet();
        part = this.host.doc.ensureHfPart(band);
        this.assignFreshTrackedIds(before, nodeIds);
        this.host.onIntent!({ kind: "ensureHeaderFooter", hfKind: band, nodeIds });
      } else {
        part = this.host.doc.ensureHfPart(band);
      }
      this.host.rerender();
    }
    const paras = part.children.filter((c) => localName(c.name) === "p");
    const last = paras[paras.length - 1];
    if (!last) return null;
    // A w:t directly under one of the paragraph's own runs (never inside an
    // anchored shape's textbox).
    const caretAt = (tEl: XmlElement, offset: number): Caret | null => {
      const b = this.host.getHandle()?.bindings.find((bd) => bd.item.src?.t === tEl);
      return b?.item.src ? { t: tEl, run: b.item.src.run, offset } : null;
    };
    for (const r of last.children) {
      if (localName(r.name) !== "r") continue;
      for (const c of r.children) {
        if (localName(c.name) === "t") return caretAt(c, c.text.length);
      }
    }
    // The part renders but has no directly typed text (pleading paper: all of
    // it lives inside an anchored VML textbox). Giving it one takes a
    // structural mutation with no wire form, so in a room this header simply
    // can't be entered — an honest no-op beats a local-only run that forks the
    // document. (Follow-on: an appendHfRun intent would restore it.)
    if (inCollab) return null;
    const w = last.name.includes(":") ? last.name.slice(0, last.name.indexOf(":") + 1) : "";
    const t: XmlElement = { name: `${w}t`, attrs: { "xml:space": "preserve" }, children: [], text: "" };
    last.children.push({ name: `${w}r`, attrs: {}, children: [t], text: "" });
    this.host.doc.refresh();
    this.host.rerender();
    return caretAt(t, 0);
  }

  private regionOf(t: XmlElement): "body" | "hf" {
    if (this.regionModelVersion !== this.host.doc.modelVersion) {
      this.headerFooterElements = new WeakSet<XmlElement>();
      const visit = (element: XmlElement): void => {
        this.headerFooterElements.add(element);
        for (const child of element.children) visit(child);
      };
      for (const root of this.host.doc.revisionRoots()) {
        const name = localName(root.name);
        if (name === "hdr" || name === "ftr") visit(root);
      }
      this.regionModelVersion = this.host.doc.modelVersion;
    }
    return this.headerFooterElements.has(t) ? "hf" : "body";
  }

  /**
   * Snap to the closest character boundary on the clicked line — makes
   * clicks in whitespace, margins, and past line ends behave predictably.
   */
  private nearestCaret(x: number, y: number, regionFilter?: "body" | "hf"): Caret | null {
    const handle = this.host.getHandle();
    if (!handle) return null;
    // Resolve the page under (or nearest to) the pointer once, then compare
    // in surface coordinates from item geometry — calling
    // getBoundingClientRect per binding is far too slow for drag handlers
    // on large documents.
    let pageEl = (document.elementFromPoint(x, y) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
    if (!pageEl) {
      let bestD = Infinity;
      for (const p of Array.from(handle.root.querySelectorAll<HTMLElement>(".dxw-page"))) {
        const r = p.getBoundingClientRect();
        const dx = x < r.left ? r.left - x : x > r.right ? x - r.right : 0;
        const dy = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0;
        const d = dx * dx + dy * dy;
        if (d < bestD) {
          bestD = d;
          pageEl = p;
        }
      }
    }
    const surface = pageEl?.firstElementChild as HTMLElement | null;
    if (!surface) return null;
    const srect = surface.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const lx = (x - srect.left) / zoom;
    const ly = (y - srect.top) / zoom;

    const tableBoundsByText = new Map<XmlElement, { left: number; right: number; top: number; bottom: number }>();
    for (const grip of handle.grips) {
      if (grip.item.axis !== "move" || grip.el.parentElement !== surface) continue;
      const bounds = {
        left: grip.item.x,
        right: grip.item.x2 ?? grip.item.x,
        top: grip.item.y1,
        bottom: grip.item.y2,
      };
      const visit = (node: XmlElement) => {
        if (localName(node.name) === "t" || localName(node.name) === "delText") {
          tableBoundsByText.set(node, bounds);
        }
        for (const child of node.children) visit(child);
      };
      visit(grip.item.tbl);
    }

    let best: { binding: TextBinding; after: boolean } | null = null;
    let bestDist = Infinity;
    const regionOk = (b: TextBinding): boolean =>
      this.inActiveRegion(b.item.src!.t as XmlElement) &&
      (!regionFilter || this.regionOf(b.item.src!.t as XmlElement) === regionFilter);
    const positionOk = (b: TextBinding): boolean => {
      const bounds = tableBoundsByText.get(b.item.src!.t as XmlElement);
      return !bounds ||
        (lx >= bounds.left - 1 && lx <= bounds.right + 1 && ly >= bounds.top - 1 && ly <= bounds.bottom + 1);
    };
    for (const b of handle.bindings) {
      if (!b.item.src?.t) continue;
      if (b.el.parentElement !== surface) continue;
      if (!regionOk(b)) continue;
      if (!positionOk(b)) continue;
      if (ly < b.item.lineTop - 2 || ly > b.item.lineTop + b.item.lineHeight + 2) continue;
      const x0 = b.item.x;
      const x1 = b.item.x + b.item.width;
      const dx = lx < x0 ? x0 - lx : lx > x1 ? lx - x1 : 0;
      if (dx < bestDist) {
        bestDist = dx;
        best = { binding: b, after: lx > x1 };
      }
    }
    if (!best) {
      // Nothing on the click's line (e.g. an empty table cell taller than one
      // text line, or blank space between lines): choose the nearest line
      // vertically, then use horizontal distance to break ties. Table-cell
      // bindings participate only while the pointer is inside that table.
      let bestDy = Infinity;
      let bestDx = Infinity;
      let bestAfter = false;
      for (const b of handle.bindings) {
        if (!b.item.src?.t) continue;
        if (b.el.parentElement !== surface) continue;
        if (!regionOk(b)) continue;
        if (!positionOk(b)) continue;
        const top = b.item.lineTop;
        const bottom = top + b.item.lineHeight;
        const dy = ly < top ? top - ly : ly > bottom ? ly - bottom : 0;
        const x0 = b.item.x;
        const x1 = b.item.x + b.item.width;
        const dx = lx < x0 ? x0 - lx : lx > x1 ? lx - x1 : 0;
        if (dy < bestDy - 0.01 || (Math.abs(dy - bestDy) <= 0.01 && dx < bestDx)) {
          bestDy = dy;
          bestDx = dx;
          best = { binding: b, after: lx > (x0 + x1) / 2 };
          bestAfter = lx > x1;
        }
      }
      if (best) best.after = bestAfter;
    }
    if (!best) return null;
    const src = best.binding.item.src!;
    const item = best.binding.item;
    // `best.after` is a VISUAL side (the click landed past the span's right
    // edge). In an RTL run the visual right edge is the LOGICAL START and the
    // left edge the logical end, so invert the side→offset mapping the LTR
    // path assumes — otherwise a right-margin click on an RTL line snaps to the
    // wrong end of the word.
    const logicalAfter = item.rtl ? !best.after : best.after;
    return {
      t: src.t as XmlElement,
      run: src.run,
      offset: src.offset + (logicalAfter ? item.text.length : 0),
      // Landing after a span's last char keeps the caret on this line even when
      // the next span starts the line below.
      bias: logicalAfter && item.text.length > 0 ? "end" : undefined,
    };
  }

  private columnAtPoint(
    page: HTMLElement,
    x: number,
    y: number,
  ): { index: number; left: number; right: number } | null {
    const bands = JSON.parse(page.dataset.columnBands ?? "[]") as Array<{
      top: number;
      colXs: number[];
      colWidths: number[];
    }>;
    let band = bands[0];
    for (const candidate of bands) {
      if (candidate.top <= y + 0.01) band = candidate;
      else break;
    }
    if (!band || band.colXs.length < 2) return null;
    let best = 0;
    let bestDistance = Infinity;
    for (let i = 0; i < band.colXs.length; i++) {
      const left = band.colXs[i];
      const right = left + band.colWidths[i];
      const distance = x < left ? left - x : x > right ? x - right : 0;
      if (distance < bestDistance) {
        best = i;
        bestDistance = distance;
      }
    }
    return {
      index: best,
      left: band.colXs[best],
      right: band.colXs[best] + band.colWidths[best],
    };
  }

  /** Word columns are one text flow. Clicking an empty later column inserts
   * the column break that Word otherwise exposes through Layout > Breaks, then
   * keeps click-and-type's vertical placement inside that column. */
  private extendCaretIntoLaterColumn(caret: Caret, x: number, y: number): Caret | null {
    const handle = this.host.getHandle();
    const page = (document.elementFromPoint(x, y) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
    const surface = page?.firstElementChild as HTMLElement | null;
    if (!handle || !page || !surface) return null;
    const rect = surface.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const lx = (x - rect.left) / zoom;
    const ly = (y - rect.top) / zoom;
    const targetColumn = this.columnAtPoint(page, lx, ly);
    if (!targetColumn) return null;

    const binding = handle.bindings
      .filter((candidate) =>
        candidate.el.parentElement === surface &&
        candidate.item.src?.t === caret.t &&
        caret.offset >= candidate.item.src.offset &&
        caret.offset <= candidate.item.src.offset + candidate.item.text.length,
      )
      .sort((a, b) => Math.abs(a.item.lineTop - ly) - Math.abs(b.item.lineTop - ly))[0];
    if (!binding) return null;
    const sourceColumn = this.columnAtPoint(
      page,
      binding.item.x + Math.max(1, binding.item.width) / 2,
      binding.item.lineTop,
    );
    if (!sourceColumn || targetColumn.index <= sourceColumn.index) return null;

    const rEl = this.host.doc.findParentOf(caret.t);
    const pEl = rEl && this.host.doc.findParentOf(rEl);
    if (!rEl || !pEl || localName(rEl.name) !== "r" || localName(pEl.name) !== "p") return null;
    const prefix = rEl.name.includes(":") ? rEl.name.slice(0, rEl.name.indexOf(":") + 1) : "";
    const rPr = rEl.children.find((child) => localName(child.name) === "rPr");
    const breakRuns: XmlElement[] = [];
    for (let i = sourceColumn.index; i < targetColumn.index; i++) {
      breakRuns.push({
        name: `${prefix}r`,
        attrs: {},
        children: [
          ...(rPr ? [cloneXml(rPr)] : []),
          { name: `${prefix}br`, attrs: { [`${prefix}type`]: "column" }, children: [], text: "" },
        ],
        text: "",
      });
    }
    const runIndex = pEl.children.indexOf(rEl);
    const oldText = caret.t.text;
    let targetText = caret.t;
    this.host.history?.checkpoint();
    if (caret.offset <= 0) {
      pEl.children.splice(runIndex, 0, ...breakRuns);
    } else {
      const tailText: XmlElement = {
        name: caret.t.name,
        attrs: { ...caret.t.attrs, "xml:space": "preserve" },
        children: [],
        text: oldText.slice(caret.offset),
      };
      const tailRun: XmlElement = {
        name: rEl.name,
        attrs: {},
        children: [...(rPr ? [cloneXml(rPr)] : []), tailText],
        text: "",
      };
      caret.t.text = oldText.slice(0, caret.offset);
      pEl.children.splice(runIndex + 1, 0, ...breakRuns, tailRun);
      targetText = tailText;
    }

    this.caret = { t: targetText, run: caret.run, offset: 0 };
    this.pendingClickTypeCheckpoint = true;
    this.commit(false, "global");
    return this.nearestCaret(x, y, "body") ?? this.caret;
  }

  /** A table can end partway through an intermediate page while the next body
   * block starts on a later page. Word still lets the user click the open body
   * area below that table. Materialize ordinary empty paragraphs between the
   * table and the following block so the requested line becomes editable. */
  private extendCaretAfterPageTable(x: number, y: number): Caret | null {
    // Collab: splices paragraphs after a trailing table with no emission —
    // same fork class as extendCaretIntoBodyWhitespace; honest no-op.
    if (this.host.onIntent && this.host.doc.stableIds) return null;
    const handle = this.host.getHandle();
    const page = (document.elementFromPoint(x, y) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
    const surface = page?.firstElementChild as HTMLElement | null;
    if (!handle || !page || !surface) return null;
    const rect = surface.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const lx = (x - rect.left) / zoom;
    const ly = (y - rect.top) / zoom;
    const bodyTop = parseFloat(page.dataset.bodyTop ?? "0");
    const bodyBottom = parseFloat(page.dataset.bodyBottom ?? "0");
    if (ly < bodyTop || ly > bodyBottom) return null;
    if (this.nearestCaret(x, y, "body")) return null;

    const table = handle.grips
      .filter((grip) => {
        if (grip.item.axis !== "move" || grip.el.parentElement !== surface) return false;
        if (ly <= grip.item.y2 + 1 || lx < grip.item.x || lx > (grip.item.x2 ?? grip.item.x)) return false;
        const parent = this.host.doc.findParentOf(grip.item.tbl);
        if (!parent || localName(parent.name) !== "body") return false;
        const tblPr = grip.item.tbl.children.find((child) => localName(child.name) === "tblPr");
        return tblPr?.children.some((child) => localName(child.name) === "tblpPr") !== true;
      })
      .sort((a, b) => b.item.y2 - a.item.y2)[0];
    if (!table) return null;

    const parent = this.host.doc.findParentOf(table.item.tbl)!;
    const nearby = handle.bindings
      .filter((binding) =>
        binding.el.parentElement === surface &&
        binding.item.src?.t &&
        this.regionOf(binding.item.src.t as XmlElement) === "body" &&
        binding.item.lineTop <= table.item.y2 + 1,
      )
      .sort((a, b) => b.item.lineTop - a.item.lineTop)[0];
    const lineHeight = Math.max(1, nearby?.item.lineHeight ?? 16);
    const lineCount = Math.max(1, Math.round((ly - table.item.y2) / lineHeight) + 1);
    const w = table.item.tbl.name.includes(":")
      ? table.item.tbl.name.slice(0, table.item.tbl.name.indexOf(":") + 1)
      : "";
    const paragraphs: XmlElement[] = [];
    let targetText: XmlElement | null = null;
    for (let i = 0; i < lineCount; i++) {
      const created = emptyParagraphLike(table.item.tbl);
      if (i === 0) {
        // A structurally bare paragraph immediately after a table is the
        // mandatory table-end mark and intentionally collapses in layout.
        // pPr identifies this one as authored click-and-type space.
        created.paragraph.children.unshift({ name: `${w}pPr`, attrs: {}, children: [], text: "" });
      }
      paragraphs.push(created.paragraph);
      targetText = created.text;
    }

    this.host.history?.checkpoint();
    parent.children.splice(parent.children.indexOf(table.item.tbl) + 1, 0, ...paragraphs);
    this.pendingClickTypeCheckpoint = true;
    this.host.doc.refresh();
    this.host.rerender(undefined, "global");
    const binding = targetText ? this.host.getHandle()?.bindingsByText.get(targetText)?.[0] : undefined;
    if (!targetText || !binding?.item.src) return null;
    this.caret = { t: targetText, run: binding.item.src.run, offset: 0 };
    this.focusText();
    return this.caret;
  }

  /** Materialize Word's click-and-type position below a moved floating table. */
  private extendCaretBelowFloatingTable(caret: Caret, x: number, y: number): Caret | null {
    // Collab: local-only paragraph creation — honest no-op (see
    // extendCaretIntoBodyWhitespace).
    if (this.host.onIntent && this.host.doc.stableIds) return null;
    const handle = this.host.getHandle();
    const page = (document.elementFromPoint(x, y) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
    const surface = page?.firstElementChild as HTMLElement | null;
    if (!handle || !surface) return null;
    const rect = surface.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const ly = (y - rect.top) / zoom;
    const binding = handle.bindings.find(
      (candidate) => candidate.el.parentElement === surface && candidate.item.src?.t === caret.t,
    );
    if (!binding) return null;

    const paragraph = paragraphOf(this.host.doc, caret.t);
    const parent = paragraph ? this.host.doc.findParentOf(paragraph) : undefined;
    if (!paragraph || !parent || localName(parent.name) !== "body") return null;
    const paragraphIndex = parent.children.indexOf(paragraph);
    let previousBlock: XmlElement | undefined;
    for (let i = paragraphIndex - 1; i >= 0; i--) {
      const name = localName(parent.children[i].name);
      if (name === "p" || name === "tbl") {
        previousBlock = parent.children[i];
        break;
      }
    }
    if (!previousBlock || localName(previousBlock.name) !== "tbl") return null;

    const floating = handle.grips
      .filter((grip) => {
        if (grip.item.axis !== "move" || grip.el.parentElement !== surface || grip.item.tbl !== previousBlock) return false;
        const tblPr = grip.item.tbl.children.find((child) => localName(child.name) === "tblPr");
        const positioned = tblPr?.children.some((child) => localName(child.name) === "tblpPr") === true;
        return positioned && ly > grip.item.y2 + 1 && binding.item.lineTop <= grip.item.y2 + 1;
      })
      .sort((a, b) => b.item.y2 - a.item.y2)[0];
    if (!floating) return null;

    const lineHeight = Math.max(1, binding.item.lineHeight);
    const targetTop = Math.max(floating.item.y2 + 1, ly);
    const delta = targetTop - binding.item.lineTop;
    if (delta <= 0) return caret;
    const parsed = this.host.doc.sections
      .flatMap((section) => section.blocks)
      .find((block) => block.type === "paragraph" && block.src === paragraph);
    const currentBefore = parsed?.type === "paragraph"
      ? this.host.doc.effectiveParaProps(parsed).spacingBefore ?? 0
      : 0;
    const w = paragraph.name.includes(":") ? paragraph.name.slice(0, paragraph.name.indexOf(":") + 1) : "";
    let pPr = paragraph.children.find((child) => localName(child.name) === "pPr");
    if (!pPr) {
      pPr = { name: `${w}pPr`, attrs: {}, children: [], text: "" };
      paragraph.children.unshift(pPr);
    }
    let spacing = pPr.children.find((child) => localName(child.name) === "spacing");
    if (!spacing) {
      spacing = { name: `${w}spacing`, attrs: {}, children: [], text: "" };
      pPr.children.push(spacing);
    }
    const beforeKey = Object.keys(spacing.attrs).find((key) => localName(key) === "before") ?? `${w}before`;
    const autoKey = Object.keys(spacing.attrs).find((key) => localName(key) === "beforeAutospacing");
    this.host.history?.checkpoint();
    spacing.attrs[beforeKey] = String(Math.round(pxToTwips(currentBefore + delta)));
    if (autoKey) delete spacing.attrs[autoKey];
    this.pendingClickTypeCheckpoint = true;
    this.host.doc.refresh();
    this.host.rerender(undefined, "global");
    return caret;
  }

  /** Word-style click-and-type: clicking below the final body line on a page
   * creates the intervening empty paragraphs so vertical arrows visit every
   * visible line instead of jumping across synthetic paragraph spacing. */
  private extendCaretIntoBodyWhitespace(caret: Caret, x: number, y: number, checkpoint = true): Caret | null {
    const handle = this.host.getHandle();
    const page = (document.elementFromPoint(x, y) as HTMLElement | null)?.closest(".dxw-page") as HTMLElement | null;
    const surface = page?.firstElementChild as HTMLElement | null;
    if (!handle || !page || !surface) return null;
    const rect = surface.getBoundingClientRect();
    const zoom = this.host.zoom ?? 1;
    const ly = (y - rect.top) / zoom;
    const bodyTop = parseFloat(page.dataset.bodyTop ?? "0");
    const bodyBottom = parseFloat(page.dataset.bodyBottom ?? "0");
    if (ly < bodyTop || ly > bodyBottom) return null;

    const paragraph = paragraphOf(this.host.doc, caret.t);
    const parent = paragraph ? this.host.doc.findParentOf(paragraph) : undefined;
    if (!paragraph || !parent || localName(parent.name) !== "body") return null;
    const endText = lastTextOf(paragraph);
    if (!endText) return null;

    const binding = (handle.bindingsByText.get(endText) ?? [])
      .filter((candidate) => candidate.el.parentElement === surface && candidate.item.src)
      .sort((a, b) => b.item.lineTop - a.item.lineTop)[0];
    if (!binding) return null;
    const lineHeight = Math.max(1, binding.item.lineHeight);
    if (ly <= binding.item.lineTop + lineHeight / 2) return null;
    const hasLaterLine = handle.bindings.some((candidate) =>
      candidate.el.parentElement === surface &&
      candidate.item.src?.t &&
      this.regionOf(candidate.item.src.t as XmlElement) === "body" &&
      candidate.item.lineTop > binding.item.lineTop + lineHeight / 2,
    );
    if (hasLaterLine) return null;
    const lineCount = Math.max(1, Math.round((ly - binding.item.lineTop) / lineHeight));

    // Collab: click-and-type creates the intervening lines through the SAME
    // emitting split path Enter uses (splitParagraphNoHistory: canonical
    // split + carried ids + splitParagraph intent) so every created
    // paragraph rides the wire. The hand-spliced template path below never
    // emitted — first a silent fork (caught live + by e2e/click-fuzz), then
    // an honest no-op that made below-content whitespace dead in collab.
    // Suggest mode keeps the no-op (its split path marks glyphs differently).
    if (this.host.onIntent && this.host.doc.stableIds) {
      if (this.suggesting) return null;
      if (checkpoint) this.host.history?.checkpoint();
      this.caret = {
        t: endText,
        run: binding.item.src!.run,
        offset: endText.text.length,
        bias: endText.text.length > 0 ? "end" : undefined,
      };
      const lines = Math.min(lineCount, 40);
      for (let i = 0; i < lines; i++) this.splitParagraphNoHistory();
      return this.caret;
    }

    if (checkpoint) this.host.history?.checkpoint();
    this.caret = {
      t: endText,
      run: binding.item.src!.run,
      offset: endText.text.length,
      bias: endText.text.length > 0 ? "end" : undefined,
    };
    const splitWasList = (() => {
      const pPr = paragraph.children.find((child) => localName(child.name) === "pPr");
      const style = pPr?.children.find((child) => localName(child.name) === "pStyle");
      return !!pPr?.children.some((child) => localName(child.name) === "numPr") ||
        !!resolveParagraphStyleChain(this.host.doc.styles, attr(style, "val"), false).pPr.numbering;
    })();
    const split = this.splitParagraphCore();
    if (!split) return null;
    if (splitWasList) clearListParagraphFormatting(this.host.doc, split.after);
    const hasPageBreak = (element: XmlElement): boolean =>
      (localName(element.name) === "br" && attr(element, "type") === "page") ||
      element.children.some(hasPageBreak);
    const insertBeforeTrailingBreak = hasPageBreak(split.after);
    const afterSources: XmlElement[] = insertBeforeTrailingBreak ? [] : [split.after];
    const w = split.after.name.includes(":") ? split.after.name.slice(0, split.after.name.indexOf(":") + 1) : "";
    const templatePPr = split.after.children.find((child) => localName(child.name) === "pPr");
    const templateRun = split.after.children.find((child) =>
      localName(child.name) === "r" && child.children.includes(this.caret!.t)
    );
    const templateRPr = templateRun?.children.find((child) => localName(child.name) === "rPr");
    let previous = insertBeforeTrailingBreak ? split.before : split.after;
    let caretSource = split.after;
    for (let i = 1; i < lineCount; i++) {
      if (this.suggesting && previous !== split.before) {
        const meta = this.frozenRevMeta();
        markParagraphGlyph(previous, "ins", meta);
        const blockId = this.host.doc.stableIds?.idOf(previous);
        if (blockId !== undefined) this.emitSuggestRevision(meta, undefined, [{ blockId, glyph: "ins" }]);
      }
      const t: XmlElement = {
        name: this.caret!.t.name,
        attrs: { ...this.caret!.t.attrs, "xml:space": "preserve" },
        children: [],
        text: "",
      };
      const run: XmlElement = {
        name: templateRun?.name ?? `${w}r`,
        attrs: { ...(templateRun?.attrs ?? {}) },
        children: [...(templateRPr ? [cloneXml(templateRPr)] : []), t],
        text: "",
      };
      const paragraph: XmlElement = {
        name: split.after.name,
        attrs: {},
        children: [...(templatePPr ? [cloneXml(templatePPr)] : []), run],
        text: "",
      };
      const previousIndex = parent.children.indexOf(previous);
      parent.children.splice(previousIndex + 1, 0, paragraph);
      afterSources.push(paragraph);
      previous = paragraph;
      caretSource = paragraph;
      this.caret = { t, run: caret.run, offset: 0 };
    }
    if (insertBeforeTrailingBreak) afterSources.push(split.after);
    const reparsed = this.host.doc.reparseDirectBodyParagraphSplits(split.before, afterSources);
    if (reparsed) {
      const caretParagraph = reparsed[afterSources.indexOf(caretSource) + 1];
      for (const child of caretParagraph.children) {
        const runs = child.type === "run" ? [child] : child.runs;
        const run = runs.find((candidate) =>
          candidate.content.some((content) => content.kind === "text" && content.srcT === this.caret!.t),
        );
        if (run) {
          this.caret!.run = run;
          break;
        }
      }
      invalidateParagraphSignature(split.before);
      for (const source of afterSources) invalidateParagraphSignature(source);
    }
    this.pendingClickTypeCheckpoint = true;
    this.commit(false, "local", !!reparsed);
    this.focusText();
    return this.caret;
  }

  private caretFromPoint(x: number, y: number): Caret | null {
    const doc = document as Document & {
      caretRangeFromPoint?: (x: number, y: number) => Range | null;
      caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
    };
    let node: Node | null = null;
    let offset = 0;
    if (doc.caretRangeFromPoint) {
      const range = doc.caretRangeFromPoint(x, y);
      if (range) {
        node = range.startContainer;
        offset = range.startOffset;
      }
    } else if (doc.caretPositionFromPoint) {
      const pos = doc.caretPositionFromPoint(x, y);
      if (pos) {
        node = pos.offsetNode;
        offset = pos.offset;
      }
    }
    if (!node) return null;
    const el = node.nodeType === Node.TEXT_NODE ? node.parentElement : (node as HTMLElement);
    // Small-caps reduced segments nest their text in an inner sizing span;
    // the binding element is its parent.
    const binding = this.host
      .getHandle()
      ?.bindings.find((b) => b.el === el || (el !== null && b.el === el.parentElement));
    if (!binding?.item.src?.t) return null;
    // caretRangeFromPoint snaps to the nearest TEXT node, which jumps to a
    // different cell when the click lands in an empty cell (its zero-width
    // anchor is not a caret target). It can also jump sideways to a repeated
    // header line number when the body is blank. Reject an answer outside the
    // element rect - nearestCaret's geometry then picks the correct region.
    const r = binding.el.getBoundingClientRect();
    if (x < r.left - 4 || x > r.right + 4 || y < r.top - 4 || y > r.bottom + 4) return null;
    const local = Math.min(offset, binding.item.text.length);
    return {
      t: binding.item.src.t,
      run: binding.item.src.run,
      offset: binding.item.src.offset + local,
      // A click resolving to this span's END means "after its last char":
      // stay on this line (matters when the next span sits on the next line).
      bias: local === binding.item.text.length && binding.item.text.length > 0 ? "end" : undefined,
    };
  }

  private dismissTextContextMenu = (): void => {
    this.textContextMenu?.remove();
    this.textContextMenu = null;
    document.removeEventListener("mousedown", this.onContextMenuDocumentMouseDown);
  };

  private onContextMenuDocumentMouseDown = (event: MouseEvent): void => {
    if (!this.textContextMenu?.contains(event.target as Node)) this.dismissTextContextMenu();
  };

  private onContextMenu = (event: MouseEvent): void => {
    const target = event.target as HTMLElement | null;
    if (!target?.closest('[data-dxw-item-kind="text"]')) return;
    const caret = this.caretFromPoint(event.clientX, event.clientY);
    if (!caret || (this.regionOf(caret.t) === "hf") !== this.inHeaderFooter) return;
    event.preventDefault();
    event.stopPropagation();
    this.dismissTextContextMenu();
    if (!this.hasSelection()) {
      this.caret = caret;
      this.selectWordAt(caret);
    }

    const menu = document.createElement("div");
    menu.dataset.dxwTextContextMenu = "1";
    menu.setAttribute("role", "menu");
    menu.style.cssText =
      `position:fixed;left:${event.clientX}px;top:${event.clientY}px;z-index:2147483647;min-width:210px;` +
      "padding:5px;background:#fff;border:1px solid #dadce0;border-radius:8px;box-shadow:0 4px 18px rgba(0,0,0,.2);" +
      "font:13px system-ui,sans-serif;color:#202124;";
    const isApplePlatform = /Mac|iPhone|iPad/.test(navigator.platform);
    const mod = isApplePlatform ? "⌘" : "Ctrl+";
    const item = (label: string, shortcut: string, disabled: boolean, action: () => void): void => {
      const button = document.createElement("button");
      button.type = "button";
      button.disabled = disabled;
      button.setAttribute("role", "menuitem");
      button.style.cssText =
        "display:flex;width:100%;align-items:center;justify-content:space-between;gap:24px;border:0;border-radius:5px;" +
        `padding:7px 9px;background:transparent;color:${disabled ? "#9aa0a6" : "#202124"};cursor:${disabled ? "default" : "pointer"};`;
      const name = document.createElement("span");
      name.textContent = label;
      const keys = document.createElement("span");
      keys.textContent = shortcut;
      keys.style.color = "#5f6368";
      keys.style.fontSize = "11px";
      button.append(name, keys);
      button.addEventListener("mouseenter", () => {
        if (!button.disabled) button.style.background = "#f1f3f4";
      });
      button.addEventListener("mouseleave", () => {
        button.style.background = "transparent";
      });
      button.addEventListener("click", () => {
        if (button.disabled) return;
        this.dismissTextContextMenu();
        action();
      });
      menu.appendChild(button);
    };
    const separator = (): void => {
      const line = document.createElement("div");
      line.style.cssText = "height:1px;background:#e8eaed;margin:4px 2px;";
      menu.appendChild(line);
    };
    const selectedText = selectionTextLogical(this.host.doc, this.getSelectionSegments());
    const clipboard = navigator.clipboard;
    const copy = (): Promise<void> => clipboard.writeText(selectedText);
    item("Copy", `${mod}C`, !selectedText || !clipboard?.writeText, () => void copy());
    item("Cut", `${mod}X`, !selectedText || !clipboard?.writeText, () => {
      void copy().then(() => {
        if (this.refuses()) return;
        this.host.history?.checkpoint();
        this.removeSelectedText();
        this.commit();
      });
    });
    item("Paste", `${mod}V`, !clipboard?.readText, () => {
      void clipboard.readText().then((text) => {
        if (text) this.insertText(text);
      });
    });
    separator();
    item("Bold", `${mod}B`, !selectedText, () => this.hostFormat("bold"));
    item("Italic", `${mod}I`, !selectedText, () => this.hostFormat("italic"));
    item("Underline", `${mod}U`, !selectedText, () => this.hostFormat("underline"));
    separator();
    item("Link…", `${mod}K`, !selectedText, () => this.hostCommand("link"));
    item("New comment…", isApplePlatform ? "⌘⌥A" : "Ctrl+Alt+M", !selectedText, () => this.hostCommand("comment"));
    item("Bulleted list", `${mod}Shift+L`, false, () => this.hostCommand("bullet"));
    item("Numbered list", `${mod}Shift+7`, false, () => this.hostCommand("number"));
    separator();
    item("Align left", `${mod}L`, false, () => this.hostCommand("alignLeft"));
    item("Center", `${mod}E`, false, () => this.hostCommand("alignCenter"));
    item("Align right", `${mod}R`, false, () => this.hostCommand("alignRight"));
    item("Justify", `${mod}J`, false, () => this.hostCommand("justify"));
    separator();
    item("Select all", `${mod}A`, false, () => this.selectAll());

    document.body.appendChild(menu);
    const rect = menu.getBoundingClientRect();
    menu.style.left = `${Math.max(6, Math.min(event.clientX, window.innerWidth - rect.width - 6))}px`;
    menu.style.top = `${Math.max(6, Math.min(event.clientY, window.innerHeight - rect.height - 6))}px`;
    this.textContextMenu = menu;
    setTimeout(() => document.addEventListener("mousedown", this.onContextMenuDocumentMouseDown), 0);
  };

  // ---------- keyboard ----------

  private onKeyDown = (e: KeyboardEvent): void => {
    // IME composition owns the keystream until compositionend delivers the
    // final text (keydown arrives as isComposing / legacy keyCode 229).
    if (this.composing || e.isComposing || e.keyCode === 229) return;
    if ((this.pendingClickTypeCheckpoint || this.clickTypeCheckpointUntil > 0) &&
        (e.key.length !== 1 || e.metaKey || e.ctrlKey || e.altKey)) {
      this.pendingClickTypeCheckpoint = false;
      this.clickTypeCheckpointUntil = 0;
    }
    // Pending caret format (Cmd+B/I/U with no selection) survives only until
    // the next gesture: a plain typed character consumes it (insertText), the
    // format shortcuts themselves stack/toggle it, and everything else — any
    // caret movement, delete, Enter, shortcut — clears it, like Word.
    if (this.pendingFormat) {
      const mod = e.metaKey || e.ctrlKey;
      const isFormatKey = mod && !e.altKey && ["b", "i", "u"].includes(e.key.toLowerCase());
      const isPlainChar = e.key.length === 1 && !mod && !e.altKey;
      if (!isFormatKey && !isPlainChar) this.pendingFormat = null;
    }
    if (this.textContextMenu) {
      if (e.key === "Escape") e.preventDefault();
      this.dismissTextContextMenu();
      if (e.key === "Escape") return;
    }
    if (e.key === "Escape" && this.drawingTool) {
      e.preventDefault();
      this.setDrawingTool(null);
      return;
    }
    if (e.key === "Escape" && this.selectedInkGroup) {
      e.preventDefault();
      this.deselectInkGroup();
      return;
    }
    if (e.key === "Escape" && this.textboxStory) {
      e.preventDefault();
      this.exitTextboxStory(true);
      return;
    }
    if (e.key === "Escape" && this.inHeaderFooter) {
      e.preventDefault();
      this.exitHeaderFooter();
      return;
    }
    // Protection leaves a selected object as it is: no typing into it, no
    // delete, no nudge. Escape still deselects it below.
    if ((this.selectedImage || this.selectedInkGroup || this.selectedWordArt) && e.key !== "Escape" && this.refuses("content", [])) {
      return;
    }
    if (this.selectedImage && this.selectedSmartArtNodeIndex !== null && !e.metaKey && !e.ctrlKey && !e.altKey) {
      if (e.key === "Enter") {
        e.preventDefault();
        this.editSmartArtNodeText(this.selectedImage.src, this.selectedSmartArtNodeIndex);
        return;
      }
      if (e.key.length === 1) {
        e.preventDefault();
        this.editSmartArtNodeText(this.selectedImage.src, this.selectedSmartArtNodeIndex, e.key);
        return;
      }
    }
    // A handled caret command should make the insertion point visible even
    // when it becomes a no-op at a document or line boundary.
    if (this.caret && (e.key === "Backspace" || e.key === "Delete" || e.key.startsWith("Arrow"))) {
      this.positionCaret();
    }
    // A selected image is deleted by Backspace/Delete regardless of caret
    // state (selecting an image hides the caret). Collab: deleting a drawing
    // (or ink) has no wire form yet — honest no-op instead of a silent
    // local-only divergence (follow-on: a removeDrawing intent).
    if ((e.key === "Backspace" || e.key === "Delete") && this.selectedInkGroup) {
      e.preventDefault();
      if (this.host.onIntent && this.host.doc.stableIds) return;
      this.deleteSelectedInkGroup();
      return;
    }
    if ((e.key === "Backspace" || e.key === "Delete") && this.selectedImage) {
      e.preventDefault();
      this.deleteSelectedImage(); // collab-aware: emits removeDrawing
      return;
    }
    // Escape leaves crop mode first, keeping the picture selected — one press
    // per layer of chrome, as with the drawing tool and the textbox story.
    if (this.cropSession && e.key === "Escape") {
      e.preventDefault();
      this.exitCropMode();
      return;
    }
    if (this.selectedImage && e.key === "Escape") {
      e.preventDefault();
      this.deselectImage();
      return;
    }
    // A selected watermark: Backspace/Delete removes it, Escape deselects.
    // Collab: watermark removal has no wire form — honest no-op.
    if ((e.key === "Backspace" || e.key === "Delete") && this.selectedWordArt) {
      e.preventDefault();
      if (this.host.onIntent && this.host.doc.stableIds) return;
      this.deleteSelectedWordArt();
      return;
    }
    if (this.selectedWordArt && e.key === "Escape") {
      e.preventDefault();
      this.deselectWordArt();
      return;
    }
    // Arrow keys nudge a lassoed ink group together (Word: 1px, Shift: 10px).
    // Collab: ink-group moves have no wire form — honest no-op.
    if (this.selectedInkGroup && e.key.startsWith("Arrow")) {
      e.preventDefault();
      if (this.host.onIntent && this.host.doc.stableIds) return;
      const step = e.shiftKey ? 10 : 1;
      const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
      const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
      const sources = this.selectedInkGroup.sources;
      this.host.history?.checkpoint();
      let changed = false;
      for (const src of sources) changed = adjustFloatingPosition(this.host.doc, src, dx, dy) || changed;
      if (changed) {
        this.host.rerender(undefined, "global");
        this.reselectInkGroup(sources);
      }
      return;
    }
    // Arrow keys nudge a selected floating image (Word: 1px, Shift: 10px).
    if (this.selectedImage && e.key.startsWith("Arrow") && isFloatingDrawing(this.selectedImage.src)) {
      e.preventDefault();
      const step = e.shiftKey ? 10 : 1;
      const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
      const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
      const src = this.selectedImage.src;
      this.host.history?.checkpoint();
      // Collab: same rule as drag — replace the relative local nudge with the
      // canonical absolute page position and emit it, so the move replicates.
      if (this.host.onIntent && this.host.doc.stableIds) {
        const target = this.drawingIntentTarget(src);
        if (target !== null) {
          const x = (parseFloat(this.selectedImage.el.style.left) || 0) + dx;
          const y = (parseFloat(this.selectedImage.el.style.top) || 0) + dy;
          const r = this.selectedImage.el.getBoundingClientRect();
          if (this.placeFloatingOnPage(src, target, x, y, { x: r.left, y: r.top })) this.reselectImage(src);
          return;
        }
      }
      if (adjustFloatingPosition(this.host.doc, src, dx, dy)) {
        this.host.rerender();
        this.reselectImage(src);
      }
      return;
    }
    // Every modifier shortcut comes from the one declared table (shortcuts.ts),
    // which the help sheet renders — so what the sheet promises and what the
    // keys do cannot drift apart. Tab and the plain editing keys stay below:
    // their meaning depends on where the caret is, so they name no command.
    const shortcut = matchShortcut(e, isApplePlatform());
    if (shortcut) {
      e.preventDefault();
      this.runShortcut(shortcut, e);
      return;
    }
    // Tab inside a table moves to the next cell (Shift+Tab previous), wrapping
    // across rows; Tab in the last cell appends a new row. This takes priority
    // over list-indent and never inserts a literal tab character. Checked
    // before the list handler because a list can live inside a table cell.
    if (e.key === "Tab" && !e.metaKey && !e.ctrlKey && !e.altKey && this.caret) {
      // Word: Tab in the last cell adds a row. That row is a structural change
      // with a wire form, so it goes through the host's table operation — the
      // same call the toolbar's Insert row below makes. advanceCell would
      // otherwise append it privately, and in a room only this replica got it.
      if (!e.shiftKey && isLastCellOfTable(this.host.doc, this.caret.t) && this.refuses()) {
        e.preventDefault();
        return;
      }
      if (!e.shiftKey && this.host.onTextCommand && isLastCellOfTable(this.host.doc, this.caret.t)) {
        e.preventDefault();
        this.host.onTextCommand("tableRowBelow");
        const appended = advanceCell(this.host.doc, this.caret.t, 1);
        if (appended) {
          this.clearSelection();
          this.caret = { t: appended.t, run: this.caret.run, offset: 0 };
          this.commit();
        }
        return;
      }
      const dest = advanceCell(this.host.doc, this.caret.t, e.shiftKey ? -1 : 1);
      if (dest) {
        e.preventDefault();
        this.host.history?.checkpoint();
        this.clearSelection();
        this.caret = { t: dest.t, run: this.caret.run, offset: 0 };
        this.commit();
        return;
      }
    }
    // Tab in a list item steps its level (Shift-Tab promotes) - Word UX.
    if (e.key === "Tab" && !e.metaKey && !e.ctrlKey && !e.altKey && this.caret) {
      if (listTypeAt(this.host.doc, this.caret.t)) {
        e.preventDefault();
        if (this.refuses("formatting")) return;
        this.host.history?.checkpoint();
        // Word: Shift+Tab on a LEVEL-0 item promotes it OUT of the list into
        // a body paragraph — the same canonical unbullet Backspace-at-start
        // takes (setListType(null) + intent; tracked pPrChange in suggesting).
        if (e.shiftKey && listLevelAt(this.host.doc, this.caret.t) === 0) {
          if (this.suggesting && this.suggestUnbulletAtCaret()) return;
          this.clearListAtCaret();
          return;
        }
        const levelBlockId = this.host.onIntent && this.host.doc.stableIds
          ? this.host.doc.stableIds.idOf(paragraphOf(this.host.doc, this.caret.t) ?? this.caret.t)
          : undefined;
        if (setListLevel(this.host.doc, [this.caret.t], e.shiftKey ? -1 : 1)) {
          // Replicate the step (this was a silent local-only mutation: Tab
          // list indent never rode the wire).
          if (levelBlockId !== undefined) {
            this.host.onIntent?.({ kind: "setListLevel", blockId: levelBlockId, delta: e.shiftKey ? -1 : 1 });
          }
          this.commit();
        }
        return;
      }
      // G3 — Tab in a plain body paragraph inserts a tab character (Word; at
      // the exact paragraph start Word instead steps the first-line indent —
      // the tab character is the implemented approximation, recorded in the
      // conformance notes). Shift+Tab stays a no-op outside tables and lists.
      if (!e.shiftKey) {
        e.preventDefault();
        this.insertSeparatorAtCaret("tab");
        return;
      }
    }
    // Any other modifier combo belongs to the browser or the host app
    // (copy/cut/paste, the desktop menus) — never to typing.
    if (e.metaKey || e.ctrlKey || e.altKey) return;
    const hasRange = this.hasSelection();
    if (!this.caret && !hasRange) return;

    if (e.key.length === 1) {
      e.preventDefault();
      this.insertText(e.key);
    } else if (e.key === "Backspace") {
      e.preventDefault();
      this.deleteContents(hasRange ? undefined : -1);
      this.revealCaret();
    } else if (e.key === "Delete") {
      e.preventDefault();
      this.deleteContents(hasRange ? undefined : 1);
      this.revealCaret();
    } else if (e.key === "Enter") {
      e.preventDefault();
      // Word: Shift+Enter is a SOFT line break (w:br) inside the paragraph —
      // one paragraph, one list item, one style — never a split.
      if (e.shiftKey) this.insertSeparatorAtCaret("br");
      else this.splitParagraph();
    } else if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
      e.preventDefault();
      const delta = e.key === "ArrowLeft" ? -1 : 1;
      if (e.shiftKey) this.moveFocus((pt) => this.stepPoint(pt, delta), true);
      else if (this.hasSelection()) {
        // Collapse to the corresponding edge, like every editor. Derived from
        // the selection POINTS, not the character segments: a selection whose
        // focus sits in an empty paragraph covers no characters (G15, the
        // wedge), and collapsing must still land a caret.
        const [startPt, endPt] = this.orderedSelectionPoints();
        const edge = delta === -1 ? startPt : endPt;
        this.clearSelection();
        this.caret = {
          t: edge.t,
          run: this.caret?.run ?? ({} as Caret["run"]),
          offset: edge.offset,
          bias: edge.bias,
        };
        this.positionCaret();
      } else if (this.caret) this.moveCaret(delta);
    } else if (e.key === "ArrowUp" || e.key === "ArrowDown") {
      e.preventDefault();
      const dir = e.key === "ArrowUp" ? -1 : 1;
      if (e.shiftKey) this.moveFocus((pt) => this.stepPointVertically(pt, dir as -1 | 1), true);
      else if (this.caret) this.moveCaretVertically(dir as -1 | 1);
    } else if (e.key === "Home" || e.key === "End") {
      e.preventDefault();
      this.moveFocus((pt) => this.lineEdgePoint(pt, e.key === "Home" ? "start" : "end"), e.shiftKey);
    }
  };

  /**
   * Carry out one command from the shortcut table.
   *
   * Commands the editor owns (caret movement, history, the pending caret
   * format) run here; everything else goes to the host, which runs the same
   * public API call its toolbar button runs — so a shortcut and its button
   * emit the same collaboration intent and record the same tracked change.
   */
  private runShortcut(command: EditorCommand, e: KeyboardEvent): void {
    switch (command) {
      case "bold":
      case "italic":
      case "underline": {
        if (this.refuses("formatting")) return;
        if (this.hasSelection()) {
          this.host.onFormatShortcut?.(command);
        } else if (this.caret) {
          // Word's pending format: with no selection the shortcut queues a
          // toggle for the NEXT typed text (consumed by insertText; the same
          // shortcut again cancels it).
          const pending = (this.pendingFormat ??= new Set());
          if (pending.has(command)) pending.delete(command);
          else pending.add(command);
        }
        return;
      }
      case "selectAll":
        this.selectAll();
        return;
      case "undo":
      case "redo":
        this.applyHistory(command);
        return;
      case "pageBreak":
        this.insertBreakAtCaret("page");
        return;
      case "columnBreak":
        this.insertBreakAtCaret("column");
        return;
      case "bodyText":
        if (!this.styleBlockReason(null)) this.host.onStyleShortcut?.(null);
        return;
      case "heading1":
      case "heading2":
      case "heading3":
      case "heading4":
      case "heading5":
      case "heading6":
        if (!this.styleBlockReason(`Heading${command.slice(-1)}`)) this.host.onStyleShortcut?.(`Heading${command.slice(-1)}`);
        return;
      case "lineStart":
      case "lineEnd":
        this.moveFocus((pt) => this.lineEdgePoint(pt, command === "lineStart" ? "start" : "end"), e.shiftKey);
        this.revealCaret();
        return;
      case "paragraphUp":
      case "paragraphDown":
        this.moveFocus((pt) => this.paragraphPoint(pt, command === "paragraphUp" ? -1 : 1), e.shiftKey);
        this.revealCaret();
        return;
      case "documentStart":
      case "documentEnd":
        this.moveFocus(() => this.documentEdgePoint(command === "documentStart" ? "start" : "end"), e.shiftKey);
        this.revealCaret();
        return;
      case "pageUp":
      case "pageDown":
        this.moveFocus((pt) => this.pageStartPoint(pt, command === "pageUp" ? -1 : 1), e.shiftKey);
        this.revealCaret();
        return;
      case "link":
      case "comment":
        // Both open a dialog about the selected text; without a selection
        // there is nothing to link or annotate.
        if (this.hasSelection()) this.hostCommand(command);
        return;
      default:
        this.hostCommand(command);
    }
  }

  /** Hand a formatting shortcut to the host unless protection refuses it. */
  private hostFormat(kind: "bold" | "italic" | "underline"): void {
    if (!this.refuses("formatting")) this.host.onFormatShortcut?.(kind);
  }

  /** Hand a command to the host unless protection refuses what it edits. */
  private hostCommand(command: HostCommand): void {
    const action = HOST_COMMAND_ACTION[command];
    if (action === null || !this.refuses(action)) this.host.onTextCommand?.(command);
  }

  /** Cmd/Ctrl+Enter (page) and Shift+Cmd/Ctrl+Enter (column). */
  private insertBreakAtCaret(breakKind: "page" | "column"): void {
    if (!this.caret || this.refuses()) return;
    this.host.history?.checkpoint();
    // Collab: this was a silent LOCAL-ONLY mutation (user repro: Cmd+Enter
    // didn't create the page for anyone else). Apply the CANONICAL form —
    // the break at the END of the caret run's first w:t, the exact shape
    // the remote insertBreak apply produces — with carried ids, then emit.
    if (this.host.onIntent && this.host.doc.stableIds) {
      const enc = this.encodeCaretForIntent();
      let runEl: XmlElement | null = null;
      for (let cur: XmlElement | null = this.caret.t; cur; cur = this.host.doc.findParentOf(cur) ?? null) {
        if (localName(cur.name) === "r") {
          runEl = cur;
          break;
        }
      }
      const firstT = runEl ? firstTextOf(runEl) : null;
      if (enc && runEl && firstT) {
        const nodeIds = this.host.allocIds?.(8) ?? [];
        const before = this.trackedNodeSet();
        const destination = insertBreakAt(this.host.doc, firstT, firstT.text.length, breakKind);
        if (destination) {
          this.assignFreshTrackedIds(before, nodeIds);
          this.host.onIntent({ kind: "insertBreak", runId: enc.runId, breakKind, nodeIds });
          this.caret = { ...this.caret, ...destination };
          this.commit();
        }
      }
      return;
    }
    const destination = insertBreakAt(this.host.doc, this.caret.t, this.caret.offset, breakKind);
    if (destination) {
      this.caret = { ...this.caret, ...destination };
      this.commit();
    }
  }

  /** First/last point of the story being edited (body, header/footer, or the
   * text-box being typed in) — the same span Select All covers. */
  private documentEdgePoint(edge: "start" | "end"): SelPoint | null {
    const items = this.activeTextItems();
    if (items.length === 0) return null;
    if (edge === "start") {
      const src = items[0].src!;
      return { t: src.t as XmlElement, offset: src.offset };
    }
    const last = items[items.length - 1];
    return { t: last.src!.t as XmlElement, offset: last.src!.offset + last.text.length, bias: "end" };
  }

  /**
   * Start of the previous/next laid-out page, for Page Up / Page Down.
   *
   * A screenful and a page are the same unit in a paginated editor, and the
   * page boundary is the one the layout already knows — no viewport
   * arithmetic, and it lands somewhere the reader recognizes. Past the last
   * page (or before the first) it settles on the story edge, like Word.
   */
  private pageStartPoint(pt: SelPoint, dir: -1 | 1): SelPoint | null {
    const handle = this.host.getHandle();
    if (!handle?._pages) return null;
    const firsts: (SelPoint | null)[] = [];
    let current = -1;
    for (let page = 0; page < handle._pages.length; page++) {
      let first: SelPoint | null = null;
      for (const item of handle._pages[page].page.items) {
        if (item.kind !== "text" || !item.src?.t) continue;
        if (!this.inActiveRegion(item.src.t as XmlElement)) continue;
        if (
          item.src.t === pt.t &&
          pt.offset >= item.src.offset &&
          pt.offset <= item.src.offset + item.text.length
        ) {
          current = page;
        }
        first ??= { t: item.src.t as XmlElement, offset: item.src.offset };
      }
      firsts.push(first);
    }
    if (current === -1) return null;
    for (let page = current + dir; page >= 0 && page < firsts.length; page += dir) {
      const first = firsts[page];
      if (!first) continue;
      const target = handle._pages[page];
      if (!target.mounted) {
        target.el.scrollIntoView({ block: "center", behavior: "instant" });
        handle.updateViewport?.();
      }
      return first;
    }
    return this.documentEdgePoint(dir === -1 ? "start" : "end");
  }

  /** Move to the visually adjacent line, keeping the horizontal position.
   * Structural, not probe-based: a caret in a trailing table row or before a
   * page gap must still reach the next line however far away it paints. */
  private moveCaretVertically(dir: -1 | 1): void {
    const handle = this.host.getHandle();
    const rect = this.caretEl.getBoundingClientRect();
    if (!handle || (rect.width === 0 && rect.height === 0)) return;
    const surface = this.caretEl.parentElement;
    if (!surface) return;
    const caretTopIn = parseFloat(this.caretEl.style.top || "0");
    const caretXIn = parseFloat(this.caretEl.style.left || "0");

    const pages = Array.from(handle.root.querySelectorAll<HTMLElement>(".dxw-page"));
    type Line = { page: number; top: number; bindings: TextBinding[] };
    const lines = new Map<string, Line>();
    for (const b of handle.bindings) {
      if (!b.item.src?.t) continue;
      if (!this.inActiveRegion(b.item.src.t as XmlElement)) continue;
      const pageEl = b.el.closest(".dxw-page") as HTMLElement | null;
      const page = pageEl ? pages.indexOf(pageEl) : -1;
      if (page < 0) continue;
      const key = `${page}:${Math.round(b.item.lineTop)}`;
      let line = lines.get(key);
      if (!line) {
        line = { page, top: b.item.lineTop, bindings: [] };
        lines.set(key, line);
      }
      line.bindings.push(b);
    }
    const ordered = [...lines.values()].sort((a, b) => a.page - b.page || a.top - b.top);
    if (ordered.length === 0) return;
    const curPage = pages.indexOf(surface.closest(".dxw-page") as HTMLElement);
    // The caret's own line: same page, vertical span containing the caret top
    // (fall back to the nearest line on the page).
    let curIdx = -1;
    let bestD = Infinity;
    ordered.forEach((l, i) => {
      if (l.page !== curPage) return;
      const h = l.bindings[0]?.item.lineHeight ?? 16;
      const contained = caretTopIn >= l.top - 2 && caretTopIn <= l.top + h + 2;
      // Adjacent lines can overlap by a few px (glyph boxes vs pitch): among
      // containing lines, the one whose top is nearest the caret's wins.
      const dd = contained ? Math.abs(caretTopIn - l.top) : 1000 + Math.abs(l.top + h / 2 - caretTopIn);
      if (dd < bestD) {
        bestD = dd;
        curIdx = i;
      }
    });
    const target = ordered[curIdx + dir];
    if (!target) return;
    // Nearest binding horizontally on the target line.
    let best: TextBinding | null = null;
    let bestDx = Infinity;
    for (const b of target.bindings) {
      const x0 = b.item.x;
      const x1 = b.item.x + b.item.width;
      const dx = caretXIn < x0 ? x0 - caretXIn : caretXIn > x1 ? caretXIn - x1 : 0;
      if (dx < bestDx) {
        bestDx = dx;
        best = b;
      }
    }
    if (!best?.item.src) return;
    const within = Math.max(0, Math.min(1, (caretXIn - best.item.x) / Math.max(best.item.width, 1)));
    const local = Math.round(within * best.item.text.length);
    const offset = best.item.src.offset + local;
    this.caret = {
      t: best.item.src.t as XmlElement,
      run: best.item.src.run,
      offset,
      bias: local === best.item.text.length && best.item.text.length > 0 ? "end" : undefined,
    };
    this.positionCaret();
  }

  // ---------- edit operations ----------

  /** Current caret target (durable w:t element + offset), for block commands. */
  getCaretTarget(): { t: XmlElement; offset: number } | null {
    return this.caret ? { t: this.caret.t, offset: this.caret.offset } : null;
  }

  /** Current caret as wire-stable addresses (collab), or null without a caret
   * or outside id-tracked content. The encoding survives a reconciliation
   * reload — the replica reproduces the id table via the sidecar — so a
   * caller can capture it from a dying view and restore it into the
   * replacement with setCaretFromEncoded. */
  getEncodedCaret(): EncodedCaret | null {
    return this.encodeCaretForIntent();
  }

  /** Place the caret from a stable-id address captured by getEncodedCaret —
   * the decode side of the reload-survival path. Resolves against the CURRENT
   * doc's id table (falling back to the block start when the exact run is
   * gone), paints the caret, and re-takes keyboard focus only when nothing
   * else holds it (a remount drops focus to <body>; a user typing in some
   * other field keeps it). False when the position no longer resolves. */
  setCaretFromEncoded(pos: EncodedCaret): boolean {
    const ids = this.host.doc.stableIds;
    if (!ids) return false;
    const decoded = ids.decodeCaret(pos);
    if (!decoded) return false;
    // The stale run reference self-heals: positionCaret rebinds caret.run to
    // the layout binding that contains (t, offset).
    this.caret = { t: decoded.t, run: this.caret?.run ?? ({} as Caret["run"]), offset: decoded.offset };
    this.positionCaret();
    const active = document.activeElement;
    if (!active || active === document.body || this.host.container.contains(active)) this.focusText();
    return true;
  }

  applyHistory(kind: "undo" | "redo"): void {
    const h = this.host.history;
    if (!h || this.sessionBlockReason()) return;
    // COLLAB: the local history stack has no wire form — replaying it edits
    // this replica and tells nobody, so Cmd+Z forked the room silently
    // (measured: typing emitted 5 intents, Cmd+Z changed the document and
    // emitted 0). Route to collaborative undo, which reverses the user's last
    // SEQUENCED action as an ordinary intent; with no hook wired, decline
    // rather than mutate — the A18 rule that a collab-mode command is an
    // honest no-op before it is a local edit.
    //
    // EXCEPTION: a single-process session (onLocalHistory set) has no peers
    // to fork — its local stack is the ONLY history, so replaying it is
    // exactly right and gives paste/typing full undo AND redo.
    if (this.host.onIntent && this.host.doc.stableIds && !this.host.onLocalHistory) {
      if (kind === "undo") this.host.onCollabUndo?.();
      return;
    }
    const changed = kind === "undo" ? h.undo() : h.redo();
    if (!changed) return;
    this.host.onLocalHistory?.();
    // A history install replaces subtrees, so an active selection now
    // references detached elements — clear it (Word collapses the selection
    // on undo). And when the entry restored no caret (its checkpoint was
    // taken mid-selection, before any caret location was ever banked) or the
    // caret's element left the tree, land the caret at the document start:
    // editing must never go dead after Cmd+Z (fuzz I3; seeds 3/4/6 found the
    // stale-selection and no-caret variants once the wedge family stopped
    // being an allowed violation).
    if (this.hasSelection()) this.clearSelection();
    if (!this.caret || !paragraphOf(this.host.doc, this.caret.t)) {
      const home = firstTextOf(this.host.doc.editableRoots()[0]);
      if (home) this.caret = { t: home, run: this.caret?.run ?? ({} as Caret["run"]), offset: 0 };
      else this.caret = null;
    }
    const textChanges = h.lastTextChanges;
    if (textChanges) {
      const blocks = new Set<XmlElement>();
      const paragraphs = new Set<XmlElement>();
      let synced = true;
      let repeated = false;
      for (const t of textChanges) {
        const paragraph = paragraphOf(this.host.doc, t);
        const block = topLevelBlockOf(this.host.doc, t);
        if (!paragraph || !block) {
          synced = false;
          break;
        }
        paragraphs.add(paragraph);
        blocks.add(block);
        repeated ||= this.regionOf(t) === "hf";
      }
      if (synced && blocks.size === 1) {
        for (const paragraph of paragraphs) invalidateParagraphSignature(paragraph);
        const block = blocks.values().next().value as XmlElement;
        this.host.rerender(repeated ? undefined : block, repeated ? "global" : "local", repeated ? undefined : textChanges[0]);
        this.applyHfChrome();
        this.positionCaret();
        return;
      }
      // The XML leaves were restored in place, but an offscreen or multi-block
      // history change cannot use the single-block incremental fast path.
      this.host.doc.refresh();
    }
    this.host.rerender();
    this.positionCaret();
  }

  // ---------- suggesting mode (tracked changes editing) ----------

  /** Turn suggesting mode on/off. When on, every edit records as an OOXML
   * revision and the view switches to markup so the suggestion shows live.
   * Turning off restores the prior view, but ONLY once nothing is left to
   * review — see below. `author` stamps w:author. */
  setSuggesting(on: boolean, author?: string): void {
    if (author) this.revisionAuthor = author;
    // Tracked-changes protection: Word greys the button out.
    if (!on && this.trackingEnforced()) return;
    if (on === this.suggestingChosen) return;
    this.suggestingChosen = on;
    this.dismissSuggestionPopover();
    if (on) {
      // Only when no restore is already owed — see viewBeforeSuggesting.
      if (this.viewBeforeSuggesting === null) this.viewBeforeSuggesting = this.host.doc.revisionView;
      if (this.host.doc.revisionView !== "markup") {
        this.host.doc.setRevisionView("markup");
        this.host.rerender();
        this.positionCaret();
      }
      return;
    }
    // Whether changes are RECORDED and whether they are SHOWN are two
    // questions, and restoring the view answered the second with the first.
    // The AI panel turns suggesting on for its turn and off again at the end,
    // so a suggestion appeared, then the view snapped back to "final" and the
    // tracked-change styling vanished a moment later — the edit read as
    // already applied, with nothing to accept or reject. Word keeps markup on
    // screen while changes are pending, and so does this: the prior view comes
    // back only when there is nothing left to hide.
    if (this.viewBeforeSuggesting === null || this.revisionCount() > 0) return;
    const restore = this.viewBeforeSuggesting;
    this.viewBeforeSuggesting = null;
    if (restore !== this.host.doc.revisionView) {
      this.host.doc.setRevisionView(restore);
      this.host.rerender();
      this.positionCaret();
    }
  }

  isSuggesting(): boolean {
    return this.suggesting;
  }

  // ---------- protection ----------

  private trackingEnforced(): boolean {
    const protection = this.host.doc.documentProtection();
    return !!protection?.enforced && protection.edit === "trackedChanges";
  }

  /** The source elements an edit at the selected object, the selection or
   * the caret touches. */
  private editTargets(): XmlElement[] {
    if (this.selectedImage) return [this.selectedImage.src];
    if (this.selection) {
      const texts = this.getSelectionSegments().flatMap((segment) => (segment.t ? [segment.t] : []));
      // A selection that covers no characters still has its two ends.
      return texts.length > 0 ? texts : [this.selection.anchor.t, this.selection.focus.t];
    }
    return this.caret ? [this.caret.t] : [];
  }

  /** Why the whole session is read-only, or null. */
  private sessionBlockReason(): EditBlockReason | null {
    if (this.readOnlyLifted) return null;
    if (this.host.doc.markedAsFinal()) return "markedAsFinal";
    if (this.openedReadOnly || this.host.doc.writeProtection()?.hasPassword) return "writeProtection";
    return null;
  }

  private blockReasonAt(action: EditAction, targets: readonly XmlElement[]): EditBlockReason | null {
    return this.sessionBlockReason() ?? protectionBlockReason(this.host.doc, this.revisionAuthor, action, targets);
  }

  /** True when protection refuses `action` on `targets` (by default the
   * caret or selection). Every editing gesture asks this before it takes a
   * history checkpoint, so a refused gesture changes nothing and emits no
   * intent. An empty target list asks about an edit with no text position,
   * such as moving a picture. */
  private refuses(action: EditAction = "content", targets: readonly XmlElement[] = this.editTargets()): boolean {
    return this.blockReasonAt(action, targets) !== null;
  }

  /**
   * Why protection refuses `action` at the caret or selection, or null when
   * it is allowed. The reasons, in the order they are checked: the session
   * is read-only (Mark as Final, a password to modify); the enforced
   * w:documentProtection restriction; its formatting restriction.
   *
   * The host asks this to disable its commands, and must ask it before each
   * mutation it applies itself (toolbar formatting, comments): those do not
   * pass through the editor. Permission ranges (w:permStart) match the
   * author name given to setSuggesting.
   */
  editBlockReason(action: EditAction = "content"): EditBlockReason | null {
    return this.blockReasonAt(action, this.editTargets());
  }

  canEdit(action: EditAction = "content"): boolean {
    return this.editBlockReason(action) === null;
  }

  /** Why the paragraph or character style cannot be applied at the caret or
   * selection; null style is the default paragraph style. Under formatting
   * restrictions an unlocked style is allowed where direct formatting is
   * not. */
  styleBlockReason(styleId: string | null): EditBlockReason | null {
    const doc = this.host.doc;
    const id = styleId ?? doc.styles.defaultParagraphStyle ?? "";
    return this.sessionBlockReason() ?? styleBlockReason(doc, this.revisionAuthor, id, this.editTargets());
  }

  /** The text the user may edit in a read-only or comments-only document:
   * the permission ranges open to everyone or to this author. Word shades
   * them; the shape is the one selectRanges takes. Empty under any other
   * restriction. */
  editableRanges(): { t: XmlElement; start: number; end: number }[] {
    const protection = this.host.doc.documentProtection();
    if (!protection?.enforced || (protection.edit !== "readOnly" && protection.edit !== "comments")) return [];
    return [...permittedElements(this.host.doc, this.revisionAuthor)]
      .filter((el) => localName(el.name) === "t" && el.text.length > 0)
      .map((t) => ({ t, start: 0, end: t.text.length }));
  }

  private editableShades: HTMLElement[] = [];
  /** The editable texts as of `editableShadeKey`. Shading runs on every
   * render and scroll, and finding the ranges walks the whole document. */
  private editableShadeTexts = new Set<XmlElement>();
  private editableShadeKey = "";

  /** Shade the rendered text of editableRanges, as Word does. */
  private shadeEditableRanges(): void {
    for (const el of this.editableShades) el.style.backgroundColor = "";
    this.editableShades = [];
    const protection = this.host.doc.documentProtection();
    const key = `${this.host.doc.modelVersion}|${this.revisionAuthor}|${protection?.enforced ? protection.edit : ""}`;
    if (key !== this.editableShadeKey) {
      this.editableShadeKey = key;
      this.editableShadeTexts = new Set(this.editableRanges().map((range) => range.t));
    }
    const editable = this.editableShadeTexts;
    if (editable.size === 0) return;
    for (const binding of this.host.getHandle()?.bindings ?? []) {
      const t = binding.item.src?.t;
      // A highlighted run keeps its own colour.
      if (!t || !editable.has(t) || binding.el.style.backgroundColor) continue;
      binding.el.style.backgroundColor = "var(--dxw-editable-range, #fff2ab)";
      this.editableShades.push(binding.el);
    }
  }

  /** Word's "Edit Anyway", or the password to modify: end the read-only
   * session. The file is not changed. False when the document has a password
   * to modify and `password` is not it. */
  liftReadOnly(password?: string): boolean {
    if (!this.host.doc.checkWriteProtectionPassword(password ?? "")) return false;
    this.readOnlyLifted = true;
    this.openedReadOnly = false;
    this.notifySelection();
    return true;
  }

  /** Open read-only for this session: the user's yes to the read-only
   * recommendation (writeProtection().recommended). */
  openReadOnly(): void {
    this.readOnlyLifted = false;
    this.openedReadOnly = true;
    this.notifySelection();
  }

  /** Run a change to one protection element; when it changed anything, send
   * it to collaborators and drop the undo history, as Word does: an undo
   * that restored the old settings.xml would lift the protection. */
  private changeProtection(element: ProtectionElement, change: () => void): void {
    const doc = this.host.doc;
    const before = JSON.stringify(doc.protectionAttrs(element));
    change();
    const attrs = doc.protectionAttrs(element);
    if (JSON.stringify(attrs) === before) return;
    this.host.history?.clear();
    this.host.onIntent?.(documentOperationBody("setProtection", { element, attrs }));
    if (this.trackingEnforced()) this.setSuggesting(true);
    this.shadeEditableRanges();
    this.notifySelection();
  }

  /** Start enforcing protection (DocxDocument.protectDocument), for every
   * collaborator. */
  protectDocument(opts: { edit: EditRestriction; formattingRestricted?: boolean; password?: string }): void {
    this.changeProtection("documentProtection", () => this.host.doc.protectDocument(opts));
  }

  /** Stop enforcing protection. False when the password is wrong. */
  unprotectDocument(password?: string): boolean {
    let stopped = false;
    this.changeProtection("documentProtection", () => {
      stopped = this.host.doc.unprotectDocument(password);
    });
    return stopped;
  }

  /** Set or remove the read-only recommendation and the password to modify.
   * The user who sets a password keeps editing; Word asks for it at the next
   * open. */
  setWriteProtection(opts: { password?: string; recommended: boolean } | null): void {
    this.changeProtection("writeProtection", () => this.host.doc.setWriteProtection(opts));
    if (!this.host.doc.markedAsFinal()) this.readOnlyLifted = true;
  }

  /** Mark as Final, or take the mark off. Marking makes this session
   * read-only at once, as in Word. */
  setMarkedAsFinal(final: boolean): void {
    if (!this.host.doc.setMarkedAsFinal(final)) return;
    if (final) this.readOnlyLifted = false;
    this.host.onIntent?.(documentOperationBody("setMarkedAsFinal", { final }));
    this.notifySelection();
  }

  /**
   * Author + date for a tracked change the HOST applies — a toolbar formatting
   * command, which never routes through the editor. Undefined when suggesting
   * mode is off, which every suggest-aware mutation reads as "apply directly".
   * The host must put the SAME values in its local mutation and its emitted
   * intent (doc 05 rule a), so it draws this once per gesture.
   */
  suggestionMeta(): { author: string; date: string } | undefined {
    if (!this.suggesting) return undefined;
    const { author, date } = this.frozenRevMeta();
    return { author, date };
  }

  private revMeta(): RevisionMeta {
    return {
      author: this.revisionAuthor,
      date: this.provenance.date().replace(/\.\d+Z$/, "Z"),
      nextId: () => this.host.doc.nextRevisionId(),
    };
  }

  /**
   * Revision meta FROZEN for one gesture (collab, doc 05 rule a): the same
   * author+date must be used by the LOCAL mutation (this editor is the
   * pre-applied path) AND carried in the emitted intent — revMeta()'s
   * per-call date could straddle a second boundary and silently diverge
   * the local tree from every peer's canonical apply.
   */
  private frozenRevMeta(): RevisionMeta {
    const author = this.revisionAuthor;
    const date = this.provenance.date().replace(/\.\d+Z$/, "Z");
    return { author, date, nextId: () => this.host.doc.nextRevisionId() };
  }

  /** Emit a suggestRevision intent for locally-applied revision marks (the
   * suggesting counterparts of deleteText/mergeParagraph — nothing moves,
   * Word keeps both sides until accept/reject). */
  private emitSuggestRevision(
    meta: RevisionMeta,
    ranges?: { blockId: number; runId: number; start: number; end: number }[],
    marks?: { blockId: number; glyph: "ins" | "del" }[],
  ): void {
    if (!this.host.onIntent || !this.host.doc.stableIds) return;
    if (!ranges?.length && !marks?.length) return;
    this.host.onIntent({ kind: "suggestRevision", ranges, marks, suggest: { author: meta.author, date: meta.date } });
  }

  /** True when `t` sits inside a w:del authored by the current suggester
   * (its content is already struck; a delete should skip past it). */
  private inOwnDeletion(t: XmlElement): boolean {
    const ref = revisionForText(this.host.doc, t);
    return ref?.kind === "deletion" && ref.author === this.revisionAuthor;
  }

  /** The revision at the caret, for accept/reject: a run-level ins/del, the
   * caret paragraph's mark, or a formatting change on an enclosing run,
   * paragraph, cell, row or table (see revisionForText for the order). */
  revisionAtCaret(): RevisionRef | null {
    const caret = this.caret;
    return caret ? revisionForText(this.host.doc, caret.t) : null;
  }

  /** Accept (keep insertion / drop deletion) the given revision, or the one at
   * the caret. Re-renders and returns whether anything changed.
   *
   * The index is the revision's ADDRESS on the wire, so it is only computed in
   * a room, and a room refuses what it cannot address: applying a revision
   * with no index would change this replica and reach no other, which is the
   * fork this whole class of gate exists to prevent. The two enumerations
   * agree today — revisionForText walks up from the caret and collectRevisions
   * walks down from doc.revisionRoots(), over the same body, header/footer and
   * note trees, and over the same kinds — so `index < 0` should be
   * unreachable. It stays as the cheap guard on that assumption rather than as
   * a known gap. DELIBERATE divergence: do not "align" it by dropping the
   * guard. */
  acceptRevisionRef(ref?: RevisionRef): boolean {
    if (this.refuses("review")) return false;
    const target = ref ?? this.revisionAtCaret();
    if (!target) return false;
    const index = this.host.onIntent
      ? collectRevisions(this.host.doc).findIndex((item) => item.el === target.el && item.kind === target.kind)
      : -1;
    if (this.host.onIntent && index < 0) return false;
    this.host.history?.checkpoint();
    if (!acceptRevision(this.host.doc, target)) return false;
    if (this.host.onIntent) this.host.onIntent({ kind: "acceptRevision", index });
    this.dismissSuggestionPopover();
    this.host.rerender();
    this.positionCaret();
    this.notifySelection();
    return true;
  }

  /** Reject (drop insertion / restore deletion) the given revision, or the one
   * at the caret. The `index < 0` refusal is deliberate — see
   * acceptRevisionRef. */
  rejectRevisionRef(ref?: RevisionRef): boolean {
    if (this.refuses("review")) return false;
    const target = ref ?? this.revisionAtCaret();
    if (!target) return false;
    const index = this.host.onIntent
      ? collectRevisions(this.host.doc).findIndex((item) => item.el === target.el && item.kind === target.kind)
      : -1;
    if (this.host.onIntent && index < 0) return false;
    this.host.history?.checkpoint();
    if (!rejectRevision(this.host.doc, target)) return false;
    if (this.host.onIntent) this.host.onIntent({ kind: "rejectRevision", index });
    this.dismissSuggestionPopover();
    this.host.rerender();
    this.positionCaret();
    this.notifySelection();
    return true;
  }

  /** How many tracked changes the document currently holds. */
  revisionCount(): number {
    return collectRevisions(this.host.doc).length;
  }

  /** Accept every tracked change (one undo step). Returns how many applied. */
  acceptAllRevisions(author?: string): number {
    if (this.refuses("review")) return 0;
    this.host.history?.checkpoint();
    const n = acceptAllRevisions(this.host.doc, author);
    if (n === 0) return 0;
    // The author travels with the intent: a replica that swept everything while
    // this one swept one author's changes would diverge.
    this.host.onIntent?.({ kind: "acceptAllRevisions", ...(author !== undefined ? { author } : {}) });
    this.dismissSuggestionPopover();
    this.host.rerender();
    this.positionCaret();
    this.notifySelection();
    return n;
  }

  /** Reject every tracked change (one undo step). Returns how many applied. */
  rejectAllRevisions(author?: string): number {
    if (this.refuses("review")) return 0;
    this.host.history?.checkpoint();
    const n = rejectAllRevisions(this.host.doc, author);
    if (n === 0) return 0;
    this.host.onIntent?.({ kind: "rejectAllRevisions", ...(author !== undefined ? { author } : {}) });
    this.dismissSuggestionPopover();
    this.host.rerender();
    this.positionCaret();
    this.notifySelection();
    return n;
  }

  /** Insert text through the normal typing path (selection, undo, suggesting, and relayout). */
  insertText(text: string): boolean {
    if (!text || (!this.caret && !this.hasSelection())) return false;
    if (this.refuses()) return false;
    const now = Date.now();
    const joinsClickPlacement = this.pendingClickTypeCheckpoint || now <= this.clickTypeCheckpointUntil;
    if (!joinsClickPlacement) this.host.history?.checkpoint("typing");
    this.pendingClickTypeCheckpoint = false;
    this.clickTypeCheckpointUntil = joinsClickPlacement ? now + 1000 : 0;
    const hadSelection = this.hasSelection();
    const textOnly = !hadSelection && !this.suggesting && !!this.caret;
    // Typing over a selection: the removal FIRST (removeSelectedText emits
    // its own deleteText / suggest-strike intents), THEN the insert is
    // encoded against the post-delete state — previously neither half was
    // emitted at all (review finding: type-over-selection was local-only).
    if (hadSelection) this.removeSelectedText();
    // Suggesting inserts emit too (doc 14 §3 L2): the SAME frozen
    // author/date drives the local w:ins AND rides the intent, so the
    // pre-applied local tree equals every peer's canonical apply.
    const suggestEmit = this.suggesting && !!this.caret && !!this.host.onIntent;
    const frozen = suggestEmit ? this.frozenRevMeta() : null;
    const emitPos = (!this.suggesting || suggestEmit) && this.host.onIntent && this.caret ? this.encodeCaretForIntent() : null;
    const pending = this.pendingFormat;
    this.pendingFormat = null;
    this.insertTextCore(text, frozen ?? undefined);
    this.commit(textOnly);
    if (emitPos) {
      this.host.onIntent?.(
        frozen
          ? { kind: "insertText", at: emitPos, text, suggest: { author: frozen.author, date: frozen.date } }
          : { kind: "insertText", at: emitPos, text },
      );
    }
    // Pending caret format (Cmd+B/I/U before typing): format the just-typed
    // range through the host's shortcut path — the same canonical mutation +
    // intents (formatRun/formatRange, suggest-aware) the toolbar and the
    // selection shortcut use — then collapse back to a trailing caret.
    if (pending && pending.size > 0) this.applyPendingFormat(pending, text.length);
    return true;
  }

  /** Apply queued Cmd+B/I/U toggles to the last `len` typed characters. The
   * typed text inherited the caret run's format, so toggling it through the
   * selection-format path lands exactly the queued state; the caret then sits
   * inside the formatted run and further typing continues in that format. */
  private applyPendingFormat(kinds: Set<"bold" | "italic" | "underline">, len: number): void {
    const caret = this.caret;
    if (!caret || len <= 0 || !this.host.onFormatShortcut) return;
    const end = caret.offset;
    const start = end - len;
    if (start < 0) return;
    this.selectRanges([{ t: caret.t, start, end }]);
    // onFormatShortcut re-selects the formatted range (selectRanges), so the
    // next toggle operates on the same — possibly re-split — text.
    for (const kind of kinds) this.host.onFormatShortcut(kind);
    const focus = this.selection?.focus;
    this.clearSelection();
    if (focus) {
      this.caret = { t: focus.t, run: this.caret?.run ?? caret.run, offset: focus.offset, bias: "end" };
      this.positionCaret();
    }
    this.focusText();
  }

  /** Stable id of the run carrying a drawing. The
   * OUTERMOST run ancestor is the carrier: a shape's binding src can sit
   * inside the drawing's w:txbxContent, whose inner run is id-tracked too
   * but holds no drawing — an intent addressed there rejects on every
   * remote replica. Null when the drawing isn't inside id-tracked content. */
  private drawingRunId(src: XmlElement): number | null {
    const ids = this.host.doc.stableIds;
    if (!ids) return null;
    let outer: number | null = null;
    for (let cur: XmlElement | null = src; cur; cur = this.host.doc.findParentOf(cur) ?? null) {
      if (localName(cur.name) === "r") {
        const id = ids.idOf(cur);
        if (id !== undefined) outer = id;
      }
    }
    return outer;
  }

  /** Stable run and parsed content index for a drawing-edit intent. */
  private drawingIntentTarget(src: XmlElement): { runId: number; objectIndex?: number } | null {
    const runId = this.drawingRunId(src);
    const ids = this.host.doc.stableIds;
    if (runId === null || !ids) return null;

    const sourceOf = (content: RunContent): XmlElement | undefined => {
      if (content.kind === "image" || content.kind === "drawing") return content.srcDrawing;
      if (content.kind !== "anchor") return undefined;
      if (content.shape.type === "wordart" || content.shape.type === "line") return content.shape.src;
      return content.shape.srcDrawing;
    };
    const owns = (source: XmlElement): boolean => {
      for (let current: XmlElement | undefined = src; current; current = this.host.doc.findParentOf(current)) {
        if (current === source) return true;
      }
      return false;
    };
    let objectIndex: number | undefined;
    const visit = (blocks: Block[]): void => {
      for (const block of blocks) {
        if (objectIndex !== undefined) return;
        if (block.type === "table") {
          for (const row of block.rows) for (const cell of row.cells) visit(cell.blocks);
          continue;
        }
        for (const child of block.children) {
          const runs = child.type === "run" ? [child] : child.runs;
          for (const run of runs) {
            if (!run.src || ids.idOf(run.src) !== runId) continue;
            objectIndex = run.content.findIndex((content) => {
              const source = sourceOf(content);
              return source !== undefined && owns(source);
            });
            if (objectIndex < 0) objectIndex = undefined;
            return;
          }
        }
      }
    };
    for (const section of this.host.doc.sections) visit(section.blocks);
    for (const story of this.host.doc.headers.values()) visit(story.blocks);
    for (const story of this.host.doc.footers.values()) visit(story.blocks);
    for (const blocks of this.host.doc.footnotes.values()) visit(blocks);
    for (const blocks of this.host.doc.endnotes.values()) visit(blocks);
    return objectIndex === undefined ? { runId } : { runId, objectIndex };
  }

  /** Stable id of a paragraph inside `tbl` whose NEAREST tbl ancestor is
   * `tbl` itself (table intents address a table via such a paragraph; a
   * nested table's paragraphs would address the inner table). Null when the
   * table holds no addressable paragraph. */
  private tableParagraphId(tbl: XmlElement): number | null {
    const ids = this.host.doc.stableIds;
    if (!ids) return null;
    let found: number | null = null;
    const nearestTbl = (el: XmlElement): XmlElement | null => {
      for (let cur: XmlElement | null = this.host.doc.findParentOf(el) ?? null; cur; cur = this.host.doc.findParentOf(cur) ?? null) {
        if (localName(cur.name) === "tbl") return cur;
      }
      return null;
    };
    const walk = (el: XmlElement): void => {
      if (found !== null) return;
      if (localName(el.name) === "p") {
        const id = ids.idOf(el);
        if (id !== undefined && nearestTbl(el) === tbl) {
          found = id;
          return;
        }
      }
      for (const c of el.children) walk(c);
    };
    walk(tbl);
    return found;
  }

  /** Reassign carried ids to tracked nodes (p/tbl/r) created since `before`,
   * in document order — the editor-side mirror of the canonical apply's
   * assignFreshTracked, so a pre-applied node-creating intent yields the
   * same id table locally as on every replica. */
  private assignFreshTrackedIds(before: Set<XmlElement>, nodeIds: number[]): void {
    const ids = this.host.doc.stableIds;
    if (!ids) return;
    const fresh: XmlElement[] = [];
    const walk = (el: XmlElement): void => {
      const ln = localName(el.name);
      if ((ln === "p" || ln === "tbl" || ln === "r") && !before.has(el)) fresh.push(el);
      el.children.forEach(walk);
    };
    this.host.doc.editableRoots().forEach(walk);
    for (let k = 0; k < fresh.length && k < nodeIds.length; k++) ids.reassign(fresh[k], nodeIds[k]);
  }

  /** Snapshot the tracked-node set (see assignFreshTrackedIds). */
  private trackedNodeSet(): Set<XmlElement> {
    const set = new Set<XmlElement>();
    const walk = (el: XmlElement): void => {
      const ln = localName(el.name);
      if (ln === "p" || ln === "tbl" || ln === "r") set.add(el);
      el.children.forEach(walk);
    };
    this.host.doc.editableRoots().forEach(walk);
    return set;
  }

  /** Encode an arbitrary text position as stable-id addresses (collab). */
  private encodeTextPos(t: XmlElement, offset: number): { blockId: number; runId: number; offset: number } | null {
    const ids = this.host.doc.stableIds;
    if (!ids) return null;
    return ids.encodeCaret(t, offset, (el) => this.host.doc.findParentOf(el) ?? null);
  }

  /** Encode the current caret as stable-id addresses for a collab intent, or
   * null when there is no caret or it isn't inside id-tracked content. */
  private encodeCaretForIntent(): { blockId: number; runId: number; offset: number } | null {
    const ids = this.host.doc.stableIds;
    if (!ids || !this.caret) return null;
    return ids.encodeCaret(this.caret.t, this.caret.offset, (el) => this.host.doc.findParentOf(el) ?? null);
  }

  /** Insert text at the caret (suggesting-aware) without touching history or
   * committing — shared by typing and multi-chunk paste. */
  private insertTextCore(text: string, meta?: RevisionMeta): void {
    if (!this.caret) return;
    const ctx = meta ? { suggesting: this.suggesting, revMeta: () => meta } : this.mutationCtx();
    this.caret = applyInsertText(this.host.doc, this.caret, text, ctx);
  }

  /** Context the extracted mutation core needs from the editor. */
  private mutationCtx(): MutationCtx {
    return { suggesting: this.suggesting, revMeta: () => this.revMeta() };
  }

  private deleteContents(direction?: -1 | 1): void {
    if (this.refuses()) return;
    if (direction === undefined) {
      const selectedAll = this.selectedAll;
      this.host.history?.checkpoint();
      const merged = this.removeSelectedText();
      this.commit(false, selectedAll || merged ? "global" : "local");
      return;
    }
    const caret = this.caret;
    if (!caret) return;
    if (this.refusesMerge(caret, direction)) return;
    this.host.history?.checkpoint("deleting");
    // Separator-aware Backspace/Delete (both modes): a soft line break or a
    // tab character adjacent to the caret deletes ITSELF — the
    // insertSeparator machinery's inverse — instead of being stepped past.
    if (this.deleteAdjacentSeparator(direction)) return;
    if (this.suggesting) {
      this.suggestDelete(direction);
      return;
    }
    if (direction === -1) {
      if (caret.offset === 0) {
        const pEl = paragraphOf(this.host.doc, caret.t);
        if (pEl && firstTextOf(pEl) === caret.t) {
          this.host.history?.checkpoint();
          // Word: the FIRST press at the start of a list item removes the
          // numbering — the item becomes a plain paragraph, marker gone,
          // text kept — and only the NEXT press merges. Also the only
          // escape for a list item at the very start of a document or
          // cell, where there is no previous paragraph to merge into.
          if (this.clearListAtCaret()) return;
          // Start of paragraph: merge into the previous paragraph.
          this.mergeIntoPrevious(pEl);
          return;
        }
        if (!this.stepToNeighbor(-1)) return;
        this.deleteContents(-1);
        return;
      }
      // A checkbox glyph is atomic: don't let Backspace eat the ballot char
      // out of an SDT (toggle by clicking instead).
      if (checkboxStateElement(caret.run, caret.t)) return;
      // Delete the whole grapheme cluster before the caret (a Devanagari
      // conjunct, an Arabic base+harakāt, a surrogate pair) — never a lone
      // combining mark that would leave a broken cluster. The boundary is
      // resolved here; the extracted core does the engine-independent splice.
      const from = graphemeStep(caret.t.text, caret.offset, -1) ?? caret.offset - 1;
      const del = this.host.onIntent ? this.encodeCaretForIntent() : null;
      this.caret = applyDeleteRange(caret, from, caret.offset);
      // del.offset is the caret in the wire basis (cumulative within the run);
      // shift by the same local delta to express the deleted range on the wire.
      if (del) this.emitDelete(del.blockId, del.runId, del.offset - (caret.offset - from), del.offset);
    } else {
      if (caret.offset >= caret.t.text.length) {
        const pEl = paragraphOf(this.host.doc, caret.t);
        if (pEl && lastTextOf(pEl) === caret.t) {
          // End of paragraph: merge the next paragraph into this one.
          this.host.history?.checkpoint();
          this.mergeNextInto(pEl);
          return;
        }
        if (!this.stepToNeighbor(1)) return;
        this.deleteContents(1);
        return;
      }
      // A checkbox glyph is atomic: Delete never removes the ballot char.
      if (checkboxStateElement(caret.run, caret.t)) return;
      // Forward-delete the whole grapheme cluster after the caret.
      const to = graphemeStep(caret.t.text, caret.offset, 1) ?? caret.offset + 1;
      const del = this.host.onIntent ? this.encodeCaretForIntent() : null;
      this.caret = applyDeleteRange(caret, caret.offset, to);
      if (del) this.emitDelete(del.blockId, del.runId, del.offset, del.offset + (to - caret.offset));
    }
    this.commit(this.caret !== null && this.caret.t.text.length > 0);
  }

  /** Backspace at a paragraph start and Delete at a paragraph end join two
   * paragraphs, so protection must allow the edit in the neighbour too. */
  private refusesMerge(caret: Caret, direction: -1 | 1): boolean {
    if (direction === -1 ? caret.offset > 0 : caret.offset < caret.t.text.length) return false;
    const pEl = paragraphOf(this.host.doc, caret.t);
    if (!pEl || (direction === -1 ? firstTextOf(pEl) : lastTextOf(pEl)) !== caret.t) return false;
    const neighbour = siblingParagraph(this.host.doc, pEl, direction);
    if (!neighbour) return false;
    return this.refuses("content", [(direction === -1 ? lastTextOf(neighbour) : firstTextOf(neighbour)) ?? neighbour]);
  }

  private emitDelete(blockId: number, runId: number, start: number, end: number): void {
    if (end > start) this.host.onIntent?.({ kind: "deleteText", blockId, runId, start, end });
  }

  /** Backspace at the start of `pEl`: merge it into the previous paragraph. */
  private mergeIntoPrevious(pEl: XmlElement): void {
    const caret = this.caret;
    if (!caret) return;
    const prev = siblingParagraph(this.host.doc, pEl, -1);
    if (!prev) return;
    const junction = lastTextOf(prev);
    // Collab: capture the merged paragraph's stable id BEFORE the merge
    // retires it, and emit the intent so every replica merges too (this
    // was a silent local-only mutation — Backspace across a paragraph
    // boundary desynced the doc).
    const mergeBlockId = this.host.onIntent && this.host.doc.stableIds
      ? this.host.doc.stableIds.idOf(pEl)
      : undefined;
    if (mergeParagraphBackward(this.host.doc, pEl)) {
      if (mergeBlockId !== undefined) this.host.onIntent?.({ kind: "mergeParagraph", blockId: mergeBlockId });
      const target = junction && paragraphOf(this.host.doc, junction) ? junction : caret.t;
      this.caret = { t: target, run: caret.run, offset: target === junction ? target.text.length : 0 };
      invalidateParagraphSignature(paragraphOf(this.host.doc, target) ?? pEl);
      this.commit(false, "local", true);
    }
  }

  /** Delete at the end of `pEl`: merge the next paragraph into it. */
  private mergeNextInto(pEl: XmlElement): void {
    const caret = this.caret;
    if (!caret) return;
    const next = siblingParagraph(this.host.doc, pEl, 1);
    if (!next) return;
    const mergeNextId = this.host.onIntent && this.host.doc.stableIds
      ? this.host.doc.stableIds.idOf(next)
      : undefined;
    if (mergeParagraphBackward(this.host.doc, next)) {
      if (mergeNextId !== undefined) this.host.onIntent?.({ kind: "mergeParagraph", blockId: mergeNextId });
      // When THIS paragraph was empty, the merge drops it whole and the
      // NEXT paragraph survives (Word keeps the surviving text's style).
      // The caret's w:t left the tree with it — rebind to the surviving
      // paragraph's first text or every later gesture dangles detached.
      if (!paragraphOf(this.host.doc, caret.t)) {
        const t = firstTextOf(next);
        if (t) this.caret = { t, run: caret.run, offset: 0 };
      }
      invalidateParagraphSignature(paragraphOf(this.host.doc, this.caret?.t ?? caret.t) ?? pEl);
      this.commit(false, "local", true);
    }
  }

  /** True when `pEl`'s paragraph mark is a break this author suggested. */
  private ownSuggestedBreak(pEl: XmlElement): boolean {
    const mark = paragraphGlyphRevision(pEl, "ins");
    return !!mark && attr(mark, "author") === this.revisionAuthor;
  }

  /** Backspace/Delete in suggesting mode: mark one character (or a paragraph
   * mark at a boundary) as a tracked deletion instead of removing it. Skips over
   * text already struck by this author so a repeated press keeps eating real
   * content in the delete direction. */
  private suggestDelete(direction: -1 | 1): void {
    const caret = this.caret;
    if (!caret) return;
    const doc = this.host.doc;
    // Already-struck content: step past it and retry on the next real char.
    if (this.inOwnDeletion(caret.t)) {
      if (!this.stepToNeighbor(direction)) return;
      this.suggestDelete(direction);
      return;
    }
    if (direction === -1) {
      if (caret.offset === 0) {
        const pEl = paragraphOf(doc, caret.t);
        if (pEl && firstTextOf(pEl) === caret.t) {
          // Word: the first press at the start of a list item removes the
          // numbering, recorded as a TRACKED format change (w:pPrChange) —
          // the same shape the toolbar toggle suggests. Later presses
          // suggest the merge below.
          if (this.suggestUnbulletAtCaret()) return;
          // Start of paragraph: suggest deleting the PREVIOUS paragraph's mark
          // (a merge). Don't actually join — Word keeps both until accepted.
          const prev = siblingParagraph(doc, pEl, -1);
          if (!prev) return;
          // Your own suggested break goes outright, as your own suggested text
          // does: the text below moves back up instead of a struck break
          // piling onto the inserted one.
          if (this.ownSuggestedBreak(prev)) {
            this.mergeIntoPrevious(pEl);
            return;
          }
          if (paragraphGlyphRevision(prev, "del")) {
            // Its mark is already struck; move the caret up so a further press
            // eats the previous paragraph's text.
            this.stepToNeighbor(-1);
            this.positionCaret();
            return;
          }
          {
            const meta = this.frozenRevMeta();
            markParagraphGlyph(prev, "del", meta);
            const blockId = this.host.doc.stableIds?.idOf(prev);
            if (blockId !== undefined) this.emitSuggestRevision(meta, undefined, [{ blockId, glyph: "del" }]);
          }
          this.commit();
          return;
        }
        if (!this.stepToNeighbor(-1)) return;
        this.suggestDelete(-1);
        return;
      }
      const meta = this.frozenRevMeta();
      const pos = this.encodeTextPos(caret.t, caret.offset - 1);
      const c = deleteSuggestedRange(doc, [{ t: caret.t, start: caret.offset - 1, end: caret.offset }], meta);
      if (pos) this.emitSuggestRevision(meta, [{ blockId: pos.blockId, runId: pos.runId, start: pos.offset, end: pos.offset + 1 }]);
      if (c) this.caret = { t: c.t, run: caret.run, offset: c.offset, bias: "end" };
      this.commit();
      return;
    }
    // Forward delete.
    if (caret.offset >= caret.t.text.length) {
      const pEl = paragraphOf(doc, caret.t);
      if (pEl && lastTextOf(pEl) === caret.t) {
        // End of paragraph: suggest deleting THIS paragraph's mark (merge fwd),
        // or take back a break this author suggested.
        if (this.ownSuggestedBreak(pEl)) {
          this.mergeNextInto(pEl);
          return;
        }
        if (paragraphGlyphRevision(pEl, "del")) {
          this.stepToNeighbor(1);
          this.positionCaret();
          return;
        }
        {
          const meta = this.frozenRevMeta();
          markParagraphGlyph(pEl, "del", meta);
          const blockId = this.host.doc.stableIds?.idOf(pEl);
          if (blockId !== undefined) this.emitSuggestRevision(meta, undefined, [{ blockId, glyph: "del" }]);
        }
        this.commit();
        return;
      }
      if (!this.stepToNeighbor(1)) return;
      this.suggestDelete(1);
      return;
    }
    const meta2 = this.frozenRevMeta();
    const pos2 = this.encodeTextPos(caret.t, caret.offset);
    const c = deleteSuggestedRange(doc, [{ t: caret.t, start: caret.offset, end: caret.offset + 1 }], meta2);
    if (pos2) this.emitSuggestRevision(meta2, [{ blockId: pos2.blockId, runId: pos2.runId, start: pos2.offset, end: pos2.offset + 1 }]);
    if (c) this.caret = { t: c.t, run: caret.run, offset: c.offset };
    this.commit();
  }

  /** Delete the owned selection's text from the XML; caret → start.
   * Returns true when the delete also merged paragraphs (a selection that
   * spanned paragraph marks), so callers repaint structurally. */
  private removeSelectedText(): boolean {
    // Collab: selection deletes were a silent LOCAL-ONLY mutation — nothing
    // rode the wire (review finding), so any select+Backspace/type-over
    // desynced the room. The generic branch below now emits a deleteText per
    // range; the structural fast paths with no wire form (whole-body
    // replacement, list-numPr strip, whole-table removal) are skipped in
    // collab — the delete degrades to text-only, identically everywhere.
    const collabEmit = !!(this.host.onIntent && this.host.doc.stableIds);
    if (!collabEmit && this.selectedAll && !this.inHeaderFooter && !this.textboxStory && !this.suggesting) {
      const root = this.host.doc.editableRoots()[0];
      const body = localName(root.name) === "body"
        ? root
        : root.children.find((child) => localName(child.name) === "body");
      if (body) {
        const empty = emptyParagraphLike(body);
        const sectionProperties = body.children.filter(
          (child) => localName(child.name) === "sectPr",
        );
        body.children = [empty.paragraph, ...sectionProperties];
        this.clearSelection();
        this.caret = {
          t: empty.text,
          run: { type: "run", props: {}, content: [] },
          offset: 0,
        };
        return true;
      }
    }
    // G12 — Word's cell-selection model: a selection whose endpoints sit in
    // DIFFERENT cells of the same table selects WHOLE cells (the rectangular
    // grid range between the endpoint cells), and a delete CLEARS those
    // cells' contents while the table structure survives. The segments simply
    // expand to the covered cells' full text; everything downstream is the
    // ordinary machinery — per-range deletes (+ deleteText intents), then
    // in-cell paragraph merges (the merge primitive refuses cross-cell
    // joins, so each cell collapses to one empty paragraph independently).
    const cellRange = this.selectedCellRange();
    const segments = cellRange ? this.wholeCellSegments(cellRange) : this.getSelectionSegments();
    // G15 (the wedge): a keyboard selection can cover ONLY a paragraph
    // boundary — Shift+ArrowRight from a paragraph end into an EMPTY
    // paragraph selects the paragraph mark and nothing else, so no character
    // segment exists. The mark is still selected content (Word deletes it:
    // the paragraphs merge), so derive the covered paragraphs and the caret
    // home from the selection's endpoints instead of wedging dead.
    let boundaryParagraphs: XmlElement[] = [];
    let boundaryCaret: Caret | null = null;
    if (segments.length === 0 && this.selection) {
      const [startPt, endPt] = this.orderedSelectionPoints();
      const pa = paragraphOf(this.host.doc, startPt.t);
      const pb = paragraphOf(this.host.doc, endPt.t);
      // Only endpoints still IN the tree count: a stale selection (its
      // elements replaced by a history install) must not donate a detached
      // caret home — dropping the selection and keeping the current caret is
      // the honest outcome there.
      if (pa && pb) {
        boundaryParagraphs = this.paragraphSpan(pa === pb ? [pa] : [pa, pb]);
        boundaryCaret = {
          t: startPt.t,
          run: this.caret?.run ?? ({} as Caret["run"]),
          offset: startPt.offset,
        };
      }
    }
    if (this.suggesting) {
      const ranges = segments
        .filter((s) => s.t)
        .map((s) => ({ t: s.t as XmlElement, start: s.start, end: s.end }));
      const meta = this.frozenRevMeta();
      // Encode the wire ranges BEFORE the strike: deleteSuggestedRange
      // replaces the struck runs wholesale, detaching r.t — encoding after
      // it returned null for every range and the whole suggestRevision was
      // silently dropped (review finding: suggest-mode selection strikes
      // emitted nothing). Mirrors the caret-strike sites, which encode
      // before mutating.
      const wireRanges = ranges
        .map((r) => {
          const pos = this.encodeTextPos(r.t, r.start);
          return pos ? { blockId: pos.blockId, runId: pos.runId, start: pos.offset, end: pos.offset + (r.end - r.start) } : null;
        })
        .filter((r): r is NonNullable<typeof r> => r !== null);
      const c = deleteSuggestedRange(this.host.doc, ranges, meta);
      // Word strikes the paragraph MARKS inside the selection too — the same
      // "del" glyph a caret paragraph-merge suggests — so a fully-selected
      // list item reads as deleted, marker included, until accept/reject.
      const marks: { blockId: number; glyph: "ins" | "del" }[] = [];
      // Cell-granular (G12): no cross-cell merge exists to suggest, so strike
      // paragraph marks only WITHIN each covered cell (all but the cell's
      // last — the pilcrows that would merge away on accept). Otherwise the
      // spanned list's all-but-last are the marks the delete would remove.
      const suggestSpanned = segments.length > 0 ? this.spannedParagraphs(segments) : boundaryParagraphs;
      const markParagraphs = cellRange
        ? cellRange.flatMap((tc) => tc.children.filter((c) => localName(c.name) === "p").slice(0, -1))
        : suggestSpanned.slice(0, -1);
      for (const pEl of markParagraphs) {
        if (paragraphGlyphRevision(pEl, "del")) continue;
        markParagraphGlyph(pEl, "del", meta);
        const blockId = this.host.doc.stableIds?.idOf(pEl);
        if (blockId !== undefined) marks.push({ blockId, glyph: "del" });
      }
      this.emitSuggestRevision(meta, wireRanges, marks.length > 0 ? marks : undefined);
      this.clearSelection();
      const run = segments[0]?.run;
      if (c && run) this.caret = { t: c.t, run, offset: c.offset };
      else if (boundaryCaret) this.caret = boundaryCaret;
      return false;
    }
    // Group ranges per w:t, delete from the end so offsets stay valid.
    const byT = new Map<XmlElement, { start: number; end: number }[]>();
    let first: Caret | null = boundaryCaret;
    for (const seg of segments) {
      if (!seg.t) continue;
      const t = seg.t as XmlElement;
      if (!first) first = { t, run: seg.run, offset: seg.start };
      const list = byT.get(t) ?? [];
      list.push({ start: seg.start, end: seg.end });
      byT.set(t, list);
    }
    const fullySelected = new Set<XmlElement>();
    for (const [t, ranges] of byT) {
      const ordered = [...ranges].sort((a, b) => a.start - b.start);
      let end = 0;
      for (const range of ordered) {
        if (range.start > end) break;
        end = Math.max(end, range.end);
      }
      if (end >= t.text.length) fullySelected.add(t);
    }
    const paragraphs = new Set<XmlElement>();
    for (const t of fullySelected) {
      const paragraph = paragraphOf(this.host.doc, t);
      if (paragraph) paragraphs.add(paragraph);
    }
    const fullySelectedParagraphs = [...paragraphs].filter((paragraph) => {
      const texts = textElements(paragraph).filter((text) => text.text.length > 0);
      return texts.length > 0 && texts.every((text) => fullySelected.has(text));
    });
    const fullySelectedTables = new Set<XmlElement>();
    // Cell-granular (G12): Word CLEARS the covered cells and never removes
    // structure or list formatting, so the whole-table/unbullet fast paths
    // stay out of the cell path.
    if (!cellRange) {
      for (const paragraph of fullySelectedParagraphs) {
        // The list-formatting strip is a local-only mutation with no wire
        // form — collab mounts skip it (the delete degrades to text-only,
        // identically everywhere). A fully selected TABLE, by contrast, now
        // has a canonical block removal (tableOp deleteTable) in both modes.
        if (!collabEmit) {
          const paragraphProperties = paragraph.children.find(
            (child) => localName(child.name) === "pPr",
          );
          const paragraphTexts = textElements(paragraph).filter((text) => text.text.length > 0);
          const style = paragraphProperties?.children.find((child) => localName(child.name) === "pStyle");
          const styleNumbering = resolveParagraphStyleChain(
            this.host.doc.styles,
            attr(style, "val"),
            false,
          ).pPr.numbering;
          const isList = paragraphTexts.some((text) => listTypeAt(this.host.doc, text)) || !!styleNumbering;
          if (paragraphProperties && isList) {
            paragraphProperties.children = paragraphProperties.children.filter(
              (child) => localName(child.name) !== "numPr" && localName(child.name) !== "pStyle",
            );
          }
        }
        let ancestor = this.host.doc.findParentOf(paragraph);
        while (ancestor && localName(ancestor.name) !== "tbl") {
          ancestor = this.host.doc.findParentOf(ancestor);
        }
        if (!ancestor) continue;
        const tableTexts = textElements(ancestor).filter((text) => text.text.length > 0);
        if (tableTexts.length > 0 && tableTexts.every((text) => fullySelected.has(text))) {
          fullySelectedTables.add(ancestor);
        }
      }
    }
    // Emit BEFORE the splices (wire offsets read from the pre-splice tree) in
    // the exact order the splices run — per t, END-FIRST, so each intent's
    // offsets stay valid against the state its predecessors produce.
    if (collabEmit) {
      for (const [t, ranges] of byT) {
        const ordered = [...ranges].sort((a, b) => b.start - a.start);
        for (const r of ordered) {
          if (r.end <= r.start) continue;
          const pos = this.encodeTextPos(t, r.start);
          if (pos) {
            this.host.onIntent?.({ kind: "deleteText", blockId: pos.blockId, runId: pos.runId, start: pos.offset, end: pos.offset + (r.end - r.start) });
          }
        }
      }
    }
    for (const [t, ranges] of byT) {
      ranges.sort((a, b) => b.start - a.start);
      for (const r of ranges) {
        t.text = t.text.slice(0, r.start) + t.text.slice(r.end);
      }
    }
    for (const table of fullySelectedTables) {
      const parent = this.host.doc.findParentOf(table);
      if (!parent) continue;
      if (collabEmit) {
        // G7 residual: a fully selected table deletes AS A BLOCK in collab
        // too — the canonical tableOp("deleteTable") mutation + intent
        // (transform identity; the apply prunes the retired ids), so every
        // replica splices out the same element. Address and caret-rescue
        // target are captured BEFORE the splice retires them.
        const cellP = firstParagraphIn(table);
        const cellParagraphId = cellP ? this.host.doc.stableIds!.idOf(cellP) : undefined;
        if (!cellP || cellParagraphId === undefined) continue; // unaddressable: degrade to text-only
        let rescueT: XmlElement | null = null;
        if (first && textElements(table).includes(first.t)) {
          const idx = parent.children.indexOf(table);
          const following = parent.children.slice(idx + 1).find((c) => localName(c.name) === "p");
          const preceding = [...parent.children.slice(0, idx)].reverse().find((c) => localName(c.name) === "p");
          rescueT = (following && firstTextOf(following)) ?? (preceding && lastTextOf(preceding)) ?? null;
        }
        if (!applyTableOp(this.host.doc, textElements(cellP)[0] ?? cellP, "deleteTable")) continue;
        this.host.onIntent?.({ kind: "tableOp", cellParagraphId, op: "deleteTable" });
        if (rescueT && first) first = { t: rescueT, run: first.run, offset: 0 };
        continue;
      }
      const empty = emptyParagraphLike(table);
      parent.children.splice(parent.children.indexOf(table), 1, empty.paragraph);
      if (first && textElements(table).includes(first.t)) {
        first = { t: empty.text, run: first.run, offset: 0 };
      }
    }
    // Word: a selection that spans paragraph boundaries deletes the paragraph
    // MARKS inside it too — every spanned paragraph after the first merges
    // into its predecessor. Fully-selected list items disappear WITH their
    // bullet markers (they used to survive as empty marker-only paragraphs)
    // and the two boundary paragraphs join. Same mutation + intent as caret
    // Backspace at a paragraph start, so every replica converges.
    const spanned = segments.length > 0 ? this.spannedParagraphs(segments) : boundaryParagraphs;
    let merged = false;
    for (let i = 1; i < spanned.length; i++) {
      const pEl = spanned[i];
      if (!this.host.doc.findParentOf(pEl)) continue; // inside a removed table
      const mergeId = collabEmit ? this.host.doc.stableIds!.idOf(pEl) : undefined;
      if (mergeParagraphBackward(this.host.doc, pEl)) {
        if (mergeId !== undefined) this.host.onIntent?.({ kind: "mergeParagraph", blockId: mergeId });
        merged = true;
      }
    }
    if (merged) {
      for (const pEl of spanned) {
        if (this.host.doc.findParentOf(pEl)) invalidateParagraphSignature(pEl);
      }
      // The caret home may have ridden a paragraph the merge dropped whole
      // (the empty-previous branch discards its children); land on the first
      // surviving spanned paragraph instead.
      if (first && !paragraphOf(this.host.doc, first.t)) {
        for (const pEl of spanned) {
          const t = this.host.doc.findParentOf(pEl) ? firstTextOf(pEl) : null;
          if (t) {
            first = { t, run: first.run, offset: 0 };
            break;
          }
        }
      }
    }
    this.clearSelection();
    if (first) this.caret = first;
    // A cell-granular clear repaints structurally like a merge: several cells
    // (possibly several rows) changed, not one caret paragraph.
    return merged || cellRange !== null;
  }

  /** G12 — the covered cells when the current selection is cell-granular
   * (endpoints in different cells of one table), else null. */
  private selectedCellRange(): XmlElement[] | null {
    if (!this.selection || this.selectedAll) return null;
    const [startPt, endPt] = this.orderedSelectionPoints();
    return cellRangeBetween(this.host.doc, startPt.t, endPt.t);
  }

  /** Whole-cell selection segments: every painted text item of the covered
   * cells, merged per w:t — the same builder shape the selected-all segments
   * use. */
  private wholeCellSegments(cells: XmlElement[]): SelectionSegment[] {
    const covered = new Set<XmlElement>();
    for (const tc of cells) for (const t of textElements(tc)) covered.add(t);
    const segments: SelectionSegment[] = [];
    for (const item of this.activeTextItems()) {
      const src = item.src!;
      if (item.text.length === 0 || !covered.has(src.t as XmlElement)) continue;
      const segment: SelectionSegment = {
        run: src.run,
        t: src.t,
        start: src.offset,
        end: src.offset + item.text.length,
        props: item.props,
      };
      const previous = segments[segments.length - 1];
      if (previous && previous.t === segment.t && segment.start <= previous.end + 1) {
        previous.end = Math.max(previous.end, segment.end);
      } else {
        segments.push(segment);
      }
    }
    return segments;
  }

  /** Paragraphs the selection touches, in document order, INCLUDING
   * marker-only paragraphs between them: an empty list item paints no text
   * bindings, so it never appears in the segments — but a selection whose
   * ends bracket it still covers it (the user's page of undeletable empty
   * bullets). Sibling gaps are filled only under a shared parent; a
   * cross-container selection (table cells) keeps just the segment
   * paragraphs, and the merge primitive refuses cross-parent joins anyway. */
  private spannedParagraphs(segments: SelectionSegment[]): XmlElement[] {
    const doc = this.host.doc;
    const touched: XmlElement[] = [];
    for (const seg of segments) {
      if (!seg.t) continue;
      const pEl = paragraphOf(doc, seg.t as XmlElement);
      if (pEl && !touched.includes(pEl)) touched.push(pEl);
    }
    return this.paragraphSpan(touched);
  }

  /** Fill sibling gaps between consecutive touched paragraphs (see
   * spannedParagraphs; also used for a zero-segment boundary selection). */
  private paragraphSpan(touched: XmlElement[]): XmlElement[] {
    const doc = this.host.doc;
    const out: XmlElement[] = [];
    for (let i = 0; i < touched.length; i++) {
      out.push(touched[i]);
      const next = touched[i + 1];
      if (!next) break;
      const parent = doc.findParentOf(touched[i]);
      if (!parent || doc.findParentOf(next) !== parent) continue;
      const a = parent.children.indexOf(touched[i]);
      const b = parent.children.indexOf(next);
      for (let k = a + 1; k < b; k++) {
        if (localName(parent.children[k].name) === "p") out.push(parent.children[k]);
      }
    }
    return out;
  }

  private moveCaret(delta: -1 | 1): void {
    const caret = this.caret;
    if (!caret) return;
    // Step by grapheme cluster so the caret never lands inside a Devanagari
    // conjunct, an Arabic base+harakāt, a Thai consonant+marks, or a surrogate
    // pair. Logical (offset-based) movement: in an RTL run ArrowRight advances
    // the offset, which paints leftward — matching Word's logical caret order.
    const next = graphemeStep(caret.t.text, caret.offset, delta);
    if (next !== null) {
      caret.offset = next;
      // Arrow affinity: moving RIGHT onto a boundary reads as "after the char
      // just passed" (upper line at a wrap); moving LEFT reads as "before the
      // char" (lower line).
      caret.bias = delta > 0 ? "end" : undefined;
    } else {
      this.stepToNeighbor(delta);
    }
    this.positionCaret();
  }

  /** Move the caret to the adjacent text item in paint order. */
  private stepToNeighbor(delta: -1 | 1): boolean {
    const caret = this.caret;
    const handle = this.host.getHandle();
    if (!caret || !handle) return false;
    const bindings = handle.bindings.filter((b) => b.item.src?.t);
    const idx = bindings.findIndex(
      (b) =>
        b.item.src!.t === caret.t &&
        caret.offset >= b.item.src!.offset &&
        caret.offset <= b.item.src!.offset + b.item.text.length,
    );
    if (idx === -1) return false;
    const neighbor = bindings[idx + delta];
    if (!neighbor?.item.src?.t) return false;
    const src = neighbor.item.src;
    // Paint order interleaves body and header/footer items — don't step
    // across the region boundary (also guards boundary Backspace/Delete).
    if (!this.inActiveRegion(src.t as XmlElement)) return false;
    this.caret = {
      t: src.t as XmlElement,
      run: src.run,
      offset: delta === -1 ? src.offset + neighbor.item.text.length : src.offset,
    };
    return true;
  }

  /** Suggesting-mode unbullet: remove the caret paragraph's numbering as a
   * TRACKED format change (w:pPrChange) — the same shape the toolbar toggle
   * suggests — and emit the suggestable setListType(null) intent. Shared by
   * suggesting Backspace at a list-item start and suggesting Shift+Tab on a
   * level-0 item. Returns true when a tracked unbullet was recorded. */
  private suggestUnbulletAtCaret(): boolean {
    const caret = this.caret;
    if (!caret) return false;
    const doc = this.host.doc;
    if (listTypeAt(doc, caret.t) === null) return false;
    const pEl = paragraphOf(doc, caret.t);
    if (!pEl) return false;
    const meta = this.frozenRevMeta();
    const blockId = doc.stableIds?.idOf(pEl);
    if (!setListType(doc, [caret.t], null, meta)) return false;
    if (blockId !== undefined && this.host.onIntent) {
      this.host.onIntent(operationBody("setListType", blockId, {
        listKind: null,
        suggest: { author: meta.author, date: meta.date },
      }));
    }
    this.commit(false, "global");
    return true;
  }

  /** Word's "unbullet" step: remove the caret paragraph's list formatting so
   * it becomes a plain paragraph (marker gone, text kept). Backspace at the
   * start of a list item does this on its FIRST press, and Enter on an empty
   * list item exits the list through it. Returns true when numbering was
   * removed. Collab mounts take the CANONICAL setListType(null) mutation +
   * intent (clearListParagraphFormatting is editor-local and was never
   * replicated — a local-only exit desynced the doc). */
  private clearListAtCaret(): boolean {
    const caret = this.caret;
    if (!caret) return false;
    const paragraph = paragraphOf(this.host.doc, caret.t);
    if (!paragraph) return false;
    if (this.host.onIntent && this.host.doc.stableIds && listTypeAt(this.host.doc, caret.t) !== null) {
      const blockId = this.host.doc.stableIds.idOf(paragraph);
      if (blockId !== undefined && setListType(this.host.doc, [caret.t], null)) {
        this.host.onIntent(operationBody("setListType", blockId, { listKind: null }));
        this.commit(false, "global");
        this.focusText();
        return true;
      }
    }
    if (!clearListParagraphFormatting(this.host.doc, paragraph)) return false;
    const reparsed = this.host.doc.reparseBodyParagraph(paragraph);
    if (reparsed) {
      for (const child of reparsed.children) {
        const runs = child.type === "run" ? [child] : child.runs;
        const run = runs.find((candidate) =>
          candidate.content.some((content) => content.kind === "text" && content.srcT === caret.t),
        );
        if (run) {
          caret.run = run;
          break;
        }
      }
      invalidateParagraphSignature(paragraph);
    }
    this.commit(false, "local", !!reparsed);
    this.focusText();
    return true;
  }

  /** Shift+Enter (soft line break, w:br) and Tab in a body paragraph
   * (w:tab): insert an inline separator at the caret via the canonical
   * mutation, emitting the insertSeparator intent. Plain mode keeps the
   * caret's run (in-run w:t split — a one-unit wire insert); suggesting mode
   * records the separator as a w:ins the same shape a typed suggestion has. */
  private insertSeparatorAtCaret(separator: "br" | "tab"): void {
    if (this.refuses()) return;
    this.host.history?.checkpoint();
    // Like Enter and typing: an active selection is deleted first, and the
    // separator is encoded against the post-delete state.
    if (this.hasSelection()) this.removeSelectedText();
    const caret = this.caret;
    if (!caret) return;
    const suggestEmit = this.suggesting && !!this.host.onIntent;
    const frozen = suggestEmit ? this.frozenRevMeta() : null;
    const emitPos = (!this.suggesting || suggestEmit) && this.host.onIntent ? this.encodeCaretForIntent() : null;
    const ctx = frozen ? { suggesting: true, revMeta: () => frozen } : this.mutationCtx();
    const next = applyInsertSeparator(this.host.doc, caret, separator, ctx);
    if (!next) return;
    this.caret = next;
    const pEl = paragraphOf(this.host.doc, next.t);
    const reparsed = pEl ? this.host.doc.reparseBodyParagraph(pEl) : null;
    if (pEl && reparsed) invalidateParagraphSignature(pEl);
    this.commit(false, "local", !!reparsed);
    if (emitPos) {
      this.host.onIntent?.(
        frozen
          ? { kind: "insertSeparator", at: emitPos, separator, suggest: { author: frozen.author, date: frozen.date } }
          : { kind: "insertSeparator", at: emitPos, separator },
      );
    }
    this.focusText();
  }

  /** The inline separator (w:br / w:tab / w:cr) immediately adjacent to the
   * caret in the caret paragraph's content order, or null. direction -1 =
   * the atom before a caret at its w:t's start (Backspace), +1 = the atom
   * after a caret at its w:t's end (Delete). Atoms are w:t and w:delText
   * (struck text blocks adjacency) plus the separators themselves, crossing
   * run boundaries — a separator at the end of the previous run is adjacent
   * too. */
  private adjacentSeparator(direction: -1 | 1): XmlElement | null {
    const caret = this.caret;
    if (!caret) return null;
    if (direction === -1 && caret.offset !== 0) return null;
    if (direction === 1 && caret.offset < caret.t.text.length) return null;
    const pEl = paragraphOf(this.host.doc, caret.t);
    if (!pEl) return null;
    const atoms: XmlElement[] = [];
    const collect = (e: XmlElement): void => {
      for (const c of e.children) {
        const n = localName(c.name);
        if (n === "pPr" || n === "rPr") continue;
        if (n === "t" || n === "delText" || n === "br" || n === "tab" || n === "cr") atoms.push(c);
        else collect(c);
      }
    };
    collect(pEl);
    const i = atoms.indexOf(caret.t);
    if (i === -1) return null;
    const neighbor = atoms[i + direction];
    if (!neighbor) return null;
    const n = localName(neighbor.name);
    return n === "br" || n === "tab" || n === "cr" ? neighbor : null;
  }

  /** True when `el` sits anywhere inside a w:del — already-deleted content
   * a separator delete must not touch again. */
  private insideDeletion(el: XmlElement): boolean {
    for (let cur = this.host.doc.findParentOf(el); cur; cur = this.host.doc.findParentOf(cur)) {
      if (localName(cur.name) === "del") return true;
    }
    return false;
  }

  /** Wire address of a separator element: its run's ids plus the ONE wire
   * unit [offset, offset+1) the separator occupies. Null off the wire. */
  private encodeSeparatorForIntent(sepEl: XmlElement): { blockId: number; runId: number; offset: number } | null {
    const ids = this.host.doc.stableIds;
    if (!ids || !this.host.onIntent) return null;
    let runEl = this.host.doc.findParentOf(sepEl);
    while (runEl && localName(runEl.name) !== "r") runEl = this.host.doc.findParentOf(runEl);
    if (!runEl) return null;
    const runId = ids.idOf(runEl);
    let blockEl = this.host.doc.findParentOf(runEl);
    while (blockEl && localName(blockEl.name) !== "p" && localName(blockEl.name) !== "tbl") {
      blockEl = this.host.doc.findParentOf(blockEl);
    }
    const blockId = blockEl ? ids.idOf(blockEl) : undefined;
    if (runId === undefined || blockId === undefined) return null;
    const offset = wireOffsetOfSeparator(runEl, sepEl);
    return offset === null ? null : { blockId, runId, offset };
  }

  /** Backspace/Delete beside an inline separator: remove the separator
   * itself via the canonical mutation (applyDeleteSeparator — the
   * insertSeparator machinery's inverse), emitting the deleteSeparator
   * intent. Suggesting mode records it as a tracked deletion (w:del around
   * the separator's run slice). Returns true when the gesture was handled. */
  private deleteAdjacentSeparator(direction: -1 | 1): boolean {
    const caret = this.caret;
    if (!caret) return false;
    const sepEl = this.adjacentSeparator(direction);
    if (!sepEl) return false;
    // A separator already inside a w:del is deleted content — step past it
    // like the text paths do.
    if (this.insideDeletion(sepEl)) return false;
    this.host.history?.checkpoint();
    const suggestEmit = this.suggesting && !!this.host.onIntent;
    const frozen = suggestEmit ? this.frozenRevMeta() : null;
    const emitPos = (!this.suggesting || suggestEmit) && this.host.onIntent ? this.encodeSeparatorForIntent(sepEl) : null;
    const ctx = frozen ? { suggesting: true, revMeta: () => frozen } : this.mutationCtx();
    const res = applyDeleteSeparator(this.host.doc, sepEl, ctx);
    if (!res) return false;
    if (res.caret) {
      this.caret = { t: res.caret.t, run: caret.run, offset: res.caret.offset, bias: "end" };
    } else if (!paragraphOf(this.host.doc, caret.t)) {
      // No neighboring text and the old caret element left the tree: land at
      // the document start rather than dangling detached.
      const home = firstTextOf(this.host.doc.editableRoots()[0]);
      if (home) this.caret = { t: home, run: caret.run, offset: 0 };
    }
    const pEl = paragraphOf(this.host.doc, this.caret?.t ?? caret.t);
    const reparsed = pEl ? this.host.doc.reparseBodyParagraph(pEl) : null;
    if (pEl && reparsed) invalidateParagraphSignature(pEl);
    this.commit(false, "local", !!reparsed);
    if (emitPos) {
      this.host.onIntent?.(
        frozen
          ? { kind: "deleteSeparator", at: emitPos, suggest: { author: frozen.author, date: frozen.date } }
          : { kind: "deleteSeparator", at: emitPos },
      );
    }
    return true;
  }

  /** Enter: split the paragraph at the caret into two w:p elements. */
  private splitParagraph(): void {
    if (this.refuses()) return;
    this.host.history?.checkpoint();
    // Word: Enter over an active selection deletes the selection FIRST, then
    // splits at the collapse point — the same composition typing over a
    // selection uses (insertText), so the delete emits its own canonical
    // intents and the split below is encoded against the post-delete state.
    // Suggesting mode composes the same way: strike, then suggested split.
    if (this.hasSelection()) this.removeSelectedText();
    this.splitParagraphNoHistory();
  }

  private splitParagraphNoHistory(): void {
    if (this.caret) {
      // Enter on an EMPTY list item exits the list (Word) instead of adding
      // another bullet — the same unbullet step Backspace takes first.
      const paragraph = paragraphOf(this.host.doc, this.caret.t);
      if (paragraph && textElements(paragraph).every((text) => text.text.length === 0) && this.clearListAtCaret()) return;
    }
    const insertedBefore = this.host.onIntent ? null : this.insertBlankParagraphBeforeAtStart();
    if (insertedBefore) {
      const reparsed = this.host.doc.insertDirectBodyParagraphBefore(insertedBefore.reference, insertedBefore.blank);
      // The caret STAYS on the original paragraph, which the blank has just
      // pushed down a line. This path used to move it into the blank instead,
      // so the caret held the y it already had and the content slid out from
      // under it: Enter at a paragraph start left the caret above the text it
      // was in front of, and Enter on an EMPTY paragraph — every Enter after
      // the first — did not appear to move at all while empty paragraphs piled
      // up below. Reported as "when I hit enter the cursor doesnt follow".
      // Leaving it put also matches the general split path, which hands the
      // caret to whichever paragraph carries the text it was in front of.
      if (reparsed) invalidateParagraphSignature(insertedBefore.blank);
      this.commit(false, "local", !!reparsed);
      this.focusText();
      return;
    }
    // Capture the pre-split position for a collab intent before the caret moves.
    const splitPos = this.host.onIntent ? this.encodeCaretForIntent() : null;
    const splitMeta = this.suggesting && this.host.onIntent ? this.frozenRevMeta() : undefined;
    const split = this.splitParagraphCore(splitMeta);
    if (split && splitPos && this.host.doc.stableIds && this.host.onIntent) {
      // Allocate carried ids for the new paragraph and its moved-tail run so
      // every replica addresses them identically (plan doc 03). MUST come from
      // the collab connection's disjoint per-client block — the local table's
      // sequential counter mints identical ids on every client, and colliding
      // carried ids get the second client's split rejected on every replica.
      const ids = this.host.doc.stableIds;
      const alloc = this.host.allocIds?.(2) ?? [];
      const newBlockId = ids.assign(split.after, alloc[0]);
      const newRunEl = split.after.children.find((c) => localName(c.name) === "r");
      const newRunId = newRunEl ? ids.assign(newRunEl, alloc[1]) : newBlockId;
      this.host.onIntent({
        kind: "splitParagraph",
        at: splitPos,
        newBlockId,
        newRunId,
        suggest: splitMeta ? { author: splitMeta.author, date: splitMeta.date } : undefined,
      });
    }
    const reparsed = split
      ? this.host.doc.reparseDirectBodyParagraphSplit(split.before, split.after)
      : null;
    if (reparsed && split && this.caret) {
      for (const child of reparsed.after.children) {
        const runs = child.type === "run" ? [child] : child.runs;
        const run = runs.find((candidate) =>
          candidate.content.some((content) => content.kind === "text" && content.srcT === this.caret!.t),
        );
        if (run) {
          this.caret.run = run;
          break;
        }
      }
      invalidateParagraphSignature(split.before);
      invalidateParagraphSignature(split.after);
    }
    this.commit(false, "local", !!reparsed);
    this.focusText();
  }

  /** Enter at the exact paragraph start only needs a blank paragraph before
   * the existing content. Retaining the original paragraph keeps its parsed
   * model, fields, and bookmarks valid for incremental pagination. */
  private insertBlankParagraphBeforeAtStart(): { blank: XmlElement; reference: XmlElement; text: XmlElement } | null {
    const caret = this.caret;
    if (!caret || caret.offset !== 0) return null;
    const rEl = this.host.doc.findParentOf(caret.t);
    if (!rEl || localName(rEl.name) !== "r") return null;
    let pEl: XmlElement | undefined = this.host.doc.findParentOf(rEl);
    while (pEl && localName(pEl.name) !== "p") pEl = this.host.doc.findParentOf(pEl);
    if (!pEl) return null;
    const texts = textElements(pEl);
    const textIndex = texts.indexOf(caret.t);
    if (textIndex < 0 || texts.slice(0, textIndex).some((text) => text.text.length > 0)) return null;
    const parent = this.host.doc.findParentOf(pEl);
    if (!parent) return null;

    const prefix = pEl.name.includes(":") ? pEl.name.slice(0, pEl.name.indexOf(":") + 1) : "";
    const pPr = pEl.children.find((child) => localName(child.name) === "pPr");
    const blankPPr = pPr ? cloneXml(pPr) : undefined;
    if (blankPPr) blankPPr.children = blankPPr.children.filter((child) => localName(child.name) !== "sectPr");
    const rPr = rEl.children.find((child) => localName(child.name) === "rPr");
    const blankText: XmlElement = {
      name: caret.t.name,
      attrs: { ...caret.t.attrs, "xml:space": "preserve" },
      text: "",
      children: [],
    };
    const blankRun: XmlElement = {
      name: rEl.name,
      attrs: { ...rEl.attrs },
      text: "",
      children: [...(rPr ? [cloneXml(rPr)] : []), blankText],
    };
    const blank: XmlElement = {
      name: prefix + "p",
      attrs: {},
      text: "",
      children: [...(blankPPr ? [blankPPr] : []), blankRun],
    };
    parent.children.splice(parent.children.indexOf(pEl), 0, blank);
    if (this.suggesting) markParagraphGlyph(blank, "ins", this.revMeta());
    return { blank, reference: pEl, text: blankText };
  }

  /** Split the paragraph at the caret without history or commit — shared by
   * Enter and multi-line paste. */
  private splitParagraphCore(meta?: RevisionMeta): { before: XmlElement; after: XmlElement } | null {
    if (!this.caret) return null;
    const ctx = meta ? { suggesting: true, revMeta: () => meta } : this.mutationCtx();
    const result = applySplitParagraph(this.host.doc, this.caret, ctx);
    if (!result) return null;
    this.caret = result.caret;
    return { before: result.before, after: result.after };
  }

  /** Update the retained parsed run for a simple in-place w:t edit. The XML
   * element is still the source of truth; this avoids reparsing every block
   * when typing cannot have changed document structure or formatting. */
  private syncTextModel(t: XmlElement): boolean {
    const handle = this.host.getHandle();
    if (!handle) return false;
    const runs = new Set<Run>();
    for (const binding of handle.bindingsByText.get(t) ?? []) {
      if (binding.item.src) runs.add(binding.item.src.run);
    }
    let updated = false;
    let oldText: string | undefined;
    for (const run of runs) {
      for (const content of run.content) {
        if (content.kind !== "text" || content.srcT !== t) continue;
        oldText ??= content.text;
        content.text = t.text;
        updated = true;
      }
      if (updated && this.caret) this.caret.run = run;
    }
    if (updated && oldText !== undefined && oldText !== t.text && this.regionOf(t) === "hf") {
      this.previewRepeatedText(t, oldText, t.text);
    }
    return updated;
  }

  /** Keep a simple header/footer text edit visible while its document-wide
   * repagination is debounce-queued. The final cooperative layout replaces
   * this preview and remains the source of truth for wrapping and geometry. */
  private previewRepeatedText(t: XmlElement, oldText: string, newText: string): void {
    let start = 0;
    while (start < oldText.length && start < newText.length && oldText[start] === newText[start]) start++;
    let oldEnd = oldText.length;
    let newEnd = newText.length;
    while (oldEnd > start && newEnd > start && oldText[oldEnd - 1] === newText[newEnd - 1]) {
      oldEnd--;
      newEnd--;
    }
    const delta = newText.length - oldText.length;
    const copies = new Map<Element, TextBinding[]>();
    for (const binding of this.host.getHandle()?.bindingsByText.get(t) ?? []) {
      const page = binding.el.closest(".dxw-page");
      if (!page) continue;
      const list = copies.get(page);
      if (list) list.push(binding);
      else copies.set(page, [binding]);
    }
    for (const bindings of copies.values()) {
      bindings.sort((a, b) => a.item.src!.offset - b.item.src!.offset);
      let target = -1;
      for (let i = 0; i < bindings.length; i++) {
        const src = bindings[i].item.src!;
        if (start >= src.offset && start <= src.offset + bindings[i].item.text.length) target = i;
      }
      if (target < 0) continue;
      const targetBinding = bindings[target];
      const targetEnd = targetBinding.item.src!.offset + targetBinding.item.text.length;
      if (oldEnd > targetEnd || targetBinding.item.text.length + delta < 0) continue;
      let offset = bindings[0].item.src!.offset;
      for (let i = 0; i < bindings.length; i++) {
        const binding = bindings[i];
        const length = binding.item.text.length + (i === target ? delta : 0);
        binding.item.src!.offset = offset;
        binding.item.text = newText.slice(offset, offset + length);
        const textNode = deepTextNode(binding.el);
        if (textNode) textNode.textContent = binding.item.text;
        offset += length;
      }
    }
  }

  private commit(
    textOnly = false,
    scope: "local" | "global" | "background" = "local",
    structuralModelSynced = false,
  ): void {
    const perf = (globalThis as {
      __dxwPerf?: {
        last?: Record<string, number>;
        samples?: Record<string, number>[];
        lastReused?: number;
      };
    }).__dxwPerf;
    const t0 = perf ? performance.now() : 0;
    // An edit whose caret sits in a footnote must mark that part dirty so
    // save() re-serializes footnotes.xml (no-op for body/header/footer).
    if (this.caret) this.host.doc.markDirtyIfFootnote(this.caret.t);
    // Hint the incremental layout at the block the caret sits in: for a single
    // in-place character edit it is the only changed block, letting the engine
    // skip re-hashing every block. Structural edits (split/merge/multi-block
    // delete) change the block count, so the engine's guards reject the hint
    // and fall back to the full scan — the hint is only ever an optimisation.
    const dirtyParagraph = this.caret ? paragraphOf(this.host.doc, this.caret.t) ?? undefined : undefined;
    const dirtyBlock = this.caret ? topLevelBlockOf(this.host.doc, this.caret.t) ?? undefined : undefined;
    // The fast in-place text path (syncTextModel) mutates the retained layout
    // item's text WITHOUT bumping doc.modelVersion. During continuous typing in
    // one spot the incremental renderer still repaints the caret's block, but the
    // FIRST edit after the caret JUMPS to a different text node — by click, arrow,
    // or any non-typing move — races the page-adoption reuse: the renderer sees
    // the caret's page as unchanged (same modelVersion, same in-place-mutated
    // items) and adopts its STALE DOM, so the new glyph never paints until the
    // next keystroke (the bug that made click-then-type look dead and, in collab,
    // desync as the user re-clicked a stale view). That one edit therefore may
    // NOT take the in-place path; it needs fresh model objects for the caret's
    // paragraph so the differ rebuilds its DOM.
    //
    // It reparses ONLY that paragraph. An earlier revision forced the full
    // doc.refresh() here, and that was the 500-page regression (perf:
    // scripts/bench-local-typing.mjs): refresh() rebuilds every model object
    // (cold re-measure of the whole document — ~96k measureText calls on a
    // 3000-paragraph doc, vs ~34 for one paragraph) and bumps modelVersion,
    // which rerender answers past BACKGROUND_LAYOUT_PAGE_THRESHOLD with an
    // async whole-document relayout behind an inert container — a multi-second
    // input-eating stall after EVERY click-then-type. The scoped reparse keeps
    // the adoption-defeat (new objects ⇒ pageEq fails ⇒ the touched page
    // repaints) at one-paragraph cost; anything it cannot handle (header/
    // footer stories, sectPr/bookmark paragraphs) returns null and takes the
    // old full-refresh path.
    const caretMoved = !!this.caret && this.caret.t !== this.lastCommitCaretT;
    let syncedText = !caretMoved && textOnly && this.caret ? this.syncTextModel(this.caret.t) : false;
    if (!syncedText && !structuralModelSynced && caretMoved && textOnly && dirtyParagraph) {
      syncedText = this.host.doc.reparseBodyParagraph(dirtyParagraph) !== null;
    }
    if (syncedText && dirtyParagraph) invalidateParagraphSignature(dirtyParagraph);
    else if (!structuralModelSynced) this.host.doc.refresh();
    this.lastCommitCaretT = this.caret?.t ?? null;
    const t1 = perf ? performance.now() : 0;
    const repeated = !!this.caret && this.regionOf(this.caret.t) === "hf";
    this.host.rerender(repeated ? undefined : dirtyBlock, repeated ? "global" : scope, repeated ? undefined : this.caret?.t);
    const t2 = perf ? performance.now() : 0;
    this.applyHfChrome();
    this.positionCaret();
    const t3 = perf ? performance.now() : 0;
    if (perf) {
      const r = perf.last ?? {};
      perf.samples = perf.samples ?? [];
      perf.samples.push({
        refresh: t1 - t0,
        rerenderCall: t2 - t1,
        layout: r.layout ?? 0,
        destroy: r.destroy ?? 0,
        render: r.render ?? 0,
        scrollRead: r.scrollRead ?? 0,
        renderDom: r.renderDom ?? 0,
        scrollWrite: r.scrollWrite ?? 0,
        afterRender: r.afterRender ?? 0,
        chromeCaret: t3 - t2,
        total: t3 - t0,
        totalPages: r.totalPages ?? 0,
        pagesReused: perf.lastReused ?? 0,
      });
    }
  }

  // ---------- caret rendering ----------

  private revealCaret(block: ScrollLogicalPosition = "nearest"): void {
    this.positionCaret();
    if (this.caretEl.isConnected) {
      this.caretEl.scrollIntoView({ block, inline: "nearest", behavior: "instant" });
    }
  }

  private hideCaret(): void {
    this.caret = null;
    this.caretEl.style.display = "none";
    if (this.blinkTimer) {
      clearInterval(this.blinkTimer);
      this.blinkTimer = null;
    }
  }

  positionCaret(): void {
    const caret = this.caret;
    const handle = this.host.getHandle();
    // A plain click positions a caret without a selection change; presence
    // must still broadcast it (deduped inside).
    this.reportPresence();
    if (!caret || !handle) return;
    // Prefer the binding containing the offset; at boundaries prefer the one
    // whose range ends exactly at the caret (keeps the caret after the char).
    const pick = (list: TextBinding[]): TextBinding | undefined => {
      let found: TextBinding | undefined;
      for (const b of list) {
        const src = b.item.src!;
        const start = src.offset;
        const end = src.offset + b.item.text.length;
        if (caret.offset >= start && caret.offset <= end) {
          found = b;
          if (caret.offset < end) break; // fully inside — done
          // "end" affinity: a caret set by typing stays with the span that
          // ends exactly here (the end of the upper line at a wrap boundary),
          // instead of jumping to the next span's start on the line below.
          if (caret.bias === "end" && end > start) break;
        }
      }
      return found;
    };
    const candidates = handle.bindingsByText.get(caret.t) ?? [];
    // Headers/footers render the same XML on every page — pin the caret to
    // the page copy the user is actually editing.
    const wantPage = this.textboxStory ? this.textboxStoryPage : this.inHeaderFooter ? this.hfPage : null;
    let best = wantPage
      ? pick(candidates.filter((b) => (b.el.closest(".dxw-page") as HTMLElement | null)?.dataset.page === wantPage))
      : undefined;
    if (!best) best = pick(candidates);
    if (!best) {
      // Don't hide: the t may momentarily lack a binding (mid-edit). Keep the
      // caret where it was; if it was never placed, there is nothing to show.
      return;
    }
    const src = best.item.src!;
    caret.run = src.run;
    const local = caret.offset - src.offset;
    const textNode = best.el.firstChild;
    let xPx = best.item.x;
    let rotatedCaret: { top: number; width: number } | undefined;
    if (textNode && textNode.nodeType === Node.TEXT_NODE) {
      const range = document.createRange();
      range.setStart(textNode, Math.min(local, textNode.textContent?.length ?? 0));
      range.collapse(true);
      const rect = range.getBoundingClientRect();
      const surface = best.el.parentElement!;
      const surfaceRect = surface.getBoundingClientRect();
      const zoom = this.host.zoom ?? 1;
      if (best.item.rotate && Math.abs(best.item.rotate.deg) === 90 && rect.width > 0) {
        xPx = (rect.left - surfaceRect.left) / zoom;
        rotatedCaret = {
          top: (rect.top - surfaceRect.top) / zoom,
          width: rect.width / zoom,
        };
      } else if (rect.height > 0 && best.item.text.trim().length > 0) {
        xPx = (rect.left - surfaceRect.left) / zoom;
      } else {
        // Degenerate rect or whitespace-only span: space spans paint
        // zero-width in the DOM (their advance lives in layout geometry, and
        // trailing spaces collapse entirely), so a collapsed Range inside one
        // measures 0x0 / at the span's left edge and the caret flew to the
        // page's left edge (typing space after a period) or lagged one space
        // behind. Use the layout item's own geometry instead.
        const len = best.item.text.length || 1;
        xPx = best.item.x + (local >= len ? best.item.width : (best.item.width * local) / len);
      }
    }
    // Cell/margin-confined hanging spaces: Word pins the caret at the
    // line's content edge no matter how many trailing spaces are typed.
    if (best.item.caretClampX !== undefined) xPx = Math.min(xPx, best.item.caretClampX);
    const surface = best.el.parentElement!;
    if (this.caretEl.parentElement !== surface) surface.appendChild(this.caretEl);
    const fs = best.item.font.size;
    const s = this.caretEl.style;
    s.left = `${xPx}px`;
    let top: number;
    if (rotatedCaret) {
      top = rotatedCaret.top;
      s.width = `${rotatedCaret.width}px`;
      s.height = "1.5px";
    } else {
      // Word's insertion bar hugs the font box (ascent..descent), clamped to
      // the line so it never pokes into neighbors on tight/exact spacing.
      top = Math.max(best.item.lineTop, best.item.baseline - fs * 0.95);
      const bottom = Math.min(best.item.lineTop + best.item.lineHeight, best.item.baseline + fs * 0.22);
      s.width = "1.5px";
      s.height = `${Math.max(8, bottom - top)}px`;
    }
    s.top = `${top}px`;
    s.display = "block";
    // Park the hidden input at the caret so the IME candidate window opens
    // beside the text being composed (offset computed in container space -
    // reparenting the focused textarea would blur it).
    if (this.imeEl.isConnected) {
      const cRect = this.host.container.getBoundingClientRect();
      const surfRect = surface.getBoundingClientRect();
      const zoom = this.host.zoom ?? 1;
      this.imeEl.style.left = `${surfRect.left - cRect.left + xPx * zoom}px`;
      this.imeEl.style.top = `${surfRect.top - cRect.top + top * zoom}px`;
    }
    if (this.blinkTimer) clearInterval(this.blinkTimer);
    this.caretEl.style.opacity = "1";
    this.blinkTimer = setInterval(() => {
      this.caretEl.style.opacity = this.caretEl.style.opacity === "1" ? "0" : "1";
    }, 530);
  }
}

/** Of several rendered instances of the same drawing (a header/footer image
 * paints once per page), the one nearest a client-space point — the instance
 * the user dragged or dropped on. Without `near`, the first (document-order)
 * instance. */
function nearestInstance<T extends { el: HTMLElement }>(list: T[], near?: { x: number; y: number }): T | undefined {
  if (!near || list.length <= 1) return list[0];
  let best: T | undefined;
  let bestD = Infinity;
  for (const c of list) {
    const r = c.el.getBoundingClientRect();
    const d = Math.hypot(r.left - near.x, r.top - near.y);
    if (d < bestD) {
      bestD = d;
      best = c;
    }
  }
  return best;
}
