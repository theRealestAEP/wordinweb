import { DocxDocument } from "../docx.js";
import { XmlElement, attr, child, localName, onOff } from "../xml.js";

/**
 * What an enforced w:documentProtection (ECMA-376 Part 1 §17.15.1.29) lets
 * the user do, as Word's Restrict Editing applies it. The functions are pure
 * reads of the document; the editor asks them before every edit.
 */

/** The kinds of edit protection tells apart. "review" is accepting or
 * rejecting a tracked change. */
export type EditAction = "content" | "formatting" | "comment" | "review";

/**
 * Why an edit is refused. The first two are session states: the document
 * opened read-only (Mark as Final; a password to modify or a chosen read-only
 * open). The next four name the enforced w:edit restriction. "formatting"
 * and "lockedStyle" come from w:formatting.
 */
export type EditBlockReason =
  | "markedAsFinal"
  | "writeProtection"
  | "readOnly"
  | "comments"
  | "trackedChanges"
  | "forms"
  | "formatting"
  | "lockedStyle";

/**
 * Every element inside a permission range `author` may edit (w:permStart /
 * w:permEnd, §17.13.7.2): the exceptions Word offers in a read-only or
 * comments-only document. A range is open to its w:edGrp "everyone" or to
 * the single user named by w:ed. The range markers sit between runs, so a
 * w:t is either wholly inside or wholly outside.
 *
 * w:colFirst / w:colLast, which narrow a range to table columns, are not
 * read: such a range counts from its start marker to its end marker.
 */
export function permittedElements(doc: DocxDocument, author: string): Set<XmlElement> {
  const permitted = new Set<XmlElement>();
  const open = new Set<string | undefined>();
  const walk = (el: XmlElement): void => {
    for (const c of el.children) {
      const name = localName(c.name);
      if (name === "permStart") {
        if (attr(c, "edGrp") === "everyone" || attr(c, "ed")?.toLowerCase() === author.toLowerCase()) open.add(attr(c, "id"));
      } else if (name === "permEnd") {
        open.delete(attr(c, "id"));
      } else {
        if (open.size > 0) permitted.add(c);
        walk(c);
      }
    }
  };
  for (const root of doc.editableRoots()) {
    open.clear();
    walk(root);
  }
  return permitted;
}

/** True when `el` is in a main-document section that forms protection
 * leaves open: its sectPr has w:formProt w:val="0" (§17.6.6). A section
 * without the element is protected. */
function inUnprotectedSection(doc: DocxDocument, el: XmlElement): boolean {
  const body = child(doc.docRoot, "body");
  if (!body) return false;
  let block = el;
  for (let up = doc.findParentOf(block); up && up !== body; up = doc.findParentOf(block)) block = up;
  const index = body.children.indexOf(block);
  if (index < 0) return false;
  // The section's properties are the next w:sectPr: in a paragraph's w:pPr,
  // or the body's last child for the final section.
  for (const c of body.children.slice(index)) {
    const sectPr = localName(c.name) === "sectPr" ? c : child(child(c, "pPr"), "sectPr");
    if (sectPr) return onOff(child(sectPr, "formProt")) === false;
  }
  return false;
}

/** True when `target` (a w:t, or the w:r of a checkbox or drop-down field)
 * is the fillable part of an enabled legacy form field in paragraph `p`:
 * the result of a field whose begin w:fldChar carries w:ffData (§17.16.17). */
function inLegacyFormField(p: XmlElement, target: XmlElement): boolean {
  const fields: { form: boolean; inResult: boolean }[] = [];
  let answer = false;
  const walk = (el: XmlElement): boolean => {
    for (const c of el.children) {
      if (c === target) {
        const field = fields[fields.length - 1];
        answer = (!!field && field.form && field.inResult) || isFormField(child(c, "fldChar"));
        return true;
      }
      if (localName(c.name) === "fldChar") {
        const type = attr(c, "fldCharType");
        if (type === "begin") fields.push({ form: isFormField(c), inResult: false });
        else if (type === "separate" && fields.length > 0) fields[fields.length - 1].inResult = true;
        else if (type === "end") fields.pop();
      }
      if (walk(c)) return true;
    }
    return false;
  };
  walk(p);
  return answer;
}

function isFormField(fldChar: XmlElement | undefined): boolean {
  const ffData = child(fldChar, "ffData");
  return !!ffData && onOff(child(ffData, "enabled")) !== false;
}

/** True when forms protection lets the user fill `el` in: content of a
 * content control that is not content-locked (§17.5.2.23), a legacy form
 * field, or anything in an unprotected section. */
function formEditable(doc: DocxDocument, el: XmlElement): boolean {
  let paragraph: XmlElement | undefined;
  for (let cur: XmlElement | undefined = el; cur; cur = doc.findParentOf(cur)) {
    const name = localName(cur.name);
    if (name === "p") paragraph ??= cur;
    if (name === "sdtContent") {
      const lock = attr(child(child(doc.findParentOf(cur), "sdtPr"), "lock"), "val");
      return lock !== "contentLocked" && lock !== "sdtContentLocked";
    }
  }
  if (paragraph && inLegacyFormField(paragraph, el)) return true;
  return inUnprotectedSection(doc, el);
}

/**
 * Why the enforced document protection refuses `action` on `targets` — the
 * source elements the edit touches — or null when it allows it. No targets
 * means no place to edit, which only an unrestricted place-independent
 * action passes.
 */
export function protectionBlockReason(
  doc: DocxDocument,
  author: string,
  action: EditAction,
  targets: readonly XmlElement[],
): EditBlockReason | null {
  const protection = doc.documentProtection();
  if (!protection?.enforced) return null;
  const { edit } = protection;
  // Word turns Accept and Reject off under every restriction.
  if (action === "review") return edit === "none" ? null : edit;
  if (edit === "readOnly" || (edit === "comments" && action !== "comment")) {
    const permitted = permittedElements(doc, author);
    if (targets.length === 0 || !targets.every((t) => permitted.has(t))) return edit;
  }
  if (edit === "forms") {
    // A comment is no form entry: it needs an unprotected section.
    const allowed = action === "comment" ? inUnprotectedSection : formEditable;
    if (targets.length === 0 || !targets.every((t) => allowed(doc, t))) return edit;
  }
  return action === "formatting" && protection.formattingRestricted ? "formatting" : null;
}

/** Why `styleId` cannot be applied to `targets`: the place is protected, or
 * formatting restrictions are enforced and the style is locked (w:locked,
 * §17.7.4.7). Null when it can. */
export function styleBlockReason(
  doc: DocxDocument,
  author: string,
  styleId: string,
  targets: readonly XmlElement[],
): EditBlockReason | null {
  const reason = protectionBlockReason(doc, author, "content", targets);
  if (reason) return reason;
  const protection = doc.documentProtection();
  return protection?.enforced && protection.formattingRestricted && doc.isStyleLocked(styleId) ? "lockedStyle" : null;
}
