import { XmlElement, localName } from "../xml.js";
import { TWIPS_PER_PT, universalMeasureToPt } from "../units.js";

/** Attributes that hold a length in twips on every element that has them. */
const TWIPS_ATTRS = new Set([
  "w", "h", "top", "right", "bottom", "left", "header", "footer", "gutter", "space", "distance",
  "start", "end", "firstLine", "hanging", "before", "after", "line", "pos",
  "x", "y", "hSpace", "vSpace", "tblpX", "tblpY",
  "leftFromText", "rightFromText", "topFromText", "bottomFromText",
]);
/** Elements whose w:val is a length in twips. */
const TWIPS_VAL = new Set(["spacing", "trHeight", "fitText", "defaultTabStop", "hyphenationZone"]);
/** Elements whose w:val is a length in half-points. */
const HALF_POINT_VAL = new Set(["sz", "szCs", "kern", "position", "hps", "hpsRaise", "hpsBaseText"]);

const HAS_MEASURE = /="-?[\d.]+(?:mm|cm|in|pt|pc|pi)"/;

/**
 * Rewrite lengths that carry a unit (w:w="612pt") as the plain twips or
 * half-points the rest of the code reads. Strict Open XML files write lengths
 * this way, and Transitional files may. Both allow the plain number, so a
 * part that is edited and saved stays valid. Other w:val attributes can be
 * free text, such as a content control's title, and stay as they are.
 */
export function normalizeMeasures(root: XmlElement, xml: string): void {
  if (!HAS_MEASURE.test(xml)) return;
  const walk = (el: XmlElement): void => {
    const element = localName(el.name);
    for (const key in el.attrs) {
      if (!key.startsWith("w:")) continue;
      const name = key.slice(2);
      const perPt =
        TWIPS_ATTRS.has(name) || (name === "val" && TWIPS_VAL.has(element)) ? TWIPS_PER_PT
        : name === "val" && HALF_POINT_VAL.has(element) ? 2
        : undefined;
      if (perPt === undefined) continue;
      const pt = universalMeasureToPt(el.attrs[key]);
      if (pt !== undefined) el.attrs[key] = String(Math.round(pt * perPt));
    }
    for (const item of el.children) walk(item);
  };
  walk(root);
}
