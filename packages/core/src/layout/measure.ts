import { FontSpec } from "./types.js";
import { BAKED_FONT_METRICS } from "./font-metrics.js";

export interface FontMetrics {
  /** px above baseline (raw font ascent - anchors CSS glyph boxes). */
  ascent: number;
  /** px below baseline, raw (positive - anchors CSS glyph boxes). */
  descent: number;
  /** Natural single-spaced line height px (what Word calls single spacing). */
  lineHeight: number;
  /** Word's below-baseline share of lineHeight (quantized); use for
   * baseline placement. Falls back to `descent` when absent. */
  lineDescent?: number;
}

export interface TextMeasurer {
  width(text: string, font: FontSpec, letterSpacing?: number): number;
  /** Whether each suffix of this text has nondecreasing prefix widths.
   * Lets emergency wrapping search near the line end without measuring the
   * entire remaining token on every line. */
  isPrefixWidthMonotone?(text: string, font: FontSpec, letterSpacing?: number): boolean;
  metrics(font: FontSpec): FontMetrics;
  /** The browser's own font box (fontBoundingBoxAscent/Descent) for the
   * resolved first face of this font's CSS stack, when the host can know it.
   * Used to anchor paint-routed CJK spans: the DOM renderer centers glyphs
   * by the browser strut, which differs from the engine's calibrated line
   * profile (Hiragino/PingFang) whenever the real Windows face paints. */
  paintBox?(font: FontSpec): { ascent: number; descent: number } | undefined;
  /** Ink extents (actualBoundingBox*) of `text` in the RESOLVED paint face,
   * px above/below the baseline. The radical join needs the √ glyph's real
   * ink — which face paints it (real Cambria Math vs the STIX substitute)
   * changes the extents, so a baked table can't cover both. */
  inkBox?(text: string, font: FontSpec): { ascent: number; descent: number } | undefined;
}

export function fontKey(font: FontSpec): string {
  const paint = font.paintFamily && font.paintFamily !== font.family ? `${font.paintFamily}>` : "";
  return `${font.bold ? "bold " : ""}${font.italic ? "italic " : ""}${font.kerning ? "kern " : ""}${font.lang ? `${font.lang} ` : ""}${font.size}px ${paint}${font.family}`;
}

/**
 * Metric-compatible substitutes for fonts that browsers usually can't see
 * (Office bundles them privately). Carlito/Caladea share Calibri/Cambria's
 * exact glyph advances, so line breaks match Word when the substitute is
 * loaded (the demo ships them via @fontsource).
 */
const METRIC_SUBSTITUTES: Record<string, string> = {
  calibri: "Carlito",
  "calibri light": "Carlito",
  cambria: "Caladea",
  // Math-italic codepoints come from whichever math font the OS ships.
  "cambria math": "STIX Two Math",
  // Office-private humanist sans; macOS ships the metrically-similar
  // original (Word cover-letter/resume templates theme-font it).
  "gill sans mt": "Gill Sans",
  // Best-effort visual stand-ins for other Office-private families (the
  // baked hhea metrics keep line pitch right even when widths differ).
  consolas: "Menlo",
  "segoe ui": "Helvetica Neue",
  // The system UI face tracks Aptos advances much more closely than
  // Helvetica Neue. This keeps narrow Word text boxes on the same line.
  aptos: "system-ui",
  "aptos display": "system-ui",
  "franklin gothic book": "Avenir Next",
  "franklin gothic medium": "Avenir Next Medium",
  "century gothic": "Avenir Next",
  candara: "Optima",
  // Word resolves a bare "Times" ascii family to Times New Roman (the wild2
  // math fixtures docDefault it); prefer TNR's advances so bare-Times runs
  // wrap and paginate like Word rather than the OS "Times" (~subtly different
  // advances) or a sans fallback.
  times: "Times New Roman",
  // The classic Mac faces of Word for the Macintosh documents, as Word on
  // Windows substitutes them.
  "new york": "Times New Roman",
  geneva: "Arial",
  chicago: "Arial",
  monaco: "Courier New",
  corbel: "Gill Sans",
  constantia: "Hoefler Text",
  "lucida sans": "Lucida Grande",
  "lucida sans unicode": "Lucida Grande",
  "book antiqua": "Palatino",
  "bookman old style": "Bookman Old Style",
  "palatino linotype": "Palatino",
  // East Asian: Office ships MS Mincho/Gothic, Meiryo, Yu, SimSun, JhengHei etc.
  // privately; macOS renders CJK with Hiragino / PingFang / Songti. CJK glyphs
  // are full-width (1em) in every one, so widths match regardless of substitute
  // — only the per-family vertical metrics (below) matter for line pitch.
  // (CJK faces are NOT substituted here: pushCJK resolves East Asian
  // CHARACTERS to the macOS faces below directly. A Latin/symbol run merely
  // DECLARING ascii="MS Gothic" must keep the pre-CJK canvas fallback so its
  // line height stays normal — wild-athabasca's header "\u2264" run.)
};

/** The substitutes above whose advances EQUAL the Office face's, so text laid
 * out in one breaks lines exactly where Word does. The rest are visual
 * stand-ins: right line pitch, different widths. */
const METRIC_COMPATIBLE = new Set(["Carlito", "Caladea", "Times New Roman"]);

/** The substitute the CSS stack tries after `family`, metric-compatible or
 * a visual stand-in. */
export function substituteFamily(family: string): string | undefined {
  return METRIC_SUBSTITUTES[family.toLowerCase()];
}

/** The metric-compatible substitute for `family`, if it has one. A loaded
 * one makes the face effectively present for Word parity. */
export function metricCompatibleSubstitute(family: string): string | undefined {
  const substitute = METRIC_SUBSTITUTES[family.toLowerCase()];
  return substitute && METRIC_COMPATIBLE.has(substitute) ? substitute : undefined;
}

/**
 * Per-font vertical metrics, calibrated against Word's own exports
 * (probe-lineheight/probe-lh2: repeated single-font paragraphs at 8-24pt,
 * baseline gaps read from the PDF). Word's single-spaced line advance is
 * (asc+desc+gap)*pt rounded to quarter-points, with the above-baseline part
 * quantized separately - see metrics(). Georgia/Verdana/Cambria's effective
 * totals deviate from their hhea tables in the 4th decimal (the quarter-
 * point rounding exposes it); their desc values are fitted so totals land
 * inside the measured intervals.
 */
const WORD_FONT_METRICS: Record<string, { asc: number; desc: number; gap: number }> = {
  calibri: { asc: 0.952148, desc: 0.268555, gap: 0 },
  "calibri light": { asc: 0.952148, desc: 0.268555, gap: 0 },
  carlito: { asc: 0.952148, desc: 0.268555, gap: 0 },
  cambria: { asc: 0.950195, desc: 0.221305, gap: 0 }, // fitted total 1.1715
  caladea: { asc: 0.950195, desc: 0.221305, gap: 0 },
  arial: { asc: 0.905273, desc: 0.211914, gap: 0.032715 },
  helvetica: { asc: 0.905273, desc: 0.211914, gap: 0.032715 }, // Arial-alike
  "times new roman": { asc: 0.891113, desc: 0.216309, gap: 0.04248 },
  // Bare "Times" (docDefault of the wild2 math fixtures) resolves to Times
  // New Roman in Word; without this it fell through to canvas
  // fontBoundingBox (integer-rounded) and mis-paginated ~27% of runs.
  times: { asc: 0.891113, desc: 0.216309, gap: 0.04248 },
  "courier new": { asc: 0.83252, desc: 0.300293, gap: 0 },
  // Math line metrics follow whichever face actually paints (real Cambria Math
  // from fonts-local, else STIX Two Math): metrics() feature-detects and
  // substitutes CAMBRIA_MATH_REAL/STIX for this entry. Value here is the STIX
  // default for the no-DFonts machine.
  "cambria math": { asc: 0.762, desc: 0.238, gap: 0 },
  georgia: { asc: 0.916992, desc: 0.217678, gap: 0 }, // fitted total 1.13467
  verdana: { asc: 1.005371, desc: 0.209039, gap: 0 }, // fitted total 1.21441
  tahoma: { asc: 1.000488, desc: 0.206543, gap: 0 },
  garamond: { asc: 0.861816, desc: 0.263184, gap: 0 },
  // East Asian: Word's MS Mincho NATURAL line is 1.296em, pinned two ways.
  // probe-docgrid15b (ja 10/11/12/16pt over lines-grid pitches 240..480tw,
  // exported twice, ink-identical) snaps 2 rows at every em-threshold
  // <= 1.25 and 1 row at every threshold >= 1.3125, bracketing the snap
  // natural in (1.25, 1.3125); the natural-pitch contexts measure the same
  // em (probe2-ruby-vertical's 20.5px vertical columns = 1.296 x the 1.0792
  // auto multiplier at 11pt). The old 1.643em here was reverse-engineered
  // from staging-eastasian's 19.5pt/line advance, which is that fixture's
  // GRID pitch (360tw x 1.0792), not a natural - it overstated the raw box
  // (ja 11pt read 24.10px > pitch 24 where Word reads 19.0) and forced the
  // textSnap EA carve-out. Split kept proportional (baseline 1.0756em below
  // the line top). Simplified Chinese isn't covered by MS Mincho, so Word
  // falls back to Microsoft JhengHei whose line box is far taller:
  // 36pt/line (single 33.36pt = 3.033em).
  "hiragino mincho pron": { asc: 1.0756, desc: 0.2204, gap: 0 },
  "hiragino sans": { asc: 1.0756, desc: 0.2204, gap: 0 },
  "pingfang tc": { asc: 2.2700, desc: 0.7627, gap: 0 },
  // Word's glyph-fallback face for symbol characters a symbol-encoded font
  // can't cover (numberingLabel routes literal-Unicode bullets here). Real MS
  // JhengHei hhea: asc 2178, desc 763, lineGap 227 / upem 2048 = 1.5469em -
  // measured 17.0pt bullet lines at 11pt in phase23's Word PDF.
  "microsoft jhenghei": { asc: 1.063477, desc: 0.372559, gap: 0.11084 },
  // Symbol bullets keep Symbol's own line box: hhea asc 2059, desc 450,
  // lineGap 99 / upem 2048 = 1.2734em (14.0pt at 11pt - phase23's sub-bullet
  // lists run 14.0pt/line among 13.5pt Calibri text).
  symbol: { asc: 1.005371, desc: 0.219727, gap: 0.04834 },
  // A Symbol bullet LABEL (the engine's metrics face) sizes its line without
  // the lineGap: Word runs an 11pt bullet at 13.5pt among 11pt Times New
  // Roman (wild-termsheet-behinddoc) and a 10pt one at 12.25pt, both
  // asc + desc; with the gap they would be 14.0pt and 12.75pt.
  symbolmt: { asc: 1.005371, desc: 0.219727, gap: 0 },
  "pingfang sc": { asc: 2.2700, desc: 0.7627, gap: 0 },
  "songti sc": { asc: 2.2700, desc: 0.7627, gap: 0 },
  "heiti sc": { asc: 2.2700, desc: 0.7627, gap: 0 },
  // Indic (probe3-indic: Word substitutes a Nirmala UI run per script to its
  // DFonts and paints these faces). Line pitch measured from the Word PDF at
  // 11pt (szCs 22): Mangal Devanagari lines advance 20.0pt/line (1.8182em,
  // taller than Mangal's own 1.68em hhea — Word adds leading for the matra
  // clearance); Latha Tamil lines advance 15.0pt/line (1.3636em, = Latha's
  // OS/2 usWinAscent+Descent). asc/desc split by the face's hhea ratio for
  // within-line baseline placement.
  // RAW single-spacing height (the engine applies the paragraph line
  // multiple on top): Word paints Mangal 20.0pt/line at 11pt under the
  // docDefaults 259/240 multiple -> raw 18.53pt = 1.6849em (probe3-indic
  // baselines 118.80 + n x 20.00; first attempt baked the multiple into the
  // profile and over-pitched every line by 1.08x).
  mangal: { asc: 1.2450, desc: 0.4399, gap: 0 },
  latha: { asc: 0.9266, desc: 0.3369, gap: 0 },
  // Word substitutes Lao text to DokChampa. Its hhea box is 2850/-1117 at
  // 2048 UPEM; this is also the line profile Word uses in the reference PDF.
  "noto sans lao looped": { asc: 1.391602, desc: 0.545410, gap: 0 },
};

/** Quarter-point in px (0.25pt at 96dpi). */
const QUARTER_PT_PX = 1 / 3;

export function quantizeQuarterPt(px: number): number {
  return Math.round(px / QUARTER_PT_PX) * QUARTER_PT_PX;
}

/** The metrics of a family the tables above know, whatever host measures;
 * undefined for any other family. */
export function tabledMetrics(font: FontSpec): FontMetrics | undefined {
  const fam = normalizeFamily(font.family, !!font.bold, !!font.italic).family.toLowerCase();
  const exact = WORD_FONT_METRICS[fam] ?? BAKED_FONT_METRICS[fam];
  if (!exact) return undefined;
  // lineHeight stays RAW here: Word applies the paragraph line-spacing
  // multiple to the raw font height and quantizes the RESULT to
  // quarter-points (msa: Arial 11pt x 1.15 = 14.546 -> 14.5pt, not
  // 12.75 x 1.15). finishLine does that final quantization. The
  // baseline's below-share, though, is quantized at single spacing
  // (cross-font probe gaps sit on quarter-points).
  const totalQ = quantizeQuarterPt((exact.asc + exact.desc + exact.gap) * font.size);
  const aboveQ = quantizeQuarterPt((exact.asc + exact.gap) * font.size);
  return {
    ascent: exact.asc * font.size,
    descent: exact.desc * font.size,
    lineHeight: (exact.asc + exact.desc + exact.gap) * font.size,
    lineDescent: Math.max(0, totalQ - aboveQ),
  };
}

/** Some documents name the styled FACE as the font family — e.g. Word resolves
 * `rFonts w:ascii="Times New Roman Bold"` to Times New Roman's bold face. A
 * browser has no family by that literal name, so it silently falls back to
 * sans-serif (wrong advances — a bold heading then measures ~6% narrow and
 * fails to wrap where Word does: doerfp's boxed SECTION titles). Fold a trailing
 * "Bold"/"Italic"/"Bold Italic" back into the base family + weight/style. */
const FACE_SUFFIX = /\s+(bold italic|italic bold|bold|italic)$/i;
/** LibreOffice writes its Liberation faces with altName Times New Roman /
 * Arial / Courier New, and Word lays them out AND paints them in those
 * (probe3-lo-provenance: Word's PDF embeds TimesNewRomanPSMT and ArialMT and
 * no Liberation face, on a Mac that has them installed). Measured as
 * themselves, a 12pt Liberation Serif line ran ~0.7px short of Word's. */
const WORD_REPLACES: Record<string, string> = {
  "liberation serif": "Times New Roman",
  "liberation sans": "Arial",
  "liberation mono": "Courier New",
};
export function normalizeFamily(
  family: string,
  bold: boolean,
  italic: boolean,
): { family: string; bold: boolean; italic: boolean } {
  if (family === "宋体") family = "SimSun";
  const replaced = (f: string) => WORD_REPLACES[f.toLowerCase()] ?? f;
  const m = FACE_SUFFIX.exec(family);
  if (!m) return { family: replaced(family), bold, italic };
  const suffix = m[1].toLowerCase();
  return {
    family: replaced(family.slice(0, m.index).trim() || family),
    bold: bold || suffix.includes("bold"),
    italic: italic || suffix.includes("italic"),
  };
}

export function cssFont(font: FontSpec): string {
  const n = normalizeFamily(font.family, !!font.bold, !!font.italic);
  const style = n.italic ? "italic " : "";
  const weight = n.bold ? "700 " : "400 ";
  const quote = (f: string) => (/[ "']/.test(f) ? `"${f}"` : f);
  const substitute = METRIC_SUBSTITUTES[n.family.toLowerCase()];
  // paintFamily (CJK real Windows glyphs) is tried first but is metrics-neutral:
  // the family that owns the vertical profile stays in the stack right after it.
  const pref = font.paintFamily && font.paintFamily.toLowerCase() !== n.family.toLowerCase()
    ? [quote(font.paintFamily)]
    : [];
  const stack = [...pref, quote(n.family), ...(substitute ? [quote(substitute)] : []), "sans-serif"].join(", ");
  return `${style}${weight}${font.size}px ${stack}`;
}

/** Horizontal correction for substitutes whose glyph shapes are close but
 * whose advances differ from the Office face. */
export function fontWidthScale(font: FontSpec): number {
  const family = normalizeFamily(font.family, !!font.bold, !!font.italic).family.toLowerCase();
  return family === "aptos" || family === "aptos display" ? 0.935 : 1;
}

let _cambriaMath: boolean | undefined;
/** True when the real "Cambria Math" face is available (dev fonts-local). The
 * math pipeline paints real glyphs whenever present (the CSS stack lists it
 * before STIX); this flag additionally selects the width-additive matrix /
 * delimiter gaps that were originally calibrated against STIX's narrower ink
 * (real Cambria Math carries Word's true, wider advances). False on machines
 * without the font, where the STIX-tuned constants remain correct. */
export function hasCambriaMath(): boolean {
  if (_cambriaMath === undefined) {
    try {
      _cambriaMath =
        typeof document !== "undefined" &&
        !!document.fonts?.check &&
        document.fonts.check('16px "Cambria Math"');
    } catch {
      _cambriaMath = false;
    }
  }
  return _cambriaMath;
}

let _segoeUIEmoji: boolean | undefined;
/** True when the browser can resolve the requested Windows emoji face instead
 * of silently falling through to its platform emoji font. */
export function hasSegoeUIEmoji(): boolean {
  if (_segoeUIEmoji !== undefined) return _segoeUIEmoji;
  try {
    const canvas =
      typeof OffscreenCanvas !== "undefined"
        ? new OffscreenCanvas(1, 1)
        : typeof document !== "undefined"
          ? document.createElement("canvas")
          : null;
    const ctx = canvas?.getContext("2d") as
      | CanvasRenderingContext2D
      | OffscreenCanvasRenderingContext2D
      | null;
    if (!ctx) return (_segoeUIEmoji = false);
    ctx.font = '48px "Segoe UI Emoji", sans-serif';
    const requested = ctx.measureText("☺");
    ctx.font = "48px sans-serif";
    const fallback = ctx.measureText("☺");
    _segoeUIEmoji =
      Math.abs(requested.width - fallback.width) > 0.01 ||
      Math.abs((requested.actualBoundingBoxRight ?? 0) - (fallback.actualBoundingBoxRight ?? 0)) > 0.01 ||
      Math.abs((requested.actualBoundingBoxAscent ?? 0) - (fallback.actualBoundingBoxAscent ?? 0)) > 0.01;
  } catch {
    _segoeUIEmoji = false;
  }
  return _segoeUIEmoji;
}

/** Below-baseline share of the math glyph box, used by the delimiter
 * vertical-stretch anchor in the DOM renderer. The math LINE metric stays the
 * STIX Two Math hhea share (0.238) even when real Cambria Math paints the
 * glyphs: real Cambria Math's own hhea (sum 1.17em) over-inflates the display-
 * equation line box and drifts the body text below it (verified against the
 * parity2-equations Word PDF — the equations line up glyph-for-glyph but each
 * taller line pushed the following paragraphs down cumulatively), whereas the
 * STIX-calibrated share matches Word's line pitch. The real face only changes
 * the painted glyph SHAPES (that is the parity win), not the line geometry. */
export function cambriaMathDescentShare(): number {
  return 0.238;
}

/** Drop least-recently-used entries until the cache fits under `max`. Callers
 * re-insert on a hit, so Map insertion order is recency order. Eviction beats
 * clearing: these caches are re-read in bulk by an incremental relay, which a
 * clear would send back to the canvas for the whole document. */
function evictLru(cache: Map<string, unknown>, max: number): void {
  while (cache.size >= max) {
    const oldest = cache.keys().next();
    if (oldest.done) return;
    cache.delete(oldest.value);
  }
}

/** Widths kept per generation (see CanvasMeasurer.rememberWidth). */
const WIDTH_GENERATION_MAX = 50000;
/** Ink extents are only asked for by math radicals, so this stays small. */
const INK_CACHE_MAX = 4000;
/** Canvas measurements per context, see CanvasMeasurer.setFont. */
const CANVAS_MEASURES = 20000;

function canvasContext(): CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D {
  if (typeof OffscreenCanvas !== "undefined") {
    return new OffscreenCanvas(1, 1).getContext("2d") as OffscreenCanvasRenderingContext2D;
  }
  return document.createElement("canvas").getContext("2d") as CanvasRenderingContext2D;
}

/**
 * Canvas-based measurer for browsers. Word's single line spacing derives from
 * the font's ascent+descent+lineGap; canvas fontBoundingBox* exposes exactly
 * the ascent/descent the OS font stack reports, which is what makes measured
 * pagination line up with Word for the same font.
 */
export class CanvasMeasurer implements TextMeasurer {
  private ctx: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;
  private measures = 0;
  private widthCache = new Map<string, number>();
  /** The previous, full generation of widthCache. */
  private olderWidthCache = new Map<string, number>();
  private metricsCache = new Map<string, FontMetrics>();
  private paintBoxCache = new Map<string, { ascent: number; descent: number } | null>();
  private inkBoxCache = new Map<string, { ascent: number; descent: number } | null>();
  private currentFont = "";

  constructor() {
    this.ctx = canvasContext();
  }

  private setFont(font: FontSpec): void {
    // Chromium keeps a shaped-text cache in each canvas context that grows
    // with every distinct string measured and is freed only with the context
    // (a 400-page document's count pass left 180 MB of it). A fresh context
    // every CANVAS_MEASURES measurements keeps it small; widths do not change.
    if (++this.measures > CANVAS_MEASURES) {
      this.ctx = canvasContext();
      this.currentFont = "";
      this.measures = 0;
    }
    const css = cssFont(font);
    const key = `${css}\0${font.kerning ? "normal" : "none"}`;
    if (key !== this.currentFont) {
      this.ctx.font = css;
      // Word lays text out with nominal advances (verified against Word-mac's
      // own PDF export: per-glyph advances match the font's hmtx exactly).
      // Canvas applies kerning AND ligatures unless told otherwise — "ffi"
      // in "officia" measures ~0.5px narrow while the DOM renderer paints
      // with font-variant-ligatures: none. optimizeSpeed disables shaping.
      (this.ctx as { fontKerning?: string }).fontKerning = font.kerning ? "normal" : "none";
      (this.ctx as { textRendering?: string }).textRendering = "optimizeSpeed";
      this.currentFont = key;
    }
  }

  /** Store a width. A full cache becomes the older generation, and the one
   * before it is dropped. A width read from the older generation is stored
   * again, so recently used widths survive. Long documents overflow this cache
   * constantly, and evicting one entry at a time took a quarter of their
   * layout: a Map skips every deleted entry to find its oldest key. */
  private rememberWidth(key: string, w: number): void {
    if (this.widthCache.size >= WIDTH_GENERATION_MAX) {
      this.olderWidthCache = this.widthCache;
      this.widthCache = new Map();
    }
    this.widthCache.set(key, w);
  }

  width(text: string, font: FontSpec, letterSpacing = 0): number {
    // A soft hyphen (U+00AD, <w:softHyphen/>) measures ZERO by explicit rule.
    // Canvas measureText for U+00AD is host-dependent (some faces carry a
    // real hyphen-width glyph), which would silently embed the host in line
    // breaking. Word gives it no advance anywhere; the line packer adds the
    // hyphen GLYPH itself at a soft break (probe-softhyphen).
    if (text.includes("\u00AD")) text = text.replace(/\u00AD/g, "");
    if (text.length === 0) return 0;
    const key = fontKey(font) + "\0" + text;
    let w = this.widthCache.get(key);
    if (w === undefined) {
      w = this.olderWidthCache.get(key);
      if (w !== undefined) this.rememberWidth(key, w);
    }
    // Measurement accounting for the typing-latency instrument (armed by a
    // host that set __dxwPerf). `chars` is the load-bearing one: line breaking
    // measures CUMULATIVE PREFIXES of a run (see pushLatin), so a paragraph of
    // n characters costs O(n²) characters of measurement, and on a document
    // whose paragraphs are each two-thirds of a page that reached 2.3 MILLION
    // characters per keystroke. Call counts alone hide it completely.
    const stats = (globalThis as {
      __dxwPerf?: { width?: { hit: number; miss: number; chars: number } };
    }).__dxwPerf;
    if (stats) {
      const s = (stats.width ??= { hit: 0, miss: 0, chars: 0 });
      s[w !== undefined ? "hit" : "miss"]++;
      s.chars += text.length;
    }
    if (w === undefined) {
      // Word font sizes are stored in half-points, which become multiples of
      // 2/3px at 96dpi. Canvas loses a small amount of precision at those
      // fractional sizes; measuring at 3x makes every half-point size an
      // integer number of pixels, then scales the nominal advance back down.
      // system-ui uses optical sizing, so its 3x advances do not scale back
      // to the small text Word puts in shapes. Measure Aptos substitutes at
      // the paint size, then apply the calibrated Aptos advance ratio.
      const widthScale = fontWidthScale(font);
      const measureScale = widthScale === 1 ? 3 : 1;
      this.setFont({ ...font, size: font.size * measureScale });
      w = (this.ctx.measureText(text).width / measureScale) * widthScale;
      this.rememberWidth(key, w);
    }
    return w + letterSpacing * text.length;
  }

  /** Browser font box of the resolved first face in the CSS stack. Measured
   * at 3x like width() to avoid fractional-size precision loss. */
  paintBox(font: FontSpec): { ascent: number; descent: number } | undefined {
    const key = "pb " + fontKey(font);
    let m = this.paintBoxCache.get(key);
    if (m === undefined) {
      this.setFont({ ...font, size: font.size * 3 });
      const tm = this.ctx.measureText("\u6c34Mg");
      m =
        tm.fontBoundingBoxAscent !== undefined && tm.fontBoundingBoxDescent !== undefined
          ? { ascent: tm.fontBoundingBoxAscent / 3, descent: tm.fontBoundingBoxDescent / 3 }
          : null;
      this.paintBoxCache.set(key, m);
    }
    return m ?? undefined;
  }

  /** Glyph ink extents at 3x (like width()) from the resolved paint face. */
  inkBox(text: string, font: FontSpec): { ascent: number; descent: number } | undefined {
    const key = "ink " + fontKey(font) + " " + text;
    let m = this.inkBoxCache.get(key);
    if (m !== undefined) {
      this.inkBoxCache.delete(key);
      this.inkBoxCache.set(key, m);
    } else {
      this.setFont({ ...font, size: font.size * 3 });
      const tm = this.ctx.measureText(text);
      m =
        tm.actualBoundingBoxAscent !== undefined && tm.actualBoundingBoxDescent !== undefined
          ? { ascent: tm.actualBoundingBoxAscent / 3, descent: tm.actualBoundingBoxDescent / 3 }
          : null;
      evictLru(this.inkBoxCache, INK_CACHE_MAX);
      this.inkBoxCache.set(key, m);
    }
    return m ?? undefined;
  }

  metrics(font: FontSpec): FontMetrics {
    const key = fontKey(font);
    let m = this.metricsCache.get(key);
    if (m === undefined) {
      m = tabledMetrics(font);
      if (!m) {
        this.setFont(font);
        const tm = this.ctx.measureText("Mg");
        const ascent = tm.fontBoundingBoxAscent ?? font.size * 0.8;
        const descent = tm.fontBoundingBoxDescent ?? font.size * 0.2;
        const lineHeight = Math.max(ascent + descent, font.size * 1.1);
        m = { ascent, descent, lineHeight };
      }
      this.metricsCache.set(key, m);
    }
    return m;
  }
}

/**
 * Deterministic measurer for Node (tests) and SSR: approximates proportional
 * fonts with a per-character width table scaled to font size. Not
 * print-accurate, but stable — layout unit tests assert against it.
 */
export class ApproxMeasurer implements TextMeasurer {
  isPrefixWidthMonotone(_text: string, _font: FontSpec, letterSpacing = 0): boolean {
    return letterSpacing >= 0;
  }

  width(text: string, font: FontSpec, letterSpacing = 0): number {
    // Same explicit soft-hyphen rule as CanvasMeasurer: U+00AD is zero-width.
    if (text.includes("\u00AD")) text = text.replace(/\u00AD/g, "");
    let w = 0;
    for (const ch of text) w += charWidth(ch, font);
    return w * fontWidthScale(font) + letterSpacing * text.length;
  }

  metrics(font: FontSpec): FontMetrics {
    return {
      ascent: font.size * 0.9,
      descent: font.size * 0.25,
      lineHeight: font.size * 1.15,
    };
  }
}

function charWidth(ch: string, font: FontSpec): number {
  const size = font.size;
  const code = ch.codePointAt(0) ?? 32;
  let em: number;
  if (ch === " ") em = 0.25;
  else if ("iIljtf.,;:!|'".includes(ch)) em = 0.28;
  else if ("mwMW".includes(ch)) em = 0.85;
  else if (ch >= "A" && ch <= "Z") em = 0.66;
  else if (ch >= "0" && ch <= "9") em = 0.5;
  else if (code > 0x2e80) em = 1.0; // CJK
  else em = 0.5;
  if (font.bold) em *= 1.05;
  return em * size;
}

/** Pick the right default measurer for the current environment. */
export function createMeasurer(): TextMeasurer {
  const hasCanvas =
    typeof OffscreenCanvas !== "undefined" ||
    (typeof document !== "undefined" && typeof document.createElement === "function");
  return hasCanvas ? new CanvasMeasurer() : new ApproxMeasurer();
}
