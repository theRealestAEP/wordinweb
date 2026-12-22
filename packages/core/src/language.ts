/**
 * Word names a language (w:lang, w:themeFontLang) by a BCP 47 tag such as "ar-SA", by "x-none" for
 * no language, or by its Windows language id in four hex digits ("0401"), which ST_Lang also allows.
 * Other programs write tags with underscores ("ar_SA"). Intl.Locale throws on all but the first.
 */

/**
 * Languages by the primary language of a Windows language id (its low ten bits). Only those Word
 * lays out as complex script are listed: a language picks the bidi theme font and the shaper's
 * language-specific forms, and only complex-script text uses either.
 */
const LANGUAGE_IDS: Record<number, string> = {
  0x01: "ar",
  0x0d: "he",
  0x1e: "th",
  0x20: "ur",
  0x29: "fa",
  0x39: "hi",
  0x3d: "yi",
  0x45: "bn",
  0x46: "pa",
  0x47: "gu",
  0x48: "or",
  0x49: "ta",
  0x4a: "te",
  0x4b: "kn",
  0x4c: "ml",
  0x4e: "mr",
  0x5a: "syr",
  0x63: "ps",
  0x65: "dv",
  0x80: "ug",
  0x8c: "prs",
  0x92: "ckb",
};

/** The language a w:lang or w:themeFontLang value names, or undefined when it names none. */
export function readLanguage(value: string | undefined): Intl.Locale | undefined {
  if (!value) return undefined;
  const id = /^[0-9a-f]{4}$/i.test(value) ? LANGUAGE_IDS[parseInt(value, 16) & 0x3ff] : undefined;
  try {
    return new Intl.Locale(id ?? value.replace(/_/g, "-"));
  } catch {
    return undefined;
  }
}
