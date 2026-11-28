// Word-like word counting. Pure: no DOM, no Office.
//
// Rule "w1" (meant to match Word's status bar as closely as an add-in can):
//  - a word is a run of characters between separators;
//  - separators are control characters, the ordinary space and the Unicode spaces
//    that Word treats as breaking; the non-breaking spaces (U+00A0, U+202F) and
//    U+FEFF do NOT split a word;
//  - every Chinese/Japanese character and full-width punctuation mark counts as one.
export const RULE = 'w1';

const WORD_RUN = /[^\x00-\x20\x85\u{1680}\u{2000}-\u{200A}\u{2028}\u{2029}\u{205F}\u{3000}]+/gu;
const HAS_CJK = /[\u{2E80}-\u{9FFF}\u{F900}-\u{FAFF}\u{FF00}-\u{FFEF}]/u;
const CJK_CHAR = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u{3001}-\u{303F}\u{FF01}-\u{FF60}]/gu;

/** @param {string | null | undefined} text @returns {number} */
export function countWords(text) {
  if (!text) return 0;
  let cjk = 0;
  if (HAS_CJK.test(text)) {
    text = text.replace(CJK_CHAR, () => { cjk++; return ' '; });
  }
  const runs = text.match(WORD_RUN);
  return cjk + (runs ? runs.length : 0);
}

/** Same rule, but dashes also split words (shown in "Check my setup" for comparison only). */
export function countWordsDashSplit(text) {
  if (!text) return 0;
  return countWords(text.replace(/[\u{2013}\u{2014}]/gu, " "));
}
