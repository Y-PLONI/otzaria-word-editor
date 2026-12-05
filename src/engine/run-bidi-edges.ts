/**
 * רווח בקצה של ריצה לטינית בשורה עברית — מצויר בצד הלא נכון (superdoc 2.33).
 *
 * ## מה נמדד
 *
 * הצייר של 2.33 (`ts-line`, flex) מצייר כל ריצת עיצוב כבלוק נפרד, והבלוק
 * יורש את `dir` של השורה. את סדר הבלוקים המנוע מחשב בעצמו, ונכון — אבל
 * **בתוך** בלוק, תו ניטרלי בקצה (רווח, פיסוק) נפתר לפי כיוון הבלוק ולא לפי
 * השכנים שלו בפסקה. נמדד בכלי המדידה הנקי (superdoc-measurements,
 * `issues/rtl-latin-run-boundary-space`): פסקת bidi, "alfa beta gama",
 * הדגשת alfa — התווים המצוירים, ממוינים לפי x, הם `"alfabeta gama "`
 * ב-2.33.0 וב-2.34.0-next.7. הרווח שבין שתי המילים קפץ לקצה השורה.
 *
 * זה גם מה שהפיל את החצים: `rtl-caret.ts` הולך לפי התווים המצוירים, ו-Shift+→
 * מ-3 נחת על 6 (‏`home-font-qa`, `rtl-selection-regressions-qa`).
 *
 * ## הכלל
 *
 * לפי UAX #9 (‏N1): ניטרלי בין שני תווים חזקים מאותו כיוון מקבל את הכיוון
 * הזה. ריצה שכל התווים החזקים שבה הפוכים לכיוון השורה (לטינית בשורה עברית),
 * וקצה ניטרלי שלה צמוד לתו חזק באותו כיוון בריצה השכנה — הקצה הזה שייך
 * לאי הלטיני, ולכן כיוון הבלוק הוא של האי. כשהקצה השני שלה צמוד לטקסט
 * בכיוון השורה (או לתחילת/סוף השורה), הוא שייך לשורה; כיוון הבלוק אינו יכול
 * לרצות את שניהם, והריצה נשארת כמו שהמנוע צייר אותה.
 *
 * ריצה שיש בה גם תו חזק בכיוון השורה אינה נוגעים בה: שינוי כיוון הבלוק היה
 * הופך את הסדר הפנימי שלה. ספרות אינן נחשבות כאן חזקות.
 *
 * ## מה נוגעים בו
 *
 * רק תכונה (`data-owe-bidi-edge`) על הבלוק, ו-CSS שמתרגם אותה ל-`direction`.
 * רוחב הבלוק ומיקומו נשארים של המנוע; משתנה רק הצד שבו הרווח מצויר בתוכו.
 */

import { carrierPmStart } from './painted-lines';

export const BIDI_EDGE_ATTR = 'data-owe-bidi-edge';

const LINE_SELECTOR = '.superdoc-line';
const RUN_SELECTOR = '.superdoc-text-run';

type Strong = 'L' | 'R';

const RTL_LETTER = /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}]/u;
const LETTER = /\p{L}/u;

function strongOf(ch: string): Strong | null {
  if (!LETTER.test(ch)) return null;
  return RTL_LETTER.test(ch) ? 'R' : 'L';
}

interface RunShape {
  first: Strong | null;
  last: Strong | null;
  hasL: boolean;
  hasR: boolean;
  leading: boolean;
  trailing: boolean;
}

function shapeOf(text: string): RunShape {
  const chars = Array.from(text);
  let firstIndex = -1;
  let lastIndex = -1;
  let first: Strong | null = null;
  let last: Strong | null = null;
  let hasL = false;
  let hasR = false;
  chars.forEach((ch, index) => {
    const strong = strongOf(ch);
    if (!strong) return;
    if (firstIndex < 0) { firstIndex = index; first = strong; }
    lastIndex = index;
    last = strong;
    if (strong === 'L') hasL = true;
    else hasR = true;
  });
  return {
    first,
    last,
    hasL,
    hasR,
    leading: firstIndex > 0,
    trailing: lastIndex >= 0 && lastIndex < chars.length - 1,
  };
}

/**
 * לכל ריצה בשורה (בסדר לוגי): הכיוון שהבלוק שלה צריך, או `null` כשהכיוון
 * שהמנוע נתן (של השורה) כבר נכון.
 */
export function runEdgeDirections(texts: readonly string[], lineRtl: boolean): ('ltr' | 'rtl' | null)[] {
  const shapes = texts.map(shapeOf);
  const paragraph: Strong = lineRtl ? 'R' : 'L';
  const opposite: Strong = lineRtl ? 'L' : 'R';

  return shapes.map((shape, index) => {
    const own = opposite === 'L' ? shape.hasL : shape.hasR;
    const mixed = paragraph === 'L' ? shape.hasL : shape.hasR;
    if (!own || mixed || (!shape.leading && !shape.trailing)) return null;

    let before: Strong = paragraph;
    for (let i = index - 1; i >= 0; i -= 1) {
      if (shapes[i]!.last) { before = shapes[i]!.last!; break; }
    }
    let after: Strong = paragraph;
    for (let i = index + 1; i < shapes.length; i += 1) {
      if (shapes[i]!.first) { after = shapes[i]!.first!; break; }
    }

    const leadingIsOurs = shape.leading && before === opposite;
    const trailingIsOurs = shape.trailing && after === opposite;
    if (!leadingIsOurs && !trailingIsOurs) return null;
    if (shape.leading && !leadingIsOurs) return null;
    if (shape.trailing && !trailingIsOurs) return null;
    return lineRtl ? 'ltr' : 'rtl';
  });
}

// הקריאה של עיגוני השורה מרוכזת ב-painted-lines.ts (engine-boundaries.test.ts).
const pmStartOf = (el: Element): number => {
  const value = carrierPmStart(el);
  return Number.isFinite(value) ? value : Number.POSITIVE_INFINITY;
};

/** מחשב ומסמן שורה אחת. מחזיר כמה בלוקים סומנו. */
export function fixLineEdges(line: Element): number {
  const dir = line.getAttribute('dir');
  const runs = Array.from(line.querySelectorAll(RUN_SELECTOR))
    .map((el, order) => ({ el, order, pm: pmStartOf(el) }))
    .sort((a, b) => a.pm - b.pm || a.order - b.order)
    .map(({ el }) => el);
  if (dir !== 'rtl' && dir !== 'ltr') {
    for (const run of runs) run.removeAttribute(BIDI_EDGE_ATTR);
    return 0;
  }
  const wanted = runEdgeDirections(runs.map((run) => run.textContent ?? ''), dir === 'rtl');
  let marked = 0;
  runs.forEach((run, index) => {
    const value = wanted[index];
    if (value) {
      marked += 1;
      if (run.getAttribute(BIDI_EDGE_ATTR) !== value) run.setAttribute(BIDI_EDGE_ATTR, value);
    } else if (run.hasAttribute(BIDI_EDGE_ATTR)) {
      run.removeAttribute(BIDI_EDGE_ATTR);
    }
  });
  return marked;
}

export interface RunBidiEdgesHandle {
  dispose(): void;
}

/**
 * עוקב אחרי הציור ומסמן מחדש כל שורה שהשתנתה. התכונה שלנו אינה ב-
 * `attributeFilter`, ולכן הסימון אינו מעיר את המשקיף.
 */
export function installRunBidiEdges(root: HTMLElement): RunBidiEdgesHandle {
  const view = root.ownerDocument.defaultView ?? window;
  if (typeof view.MutationObserver !== 'function') return { dispose() {} };

  const pending = new Set<Element>();
  let frame = 0;
  let disposed = false;

  const collect = (node: Node): void => {
    const el = node.nodeType === 1 ? (node as Element) : node.parentElement;
    if (!el) return;
    const line = el.closest(LINE_SELECTOR);
    if (line) pending.add(line);
    else el.querySelectorAll(LINE_SELECTOR).forEach((found) => pending.add(found));
  };
  const flush = (): void => {
    frame = 0;
    if (disposed) return;
    const lines = [...pending];
    pending.clear();
    for (const line of lines) if (line.isConnected) fixLineEdges(line);
  };
  const schedule = (): void => {
    if (!disposed && pending.size > 0 && frame === 0) frame = view.requestAnimationFrame(flush);
  };

  const observer = new view.MutationObserver((records) => {
    for (const record of records) {
      // מיכל גדול (עמוד) שהשתנה: רק מה שנוסף לו; שינוי בתוך שורה: השורה.
      const target = record.target.nodeType === 1 ? (record.target as Element) : record.target.parentElement;
      const line = target?.closest(LINE_SELECTOR);
      if (line) pending.add(line);
      record.addedNodes.forEach(collect);
    }
    schedule();
  });
  observer.observe(root, { childList: true, characterData: true, subtree: true, attributes: true, attributeFilter: ['dir'] });
  collect(root);
  schedule();

  return {
    dispose() {
      disposed = true;
      observer.disconnect();
      if (frame !== 0) view.cancelAnimationFrame(frame);
      pending.clear();
    },
  };
}
