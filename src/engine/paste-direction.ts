/**
 * „שמירה על עיצוב המקור” מ-Word: הכיוון של כל פסקה RTL, והיישור שלה כפי שהוא
 * נקרא בפסקה כזאת.
 *
 * ## מה נשבר (issue #170, Otzaria/otzaria#6551)
 *
 * ה-`parse` של המנוע בונה מה-HTML של Word פסקה עם `paragraphProps.alignment`
 * בלבד. שני דברים הולכים לאיבוד בדרך:
 *
 * 1. **הכיוון.** `dir=RTL` ו-`direction:rtl` אינם מגיעים ל-fragment, ולחוזה של
 *    `paragraphProps` אין בכלל שדה כיוון. הפסקה המודבקת יורשת את הכיוון של
 *    היעד: במסמך Word שה-Normal שלו LTR — היא LTR.
 * 2. **משמעות היישור.** `alignment` הוא ה-`text-align` הפיזי של ה-CSS, והמנוע
 *    כותב אותו מילולית: `right` → `w:jc="right"`. בפסקת `w:bidi` זה **סוף**
 *    השורה, כלומר שמאל (ר' `JC_FOR_ALIGNMENT` ב-docx-style-edit.ts). במסמך
 *    עברי הפסקה נשארת RTL, אבל נצמדת לשמאל.
 *
 * ## מה נמדד על המנוע (superdoc 2.37, ה-dist הארוז)
 *
 * הכיוון נכנס דרך `pPrXml` — `<w:pPr><w:bidi/></w:pPr>` — והמנוע מחיל אותו
 * **רק** על בלוק `complete: true`; בלעדיו הוא נזרק בשקט. `paragraphProps` של
 * אותו בלוק עדיין מוחלים מעליו (ריווח, כניסות, יישור), ולכן היישור עובר שם
 * כערך הלוגי: `right` של פסקת RTL הוא `left`, ולהפך.
 *
 * `complete` פירושו בחוזה „הבלוק כולל את סימן הפסקה שלו”, וזה מה שנכון כאן:
 * פסקה שאחריה בא בלוק נוסף מסתיימת בסימן פסקה, ו-`parse` מוסיף בלוק ריק בסוף
 * כשה-`text/plain` מסתיים בשורה חדשה — כלומר כשגם הפסקה האחרונה הועתקה שלמה.
 * נמדד שבמבנה הפסקאות זה אינו משנה דבר, עם חריג אחד:
 *
 * - **בלוק ראשון בלי `paragraphProps`** מצטרף לפסקה שבסמן (HTML בלי CSS
 *   לפסקה). `complete` היה הופך אותו לפסקה נפרדת, ולכן הוא נשאר כמו שהוא — עם
 *   הכיוון של הפסקה שהוא מצטרף אליה. ב-HTML של Word זה אינו קורה: ה-MsoNormal
 *   נותן לכל פסקה ריווח, כלומר `paragraphProps`.
 * - פסקה אחרונה שהועתקה **בחלקה** (בלי בלוק ריק אחריה) נכנסת גם היא כשלמה:
 *   בלי זה אין לה כיוון, וזה בדיוק הבאג. המחיר — כשמדביקים אותה באמצע שורה,
 *   הטקסט שאחרי הסמן נשאר בפסקה משלו, עם העיצוב שלו, במקום להצטרף לפסקה
 *   המודבקת ולקבל את העיצוב שלה.
 *
 * ## איך נקבע הכיוון של פסקה
 *
 * מה-HTML עצמו, כמו ש-CSS קובע אותו: `direction` ב-`style` של הפסקה, ואחריו
 * כלל ב-`<style>` שחל עליה (Word שם את `direction:rtl` ב-`p.MsoNormal` של מסמך
 * עברי), ואחריו `dir`, ואם אין — מההורה. בלוק של ה-fragment מקבל כיוון רק
 * מפסקה שהטקסט שלה זהה לשלו, בסדר המסמך; בלוק בלי התאמה — כמו שהוא.
 *
 * פסקה LTR אינה משתנה: מה שהמנוע עושה בה היום נכון לה (`right` של LTR הוא
 * באמת ימין), ותיקון כאן היה שינוי התנהגות לתוכן שאיש לא התלונן עליו.
 */
import type { PasteBlock, PasteFragment, PasteParagraph } from './paste-formatting';

type Direction = 'rtl' | 'ltr';

/** פסקה של ה-HTML: הטקסט שלה, מנורמל להשוואה, והכיוון שחל עליה. */
export interface SourceParagraph {
  text: string;
  direction: Direction | null;
}

/** האלמנטים שה-`parse` הופך לפסקה. מה שמכיל אחד מהם הוא עטיפה, לא פסקה. */
const BLOCK = 'p, h1, h2, h3, h4, h5, h6, li, div, blockquote, pre';

/** ה-`pPrXml` של פסקת RTL. היישור אינו כאן אלא ב-`paragraphProps`, שהמנוע מחיל מעליו. */
const BIDI_PPR = '<w:pPr><w:bidi/></w:pPr>';

/** `text-align` של פסקת RTL, כערך שהמנוע כותב ל-`w:jc`: ימין הוא תחילת השורה. */
const RTL_ALIGNMENT: Readonly<Record<string, string>> = { right: 'left', left: 'right', center: 'center', justify: 'justify' };

/** הצהרת `direction` בתוך גוף של כלל או של `style`. */
function declaredDirection(declarations: string | null): Direction | null {
  const match = declarations?.match(/(?:^|[;{\s])direction\s*:\s*(rtl|ltr)\b/i);
  return match ? (match[1]!.toLowerCase() as Direction) : null;
}

/**
 * הכללים שב-`<style>` שקובעים כיוון. Word עוטף את ה-CSS בהערת HTML ומוסיף
 * `@font-face`/`@page`/`@list`; מה שאינו בורר תקין נופל ב-`matches` ומדולג.
 */
function directionRules(doc: Document): { selector: string; direction: Direction }[] {
  const rules: { selector: string; direction: Direction }[] = [];
  for (const style of Array.from(doc.querySelectorAll('style'))) {
    const css = (style.textContent ?? '').replace(/<!--|-->/g, ' ').replace(/\/\*[\s\S]*?\*\//g, ' ');
    for (const [, selector, body] of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
      const direction = declaredDirection(body!);
      if (direction) rules.push({ selector: selector!.trim(), direction });
    }
  }
  return rules;
}

function matches(element: Element, selector: string): boolean {
  try {
    return element.matches(selector);
  } catch {
    return false;
  }
}

/** הכיוון שנקבע על האלמנט עצמו, לפי סדר הקדימות של CSS. `null` = יורש. */
function ownDirection(element: Element, rules: readonly { selector: string; direction: Direction }[]): Direction | null {
  const inline = declaredDirection(element.getAttribute('style'));
  if (inline) return inline;
  let fromRules: Direction | null = null;
  for (const rule of rules) if (matches(element, rule.selector)) fromRules = rule.direction;
  if (fromRules) return fromRules;
  const dir = element.getAttribute('dir')?.toLowerCase();
  return dir === 'rtl' || dir === 'ltr' ? dir : null;
}

/** בלי רווחים מכל סוג וסימני כיווניות: ה-`parse` מכווץ אותם, וההשוואה היא על הטקסט. */
function normalized(text: string): string {
  return text.replace(/[\s\u200e\u200f\u202a-\u202e\u2066-\u2069]+/g, '');
}

/**
 * הטקסט של פסקה כפי שה-`parse` רואה אותו: בלי סמן הרשימה ש-Word כותב כטקסט
 * (`mso-list:Ignore`), שהמנוע הופך למספור.
 */
function paragraphText(element: Element): string {
  let text = '';
  const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.parentElement?.closest('[style*="mso-list" i]')?.getAttribute('style')?.match(/mso-list\s*:\s*ignore/i)) continue;
    text += node.nodeValue ?? '';
  }
  return normalized(text);
}

/**
 * הפסקאות של ה-HTML בסדר המסמך, עם הכיוון שלהן. פסקאות בתוך טבלה אינן כאן:
 * ה-fragment מחזיק אותן בתוך בלוק הטבלה, ולא ברצף הבלוקים.
 */
export function sourceParagraphs(html: string): SourceParagraph[] {
  if (typeof DOMParser === 'undefined' || !html) return [];
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const rules = directionRules(doc);
  const out: SourceParagraph[] = [];
  for (const element of Array.from(doc.body?.querySelectorAll(BLOCK) ?? [])) {
    if (element.querySelector(BLOCK) || element.closest('table')) continue;
    let direction: Direction | null = null;
    for (let node: Element | null = element; node && !direction; node = node.parentElement) direction = ownDirection(node, rules);
    out.push({ text: paragraphText(element), direction });
  }
  return out;
}

/** האם יש ב-HTML פסקה שכיוונה RTL — כלומר פסקה שה-`parse` יאבד את הכיוון שלה. */
export function carriesRtlParagraphs(html: string): boolean {
  return sourceParagraphs(html).some((paragraph) => paragraph.direction === 'rtl');
}

function blockText(block: PasteParagraph): string {
  return normalized((block.runs ?? []).map((run) => (typeof run.text === 'string' ? run.text : '')).join(''));
}

/** פסקת RTL כפי שהמנוע צריך לקבל אותה: `w:bidi` ויישור לוגי. ההנמקה בראש הקובץ. */
function rtlParagraph(block: PasteParagraph): PasteParagraph {
  const props = block.paragraphProps as { alignment?: string } | undefined;
  const alignment = props?.alignment !== undefined ? RTL_ALIGNMENT[props.alignment] : undefined;
  return {
    ...block,
    ...(props ? { paragraphProps: { ...props, ...(alignment ? { alignment } : {}) } } : {}),
    pPrXml: BIDI_PPR,
    complete: true,
  };
}

/**
 * ה-fragment, עם הכיוון של המקור בכל פסקה שה-HTML שלה RTL. הכלל — בראש הקובץ.
 * בלי פסקת RTL ב-HTML, או בלי התאמה, ה-fragment חוזר כמו שהוא.
 */
export function withSourceDirection<T extends PasteFragment>(fragment: T, html: string): T {
  const sources = sourceParagraphs(html);
  if (!sources.some((paragraph) => paragraph.direction === 'rtl')) return fragment;

  let next = 0;
  let changed = false;
  const blocks = (fragment.blocks ?? []).map((block: PasteBlock, index): PasteBlock => {
    if (block.kind !== 'paragraph' && block.kind !== 'heading') return block;
    const paragraph = block as PasteParagraph;
    const text = blockText(paragraph);
    if (!text) return block;
    const found = sources.findIndex((source, at) => at >= next && source.text === text);
    if (found < 0) return block;
    next = found + 1;
    if (sources[found]!.direction !== 'rtl' || paragraph.pPrXml !== undefined) return block;
    if (index === 0 && paragraph.paragraphProps === undefined) return block;
    changed = true;
    return rtlParagraph(paragraph);
  });
  return changed ? { ...fragment, blocks } : fragment;
}
