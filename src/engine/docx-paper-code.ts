/**
 * `w:pgSz/@w:code` שמתאים למידות שלצידו.
 *
 * מ-superdoc 2.30 `sections.setPageSetup` אינו כותב `paperSize`: ב-2.30 הוא נבלע בשקט,
 * ומ-2.31 הוא זורק (engine/page-setup.ts מנסה בלעדיו). המידות נכתבות, אבל הקוד נשאר של
 * הגודל הקודם — נמדד: Letter עם `w:code="9"` (A4) אחרי מעבר מ-A4. Word מעביר את הקוד
 * לדיאלוג ההדפסה, וקוד שסותר את המידות בוחר בו נייר שגוי. דווח ב-#4139.
 *
 * התיקון כאן: מקטע שמידותיו (לאורך או לרוחב) הן בדיוק של גודל מהטבלה, והקוד שלו שונה
 * מהקוד של הגודל הזה — מקבל את הקוד הנכון. מידות שאינן בטבלה (גודל מותאם) נשארות כמו
 * שהן, עם הקוד שלהן: אין לנו דרך לדעת מה הוא צריך להיות. ב-2.23 המנוע כתב את הקוד בעצמו,
 * ולכן שם המעבר הזה אינו משנה דבר.
 */
import { PAPER_SIZES } from './paper-sizes';

const PG_SZ = /<w:pgSz\b[^>]*\/>/g;

function attr(tag: string, name: string): string | undefined {
  return new RegExp(`\\bw:${name}="([^"]*)"`).exec(tag)?.[1];
}

function codeFor(width: number, height: number): string | undefined {
  return PAPER_SIZES.find(
    (size) =>
      (size.widthTwips === width && size.heightTwips === height) ||
      (size.widthTwips === height && size.heightTwips === width),
  )?.code;
}

/** המסמך עם קודי נייר מתוקנים, או `null` כשאין מה לשנות. */
export function alignPaperCodes(xml: string): string | null {
  let changed = false;
  const next = xml.replace(PG_SZ, (tag) => {
    const code = attr(tag, 'code');
    if (code === undefined) return tag;
    const expected = codeFor(Number(attr(tag, 'w')), Number(attr(tag, 'h')));
    if (expected === undefined || expected === code) return tag;
    changed = true;
    return tag.replace(/\bw:code="[^"]*"/, `w:code="${expected}"`);
  });
  return changed ? next : null;
}
