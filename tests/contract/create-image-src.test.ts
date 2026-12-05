/**
 * השער של `create.image` על `src`, מול התנהגות שנמדדה על המנוע ולא מול הזיכרון.
 *
 * ## למה הבדיקה הזאת קיימת
 *
 * הפקד „תמונות” קרא `imageCmd.run()` בלי payload, כלומר נכשל סגור תמיד. בדרך
 * לתיקון התברר שהחוזה אינו מה שנראה מהטיפוסים: `CreateImageInput.src` מוצהר
 * `string`, ומי שקורא רק את ה-`.d.ts` מסיק שאפשר למסור לו URL. **אי אפשר.**
 *
 * זו אינה החמרה תיאורטית: בורר הקבצים של אוצריא מחזיר `url` של שרת loopback,
 * וזה מה שהיה מתבקש להעביר. אילו המנוע היה מקבל אותו, התמונה הייתה נשמרת
 * במסמך כהפניה לכתובת שהפורט שלה משתנה בכל הפעלה של אוצריא ושאינה קיימת בכלל
 * במכונה של מי שיקבל את המסמך — כלומר אובדן נתונים שקט. העובדה שהמנוע דוחה URL
 * היא מה שהפך את זה לכשל גלוי במקום שקט.
 *
 * ## למה מדידה ולא קריאת הקוד הארוז
 *
 * עד 2.23 השער היה ביטוי רגולרי בקוד הארוז, והבדיקה חילצה אותו משם. מ-2.30
 * המנוע קורא את המקור ומזהה את הסוג לפי התוכן, ואין עוד ליטרל לחלץ. במקומו
 * הטבלה למטה נמדדה על SuperDoc נקי, בלי התוסף:
 * `C:\OTZ\superdoc-measurements\issues\contract-create-image-src`
 * (`node harness/run.mjs issues/contract-create-image-src/scenario.mjs --save`).
 *
 * הבדיקה נועלת את הגרסה: בשדרוג היא נופלת עד שמריצים את התרחיש שוב על הגרסה
 * החדשה ומעדכנים את הטבלה. זה בדיוק הרגע שבו החוזה עלול להשתנות.
 */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { imagePayload, isEmbeddableImageSrc } from '../../src/engine/payloads';

const MEASURED_ON = '2.37.0';

/** מה ש-`create.image` של MEASURED_ON עשה עם כל צורה (נמדד 12.11.2026 על 2.30.0, ושוב 19.11.2026 על 2.33.0, 21.11.2026 על 2.34.0 ו-3.12.2026 על 2.37.0 — זהה). */
const ENGINE_ACCEPTS: Record<string, boolean> = {
  'data:image/png;base64': true,
  'data:image/jpeg;base64': true,
  'data:image/webp;base64': true,
  // "unsupported image type image/jpg" — ב-2.23 זה עוד התקבל.
  'data:image/jpg;base64': false,
  // "image source unreadable"
  'http:': false,
  'https:': false,
  'file:': false,
  'blob:': false,
};

function engineAccepts(src: string): boolean {
  const key = Object.keys(ENGINE_ACCEPTS).find((prefix) => src.startsWith(prefix));
  // צורה שלא נמדדה נחשבת נדחית: אסור שנאשר משהו שלא ראינו עובר.
  return key ? ENGINE_ACCEPTS[key]! && (!key.startsWith('data:') || src.length > key.length + 1) : false;
}

const CANDIDATES = [
  'data:image/png;base64,iVBORw==',
  'data:image/jpeg;base64,/9j/4AA=',
  'data:image/jpg;base64,/9j/4AA=',
  'data:image/webp;base64,UklGRg==',
  'data:image/gif;base64,R0lGOD==',
  'data:image/svg+xml;base64,PHN2Zz4=',
  'data:image/png,abc',
  'data:image/png;base64,',
  'http://127.0.0.1:51763/file/abc',
  'https://example.com/a.png',
  'file:///C:/a.png',
  '',
];

describe('create.image: החוזה שנמדד', () => {
  it(`נמדד על הגרסה המותקנת (${MEASURED_ON}) — בשדרוג: למדוד שוב ולעדכן את הטבלה`, () => {
    const { version } = JSON.parse(readFileSync(join(process.cwd(), 'node_modules/superdoc/package.json'), 'utf8'));
    expect(version).toBe(MEASURED_ON);
  });

  it('כתובת מכל סוג נדחית — זה מה שהופך את הכשל לגלוי', () => {
    for (const src of ['http://127.0.0.1:51763/file/abc', 'https://example.com/a.png', 'file:///C:/a.png']) {
      expect(engineAccepts(src), src).toBe(false);
    }
  });
});

describe('isEmbeddableImageSrc מוכל במה שהמנוע מקבל', () => {
  it('כל src שאנחנו מאשרים — המנוע מקבל', () => {
    // זו הטענה שמונעת את הכשל השקט. אם היא נשברת, המנוע דוחה payload שבנינו.
    const approvedButRejected = CANDIDATES.filter((src) => isEmbeddableImageSrc(src) && !engineAccepts(src));
    expect(approvedButRejected).toEqual([]);
  });

  it('jpg נעצר אצלנו, עם הודעה בעברית, כי המנוע דוחה אותו', () => {
    expect(engineAccepts('data:image/jpg;base64,/9j/4AA=')).toBe(false);
    expect(isEmbeddableImageSrc('data:image/jpg;base64,/9j/4AA=')).toBe(false);
  });

  it('imagePayload אינו מייצר payload שהמנוע ידחה', () => {
    for (const src of CANDIDATES) {
      const payload = imagePayload({ src });
      if (payload) expect(engineAccepts(payload.src), src).toBe(true);
    }
  });
});
