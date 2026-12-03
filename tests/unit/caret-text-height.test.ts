/**
 * superdoc 2.30+: בריווח כפול הסמן בגובה השורה כולה. החישוב מקצר אותו לגובה
 * הטקסט שבשורה, והכלל ממוקד בערכי ה-style של הסמן. המספרים הם מה שנמדד על
 * 2.37 (scripts/qa/_probe-empty-caret.mjs): שורה 36.8px, סמן 37px, טקסט 17px
 * שמתחיל 9px מתחת לראש השורה.
 */
import { describe, expect, it } from 'vitest';
import { caretTrim, caretTrimRule } from '../../src/engine/caret-text-height';

describe('caretTrim', () => {
  it('ריווח כפול: גובה הטקסט, ומוזז אל הטקסט', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 373.8, bottom: 390.8 }, 1)).toEqual({ height: 17, offset: 8.8 });
  });

  it('ריווח רגיל — אין קיצור', () => {
    expect(caretTrim({ top: 420, bottom: 438.4 }, { top: 420, bottom: 437 }, 1)).toBeNull();
  });

  it('זום: הפלט ביחידות ה-style', () => {
    expect(caretTrim({ top: 0, bottom: 74 }, { top: 17.6, bottom: 51.6 }, 2)).toEqual({ height: 17, offset: 8.8 });
  });

  it('טקסט שאינו בתוך הסמן הוא שורה אחרת', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 330, bottom: 347 }, 1)).toBeNull();
  });

  it('בלי טקסט או בלי קנה מידה — לא נוגעים', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, null, 1)).toBeNull();
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 370, bottom: 387 }, 0)).toBeNull();
  });
});

describe('caretTrimRule', () => {
  it('ממוקד בערכי ה-style של הסמן', () => {
    const rule = caretTrimRule('133px', '37px', { height: 17, offset: 8.8 });
    expect(rule).toContain('.sd-v2-local-selection-caret[style*="top: 133px;"][style*="height: 37px;"]');
    expect(rule).toContain('height:17px !important');
    expect(rule).toContain('margin-top:8.8px !important');
  });
});
