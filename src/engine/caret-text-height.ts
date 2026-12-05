/**
 * הסמן בגובה הטקסט, גם בריווח שורות גדול.
 *
 * ## למה
 *
 * superdoc 2.30 ומעלה (נמדד על 2.37, scripts/qa/_probe-empty-caret.mjs): בפסקה
 * בריווח כפול המנוע נותן לאלמנט הסמן `height` בגובה השורה כולה, בשורה ריקה וגם בשורת טקסט. הסמן נמתח אז על כל הרווח שבין השורות.
 * ב-2.23 הוא היה בגובה הטקסט, וזה מה ששער empty-line-caret בודק („ריווח כפול:
 * גובה הסמן”).
 *
 * ## למה לא CSS לבד
 *
 * ‏`max-height` נמדד: הוא מקצר את הסמן אבל משאיר אותו צמוד לראש השורה, מעל
 * הטקסט (המנוע מעמיד את הטקסט באמצע השורה). גם `em` לא עוזר, כי הגופן של
 * אלמנט הסמן אינו הגופן של השורה (גם בשורה בגופן גדול). צריך למדוד את הטקסט
 * של השורה שהסמן עומד בה.
 *
 * ## איך
 *
 * אחרי כל תזוזת בחירה מודדים את הסמן המצויר ואת מלבני הטקסט של השורה שמתחתיו.
 * כשהסמן גבוה מהטקסט בבירור, נכתב כלל CSS אחד שמקצר אותו ומוריד אותו לגובה
 * הטקסט. הכלל **ממוקד בערכי ה-style שהמנוע נתן לסמן הזה** (`top` ו-`height`),
 * ולכן כלל ישן אינו נוגע בסמן של שורה אחרת עד שהוא מתעדכן. אלמנט הסמן נוצר
 * מחדש בכל הקשה (ראו engine/caret-visibility.ts), וכלל בגיליון חל גם על
 * האלמנט החדש בלי לחכות למדידה.
 *
 * כשהסמן אינו גבוה מהטקסט (ריווח רגיל) אין כלל בכלל.
 */
import { LINE_SELECTOR } from './justify-last-line';
import { CARET_SELECTOR } from './painted-lines';
import { ZOOM_PAGE_CLASS } from './zoom-center';

/** מלבן בקואורדינטות חלון, בחלק שנצרך כאן. */
export interface VerticalSpan {
  top: number;
  bottom: number;
}

export interface CaretTrim {
  /** גובה הסמן, בפיקסלים של ה-style של המנוע (לפני זום). */
  height: number;
  /** כמה להוריד אותו מה-`top` שהמנוע נתן, באותן יחידות. */
  offset: number;
}

/** הפרש קטן מזה אינו „סמן מתוח”, אלא עיגול של המנוע. */
const SLACK_PX = 2;

/**
 * הקיצור שצריך, או `null` כשהסמן כבר בגובה הטקסט.
 *
 * `scale` הוא היחס בין המלבן המצויר ל-`height` שב-style (זום התצוגה). הקלט
 * בקואורדינטות חלון, והפלט ביחידות של ה-style, כי שם הכלל נכתב.
 */
export function caretTrim(caret: VerticalSpan, ink: VerticalSpan | null, scale: number): CaretTrim | null {
  if (!ink || !(scale > 0)) return null;
  const caretHeight = caret.bottom - caret.top;
  const inkHeight = ink.bottom - ink.top;
  if (!(inkHeight > 0) || caretHeight - inkHeight <= SLACK_PX) return null;
  // הטקסט חייב לשבת בתוך הסמן; אחרת זו שורה אחרת ולא „סמן מתוח”.
  if (ink.top < caret.top - SLACK_PX || ink.bottom > caret.bottom + SLACK_PX) return null;
  const round = (n: number) => Math.round(n * 100) / 100;
  return { height: round(inkHeight / scale), offset: round((ink.top - caret.top) / scale) };
}

/**
 * הכלל עצמו. `top` ו-`height` הם הערכים כפי שהם כתובים ב-style של הסמן
 * (`"133px"`), והם שממקדים את הכלל בסמן הזה.
 */
export function caretTrimRule(styleTop: string, styleHeight: string, trim: CaretTrim): string {
  const sel = `${CARET_SELECTOR}[style*="top: ${styleTop};"][style*="height: ${styleHeight};"]`;
  return `${sel}{height:${trim.height}px !important;margin-top:${trim.offset}px !important}`;
}

/** מלבני הטקסט של השורה שבנקודה, מאוחדים לטווח אנכי אחד. */
function inkAt(host: HTMLElement, x: number, y: number): VerticalSpan | null {
  const doc = (host as Node).ownerDocument ?? (host as Document);
  // Hit testing identifies the painted page/line without reading the boxes of
  // every preceding line on every keystroke in a long document.
  const hits = typeof doc.elementsFromPoint === 'function' ? doc.elementsFromPoint(x, y) : [];
  const hit = hits.find((el) => host.contains(el) && el.closest(LINE_SELECTOR));
  const direct = hit?.closest(LINE_SELECTOR);
  const page = hits.find((el) => host.contains(el) && el.closest(`.${ZOOM_PAGE_CLASS}`))?.closest(`.${ZOOM_PAGE_CLASS}`);
  const lines = direct ? [direct] : Array.from((page ?? host).querySelectorAll(LINE_SELECTOR));
  for (const line of lines) {
    const box = line.getBoundingClientRect();
    if (y < box.top || y > box.bottom || x < box.left - 1 || x > box.right + 1) continue;
    let top = Infinity;
    let bottom = -Infinity;
    const range = doc.createRange();
    const walker = doc.createTreeWalker(line, 4 /* NodeFilter.SHOW_TEXT */);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      range.selectNodeContents(node);
      for (const r of Array.from(range.getClientRects())) {
        if (r.height <= 0) continue;
        top = Math.min(top, r.top);
        bottom = Math.max(bottom, r.bottom);
      }
    }
    return top < bottom ? { top, bottom } : null;
  }
  return null;
}

export interface CaretTextHeightUi {
  selection?: { subscribe?: (listener: () => void) => unknown } | null;
}

export interface CaretTextHeightHandle {
  /** מודד עכשיו ומעדכן את הכלל. מוחזר לבדיקות. */
  refresh(): void;
  dispose(): void;
}

let nextScope = 0;

/**
 * מתקין את המדידה על מסמך אחד. המדידה רצה אחרי פריים, ושוב אחרי השהיה קצרה: אלמנט
 * הסמן נוצר מחדש קצת אחרי הקשה (engine/caret-visibility.ts), ושורה ריקה
 * חדשה אחרי Enter עוד לא מצוירת כשהבחירה כבר זזה.
 */
export function installCaretTextHeight(host: HTMLElement | null, ui: CaretTextHeightUi | null | undefined): CaretTextHeightHandle {
  const noop: CaretTextHeightHandle = { refresh() {}, dispose() {} };
  const subscribe = ui?.selection?.subscribe;
  if (!host || typeof subscribe !== 'function') return noop;

  const doc = host.ownerDocument;
  const style = doc.createElement('style');
  style.setAttribute('data-otzaria-caret-text-height', '');
  doc.head.appendChild(style);
  const scope = String(++nextScope);
  host.setAttribute('data-owe-caret-text-height', scope);
  let disposed = false;

  const refresh = (): void => {
    if (disposed) return;
    const caret = Array.from(host.querySelectorAll<HTMLElement>(CARET_SELECTOR)).find(
      (el) => el.getBoundingClientRect().height > 0,
    );
    if (!caret) return;
    const { top: styleTop, height: styleHeight } = caret.style;
    const declared = parseFloat(styleHeight);
    if (!styleTop || !styleHeight || !(declared > 0)) return;
    // מודדים את הסמן כפי שהמנוע צייר אותו: הכלל הקודם יורד לרגע. בלי צביעה
    // באמצע (אותה משימה), כלומר בלי הבהוב.
    style.textContent = '';
    const rect = caret.getBoundingClientRect();
    const scale = rect.height / declared;
    const ink = inkAt(host, rect.left + rect.width / 2, (rect.top + rect.bottom) / 2);
    const trim = caretTrim(rect, ink, scale);
    const next = trim ? `[data-owe-caret-text-height="${scope}"] ${caretTrimRule(styleTop, styleHeight, trim)}` : '';
    style.textContent = next;
  };

  let timer: ReturnType<typeof setTimeout> | null = null;
  let frame: number | null = null;
  const schedule = (): void => {
    if (disposed) return;
    if (frame !== null) cancelAnimationFrame(frame);
    if (timer !== null) clearTimeout(timer);
    frame = requestAnimationFrame(() => {
      frame = null;
      refresh();
    });
    timer = setTimeout(() => {
      timer = null;
      refresh();
    }, 250);
  };

  const result = subscribe.call(ui!.selection, schedule);
  const unsubscribe = typeof result === 'function' ? (result as () => void) : null;

  return {
    refresh,
    dispose() {
      disposed = true;
      if (host.getAttribute('data-owe-caret-text-height') === scope) host.removeAttribute('data-owe-caret-text-height');
      unsubscribe?.();
      if (frame !== null) cancelAnimationFrame(frame);
      if (timer !== null) clearTimeout(timer);
      style.remove();
    },
  };
}
