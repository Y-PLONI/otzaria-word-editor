/**
 * לחיצה על קישור `otzaria://` בתוך העורך.
 *
 * ## למה `hyperlinks.onActivate` לבדו אינו מספיק
 *
 * ה-handler ב-`otzaria-link-activation.ts` מחווט נכון ל-`new SuperDoc(...)`,
 * אבל הוא **לעולם אינו נקרא** על קישורי אוצריא. נמדד על 2.15.0, ב-dist הארוז
 * ובדפדפן אמיתי: ה-DomPainter מריץ כל `href` דרך סניטציה מול רשימת סכימות
 * קבועה (`http`, `https`, `mailto`, `tel`, `sms`), ומה שנפסל אינו מצויר
 * כקישור בכלל. שני הצדדים של ההבדל נמדדו זה מול זה באותו מסמך:
 *
 * ```
 * https://example.com/x → <a class="superdoc-text-run superdoc-link"
 *                            data-link-rid="rId7" href="…" target="_blank"
 *                            role="link">          cursor: pointer
 * otzaria://open/book/42 → <span class="superdoc-text-run"
 *                            data-link-rid="rId7" data-link-blocked="true"
 *                            role="text"
 *                            aria-label="Invalid link - not clickable">
 *                                                  cursor: text
 * ```
 *
 * לחיצה על ה-`<span>` — רגילה או עם Ctrl — הפיקה **אפס** קריאות למאחז. אין
 * `<a>`, אין ניווט, ואין גם הודעת שגיאה: מבחינת המנוע לא נלחץ שום קישור.
 *
 * ## הגשר
 *
 * מה שכן נמצא על ה-`<span>` הוא `data-link-rid` — מזהה ה-Relationship של
 * אותו קישור. עד 2.23 `hyperlinks.list()` החזיר אותו לצד `externalTarget`.
 * ב-2.37 נשארו רק `items[]`: כתובת הבלוק, טווח הטקסט והיעד. לכן מצלמים את
 * טווח הריצה שנלחצה ומתאימים אותו לכתובת הציבורית, בלי לנחש לפי טקסט הקישור
 * או לפי הסמן שיכול לזוז בזמן הקריאה. הצורה הישנה נשארת נתמכת.
 *
 * ## המחווה: לחיצה רגילה, לא Ctrl בלבד
 *
 * זו אינה העדפה אלא התאמה למה שהמנוע עצמו עושה. נמדד על קישור `https` באותו
 * עורך: **לחיצה רגילה** מפעילה אותו (ה-`<a>` נלחץ), והסמן נקבע במקום הלחיצה
 * באותה פעולה. קישור אוצריא מתנהג עכשיו כמוהו — ומכיוון שאיננו קוראים
 * ל-`preventDefault`, המנוע ממשיך להציב את הסמן בדיוק כמו בכל לחיצה אחרת.
 * Ctrl+לחיצה עוברת באותו מסלול, כי היא אותו אירוע `click`.
 *
 * ## למה `<a>` מדולג
 *
 * אם הסכימה תעבור אי-פעם במעלה הזרם, הקישור ייצבע כ-`<a>` ו-`onActivate`
 * יתחיל להיקרא. הדילוג על `<a>` כאן הוא מה שמונע פתיחה כפולה באותו יום.
 */
import { parseOtzariaLink, type OtzariaLinkTarget } from './otzaria-link';
import type { MaybePromise } from './document-api';
import { blockIdOf, blockStart, carrierPmStart } from './painted-lines';

export interface LinkClickDoc {
  selection?: {
    current?: () => MaybePromise<{
      selectionTarget?: {
        start?: { kind?: unknown; blockId?: string; story?: unknown };
        end?: { kind?: unknown; blockId?: string; story?: unknown };
        story?: unknown;
      } | null;
    } | null | undefined>;
  };
  hyperlinks?: {
    list?: (input?: Record<string, unknown>) => MaybePromise<unknown>;
  } | null;
}

export interface LinkClickHost {
  activeEditor?: { doc?: LinkClickDoc | null } | null;
}

/** תוצאת הניווט, בצורה ש-`host/otzaria-reader.ts:openOtzariaLink` מחזיר. */
export interface LinkNavigationResult {
  ok: boolean;
  message?: string;
}

export interface LinkClickOptions {
  /** מבצע את הניווט. מוזרק כדי שהבדיקות לא ידרשו גשר. */
  navigate: (target: OtzariaLinkTarget) => MaybePromise<LinkNavigationResult>;
  /** דיווח כשל למשתמש. */
  onStatus?: (message: string, isError: boolean) => void;
}

export interface LinkClickHandle {
  dispose(): void;
}

/** המאפיין שהמנוע מציב על כל ריצה שהיא חלק מקישור, חסום או לא. */
const RID_ATTRIBUTE = 'data-link-rid';

/**
 * ה-`externalTarget` של ה-`rId` המבוקש, מתוך תשובת `hyperlinks.list`.
 *
 * `stories[].hyperlinks[]` ולא `items[]`: רק הראשונה נושאת את ה-`rId`, וזה
 * המפתח היחיד שיש ביד אחרי לחיצה. `rId` ממופה ל-Relationship אחד בדיוק, ולכן
 * ההתאמה הראשונה היא גם היחידה.
 */
function targetOfRid(raw: unknown, rid: string): string | null {
  const stories = (raw as { stories?: unknown } | null)?.stories;
  if (!Array.isArray(stories)) return null;

  for (const story of stories) {
    const links = (story as { hyperlinks?: unknown })?.hyperlinks;
    if (!Array.isArray(links)) continue;
    for (const link of links) {
      const item = link as { rId?: unknown; externalTarget?: unknown };
      if (item?.rId === rid && typeof item.externalTarget === 'string') {
        return item.externalTarget;
      }
    }
  }
  return null;
}

interface PaintedLinkSpan {
  blockId: string;
  start: number;
  end: number;
}

/** Read the clicked run before awaiting the engine. A live caret can already
 * belong to a different link by the time an asynchronous catalog read ends. */
function paintedLinkSpan(container: HTMLElement, run: Element): PaintedLinkSpan | null {
  let fragment: Element | null = run;
  let blockId: string | null = null;
  while (fragment && container.contains(fragment)) {
    blockId = blockIdOf(fragment);
    if (blockId) break;
    fragment = fragment.parentElement;
  }
  if (!blockId) return null;
  const start = carrierPmStart(run) - blockStart(container, blockId);
  const length = run.textContent?.length ?? 0;
  return Number.isInteger(start) && start >= 0 && length > 0
    ? { blockId, start, end: start + length }
    : null;
}

/** 2.37 exposes addresses and hrefs, but no rId or legacy stories envelope.
 * Require containment of the actual painted run: text alone cannot distinguish
 * two identical labels, and an endpoint caret can touch two adjacent links. */
function targetsOfSpan(raw: unknown, span: PaintedLinkSpan): string[] {
  const items = (raw as { items?: unknown } | null)?.items;
  if (!Array.isArray(items)) return [];
  return items.flatMap((item: {
    address?: { anchor?: { start?: { blockId?: string; offset?: number }; end?: { blockId?: string; offset?: number } } };
    properties?: { href?: unknown };
  }) => {
    const start = item?.address?.anchor?.start;
    const end = item?.address?.anchor?.end;
    const href = item?.properties?.href;
    return start?.blockId === span.blockId && end?.blockId === span.blockId &&
      typeof start.offset === 'number' && typeof end.offset === 'number' &&
      start.offset <= span.start && span.end <= end.offset && start.offset < end.offset &&
      typeof href === 'string' ? [href] : [];
  });
}

/** מתקינה את הגשר על ה-container של מסמך יחיד, כמו שאר השכבות החיצוניות. */
export function installOtzariaLinkClicks(
  container: HTMLElement,
  host: LinkClickHost | null | undefined,
  options: LinkClickOptions,
): LinkClickHandle {
  let disposed = false;
  let generation = 0;

  async function activate(rid: string, span: PaintedLinkSpan | null): Promise<void> {
    const mine = generation;
    const doc = host?.activeEditor?.doc;
    const list = doc?.hyperlinks?.list;
    if (typeof list !== 'function') return;

    let href: string | null = null;
    try {
      let story: unknown;
      if (span && doc?.selection?.current) {
        try {
          const target = (await doc.selection.current())?.selectionTarget;
          if (target?.start?.blockId === span.blockId || target?.end?.blockId === span.blockId) {
            story = target.story ?? target.start?.story ?? target.end?.story;
          }
        } catch { /* The body catalog remains usable without a selection read. */ }
      }
      const targets = new Set<string>();
      let offset = 0;
      let revision: string | undefined;
      for (;;) {
        if (disposed || mine !== generation || host?.activeEditor?.doc !== doc) return;
        const raw = await list(span ? {
          within: { kind: 'block', nodeType: 'paragraph', nodeId: span.blockId },
          ...(story ? { in: story } : {}), offset, limit: 100,
        } : undefined);
        if (Array.isArray((raw as { stories?: unknown } | null)?.stories)) {
          href = targetOfRid(raw, rid);
          break;
        }
        if (!span) break;
        const page = raw as { items?: unknown[]; total?: number; evaluatedRevision?: string } | null;
        if (revision !== undefined && page?.evaluatedRevision !== undefined && revision !== page.evaluatedRevision) return;
        revision ??= page?.evaluatedRevision;
        for (const target of targetsOfSpan(raw, span)) targets.add(target);
        const returned = Array.isArray(page?.items) ? page.items.length : 0;
        offset += returned;
        if (returned === 0 || typeof page?.total !== 'number' || offset >= page.total) break;
      }
      if (href === null && targets.size === 1) href = [...targets][0]!;
    } catch (error) {
      console.warn('[otzaria-word] קריאת הקישורים במסמך נכשלה', error);
      return;
    }
    if (disposed || mine !== generation || host?.activeEditor?.doc !== doc) return;

    if (!href) {
      // „לחצתי ולא קרה כלום ולא נאמר לי למה” הוא בדיוק התסמין שהגשר נכתב
      // כדי לסגור; אם הצורה שהמנוע מחזיר תשתנה, שיישאר לפחות עקבות.
      console.warn(`[otzaria-word] לא נמצא יעד לקישור ${rid}`);
      return;
    }

    // כל href שאינו אוצריא נשאר באחריות המנוע — הוא מצייר אותו כ-`<a>` אמיתי.
    const target = parseOtzariaLink(href);
    if (!target) return;

    try {
      const result = await options.navigate(target);
      if (disposed) return;
      if (!result?.ok) {
        options.onStatus?.(result?.message ?? 'פתיחת הקישור נכשלה', true);
      }
    } catch (error) {
      console.warn('[otzaria-word] פתיחת הקישור נכשלה', error);
      options.onStatus?.('פתיחת הקישור נכשלה', true);
    }
  }

  /**
   * מאיפה התחילה הלחיצה. גרירה לסימון טקסט מסתיימת גם היא ב-`click`, ובלי
   * ההבחנה הזאת אי אפשר היה לסמן או לתקן את הטקסט של הקישור בלי לצאת
   * מהמסמך — הסימון היה מנווט לקורא.
   */
  let downAt: { x: number; y: number } | null = null;
  const onMouseDown = (event: MouseEvent): void => {
    generation += 1;
    downAt = event.button === 0 ? { x: event.clientX, y: event.clientY } : null;
  };
  const onInput = (): void => { generation += 1; };

  /** מרחק שמעליו זו גרירה ולא לחיצה. רווח ליד יציבה, לא יותר. */
  const DRAG_SLOP_PX = 4;

  const onClick = (event: MouseEvent): void => {
    if (disposed || event.button !== 0 || event.defaultPrevented) return;
    // לחיצה כפולה היא בחירת מילה, ושלוש — בחירת פסקה. אף אחת אינה „פתח”.
    if (event.detail > 1) return;
    if (downAt && Math.hypot(event.clientX - downAt.x, event.clientY - downAt.y) > DRAG_SLOP_PX) {
      return;
    }

    const from = event.target as Element | null;
    if (!from || typeof from.closest !== 'function') return;
    const el = from.closest(`[${RID_ATTRIBUTE}]`);
    // ‏`<a>` = הסכימה עברה את הסניטציה, והמנוע מפעיל אותו בעצמו.
    if (!el || el.tagName === 'A') return;

    const rid = el.getAttribute(RID_ATTRIBUTE);
    if (rid) void activate(rid, paintedLinkSpan(container, el));
  };

  container.addEventListener('mousedown', onMouseDown);
  container.addEventListener('click', onClick);
  container.addEventListener('keydown', onInput);
  container.addEventListener('input', onInput);

  return {
    dispose() {
      disposed = true;
      generation += 1;
      container.removeEventListener('mousedown', onMouseDown);
      container.removeEventListener('click', onClick);
      container.removeEventListener('keydown', onInput);
      container.removeEventListener('input', onInput);
    },
  };
}
