/**
 * „מעבר אל” עמוד (Ctrl+G).
 *
 * הגלילה היא של המנוע — `pageMetrics.scrollToPage` — ולא חישוב שלנו: העמודים
 * וירטואליים, ועמוד רחוק אינו קיים ב-DOM עד שמגיעים אליו.
 */
import { metricsPageCount, type PageMetricsLike } from './page-count';

export interface GoToPageHost {
  activeEditor?: {
    pageMetrics?: (PageMetricsLike & { scrollToPage?: (pageIndex: number) => boolean }) | null;
  } | null;
}

/** מספר העמודים שאפשר לעבור ביניהם, או `null` כשהעימוד טרם מוכן. */
export function goToPageCount(host: unknown): number | null {
  return metricsPageCount((host as GoToPageHost | null | undefined)?.activeEditor?.pageMetrics);
}

/**
 * מספר עמוד מהטקסט שהוקלד. מספר גדול מהמסמך מגיע לעמוד האחרון, כמו ב-Word;
 * `null` = לא מספר עמוד.
 */
export function parsePageNumber(text: string, totalPages: number): number | null {
  const trimmed = text.trim();
  if (totalPages < 1 || !/^\d+$/.test(trimmed)) return null;
  const page = Number(trimmed);
  return page < 1 ? null : Math.min(page, totalPages);
}

/** `page` מבוסס 1. מחזירה `false` כשהמנוע לא קיבל את הבקשה. */
export function goToPage(host: unknown, page: number): boolean {
  if (!Number.isSafeInteger(page) || page < 1) return false;
  try {
    const metrics = (host as GoToPageHost | null | undefined)?.activeEditor?.pageMetrics;
    return metrics?.scrollToPage?.(page - 1) === true;
  } catch {
    return false;
  }
}
