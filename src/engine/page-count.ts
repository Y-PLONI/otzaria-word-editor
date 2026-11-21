/**
 * מספר העמודים מ-`activeEditor.pageMetrics`.
 *
 * ## למה לא `onPaginationUpdate` לבדו
 *
 * מ-2.30 המנוע אינו פולט עוד `pagination-update`: נמדד על דף נקי ב-2.33.0
 * וב-2.34.0, מנוי אחרי הטעינה, הקלדה ואז הכנסה ששוברת לעמוד שני — אפס
 * אירועים, ושני עמודים ב-DOM (superdoc-measurements/issues/page-count-sources).
 * גם `doc.info().counts.pages` אינו קיים בשתי הגרסאות. שורת המצב הציגה לכן
 * „אין מילים” בלי מספר עמודים בכל מסמך.
 *
 * ‏`pageMetrics.getSnapshot().pages` מחזיר את העמודים שהפריסה בנתה, ו-`subscribe`
 * מודיע כשהם משתנים (נמדד: 1 → 2, הודעה אחת). ה-callback הישן נשאר מחובר,
 * כך שגרסה שתחזיר אותו אינה שוברת דבר: שני המקורות כותבים לאותו מקום.
 */

export interface PageMetricsLike {
  getSnapshot?: () => { pages?: unknown } | null | undefined;
  subscribe?: (listener: () => void) => unknown;
}

export function metricsPageCount(metrics: PageMetricsLike | null | undefined): number | null {
  try {
    const pages = metrics?.getSnapshot?.()?.pages;
    return Array.isArray(pages) && pages.length > 0 ? pages.length : null;
  } catch {
    return null;
  }
}

export function installPageCount(
  editor: { pageMetrics?: PageMetricsLike | null } | null | undefined,
  report: (totalPages: number) => void,
): { dispose(): void } {
  const metrics = editor?.pageMetrics;
  if (!metrics || typeof metrics.getSnapshot !== 'function') return { dispose() {} };

  let last: number | null = null;
  const publish = (): void => {
    const count = metricsPageCount(metrics);
    if (count === null || count === last) return;
    last = count;
    report(count);
  };

  publish();
  let unsubscribe: unknown;
  try {
    unsubscribe = metrics.subscribe?.(publish);
  } catch {
    unsubscribe = undefined;
  }
  return {
    dispose() {
      if (typeof unsubscribe === 'function') (unsubscribe as () => void)();
    },
  };
}
