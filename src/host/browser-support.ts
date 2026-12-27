/**
 * האם רכיב הדפדפן שאוצריא מריצה בו את התוסף חדש מספיק למנוע.
 *
 * `AbortSignal.any` קיימת מ-Chromium 116, ובלעדיה פתיחת **כל** מסמך נכשלת
 * בשלב האחרון ב-„projectBodyWindow failed: AbortSignal.any is not a function” —
 * הודעה שהמשתמש אינו יכול לעשות איתה דבר (issue #166). הבדיקה היא על היכולת
 * ולא על מספר הגרסה: ב-WebView שאינו Chromium המספר אחר.
 */

const MIN_CHROMIUM = 116;

export interface BrowserEnvironment {
  /** `AbortSignal.any`, או `undefined` כשהיא חסרה. */
  abortSignalAny: unknown;
  userAgent: string;
}

function currentEnvironment(): BrowserEnvironment {
  return {
    abortSignalAny:
      typeof AbortSignal === 'undefined' ? undefined : (AbortSignal as { any?: unknown }).any,
    userAgent: navigator.userAgent,
  };
}

/** `null` כשהדפדפן מתאים; אחרת מה שהמשתמש צריך לעשות. */
export function outdatedBrowserMessage(env: BrowserEnvironment = currentEnvironment()): string | null {
  if (typeof env.abortSignalAny === 'function') return null;

  const installed = /Chrom(?:e|ium)\/(\d+)/.exec(env.userAgent)?.[1];
  const found = installed ? ` (מותקנת גרסה ${installed})` : '';
  if (/Windows/.test(env.userAgent)) {
    return `נדרש Microsoft Edge WebView2 Runtime בגרסה ${MIN_CHROMIUM} ומעלה${found}. יש לעדכן אותו מאתר Microsoft, לסגור את אוצריא לגמרי ולפתוח אותה מחדש.`;
  }
  if (/Android/.test(env.userAgent)) {
    return `נדרש Android System WebView בגרסה ${MIN_CHROMIUM} ומעלה${found}. יש לעדכן אותו בחנות האפליקציות ולפתוח את אוצריא מחדש.`;
  }
  return `רכיב הדפדפן של המערכת ישן מדי${found}. יש לעדכן את מערכת ההפעלה ולפתוח את אוצריא מחדש.`;
}
