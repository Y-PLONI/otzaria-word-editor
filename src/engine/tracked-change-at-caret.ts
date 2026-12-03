/**
 * השינוי במעקב שהסמן עומד עליו, כשהמנוע אינו מזהה אותו.
 *
 * ## למה
 *
 * superdoc 2.37: אחרי הקלדה במצב „מעקב אחר שינויים” הסמן עומד בסוף ההוספה
 * (טווח 5..11, סמן 11), ו-`acceptChange`/`rejectChange` מדווחים
 * `selection-required` גם אחרי המתנה. לחיצה **בתוך** ההוספה כן מדליקה אותם.
 * כלומר „קבל שינוי” נשאר כבוי בדיוק אחרי שהמשתמש הקליד את השינוי — המצב
 * הנפוץ ביותר (שער review-view, 3/3 ריצות).
 *
 * `trackChanges.get` מחזיר את הטווח של השינוי (`target.segments`), ו-
 * `trackChanges.decide` לפי id עובד מכל מקום של הסמן (נמדד על 2.37:
 * scripts/qa/_probe-review.mjs). לכן המודול הזה מוצא את השינוי לפי הטווח,
 * והרצועה מחליטה עליו לפי id. כשהמנוע כן מזהה את השינוי — הפקודה שלו רצה
 * כרגיל, וכאן לא קורה דבר.
 *
 * הסינון לפי `navigationTarget.blockId` לפני `get`: `list` אינו מחזיר טווח,
 * ובמסמך עם הרבה שינויים קריאת `get` לכל אחד בכל תזוזת סמן הייתה יקרה.
 */
import type { MaybePromise } from './document-api';

interface Segment {
  blockId?: string;
  range?: { start?: number; end?: number };
}

interface ChangeSummary {
  id?: string;
  navigationTarget?: { blockId?: string };
}

export interface TrackedChangesDoc {
  selection?: {
    current?: () => MaybePromise<{ selectionTarget?: unknown } | null | undefined>;
  };
  trackChanges?: {
    list?: (input?: Record<string, unknown>) => MaybePromise<{ items?: ChangeSummary[] } | null | undefined>;
    get?: (input: { id: string }) => MaybePromise<{ target?: { segments?: Segment[] } } | null | undefined>;
    decide?: (input: Record<string, unknown>) => MaybePromise<{ success?: boolean; failure?: { message?: string } } | null | undefined>;
  } | null;
}

interface Caret {
  blockId: string;
  offset: number;
}

function collapsedCaret(target: unknown): Caret | null {
  const t = target as { kind?: string; start?: { blockId?: unknown; offset?: unknown }; end?: { blockId?: unknown; offset?: unknown } } | null;
  if (!t || t.kind !== 'selection' || !t.start || !t.end) return null;
  const { start, end } = t;
  if (typeof start.blockId !== 'string' || typeof start.offset !== 'number') return null;
  if (start.blockId !== end.blockId || start.offset !== end.offset) return null;
  return { blockId: start.blockId, offset: start.offset };
}

/** ה-id של השינוי שהסמן נוגע בו (כולל בקצוות שלו), או `null`. */
export async function trackedChangeAtCaret(doc: TrackedChangesDoc | null | undefined): Promise<string | null> {
  const tc = doc?.trackChanges;
  if (!tc?.list || !tc.get || !doc?.selection?.current) return null;
  try {
    const caret = collapsedCaret((await doc.selection.current())?.selectionTarget);
    if (!caret) return null;
    const items = (await tc.list())?.items ?? [];
    for (const item of items) {
      if (typeof item?.id !== 'string') continue;
      const block = item.navigationTarget?.blockId;
      if (block !== undefined && block !== caret.blockId) continue;
      const segments = (await tc.get({ id: item.id }))?.target?.segments ?? [];
      const touches = segments.some(
        (seg) =>
          seg.blockId === caret.blockId &&
          typeof seg.range?.start === 'number' &&
          typeof seg.range?.end === 'number' &&
          caret.offset >= seg.range.start &&
          caret.offset <= seg.range.end,
      );
      if (touches) return item.id;
    }
  } catch {
    return null;
  }
  return null;
}

export type TrackDecision = 'accept' | 'reject';

/** מקבל או דוחה שינוי לפי id. מחזיר הודעת כשל, או `null` בהצלחה. */
export async function decideTrackedChange(
  doc: TrackedChangesDoc | null | undefined,
  id: string,
  decision: TrackDecision,
): Promise<string | null> {
  const decide = doc?.trackChanges?.decide;
  if (typeof decide !== 'function') return 'המנוע אינו תומך בהחלטה על שינוי';
  try {
    const receipt = await decide({ decision, target: { kind: 'id', id } });
    if (receipt?.success === false) return receipt.failure?.message ?? 'ההחלטה על השינוי נכשלה';
    return null;
  } catch (error) {
    return error instanceof Error ? error.message : 'ההחלטה על השינוי נכשלה';
  }
}
