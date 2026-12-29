/**
 * „יש במסמך סגנון בשם הזה” — המנגנון הכללי להוספת סגנון בשם (issue #48).
 *
 * `ensureNamedStyle` מקבלת הגדרה ומחזירה את ה-`styleId` שלה במסמך: סגנון שכבר
 * קיים בשם הזה מוחזר **כמות שהוא**, וסגנון חסר נוצר. הקורא אינו יודע איך
 * הסגנון נכתב. היום הכתיבה עוברת ב-`templates.apply` (live-style-edit.ts);
 * כש-`styles.create` יגיע למנוע (superdoc/docx-editor#3975) מחליפים את
 * `applyEdit` של המארח, והצרכנים לא משתנים.
 *
 * ## למה סגנון קיים אינו נדרס
 *
 * ההגדרה כאן היא נקודת פתיחה. מי ששינה את „קושיא” בגלריה, או פתח מסמך שבו
 * היא כבר מעוצבת אחרת, מצפה שהכפתור יחיל את הסגנון **שלו**.
 */
import type { CommandOutcome } from './command-adapter';
import type { MaybePromise } from './document-api';
import { listStyles, type StyleEdit, type StyleFormat, type StyleKind } from './docx-style-edit';

export interface NamedStyleDefinition {
  name: string;
  type: StyleKind;
  /** חסר = סגנון ברירת המחדל של המסמך מאותו סוג; `null` = בלי בסיס. */
  basedOn?: string | null;
  /** הסגנון של הפסקה הבאה. חסר = אותו סגנון. */
  next?: string | null;
  /** כותב `w:bidi` לפסקה ו-`w:rtl` לריצה. */
  rtl?: boolean;
  format: StyleFormat;
}

/** מה שהמנגנון צריך מהמסמך הפתוח. */
export interface NamedStyleHost {
  /** ה-Document API של המסמך, לקריאת הקטלוג. */
  doc: unknown;
  readStyles(): Promise<string | null>;
  applyEdit(edit: StyleEdit, options?: { applyToSelection?: boolean }): Promise<CommandOutcome & { styleId?: string }>;
  /** `false` = המסמך הפעיל הוחלף מאז הלחיצה. */
  isCurrent(): boolean;
}

export type NamedStyleOutcome =
  | { ok: true; styleId: string; created: boolean }
  | Extract<CommandOutcome, { ok: false }>;

interface KnownStyle {
  id: string;
  name: string;
  type: string;
}

interface CatalogDocument {
  styles?: {
    getCatalog?: (input: {
      includePreview: boolean;
      includeUsage: boolean;
      includeHidden: boolean;
      includeLatent: boolean;
    }) => MaybePromise<{ sourceStatus?: { styles?: string }; items?: Partial<KnownStyle>[] } | null | undefined>;
  };
}

/** הסגנונות מהקטלוג החי, או `null` כשאין תשובה מהימנה. */
async function catalogStyles(doc: unknown): Promise<KnownStyle[] | null> {
  const styles = (doc as CatalogDocument | null | undefined)?.styles;
  if (typeof styles?.getCatalog !== 'function') return null;
  try {
    const catalog = await styles.getCatalog({
      includePreview: false,
      includeUsage: false,
      includeHidden: true,
      includeLatent: false,
    });
    if (catalog?.sourceStatus?.styles !== 'present' || !catalog.items) return null;
    return catalog.items.filter(
      (item): item is KnownStyle =>
        typeof item?.id === 'string' && typeof item.name === 'string' && typeof item.type === 'string',
    );
  } catch {
    return null;
  }
}

function findByName(styles: readonly KnownStyle[], name: string): KnownStyle | undefined {
  const key = name.trim().toLowerCase();
  return styles.find((style) => style.name.trim().toLowerCase() === key);
}

/** הקטלוג מדווח `linked` על סגנון פסקה שיש לו סגנון תו מקושר. */
function sameKind(style: KnownStyle, kind: StyleKind): boolean {
  return style.type === kind || (kind === 'paragraph' && style.type === 'linked');
}

/**
 * מבטיחה שהסגנון קיים במסמך.
 *
 * `applyToSelection` חל רק על סגנון **שנוצר**: היצירה וההחלה הן פעולה אחת אצל
 * המארח, ששומר שהבחירה לא זזה ביניהן. על סגנון קיים (`created: false`) הקורא
 * מריץ `linked-style`, כמו הגלריה.
 *
 * הקטלוג נשאל קודם כי הוא זול; הגיליון עצמו דורש ייצוא של המסמך, ולכן הוא רק
 * גיבוי כשהקטלוג אינו עונה.
 */
export async function ensureNamedStyle(
  host: NamedStyleHost,
  definition: NamedStyleDefinition,
  options: { applyToSelection?: boolean } = {},
): Promise<NamedStyleOutcome> {
  const superseded = { ok: false, message: 'המסמך או הבחירה השתנו באמצע הפעולה', reason: 'superseded' } as const;
  const catalog = await catalogStyles(host.doc);
  if (!host.isCurrent()) return superseded;
  const known = catalog ?? listStyles(await host.readStyles());
  if (!host.isCurrent()) return superseded;

  const existing = findByName(known, definition.name);
  if (existing) {
    return sameKind(existing, definition.type)
      ? { ok: true, styleId: existing.id, created: false }
      : { ok: false, message: `השם „${definition.name}” כבר תפוס במסמך על ידי סגנון מסוג אחר`, reason: 'style-kind-mismatch' };
  }

  const outcome = await host.applyEdit(
    {
      kind: 'create',
      name: definition.name,
      type: definition.type,
      basedOn: definition.basedOn,
      next: definition.next ?? null,
      rtl: definition.rtl,
      format: definition.format,
    },
    options,
  );
  if (!outcome.ok) return outcome;
  if (!outcome.styleId) return { ok: false, message: 'מזהה הסגנון אינו זמין', reason: 'style-edit-refused' };
  return { ok: true, styleId: outcome.styleId, created: true };
}
