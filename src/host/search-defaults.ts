/**
 * ברירות המחדל של החיפוש באוצריא, כהגדרות ל-`reader.openSearchTab`.
 *
 * בלי `settings` אוצריא פותחת את הכרטיסייה ב-`PluginOpenSearchTabSettings._defaults`:
 * מצב מתקדם, בלי שום אפשרות מילה — ולא לפי מה שהמשתמש קבע בחיפוש שלו
 * (issue #114). כאן נקראות ההעדפות השמורות (`lib/search/search_defaults.dart`)
 * ומתורגמות לשדות שה-API מקבל, באותן ברירות מחדל כשמפתח חסר.
 *
 * מה שאי אפשר להעביר: בחירה זמנית שעוד לא נשמרה כברירת מחדל, וה„חיפוש החכם” —
 * ל-API אין שדה עבורו, ולכן נפתח המצב הרגיל ששמור מתחתיו.
 */
import { compareAppVersions, hostAppVersion } from './host-capabilities';
import { tryCall } from './otzaria-client';
import type {
  OpenSearchTabSettings,
  SearchMode,
  SearchProximityScope,
  SearchWordMatchMode,
} from '../types/otzaria_plugin';

const MODE = 'key-search-default-mode';
const OPTIONS = 'key-search-default-options';
const EXACT_OPTIONS = 'key-search-default-options-exact';
const DISTANCE = 'key-search-default-distance';
const ANY_ORDER = 'key-search-default-any-order';
const PROXIMITY = 'key-search-default-proximity-scope';
const WORD_MATCH = 'key-search-default-word-match-mode';
const WORD_COUNT = 'key-search-default-word-match-count';

const KEYS = [
  MODE, OPTIONS, EXACT_OPTIONS, DISTANCE, `${DISTANCE}-exact`, `${DISTANCE}-advanced`,
  ANY_ORDER, PROXIMITY, WORD_MATCH, WORD_COUNT,
];

const MODES: readonly SearchMode[] = ['exact', 'advanced', 'fuzzy'];
const SCOPES: readonly SearchProximityScope[] = ['wordDistance', 'sameParagraph', 'sameSection'];
const WORD_MATCHES: readonly SearchWordMatchMode[] = ['all', 'anyWord', 'mostWords', 'atLeast'];

const EXACT_WORD_OPTIONS = new Set([
  'קידומות דקדוקיות', 'סיומות דקדוקיות', 'כתיב מלא/חסר', 'חלק ממילה', 'שגיאות כתיב',
]);
const ADVANCED_WORD_OPTIONS = new Set([
  ...EXACT_WORD_OPTIONS, 'קידומות', 'סיומות', 'קידומות ארמיות', 'סיומות ארמיות',
  'התעלם מגרשיים', 'תרגום ארמי', 'ראשי תיבות', 'ניקוד', 'טעמים',
]);
const MAX_SEARCH_INTEGER = 0xffff_ffff;

function oneOf<T extends string>(allowed: readonly T[], value: unknown, fallback: T): T {
  return allowed.find((item) => item === value) ?? fallback;
}

/** האפשרויות הדלוקות. נשמרות כמחרוזת JSON; ערך פגום הוא „אין אפשרויות”. */
function enabledOptions(raw: unknown, allowed: ReadonlySet<string>): Record<string, boolean> {
  if (typeof raw !== 'string' || raw === '') return {};
  try {
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    return Object.fromEntries(Object.entries(parsed).filter(([key, on]) => allowed.has(key) && on === true));
  } catch {
    return {};
  }
}

/** התרגום עצמו. שדות שאוצריא דוחה במצב הנבחר אינם נשלחים. */
export function toSearchTabSettings(stored: Record<string, unknown>, supportsAnyOrder = true): OpenSearchTabSettings {
  const mode = oneOf(MODES, stored[MODE], 'exact');
  if (mode === 'fuzzy') return { mode };

  const settings: OpenSearchTabSettings = { mode };
  const distance = stored[`${DISTANCE}-${mode}`] ?? stored[DISTANCE];
  if (typeof distance === 'number' && Number.isInteger(distance) && distance > 0 && distance <= MAX_SEARCH_INTEGER) {
    settings.distance = distance;
  }
  const options = mode === 'exact'
    ? enabledOptions(stored[EXACT_OPTIONS], EXACT_WORD_OPTIONS)
    : enabledOptions(stored[OPTIONS], ADVANCED_WORD_OPTIONS);
  if (Object.keys(options).length > 0) settings.options = options;

  let scope: SearchProximityScope = 'wordDistance';
  let wordMatch: SearchWordMatchMode = 'all';
  if (mode === 'advanced') {
    scope = oneOf(SCOPES, stored[PROXIMITY], scope);
    wordMatch = oneOf(WORD_MATCHES, stored[WORD_MATCH], wordMatch);
    settings.proximityScope = scope;
    settings.wordMatchMode = wordMatch;
    if (wordMatch === 'atLeast') {
      const count = stored[WORD_COUNT];
      settings.wordMatchCount =
        typeof count === 'number' && Number.isInteger(count) && count >= 1 && count <= MAX_SEARCH_INTEGER ? count : 2;
    }
  }
  // „בכל סדר” תקף רק עם מרווח מילים וכל המילים. בלי שמירה הוא דלוק בחיפוש בספרייה.
  if (supportsAnyOrder && scope === 'wordDistance' && wordMatch === 'all') {
    settings.anyOrder = stored[ANY_ORDER] !== false;
  }
  return settings;
}

/** `undefined` — ההעדפות לא נקראו (למשל בלי `settings.read`), והחיפוש נפתח כמו קודם. */
export async function readSearchDefaults(): Promise<OpenSearchTabSettings | undefined> {
  const stored = await tryCall<unknown>('settings.getMany', { keys: KEYS });
  if (!stored || typeof stored !== 'object' || Array.isArray(stored)) return undefined;
  // מאחזים ישנים עשויים להשיב מפה ריקה מפני שמפתחות החיפוש אינם קריאים.
  if (!KEYS.some((key) => Object.prototype.hasOwnProperty.call(stored, key))) return undefined;
  const version = hostAppVersion();
  return toSearchTabSettings(
    stored as Record<string, unknown>,
    version === null || compareAppVersions(version, '0.9.98.1') >= 0,
  );
}
