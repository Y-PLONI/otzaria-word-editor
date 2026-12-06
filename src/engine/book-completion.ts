/**
 * התאמת טקסט מוקלד לטקסט הספר הפתוח בקורא, לצורך "השלמה מהספר".
 *
 * מודול טהור (בלי DOM, בלי RPC): מקבל את טקסט ה-section הנוכחי ואת ההקשר
 * המוקלד סביב הסמן, ומחזיר השלמה או `null`. כל הפונקציות כאן נבדקות ביחידה.
 *
 * ## למה השוואה על טקסט מנורמל, וגזירה על טקסט מקור
 *
 * טקסט הספר מנוקד ומוטעם; מה שהמשתמש מקליד — לרוב לא. השוואה ישירה הייתה
 * כמעט תמיד נכשלת. הפתרון: בונים אינדקס בין הטקסט המנורמל (בלי ניקוד/טעמים)
 * לבין ההיסטים בטקסט המקור (`toOriginal`), מחפשים התאמה במנורמל, וחוזרים
 * למקור כדי לגזור את ההשלמה. ה-`accept` מחליף את המילה החלקית שהמשתמש הקליד
 * בטקסט המקור המלא (עם הניקוד) ולא רק מוסיף אחריה — אחרת שרשור „בר” (בלי
 * ניקוד) + „ֵאשִׁית” (עם ניקוד, מהמקום שההתאמה נמצאה) היה יוצר תערובת שבורה.
 *
 * ## למה השלמה בגבול מילה בלבד ב-`precedingWords`, ו-loop יורד ב-context
 *
 * השוואה נגד מילה בודדת חלקית ("בר") הייתה תואמת עשרות מקומות בפרק. הקשר של
 * עד 3 מילים קודמות מכוון את ההתאמה למקום הנכון; ניסיון בהקשר ארוך ואז קצר
 * (ולא הפוך) מעדיף את ההתאמה המדויקת ביותר שיש.
 */
import { WORD_INNER, WORD_MARK } from './word-selection';

const STRIP_MARKS = new RegExp(WORD_MARK.source, 'g');

/** מסירה ניקוד/טעמים בלבד. אותיות, גרש וגרשיים נשארים — הם חלק מהמילה. */
export function stripDiacritics(text: string): string {
  return text.replace(STRIP_MARKS, '');
}

/** נרמול מילה בודדת מוקלדת: ניקוד (אם הוקלד בכל זאת) והיקפי רווח. */
export function normalizeTypedWord(text: string): string {
  return stripDiacritics(text).trim();
}

/** תווים סמויים: כיווניות, ZWJ/ZWNJ, ו-U+2060 שאוצריא מוסיפה בשמות הקודש. */
const INVISIBLE = /[\u200B-\u200F\u2060\uFEFF\u061C]/g;
const QUOTES: Record<string, string> = {
  '\u05F3': "'", '\u2018': "'", '\u2019': "'",
  '\u05F4': '"', '\u201C': '"', '\u201D': '"',
};
const FINALS: Record<string, string> = { 'ך': 'כ', 'ם': 'מ', 'ן': 'נ', 'ף': 'פ', 'ץ': 'צ' };

/** תו בודד כפי שהוא נמצא במפתח: גרש/גרשיים עבריים ומסולסלים כלטיניים. */
function canonicalChar(ch: string): string {
  return QUOTES[ch] ?? ch;
}

/**
 * מפתח ההשוואה: בלי ניקוד ותווים סמויים, וגרש/גרשיים עבריים כמו הלטיניים —
 * הספר כותב „רש״י”, המקלדת מוציאה „רש"י”. מרכאות בקצוות אינן חלק מהמילה
 * (`"שמע`), אבל גרש סוגר כן („ר'”).
 */
export function matchKey(word: string): string {
  return stripDiacritics(word)
    .replace(INVISIBLE, '')
    .replace(/[\u05F3\u05F4\u2018\u2019\u201C\u201D]/g, canonicalChar)
    .replace(/^['"]+/, '')
    .replace(/"+$/, '');
}

/** כמו `matchKey` לקטע טקסט: בלי ניקוד, מרכאות אחידות ורווח יחיד. */
export function textKey(text: string): string {
  return stripDiacritics(text)
    .replace(INVISIBLE, '')
    .replace(/[\u05F3\u05F4\u2018\u2019\u201C\u201D]/g, canonicalChar)
    .replace(/\s+/g, ' ');
}

/** הטקסט המקורי מתחילת המילה `fromWord` עד תחילת המילה `toWord`. */
export function textBetween(cache: SectionWordCache, fromWord: number, toWord: number): string {
  const from = cache.toOriginal[cache.words[fromWord].start];
  const to = cache.toOriginal[cache.words[toWord].start];
  return cache.sourceText.slice(from, to);
}

/**
 * מפתח סלחני: בלי גרשיים, אותיות סופיות כרגילות, ו„וו”/„יי” כפולות כיחידות
 * („מצווה”/„מצוה”, „ריינו”/„רינו”). בכוונה לא יותר: השמטת ו/י בודדות איחדה
 * מילים שונות ושכיחות („עוד”/„עד”, „שלו”/„של”, „אומר”/„אמר”).
 */
export function looseKey(word: string): string {
  return matchKey(word)
    .replace(/['"]/g, '')
    .replace(/[ךםןףץ]/g, (ch) => FINALS[ch])
    .replace(/וו/g, 'ו')
    .replace(/יי/g, 'י');
}

/**
 * מה שנשאר מ-`text` אחרי האותיות שכבר הוקלדו מתחילתו. ה-ghost מצויר צמוד
 * לסמן, ולכן הצגת המילה המלאה הייתה מכפילה את מה שהוקלד („א” + „אמר” נראה
 * „אאמר”). `null` כש-`text` אינו מתחיל במה שהוקלד.
 */
export function remainderAfterTyped(text: string, typed: string): string | null {
  const letters = matchKey(typed).trim();
  let i = 0;
  const skipMarks = (): void => {
    while (i < text.length && (WORD_MARK.test(text[i]) || /[\u200B-\u200F\u2060\uFEFF\u061C]/.test(text[i]))) i += 1;
  };
  for (const letter of letters) {
    skipMarks();
    if (i >= text.length || canonicalChar(text[i]) !== letter) return null;
    i += 1;
  }
  if (letters !== '') {
    while (i < text.length && WORD_MARK.test(text[i])) i += 1;
  }
  return text.slice(i);
}

/** גבול מילה, כמו ב-word-selection.ts: כל מה ש-WORD_INNER תופס. */
function isWordChar(ch: string | undefined): boolean {
  return ch !== undefined && WORD_INNER.test(ch);
}

/** גבולות המילים בטקסט מנורמל, כהיסטים ]start, end[ בתוך אותו טקסט. */
export interface WordSpan {
  start: number;
  end: number;
}

export interface SectionWordCache {
  sourceText: string;
  normalizedText: string;
  /** `toOriginal[i]` הוא ההיסט במקור של `normalizedText[i]`. */
  toOriginal: number[];
  words: WordSpan[];
}

/**
 * בונה את המטמון: נרמול + מיפוי היסטים + פירוק למילים. פעם אחת ל-section,
 * לא בכל הקשה — ראו book-completion-overlay.ts.
 */
export function buildSectionCache(sourceText: string): SectionWordCache {
  let normalizedText = '';
  const toOriginal: number[] = [];

  for (let i = 0; i < sourceText.length; i += 1) {
    const ch = sourceText[i];
    if (WORD_MARK.test(ch)) continue;
    normalizedText += ch;
    toOriginal.push(i);
  }

  const words: WordSpan[] = [];
  let start = -1;
  for (let i = 0; i <= normalizedText.length; i += 1) {
    const atWordChar = isWordChar(normalizedText[i]);
    if (atWordChar && start === -1) start = i;
    else if (!atWordChar && start !== -1) {
      words.push({ start, end: i });
      start = -1;
    }
  }

  return { sourceText, normalizedText, toOriginal, words };
}

interface WordKeys {
  words: readonly WordSpan[];
  length: number;
  strict: string[];
  loose: string[];
}

const keyCache = new WeakMap<SectionWordCache, WordKeys>();

/**
 * מפתחות ההשוואה של כל מילה, פעם אחת למטמון. עצל ולא ב-`buildSectionCache`:
 * book-completion-window.ts מסיר מילת קצה שנחתכה אחרי הבנייה.
 */
function keysOf(cache: SectionWordCache): WordKeys {
  const known = keyCache.get(cache);
  if (known && known.words === cache.words && known.length === cache.words.length) return known;
  const strict: string[] = [];
  const loose: string[] = [];
  for (const span of cache.words) {
    const word = cache.normalizedText.slice(span.start, span.end);
    strict.push(matchKey(word));
    loose.push(looseKey(word));
  }
  const keys = { words: cache.words, length: cache.words.length, strict, loose };
  keyCache.set(cache, keys);
  return keys;
}

export interface WordSlice {
  /** הטקסט המדויק מהמקור, כולל ניקוד ופיסוק ביניים. */
  text: string;
  /** אינדקס המילה הבאה בתור — ה"המשך" לסבב ההשלמה הבא. */
  nextWordIndex: number;
}

/** גוזרת `count` מילים מהמקור, החל מ-`fromWordIndex`. `null` כשאין עוד. */
export function sliceWords(
  cache: SectionWordCache,
  fromWordIndex: number,
  count: number,
): WordSlice | null {
  if (fromWordIndex < 0 || fromWordIndex >= cache.words.length) return null;

  const lastIndex = Math.min(fromWordIndex + count, cache.words.length) - 1;
  const startNorm = cache.words[fromWordIndex].start;
  const endNorm = cache.words[lastIndex].end;

  const originalStart = cache.toOriginal[startNorm];
  // הקצה הסוגר: ההיסט שאחרי התו המקורי האחרון של המילה. `toOriginal` אינו
  // מוגדר בדיוק ב-`endNorm` (הוא מצביע על תו שאחרי המילה, שעשוי היה תו ניקוד
  // שהוסר) — ולכן לוקחים את התו המקורי האחרון בפועל ומוסיפים 1.
  const originalEnd = cache.toOriginal[endNorm - 1] + 1;

  return {
    text: cache.sourceText.slice(originalStart, originalEnd),
    nextWordIndex: lastIndex + 1,
  };
}

export interface TypedContext {
  /** מילים שהושלמו לפני המילה הנוכחית, מהרחוקה לקרובה. */
  precedingWords: string[];
  /** מה שהוקלד מהמילה הנוכחית. ריק = הסמן בגבול מילה (אחרי רווח/תחילת פסקה). */
  partialWord: string;
}

export interface BookCompletionMatch extends WordSlice {
  /** אינדקס המילה שממנה מתחילה ההשלמה (כדי לדעת מה בדיוק הוחלף). */
  matchedWordIndex: number;
  /**
   * כמה מילות הקשר קודמות נמצאו תואמות בפועל. הקורא משתמש בזה כדי להרחיב את
   * ההחלפה גם עליהן: בספר מנוקד המשתמש הקליד אותן בלי ניקוד, והשארתן כמות
   * שהן הייתה משאירה משפט חצי־מנוקד.
   */
  contextWordsUsed: number;
  /**
   * כמה ממילות ההקשר, מהקרובה לסמן אחורה, תאמו **בדיוק**. רק עליהן מותר
   * למתוח את ההחלפה: מילה שתאמה בכתיב סלחני היא מה שהמשתמש בחר לכתוב.
   */
  exactContextWords: number;
  /**
   * המקור זוהה בוודאות: ההמשך של ההשלמה הקודמת, או מופע יחיד. אחרת ההצעה
   * קוצצה למשותף בין המופעים, ואין להמשיך ממנה ב-Tab הבא מופע שרירותי.
   */
  confident: boolean;
}

/**
 * היכן בספר המשתמש נמצא: המילה שאחרי ההשלמה האחרונה (`anchored`), או תחילת
 * השורה שמוצגת בקורא. מכריע בין מופעים חוזרים של אותו הקשר.
 */
export interface MatchFocus {
  word: number;
  anchored: boolean;
}

export interface MatchOptions {
  /** כמה מילות הקשר קודמות לנסות, מהארוך לקצר. ברירת מחדל 3. */
  maxContextWords?: number;
  /** כמה מילים להציע בכל סבב. ברירת מחדל 5. */
  wordsToShow?: number;
  /** אורך מזערי למילה חלקית שאין לפניה שום הקשר תואם. ברירת מחדל 3. */
  minStandalonePartial?: number;
  /** נקודת המיקוד לכל ספר, באותו סדר כמו `caches`. */
  focus?: readonly (MatchFocus | null | undefined)[];
}

/**
 * האם יש כאן די אות כדי להציע.
 *
 * נמדד: בלי הסף הזה אות בודדת בלי הקשר („ח” אחרי „קנה די”, שלא נמצא בספר)
 * התאימה למילה הראשונה בספר שמתחילה באות הזאת, וההצעה שהוצגה הייתה טקסט
 * אקראי מהעמוד. הקשר תואם הוא האות החזקה, ובלעדיו נדרשות שלוש אותיות.
 */
export function hasEnoughSignal(contextLen: number, partial: string, minStandalone: number): boolean {
  if (contextLen >= 2) return true;
  if (contextLen === 1) return partial.length >= 1;
  return partial.length >= minStandalone;
}

/**
 * מחפשת התאמה בטקסט הספר להקשר המוקלד. `null` פירושו שאין מה להציע —
 * לא מפני שההקלדה שגויה, אלא מפני שהיא לא נמצאת (עדיין) בטקסט הזה.
 */
export function matchAtCursor(
  cache: SectionWordCache,
  context: TypedContext,
  options: MatchOptions = {},
): BookCompletionMatch | null {
  return matchAcrossBooks([cache], context, options)?.match ?? null;
}

export interface MultiBookMatch {
  /** האינדקס ב-`caches` של הספר שבו נמצאה ההתאמה. */
  bookIndex: number;
  match: BookCompletionMatch;
}

/** מועמד בתוך המופע המוביל לאותו אורך הקשר. */
interface Candidate {
  bookIndex: number;
  target: number;
  /** 2 לכל מילה זהה, 1 לכל מילה שתאמה רק בכתיב סלחני. */
  quality: number;
  /** מילות ההקשר הזהות ברצף מהסוף. */
  exactTail: number;
  /** סמוך אחרי ההשלמה האחרונה — המשתמש ממשיך להעתיק מאותו מקום. */
  near: boolean;
  cost: number;
}

/** כמה מילים קדימה מההשלמה האחרונה עדיין נחשבות „אותו מקום”. */
const NEAR_FORWARD = 80;
/** תיקון של מילה-שתיים אחורה הוא עדיין אותו מקום. */
const NEAR_BACKWARD = 2;

function focusCost(target: number, focus: MatchFocus | null | undefined): { cost: number; near: boolean } {
  if (!focus) return { cost: target, near: false };
  const delta = target - focus.word;
  const near = focus.anchored && delta >= -NEAR_BACKWARD && delta <= NEAR_FORWARD;
  // מה שכבר מאחורי המיקום נקרא ככל הנראה קודם; מה שלפניו הוא המשך הטבעי.
  return { cost: delta >= 0 ? delta : -delta * 3, near };
}

function better(a: Candidate, b: Candidate): boolean {
  if (a.quality !== b.quality) return a.quality > b.quality;
  if (a.near !== b.near) return a.near;
  if (a.bookIndex !== b.bookIndex) return a.bookIndex < b.bookIndex;
  return a.cost < b.cost;
}

/** איכות ההתאמה של `query` למפתחות במקום `at`, או -1. */
function wordQuality(keys: WordKeys, index: number, query: string, queryLoose: string): number {
  if (keys.strict[index] === query) return 2;
  if (keys.loose[index] === queryLoose) return 1;
  return -1;
}

/**
 * כמו `matchAtCursor`, על כמה ספרים פתוחים. `caches[0]` הוא הספר שנקרא אחרון.
 *
 * ההקשר הארוך ביותר מנצח בכל הספרים יחד. בתוך אותו אורך: מופע שממשיך את
 * ההשלמה האחרונה, אחר כך התאמה מדויקת (ולא בכתיב סלחני), הספר שנקרא אחרון,
 * והקרוב לנקודת המיקוד. בעבר נבחר המופע **הראשון** בחלון — וחלון נפתח חמש
 * פסקאות לפני מה שמוצג, כלומר בטקסט שכבר הועתק.
 *
 * התאמה בלי שום מילת הקשר נשארת בספר הראשון בלבד: שלוש אותיות תואמות מילה
 * כלשהי כמעט בכל ספר, ובחמישה ספרים פתוחים זה היה בדיוק „אין קשר בין מה שהוא
 * מציע לנכתב” — קטע אקראי מספר שהמשתמש אינו מעתיק ממנו.
 *
 * כשהמקור אינו ודאי (כמה מופעים, ואף אחד אינו ההמשך של ההשלמה הקודמת),
 * מוצגות רק המילים שכל המופעים מסכימים עליהן — ואם הם חלוקים כבר על המילה
 * הבאה, אין הצעה: עדיף לא להציע מאשר לנחש.
 */
export function matchAcrossBooks(
  caches: readonly SectionWordCache[],
  context: TypedContext,
  options: MatchOptions = {},
): MultiBookMatch | null {
  const maxContextWords = options.maxContextWords ?? 3;
  const wordsToShow = options.wordsToShow ?? 5;
  const minStandalone = options.minStandalonePartial ?? 3;

  const queryWords = context.precedingWords
    .map(matchKey)
    .map((word) => word.trim())
    .filter((word) => word !== '')
    .slice(-maxContextWords);
  const queryLoose = queryWords.map(looseKey);
  const partial = matchKey(context.partialWord).trim();
  const allKeys = caches.map(keysOf);

  for (let contextLen = queryWords.length; contextLen >= 0; contextLen -= 1) {
    if (!hasEnoughSignal(contextLen, partial, minStandalone)) continue;
    const offset = queryWords.length - contextLen;
    const books = contextLen === 0 ? Math.min(1, caches.length) : caches.length;

    const candidates: Candidate[] = [];
    let best: Candidate | null = null;
    for (let bookIndex = 0; bookIndex < books; bookIndex += 1) {
      const keys = allKeys[bookIndex];
      const focus = options.focus?.[bookIndex];
      for (let w = 0; w + contextLen < keys.length; w += 1) {
        let quality = 0;
        let exactTail = 0;
        for (let k = 0; k < contextLen; k += 1) {
          const q = wordQuality(keys, w + k, queryWords[offset + k], queryLoose[offset + k]);
          if (q < 0) {
            quality = -1;
            break;
          }
          quality += q;
          exactTail = q === 2 ? exactTail + 1 : 0;
        }
        if (quality < 0) continue;
        const target = w + contextLen;
        if (partial !== '') {
          if (!keys.strict[target].startsWith(partial)) continue;
          quality += 2;
        }
        const candidate: Candidate = { bookIndex, target, quality, exactTail, ...focusCost(target, focus) };
        candidates.push(candidate);
        if (best === null || better(candidate, best)) best = candidate;
      }
    }
    if (best === null) continue;

    const winner = best;
    const rivals = candidates.filter((other) => other !== winner && other.quality === winner.quality);
    const confident = winner.near || rivals.length === 0;
    const count = confident ? wordsToShow : agreedWords(allKeys, winner, rivals, wordsToShow);
    // המופעים חלוקים כבר על המילה הבאה: הקשר קצר יותר רק יגדיל את המחלוקת.
    if (count === 0) return null;
    const slice = sliceWords(caches[winner.bookIndex], winner.target, count);
    if (!slice) continue;
    return {
      bookIndex: winner.bookIndex,
      match: {
        ...slice,
        matchedWordIndex: winner.target,
        contextWordsUsed: contextLen,
        exactContextWords: winner.exactTail,
        confident,
      },
    };
  }
  return null;
}

/** כמה מילים מהמועמד הנבחר זהות בכל המתחרים. 0 = חלוקים על המילה הבאה. */
function agreedWords(
  allKeys: readonly WordKeys[],
  best: Candidate,
  rivals: readonly Candidate[],
  wordsToShow: number,
): number {
  const own = allKeys[best.bookIndex];
  let agreed = wordsToShow;
  for (const other of rivals) {
    const keys = allKeys[other.bookIndex];
    let n = 0;
    while (n < agreed && best.target + n < own.length && other.target + n < keys.length &&
           own.strict[best.target + n] === keys.strict[other.target + n]) {
      n += 1;
    }
    agreed = n;
    if (agreed === 0) break;
  }
  return agreed;
}

/** התאמת שם הספר הנוכחי + מיקום, כשהמשתמש מתחיל להקליד את שם הספר. */
export interface BookTitleMatch {
  /** מה שיש להוסיף/להחליף: שארית השם, ואז המיקום. */
  completionText: string;
}

/** אותיות לפחות בשאילתת שם הספר: אות-שתיים בתחילת כל פסקה אינן כוונה לצטט. */
const MIN_TITLE_QUERY_LETTERS = 3;

/**
 * `currentBook`/`currentRef` הם טקסט רגיל בלי ניקוד ברוב המקרים, ולכן כאן
 * ההשוואה על התווים המקוריים (בלי מיפוי `toOriginal`) — פשוט ומספיק.
 *
 * השאילתה היא המילים האחרונות שהוקלדו (מהארוכה לקצרה), ולא כל השורה: כך
 * „כמבואר משנה ברו” משלים גם באמצע משפט — אבל רק משתי מילים מהשם.
 */
export function matchBookTitle(
  currentBook: string,
  currentRef: string | null,
  context: TypedContext,
): BookTitleMatch | null {
  if (!currentBook) return null;
  const title = matchKey(currentBook).trim();
  const titleLower = title.toLowerCase();
  const titleWords = title.split(/\s+/).length;
  const typed = context.precedingWords.map((word) => matchKey(word).trim()).filter((word) => word !== '');
  const partial = matchKey(context.partialWord).trim();

  for (let k = Math.min(typed.length, titleWords); k >= 0; k -= 1) {
    // באמצע משפט מילה אחת אינה ציטוט: „פירש רש"י ” אינו „רש"י על בראשית”.
    if (k < typed.length && k + (partial === '' ? 0 : 1) < 2) continue;
    const parts = typed.slice(typed.length - k);
    if (partial !== '') parts.push(partial);
    const query = parts.join(' ');
    if (query === '' || (query.match(/\p{L}/gu)?.length ?? 0) < MIN_TITLE_QUERY_LETTERS) continue;
    if (!titleLower.startsWith(query.toLowerCase())) continue;
    // מילה שלמה שהוקלדה צריכה להיגמר בגבול מילה בשם, לא באמצע מילה ממנו.
    if (partial === '' && title.length > query.length && !/\s/.test(title[query.length])) continue;

    const ref = currentRef?.trim();
    const rest = title.slice(query.length);
    // ה-conditional: כש-`rest` ריק (הכותרת כבר הוקלדה במלואה) הרווח שב-
    // `${rest} ${ref}` הוא בדיוק המפריד החסר בין הכותרת שכבר בדף לבין המיקום.
    let completionText = ref ? `${rest} ${ref}` : rest;
    // בלי מילה חלקית מחזירים את תוכן ההמשך; ה-overlay רואה אם הסמן אחרי
    // רווח או פיסוק, ומוסיף את הרווח המפריד רק אם הוא עדיין חסר.
    if (partial === '') completionText = completionText.trimStart();
    if (completionText === '') return null;
    return { completionText };
  }
  return null;
}
