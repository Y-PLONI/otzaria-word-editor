/**
 * מנוע ההתאמה של "השלמה מהספר" (engine/book-completion.ts): פונקציות טהורות,
 * בלי DOM ובלי RPC. הטקסט כאן מנוקד — בדיוק כמו טקסט אמיתי מהספר — וההקשר
 * המוקלד תמיד בלי ניקוד, כמו שמשתמש מקליד בפועל.
 */
import { describe, it, expect } from 'vitest';
import {
  buildSectionCache,
  matchAcrossBooks,
  matchAtCursor,
  matchBookTitle,
  matchKey,
  looseKey,
  remainderAfterTyped,
  sliceWords,
  stripDiacritics,
} from '../../src/engine/book-completion';

const VERSE =
  'בְּרֵאשִׁ֖ית בָּרָ֣א אֱלֹהִ֑ים אֵ֥ת הַשָּׁמַ֖יִם וְאֵ֥ת הָאָֽרֶץ';

describe('buildSectionCache', () => {
  it('מנרמלת ניקוד וטעמים ומפרקת למילים', () => {
    const cache = buildSectionCache(VERSE);
    expect(cache.normalizedText).toBe(stripDiacritics(VERSE));
    expect(cache.words).toHaveLength(7);
  });
});

describe('sliceWords', () => {
  it('גוזרת מהמקור, כולל ניקוד, ומחזירה את המילה הבאה בתור', () => {
    const cache = buildSectionCache(VERSE);
    const slice = sliceWords(cache, 0, 2);
    expect(slice?.text).toBe('בְּרֵאשִׁ֖ית בָּרָ֣א');
    expect(slice?.nextWordIndex).toBe(2);
  });

  it('null כשאין עוד מילים', () => {
    const cache = buildSectionCache(VERSE);
    expect(sliceWords(cache, 7, 5)).toBeNull();
  });
});

describe('matchAtCursor', () => {
  it('משלימה מילה חלקית בלי הקשר, מהתחלת ה-section', () => {
    const cache = buildSectionCache(VERSE);
    const match = matchAtCursor(cache, { precedingWords: [], partialWord: 'בראש' });

    expect(match?.text).toBe('בְּרֵאשִׁ֖ית בָּרָ֣א אֱלֹהִ֑ים אֵ֥ת הַשָּׁמַ֖יִם');
    expect(match?.matchedWordIndex).toBe(0);
    expect(match?.nextWordIndex).toBe(5);
  });

  /**
   * הרעש שנמדד בשטח: „ח” אחרי „קנה די” (שאינו בספר) התאים למילה הראשונה
   * בעמוד שמתחילה ב-ח, וההצעה שהוצגה הייתה טקסט אקראי.
   */
  it('אות בודדת בלי הקשר תואם אינה מספיקה כדי להציע', () => {
    const cache = buildSectionCache(VERSE);
    expect(matchAtCursor(cache, { precedingWords: [], partialWord: 'א' })).toBeNull();
    expect(matchAtCursor(cache, { precedingWords: ['לא', 'בספר'], partialWord: 'א' })).toBeNull();
  });

  it('הקשר אחד שתואם מספיק גם לאות בודדת', () => {
    const cache = buildSectionCache(VERSE);
    const match = matchAtCursor(cache, { precedingWords: ['בראשית'], partialWord: 'ב' });

    expect(match?.matchedWordIndex).toBe(1);
  });

  it('משתמשת בהקשר כדי לאתר את המיקום הנכון באמצע המשפט', () => {
    const cache = buildSectionCache(VERSE);
    const match = matchAtCursor(cache, {
      precedingWords: ['בראשית', 'ברא'],
      partialWord: 'אלה',
    });

    expect(match?.matchedWordIndex).toBe(2);
    expect(match?.text).toBe('אֱלֹהִ֑ים אֵ֥ת הַשָּׁמַ֖יִם וְאֵ֥ת הָאָֽרֶץ');
    expect(match?.nextWordIndex).toBe(7);
  });

  /**
   * `contextWordsUsed` הוא מה שמאפשר ל-overlay להחליף גם את מילות ההקשר
   * שהמשתמש הקליד בלי ניקוד — אחרת רק המילה האחרונה יוצאת מנוקדת.
   */
  it('מדווחת כמה מילות הקשר נוצלו בפועל', () => {
    const cache = buildSectionCache(VERSE);
    const two = matchAtCursor(cache, { precedingWords: ['בראשית', 'ברא'], partialWord: 'אלה' });
    expect(two?.contextWordsUsed).toBe(2);

    const none = matchAtCursor(cache, { precedingWords: [], partialWord: 'בראש' });
    expect(none?.contextWordsUsed).toBe(0);
  });

  it('בגבול מילה (בלי partial) דורשת הקשר מלא ומציעה את מה שנשאר', () => {
    const cache = buildSectionCache(VERSE);
    const match = matchAtCursor(cache, {
      precedingWords: ['בראשית', 'ברא', 'אלהים'],
      partialWord: '',
    });

    expect(match?.matchedWordIndex).toBe(3);
    expect(match?.text).toBe('אֵ֥ת הַשָּׁמַ֖יִם וְאֵ֥ת הָאָֽרֶץ');
  });

  it('null כשההקלדה לא נמצאת בטקסט', () => {
    const cache = buildSectionCache(VERSE);
    expect(matchAtCursor(cache, { precedingWords: ['לא', 'קיים'], partialWord: 'כלל' })).toBeNull();
  });

  it('null בגבול מילה בלי שום הקשר', () => {
    const cache = buildSectionCache(VERSE);
    expect(matchAtCursor(cache, { precedingWords: [], partialWord: '' })).toBeNull();
  });
});

describe('matchAcrossBooks', () => {
  /** הספר שנקרא אחרון — אינו הספר שמעתיקים ממנו. */
  const LAST_READ = buildSectionCache('ויאמר משה אל העם אל תיראו בראתי');
  const COPIED_FROM = buildSectionCache(VERSE);

  it('הקשר תואם בספר אחר גובר על הספר שנקרא אחרון', () => {
    const found = matchAcrossBooks([LAST_READ, COPIED_FROM], {
      precedingWords: ['בראשית'],
      partialWord: 'ב',
    });
    expect(found?.bookIndex).toBe(1);
    expect(found?.match.matchedWordIndex).toBe(1);
  });

  it('ההקשר הארוך מנצח גם כשהספר הראשון תואם בהקשר קצר', () => {
    const first = buildSectionCache('אמר ברא אלהים עולם');
    const found = matchAcrossBooks([first, COPIED_FROM], {
      precedingWords: ['בראשית', 'ברא'],
      partialWord: 'אל',
    });
    expect(found?.bookIndex).toBe(1);
    expect(found?.match.contextWordsUsed).toBe(2);
  });

  it('בשוויון הקשר — הספר שנקרא אחרון', () => {
    const found = matchAcrossBooks([COPIED_FROM, buildSectionCache(VERSE)], {
      precedingWords: ['בראשית'],
      partialWord: 'ב',
    });
    expect(found?.bookIndex).toBe(0);
  });

  /** התסמין שדווח: בהרבה ספרים פתוחים, שלוש אותיות העלו קטע אקראי מספר אחר. */
  it('בלי הקשר תואם מציעה רק מהספר שנקרא אחרון', () => {
    expect(
      matchAcrossBooks([LAST_READ, COPIED_FROM], { precedingWords: ['לא', 'קיים'], partialWord: 'השמ' }),
    ).toBeNull();
    expect(
      matchAcrossBooks([LAST_READ, COPIED_FROM], { precedingWords: [], partialWord: 'ברא' })?.bookIndex,
    ).toBe(0);
  });

  it('null כשאין ספרים', () => {
    expect(matchAcrossBooks([], { precedingWords: [], partialWord: 'ברא' })).toBeNull();
  });
});

describe('matchBookTitle', () => {
  const TITLE = 'משנה ברורה';
  const REF = 'סימן א';

  it('משלימה את שארית השם ואת המיקום', () => {
    const match = matchBookTitle(TITLE, REF, { precedingWords: [], partialWord: 'משנ' });
    expect(match?.completionText).toBe('ה ברורה סימן א');
  });

  /** „ב” בתחילת כל פסקה, כשהספר הוא „בראשית”, הציע את שם הספר. */
  it('פחות משלוש אותיות אינן מספיקות', () => {
    expect(matchBookTitle('בראשית', 'פרק א', { precedingWords: [], partialWord: 'ב' })).toBeNull();
    expect(matchBookTitle(TITLE, REF, { precedingWords: [], partialWord: 'מש' })).toBeNull();
  });

  it('משלימה גם באמצע משפט, לפי המילים האחרונות', () => {
    const match = matchBookTitle(TITLE, REF, { precedingWords: ['כמבואר', 'משנה'], partialWord: 'ברו' });
    expect(match?.completionText).toBe('רה סימן א');
  });

  it('אחרי מילה שלמה ורווח — בלי רווח כפול', () => {
    const match = matchBookTitle(TITLE, REF, { precedingWords: ['משנה'], partialWord: '' });
    expect(match?.completionText).toBe('ברורה סימן א');
  });

  /** „וכן פירש רש"י ” הציע „על בראשית פרק א” באמצע כל משפט. */
  it('באמצע משפט מילה אחת מהשם אינה מספיקה', () => {
    const context = { precedingWords: ['וכן', 'פירש', 'רש"י'], partialWord: '' };
    expect(matchBookTitle('רש"י על בראשית', 'פרק א', context)).toBeNull();
    expect(matchBookTitle('רש"י על בראשית', 'פרק א', { precedingWords: ['רש"י'], partialWord: '' })?.completionText)
      .toBe('על בראשית פרק א');
  });

  it('מילה שלמה שהיא רק תחילת מילה בשם אינה תואמת', () => {
    expect(matchBookTitle('משניות', null, { precedingWords: ['משנ'], partialWord: '' })).toBeNull();
  });

  it('ממשיכה ממילה שנייה חלקית', () => {
    const match = matchBookTitle(TITLE, REF, { precedingWords: ['משנה'], partialWord: 'ברו' });
    expect(match?.completionText).toBe('רה סימן א');
  });

  it('שם מלא מוקלד — מוסיפה רק את המיקום', () => {
    const match = matchBookTitle(TITLE, REF, { precedingWords: ['משנה', 'ברורה'], partialWord: '' });
    expect(match?.completionText).toBe('סימן א');
  });

  it('null כשאין מיקום ושם הספר כבר הושלם', () => {
    const match = matchBookTitle(TITLE, null, { precedingWords: ['משנה', 'ברורה'], partialWord: '' });
    expect(match).toBeNull();
  });

  it('null כשההקלדה לא תואמת את שם הספר', () => {
    expect(matchBookTitle(TITLE, REF, { precedingWords: ['לא'], partialWord: 'קשור' })).toBeNull();
  });
});

describe('נרמול', () => {
  it('גרש וגרשיים עבריים כמו הלטיניים, ובלי תווים סמויים', () => {
    expect(matchKey('רש״י')).toBe(matchKey('רש"י'));
    expect(matchKey('ר׳')).toBe("ר'");
    expect(matchKey('ש-\u2060די')).toBe('ש-די');
  });

  it('וו/יי כפולות, סופיות וגרשיים — אותו מפתח סלחני', () => {
    expect(looseKey('מצווה')).toBe(looseKey('מצוה'));
    expect(looseKey('ריינו')).toBe(looseKey('רינו'));
    expect(looseKey('רש"י')).toBe(looseKey('רשי'));
  });

  /** השמטת ו/י בודדות איחדה מילים שונות, ו-Tab שכתב את מה שהוקלד. */
  it('מילים שונות ושכיחות אינן מתאחדות', () => {
    for (const [a, b] of [['עוד', 'עד'], ['שלו', 'של'], ['אומר', 'אמר'], ['הוא', 'היא'], ['או', 'אי']]) {
      expect(looseKey(a)).not.toBe(looseKey(b));
    }
  });
});

describe('remainderAfterTyped', () => {
  it('מדלגת על האותיות שהוקלדו ועל הניקוד שלהן', () => {
    expect(remainderAfterTyped('אָמַר דְּבָרִים', 'א')).toBe('מַר דְּבָרִים');
    expect(remainderAfterTyped('בְּרֵאשִׁ֖ית', 'בראשית')).toBe('');
    expect(remainderAfterTyped('רש״י כאן', 'רש"י')).toBe(' כאן');
  });

  it('null כשהטקסט אינו מתחיל במה שהוקלד', () => {
    expect(remainderAfterTyped('אָמַר', 'ב')).toBeNull();
  });
});

describe('בחירה בין מופעים חוזרים', () => {
  const REPEATED = buildSectionCache(
    'אמר רבי יוחנן הלכה כבית הלל ועוד דברים רבים כאן אמר רבי יוחנן אין הלכה כבית שמאי',
  );
  const SECOND = 10;

  /** בעבר נבחר המופע הראשון בחלון — שנפתח חמש פסקאות לפני מה שמוצג. */
  it('קרוב לשורה המוצגת בקורא, ולא הראשון בחלון', () => {
    const match = matchAtCursor(
      REPEATED,
      { precedingWords: ['אמר', 'רבי'], partialWord: 'יו' },
      { focus: [{ word: SECOND - 2, anchored: false }] },
    );
    expect(match?.matchedWordIndex).toBe(SECOND + 2);
    // שני המופעים מסכימים על „יוחנן” בלבד, ואין עוגן שמכריע.
    expect(match?.text).toBe('יוחנן');
    expect(match?.confident).toBe(false);
  });

  it('ממשיך מהמקום שממנו המשתמש מעתיק', () => {
    const match = matchAtCursor(
      REPEATED,
      { precedingWords: ['רבי', 'יוחנן'], partialWord: '' },
      { focus: [{ word: SECOND + 1, anchored: true }] },
    );
    expect(match?.text).toBe('אין הלכה כבית שמאי');
  });

  it('בלי עוגן, מופעים שחלוקים על המילה הבאה — אין הצעה', () => {
    expect(matchAtCursor(REPEATED, { precedingWords: ['רבי', 'יוחנן'], partialWord: '' })).toBeNull();
  });

  /** „יוחנן ה” ו„יוחנן א” — מילת הקשר אחת אינה מכריעה; לא מנחשים. */
  it('בהקשר חלש ודו-משמעי מציע רק את המילים המשותפות', () => {
    const cache = buildSectionCache('אמר רבי יוחנן הלכה כבית הלל שם אמר רבי יוחנן הלכה כבית שמאי');
    const match = matchAtCursor(cache, { precedingWords: ['יוחנן'], partialWord: 'ה' });
    expect(match?.text).toBe('הלכה כבית');
  });
});

describe('נוסח שאינו זהה', () => {
  it('גרשיים מהמקלדת תואמים גרשיים עבריים בספר', () => {
    const cache = buildSectionCache('וכתב רש״י כאן שהלכה כמותו');
    const match = matchAtCursor(cache, { precedingWords: ['וכתב', 'רש"י'], partialWord: 'כ' });
    expect(match?.text).toBe('כאן שהלכה כמותו');
  });

  it('וו כפולה במסמך מול יחידה בספר — ואינה נמתחת בהחלפה', () => {
    const cache = buildSectionCache('כל המקיים מצוה אחת מטיבין לו');
    const match = matchAtCursor(cache, { precedingWords: ['כל', 'המקיים', 'מצווה'], partialWord: '' });
    expect(match?.text).toBe('אחת מטיבין לו');
    expect(match?.contextWordsUsed).toBe(3);
    expect(match?.exactContextWords).toBe(0);
  });

  it('התאמה מדויקת עדיפה על כתיב סלחני', () => {
    const cache = buildSectionCache('מצווה ראשונה ועוד מצוה שנייה');
    const match = matchAtCursor(cache, { precedingWords: ['ועוד', 'מצוה'], partialWord: '' });
    expect(match?.text).toBe('שנייה');
  });
});
