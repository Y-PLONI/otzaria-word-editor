/**
 * „חידוש”, „קושיא”, „תירוץ” — הגדרות בלבד. המנגנון ב-named-style.ts.
 *
 * העיצוב מצומצם בכוונה: גופן וגודל נשארים של המסמך, והסגנונות נבדלים בצבע
 * ובהזחה. אין כאן מודגש: הוא toggle, ובמסמך שסגנון הבסיס שלו כבר מודגש היצירה
 * הייתה עלולה להידחות (`liveStyleTogglesSupported`).
 */
import type { NamedStyleDefinition } from './named-style';

export type TorahStyleKey = 'chidush' | 'kushya' | 'terutz';

export const TORAH_STYLES: Readonly<Record<TorahStyleKey, NamedStyleDefinition>> = {
  chidush: { name: 'חידוש', type: 'paragraph', rtl: true, format: { color: '1F3864', spaceBeforePt: 6 } },
  kushya: { name: 'קושיא', type: 'paragraph', rtl: true, format: { color: '9C1C1C' } },
  terutz: { name: 'תירוץ', type: 'paragraph', rtl: true, format: { color: '1E5631', indentStartCm: 0.75 } },
};
