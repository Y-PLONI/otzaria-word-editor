import { describe, expect, it } from 'vitest';
import { outdatedBrowserMessage } from '../../src/host/browser-support';

const WINDOWS = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/109.0.0.0 Safari/537.36 Edg/109.0.0.0';

describe('outdatedBrowserMessage', () => {
  it('דפדפן שיש בו AbortSignal.any עובר, גם כשהוא מדווח גרסה נמוכה', () => {
    expect(outdatedBrowserMessage({ abortSignalAny: () => null, userAgent: WINDOWS })).toBeNull();
  });

  it('ב-Windows ההודעה נוקבת ברכיב, בגרסה הנדרשת ובגרסה שמותקנת', () => {
    const message = outdatedBrowserMessage({ abortSignalAny: undefined, userAgent: WINDOWS });
    expect(message).toContain('WebView2');
    expect(message).toContain('116');
    expect(message).toContain('109');
  });

  it('ב-Android ובמערכת אחרת ההודעה אינה שולחת ל-WebView2', () => {
    const android = outdatedBrowserMessage({
      abortSignalAny: undefined,
      userAgent: 'Mozilla/5.0 (Linux; Android 12) Chrome/110.0.0.0 Mobile',
    });
    expect(android).toContain('Android System WebView');
    const mac = outdatedBrowserMessage({
      abortSignalAny: undefined,
      userAgent: 'Mozilla/5.0 (Macintosh) AppleWebKit/605.1.15',
    });
    expect(mac).not.toContain('WebView2');
    expect(mac).not.toContain('מותקנת');
  });
});
