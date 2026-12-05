/**
 * superdoc 2.30+: בריווח כפול הסמן בגובה השורה כולה. החישוב מקצר אותו לגובה
 * הטקסט שבשורה, והכלל ממוקד בערכי ה-style של הסמן. המספרים סינתטיים.
 */
import { describe, expect, it } from 'vitest';
import { caretTrim, caretTrimRule } from '../../src/engine/caret-text-height';

describe('caretTrim', () => {
  it('ריווח כפול: גובה הטקסט, ומוזז אל הטקסט', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 373.8, bottom: 390.8 }, 1)).toEqual({ height: 17, offset: 8.8 });
  });

  it('ריווח רגיל — אין קיצור', () => {
    expect(caretTrim({ top: 420, bottom: 438.4 }, { top: 420, bottom: 437 }, 1)).toBeNull();
  });

  it('זום: הפלט ביחידות ה-style', () => {
    expect(caretTrim({ top: 0, bottom: 74 }, { top: 17.6, bottom: 51.6 }, 2)).toEqual({ height: 17, offset: 8.8 });
  });

  it('טקסט שאינו בתוך הסמן הוא שורה אחרת', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 330, bottom: 347 }, 1)).toBeNull();
  });

  it('בלי טקסט או בלי קנה מידה — לא נוגעים', () => {
    expect(caretTrim({ top: 365, bottom: 402 }, null, 1)).toBeNull();
    expect(caretTrim({ top: 365, bottom: 402 }, { top: 370, bottom: 387 }, 0)).toBeNull();
  });
});

describe('caretTrimRule', () => {
  it('ממוקד בערכי ה-style של הסמן', () => {
    const rule = caretTrimRule('133px', '37px', { height: 17, offset: 8.8 });
    expect(rule).toContain('.sd-v2-local-selection-caret[style*="top: 133px;"][style*="height: 37px;"]');
    expect(rule).toContain('height:17px !important');
    expect(rule).toContain('margin-top:8.8px !important');
  });
});

describe('installCaretTextHeight', () => {
  it('measures the hit line without reading every earlier line, scopes CSS to its document, and stops after disposal', async () => {
    const { vi } = await import('vitest');
    const { installCaretTextHeight } = await import('../../src/engine/caret-text-height');
    const host = document.createElement('div');
    const other = document.createElement('div');
    host.innerHTML = '<div class="superdoc-line">old</div><div class="superdoc-page"><div class="superdoc-line">new</div></div><div class="sd-v2-local-selection-caret" style="top: 0px; height: 40px;"></div>';
    document.body.append(host, other);
    const [old, line] = host.querySelectorAll('.superdoc-line');
    const caret = host.querySelector<HTMLElement>('.sd-v2-local-selection-caret')!;
    const rect = (top: number, bottom: number) => ({ top, bottom, left: 0, right: 100, width: 100, height: bottom - top }) as DOMRect;
    const oldBox = vi.spyOn(old!, 'getBoundingClientRect').mockReturnValue(rect(-100, -60));
    vi.spyOn(line!, 'getBoundingClientRect').mockReturnValue(rect(0, 40));
    vi.spyOn(caret, 'getBoundingClientRect').mockReturnValue(rect(0, 40));
    const originalHit = Object.getOwnPropertyDescriptor(document, 'elementsFromPoint');
    Object.defineProperty(document, 'elementsFromPoint', { configurable: true, value: () => [line, host] });
    const createRange = vi.spyOn(document, 'createRange').mockReturnValue({
      selectNodeContents() {}, getClientRects: () => [rect(10, 30)],
    } as unknown as Range);
    let listener = () => {};
    const unsubscribe = vi.fn();
    const handle = installCaretTextHeight(host, { selection: { subscribe: (fn) => { listener = fn; return unsubscribe; } } });
    try {
      handle.refresh();
      expect(oldBox).not.toHaveBeenCalled();
      const scope = host.getAttribute('data-owe-caret-text-height');
      const sheet = document.querySelector('style[data-otzaria-caret-text-height]')!;
      expect(sheet.textContent).toContain(`[data-owe-caret-text-height="${scope}"] .sd-v2-local-selection-caret`);
      expect(sheet.textContent).toContain('height:20px !important');
      expect(other.hasAttribute('data-owe-caret-text-height')).toBe(false);
      handle.dispose();
      expect(unsubscribe).toHaveBeenCalledOnce();
      expect(host.hasAttribute('data-owe-caret-text-height')).toBe(false);
      const reads = createRange.mock.calls.length;
      handle.refresh();
      listener();
      expect(createRange).toHaveBeenCalledTimes(reads);
      expect(sheet.isConnected).toBe(false);
    } finally {
      handle.dispose();
      host.remove(); other.remove();
      vi.restoreAllMocks();
      if (originalHit) Object.defineProperty(document, 'elementsFromPoint', originalHit);
      else delete (document as unknown as Record<string, unknown>).elementsFromPoint;
    }
  });
});
