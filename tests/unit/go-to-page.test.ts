import { describe, expect, it, vi } from 'vitest';
import { goToPage, goToPageCount, parsePageNumber } from '../../src/engine/go-to-page';

function host(pages: number, scrollToPage = vi.fn(() => true)) {
  return {
    scrollToPage,
    activeEditor: {
      pageMetrics: { getSnapshot: () => ({ pages: Array.from({ length: pages }, () => ({})) }), scrollToPage },
    },
  };
}

describe('parsePageNumber', () => {
  it('מספר בטווח עובר, ומספר גדול מדי מגיע לעמוד האחרון', () => {
    expect(parsePageNumber(' 3 ', 10)).toBe(3);
    expect(parsePageNumber('99', 10)).toBe(10);
  });

  it('ריק, אפס, שלילי, שבר וטקסט נדחים', () => {
    for (const text of ['', '0', '-2', '1.5', 'א']) expect(parsePageNumber(text, 10)).toBeNull();
  });
});

describe('goToPage', () => {
  it('המספר שהמשתמש רואה מבוסס 1, והמנוע מקבל אינדקס מבוסס 0', () => {
    const superdoc = host(5);
    expect(goToPage(superdoc, 4)).toBe(true);
    expect(superdoc.scrollToPage).toHaveBeenCalledWith(3);
  });

  it('סירוב, חריגה או מסמך חסר מדווחים ככשל', () => {
    expect(goToPage(host(5, vi.fn(() => false)), 2)).toBe(false);
    expect(goToPage(host(5, vi.fn(() => { throw new Error('x'); })), 2)).toBe(false);
    expect(goToPage(null, 1)).toBe(false);
  });

  it('לפני שהעימוד מוכן אין מספר עמודים', () => {
    expect(goToPageCount(host(0))).toBeNull();
    expect(goToPageCount(host(7))).toBe(7);
  });
});
