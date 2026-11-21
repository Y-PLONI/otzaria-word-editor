import { describe, expect, it } from 'vitest';
import { afterEach } from 'vitest';
import { readLineChars, visibleCaretRect } from '../../src/engine/painted-lines';

const caret = (rect: Partial<DOMRect>): HTMLElement => {
  const el = document.createElement('div');
  el.className = 'sd-v2-local-selection-caret';
  el.getBoundingClientRect = () => ({ left: 0, top: 0, right: 0, bottom: 0, width: 0, height: 0, ...rect }) as DOMRect;
  return el;
};

describe('visibleCaretRect', () => {
  it('superdoc 2.33: skips the zero-size carets left behind by earlier documents', () => {
    const host = document.createElement('div');
    host.append(caret({}), caret({}), caret({ left: 566, top: 346, height: 18, bottom: 364 }));
    expect(visibleCaretRect(host)?.left).toBe(566);
  });

  it('a caret with a position but no height is still a position', () => {
    const host = document.createElement('div');
    host.append(caret({}), caret({ left: 900, top: 10, bottom: 10 }));
    expect(visibleCaretRect(host)?.left).toBe(900);
  });

  it('no caret at all', () => {
    const host = document.createElement('div');
    host.append(caret({}));
    expect(visibleCaretRect(host)).toBeNull();
  });
});

const originalRangeRect = Range.prototype.getBoundingClientRect;
afterEach(() => {
  Range.prototype.getBoundingClientRect = originalRangeRect;
});

/** שורה עברית עם ריצה אחת; כל תו ברוחב 10, מימין לשמאל מ-500. */
function rtlLine(text: string, pmStart: number, pmEnd: number): HTMLElement {
  const line = document.createElement('div');
  line.className = 'superdoc-line';
  line.setAttribute('dir', 'rtl');
  const run = document.createElement('span');
  run.className = 'superdoc-text-run';
  run.setAttribute('data-pm-start', String(pmStart));
  run.setAttribute('data-pm-end', String(pmEnd));
  run.textContent = text;
  line.appendChild(run);
  Range.prototype.getBoundingClientRect = function (this: Range) {
    const right = 500 - this.startOffset * 10;
    return { left: right - 10, right } as DOMRect;
  };
  return line;
}

describe('readLineChars — הרווח שבנקודת השבירה', () => {
  it('superdoc 2.34: רווח שנשמט מהטקסט אבל נשאר בטווח — ברוחב אפס בקצה השמאלי', () => {
    const chars = readLineChars(rtlLine('אבג', 1, 5));
    expect(chars?.map((c) => c.pm)).toEqual([1, 2, 3, 4]);
    expect(chars![chars!.length - 1]).toMatchObject({ pm: 4, left: 470, right: 470 });
  });

  it('שתי יחידות חסרות — עדיין פסול', () => {
    expect(readLineChars(rtlLine('אבג', 1, 6))).toBeNull();
  });
});
