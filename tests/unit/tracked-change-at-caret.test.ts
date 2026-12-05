/**
 * superdoc 2.37: סמן בסוף הוספה שהוקלדה נחשב „אין שינוי בבחירה”, ו„קבל/דחה
 * שינוי” כבויים. העקיפה מוצאת את השינוי לפי הטווח ש-`trackChanges.get`
 * מחזיר, ומחליטה עליו לפי id. הצורות כאן הן מה שנמדד
 * (scripts/qa/_probe-review.mjs).
 */
import { describe, expect, it, vi } from 'vitest';
import { decideTrackedChange, trackedChangeAtCaret } from '../../src/engine/tracked-change-at-caret';

const caretAt = (blockId: string, offset: number) => ({
  kind: 'selection',
  start: { kind: 'text', blockId, offset },
  end: { kind: 'text', blockId, offset },
});

function fakeDoc(caret: unknown, changes: Array<{ id: string; blockId: string; start: number; end: number }>) {
  const get = vi.fn(({ id }: { id: string }) => {
    const c = changes.find((x) => x.id === id)!;
    return { target: { segments: [{ blockId: c.blockId, range: { start: c.start, end: c.end } }] } };
  });
  const decide = vi.fn(() => ({ success: true }));
  return {
    get,
    decide,
    doc: {
      selection: { current: async () => ({ selectionTarget: caret }) },
      trackChanges: {
        list: () => ({ items: changes.map((c) => ({ id: c.id, navigationTarget: { blockId: c.blockId } })) }),
        get,
        decide,
      },
    },
  };
}

describe('trackedChangeAtCaret', () => {
  it('סמן בקצה הסופי של הוספה — המצב שהמנוע מפספס', async () => {
    const { doc } = fakeDoc(caretAt('b1', 11), [{ id: 'tc1', blockId: 'b1', start: 5, end: 11 }]);
    expect(await trackedChangeAtCaret(doc)).toBe('tc1');
  });

  it('סמן מחוץ לטווח — אין שינוי', async () => {
    const { doc } = fakeDoc(caretAt('b1', 3), [{ id: 'tc1', blockId: 'b1', start: 5, end: 11 }]);
    expect(await trackedChangeAtCaret(doc)).toBeNull();
  });

  it('שינוי בפסקה אחרת אינו נקרא ב-get', async () => {
    const { doc, get } = fakeDoc(caretAt('b1', 6), [
      { id: 'far', blockId: 'b9', start: 0, end: 40 },
      { id: 'near', blockId: 'b1', start: 5, end: 11 },
    ]);
    expect(await trackedChangeAtCaret(doc)).toBe('near');
    expect(get).toHaveBeenCalledTimes(1);
  });

  it('filters by the caret block and story before paging, and checks later pages', async () => {
    const story = { kind: 'footnote', noteId: 'n1' };
    const { doc } = fakeDoc({ ...caretAt('b1', 11), story }, [{ id: 'tc1', blockId: 'b1', start: 5, end: 11 }]);
    const list = vi.fn((input?: Record<string, unknown>) => input?.offset === 0
      ? { items: [{ id: 'earlier', navigationTarget: { blockId: 'b9' } }], total: 2 }
      : { items: [{ id: 'tc1', navigationTarget: { blockId: 'b1' } }], total: 2 });
    doc.trackChanges.list = list;
    expect(await trackedChangeAtCaret(doc)).toBe('tc1');
    expect(list.mock.calls.map(([input]) => input)).toEqual([
      { blockIds: ['b1'], in: story, offset: 0, limit: 100 },
      { blockIds: ['b1'], in: story, offset: 1, limit: 100 },
    ]);
  });

  it('בחירה פתוחה אינה סמן', async () => {
    const range = { kind: 'selection', start: { kind: 'text', blockId: 'b1', offset: 5 }, end: { kind: 'text', blockId: 'b1', offset: 8 } };
    const { doc } = fakeDoc(range, [{ id: 'tc1', blockId: 'b1', start: 5, end: 11 }]);
    expect(await trackedChangeAtCaret(doc)).toBeNull();
  });

  it('מנוע בלי trackChanges, או שזורק — null', async () => {
    expect(await trackedChangeAtCaret(null)).toBeNull();
    expect(await trackedChangeAtCaret({})).toBeNull();
    const throwing = {
      selection: { current: async () => ({ selectionTarget: caretAt('b1', 1) }) },
      trackChanges: { list: () => { throw new Error('busy'); }, get: vi.fn() },
    };
    expect(await trackedChangeAtCaret(throwing)).toBeNull();
  });
});

describe('decideTrackedChange', () => {
  it('מחליט לפי id', async () => {
    const { doc, decide } = fakeDoc(caretAt('b1', 11), [{ id: 'tc1', blockId: 'b1', start: 5, end: 11 }]);
    expect(await decideTrackedChange(doc, 'tc1', 'reject')).toBeNull();
    expect(decide).toHaveBeenCalledWith({ decision: 'reject', target: { kind: 'id', id: 'tc1' } });
  });

  it('קבלה שנכשלה מחזירה את ההודעה', async () => {
    const doc = { trackChanges: { decide: () => ({ success: false, failure: { message: 'locked' } }) } };
    expect(await decideTrackedChange(doc, 'tc1', 'accept')).toBe('locked');
  });

  it('בלי decide — הודעה ולא זריקה', async () => {
    expect(await decideTrackedChange({}, 'tc1', 'accept')).toMatch(/אינו תומך/);
  });
});
