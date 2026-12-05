import { describe, expect, it, vi } from 'vitest';
import { installPageCount } from '../../src/engine/page-count';

function metrics(initial: number) {
  let pages = Array.from({ length: initial }, () => ({}));
  let listener: (() => void) | null = null;
  const unsubscribe = vi.fn();
  return {
    api: {
      getSnapshot: () => ({ pages }),
      subscribe: (fn: () => void) => {
        listener = fn;
        return unsubscribe;
      },
    },
    setPages(n: number) {
      pages = Array.from({ length: n }, () => ({}));
      listener?.();
    },
    unsubscribe,
  };
}

describe('installPageCount', () => {
  it('superdoc 2.30+: מדווח מהתצלום מיד, ושוב כשהפריסה משתנה', () => {
    const m = metrics(1);
    const report = vi.fn();
    const handle = installPageCount({ pageMetrics: m.api }, report);

    expect(report).toHaveBeenLastCalledWith(1);
    m.setPages(2);
    expect(report).toHaveBeenLastCalledWith(2);
    m.setPages(2);
    expect(report).toHaveBeenCalledTimes(2);

    handle.dispose();
    expect(m.unsubscribe).toHaveBeenCalledTimes(1);
  });

  it('בלי pageMetrics, או תצלום בלי עמודים — שקט', () => {
    const report = vi.fn();
    installPageCount({}, report).dispose();
    installPageCount({ pageMetrics: { getSnapshot: () => ({ pages: [] }) } }, report).dispose();
    installPageCount({ pageMetrics: { getSnapshot: () => { throw new Error('x'); } } }, report).dispose();
    expect(report).not.toHaveBeenCalled();
  });
});

describe('readDocumentInfo — מספר העמודים מ-pageMetrics', () => {
  it('superdoc 2.30+: counts.pages חסר — נלקח מהתצלום, גם כשה-info א-סינכרוני', async () => {
    const { readDocumentInfo } = await import('../../src/engine/doc-metrics');
    const pageMetrics = { getSnapshot: () => ({ pages: [{}, {}, {}] }) };
    const sync = readDocumentInfo({ activeEditor: { doc: { info: () => ({ counts: { words: 4 } }) }, pageMetrics } });
    expect(sync).toEqual({ counts: { words: 4, pages: 3 } });
    const async = await readDocumentInfo({ activeEditor: { doc: { info: async () => ({ counts: { words: 4 } }) }, pageMetrics } });
    expect(async).toEqual({ counts: { words: 4, pages: 3 } });
  });

  it('counts.pages שהמנוע כן מחזיר — נשאר', async () => {
    const { readDocumentInfo } = await import('../../src/engine/doc-metrics');
    const pageMetrics = { getSnapshot: () => ({ pages: [{}, {}, {}] }) };
    expect(readDocumentInfo({ activeEditor: { doc: { info: () => ({ counts: { pages: 7 } }) }, pageMetrics } }))
      .toEqual({ counts: { pages: 7 } });
  });
});
