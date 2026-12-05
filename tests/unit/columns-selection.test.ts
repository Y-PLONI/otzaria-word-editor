import { describe, expect, it } from 'vitest';
import { applyColumnsToSelection, type PageSetupHost } from '../../src/engine/page-setup';

/**
 * מנוע מדומה בגבולות מה שנמדד על 2.33.0 (superdoc-measurements/issues/contract-columns-selection):
 * מעבר עם `attachToPreviousParagraph` שם `sectPr` על הפסקה שלפני הגבול, עם `w:type` רציף;
 * `sections.list` גוזר טווחים מהפסקאות שנושאות `sectPr`; גוף המסמך נושא את המקטע האחרון.
 */
interface Sect {
  type: string | null;
  cols: number;
}

function engine(options: {
  paragraphs?: number;
  selection?: [number, number] | null;
  /** גבולות קיימים: הפסקה האחרונה של מקטע → הסוג שלו. */
  existing?: Record<number, Sect>;
  bodyType?: string | null;
  withHistory?: boolean;
} = {}) {
  const count = options.paragraphs ?? 5;
  const ids = Array.from({ length: count }, (_, i) => `p${i}`);
  const carriers = new Map<number, Sect>(Object.entries(options.existing ?? {}).map(([k, v]) => [Number(k), { ...v }]));
  const body: Sect = { type: options.bodyType ?? null, cols: 1 };
  const calls: string[] = [];
  let groupOpen = false;

  const sectionsNow = () => {
    const ends = [...carriers.keys()].sort((a, b) => a - b);
    const list: { start: number; end: number; sect: Sect }[] = [];
    let start = 0;
    for (const end of ends) {
      list.push({ start, end, sect: carriers.get(end)! });
      start = end + 1;
    }
    list.push({ start, end: count - 1, sect: body });
    return list;
  };
  const byAddress = (target: unknown) => sectionsNow()[(target as { index: number }).index]!.sect;

  const doc = {
    selection: {
      current: () =>
        options.selection === null
          ? { empty: true, target: { segments: [{ blockId: 'p0' }] } }
          : {
              empty: false,
              target: {
                segments: ids
                  .slice((options.selection ?? [1, 2])[0], (options.selection ?? [1, 2])[1] + 1)
                  .map((blockId) => ({ blockId })),
              },
            },
    },
    blocks: {
      // נמדד ב-2.33: עם `nodeIds`, `total` הוא מספר התוצאות המסוננות; בלי סינון — גודל הגוף.
      list: (query: { nodeIds?: string[]; offset?: number; limit?: number }) => {
        if (!query.nodeIds) {
          const page = ids.slice(query.offset ?? 0, (query.offset ?? 0) + (query.limit ?? count));
          return { blocks: page.map((id) => ({ nodeId: id, ordinal: ids.indexOf(id) })), total: count };
        }
        const found = query.nodeIds.filter((id) => ids.includes(id));
        return { blocks: found.map((id) => ({ nodeId: id, ordinal: ids.indexOf(id) })), total: found.length };
      },
    },
    create: {
      sectionBreak: (input: { at: { kind: string; target: { nodeId: string } }; breakType: string }) => {
        calls.push(`break ${input.at.kind} ${input.at.target.nodeId}${groupOpen ? ' (group)' : ''}`);
        const ordinal = ids.indexOf(input.at.target.nodeId);
        const carrier = input.at.kind === 'before' ? ordinal - 1 : ordinal;
        // הגבול חדש: הוא לוקח את העמודות של המקטע שהוא חוצה.
        const split = sectionsNow().find((s) => s.start <= carrier && s.end >= carrier)!;
        carriers.set(carrier, { type: input.breakType, cols: split.sect.cols });
        return { success: true };
      },
    },
    history: options.withHistory === false
      ? undefined
      : {
          beginGroup: () => { groupOpen = true; return { groupId: 'g1' }; },
          endGroup: () => { groupOpen = false; return { closed: true }; },
        },
    sections: {
      list: () => ({
        items: sectionsNow().map((s, index) => ({
          address: { kind: 'section', index },
          index,
          range: { startParagraphIndex: s.start, endParagraphIndex: s.end },
          breakType: s.sect.type,
        })),
      }),
      setBreakType: ({ target, breakType }: { target: unknown; breakType: string }) => {
        if (groupOpen) throw Object.assign(new Error('cannot run inside an active history group'), { code: 'PRECONDITION_FAILED' });
        calls.push(`type ${(target as { index: number }).index} ${breakType}`);
        byAddress(target).type = breakType;
        return { success: true };
      },
      setColumns: ({ target, count: n }: { target: unknown; count: number }) => {
        if (groupOpen) throw Object.assign(new Error('cannot run inside an active history group'), { code: 'PRECONDITION_FAILED' });
        calls.push(`cols ${(target as { index: number }).index} ${n}`);
        byAddress(target).cols = n;
        return { success: true };
      },
    },
  };
  const host = { activeEditor: { doc } } as unknown as PageSetupHost;
  /** [start, end, type, cols] לכל מקטע. */
  const layout = () => sectionsNow().map((s) => [s.start, s.end, s.sect.type, s.sect.cols]);
  return { host, calls, layout };
}

describe('applyColumnsToSelection', () => {
  it('בחירה באמצע: שני מעברים בקבוצה אחת, המקטע שאחריה רציף, עמודות רק עליה', async () => {
    const { host, calls, layout } = engine({ selection: [1, 2] });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });

    expect(calls).toEqual(['break before p1 (group)', 'break after p2 (group)', 'type 2 continuous', 'cols 1 2']);
    expect(layout()).toEqual([
      [0, 0, 'continuous', 1],
      [1, 2, 'continuous', 2],
      [3, 4, 'continuous', 1],
    ]);
  });

  it('בחירה עד סוף המסמך: מעבר אחד, והמקטע של הגוף מתחיל רציף', async () => {
    const { host, calls, layout } = engine({ selection: [3, 4] });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });

    expect(calls).toEqual(['break before p3 (group)', 'type 1 continuous', 'cols 1 2']);
    expect(layout()).toEqual([
      [0, 2, 'continuous', 1],
      [3, 4, 'continuous', 2],
    ]);
  });

  it('בחירה מתחילת המסמך: מעבר אחד אחריה', async () => {
    const { host, calls, layout } = engine({ selection: [0, 1] });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });

    expect(calls).toEqual(['break after p1 (group)', 'type 1 continuous', 'cols 0 2']);
    expect(layout()).toEqual([
      [0, 1, 'continuous', 2],
      [2, 4, 'continuous', 1],
    ]);
  });

  it('כל המסמך מסומן: אין מעברים, ורק העמודות משתנות', async () => {
    const { host, calls } = engine({ selection: [0, 4] });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });
    expect(calls).toEqual(['cols 0 2']);
  });

  it('בלי בחירה — כל המקטעים, בלי מעברים (כמו applyColumns)', async () => {
    const { host, calls } = engine({ selection: null, existing: { 1: { type: null, cols: 1 } } });

    expect(await applyColumnsToSelection(host, 3)).toEqual({ ok: true });
    expect(calls).toEqual(['cols 0 3', 'cols 1 3']);
  });

  it('גבול קיים בתחילת הבחירה אינו משוכפל, והמקטע שאחריה מקבל את הסוג של המקטע המקורי', async () => {
    // שני מקטעים: [0..1] ו-[2..5] שמתחיל בעמוד חדש. בחירה [2..3].
    const { host, calls, layout } = engine({
      paragraphs: 6,
      selection: [2, 3],
      existing: { 1: { type: null, cols: 1 } },
      bodyType: 'nextPage',
    });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });

    // מעבר אחד בלבד (אחרי p3). המקטע [2..3] נושא עכשיו sectPr חדש ורציף, אבל הוא
    // מתחיל בגבול הישן שהתחיל בעמוד חדש — ולכן חוזר ל-nextPage; [4..5] חדש → רציף.
    expect(calls).toEqual(['break after p3 (group)', 'type 1 nextPage', 'type 2 continuous', 'cols 1 2']);
    expect(layout()).toEqual([
      [0, 1, null, 1],
      [2, 3, 'nextPage', 2],
      [4, 5, 'continuous', 1],
    ]);
  });

  it('בחירה שאינה בגוף (תא טבלה) — אינה משנה את המסמך', async () => {
    const { host, calls } = engine({ selection: [1, 2] });
    (host.activeEditor!.doc as { selection: unknown }).selection = {
      current: () => ({ empty: false, target: { segments: [{ blockId: 'cell-para' }] } }),
    };

    expect(await applyColumnsToSelection(host, 2)).toMatchObject({ ok: false, reason: 'unsupported-selection' });
    expect(calls).toEqual([]);
  });

  it('partial paragraphs fail without changing unselected text or creating boundaries', async () => {
    const { host, calls } = engine({ selection: [1, 2] });
    (host.activeEditor!.doc as { selection: unknown }).selection = {
      current: () => ({ empty: false, target: { segments: [{ blockId: 'p1', range: { start: 2, end: 4 } }, { blockId: 'p2', range: { start: 0, end: 1 } }] } }),
    };
    expect(await applyColumnsToSelection(host, 2)).toMatchObject({ ok: false, reason: 'unsupported-selection' });
    expect(calls).toEqual([]);
  });

  it('מנוע בלי history: המעברים נוצרים בכל זאת', async () => {
    const { host, calls } = engine({ selection: [1, 2], withHistory: false });

    expect(await applyColumnsToSelection(host, 2)).toEqual({ ok: true });
    expect(calls).toEqual(['break before p1', 'break after p2', 'type 2 continuous', 'cols 1 2']);
  });

  it('מעבר שנכשל עוצר לפני העמודות, והקבוצה נסגרת', async () => {
    const { host, calls } = engine({ selection: [1, 2] });
    const doc = host.activeEditor!.doc as unknown as {
      create: { sectionBreak: () => unknown };
      history: { endGroup: () => unknown };
    };
    let closed = false;
    doc.create.sectionBreak = () => ({ success: false, failure: { code: 'INVALID_TARGET', message: 'no' } });
    doc.history.endGroup = () => { closed = true; return {}; };

    const outcome = await applyColumnsToSelection(host, 2);

    expect(outcome.ok).toBe(false);
    expect(closed).toBe(true);
    expect(calls.filter((c) => c.startsWith('cols'))).toEqual([]);
  });
});
