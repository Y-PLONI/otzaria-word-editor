import { describe, expect, it } from 'vitest';
import { BIDI_EDGE_ATTR, fixLineEdges, runEdgeDirections } from '../../src/engine/run-bidi-edges';

describe('runEdgeDirections — שורה עברית', () => {
  it('הדגשה באמצע טקסט לטיני: הרווח בתחילת הריצה השנייה שייך לאי', () => {
    // נמדד ב-2.33: "alfa" + " beta gama" צוירו "alfabeta gama ".
    expect(runEdgeDirections(['alfa', ' beta gama'], true)).toEqual([null, 'ltr']);
  });

  it('רווח בסוף ריצה לטינית שאחריה לטינית', () => {
    expect(runEdgeDirections(['alfa ', 'beta'], true)).toEqual(['ltr', null]);
  });

  it('רווח בין עברית ללטינית שייך לשורה — לא נוגעים', () => {
    expect(runEdgeDirections(['שלום', ' hello'], true)).toEqual([null, null]);
    expect(runEdgeDirections(['hello ', 'שלום'], true)).toEqual([null, null]);
  });

  it('ריצה שהקצה האחד שלה של האי והשני של השורה — כיוון אחד אינו מרצה את שניהם', () => {
    expect(runEdgeDirections(['alfa', ' beta ', 'שלום'], true)).toEqual([null, null, null]);
  });

  it('ריצה מעורבת (לטינית ועברית) — הסדר הפנימי שלה תלוי בכיוון, לא נוגעים', () => {
    expect(runEdgeDirections(['alfa', ' beta שלום'], true)).toEqual([null, null]);
  });

  it('ריצה בלי קצה ניטרלי — לא נוגעים', () => {
    expect(runEdgeDirections(['alfa', 'beta'], true)).toEqual([null, null]);
  });

  it('ריצה של ניטרליים בלבד — לא נוגעים', () => {
    expect(runEdgeDirections(['alfa', ' ', 'beta'], true)).toEqual([null, null, null]);
  });

  it('תחילת השורה נחשבת כיוון השורה', () => {
    expect(runEdgeDirections([' alfa', 'beta'], true)).toEqual([null, null]);
  });

  it('ניקוד אינו תו חזק, אבל האות שלפניו כן', () => {
    expect(runEdgeDirections(['שָׁלוֹם', ' hello'], true)).toEqual([null, null]);
  });
});

describe('runEdgeDirections — שורה לטינית (המקרה ההפוך)', () => {
  it('רווח בין שתי ריצות עבריות בשורה LTR שייך לאי העברי', () => {
    expect(runEdgeDirections(['שלום', ' עולם'], false)).toEqual([null, 'rtl']);
  });

  it('טקסט לטיני בשורה LTR — לא נוגעים', () => {
    expect(runEdgeDirections(['alfa', ' beta'], false)).toEqual([null, null]);
  });
});

function line(dir: string | null, runs: [number, string][]): HTMLElement {
  const el = document.createElement('div');
  el.className = 'superdoc-line';
  if (dir) el.setAttribute('dir', dir);
  for (const [pm, text] of runs) {
    const span = document.createElement('span');
    span.className = 'superdoc-text-run';
    span.setAttribute('data-pm-start', String(pm));
    span.setAttribute('data-pm-end', String(pm + text.length));
    span.textContent = text;
    el.appendChild(span);
  }
  return el;
}

describe('fixLineEdges', () => {
  it('מסמן את הבלוק, ומסיר את הסימון כשהתנאי כבר אינו מתקיים', () => {
    const el = line('rtl', [[1, 'alfa'], [5, ' beta']]);
    expect(fixLineEdges(el)).toBe(1);
    const runs = el.querySelectorAll('.superdoc-text-run');
    expect(runs[1]!.getAttribute(BIDI_EDGE_ATTR)).toBe('ltr');

    runs[0]!.textContent = 'שלום';
    expect(fixLineEdges(el)).toBe(0);
    expect(runs[1]!.hasAttribute(BIDI_EDGE_ATTR)).toBe(false);
  });

  it('הסדר הלוגי נלקח מ-data-pm-start ולא מסדר ה-DOM', () => {
    const el = line('rtl', [[5, ' beta'], [1, 'alfa']]);
    fixLineEdges(el);
    expect(el.querySelectorAll('.superdoc-text-run')[0]!.getAttribute(BIDI_EDGE_ATTR)).toBe('ltr');
  });

  it('שורה בלי dir — לא נוגעים', () => {
    const el = line(null, [[1, 'alfa'], [5, ' beta']]);
    expect(fixLineEdges(el)).toBe(0);
  });
});
