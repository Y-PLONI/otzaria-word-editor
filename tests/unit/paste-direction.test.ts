import { describe, expect, it } from 'vitest';
import { sourceParagraphs, withSourceDirection, type SourceParagraph } from '../../src/engine/paste-direction';
import type { PasteFragment, PasteParagraph } from '../../src/engine/paste-formatting';

function paragraph(text: string, props = true): PasteParagraph {
  return { kind: 'paragraph', runs: [{ text }], ...(props ? { paragraphProps: { alignment: 'right' } } : {}) };
}
const tail: PasteParagraph = { kind: 'paragraph', runs: [] };
function direction(css: string, attributes = 'class="normal"', parent = '') {
  return sourceParagraphs(`<style>${css}</style><div ${parent}><p ${attributes}>text</p></div>`)[0]?.direction;
}

describe('HTML paragraph direction cascade', () => {
  it('keeps LTR when a later RTL selector is less specific', () => {
    expect(direction('p.normal {direction:ltr} p {direction:rtl}')).toBe('ltr');
  });
  it('uses source order only for equally specific declarations', () => {
    expect(direction('p {direction:ltr} p {direction:rtl}')).toBe('rtl');
  });
  it('compares important declarations before inline declarations', () => {
    expect(direction('p {direction:ltr !important}', 'style="direction:rtl"')).toBe('ltr');
    expect(direction('p {direction:ltr !important}', 'style="direction:rtl !important"')).toBe('rtl');
  });
  it('keeps the last valid declaration of the highest importance', () => {
    expect(direction('p {direction:ltr !important; direction:rtl; direction:invalid}')).toBe('ltr');
    expect(direction('', 'style="direction:rtl;direction:ltr"')).toBe('ltr');
  });
  it('uses the specificity of the matching selector in a selector list', () => {
    expect(direction('.normal {direction:ltr} #other, p {direction:rtl}')).toBe('ltr');
  });
  it('handles functional selectors without counting :where specificity', () => {
    expect(direction(':is(#other,.normal) {direction:ltr} p.normal {direction:rtl}')).toBe('ltr');
    expect(direction('p {direction:ltr} :where(.normal) {direction:rtl}')).toBe('ltr');
  });
  it('resolves inheritance, initial and dir presentation attributes', () => {
    expect(direction('', 'dir="rtl"')).toBe('rtl');
    expect(direction('p {direction:inherit}', 'dir="ltr"', 'dir="rtl"')).toBe('rtl');
    expect(direction('p {direction:initial}', '', 'dir="rtl"')).toBe('ltr');
    expect(direction('p {direction:ltr}', 'dir="rtl"')).toBe('ltr');
  });
  it('does not apply print-only CSS or Word page/list declarations', () => {
    expect(direction('@media print {p {direction:rtl}} @page {direction:rtl} p {direction:ltr}')).toBe('ltr');
  });
  it('does not change an LTR paragraph misclassified by the old cascade', () => {
    const fragment = { blocks: [paragraph('text'), tail] };
    expect(withSourceDirection(fragment, '<style>p.normal {direction:ltr} p {direction:rtl}</style><p class="normal">text</p>')).toBe(fragment);
  });
});

describe('HTML paragraph extraction and matching', () => {
  it('retains the parent text of a nested list item in document order', () => {
    expect(sourceParagraphs('<ul dir="rtl"><li>parent<ul><li>child</li></ul></li></ul>')).toEqual([
      { text: 'parent', direction: 'rtl' }, { text: 'child', direction: 'rtl' },
    ]);
  });
  it('does not include table text or Word numbering markers in paragraph matches', () => {
    expect(sourceParagraphs('<div dir="rtl"><p><span style="mso-list:Ignore">1.</span>one</p><table><tr><td><p>cell</p></td></tr></table></div>')).toEqual([
      { text: 'one', direction: 'rtl' },
    ]);
  });
  it('matches repeated text without crossing source order', () => {
    const fragment = { blocks: [paragraph('same'), paragraph('same'), paragraph('last'), tail] };
    const sources: SourceParagraph[] = [{ text: 'same', direction: 'ltr' }, { text: 'same', direction: 'rtl' }, { text: 'last', direction: 'rtl' }];
    const changed = withSourceDirection(fragment, sources);
    expect(changed.blocks[0]).toBe(fragment.blocks[0]);
    expect(changed.blocks[1]).toHaveProperty('pPrXml');
    expect(changed.blocks[2]).toHaveProperty('pPrXml');
  });
  it('leaves unmatched blocks intact without losing subsequent matches', () => {
    const fragment = { blocks: [paragraph('missing'), paragraph('second'), paragraph('first'), tail] };
    const changed = withSourceDirection(fragment, [{ text: 'first', direction: 'rtl' }, { text: 'second', direction: 'rtl' }]);
    expect(changed.blocks[0]).toBe(fragment.blocks[0]);
    expect(changed.blocks[1]).toHaveProperty('pPrXml');
    expect(changed.blocks[2]).toBe(fragment.blocks[2]);
  });
  it('does linear source-text work even for thousands of matching paragraphs', () => {
    let reads = 0;
    const count = 5000;
    const sources: SourceParagraph[] = Array.from({ length: count }, (_, index) => ({
      get text() { reads++; return String(index); }, direction: 'rtl',
    }));
    const fragment: PasteFragment = { blocks: [...Array.from({ length: count }, (_, index) => paragraph(String(index))), tail] };
    const changed = withSourceDirection(fragment, sources);
    expect(changed.blocks.slice(0, -1).every((block) => block.complete === true)).toBe(true);
    expect(reads).toBeLessThanOrEqual(count * 2);
  });
});

describe('paragraph boundary preservation', () => {
  it('does not invent a paragraph mark on the final partial block or flip its alignment', () => {
    const fragment = { blocks: [paragraph('text')] };
    expect(withSourceDirection(fragment, '<p dir="rtl">text</p>')).toBe(fragment);
    expect(fragment.blocks[0]).not.toHaveProperty('complete');
    expect(fragment.blocks[0].paragraphProps).toEqual({ alignment: 'right' });
  });
  it('restores direction before a copied paragraph boundary while retaining a partial suffix', () => {
    const fragment = { blocks: [paragraph('first'), paragraph('last')] };
    const changed = withSourceDirection(fragment, '<div dir="rtl"><p>first</p><p>last</p></div>');
    expect(changed.blocks[0]).toHaveProperty('complete', true);
    expect(changed.blocks[1]).toBe(fragment.blocks[1]);
  });
  it('restores a final block explicitly marked complete by the source', () => {
    const fragment = { blocks: [{ ...paragraph('text'), complete: true }] };
    expect(withSourceDirection(fragment, '<p dir="rtl">text</p>').blocks[0]).toHaveProperty('pPrXml');
  });
  it('keeps an initial unformatted inline block merged into its destination', () => {
    const fragment = { blocks: [paragraph('first', false), paragraph('second'), tail] };
    const changed = withSourceDirection(fragment, '<div dir="rtl"><p>first</p><p>second</p></div>');
    expect(changed.blocks[0]).toBe(fragment.blocks[0]);
    expect(changed.blocks[1]).toHaveProperty('pPrXml');
  });
  it('restores the first complete list item without dropping list membership', () => {
    const first = { ...paragraph('parent', false), listIntent: { kind: 'bullet', level: 0 } };
    const second = { ...paragraph('child', false), listIntent: { kind: 'bullet', level: 1 } };
    const changed = withSourceDirection({ blocks: [first, second, tail] }, '<ul dir="rtl"><li>parent<ul><li>child</li></ul></li></ul>');
    expect(changed.blocks[0]).toMatchObject({ listIntent: first.listIntent, complete: true });
    expect(changed.blocks[1]).toMatchObject({ listIntent: second.listIntent, complete: true });
  });
});
