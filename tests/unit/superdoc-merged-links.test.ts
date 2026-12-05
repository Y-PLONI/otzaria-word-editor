import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { canWrapMergedLink, chainLinkChanges, emptyLinkAtoms, mergedLinkChunks, patchMergedLinks, removeEmptyLinkAtoms } from '../../scripts/superdoc-merged-links';

class Atom {
  constructor(public data: Record<string, unknown>) {}
  get(key: string) { return this.data[key]; }
}
class Atoms {
  constructor(public entries: Atom[]) {}
  toArray() { return [...this.entries]; }
  delete(index: number, count: number) { this.entries.splice(index, count); }
}
class Block {
  constructor(public text: string, public atoms = new Atoms([])) {}
  get(key: string) { return key === 'text' ? this.text : key === 'atoms' ? this.atoms : undefined; }
}
const at = (atom: { get(key: string): unknown }) => atom.get('visibleOffset') as number;
const atom = (xml: string, offset = 0, more: Record<string, unknown> = {}) => new Atom({ kind: 'preserved', length: 0, xml, visibleOffset: offset, ...more });
const target = { anchor: { paragraphId: 'p1', offset: 4 }, focus: { paragraphId: 'p1', offset: 13 } };
const link = { url: 'otzaria://open/book/42?index=1234' };
const options = { apiWrapSource: true };
const paragraph = { runs: [{ text: 'PRE ' }, { text: '@פסחים לד' }, { text: ' suffix' }] };

describe('merged paragraph hyperlink compatibility', () => {
  it('uses summed physical offsets for tracked changes in later tails', () => {
    const blocks = [new Block('PRE '), new Block('query'), new Block('suffix')];
    const record = { rsid: 'r1', kind: 'ins', author: 'Foreign', email: 'x', start: atom('', 1), end: atom('', 4) };
    expect(chainLinkChanges(blocks, (block) => block === blocks[1] ? [record] : [], at)).toEqual([
      { rsid: 'r1', kind: 'ins', author: 'Foreign', email: 'x', s: 5, e: 8 },
    ]);
    expect(at(record.start)).toBe(1);
  });

  it('allows only explicit nonempty application-link wrapping', () => {
    expect(canWrapMergedLink(paragraph, target, link, options, false, [], () => false)).toBe(true);
    for (const url of ['https://example.com', 'javascript:alert(1)', 'otzaria://other/book/42', 'otzaria://open/book/0']) {
      expect(canWrapMergedLink(paragraph, target, { url }, options, false, [], () => false)).toBe(false);
    }
    expect(canWrapMergedLink(paragraph, { ...target, focus: target.anchor }, link, options, false, [], () => false)).toBe(false);
    expect(canWrapMergedLink(paragraph, target, link, {}, false, [], () => false)).toBe(false);
    expect(canWrapMergedLink(paragraph, { ...target, focus: { ...target.focus, paragraphId: 'other' } }, link, options, false, [], () => false)).toBe(false);
  });

  it('retains rejection for foreign/deleted changes and existing tracked text in direct mode', () => {
    const change = { kind: 'ins', s: 4, e: 13 };
    expect(canWrapMergedLink(paragraph, target, link, options, true, [change], () => true)).toBe(true);
    expect(canWrapMergedLink(paragraph, target, link, options, true, [change], () => false)).toBe(false);
    expect(canWrapMergedLink(paragraph, target, link, options, false, [change], () => true)).toBe(false);
    expect(canWrapMergedLink(paragraph, target, link, options, true, [{ ...change, kind: 'del' }], () => true)).toBe(false);
  });

  it.each(['link', 'nestedAtomId', 'math', 'noteRef', 'atomText', 'sdt', 'fieldAtomId'])('rejects selected %s without weakening native nesting guards', (key) => {
    const runs = [{ text: 'PRE ' }, { text: '@פסחים לד', [key]: {} }, { text: ' suffix' }];
    expect(canWrapMergedLink({ runs }, target, link, options, false, [], () => false)).toBe(false);
  });

  it('allows distant links but rejects a link touching the replacement boundary', () => {
    const distant = { runs: [{ text: 'P', link: {} }, { text: 'RE @פסחים לד suffix' }] };
    expect(canWrapMergedLink(distant, target, link, options, false, [], () => false)).toBe(true);
    expect(canWrapMergedLink({ runs: [{ text: 'PRE ', link: {} }, { text: '@פסחים לד suffix' }] }, target, link, options, false, [], () => false)).toBe(false);
  });

  it('removes only adjacent zero-length wrapper atoms within the requested range, including empty tails', () => {
    const open = atom('<w:hyperlink r:id="rId10">'), close = atom('</w:hyperlink>');
    const unrelated = atom('<w:bookmarkStart w:id="1"/>');
    const blocks = [new Block('new link'), new Block('', new Atoms([open, close, unrelated]))];
    const pairs = emptyLinkAtoms(blocks, 0, 8, at);
    expect(pairs).toHaveLength(1);
    expect(blocks[1]!.atoms.toArray()).toEqual([open, close, unrelated]);
    removeEmptyLinkAtoms(pairs);
    expect(blocks[1]!.atoms.toArray()).toEqual([unrelated]);
    expect(blocks.map((b) => b.text).join('')).toBe('new link');
  });

  it('preserves nonempty, tracked, nonadjacent, out-of-range and self-closing constructs', () => {
    for (const entries of [
      [atom('<w:hyperlink>'), atom('</w:hyperlink>', 1)],
      [atom('<w:hyperlink>', 0, { kind: 'tracked-wrapper' }), atom('</w:hyperlink>')],
      [atom('<w:hyperlink>'), atom('<w:bookmarkStart/>'), atom('</w:hyperlink>')],
      [atom('<w:hyperlink/>'), atom('</w:hyperlink>')],
      [atom('<w:hyperlink><w:r><w:t>text</w:t></w:r></w:hyperlink>'), atom('</w:hyperlink>')],
    ]) expect(emptyLinkAtoms([new Block('a', new Atoms(entries))], 0, 1, at)).toEqual([]);
    expect(emptyLinkAtoms([new Block('a', new Atoms([atom('<w:hyperlink>'), atom('</w:hyperlink>')]))], 1, 2, at)).toEqual([]);
  });

  it('supports pairs on opposite sides of a physical tail boundary without touching other atoms', () => {
    const open = atom('<x:hyperlink r:id="x">', 4), close = atom('</x:hyperlink>', 0);
    const blocks = [new Block('PRE ', new Atoms([open])), new Block('suffix', new Atoms([close]))];
    removeEmptyLinkAtoms(emptyLinkAtoms(blocks, 4, 4, at));
    expect(blocks.flatMap((b) => b.atoms.toArray())).toEqual([]);
    expect(blocks.map((b) => b.text).join('')).toBe('PRE suffix');
  });

  it('validates all pinned native implementations and refuses upstream drift', () => {
    const paths = mergedLinkChunks(process.cwd());
    expect(paths).toHaveLength(4);
    for (const path of paths) {
      const source = readFileSync(path, 'utf8'), patched = patchMergedLinks(source);
      expect(patched).toContain('__oweRemoveEmptyLinkAtoms(__oweEmptyLinks)');
      expect(patched).toContain('__oweChainLinkChanges(');
      expect(() => patchMergedLinks(patched)).toThrow(/resolver changed/);
      expect(() => patchMergedLinks(source.split("['apiWrapSource']").join("['changedApiWrapSource']"))).toThrow();
    }
    expect(() => patchMergedLinks('changed upstream code')).toThrow();
  });

  it('serializes injected helpers without external dependencies', () => {
    for (const helper of [canWrapMergedLink, chainLinkChanges, emptyLinkAtoms, removeEmptyLinkAtoms]) {
      expect(new Function(`return (${helper.toString()})`)()).toBeTypeOf('function');
    }
  });
});
