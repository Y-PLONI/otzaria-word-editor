import { describe, expect, it } from 'vitest';
import { normalizeCdata } from '../../src/engine/docx-cdata';

const wrap = (text: string) => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:body></w:document>`;
const textOf = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml').documentElement.textContent;

describe('CDATA import compatibility', () => {
  it.each([
    'עברית', 'עולם xyz', '  עברית\t xyz \n', '<w:r>literal &amp; &#38; text</w:r>',
    'x > y & x < z', '😀\u0301', '',
  ])('preserves the parsed XML text value of %j', (text) => {
    const original = wrap(`before<![CDATA[${text}]]>after`);
    const normalized = normalizeCdata(original)!;
    expect(normalized).not.toContain('<![CDATA[');
    expect(textOf(normalized)).toBe(textOf(original));
    expect(textOf(normalized)).toBe(`before${text}after`);
  });

  it('preserves comments and processing instructions containing CDATA-looking text', () => {
    const comment = '<!-- <![CDATA[not text & < >]]> -->';
    const pi = '<?example <![CDATA[not text & < >]]> ?>';
    const original = comment + pi + wrap('<![CDATA[real text & < >]]>');
    const normalized = normalizeCdata(original)!;
    expect(normalized).toBe(comment + pi + wrap('real text &amp; &lt; &gt;'));
    expect(textOf(normalized)).toBe(textOf(original));
    expect(normalizeCdata(comment + pi + wrap('ordinary'))).toBeNull();
  });

  it('handles adjacent sections and the split CDATA representation of ]]> without changing text', () => {
    const original = wrap('<![CDATA[a]]]]><![CDATA[>b &amp;]]>');
    const normalized = normalizeCdata(original)!;
    expect(textOf(normalized)).toBe('a]]>b &amp;');
    expect(textOf(normalized)).toBe(textOf(original));
  });

  it('leaves ordinary XML and incomplete constructs unchanged', () => {
    expect(normalizeCdata(wrap('plain &amp; text'))).toBeNull();
    for (const tail of ['<!-- broken', '<?broken', '<![CDATA[broken']) {
      expect(normalizeCdata(wrap('<![CDATA[valid]]>') + tail)).toBeNull();
    }
  });
});
