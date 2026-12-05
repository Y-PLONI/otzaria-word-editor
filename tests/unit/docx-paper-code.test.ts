import { describe, expect, it } from 'vitest';
import { alignPaperCodes } from '../../src/engine/docx-paper-code';

const sect = (pgSz: string) => `<w:document><w:body><w:p/><w:sectPr>${pgSz}</w:sectPr></w:body></w:document>`;

describe('alignPaperCodes', () => {
  it('Letter עם הקוד של A4 (מה ש-2.30 משאיר) מקבל קוד 1', () => {
    const out = alignPaperCodes(sect('<w:pgSz w:w="12240" w:h="15840" w:code="9"/>'));
    expect(out).toContain('<w:pgSz w:w="12240" w:h="15840" w:code="1"/>');
  });

  it('גם לרוחב: המידות ההפוכות של A4 עם קוד של Letter מקבלות 9', () => {
    const out = alignPaperCodes(sect('<w:pgSz w:w="16838" w:h="11906" w:code="1" w:orient="landscape"/>'));
    expect(out).toContain('w:code="9"');
    expect(out).toContain('w:orient="landscape"');
  });

  it('קוד שכבר מתאים — אין שינוי', () => {
    expect(alignPaperCodes(sect('<w:pgSz w:w="11906" w:h="16838" w:code="9"/>'))).toBeNull();
  });

  it('גודל מותאם שאינו בטבלה נשאר עם הקוד שלו', () => {
    expect(alignPaperCodes(sect('<w:pgSz w:w="10000" w:h="14000" w:code="9"/>'))).toBeNull();
  });

  it('בלי w:code לא מוסיפים קוד', () => {
    expect(alignPaperCodes(sect('<w:pgSz w:w="12240" w:h="15840"/>'))).toBeNull();
  });

  it('כמה מקטעים — כל אחד לפי המידות שלו', () => {
    const xml = `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840" w:code="9"/></w:sectPr></w:pPr></w:p>`
      + sect('<w:pgSz w:w="8391" w:h="11906" w:code="9"/>');
    const out = alignPaperCodes(xml)!;
    expect(out).toContain('w:w="12240" w:h="15840" w:code="1"');
    expect(out).toContain('w:w="8391" w:h="11906" w:code="11"');
  });
});
