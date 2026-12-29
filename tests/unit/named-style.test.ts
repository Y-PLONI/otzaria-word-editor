/** המנגנון הכללי להוספת סגנון בשם (issue #48), בלי מנוע. */
import { describe, expect, it, vi } from 'vitest';
import { ensureNamedStyle, type NamedStyleDefinition, type NamedStyleHost } from '../../src/engine/named-style';
import { editStyles, listStyles, type StyleEdit } from '../../src/engine/docx-style-edit';
import { TORAH_STYLES } from '../../src/engine/torah-styles';

const NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const SHEET =
  `<w:styles xmlns:w="${NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Body"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="character" w:customStyle="1" w:styleId="Src"><w:name w:val="מקור"/></w:style></w:styles>';

/** הגדרה שאינה תורנית: המנגנון כללי. */
const DEFINITION: NamedStyleDefinition = { name: 'הערת עורך', type: 'paragraph', format: { fontSizePt: 10 } };

function host(overrides: Partial<NamedStyleHost> = {}, items?: unknown[]) {
  const edits: { edit: StyleEdit; options?: { applyToSelection?: boolean } }[] = [];
  const readStyles = vi.fn(async () => SHEET);
  const value: NamedStyleHost = {
    doc: items ? { styles: { getCatalog: async () => ({ sourceStatus: { styles: 'present' }, items }) } } : {},
    readStyles,
    applyEdit: async (edit, options) => {
      edits.push({ edit, options });
      return { ok: true, styleId: 'Style' };
    },
    isCurrent: () => true,
    ...overrides,
  };
  return { value, edits, readStyles };
}

describe('ensureNamedStyle', () => {
  it('סגנון חסר נוצר, והמזהה שלו חוזר', async () => {
    const h = host({}, [{ id: 'Body', name: 'Normal', type: 'paragraph' }]);
    expect(await ensureNamedStyle(h.value, DEFINITION, { applyToSelection: true }))
      .toEqual({ ok: true, styleId: 'Style', created: true });
    expect(h.edits).toHaveLength(1);
    expect(h.edits[0]).toMatchObject({ edit: { kind: 'create', name: 'הערת עורך' }, options: { applyToSelection: true } });
    expect(h.readStyles, 'הקטלוג ענה — אין ייצוא מיותר').not.toHaveBeenCalled();
  });

  it.each(['paragraph', 'linked'])('סגנון קיים (%s) מוחזר בלי לדרוס אותו', async (type) => {
    const h = host({}, [{ id: 'Mine', name: ' הערת עורך ', type }]);
    expect(await ensureNamedStyle(h.value, DEFINITION)).toEqual({ ok: true, styleId: 'Mine', created: false });
    expect(h.edits).toEqual([]);
  });

  it('בלי קטלוג החיפוש נופל לגיליון עצמו, ושם תפוס על ידי סוג אחר נדחה', async () => {
    const h = host();
    expect(await ensureNamedStyle(h.value, { ...DEFINITION, name: 'מקור' }))
      .toMatchObject({ ok: false, reason: 'style-kind-mismatch' });
    expect(h.readStyles).toHaveBeenCalledOnce();
    expect(h.edits).toEqual([]);
  });

  it('קטלוג שזורק אינו מפיל את הפעולה', async () => {
    const h = host({ doc: { styles: { getCatalog: () => { throw new Error('boom'); } } } });
    expect(await ensureNamedStyle(h.value, DEFINITION)).toMatchObject({ ok: true, created: true });
  });

  it('מסמך שהוחלף בזמן הקריאה אינו מקבל את הסגנון', async () => {
    const h = host({ isCurrent: () => false });
    expect(await ensureNamedStyle(h.value, DEFINITION)).toMatchObject({ ok: false, reason: 'superseded' });
    expect(h.edits).toEqual([]);
    expect(h.readStyles).not.toHaveBeenCalled();
  });

  it('כשל של המארח מגיע לקורא כמות שהוא', async () => {
    const failure = { ok: false as const, message: 'המסמך עסוק', reason: 'not-ready' };
    const h = host({ applyEdit: async () => failure }, []);
    expect(await ensureNamedStyle(h.value, DEFINITION)).toEqual(failure);
  });
});

describe('הגדרות הסגנונות התורניים', () => {
  it.each(Object.values(TORAH_STYLES))('„$name” נכתב כסגנון RTL, ורק הוא נוסף לגיליון', async (definition) => {
    const h = host({}, []);
    await ensureNamedStyle(h.value, definition);
    const result = editStyles(SHEET, h.edits[0]!.edit);
    if (!result.ok) throw new Error(result.message);

    const at = result.xml.lastIndexOf('<w:style ');
    const style = result.xml.slice(at);
    expect(result.xml.slice(0, at)).toBe(SHEET.replace('</w:styles>', ''));
    expect(style).toMatch(/<w:pPr><w:bidi\/>/);
    expect(style).toMatch(/<w:rPr>.*<w:rtl\/><\/w:rPr>/);
    // הבסיס הוא ברירת המחדל של המסמך, גם כשהמזהה שלה אינו `Normal`.
    expect(listStyles(result.xml).find((entry) => entry.id === result.id))
      .toMatchObject({ name: definition.name, basedOn: 'Body', custom: true });
  });
});
