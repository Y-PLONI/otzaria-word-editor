/** „סגנון תורני” בלשונית „אוצריא”: יצירה בלחיצה הראשונה, החלה בלבד אחריה. */
import { describe, expect, it } from 'vitest';
import OtzariaTab from '../../src/ui/ribbon/tabs/OtzariaTab.vue';
import { autoUnmount, mountUi, settle, STYLE_SHEET_DOUBLE, type HarnessOptions } from './harness';

autoUnmount();

async function click(label: string, options: HarnessOptions = {}) {
  const harness = mountUi(OtzariaTab, options);
  await settle();
  const button = harness.wrapper.findAll('button').find((item) => item.text().trim() === label);
  if (!button) throw new Error(`אין כפתור ${label}`);
  await button.trigger('click');
  await settle();
  return { harness, button };
}

describe('„סגנון תורני”', () => {
  it.each(['חידוש', 'קושיא', 'תירוץ'])('„%s” חסר במסמך — נוצר ומוחל על הבחירה', async (name) => {
    const { harness } = await click(name);
    expect(harness.styleEdits).toHaveLength(1);
    expect(harness.styleEdits[0]).toMatchObject({
      edit: { kind: 'create', name, type: 'paragraph', rtl: true },
      options: { applyToSelection: true },
    });
    expect(harness.adapter.payloads('linked-style'), 'ההחלה היא חלק מהיצירה').toEqual([]);
    expect(harness.failures()).toEqual([]);
  });

  it('סגנון שכבר במסמך מוחל כמות שהוא, בלי עריכה', async () => {
    const stylesXml = STYLE_SHEET_DOUBLE.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Style7"><w:name w:val="קושיא"/></w:style></w:styles>',
    );
    const { harness } = await click('קושיא', { stylesXml });
    expect(harness.styleEdits).toEqual([]);
    expect(harness.adapter.payloads('linked-style')).toEqual([{ style: 'Style7' }]);
  });

  it('בלי מסמך הכפתורים מנוטרלים', async () => {
    const { harness, button } = await click('תירוץ', { superdoc: null, adapter: null });
    expect(button.attributes('disabled')).toBeDefined();
    expect(harness.styleEdits).toEqual([]);
  });
});
